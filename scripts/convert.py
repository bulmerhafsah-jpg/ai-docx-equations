# -*- coding: utf-8 -*-
"""Convert every OMML formula in a .docx into an editable WPS / Equation 3.0
OLE object (ProgID ``Equation.KSEE3``).

WPS Writer can display OMML but cannot open it in the equation editor, and OMML
does not look like a formula inserted through WPS's own Insert > Equation. The
only way to get real WPS objects is to write the OLE bytes directly: WPS 12.0
exposes no batch conversion through COM.

Usage
-----
    python convert.py SRC.docx [-o OUT.docx]

Options: ``--dpi`` (PDF render resolution used to measure a formula, default
2000), ``--png-dpi`` (DPI stamped into the preview PNG, default 600),
``--keep-temp``, ``--only N`` (convert just the Nth formula, for debugging).

Pipeline
--------
1.  Read every part that can hold a formula -- document.xml, header*.xml,
    footer*.xml, footnotes.xml, endnotes.xml.
2.  Encode each ``<m:oMath>`` to MTEF v3 (``omml2mtef`` -> ``mtef3``).
3.  Render a preview per formula: put it alone on a short page, let one WPS
    process export them all to PDF, render at high DPI, take the ink bounding
    box. The box's point size becomes the shape's width/height, so the object
    occupies the same space as the typeset formula.
4.  Build the OLE container (``cfb``) and splice a ``<w:object>`` in place,
    adding image and OLE relationships to that part's own rels file.
5.  Repack the zip preserving entry order and ZipInfo, then self-check.

The preview PNG must carry the same DPI in its metadata as its pixel-per-point
ratio. A PNG without DPI is read as 96 dpi, so WPS scales it ~6x and clips the
bottom of fractions -- the symptom is a missing denominator under an intact
numerator.
"""
import argparse
import copy
import io
import os
import re
import shutil
import subprocess
import sys
import zipfile

sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from lxml import etree
from PIL import Image

import cfb
from omml2mtef import omml_to_mtef, unsupported_features, describe_features

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'

# Parts that may contain <m:oMath>. Text boxes live inside document.xml, so
# w:txbxContent needs no separate handling.
PART_RE = re.compile(r'^word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$')

# A WPS equation object's CompObj and ObjInfo streams, byte for byte. CompObj
# carries the UTF-16 class name "DS Equation" plus the ProgID; copying these
# means no reference document is needed to create a new object.
COMPOBJ = bytes.fromhex(
    '0100feff030a0000ffffffff21ce020000000000c00000000000004616000000'
    'b9abcabdb1e0bcadc6f720332e3020d6d0cec4b0e6000c00000044532045717561'
    '74696f6e000f0000004571756174696f6e2e4b5345453300f439b27100000000'
    '0000000000000000'
)
OBJINFO = bytes.fromhex('000003000100')

NSMAP = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'v': 'urn:schemas-microsoft-com:vml',
    'o': 'urn:schemas-microsoft-com:office:office',
    'w10': 'urn:schemas-microsoft-com:office:word',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}

RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
REL_OLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject'

OBJ_TMPL = (
    '<w:r xmlns:w="{w}" xmlns:v="{v}" xmlns:o="{o}" xmlns:w10="{w10}" xmlns:r="{r}">'
    '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
    'w:eastAsia="\u5b8b\u4f53"/><w:sz w:val="24"/></w:rPr>'
    '<w:object>'
    '<v:shape id="{sid}" o:spt="75" type="#_x0000_t75" '
    'style="height:{h:.2f}pt;width:{wd:.2f}pt;" '
    'o:ole="t" filled="f" o:preferrelative="t" stroked="f" coordsize="21600,21600">'
    '<v:fill on="f" focussize="0,0"/><v:stroke on="f"/>'
    '<v:imagedata r:id="{rid_img}" o:title=""/>'
    '<o:lock v:ext="edit" aspectratio="t"/>'
    '<w10:wrap type="none"/><w10:anchorlock/>'
    '</v:shape>'
    '<o:OLEObject Type="Embed" ProgID="Equation.KSEE3" ShapeID="{sid}" '
    'DrawAspect="Content" ObjectID="{oid}" r:id="{rid_ole}">'
    '<o:LockedField>false</o:LockedField>'
    '</o:OLEObject>'
    '</w:object>'
    '</w:r>'
)


# ---------------------------------------------------------------- rendering

def make_page(src_om, path, line_pt=40.0):
    """Put one formula alone on a short page so the PDF crop has no other ink."""
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(5)
    s.left_margin = s.right_margin = Cm(1.0)
    s.top_margin = s.bottom_margin = Cm(0.5)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    # A tight fixed line height clips tall fractions while measuring, which
    # yields a short crop and a squashed object.
    pf.line_spacing = Pt(line_pt)
    p._p.append(copy.deepcopy(src_om))
    doc.save(path)


def export_pdfs(docx_paths, pdf_paths, tmp):
    """Drive one WPS process for the whole batch; one process per file is slow."""
    ps = ['$ErrorActionPreference = "Stop"',
          '$app = New-Object -ComObject KWps.Application',
          '$app.Visible = $false']
    for dp, pp in zip(docx_paths, pdf_paths):
        if os.path.exists(pp):
            os.remove(pp)
        # Forward slashes: WPS COM rejects a path with Chinese characters.
        ps.append('$d = $app.Documents.Open("%s", $false, $true)'
                  % dp.replace('\\', '/'))
        ps.append('$d.ExportAsFixedFormat("%s", 17)' % pp.replace('\\', '/'))
        ps.append('$d.Close(0)')
    ps.append('$app.Quit()')
    ps.append('Write-Output "BATCH_DONE"')
    script = os.path.join(tmp, 'batch.ps1')
    # utf-8-sig: PowerShell 5.1 decodes a BOM-less script as GBK.
    with open(script, 'w', encoding='utf-8-sig') as fh:
        fh.write('\r\n'.join(ps))
    r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                        '-File', script], capture_output=True, text=True)
    if 'BATCH_DONE' not in r.stdout:
        raise RuntimeError('WPS export failed:\n%s\n%s'
                           % (r.stdout[-800:], r.stderr[-800:]))


def crop_bbox(pdf_path, dpi):
    """Ink bounding box of page 1 as (PIL image, width_pt, height_pt)."""
    import numpy as np
    import pymupdf

    zoom = dpi / 72.0
    doc = pymupdf.open(pdf_path)
    pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    img = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
    doc.close()
    gray = np.array(img.convert('L'))
    ys, xs = np.where(gray < 235)
    if len(xs) == 0:
        return None, 0.0, 0.0
    crop = img.crop((int(xs.min()), int(ys.min()),
                     int(xs.max()) + 1, int(ys.max()) + 1))
    return crop, crop.width / zoom, crop.height / zoom


def build_object_png(crop, w_pt, h_pt, png_dpi):
    """Scale the crop to exactly png_dpi pixels per point and stamp that DPI."""
    w = max(4, int(round(w_pt / 72.0 * png_dpi)))
    h = max(4, int(round(h_pt / 72.0 * png_dpi)))
    canvas = Image.new('RGB', (w, h), (255, 255, 255))
    canvas.paste(crop.resize((w, h), Image.LANCZOS), (0, 0))
    buf = io.BytesIO()
    canvas.save(buf, 'PNG', dpi=(png_dpi, png_dpi))
    return buf.getvalue()


# ------------------------------------------------------------------ rels

CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

# 我们往包里加的两种部件。源文档若是 python-docx 生成的，[Content_Types].xml
# 里往往只有 jpeg 一条 Default，缺 png 和 bin，严格校验的读取器（python-docx、
# 部分转换服务）会直接 KeyError。这里补齐，已有就不动。
NEEDED_DEFAULTS = [
    ('png', 'image/png'),
    ('bin', 'application/vnd.openxmlformats-officedocument.oleObject'),
]


def ensure_content_types(zin, extra):
    """返回补过 Default 声明的 [Content_Types].xml 字节；无需改动时返回 None。

    ``extra`` 是本次要新增的部件扩展名集合。
    """
    name = '[Content_Types].xml'
    if name not in zin.namelist():
        return None
    root = etree.fromstring(zin.read(name))
    have = {el.get('Extension', '').lower()
            for el in root.findall('{%s}Default' % CT_NS)}
    added = False
    for ext, ctype in NEEDED_DEFAULTS:
        if ext in extra and ext not in have:
            el = etree.SubElement(root, '{%s}Default' % CT_NS)
            el.set('Extension', ext)
            el.set('ContentType', ctype)
            have.add(ext)
            added = True
    if not added:
        return None
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8',
                          standalone=True)


def load_rels(zin, part):
    """Return (rels_root, existed) for a part, creating a skeleton if absent."""
    d, base = os.path.split(part)
    rels_name = '%s/_rels/%s.rels' % (d, base)
    if rels_name in zin.namelist():
        return etree.fromstring(zin.read(rels_name)), rels_name, True
    root = etree.Element('{%s}Relationships' % RELS_NS, nsmap={None: RELS_NS})
    return root, rels_name, False


def add_relation(root, rid, rel_type, target):
    el = etree.SubElement(root, '{%s}Relationship' % RELS_NS)
    el.set('Id', rid)
    el.set('Type', rel_type)
    el.set('Target', target)


def used_ids(root):
    return {el.get('Id') for el in root}


# ------------------------------------------------------------------ convert

def convert(src, out, dpi=2000, png_dpi=600, keep_temp=False, only=None,
            verbose=True):
    tmp = os.path.join(os.path.dirname(os.path.abspath(out)), '_wps_eq_tmp')
    os.makedirs(tmp, exist_ok=True)

    zin = zipfile.ZipFile(src)
    parts = sorted(n for n in zin.namelist() if PART_RE.match(n))
    # document.xml first keeps media numbering stable run to run.
    parts.sort(key=lambda n: (n != 'word/document.xml', n))

    # ---- collect jobs across every formula-bearing part ----
    trees = {}
    jobs = []          # (part, oMath element)
    for part in parts:
        root = etree.fromstring(zin.read(part))
        trees[part] = root
        found = list(root.iter(M + 'oMath'))
        for om in found:
            jobs.append((part, om))
        if found and verbose:
            print('%s: %d formula(s)' % (part, len(found)))

    if only is not None:
        if not 1 <= only <= len(jobs):
            raise SystemExit('--only must be between 1 and %d (found %d)'
                             % (len(jobs), len(jobs)))
        jobs = [jobs[only - 1]]

    if verbose:
        print('total %d formula(s)' % len(jobs))
    if not jobs:
        return 0

    # ---- warn about constructs that will lose structure ----
    warned = []
    for idx, (_, om) in enumerate(jobs, 1):
        feats = unsupported_features(om)
        if feats:
            preview = ''.join(t.text or '' for t in om.iter(M + 't'))[:28]
            warned.append((idx, preview, feats))
    if warned and verbose:
        print('\n%d formula(s) contain constructs that fall back to plain text:'
              % len(warned))
        for idx, preview, feats in warned:
            print('  #%d  %s\n        %s'
                  % (idx, preview or '(no text)', describe_features(feats)))
        print('  structure (limits, radicals, matrix rows) is lost; '
              'check the PDF for these.\n')

    # ---- render every formula, then crop ----
    docxs, pdfs = [], []
    for i, (_, om) in enumerate(jobs):
        dp = os.path.join(tmp, 'f%03d.docx' % (i + 1))
        make_page(om, dp)
        docxs.append(dp)
        pdfs.append(os.path.join(tmp, 'f%03d.pdf' % (i + 1)))
    export_pdfs(docxs, pdfs, tmp)

    crops = []
    for pp in pdfs:
        if not os.path.exists(pp):
            raise RuntimeError('missing PDF: ' + pp)
        crops.append(crop_bbox(pp, dpi))
    if verbose:
        print('crop sizes (pt): ' + ', '.join('%.1fx%.1f' % (w, h)
                                              for _, w, h in crops))

    # ---- build OLE payloads and PNG previews ----
    ole_blobs, png_blobs, sizes = [], [], []
    for i, (_, om) in enumerate(jobs):
        ole_blobs.append(cfb.cfb_write(
            {'\x01CompObj': COMPOBJ, '\x03ObjInfo': OBJINFO,
             'Equation Native': omml_to_mtef(om)},
            order=['\x01CompObj', '\x03ObjInfo', 'Equation Native']))
        crop, w_pt, h_pt = crops[i]
        if crop is None:
            png_blobs.append(build_object_png(
                Image.new('RGB', (60, 24), 'white'), 15.0, 6.0, png_dpi))
            sizes.append((15.6, 6.6))
        else:
            png_blobs.append(build_object_png(crop, w_pt, h_pt, png_dpi))
            sizes.append((w_pt + 0.6, h_pt + 0.6))

    # ---- splice objects in, one rels namespace per part ----
    rels_state = {}    # part -> [root element, rels archive name]
    rels_out = {}      # rels archive name -> serialized bytes
    per_part = {}      # part -> list of job indexes, for serialization
    for i, (part, om) in enumerate(jobs):
        idx = i + 1
        w_pt, h_pt = sizes[i]
        # 同一个 part 里的每条关系都必须落在同一个 rels 根上。每轮都从包里重读
        # 一次会把上一轮加的 Relationship 覆盖掉，只剩最后一个公式能显示。
        if part not in rels_state:
            rels_root, rels_name, _ = load_rels(zin, part)
            rels_state[part] = [rels_root, rels_name]
        rels_root, rels_name = rels_state[part]
        taken = used_ids(rels_root)
        rid_img, rid_ole = 'rIdEqImg%d' % idx, 'rIdEqOle%d' % idx
        while rid_img in taken or rid_ole in taken:
            rid_img += '_'
            rid_ole += '_'
        add_relation(rels_root, rid_img, REL_IMAGE, 'media/eq%02d.png' % idx)
        add_relation(rels_root, rid_ole, REL_OLE,
                     'embeddings/eqObject%02d.bin' % idx)

        xmlstr = OBJ_TMPL.format(
            sid='_x0000_i%d' % (1100 + idx), h=h_pt, wd=w_pt,
            rid_img=rid_img, rid_ole=rid_ole,
            oid='_%d' % (1468075725 + idx * 7919), **NSMAP)
        newel = etree.fromstring(xmlstr.encode('utf-8'))
        parent = om.getparent()
        target = om
        if parent is not None and etree.QName(parent).localname == 'oMathPara':
            target = parent
            parent = target.getparent()
        parent.replace(target, newel)
        per_part.setdefault(part, []).append(i)

    doc_out = {part: etree.tostring(trees[part], xml_declaration=True,
                                    encoding='UTF-8', standalone=True)
               for part in per_part}

    for rels_root, rels_name in rels_state.values():
        rels_out[rels_name] = etree.tostring(
            rels_root, xml_declaration=True, encoding='UTF-8', standalone=True)

    # 预览图是 PNG，OLE 载荷是 .bin，两者都得在 [Content_Types].xml 里有
    # Default 声明，否则严格读取器打不开包。
    ct_patch = ensure_content_types(zin, {'png', 'bin'})

    # ---- repack ----
    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name in zin.namelist():
            info = zin.getinfo(name)
            if name in doc_out:
                zout.writestr(info, doc_out[name])
            elif name in rels_out:
                zout.writestr(info, rels_out[name])
            elif name == '[Content_Types].xml' and ct_patch is not None:
                zout.writestr(info, ct_patch)
            else:
                zout.writestr(info, zin.read(name))
        for name, blob in rels_out.items():
            if name not in zin.namelist():
                zout.writestr(name, blob)
        for i in range(len(jobs)):
            idx = i + 1
            zout.writestr('word/media/eq%02d.png' % idx, png_blobs[i])
            zout.writestr('word/embeddings/eqObject%02d.bin' % idx, ole_blobs[i])
    zin.close()

    if not keep_temp:
        shutil.rmtree(tmp, ignore_errors=True)

    if verbose:
        print('\nwrote %s (%d B)' % (out, os.path.getsize(out)))
    return verify(out, len(jobs), verbose)


def verify(out, expected, verbose=True):
    """Structural self-check. Returns the number of problems found."""
    z = zipfile.ZipFile(out)
    total_obj, residual = 0, 0
    for name in z.namelist():
        if not PART_RE.match(name):
            continue
        xml = z.read(name).decode('utf-8')
        total_obj += xml.count('ProgID="Equation.KSEE3"')
        residual += xml.count('<m:oMath')
    media = len([n for n in z.namelist() if n.startswith('word/media/eq')])
    emb = len([n for n in z.namelist()
               if n.startswith('word/embeddings/eqObject')])
    bad_zip = z.testzip()
    if verbose:
        print('KSEE3 objects:', total_obj)
        print('leftover m:oMath:', residual)
        print('media:', media, '| embeddings:', emb)
        print('testzip:', bad_zip)
    problems = 0
    if total_obj != expected:
        problems += 1
        if verbose:
            print('PROBLEM: expected %d objects, wrote %d' % (expected, total_obj))
    if residual:
        problems += 1
    if media != expected or emb != expected:
        problems += 1
        if verbose:
            print('PROBLEM: media/embedding count does not match objects')
    if bad_zip is not None:
        problems += 1
    return problems


def main():
    ap = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src')
    ap.add_argument('-o', '--out')
    ap.add_argument('--dpi', type=int, default=2000,
                    help='render DPI for the bounding-box measurement')
    ap.add_argument('--png-dpi', type=int, default=600,
                    help='DPI stamped into the preview PNG')
    ap.add_argument('--keep-temp', action='store_true')
    ap.add_argument('--only', type=int,
                    help='convert only the Nth formula (1-based)')
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.src)[0] + '_objects.docx'
    problems = convert(a.src, out, a.dpi, a.png_dpi, a.keep_temp, a.only)
    sys.exit(1 if problems else 0)


if __name__ == '__main__':
    main()
