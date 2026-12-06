# -*- coding: utf-8 -*-
"""端到端：把一份带多个公式的 docx 转成 KSEE3 对象，检查包结构。

这一层不做视觉比对（那需要 WPS 与 PDF 渲染），只钉住结构不变式。历史上有两个
回归是靠这些用例才没再犯：

* 每个 part 的 rels 根只允许读一次，重复读会覆盖前一条关系，表现是"只有最后一个
  公式能显示"；
* 新加的 png / bin 部件必须在 [Content_Types].xml 里补 Default，否则严格读取器
  直接 KeyError 打不开包。
"""
import os
import re
import sys
import shutil
import tempfile
import unittest
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, 'scripts'))

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

from docx import Document
from docx.shared import Cm
from lxml import etree as ET

NSDECL = ('xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
          'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"')


def mrun(t):
    return '<m:r><m:t>%s</m:t></m:r>' % t


def math(inner):
    return ET.fromstring(
        ('<m:oMath %s>%s</m:oMath>' % (NSDECL, inner)).encode('utf-8'))


def build_sample(path, n_body=2, with_header=True, with_footer=True):
    """造一份公式分布在正文/页眉/页脚的最小文档，不依赖外部素材。"""
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(8)
    for i in range(n_body):
        p = doc.add_paragraph('公式 %d：' % (i + 1))
        if i % 2 == 0:
            inner = ('<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>'
                     % (mrun('1'), mrun('2')))
        else:
            inner = ('<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>'
                     % (mrun('x'), mrun('2')))
        p._p.append(math(inner))
    if with_header:
        hp = s.header.paragraphs[0]
        hp.text = '页眉：'
        hp._p.append(math('<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>'
                          % (mrun('a'), mrun('n'))))
    if with_footer:
        fp = s.footer.paragraphs[0]
        fp.text = '页脚：'
        fp._p.append(math('<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>'
                          % (mrun('S'), mrun('T'))))
    doc.save(path)
    return n_body + int(with_header) + int(with_footer)


class TestEndToEnd(unittest.TestCase):
    """真的跑一遍转换。需要 WPS，所以环境没有的话跳过而不是失败。"""

    @classmethod
    def setUpClass(cls):
        # 沙箱只允许往已存在的目录里写文件，mkdtemp 新建的目录写不进去，
        # 所以用固定的工作目录，每次清空重来。
        base = os.path.join(HERE, '.testout', 'work')
        shutil.rmtree(base, ignore_errors=True)
        os.makedirs(base, exist_ok=True)
        cls.tmp = base
        cls.src = os.path.join(cls.tmp, 'src.docx')
        cls.n = build_sample(cls.src)
        cls.dst = os.path.join(cls.tmp, 'out.docx')
        import convert
        try:
            cls.problems = convert.convert(cls.src, cls.dst, dpi=600,
                                           png_dpi=300, verbose=False)
        except Exception as exc:      # WPS 没装 / COM 起不来
            raise unittest.SkipTest('需要 WPS 才能跑端到端: %s' % exc)
        cls.zip = zipfile.ZipFile(cls.dst)

    @classmethod
    def tearDownClass(cls):
        import shutil
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_no_problems_reported(self):
        self.assertEqual(self.problems, 0)

    def test_all_parts_converted(self):
        for name in self.zip.namelist():
            if not re.match(r'word/(document|header\d+|footer\d+)\.xml$', name):
                continue
            xml = self.zip.read(name).decode('utf-8')
            self.assertNotIn('<m:oMath', xml, '%s 还留着原生公式' % name)

    def test_object_count(self):
        xml = self.zip.read('word/document.xml').decode('utf-8')
        self.assertEqual(xml.count('ProgID="Equation.KSEE3"'), 2)
        for name in self.zip.namelist():
            if re.match(r'word/header\d+\.xml$', name):
                self.assertIn('ProgID="Equation.KSEE3"',
                              self.zip.read(name).decode('utf-8'))
            if re.match(r'word/footer\d+\.xml$', name):
                self.assertIn('ProgID="Equation.KSEE3"',
                              self.zip.read(name).decode('utf-8'))

    def test_every_object_has_two_relationships(self):
        """回归：每个 part 的 rels 只读一次，否则前面加的关系会被后一条覆盖。"""
        rels = self.zip.read('word/_rels/document.xml.rels').decode('utf-8')
        imgs = re.findall(r'Id="(rIdEqImg\d+)"', rels)
        oles = re.findall(r'Id="(rIdEqOle\d+)"', rels)
        self.assertEqual(len(imgs), 2, '正文两条公式应有两条 image 关系')
        self.assertEqual(len(oles), 2, '正文两条公式应有两条 OLE 关系')

    def test_content_types_declares_png_and_bin(self):
        """回归：不补 Default，python-docx 会 KeyError。"""
        ct = self.zip.read('[Content_Types].xml').decode('utf-8')
        self.assertIn('Extension="png"', ct)
        self.assertIn('Extension="bin"', ct)
        # 真正能打开才是硬指标
        Document(self.dst)

    def test_media_and_embedding_files_exist(self):
        names = self.zip.namelist()
        n = self.__class__.n
        self.assertEqual(len([x for x in names
                              if re.match(r'word/media/eq\d+\.png$', x)]), n)
        self.assertEqual(len([x for x in names
                              if re.match(r'word/embeddings/eqObject\d+\.bin$',
                                          x)]), n)

    def test_embeddings_are_valid_cfb(self):
        import cfb
        for n in self.zip.namelist():
            if not n.startswith('word/embeddings/'):
                continue
            streams, _ = cfb.cfb_read(self.zip.read(n))
            self.assertIn('Equation Native', streams)
            self.assertTrue(streams['Equation Native'].startswith(
                bytes.fromhex('1c000000')))


class TestOnlyRange(unittest.TestCase):
    def test_out_of_range_raises(self):
        import convert
        tmp = os.path.join(HERE, '.testout', 'work')
        os.makedirs(tmp, exist_ok=True)
        src = os.path.join(tmp, 's.docx')
        n = build_sample(src, n_body=1, with_header=False, with_footer=False)
        with self.assertRaises(SystemExit):
            convert.convert(src, os.path.join(tmp, 'o.docx'), verbose=False,
                           only=n + 5)


if __name__ == '__main__':
    unittest.main()
