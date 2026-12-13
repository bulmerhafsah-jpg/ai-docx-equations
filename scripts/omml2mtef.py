# -*- coding: utf-8 -*-
"""把 OMML 公式树转成 MTEF v3 字节流。

只覆盖分式、上标、下标三类结构；其余构造会退化成纯文本（字符还在，排版
结构丢失）。用 ``unsupported_features`` 在转换前检查，别让用户拿到一份
看着对、其实结构已经塌掉的文档。
"""
import sys
from lxml import etree
from mtef3 import chars, sup, sub, frac, rad, line, wrap, END, FULL, TMPL, SUB

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'

# 能原样编码的结构。跟 walk() 的分支保持一致，改一处要改另一处。
SUPPORTED = {'r', 't', 'f', 'sSup', 'sSub', 'rad', 'e', 'num', 'den', 'sup', 'sub',
             'oMath', 'oMathPara', 'rPr', 'fPr', 'sSupPr', 'sSubPr', 'ctrlPr',
             'argPr', 'oMathParaPr', 'deg', 'naryPr', 'radPr', 'mPr',
             'eqArrPr', 'barPr', 'accPr', 'dPr', 'groupChrPr', 'limLowPr',
             'limUppPr', 'funcPr', 'boxPr', 'borderBoxPr', 'phantPr'}

# 结构丢失的具体后果，用于给人看的提示。
FEATURE_NOTE = {
    'nary': '积分/求和/连乘，上下限会并进同一行',
    'm': '矩阵，所有行会并成一行',
    'eqArr': '方程组/多行公式，各行会并在一起',
    'd': '括号分组，括号会丢失',
    'acc': '重音符号（向量箭头、帽子）会丢失',
    'bar': '上划线/下划线会丢失',
    'groupChr': '上下括弧、箭头等装饰会丢失',
    'limLow': '下极限会变成普通下标',
    'limUpp': '上极限会变成普通上标',
    'func': '函数应用（sin、log 的规范排版）会退化成普通字符',
    'box': '边框会丢失',
    'borderBox': '边框会丢失',
    'phant': '占位符样式会丢失',
}


def _is_prop_descendant(node):
    """属性容器（*Pr）里的子元素只描述样式，不承载结构，一律不算构造。"""
    parent = node.getparent()
    while parent is not None:
        if not isinstance(parent.tag, str):
            return False
        if etree.QName(parent).localname.endswith('Pr'):
            return True
        if etree.QName(parent).localname in ('oMath', 'oMathPara'):
            return False
        parent = parent.getparent()
    return False


def unsupported_features(omath_el):
    """返回这份公式里无法还原结构的构造名集合，空集表示能完整编码。"""
    found = set()
    for node in omath_el.iter():
        if not isinstance(node.tag, str):
            continue
        tag = etree.QName(node).localname
        if tag in SUPPORTED:
            continue
        if _is_prop_descendant(node):
            continue
        found.add(tag)
    return found


def describe_features(feats):
    """把构造名翻译成一句人话，用于日志。"""
    parts = []
    for f in sorted(feats):
        note = FEATURE_NOTE.get(f)
        parts.append('%s（%s）' % (f, note) if note else f)
    return '；'.join(parts)


def walk(node):
    """返回编码后的记录字节串。"""
    out = b''
    for ch in node:
        tag = etree.QName(ch).localname if isinstance(ch.tag, str) else None
        if tag is None:
            continue
        if tag == 'r':
            txt = ''.join(t.text or '' for t in ch.iter(M + 't'))
            out += chars(txt)
        elif tag == 'f':
            num = ch.find(M + 'num')
            den = ch.find(M + 'den')
            out += frac(walk(num) if num is not None else b'',
                        walk(den) if den is not None else b'')
        elif tag == 'sSup':
            e = ch.find(M + 'e')
            s = ch.find(M + 'sup')
            out += sup(walk(e) if e is not None else b'',
                       walk(s) if s is not None else b'')
        elif tag == 'sSub':
            e = ch.find(M + 'e')
            s = ch.find(M + 'sub')
            out += sub(walk(e) if e is not None else b'',
                       walk(s) if s is not None else b'')
        elif tag == 'rad':
            e = ch.find(M + 'e')
            deg = ch.find(M + 'deg')
            body = walk(e) if e is not None else b''
            # <m:radPr><m:degHide m:val="1"/></m:radPr> 表示平方根，次数空
            hidden = False
            rpr = ch.find(M + 'radPr')
            if rpr is not None:
                dh = rpr.find(M + 'degHide')
                if dh is not None and dh.get(M + 'val') in ('1', 'on', 'true'):
                    hidden = True
            deg_objs = None
            if deg is not None and not hidden:
                inner = walk(deg)
                if inner:
                    deg_objs = inner
            out += rad(body, deg_objs)
        elif tag in ('e', 'num', 'den', 'sup', 'sub', 'deg', 'oMath',
                     'oMathPara', 'eqArr'):
            out += walk(ch)
        elif tag.endswith('Pr') or tag == 'ctrlPr':
            continue
        else:
            # 未知结构：退化成纯文本
            txt = ''.join(t.text or '' for t in ch.iter(M + 't'))
            if txt:
                out += chars(txt)
    return out


def omml_to_mtef(omath_el):
    return wrap(walk(omath_el))


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    import zipfile
    z = zipfile.ZipFile(r'C:\\Users\\Lenovo\\Desktop\\导数应用两道题解析.docx')
    root = etree.fromstring(z.read('word/document.xml'))
    for i, om in enumerate(root.iter(M + 'oMath'), 1):
        txt = ''.join(t.text or '' for t in om.iter(M + 't'))
        b = omml_to_mtef(om)
        feats = unsupported_features(om)
        flag = '  !! ' + ','.join(sorted(feats)) if feats else ''
        print('%2d  %-40s  %3d B%s' % (i, txt[:40], len(b), flag))
