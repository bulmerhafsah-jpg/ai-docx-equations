# -*- coding: utf-8 -*-
"""OMML 解析与"结构会丢失"的检测。

`unsupported_features` 是给用户看的告警来源：积分、根号、矩阵这些构造我们编不
出来，必须提前说，而不是安静地输出一份排版塌掉的文档。
"""
import os
import sys
import unittest

from lxml import etree

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, 'scripts'))

import omml2mtef

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

NSDECL = ('xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
          'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"')


def om(inner):
    return etree.fromstring(
        ('<m:oMath %s>%s</m:oMath>' % (NSDECL, inner)).encode('utf-8'))


def run(text):
    return '<m:r><m:t>%s</m:t></m:r>' % text


class TestFeatures(unittest.TestCase):
    def test_plain_run_is_supported(self):
        self.assertEqual(omml2mtef.unsupported_features(om(run('x'))), set())

    def test_fraction_is_supported(self):
        el = om('<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>'
                % (run('1'), run('2')))
        self.assertEqual(omml2mtef.unsupported_features(el), set())

    def test_superscript_is_supported(self):
        el = om('<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>'
                % (run('x'), run('2')))
        self.assertEqual(omml2mtef.unsupported_features(el), set())

    def test_nary_is_reported(self):
        el = om('<m:nary><m:naryPr><m:chr m:val="\u222b"/></m:naryPr>'
                '<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>'
                % (run('0'), run('1'), run('x')))
        self.assertIn('nary', omml2mtef.unsupported_features(el))

    def test_radical_is_supported(self):
        el = om('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                '<m:deg/><m:e>%s</m:e></m:rad>' % run('x'))
        self.assertEqual(omml2mtef.unsupported_features(el), set())

    def test_matrix_is_reported(self):
        el = om('<m:m><m:mr><m:e>%s</m:e></m:mr></m:m>' % run('1'))
        self.assertIn('m', omml2mtef.unsupported_features(el))

    def test_describe_is_human_readable(self):
        desc = omml2mtef.describe_features({'nary', 'm'})
        self.assertIn('\u79ef\u5206', desc)
        self.assertIn('\u77e9\u9635', desc)

    def test_describe_empty(self):
        self.assertEqual(omml2mtef.describe_features(set()), '')


class TestEncoding(unittest.TestCase):
    def test_plain_text_encodes(self):
        blob = omml2mtef.omml_to_mtef(om(run('ab')))
        self.assertEqual(blob[:4], bytes.fromhex('1c000000'))
        self.assertEqual(blob[28:33].hex(), '030101031e')

    def test_fraction_encodes_template(self):
        blob = omml2mtef.omml_to_mtef(
            om('<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>'
               % (run('1'), run('2'))))
        # TMPL selector 14 = 分式
        self.assertIn(bytes.fromhex('030e'), blob)

    def test_square_root_encodes_template(self):
        blob = omml2mtef.omml_to_mtef(
            om('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
               '<m:deg/><m:e>%s</m:e></m:rad>' % run('x')))
        # TMPL selector 13 = 根号，degHide 时 variation 0（平方根）
        self.assertIn(bytes.fromhex('030d00'), blob)

    def test_nth_root_encodes_variation(self):
        blob = omml2mtef.omml_to_mtef(
            om('<m:rad><m:radPr/><m:deg>%s</m:deg><m:e>%s</m:e></m:rad>'
               % (run('3'), run('x'))))
        # 有次数 => variation 1（n 次根）
        self.assertIn(bytes.fromhex('030d01'), blob)

    def test_oMathPara_unwraps(self):
        para = etree.fromstring(
            ('<m:oMathPara %s><m:oMath>%s</m:oMath></m:oMathPara>'
             % (NSDECL, run('x'))).encode('utf-8'))
        blob = omml2mtef.omml_to_mtef(para.find(M + 'oMath'))
        self.assertIn(bytes.fromhex('12837800'), blob)

    def test_unknown_element_degrades_to_text(self):
        """未知结构不能抛异常，得把字留住——宁可丢结构也不能丢内容。"""
        el = om('<m:acc><m:accPr/><m:e>%s</m:e></m:acc>' % run('v'))
        blob = omml2mtef.omml_to_mtef(el)
        # 拉丁字母按变量体编码，tag 带 0x10
        self.assertIn(bytes.fromhex('12837600'), blob)


if __name__ == '__main__':
    unittest.main()
