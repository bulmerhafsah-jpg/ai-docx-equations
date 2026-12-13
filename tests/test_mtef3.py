# -*- coding: utf-8 -*-
"""MTEF v3 编码的字节级回归测试。

这些字节串是 WPS 实际接受的结果，改动编码器前先跑这个。失败的用例基本等于
"以前能双击打开，现在打不开了"。

    python -m unittest discover -s tests -v
"""
import os
import struct
import sys
import unittest

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, 'scripts'))

import mtef3


class TestChar(unittest.TestCase):
    def test_variable_gets_body_flag(self):
        # 变量体加 0x10：tag 变成 0x12；字体字母 3 存成 (3-128)&0xFF = 0x83
        self.assertEqual(mtef3.char('a').hex(), '12836100')

    def test_number_has_no_body_flag(self):
        self.assertEqual(mtef3.char('1').hex(), '02883100')

    def test_symbol(self):
        self.assertEqual(mtef3.char('=').hex(), '02863d00')

    def test_cjk_is_text_and_utf16(self):
        # '中' = U+4E2D，fnTEXT=1 -> 0x81，码点按小端存
        self.assertEqual(mtef3.char('中').hex(), '02812d4e')

    def test_typeface_table(self):
        self.assertEqual(mtef3.typeface(' '), mtef3.fnSPACE)
        self.assertEqual(mtef3.typeface('9'), mtef3.fnNUMBER)
        self.assertEqual(mtef3.typeface('a'), mtef3.fnVARIABLE)
        self.assertEqual(mtef3.typeface('='), mtef3.fnSYMBOL)
        self.assertEqual(mtef3.typeface('中'), mtef3.fnTEXT)


class TestStructures(unittest.TestCase):
    def test_line_wraps_with_end(self):
        self.assertEqual(mtef3.line(b'\xAB\xCD').hex(), '01abcd00')

    def test_superscript_layout(self):
        got = mtef3.sup(mtef3.chars('x'), mtef3.chars('2'))
        self.assertEqual(
            got.hex(),
            '12837800'        # 底数 x
            '030f0000'        # TMPL selector=15 variation=0
            '0b'              # SUB
            '11'              # 空的下标行
            '0102883200' + '00'   # 上标行 "2"
            '00'              # END，结束 TMPL
            '0a')

    def test_subscript_variation_is_one(self):
        # 下标用 variation=1，且空行在前、内容行在后
        got = mtef3.sub(mtef3.chars('x'), mtef3.chars('n'))
        self.assertEqual(got.hex(),
                         '12837800'
                         '030f0100'
                         '0b'
                         '0112836e0000'     # 下标行 "n"
                         '11'               # 空的上标行
                         '000a')

    def test_fraction(self):
        got = mtef3.frac(mtef3.chars('a'), mtef3.chars('b'))
        self.assertEqual(got.hex(),
                         '030e0000'
                         '011283610000'     # 分子行 "a"
                         '011283620000'     # 分母行 "b"
                         '000a')

    def test_square_root_layout(self):
        # selector 13 = tmROOT，variation 0 = tvROOT_SQ；次数行是空行(0x11)
        got = mtef3.rad(mtef3.chars('x'))
        self.assertEqual(
            got.hex(),
            '030d0000'        # TMPL selector=13 variation=0
            '11'              # 次数：空行
            '011283780000'    # 被开方行 "x"
            '000a')           # END + FULL

    def test_nth_root_layout(self):
        # variation 1 = tvROOT_NTH，次数行有内容
        got = mtef3.rad(mtef3.chars('x'), mtef3.chars('3'))
        self.assertEqual(
            got.hex(),
            '030d0100'        # TMPL selector=13 variation=1
            '010288330000'    # 次数行 "3"
            '011283780000'    # 被开方行 "x"
            '000a')


class TestGoldenReference(unittest.TestCase):
    """把 WPS 自己写出的对象重编码一遍，载体必须逐字节相同。

    参考流是从一份 WPS 生成的 docx 里 `word/embeddings/*.bin` 的
    `Equation Native` 流原样抠出来的，不是手工推的。头 28 字节里的四个保留
    DWORD 是 WPS 塞的私有选项位，不参与渲染，只比第 28 字节之后的载体。
    """

    # V=x^2, h=24
    REF_SUP = bytes.fromhex(
        '1c000000020010c33300000000000000a0027500a4ec770000000000'
        '030101031e'
        '0a'
        '011283560002863d0012837800030f00000b11010288320000000a'
        '1283680002863d000288320002883400'
        '0000')

    # h=24/4 = 6 (dm)   —— 含分式、空格、括号
    REF_FRAC = bytes.fromhex(
        '1c000000020010c34700000000000000000000000000000000000000'
        '030101031e'
        '0a'
        '011283680002863d00030e00000102883200028834000001028834000000'
        '0a'
        '02863d00028836000298200002982000028628001283640012836d000286290000'
        '00')

    # https://github.com/a917470154/mathtypejx 的 records3 定义 selector 13 = tmROOT，
    # variation 0 = 平方根、1 = n 次根。载体与 WPS 回存后的字节一致。
    REF_RAD_SQ = bytes.fromhex(
        '03 01 01 03 1e 0a 01 03 0d 00 00 11 01 12 83 78 00 02 86 2b 00 '
        '02 88 31 00 00 00 0a 00 00'.replace(' ', ''))

    REF_RAD_NTH = bytes.fromhex(
        '03 01 01 03 1e 0a 01 03 0d 01 00 01 02 88 33 00 00 01 12 83 79 '
        '00 00 00 0a 00 00'.replace(' ', ''))

    def test_superscript_matches_wps(self):
        body = mtef3.wrap(
            mtef3.chars('V') + mtef3.chars('=') +
            mtef3.sup(mtef3.chars('x'), mtef3.chars('2')) +
            mtef3.chars('h') + mtef3.chars('=') + mtef3.chars('24'))
        self.assertEqual(len(body), len(self.REF_SUP),
                         '总长度不一致：%d vs %d' % (len(body), len(self.REF_SUP)))
        self.assertEqual(body[28:].hex(), self.REF_SUP[28:].hex(),
                         '载体字节与 WPS 参考流不一致')

    def test_fraction_matches_wps(self):
        body = mtef3.wrap(
            mtef3.chars('h') + mtef3.chars('=') +
            mtef3.frac(mtef3.chars('24'), mtef3.chars('4')) +
            mtef3.chars('=') + mtef3.chars('6') +
            mtef3.chars('  ') +          # 原文这里有两个空格
            mtef3.chars('(') + mtef3.chars('d') + mtef3.chars('m') +
            mtef3.chars(')'))
        self.assertEqual(len(body), len(self.REF_FRAC),
                         '总长度不一致：%d vs %d' % (len(body), len(self.REF_FRAC)))
        self.assertEqual(body[28:].hex(), self.REF_FRAC[28:].hex(),
                         '载体字节与 WPS 参考流不一致')

    def test_square_root_matches_wps(self):
        # √(x+1)：WPS 读入本编码后回存，载体字节完全一致
        body = mtef3.wrap(
            mtef3.rad(mtef3.chars('x') + mtef3.chars('+') + mtef3.chars('1')))
        self.assertEqual(body[28:].hex(), self.REF_RAD_SQ.hex(),
                         '平方根载体字节与 WPS 参考流不一致')

    def test_nth_root_matches_wps(self):
        # ∛y：variation 1
        body = mtef3.wrap(
            mtef3.rad(mtef3.chars('y'), mtef3.chars('3')))
        self.assertEqual(body[28:].hex(), self.REF_RAD_NTH.hex(),
                         'n 次根载体字节与 WPS 参考流不一致')

    def test_header_layout(self):
        blob = mtef3.wrap(b'')
        hdr = struct.unpack('<IHHIIIII', blob[:28])
        self.assertEqual(hdr[0], 28, 'cbHdr')
        self.assertEqual(hdr[1], 2, 'versionHi')
        self.assertEqual(hdr[2], 0xC310, 'clip format')
        self.assertEqual(hdr[3], len(blob) - 28, 'mtef 长度')
        self.assertEqual(blob[28:33].hex(), '030101031e', '版本头')


if __name__ == '__main__':
    unittest.main()
