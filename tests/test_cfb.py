# -*- coding: utf-8 -*-
"""CFB(OLE2) 容器的往返测试。

只支持"所有流都走 mini stream"这一形态——公式流的三个流加起来不到 200 字节，
没必要为通用性买单。谁要把这里扩成支持常规 FAT 链，先把这几个用例跑过。
"""
import os
import struct
import sys
import unittest

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, 'scripts'))

import cfb

COMPOBJ = bytes.fromhex('0100feff030a0000ffffffff21ce0200')
OBJINFO = bytes.fromhex('000003000100')
NATIVE = bytes.fromhex('1c000000020010c3' + '00' * 20)


class TestRoundTrip(unittest.TestCase):
    def setUp(self):
        self.streams = {'\x01CompObj': COMPOBJ,
                        '\x03ObjInfo': OBJINFO,
                        'Equation Native': NATIVE}

    def test_roundtrip_preserves_bytes(self):
        blob = cfb.cfb_write(self.streams,
                             order=['\x01CompObj', '\x03ObjInfo',
                                    'Equation Native'])
        back, root = cfb.cfb_read(blob)
        for name, data in self.streams.items():
            self.assertIn(name, back, '丢了流 %r' % name)
            self.assertEqual(back[name], data, '流 %r 内容不一致' % name)

    def test_magic_and_sector_size(self):
        blob = cfb.cfb_write(self.streams)
        self.assertEqual(blob[:8], bytes.fromhex('d0cf11e0a1b11ae1'),
                         'CFB 魔数')
        # 3.62 节：sector shift 9 => 512 字节扇区
        self.assertEqual(struct.unpack('<H', blob[30:32])[0], 9)
        self.assertEqual(struct.unpack('<H', blob[32:34])[0], 6,
                         'mini sector shift 必须是 6')

    def test_mini_cutoff(self):
        blob = cfb.cfb_write(self.streams)
        # 偏移 56：mini stream cutoff，固定 4096
        self.assertEqual(struct.unpack('<I', blob[56:60])[0], 4096)

    def test_no_difat_overflow(self):
        """一个 FAT 扇区装得下三个小流，DIFAT 只该有一条自引用之外的表项。"""
        blob = cfb.cfb_write(self.streams)
        num_fat = struct.unpack('<I', blob[44:48])[0]
        self.assertEqual(num_fat, 1)

    def test_empty_stream_allowed(self):
        blob = cfb.cfb_write({'Equation Native': b''})
        back, _ = cfb.cfb_read(blob)
        self.assertEqual(back['Equation Native'], b'')


if __name__ == '__main__':
    unittest.main()
