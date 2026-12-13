# -*- coding: utf-8 -*-
"""MTEF v3 编码器 —— 目标：WPS 公式 3.0 (Equation.KSEE3) 的 Equation Native 流。"""
import struct

END, LINE, CHAR, TMPL = 0, 1, 2, 3
SUB = 11
FULL = 10

fnTEXT, fnFUNCTION, fnVARIABLE, fnSYMBOL, fnNUMBER, fnSPACE = 1, 2, 3, 6, 8, 24

tmFRACT = 14
tmSCRIPT = 15   # variation: 0=sup 1=sub 2=subsup
tmROOT = 13     # variation: 0=square root 1=nth root

SYMBOLS = set('=+−-×÷·<>≤≥≠≈±∈→←⇒⇔∞′″∂∆∑∏∫√(),;:|[]%')

def typeface(ch):
    if ch == ' ':
        return fnSPACE
    if ch.isdigit():
        return fnNUMBER
    if ('a' <= ch <= 'z') or ('A' <= ch <= 'Z'):
        return fnVARIABLE
    if ch in SYMBOLS:
        return fnSYMBOL
    return fnTEXT

def char(ch):
    tf = typeface(ch)
    tag = CHAR | (0x10 if tf == fnVARIABLE else 0)
    return bytes([tag, (tf - 128) & 0xFF]) + struct.pack('<H', ord(ch))

def chars(s):
    return b''.join(char(c) for c in s)

def line(objs):
    return bytes([LINE]) + objs + bytes([END])

def nullline():
    return bytes([LINE | 0x10])

def sup(base_objs, sup_objs):
    return (base_objs + bytes([TMPL, tmSCRIPT, 0, 0]) +
            bytes([SUB]) + nullline() + line(sup_objs) + bytes([END]) + bytes([FULL]))

def sub(base_objs, sub_objs):
    return (base_objs + bytes([TMPL, tmSCRIPT, 1, 0]) +
            bytes([SUB]) + line(sub_objs) + nullline() + bytes([END]) + bytes([FULL]))

def frac(num_objs, den_objs):
    return (bytes([TMPL, tmFRACT, 0, 0]) +
            line(num_objs) + line(den_objs) + bytes([END]) + bytes([FULL]))

def rad(rad_objs, deg_objs=None):
    """平方根 / n 次根。

    模板记录后接两个参数：先「次数」行，再「被开方内容」行。
    平方根时次数为空，用 nullline() 占位（和 sup/sub 里空行的写法一致）。
    参考 mathtypejx records3：selector 13 = tmROOT，variation 0 = tvROOT_SQ、
    1 = tvROOT_NTH。
    """
    var = 0 if deg_objs is None else 1
    deg = nullline() if deg_objs is None else line(deg_objs)
    return (bytes([TMPL, tmROOT, var, 0]) +
            deg + line(rad_objs) + bytes([END]) + bytes([FULL]))

def wrap(objs):
    body = bytes([3, 1, 1, 3, 0x1E]) + bytes([FULL]) + line(objs) + bytes([END])
    hdr = struct.pack('<IHHIIIII', 28, 2, 0xC310, len(body), 0, 0, 0, 0)
    return hdr + body

if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    ref = bytes.fromhex(
        '1c000000020010c33300000000000000507b7f007c28800000000000'
        '030101 03 1e'.replace(' ', '') +
        '0a011283560002863d0012837800030f00000b11010288320000000a'
        '1283680002863d0002883200028834000000')
    mine = sup(chars('x'), chars('2'))
    built = bytes([3,1,1,3,0x1E]) + bytes([FULL]) + line(chars('V') + chars('=') + mine + chars('h') + chars('=') + chars('24')) + bytes([END])
    print('ref body len', len(ref)-28, 'mine', len(built))
    print('ref :', ref[28:].hex(' '))
    print('mine:', built.hex(' '))
    print('EQUAL' if ref[28:] == built else 'DIFF')
