#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""读控制台进程可视区文本。

必须在独立进程里跑：AttachConsole 前要 FreeConsole，会摘掉自己的控制台。
    python conread.py <pid>
"""
import ctypes
import sys

k32 = ctypes.windll.kernel32


class COORD(ctypes.Structure):
    _fields_ = [('X', ctypes.c_short), ('Y', ctypes.c_short)]


class SMALL_RECT(ctypes.Structure):
    _fields_ = [('Left', ctypes.c_short), ('Top', ctypes.c_short),
                ('Right', ctypes.c_short), ('Bottom', ctypes.c_short)]


class CONSOLE_SCREEN_BUFFER_INFO(ctypes.Structure):
    _fields_ = [('dwSize', COORD), ('dwCursorPosition', COORD),
                ('wAttributes', ctypes.c_ushort), ('srWindow', SMALL_RECT),
                ('dwMaximumWindowSize', COORD)]


def read(pid):
    k32.FreeConsole()
    if not k32.AttachConsole(pid):
        return ''
    h = k32.CreateFileW('CONOUT$', 0xC0000000, 3, None, 3, 0, None)
    if h == -1:
        k32.FreeConsole()
        return ''
    try:
        info = CONSOLE_SCREEN_BUFFER_INFO()
        if not k32.GetConsoleScreenBufferInfo(h, ctypes.byref(info)):
            return ''
        left, top = info.srWindow.Left, info.srWindow.Top
        w = info.srWindow.Right - left + 1
        hh = info.srWindow.Bottom - top + 1
        buf = ctypes.create_unicode_buffer(w * hh + 1)
        n = ctypes.c_ulong(0)
        k32.ReadConsoleOutputCharacterW(h, buf, w * hh, COORD(left, top), ctypes.byref(n))
        rows = [buf[r * w:(r + 1) * w].rstrip() for r in range(hh)]
        while rows and not rows[-1]:
            rows.pop()
        return '\n'.join(rows)
    finally:
        k32.CloseHandle(h)
        k32.FreeConsole()


def main():
    if len(sys.argv) < 2:
        sys.exit('用法: python conread.py <pid>')
    txt = read(int(sys.argv[1]))
    sys.stdout.buffer.write(txt.encode('utf-8', 'replace'))
    sys.stdout.buffer.flush()


if __name__ == '__main__':
    main()
