"""Підтримка українського тексту у класичній консолі Windows."""

import os
import sys


def prepare_console():
    """За можливості замінити растровий шрифт лише в поточній консолі."""
    if os.name != "nt" or not sys.stdout or not sys.stdout.isatty():
        return
    try:
        import ctypes as ct
        import msvcrt
        from ctypes import wintypes as wt

        class FontInfo(ct.Structure):
            _fields_ = [
                ("cbSize", wt.ULONG),
                ("nFont", wt.DWORD),
                ("width", wt.SHORT),
                ("height", wt.SHORT),
                ("FontFamily", wt.UINT),
                ("FontWeight", wt.UINT),
                ("FaceName", wt.WCHAR * 32),
            ]

        kernel = ct.WinDLL("kernel32", use_last_error=True)
        get_font = kernel.GetCurrentConsoleFontEx
        set_font = kernel.SetCurrentConsoleFontEx
        for function in (get_font, set_font):
            function.argtypes = [wt.HANDLE, wt.BOOL, ct.POINTER(FontInfo)]
            function.restype = wt.BOOL

        handle = msvcrt.get_osfhandle(sys.stdout.fileno())
        font = FontInfo(cbSize=ct.sizeof(FontInfo))
        if not get_font(handle, False, ct.byref(font)):
            return
        if font.FontFamily & 0x04:  # TMPF_TRUETYPE
            return
        font.nFont = 0
        font.width = 0
        font.height = max(16, font.height)
        font.FontFamily = 0x36  # FF_MODERN, TrueType, fixed pitch
        font.FontWeight = 400
        font.FaceName = "Consolas"
        if not set_font(handle, False, ct.byref(font)):
            print("Console font: select Consolas in Properties > Font.", file=sys.stderr)
    except (AttributeError, ImportError, OSError, ValueError):
        # Відсутність класичної консолі не повинна заважати запуску.
        return


if __name__ == "__main__":
    prepare_console()
    print("Українська мова — і І ї Ї є Є ґ Ґ")
    print("Звірка виписок · Касові видатки ІД · Збігів 6")
    print("Якщо замість літер видно знаки питання, виберіть шрифт Consolas.")
