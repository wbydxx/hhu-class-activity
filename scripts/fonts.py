# -*- coding: utf-8 -*-
"""字体探测与回退：保证任何机器上都能落到一个真实存在的字体。"""
import ctypes
from ctypes import wintypes

FALLBACKS = {
    "方正小标宋简体": ["方正小标宋_GBK", "方正小标宋简体", "华文中宋", "宋体"],
    "仿宋_GB2312": ["仿宋_GB2312", "仿宋", "华文仿宋", "宋体"],
    "楷体_GB2312": ["楷体_GB2312", "楷体", "华文楷体", "宋体"],
    "黑体": ["黑体", "SimHei", "微软雅黑", "宋体"],
    "宋体": ["宋体", "SimSun", "新宋体"],
}


def _enum_font_names():
    """用 GDI EnumerateFontFamiliesW 拿到系统真实字体名（含中文名）。"""
    names = set()
    try:
        gdi32 = ctypes.WinDLL("gdi32")
        user32 = ctypes.WinDLL("user32")
        hdc = user32.GetDC(None)

        LF_FACESIZE = 32

        class LOGFONTW(ctypes.Structure):
            _fields_ = [
                ("lfHeight", wintypes.LONG), ("lfWidth", wintypes.LONG),
                ("lfEscapement", wintypes.LONG), ("lfOrientation", wintypes.LONG),
                ("lfWeight", wintypes.LONG), ("lfItalic", wintypes.BYTE),
                ("lfUnderline", wintypes.BYTE), ("lfStrikeOut", wintypes.BYTE),
                ("lfCharSet", wintypes.BYTE), ("lfOutPrecision", wintypes.BYTE),
                ("lfClipPrecision", wintypes.BYTE), ("lfQuality", wintypes.BYTE),
                ("lfPitchAndFamily", wintypes.BYTE),
                ("lfFaceName", wintypes.WCHAR * LF_FACESIZE),
            ]

        class ENUMLOGFONTEXW(ctypes.Structure):
            _fields_ = [
                ("elfLogFont", LOGFONTW),
                ("elfFullName", wintypes.WCHAR * 64),
                ("elfStyle", wintypes.WCHAR * 32),
                ("elfScript", wintypes.WCHAR * 32),
            ]

        FONT_ENUMPROC = ctypes.WINFUNCTYPE(
            ctypes.c_int, ctypes.POINTER(ENUMLOGFONTEXW), ctypes.c_void_p,
            wintypes.DWORD, wintypes.LPARAM)

        def cb(lpelfe, lpntme, fonttype, lparam):
            try:
                names.add(lpelfe.contents.elfLogFont.lfFaceName)
            except Exception:
                pass
            return 1

        lf = LOGFONTW()
        lf.lfCharSet = 0x86  # GB2312_CHARSET
        lf.lfFaceName = ""
        gdi32.EnumFontFamiliesExW(hdc, ctypes.byref(lf), FONT_ENUMPROC(cb), 0, 0)
        user32.ReleaseDC(None, hdc)
    except Exception:
        pass
    # 兜底：读字体目录
    try:
        import os
        d = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        for f in os.listdir(d):
            names.add(os.path.splitext(f)[0])
    except Exception:
        pass
    return names


_CACHE = None

# 字体声明策略：
#   "spec"  —— 一律写规范要求的字体名（方正小标宋简体 / 仿宋_GB2312 / 楷体_GB2312）。
#              文件本身合规，换到装了这些字体的机器（学院、打印店、WPS 正式版）完全正确；
#              本机缺字时由 Word/WPS 自动替换显示。
#   "local" —— 写本机真实存在的字体（缺 GB2312 版时退到仿宋/楷体/华文中宋），
#              本机预览所见即所得，但文件字体名不合规。
_MODE = "spec"


def set_mode(mode):
    global _MODE
    if mode in ("spec", "local"):
        _MODE = mode
    return _MODE


def mode():
    return _MODE


def pick(name):
    """按当前策略给出要写进 docx 的字体名。"""
    if _MODE == "local":
        return resolve(name)[0]
    return name


def missing():
    """规范要求但本机未安装的字体（用于提示，不影响生成）。"""
    av = available()
    return [n for n in ("方正小标宋简体", "仿宋_GB2312", "楷体_GB2312")
            if n not in av]


def available():
    global _CACHE
    if _CACHE is None:
        _CACHE = _enum_font_names()
    return _CACHE


def resolve(name):
    """返回本机可用的字体名；找不到时按 fallback 链退化。"""
    av = available()
    chain = FALLBACKS.get(name, [name])
    for cand in chain:
        if cand in av:
            return cand, (cand != name)
    # 模糊匹配：忽略大小写
    low = {a.lower(): a for a in av}
    for cand in chain:
        if cand.lower() in low:
            return low[cand.lower()], (cand != name)
    return "宋体" if "宋体" in av else "SimSun", True


def report():
    lines = []
    for want in FALLBACKS:
        got, changed = resolve(want)
        lines.append(f"{want} -> {got}" + ("  [回退]" if changed else ""))
    return "\n".join(lines)


if __name__ == "__main__":
    print(report())
