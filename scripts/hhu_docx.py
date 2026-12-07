# -*- coding: utf-8 -*-
"""班级活动材料 —— 排版引擎（策划书 / 活动总结 / 会议纪要）

内容与排版分离：调用方只提供结构化内容（dict），本模块负责一切格式细节。

两种版式：
  official  公文版（默认）—— 正文严格按《公文格式设置规范》/ GB/T 9704-2012：
                              标题 2 号方正小标宋；正文 3 号仿宋_GB2312；
                              一级标题 3 号黑体、二级 3 号楷体、三级四级同正文；
                              行距固定 28 磅且不许标点溢出；两端对齐；
                              数字 Times New Roman；
                              附件「附件：」全角冒号 + 左空二字 + 名称后无标点；
                              发文机关署名距正文末行 3 个空行、居中编排
  plan      策划书版 —— 与学院既有策划书成品实测一致（宋体五号 10.5pt、单倍行距）

两种布局：
  cover     封面 + 目录 + 正文（策划书体裁，学院惯例）
  plain     纯公文：首页即标题 + 正文，无封面无目录
"""
import os
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_LINE_SPACING,
                            WD_TAB_ALIGNMENT, WD_TAB_LEADER)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fonts as fontmod  # noqa: E402

CN_DIGITS = ["〇", "一", "二", "三", "四", "五", "六", "七", "八", "九"]


def cn_section(n):
    """章节序数（1 起）：一…九、十、十一…；超 99 报错。"""
    if n <= 0:
        raise ValueError(n)
    if n < 10:
        return CN_DIGITS[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + CN_DIGITS[n - 10]
    if n % 10 == 0:
        return CN_DIGITS[n // 10] + "十"
    if n < 100:
        return CN_DIGITS[n // 10] + "十" + CN_DIGITS[n % 10]
    raise ValueError(n)

CONTENT_W = 21.0 - 3.17 * 2          # 版心宽 14.66 cm

# GB/T 9704-2012 版心：156 × 225 mm → 上白边 37mm，左白边 28mm
GOV_MARGIN = dict(top=3.7, bottom=3.5, left=2.8, right=2.6)


# ---------------------------------------------------------------- 工具函数
def cn_year(y):
    return "".join(CN_DIGITS[int(c)] for c in str(y))


def cn_month(m):
    m = int(m)
    if m < 10:
        return CN_DIGITS[m]
    if m == 10:
        return "十"
    if m < 20:
        return "十" + CN_DIGITS[m - 10]
    return CN_DIGITS[m // 10] + "十" + (CN_DIGITS[m % 10] if m % 10 else "")


def build_date_cn(y, m):
    return f"{cn_year(y)}年{cn_month(m)}月"


def build_date_arabic(y, m, d):
    """成文日期：GB/T 9704 要求用阿拉伯数字标全年月日。"""
    return f"{int(y)}年{int(m)}月{int(d)}日"


def _set_rfonts(rpr, ea, ascii_font="Times New Roman"):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:eastAsia"), ea)
    rf.set(qn("w:cs"), ascii_font)


def style_run(run, ea, size, bold=False, ascii_font="Times New Roman"):
    """中文字体 + 西文/数字走 Times New Roman（公文规范第五条）。"""
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = ascii_font
    rpr = run._element.get_or_add_rPr()
    _set_rfonts(rpr, ea, ascii_font)


# CT_PPr 子元素顺序（ECMA-376 §17.3.1.26）。pPr 与 settings 一样是
# 「有顺序」的复合类型：顺序写错，Word/WPS 会把整段属性判为非法并丢弃，
# 表现为「行距没生效」「标点照样溢出」「缩进不见了」。所有手写属性都走
# _ppr_set() 按此表插入。
_PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]


def _ppr_set(p, tag, **attrs):
    """在段落 pPr 里按 schema 顺序写/建 tag 元素，并设置属性。

    attrs 用 OOXML 本地名（如 firstLine、firstLineChars），自动补 w: 前缀。
    """
    pPr = p._p.get_or_add_pPr()
    el = pPr.find(qn(f"w:{tag}"))
    if el is None:
        el = OxmlElement(f"w:{tag}")
        try:
            idx = _PPR_ORDER.index(tag)
        except ValueError:
            pPr.append(el)
        else:
            placed = False
            for later in _PPR_ORDER[idx + 1:]:
                ref = pPr.find(qn(f"w:{later}"))
                if ref is not None:
                    ref.addprevious(el)
                    placed = True
                    break
            if not placed:
                pPr.append(el)
    for k, v in attrs.items():
        el.set(qn(f"w:{k}"), str(v))
    return el


def set_first_line_chars(p, chars=2, size_pt=16.0):
    """首行缩进按「字符」写：必须同时给 firstLineChars，否则换字号会错位。"""
    _ppr_set(p, "ind",
             firstLine=int(round(size_pt * chars * 20)),
             firstLineChars=int(chars * 100))


def set_no_punct_overflow(p):
    """不允许标点溢出（规范第六条）。Word 默认允许，须显式关闭。"""
    _ppr_set(p, "overflowPunct", val="0")


def set_snap_to_grid(p, val="0"):
    """既有文档网格时不吸附到网格，保证固定 28 磅行距精确生效。"""
    _ppr_set(p, "snapToGrid", val=val)


def set_keep_next(p, on=True):
    _ppr_set(p, "keepNext", val="1" if on else "0")


def add_page_field(paragraph, ea, size=9):
    run = paragraph.add_run()
    style_run(run, ea, size)
    r = run._r
    f1 = OxmlElement("w:fldChar")
    f1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE  \\* MERGEFORMAT "
    f2 = OxmlElement("w:fldChar")
    f2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "1"
    f3 = OxmlElement("w:fldChar")
    f3.set(qn("w:fldCharType"), "end")
    for e in (f1, instr, f2, t, f3):
        r.append(e)


def restart_page_numbering(section, start=1):
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    e = OxmlElement("w:pgNumType")
    e.set(qn("w:start"), str(start))
    sectPr.append(e)


# CT_Settings 的子元素顺序（ECMA-376）。settings.xml 对顺序敏感，
# 插错位置会让 Word/WPS 丢掉整份设置，插入时按此表寻找正确的前置节点。
_SETTINGS_ORDER = [
    "writeProtection", "view", "zoom", "removePersonalInformation",
    "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape",
    "printPostScriptOverText", "printFractionalCharacterWidth",
    "printFormsData", "embedTrueTypeFonts", "embedSystemFonts",
    "saveSubsetFonts", "saveFormsData", "mirrorMargins",
    "alignBordersAndEdges", "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors",
    "hideGrammaticalErrors", "activeWritingStyle", "proofState",
    "formsDesign", "attachedTemplate", "linkStyles",
    "stylePaneFormatFilter", "stylePaneSortMethod", "documentType",
    "mailMerge", "revisionView", "trackChanges", "doNotTrackMoves",
    "doNotTrackFormatting", "documentProtection", "autoFormatOverride",
    "styleLockTheme", "styleLockQFSet", "defaultTabStop", "autoHyphenation",
    "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps",
    "showEnvelope", "summaryLength", "clickAndTypeStyle",
    "defaultTableStyle", "evenAndOddHeaders", "bookFoldRevPrinting",
    "bookFoldPrinting", "bookFoldPrintingSheets", "drawingGridVerticalSpacing",
    "drawingGridVerticalOrigin", "drawingGridHorizontalSpacing",
    "drawingGridHorizontalOrigin", "doNotUseMarginsForDrawingGridOrigin",
    "drawingGridHorizontalOrigin Page", "compat",
]


def insert_ordered(settings, el, tag):
    """按 CT_Settings 顺序插入 el(tag)：落在「第一个已存在且顺序更靠后」的兄弟之前。"""
    try:
        idx = _SETTINGS_ORDER.index(tag)
    except ValueError:
        settings.append(el)
        return
    for later in _SETTINGS_ORDER[idx + 1:]:
        ref = settings.find(qn(f"w:{later}"))
        if ref is not None:
            ref.addprevious(el)
            return
    settings.append(el)


def set_setting(doc, tag, val=None):
    """往 w:settings 里插入开关元素，位置按 schema 校正。"""
    settings = doc.settings.element
    if settings.find(qn(f"w:{tag}")) is not None:
        return
    e = OxmlElement(f"w:{tag}")
    if val is not None:
        e.set(qn("w:val"), str(val))
    insert_ordered(settings, e, tag)


def set_compat_flag(doc, tag):
    """往 w:settings/w:compat 里加兼容性开关（如 overflowPunct）。"""
    set_setting(doc, "compat")
    compat = doc.settings.element.find(qn("w:compat"))
    if compat is not None and compat.find(qn(f"w:{tag}")) is None:
        compat.append(OxmlElement(f"w:{tag}"))


def set_even_odd_headers(doc):
    """启用奇偶页不同的页眉页脚（GB 页码要求的单页居右、双页居左）。"""
    set_setting(doc, "evenAndOddHeaders")


def set_global_punct_rules(doc):
    """文档级中文版式（规范第五、六条的兜底）：
    overflowPunct=0 标点不得溢出边界；autoSpaceDE/DN=0 中西文、中数字之间
    不自动加空格，保证「34人」「第二课堂平台」紧贴。"""
    for t in ("overflowPunct", "autoSpaceDE", "autoSpaceDN"):
        set_compat_flag(doc, t)


def set_doc_grid(doc, line_pitch=312, style="plan"):
    g0 = None
    for s in doc.sections:
        g = s._sectPr.find(qn("w:docGrid"))
        if g is None:
            g = OxmlElement("w:docGrid")
            s._sectPr.append(g)
        if g0 is None:
            g0 = g
        # 公文版按 28 磅行距换算：28pt = 28*20 = 560 twips
        pitch = 560 if style == "official" else line_pitch
        g.set(qn("w:type"), "lines")
        g.set(qn("w:linePitch"), str(pitch))
        g.set(qn("w:charSpace"), "0")
    return g0


def page_setup(section, style="plan", gov_margin=False):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    if gov_margin:
        section.top_margin = Cm(GOV_MARGIN["top"])
        section.bottom_margin = Cm(GOV_MARGIN["bottom"])
        section.left_margin = Cm(GOV_MARGIN["left"])
        section.right_margin = Cm(GOV_MARGIN["right"])
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.4)
    else:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.17)
        section.right_margin = Cm(3.17)
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.75)
    # 公文版页脚要容纳 GB 页码（版心下边缘之下 7mm），留 1.3cm
    if style == "official" and not gov_margin:
        section.footer_distance = Cm(1.3)


def content_width_cm(gov_margin=False):
    return 15.6 if gov_margin else CONTENT_W


# ---------------------------------------------------------------- 版式参数
class Style:
    def __init__(self, name="official"):
        self.name = name
        self.f_hei = fontmod.pick("黑体")
        self.f_song = fontmod.pick("宋体")
        if name == "official":
            # 规范第二、三条规定的四个字体，一字不差地写进 docx
            self.f_body = fontmod.pick("仿宋_GB2312")
            self.f_h1 = fontmod.pick("黑体")
            self.f_h2 = fontmod.pick("楷体_GB2312")
            self.f_title = fontmod.pick("方正小标宋简体")
            self.body_size = 16.0            # 3 号
            self.line_exact = Pt(28)         # 固定 28 磅
            self.line_multiple = None
            self.para_after = 0
            self.h1_indent = True            # 各级标题左空二字
            self.h_indent = True             # 各级标题均左空二字
            self.h1_bold = self.h2_bold = self.h3_bold = False
            self.toc_size = 21.0
            self.toc_dots = True
            self.header_footer = True
        elif name == "academy":
            # 院级策划书体例：实测自《计算机学院公务摄影技能培训与摄影作品鉴赏》
            self.f_body = fontmod.resolve("宋体")[0]
            self.f_h1 = fontmod.resolve("宋体")[0]
            self.f_h2 = fontmod.resolve("宋体")[0]
            self.f_title = fontmod.resolve("黑体")[0]
            self.body_size = 14.0            # 四号
            self.line_exact = None
            self.line_multiple = 1.0
            self.para_after = 0
            self.h1_indent = False           # 标题一律顶格
            self.h_indent = False
            self.h1_bold = self.h2_bold = self.h3_bold = False
            self.toc_size = 48.0             # 「目录」宋体 48pt
            self.toc_dots = False            # 条目不标点线、不标页码
            self.header_footer = False       # 无页眉页脚
        else:
            self.f_body = fontmod.resolve("宋体")[0]
            self.f_h1 = fontmod.resolve("黑体")[0]
            self.f_h2 = fontmod.resolve("黑体")[0]
            self.f_title = fontmod.resolve("黑体")[0]
            self.body_size = 10.5            # 五号
            self.line_exact = None
            self.line_multiple = 1.0
            self.para_after = 6
            self.h1_indent = False
            self.h_indent = None             # None = 沿用 add_h* 内部默认
            self.h1_bold = self.h2_bold = self.h3_bold = True
            self.toc_size = 21.0
            self.toc_dots = True
            self.header_footer = True
        # official 补齐上面 else 未设的开关
        self.setdefault_flags()

    def setdefault_flags(self):
        for k, v in (("h_indent", True), ("h1_bold", False),
                     ("h2_bold", False), ("h3_bold", False),
                     ("toc_size", 21.0), ("toc_dots", True),
                     ("header_footer", True)):
            if not hasattr(self, k):
                setattr(self, k, v)


def _para_spacing(p, st: Style, after=None, before=0,
                  line_exact=None, line_multiple=None):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(st.para_after if after is None else after)
    if line_exact is not None:
        pf.line_spacing = line_exact
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        set_snap_to_grid(p, "0")
    else:
        pf.line_spacing = (line_multiple if line_multiple is not None
                           else st.line_multiple)


def _finish(p, st: Style, indent=True):
    """收尾：居中与否、标点溢出、网格吸附。"""
    if st.name == "official":
        set_no_punct_overflow(p)
        if st.line_exact is not None:
            set_snap_to_grid(p, "0")
    if indent:
        set_first_line_chars(p, 2, st.body_size)


def add_body(doc, text, st: Style, indent=True, space_after=None,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY, bold=False):
    p = doc.add_paragraph()
    p.alignment = align
    _para_spacing(p, st, space_after, line_exact=st.line_exact,
                  line_multiple=st.line_multiple)
    _finish(p, st, indent)
    style_run(p.add_run(text), st.f_body, st.body_size, bold=bold)
    return p


import re

# 规范第三条：层次序数依次为「一、」「（一）」「1.」「（1）」。# 手写稿里常见的异体写法这里统一订正，保证产成品合规。
_RE_L2_PAREN = re.compile(r"^\s*\(\s*([一二三四五六七八九十百]+)\s*\)")
_RE_L3_FULLW = re.compile(r"^\s*(\d{1,2})\s*[．。]\s*")
_RE_L3_HALF = re.compile(r"^\s*(\d{1,2})\.\s*(?![0-9])")
_RE_L4_PAREN = re.compile(r"^\s*\(\s*(\d{1,2})\s*\)")


def normalize_ordinal(text: str) -> str:
    """把 (一)／1．／（1 这类手写序号订正成规范要求的 （一）／1. ／（1）。

    只在 official 版式下调用。每条正则都加了长度与后随字符限制，
    所以「2026年」「3.14」「(参见附录)」这类正常文本不会被误伤。
    """
    if not text:
        return text
    t = text
    m = _RE_L2_PAREN.match(t)
    if m:
        return "（" + m.group(1) + "）" + t[m.end():]
    m = _RE_L4_PAREN.match(t)
    if m:
        return "（" + m.group(1) + "）" + t[m.end():]
    m = _RE_L3_FULLW.match(t)
    if m:
        return m.group(1) + ".\u00a0" + t[m.end():]
    m = _RE_L3_HALF.match(t)
    if m:
        return m.group(1) + ".\u00a0" + t[m.end():]
    return t


H2_MAX_CHARS = 20      # 二级标题「（一）××」的限长（含标点），超了就拆


def split_heading_body(text, limit=H2_MAX_CHARS):
    """把「前期准备。提前一周在班级群发布方案……」这类长句切成（短标题, 正文）。

    「（一）」是层次标题而不是段落：公文里它应当只有「前期准备」四个字，
    后面另起正文段。写作者常把整句话塞进标题，结果半页楷体、
    与正文的仿宋分不开。这里在限长内找第一个句读切开：
    标题留楷体，切下来的句子回正文用仿宋，字体层次自然分明。
    """
    t = (text or "").strip()
    if len(t) <= limit:
        return t, ""
    for stop in ("。", "；", "！", "？"):
        for i, ch in enumerate(t[:limit + 1]):
            if ch == stop and i >= 4:
                return t[:i].strip("，、, "), t[i + 1:].strip()
    for i, ch in enumerate(t[:limit + 1]):
        if ch in "，、,：:" and i >= 4:
            return t[:i].strip(), t[i + 1:].strip()
    return t, ""


def add_h1(doc, text, st: Style):
    """一级标题「一、」：
    official 3 号黑体左空二字；academy 宋体四号与正文同规格顶格；plan 黑体加粗顶格。"""
    if st.name == "official":
        text = normalize_ordinal(text)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if st.name == "official":
        _para_spacing(p, st, 0, 0, line_exact=st.line_exact)
        _finish(p, st, st.h1_indent)
        # 标题不得孤零零落在页脚：与下一段同页
        p.paragraph_format.keep_with_next = True
        style_run(p.add_run(text), st.f_h1, st.body_size, bold=False)
    elif st.name == "academy":
        _para_spacing(p, st, 0, 0, line_multiple=1.0)
        _finish(p, st, st.h_indent)
        style_run(p.add_run(text), st.f_h1, st.body_size, bold=st.h1_bold)
    else:
        _para_spacing(p, st, 0, 6, line_multiple=1.0)
        _finish(p, st, False)
        style_run(p.add_run(text), st.f_h1, st.body_size, bold=True)
    return p


def add_h2(doc, text, st: Style):
    """二级标题「（一）」：    official 3 号楷体左空二字；academy 与正文同规格不缩进。"""
    if st.name == "official":
        text = normalize_ordinal(text)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if st.name == "official":
        _para_spacing(p, st, 0, 0, line_exact=st.line_exact)
        _finish(p, st, st.h1_indent)
        p.paragraph_format.keep_with_next = True
        style_run(p.add_run(text), st.f_h2, st.body_size)
    elif st.name == "academy":
        _para_spacing(p, st, 0, 0, line_multiple=1.0)
        _finish(p, st, st.h_indent)
        style_run(p.add_run(text), st.f_h2, st.body_size, bold=st.h2_bold)
    else:
        _para_spacing(p, st, 0, 3, line_multiple=1.0)
        _finish(p, st, True)
        style_run(p.add_run(text), st.f_h2, st.body_size, bold=True)
    return p


def add_h3(doc, text, st: Style):
    """三级标题「1.」：公文规范要求与正文同为 3 号仿宋_GB2312。"""
    if st.name == "official":
        text = normalize_ordinal(text)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if st.name == "official":
        _para_spacing(p, st, 0, 0, line_exact=st.line_exact)
        _finish(p, st, True)
        style_run(p.add_run(text), st.f_body, st.body_size)
    elif st.name == "academy":
        _para_spacing(p, st, 0, 0, line_multiple=1.0)
        _finish(p, st, st.h_indent)
        style_run(p.add_run(text), st.f_h1, st.body_size, bold=st.h3_bold)
    else:
        _para_spacing(p, st, 0, 3, line_multiple=1.0)
        _finish(p, st, True)
        style_run(p.add_run(text), st.f_h1, st.body_size, bold=True)
    return p


# ---------------------------------------------------------------- 目录
TOC_SIZE = 14.0


def build_toc(doc, entries, st: Style):
    """目录。academy 版式按院级样例：「目录」宋体 48pt，条目不标点线不标页码。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(18 if st.toc_dots else 12)
    style_run(p.add_run("目  录" if st.toc_dots else "目录"),
              st.f_hei if st.toc_dots else st.f_song,
              st.toc_size, bold=True)

    tab_w = content_width_cm(False)
    for title, page in entries:
        q = doc.add_paragraph()
        qf = q.paragraph_format
        q.alignment = WD_ALIGN_PARAGRAPH.LEFT
        qf.left_indent = Cm(0.4 if st.toc_dots else 0)
        qf.space_before = Pt(0)
        qf.space_after = Pt(9 if st.toc_dots else 6)
        qf.line_spacing = 1.5 if st.toc_dots else 1.0
        if st.toc_dots:
            qf.tab_stops.add_tab_stop(Cm(tab_w - 0.08),
                                      WD_TAB_ALIGNMENT.RIGHT,
                                      WD_TAB_LEADER.DOTS)
        style_run(q.add_run(title), st.f_song, TOC_SIZE)
        if st.toc_dots:
            style_run(q.add_run("\t"), st.f_song, TOC_SIZE)
            style_run(q.add_run(str(page) if page else ""), st.f_song, TOC_SIZE)


# ---------------------------------------------------------------- 封面
def _est_width(text, size_pt):
    """粗估单行排版宽度（pt）：中文按 1em、ASCII 按 0.52em。

    只用来判断「这一行会不会顶满版心」，不需要像素级精确。
    """
    return sum(size_pt * (0.52 if ord(ch) < 128 else 1.0) for ch in text)


def _png_ratio(path):
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.width / float(im.height)
    except Exception:
        return 1950 / 822.0


# 内置标识：默认只用「校徽 + 校名」，不含任何学院名，换学校也能直接用。
DEFAULT_LOGO = "logos/school.png"
DEFAULT_LOGO_WIDTH = 0.62        # 占版心宽的比例


def logo_target(meta, assets_dir):
    """解析封面标识 -> (图片路径 or None, 宽度占版心比例)。

    优先级：build_plan 解析好的 logo_path（档案决定）> 旧写法 meta["logo"]
    （文件名，兼容老 content.json）> 内置校名版。找不到文件时返回 None，
    封面自动留白，不中断生成——缺素材要能降级出稿。
    """
    explicit = meta.get("logo_path")
    if "logo_path" in meta:
        # build_plan 已按档案解析过：空字符串表示「明确不放图」，
        # 不能回落到内置图，否则用户选了「不要标识」还会冒出来一张校徽。
        if explicit and os.path.exists(str(explicit)):
            try:
                width = float(meta.get("logo_width") or DEFAULT_LOGO_WIDTH)
            except (TypeError, ValueError):
                width = DEFAULT_LOGO_WIDTH
            return str(explicit), width
        return None, 0.0

    name = meta.get("logo")
    if name:
        p = str(name)
        if os.path.isabs(p):
            return (p, DEFAULT_LOGO_WIDTH) if os.path.exists(p) else (None, 0.0)
        for cand in (os.path.join(assets_dir, p),
                     os.path.join(assets_dir, "logos", p)):
            if os.path.exists(cand):
                try:
                    width = float(meta.get("logo_width") or 0.0)
                except (TypeError, ValueError):
                    width = 0.0
                return cand, width or DEFAULT_LOGO_WIDTH

    fallback = os.path.join(assets_dir, DEFAULT_LOGO)
    if os.path.exists(fallback):
        return fallback, DEFAULT_LOGO_WIDTH
    return None, 0.0


def _cover_sizes(st):
    """院级体例一律黑体、字更大更沉（测绘自《公务摄影技能培训》封面）。"""
    if getattr(st, "name", "") == "academy":
        return dict(unit=26, title=24, book=26, meta=15, date=15), st.f_hei
    # official：标题按规范第一条取 2 号（22pt），字体为方正小标宋简体
    title = 22 if getattr(st, "name", "") == "official" else 18
    return dict(unit=20, title=title, book=30, meta=12, date=13), st.f_song


def _cover_plan(meta, st, assets_dir, page_h_cm=29.7, top_cm=2.54, bot_cm=2.54):
    """把封面各元素的实际高度算出来，再把剩余空间按权重分配给 5 个空隙。

    这样封面永远压在一页内——不再靠「压磅值—重跑—再看」的手工试凑。
    """
    S, meta_font = _cover_sizes(st)
    titles = meta.get("activity_title") or ""
    if isinstance(titles, str):
        titles = [titles] if titles else []
    has_co = bool(meta.get("co_organizer"))
    n_meta = 1 + (1 if has_co else 0)

    logo, logo_w = logo_target(meta, assets_dir)
    img_w_pt = Cm(CONTENT_W).pt * (logo_w or 1.0)
    img_h_pt = img_w_pt / _png_ratio(logo) if logo else 0.0

    LINE = 1.22
    h = {
        "unit": S["unit"] * LINE,
        "title": S["title"] * 1.30 * max(1, len(titles)),
        "book": S["book"] * 1.0 * 3,
        "meta": S["meta"] * 1.45 * n_meta,
        "date": S["date"] * LINE,
        "img": img_h_pt + 2,   # AT_LEAST 行距给 2pt 余量，避免图片被裁
    }
    fixed = sum(h.values())
    avail = (page_h_cm - top_cm - bot_cm) * 72.0 / 2.54
    # 留 3% 余量：Word / WPS 对行高的取整通常有几磅偏差，
    # 排到刚好 100% 会被顶到第二页。
    target = avail * 0.97
    weights = [1.0, 1.2, 1.4, 1.6, 0.6]      # 图前 / 图后 / 标题后 / 策划书后 / 单位后
    gap_min, gap_max = 10.0, 78.0
    spare = target - fixed
    # 空隙不够时先缩图（图的纵向占比最大），再退而收紧空隙
    if spare < sum(weights) * gap_min:
        need = sum(weights) * gap_min - spare
        new_img = max(img_h_pt * 0.72, img_h_pt - need)
        img_w_pt *= new_img / img_h_pt if img_h_pt else 1.0
        h["img"] = new_img
        fixed = sum(h.values())
        spare = target - fixed
    unit = spare / sum(weights) if spare > 0 else gap_min
    gaps = [min(gap_max, max(gap_min, unit * w)) for w in weights]
    # 钳制后若有回收的余量，按比例补到首尾两个空隙，让整块内容纵向更平衡
    left = target - fixed - sum(gaps)
    if left > 0:
        gaps[0] += left * 0.45
        gaps[4] += left * 0.55
    # 最后一道保险：无论如何不得超过目标高度
    overflow = fixed + sum(gaps) - target
    if overflow > 0:
        k = (target - fixed) / sum(gaps)
        gaps = [g * k for g in gaps]
    return dict(S=S, meta_font=meta_font, titles=titles, has_co=has_co,
                img_w_pt=img_w_pt, img_h_pt=h["img"], gaps=gaps, h=h,
                total=fixed + sum(gaps), avail=avail)


def build_cover(doc, meta, st: Style, assets_dir, box=None):
    """box=(页高cm, 上边距cm, 下边距cm)；不传按默认 29.7/2.54/2.54。"""
    plan = _cover_plan(meta, st, assets_dir, *(box or (29.7, 2.54, 2.54)))
    S = plan["S"]
    meta_font = plan["meta_font"]
    gaps = list(plan["gaps"])

    def blank(pts):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = Pt(pts)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        set_snap_to_grid(p, "0")
        return p

    def line(text, size, bold=True, font=None, line_pt=None,
             align=WD_ALIGN_PARAGRAPH.CENTER):
        p = doc.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        # 封面必须用固定行距：文档网格 linePitch 会把 30pt 的「策」撑成 56pt 高
        pf.line_spacing = Pt(line_pt or round(size * 1.22, 1))
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        set_snap_to_grid(p, "0")
        r = p.add_run(text)
        style_run(r, font or st.f_hei, size, bold=bold)
        return p

    logo, _ = logo_target(meta, assets_dir)
    blank(gaps[0])
    if logo and os.path.exists(logo):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        # 图片段落绝不能用「固定值」或「单倍」行距：WPS / Word 会按行高裁剪行内图片，
        # 实测固定值裁掉 20%、单倍裁掉 7%（校徽那半截就是这么没的）。
        # 只有「最小值(AT_LEAST)」或不设行距才完整绘制。
        p.paragraph_format.line_spacing = Pt(plan["img_h_pt"] + 2)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        set_snap_to_grid(p, "0")
        p.add_run().add_picture(logo, width=Pt(plan["img_w_pt"]))
    blank(gaps[1])

    # 班级（单位）名与活动名同字体：公文封面上一行是发文单位的上级称呼，
    # 与标题同为 2 号方正小标宋简体，只降字号，不换成宋体——否则一眼看出是两套字。
    title_font = st.f_title if st.name == "official" else st.f_hei
    unit_font = title_font if st.name == "official" else meta_font
    line(meta.get("class_name") or meta["class_full_name"], S["unit"],
         font=unit_font, line_pt=round(plan["h"]["unit"], 1))
    # 活动名首行居中；第二行起是副标题（主题、题解），右对齐排，不再居中顶满——
    # 否则两行等宽、字号又大，看起来像一句话被硬折开，而不是「主题 + 副题」。
    # meta["title_align"] = "center" 时全部居中（有些活动希望标题整块居中）。
    sub_align = (WD_ALIGN_PARAGRAPH.CENTER
                 if meta.get("title_align") == "center"
                 else WD_ALIGN_PARAGRAPH.RIGHT)
    for i, t in enumerate(plan["titles"]):
        line(t, S["title"], font=title_font,
             line_pt=round(S["title"] * 1.30, 1),
             align=(WD_ALIGN_PARAGRAPH.CENTER if i == 0 else sub_align))
    blank(gaps[2])
    for ch in ("策", "划", "书"):
        p = line(ch, S["book"], line_pt=round(S["book"] * 1.0, 1))
        e = OxmlElement("w:spacing")
        e.set(qn("w:val"), str(int(5 * 20)))
        p.runs[-1]._element.get_or_add_rPr().append(e)
    blank(gaps[3])
    # 主办／承办单位写全称时常常一行顶满版心（「示例大学计算机学院」+
    # 「2026级软件工程1班团支部」约 27 字），硬挤会顶到页边、也可能被折成两行。
    # 这里按字数估宽，超出版心 92% 就等比降字号，两行取同一个字号保持齐整。
    org_lines = []
    _unit = meta.get("organizer") or meta["class_full_name"]
    org_lines.append(f"{meta.get('organizer_label', '主办单位')}：{_unit}")
    _co = meta.get("co_organizer")
    if _co:
        org_lines.append(f"{meta.get('co_organizer_label', '承办单位')}：{_co}")
    meta_size = S["meta"]
    widest = max(_est_width(t, meta_size) for t in org_lines)
    limit = Cm(CONTENT_W).pt * 0.92
    if widest > limit:
        meta_size = round(max(9.0, meta_size * limit / widest), 1)
    for t in org_lines:
        line(t, meta_size, font=meta_font,
             line_pt=round(meta_size * 1.45, 1))
    blank(gaps[4])
    line(meta["date_cn"], S["date"], line_pt=round(S["date"] * 1.22, 1))


# ---------------------------------------------------------------- 公文标题
def _split_gov_title(title, width=20):
    """公文标题两行内换行：优先落在词意断点上，否则均分。"""
    t = (title or "").strip()
    if len(t) <= width:
        return [t] if t else [""]
    cands = []
    for token in ("关于", "的", "·", "，", "、", " "):
        start = 0
        while True:
            i = t.find(token, start)
            if i < 0:
                break
            cut = i + len(token)
            if 8 <= cut <= len(t) - 6:
                cands.append(cut)
            start = i + 1
    if cands:
        target = min(width, len(t) // 2 + 2)
        cands.sort(key=lambda c: (abs(c - target), 0 if c <= width else 1))
        cut = cands[0]
        return [t[:cut], t[cut:]]
    mid = (len(t) + 1) // 2
    return [t[:mid], t[mid:]]


def build_gov_title(doc, meta, st: Style):
    """2 号方正小标宋简体居中标题（规范第一条）。过长分两行。

    换行优先落在「关于 / 的 / ·」这类词意断点上（规范要求回行时词意完整），
    找不到断点才按字数均分——否则会把「筹备会议纪要」从中间劈开。
    """
    title = meta.get("gov_title") or meta.get("activity_title_str") \
        or meta.get("class_full_name", "活动策划书")
    lines = meta.get("gov_title_lines")
    if not lines:
        lines = _split_gov_title(title)
    for i, t in enumerate(lines):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0 if i < len(lines) - 1 else 12)
        pf.line_spacing = Pt(32)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        set_no_punct_overflow(p)
        style_run(p.add_run(t), st.f_title, 22.0)


# ---------------------------------------------------------------- 表格
def add_table(doc, blk, st: Style):
    """公文表格：表头加粗居中，正文单元格仿宋，单线边框。
    blk: {header:[..], rows:[[..]], widths:[%], size:pt, align:...}"""
    header = blk.get("header")
    rows = blk.get("rows", [])
    ncol = len(header or rows[0])
    table = doc.add_table(rows=0, cols=ncol)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    # 公文表格正文仍用 3 号仿宋（规范：附件为 3 号仿宋_GB2312），
    # 只有列数多到排不下时才按 cols_hint 缩字号。
    body_font = st.f_body if st.name == "official" else st.f_song
    head_font = st.f_h1 if st.name == "official" else st.f_hei
    size = blk.get("size")
    if size is None:
        size = st.body_size if st.name == "official" else \
            (14.0 if st.name == "academy" else 12.0)
        if blk.get("compact_size") and ncol >= 3:
            size = min(size, blk["compact_size"])

    # 表单类表格（签到表、计票表）行数多，用 tight 收紧行高，避免整表跨页
    tight = bool(blk.get("tight"))
    pad = Pt(1) if tight else Pt(2)

    def _fill(cells, texts, bold=False, font=None):
        for c, txt in zip(cells, texts):
            c.text = ""
            p = c.paragraphs[0]
            pf = p.paragraph_format
            pf.space_before = pad
            pf.space_after = pad
            if st.name == "official":
                pf.line_spacing = Pt(size * (1.18 if tight else 1.5))
                pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            else:
                pf.line_spacing = 1.0
            p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if bold
                           else WD_ALIGN_PARAGRAPH.LEFT)
            style_run(p.add_run(str(txt)), font or body_font, size, bold=bold)

    if header:
        _fill(table.add_row().cells, header, bold=True, font=head_font)
    for r in rows:
        _fill(table.add_row().cells, list(r) + [""] * (ncol - len(r)))

    # 表格宽度：按 widths 百分比分配整版心宽。
    # 只设 cell.width 是不够的——Word/WPS 按 tblGrid/gridCol 排版，
    # 网格没改就还是等分列宽（这里踩过：5 列全被拉成 83.1pt）。
    total = content_width_cm(False)
    widths = blk.get("widths")
    if not widths:
        widths = [100.0 / ncol] * ncol
    s = sum(widths)
    widths = [w / s * 100 for w in widths]
    cols_cm = [total * w / 100 for w in widths]

    tbl = table._tbl
    tblPr = tbl.tblPr
    # 表宽钉死 + 固定布局，避免 WPS 按内容自适应回头覆盖列宽
    for tag in ("w:tblW", "w:tblLayout"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(total * 567)))       # cm → twips（1cm≈567twips）
    tblPr.append(tblW)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    for i, col in enumerate(table.columns):
        col.width = Cm(cols_cm[i])                   # 写 gridCol
    for row in table.rows:
        for i, c in enumerate(row.cells):
            if i < len(cols_cm):
                c.width = Cm(cols_cm[i])             # 再写 tcW

    _set_table_borders(table)
    return table


def _set_table_borders(table, sz=4):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        borders.append(e)
    tblPr.append(borders)


# ---------------------------------------------------------------- 附件说明
def build_attachments(doc, meta, st: Style):
    """规范第九条：正文下空一行，左空二字，「附件」后全角冒号 + 名称，名称后不标点。

    多个附件按 GB/T 9704 用阿拉伯数字编顺序号（附件：1. ××），
    续行用悬挂缩进与上一行附件名称首字对齐。
    """
    items = meta.get("attachments") or []
    if not items:
        return
    names = [t for t, _ in attachment_items(meta)]
    gap = doc.add_paragraph()
    gap.paragraph_format.space_before = Pt(0)
    gap.paragraph_format.space_after = Pt(0)
    gap.paragraph_format.line_spacing = st.line_exact or Pt(st.body_size * 1.8)
    gap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

    two_chars = st.body_size * 2
    # 「附件：」三个字；多附件时续行要把这 3 字空出来，才能和 1. 对齐
    head_chars = 3          # 「附件：」三个字
    multi = len(items) > 1  # 多个附件才编顺序号

    for i, raw in enumerate(names):
        name = str(raw).rstrip("。；，、；: ：")
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if st.line_exact is not None:
            p.paragraph_format.line_spacing = st.line_exact
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            set_no_punct_overflow(p)
        # 规范第九条：左空二字。第一行从二字处起排，不能给 firstLine 正值，
        # 否则首行会缩进四字。
        if multi and i > 0:
            # 续行：整体再右移「附件：」三字，让 2. 与上一行的 1. 对齐
            p.paragraph_format.left_indent = Pt(two_chars + head_chars * st.body_size)
            p.paragraph_format.first_line_indent = Pt(0)
            text = f"{i + 1}. {name}" if st.name == "official" else f"{i + 1}．{name}"
        else:
            p.paragraph_format.left_indent = Pt(two_chars)
            p.paragraph_format.first_line_indent = Pt(0)
            if multi:
                text = (f"附件：{i + 1}. {name}" if st.name == "official"
                        else f"附件：{i + 1}．{name}")
            else:
                text = f"附件：{name}"
        style_run(p.add_run(text), st.f_body, st.body_size)


# ---------------------------------------------------------------- 署名
SIGN_LINE_MAX = 16       # 落款单位一行最多 16 字，超了折成「学院 / 班级」两行


def split_sign_unit(text, limit=SIGN_LINE_MAX):
    """落款单位过长时按语义折行：示例大学计算机学院 / 2026级软件工程1班团支部。

    公文落款忌讳一整行 20 多字压过去——既难看，也顶到版心右边界。
    按「学院」「大学」这类天然断点切，切点必须在后半段，避免切出孤零零的尾巴。
    """
    t = (str(text) if text is not None else "").strip()
    if not t or len(t) <= limit:
        return [t] if t else []
    for key in ("学院", "大学"):
        i = t.find(key)
        if i > 0:
            cut = i + len(key)
            head, tail = t[:cut], t[cut:]
            if len(head) <= limit and len(tail) >= 4:
                return [head, tail]
    mid = (len(t) + 1) // 2
    return [t[:mid], t[mid:]] if len(t) > limit else [t]


def build_signature(doc, meta, st: Style):
    """规范第十条：距最后一行正文 3 个空行，署名与成文日期整体右对齐。

    official 默认右对齐（右空四字，GB/T 9704 对成文日期的惯例），
    落款单位过长先自动折成两行；需要严格居中时给 meta 加 "sign_align": "center"。
    """
    unit = meta.get("sign_unit")
    date = meta.get("sign_date")
    if not (unit or date):
        return
    line_gap = 28.0 if st.name == "official" else st.body_size * 1.8
    # 联合主办等场景允许 sign_unit 传数组，一行一个落款单位
    if isinstance(unit, (list, tuple)):
        units = []
        for u in unit:
            units.extend(split_sign_unit(u))
    else:
        units = split_sign_unit(unit) if unit else []
    lines = units + ([date] if date else [])

    align = WD_ALIGN_PARAGRAPH.CENTER
    right_indent = Pt(0)
    if st.name == "official" and meta.get("sign_align", "right") == "right":
        align = WD_ALIGN_PARAGRAPH.RIGHT
        right_indent = Pt(st.body_size * 4)      # 右空四字

    if st.name == "official":
        # 这三个空行必须用「真实空段落」而不是 space_before：
        # 一旦署名块正好被挤到下一页，Word/WPS 会把段前间距在页首丢掉，
        # 「距最后一行正文 3 个空行」就成了空话。真段落逐行落地，分页后依然保留。
        # 若探针发现署名被整体推到新的一页（GB/T 9704 不允许落款与正文分面），
        # build_plan 会给 meta 打上 sign_tight（磅值，12 或 6），这里按该值压空行，
        # 三行最多省出约 2 个正文行，让落款回到正文那一页。
        try:
            blank_pt = float(meta.get("sign_tight") or 0) or line_gap
        except (TypeError, ValueError):
            blank_pt = line_gap
        blank = []
        for _ in range(3):
            bp = doc.add_paragraph()
            bp.alignment = align
            bfp = bp.paragraph_format
            bfp.space_before = Pt(0)
            bfp.space_after = Pt(0)
            bfp.line_spacing = Pt(blank_pt)
            bfp.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            set_no_punct_overflow(bp)
            blank.append(bp)
        # 让空行与署名行整体保持同页，避免署名被拆到再下一页
        for bp in blank:
            bp.paragraph_format.keep_with_next = True

    for i, txt in enumerate(lines):
        p = doc.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(line_gap * 3 if (i == 0 and st.name != "official") else 0)
        pf.space_after = Pt(0)
        if align == WD_ALIGN_PARAGRAPH.RIGHT:
            pf.right_indent = right_indent
        p.paragraph_format.keep_with_next = (i < len(lines) - 1)
        if st.line_exact is not None:
            pf.line_spacing = st.line_exact
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            set_no_punct_overflow(p)
        else:
            pf.line_spacing = st.line_multiple
        style_run(p.add_run(txt), st.f_body, st.body_size)


# ---------------------------------------------------------------- 正文
_CN_DIGIT = "〇一二三四五六七八九"


def cn_num(n: int) -> str:
    """1→一 … 10→十 … 21→二十一。层次序数用。"""
    if n <= 0:
        return ""
    names = ["", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]
    if n <= 10:
        return names[n]
    if n < 20:
        return "十" + _CN_DIGIT[n - 10]
    if n < 100:
        t, o = divmod(n, 10)
        return _CN_DIGIT[t] + "十" + (_CN_DIGIT[o] if o else "")
    return str(n)


def _strip_leading_ordinal(text: str) -> str:
    """去掉手写的前导序号，便于重新按层级编号。"""
    t = text.strip()
    for pat in (r"^[（(]\s*[一二三四五六七八九十百]+\s*[）)]\s*",
                r"^[（(]\s*\d{1,2}\s*[）)]\s*",
                r"^\d{1,2}\s*[．.、]\s*"):
        nt = re.sub(pat, "", t)
        if nt != t:
            return nt
    return t


def render_blocks(doc, blocks, st: Style, strict=True):
    """渲染一组 block。正文与附件页共用，层级判定逻辑只此一份。"""
    seen_l2 = False
    l2_seq = 0
    for blk in blocks:
        t = blk.get("type", "p")
        if t == "p":
            add_body(doc, blk["text"], st)
        elif t == "h2":
            # h2 块可能自带「（一）」前缀，原样保留；只在过长时拆出正文
            head, rest = split_heading_body(blk["text"])
            add_h2(doc, head, st)
            if rest:
                add_body(doc, rest, st)
            seen_l2 = True
        elif t in ("h3", "step"):
            if strict and st.name == "official" and not seen_l2:
                # 没有二级标题时，这一层提升为二级「（一）」
                l2_seq += 1
                head, rest = split_heading_body(
                    _strip_leading_ordinal(blk["text"]))
                add_h2(doc, f"（{cn_num(l2_seq)}）{head}", st)
                if rest:
                    add_body(doc, rest, st)
                seen_l2 = True
            else:
                add_h3(doc, blk["text"], st)
        elif t == "table":
            add_table(doc, blk, st)
            if blk.get("caption"):
                add_body(doc, blk["caption"], st, indent=False,
                         align=WD_ALIGN_PARAGRAPH.LEFT)
        elif t in ("list", "num"):
            start = blk.get("start", 1)
            sep = blk.get("sep")
            if sep is None:
                if st.name == "official" and strict and not seen_l2:
                    sep = "（一）"          # 不许跳级：用二级编号
                else:
                    sep = "1." if st.name == "official" else "．"
            for i, it in enumerate(blk["items"], start):
                if sep == "（一）":
                    # 公文二级：编号段按二级标题排——3 号楷体，不能落成正文仿宋。
                    # 标题过长时在句读处切开，后半句回正文（仿宋），
                    # 否则半页楷体与正文字体分不出来。
                    head, rest = split_heading_body(_strip_leading_ordinal(it))
                    add_h2(doc, f"（{cn_num(i)}）{head}", st)
                    if rest:
                        add_body(doc, rest, st)
                    continue
                if sep == "1.":                 # 公文：1. 2. 3.
                    # 用不间断空格，避免编号数字被折到行尾与内容分离
                    it = f"{i}.\u00a0{_strip_leading_ordinal(it)}"
                elif sep == "（1）":            # （1）（2）
                    it = f"（{i}）{_strip_leading_ordinal(it)}"
                elif sep == "、":
                    it = f"{i}、{_strip_leading_ordinal(it)}"
                else:
                    it = f"{i}{sep}{_strip_leading_ordinal(it)}"
                after = 0 if st.name == "official" else blk.get("space_after", 3)
                add_body(doc, it, st, space_after=after)
        elif t == "bullet":
            for it in blk["items"]:
                add_body(doc, f"· {it}", st,
                         space_after=0 if st.name == "official" else 3)
        elif t == "plain":
            # 公文正文不分段型，一律首行缩进二字；确需顶格时显式给 "indent": false
            add_body(doc, blk["text"], st,
                     indent=blk.get("indent", st.name == "official"))
        elif t == "center":
            add_body(doc, blk["text"], st, indent=False,
                     align=WD_ALIGN_PARAGRAPH.CENTER)
        elif t == "right":
            add_body(doc, blk["text"], st, indent=False,
                     align=WD_ALIGN_PARAGRAPH.RIGHT)
        elif t == "gap":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = Pt(blk.get("pts", 12))
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY


def build_body(doc, meta, st: Style):
    """按规范第三条排层次：一、 → （一） → 1. → （1），**不允许跳级**。

    「三、活动目的」这种只有一级标题的小节，如果直接排 1. 2. 3.，就等于
    在二级还没出现时先用了三级——规范要求「依次」，故自动改成（一）（二）。
    含二级标题的小节里，列表仍用 1. 2. 3.。
    """
    strict = meta.get("level_mode", "strict") != "free"
    # 会议纪要：标题下先排「会议时间 / 地点 / 主持 / 记录 / 出席」这类基本情况，
    # 顶格不缩进。用一个独立块渲染，避免被当成正文段落缩进两字。
    info = [x for x in (meta.get("meeting_info") or []) if str(x).strip()]
    for item in info:
        if isinstance(item, dict):
            label = str(item.get("label") or "").strip()
            value = str(item.get("value") or "").strip()
            text = f"{label}：{value}" if label else value
        else:
            text = str(item).strip()
        if text:
            add_body(doc, text, st, indent=False)
    if info:
        gap = doc.add_paragraph()
        gap.paragraph_format.space_before = Pt(0)
        gap.paragraph_format.space_after = Pt(0)
        gap.paragraph_format.line_spacing = Pt(12)
        gap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

    for sec in meta["sections"]:
        add_h1(doc, sec["title"], st)
        render_blocks(doc, sec.get("blocks", []), st, strict)


# ---------------------------------------------------------------- 附件页
def attachment_items(meta):
    """把 attachments 统一成 [(名称, blocks)]，兼容纯字符串写法。"""
    out = []
    for it in (meta.get("attachments") or []):
        if isinstance(it, dict):
            out.append((it.get("title") or it.get("name") or "附件",
                        it.get("blocks") or []))
        else:
            out.append((str(it), []))
    return out


def build_attachment_pages(doc, meta, st: Style):
    """GB/T 9704：附件另面编排，「附件」二字及顺序号用 3 号黑体顶格于版心左上角第一行，
    附件标题居中排在顺序号下空一行位置。文件里写了 blocks 的附件才会真正生成页面。
    """
    items = attachment_items(meta)
    pages = [(n, t, b) for n, (t_, b) in enumerate(items, start=1)
             for t in [t_] if b]
    if not pages:
        return
    strict = meta.get("level_mode", "strict") != "free"
    single = len(items) == 1

    for n, title, blocks in pages:
        doc.add_page_break()

        # 「附件」/「附件N」—— 3 号黑体，顶格，不缩进
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        if st.line_exact is not None:
            pf.line_spacing = st.line_exact
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            set_no_punct_overflow(p)
        label = "附件" if single else f"附件{n}"
        style_run(p.add_run(label), st.f_hei, st.body_size, bold=False)

        # 顺序号下空一行
        gap = doc.add_paragraph()
        gap.paragraph_format.space_before = Pt(0)
        gap.paragraph_format.space_after = Pt(0)
        gap.paragraph_format.line_spacing = st.line_exact or Pt(st.body_size * 1.8)
        gap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

        # 附件标题居中
        tp = doc.add_paragraph()
        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        tpf = tp.paragraph_format
        tpf.space_before = Pt(0)
        tpf.space_after = Pt(st.body_size * 0.6)
        if st.line_exact is not None:
            tpf.line_spacing = st.line_exact
            tpf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        style_run(tp.add_run(title), st.f_hei, st.body_size, bold=False)

        render_blocks(doc, blocks, st, strict)


# ---------------------------------------------------------------- 页眉页脚
def setup_header_footer(section, header_text, st: Style):
    """plan：页眉标题 + 页脚居中「— 1 —」
       official：GB/T 9704 页码 —— 4 号半角宋体，单页居右空一字、双页居左空一字。"""
    unlink = lambda s: (setattr(s, "is_linked_to_previous", False), s)[1]
    if st.name == "academy":
        # 院级体例不加页眉页脚（测绘自《公务摄影技能培训》成品）
        for part in (unlink(section.header), unlink(section.footer)):
            for pp in part.paragraphs:
                pp.text = ""
        return
    if st.name == "official":
        one_char = Pt(14)       # 4 号 = 14pt = 一字
        for is_even in (False, True):
            ftr = (unlink(section.even_page_footer) if is_even
                   else unlink(section.footer))
            p = ftr.paragraphs[0]
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if is_even \
                else WD_ALIGN_PARAGRAPH.RIGHT
            pf = p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.left_indent = one_char if is_even else Pt(0)
            pf.right_indent = Pt(0) if is_even else one_char
            style_run(p.add_run("－"), st.f_song, 14)
            add_page_field(p, st.f_song, 14)
            style_run(p.add_run("－"), st.f_song, 14)
        hdr = unlink(section.header)
        hdr.paragraphs[0].text = ""
    else:
        hdr = unlink(section.header)
        hp = hdr.paragraphs[0]
        hp.text = ""
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_after = Pt(0)
        if header_text:
            style_run(hp.add_run(header_text), st.f_song, 9)
            pPr = hp._p.get_or_add_pPr()
            pBdr = OxmlElement("w:pBdr")
            b = OxmlElement("w:bottom")
            b.set(qn("w:val"), "single")
            b.set(qn("w:sz"), "4")
            b.set(qn("w:space"), "1")
            b.set(qn("w:color"), "808080")
            pBdr.append(b)
            pPr.append(pBdr)
        ftr = unlink(section.footer)
        fp = ftr.paragraphs[0]
        fp.text = ""
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_after = Pt(0)
        style_run(fp.add_run("— "), st.f_song, 9)
        add_page_field(fp, st.f_song, 9)
        style_run(fp.add_run(" —"), st.f_song, 9)


def clear_header_footer(section):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    try:
        section.even_page_footer.is_linked_to_previous = False
        section.even_page_header.is_linked_to_previous = False
    except Exception:
        pass
    for p in section.header.paragraphs:
        p.text = ""
    for p in section.footer.paragraphs:
        p.text = ""


# ---------------------------------------------------------------- 主流程
def build(meta, out_path, assets_dir=None):
    # 字体声明策略必须在建 Style 之前设定："spec" 写规范字体名（默认，文件合规），
    # "local" 写本机真实存在的替代字体（预览所见即所得）。
    fontmod.set_mode(meta.get("font_mode", "spec"))
    st = Style(meta.get("style", "official"))
    layout = meta.get("layout", "cover")
    gov = bool(meta.get("gov_margin"))
    if assets_dir is None:
        assets_dir = os.path.join(
            os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")

    doc = Document()
    if st.name == "official":
        # 文档级中文版式：标点不溢出、中西文与中数字之间不自动插入空格
        set_global_punct_rules(doc)
        set_even_odd_headers(doc)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(st.body_size)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), st.f_body)

    if layout == "plain":
        # 纯公文：首页即标题 + 正文
        s0 = doc.sections[0]
        page_setup(s0, st.name, gov)
        build_gov_title(doc, meta, st)
        setup_header_footer(s0, meta.get("header_text", ""), st)
        build_body(doc, meta, st)
        build_attachments(doc, meta, st)
        build_signature(doc, meta, st)
        build_attachment_pages(doc, meta, st)
    else:
        # 封面 → 目录 → 正文
        s1 = doc.sections[0]
        page_setup(s1, st.name, gov)
        _box = (29.7,
                GOV_MARGIN["top"] if gov else 2.54,
                GOV_MARGIN["bottom"] if gov else 2.54)
        build_cover(doc, meta, st, assets_dir, box=_box)
        clear_header_footer(s1)

        s2 = doc.add_section(WD_SECTION.NEW_PAGE)
        page_setup(s2, st.name, gov)
        page_map = meta.get("page_map") or {}
        build_toc(doc, [(s["title"], page_map.get(s["title"]))
                        for s in meta["sections"]], st)
        clear_header_footer(s2)

        s3 = doc.add_section(WD_SECTION.NEW_PAGE)
        page_setup(s3, st.name, gov)
        restart_page_numbering(s3, 1)
        setup_header_footer(s3, meta.get("header_text", ""), st)
        build_body(doc, meta, st)
        build_attachments(doc, meta, st)
        build_signature(doc, meta, st)
        build_attachment_pages(doc, meta, st)

    set_doc_grid(doc, 312, st.name)

    cp = doc.core_properties
    cp.title = meta.get("doc_title") or meta.get("activity_title_str") or "文档"
    cp.author = meta.get("organizer", "")
    cp.comments = meta.get("comments", "")
    cp.subject = meta.get("class_full_name", "")

    out_dir = os.path.dirname(os.path.abspath(out_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    doc.save(out_path)
    return out_path
