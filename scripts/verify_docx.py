# -*- coding: utf-8 -*-
"""成品自检：排版规格 + 公文合规 + 内容质量。

用法：
  python verify_docx.py 策划书.docx
  python verify_docx.py 策划书.docx --style official
  python verify_docx.py 策划书.docx --layout plain --json report.json

退出码 0 = 无 error（可能有 warn）；1 = 存在 error。
任何一条 error 都必须改，不能交付。

检查分三层：
  1) 通用版式（页面 / 标识 / 目录 / 页码 / 文本质量）
  2) 体例章节（按 style 取不同的期望章节集，缺核心章节才判错）
  3) 公文合规（仅 style=official，逐条比对《公文格式设置规范》）
"""
import argparse
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict

import docx
from docx.oxml.ns import qn

# ---------------------------------------------------------------- 章节规则
# 核心章节：任何体例都必须有，缺失判错。
CORE = ["活动背景", "活动流程"]

# 总结（doc_type=summary）走另一套章节：总结讲的是「做了什么、结果如何」，
# 不设活动主题/面向对象这些策划书专有章节。
CORE_SUMMARY = ["情况", "成效"]
CHAPT_SUMMARY = ["基本情况", "开展情况", "成效", "不足", "打算"]

# 会议纪要（doc_type=meeting）再走一套：核心是「议定了什么」，
# 没有活动背景/活动流程这类策划章节。
CORE_MEETING = ["议定事项"]
CHAPT_MEETING = ["会议议题", "讨论情况", "议定事项", "任务分工"]
# 会议基本情况必须写明的项（缺一项就提示，缺三项以上判错）
MEETING_FIELDS = ["时间", "地点", "主持", "记录", "出席"]

# 各体例的期望章节集：缺哪一章只提示（warn），不再判错——
# 院级样例是八章（含活动名称/活动地点/经费预算，没有注意事项），
# 班级体例是七章，硬套固定七章会把合法成品判死。
CHAPT = {
    "official": ["活动背景", "活动主题", "活动目的", "活动时间",
                 "活动面向对象", "活动流程", "可行性", "注意事项"],
    "plan":     ["活动背景", "活动主题", "活动目的", "活动时间",
                 "活动面向对象", "活动流程", "可行性", "注意事项"],
    "academy":  ["活动背景", "活动目的", "活动名称", "活动时间",
                 "活动地点", "活动对象", "活动流程", "经费预算"],
}

# 同一章在不同活动里叫法不同，用关键词兜住：
# 「活动内容及流程」算「活动流程」，「活动对象与组织分工」算「活动面向对象」。
ALIASES = {
    "活动背景": ("背景",),
    "活动主题": ("主题",),
    "活动目的": ("目的",),
    "活动时间": ("时间",),
    "活动地点": ("地点",),
    "活动面向对象": ("面向对象", "活动对象", "参与对象", "参加对象", "对象"),
    "活动流程": ("流程", "议程"),
    "可行性": ("可行",),
    "注意事项": ("注意", "要求"),
    "经费预算": ("经费", "预算"),
    "活动名称": ("名称",),
}


def chapter_hit(chapter, h1):
    """一级标题里是否出现了某个期望章节（含常见别名）。"""
    for h in h1:
        if chapter in h:
            return True
        if any(a in h for a in ALIASES.get(chapter, ())):
            return True
    return False

# 容易被编造、需要人工核对的校情词：一律来自班级档案，不在代码里写死
try:
    from profile import load_profile
    FACTS = list(load_profile().get("fact_words") or [])
except Exception:
    FACTS = []

H1_RE = re.compile(r"^[一二三四五六七八九十百]+、")
H2_RE = re.compile(r"^（[一二三四五六七八九十百]+）")
H3_RE = re.compile(r"^\d{1,2}\.\s*")
H4_RE = re.compile(r"^（\d{1,2}）")
# 附件页首行的「附件」标识（附件1 / 附件 1 / 单个时就是「附件」），
# 与正文里的「附件：1. ××」说明区分开——后者带全角冒号。
ATT_LABEL_RE = re.compile(r"^附件\s*\d{0,2}$")


def split_attachment_pages(body):
    """把正文段落切成 (正文, 附件页段落)。"""
    for i, p in enumerate(body):
        if ATT_LABEL_RE.match(p.text.strip()):
            return body[:i], body[i:]
    return body, []


def emu2cm(v):
    return round(v / 360000, 2) if v is not None else None


def _first_media_ratio(path):
    """读 docx 里第一张图的原始宽高比，用来判断封面标识有没有被拉伸。"""
    try:
        import io
        from PIL import Image
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if n.startswith("word/media/")]
            if not names:
                return None
            with Image.open(io.BytesIO(z.read(names[0]))) as im:
                return im.width / float(im.height)
    except Exception:
        return None


def _pr(tag_xml, floor=1.0):
    """把 w:sz 的半磅值转成磅；异常返回 None。"""
    try:
        return int(tag_xml) / 2.0
    except Exception:
        return None


def eff_fmt(p, default_style=None):
    """解析段落的有效字符格式：闻过 run > 段落样式 > 默认样式的继承链。

    python-docx 的 Style 继承链不在 p.style 里自动展开，
    不自己合并就会把「正文样式已设仿宋」误判成未设字体。
    """
    out = {"east": None, "ascii": None, "size": None, "bold": None}

    def absorb(rpr):
        """后写覆盖先写——继承链上越靠后优先级越高（run > 段落样式 > Normal）。"""
        if rpr is None:
            return
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            for a in ("eastAsia", "ascii", "hAnsi"):
                v = rf.get(qn("w:" + a))
                if v:
                    out["east" if a == "eastAsia" else "ascii"] = v
        sz = rpr.find(qn("w:sz"))
        if sz is not None:
            s = _pr(sz.get(qn("w:val")))
            if s:
                out["size"] = s
        b = rpr.find(qn("w:b"))
        if b is not None:
            out["bold"] = b.get(qn("w:val")) not in ("0", "false", None)

    try:
        st = default_style
        if st is not None:
            absorb(st.element.find(qn("w:rPr")))
        ps = p.style
        if ps is not None:
            absorb(ps.element.find(qn("w:rPr")))
    except Exception:
        pass
    for r in p.runs:
        absorb(r._element.find(qn("w:rPr")))
    return out


def ind_chars(p):
    """首行缩进字符数（w:firstLineChars 是百分之一字符为单位）。"""
    ppr = p._p.pPr
    if ppr is None:
        return None
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        return None
    v = ind.get(qn("w:firstLineChars"))
    if v:
        return int(v) / 100.0
    fx = ind.get(qn("w:firstLine"))
    return round(int(fx) / 240.0, 2) if fx else None


def left_pt(p):
    ppr = p._p.pPr
    if ppr is None:
        return None
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        return None
    v = ind.get(qn("w:left"))
    return int(v) / 20.0 if v else None


def is_align(p, name):
    """判断段落对齐。WD_ALIGN_PARAGRAPH 的 str() 形如 'JUSTIFY (3)'，
    只能用 in 判断，不能用 endswith。"""
    a = p.alignment
    return a is not None and name in str(a)


def line_pt(p):
    ls = p.paragraph_format.line_spacing
    if ls is None:
        return None
    return round(getattr(ls, "pt", 0.0) or 0.0, 1)


def settings_flags(path):
    """直接读 settings.xml：判定奇数偶数页页眉/页脚与标点溢出等开关。"""
    flags = {}
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/settings.xml").decode("utf-8", "ignore")
        body = xml.split("<w:compat", 1)[1].split("</w:compat", 1)[0] \
            if "<w:compat" in xml else ""
        for k in ("overflowPunct", "autoSpaceDE", "autoSpaceDN"):
            flags[k] = f"<w:{k}" in body
        flags["evenAndOddHeaders"] = "<w:evenAndOddHeaders" in xml
    except Exception:
        pass
    return flags


# ---------------------------------------------------------------- 公文合规
def check_official(d, path, layout, errors, warns, info):
    """逐条比对《公文格式设置规范》。"""
    body_start = last_sect_start(d)
    body = [p for p in d.paragraphs[body_start:] if not is_toc_row(p)]
    body, att_pages = split_attachment_pages(body)
    df = d.styles["Normal"] if "Normal" in [s.name for s in d.styles] else None

    # 二、正文 3 号仿宋
    sizes, fonts = Counter(), Counter()
    for p in body:
        t = p.text.strip()
        if len(t) < 8 or H1_RE.match(t) or H2_RE.match(t):
            continue
        f = eff_fmt(p, df)
        if f["size"]:
            sizes[f["size"]] += 1
        if f["east"]:
            fonts[f["east"]] += 1
    main_size = sizes.most_common(1)[0][0] if sizes else None
    main_font = fonts.most_common(1)[0][0] if fonts else ""
    info.append(f"正文 主字号 {main_size}pt / 中文字体 {main_font}")
    if main_size is None or abs(main_size - 16.0) > 0.3:
        errors.append(f"规范二：正文应为 3 号（16pt），实际 {main_size}pt")
    if "仿宋" not in main_font:
        warns.append(f"规范二：正文应为仿宋_GB2312 系列，实际 {main_font}"
                     f"（本机缺该字体时会退化为仿宋，属可接受降级）")

    # 三、文种结构层次：一级黑体 / 二级楷体 / 三四五仿宋
    lvl = {}
    for p in body:
        t = p.text.strip()
        if not t:
            continue
        key = None
        if H1_RE.match(t) and len(t) <= 14:
            key = 1
        elif H2_RE.match(t) and len(t) <= 16:
            key = 2
        elif H3_RE.match(t) or H4_RE.match(t):
            key = 3
        if key:
            f = eff_fmt(p, df)
            lvl.setdefault(key, []).append((f["east"], f["size"]))
    want = {1: "黑体", 2: "楷体"}
    for k, fam in want.items():
        got = [e for e, _ in lvl.get(k, []) if e]
        if got and not any(fam in g for g in got):
            errors.append(f"规范三：{'一' if k == 1 else '二'}级标题应为 3 号{fam}，"
                          f"实际 {sorted(set(got))}")
        sz = [s for _, s in lvl.get(k, []) if s]
        if sz and abs(sz[0] - 16.0) > 0.3:
            warns.append(f"规范三：{'一' if k == 1 else '二'}级标题字号 {sz[0]}pt，应 3 号 16pt")
    info.append(f"层次标题：一级 {len(lvl.get(1, []))} 个 / 二级 {len(lvl.get(2, []))} 个 "
                f"/ 三四级 {len(lvl.get(3, []))} 个")

    # 层次序数写法：不能出现 (一)、1．这类异体
    bad_ord = []
    for p in body:
        t = p.text.strip()
        if re.match(r"^\s*\(\s*[一二三四五六七八九十]+\s*\)", t):
            bad_ord.append(t[:14])
        elif re.match(r"^\s*\d{1,2}\s*[．。]", t):
            bad_ord.append(t[:14])
    if bad_ord:
        errors.append(f"规范三：层次序数应依次为「一、」「（一）」「1.」「（1）」，"
                      f"发现 {len(bad_ord)} 处异体写法，如 {bad_ord[:3]}")

    # 规范三：层次序数必须「依次」，不允许跳级。
    # 一级小节里若直接出现 1. 2. 3. 而前面从未出现过（一），就是跳过了二级。
    jump, seen_l2, cur_sec = [], False, None
    for p in body:
        t = p.text.strip()
        if not t:
            continue
        if t.startswith("附件"):
            break                     # 附件说明与署名不属于正文层次
        if H1_RE.match(t) and len(t) <= 14:
            cur_sec, seen_l2 = t, False
            continue
        if H2_RE.match(t):
            seen_l2 = True
            continue
        if H3_RE.match(t) and not seen_l2:
            jump.append(f"{cur_sec or ''}→{t[:12]}")
    if jump:
        errors.append(f"规范三：层次序数跳级 {len(jump)} 处（一级下面应先用「（一）」"
                      f"再用「1.」），如 {jump[:3]}")
    else:
        info.append("规范三：层次序数逐级使用，无跳级")

    # 六、段落设置：行距 28 磅
    lines = [line_pt(p) for p in body if p.text.strip()]
    exact = [v for v in lines if v and abs(v - 28.0) < 0.3]
    if lines and len(exact) < len(lines) * 0.5:
        c = Counter(v for v in lines if v)
        warns.append(f"规范六：多数正文段落行距不是 28 磅，分布 {c.most_common(3)}")
    else:
        info.append(f"规范六：行距 28 磅（{len(exact)}/{len(lines)} 段符合）")

    # 六、不允许标点溢出
    fl = settings_flags(path)
    info.append("规范六：标点溢出开关 overflowPunct="
                f"{fl.get('overflowPunct')} / 中西文间距 autoSpaceDE="
                f"{fl.get('autoSpaceDE')} autoSpaceDN={fl.get('autoSpaceDN')}")
    if not fl.get("overflowPunct"):
        warns.append("规范六：settings.xml 缺 overflowPunct（标点可能溢出边界）")
    if fl.get("evenAndOddHeaders"):
        info.append("规范：已启用奇偶页不同页脚（单页右空一字 / 双页左空一字）")

    # 七、对齐方式：两端对齐
    just, total = 0, 0
    for p in body:
        t = p.text.strip()
        if len(t) < 15:
            continue
        total += 1
        if is_align(p, "JUSTIFY"):
            just += 1
    if total and just < total * 0.6:
        errors.append(f"规范七：应两端对齐，实际 {just}/{total} 段符合")

    # 五、数字格式 Times New Roman
    bad_num = []
    for p in body:
        for r in p.runs:
            if not r.text.strip() or not re.search(r"\d", r.text):
                continue
            rpr = r._element.rPr
            rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
            a = rf.get(qn("w:ascii")) if rf is not None else None
            if a and "Times" not in a:
                bad_num.append(a)
    if bad_num:
        warns.append(f"规范五：数字应为 Times New Roman，发现 {Counter(bad_num).most_common(3)}")
    else:
        info.append("规范五：数字统一 Times New Roman")

    # 九、附件说明（正文里的「附件：1. ××」，续行以顺序号开头）
    # 首行「附件：」，其后是左缩进更大的顺序号续行（几条附件都收得到）
    ids = []
    _first = next((i for i, p in enumerate(body)
                   if p.text.strip().startswith("附件：")), None)
    if _first is not None:
        ids.append(_first)
        _j = _first + 1
        while _j < len(body):
            _t = body[_j].text.strip()
            _lp = left_pt(body[_j])
            if re.match(r"^\d{1,2}[.．]", _t) and _lp is not None and _lp > 40:
                ids.append(_j)
                _j += 1
            else:
                break
    att = [body[i] for i in ids]
    for ai, p in enumerate(att):
        t = p.text.strip()
        lp = left_pt(p)
        f = eff_fmt(p, df)
        want_left = (f["size"] or 16.0) * 2
        if ai == 0:
            if not t.startswith("附件："):
                errors.append(f"规范九：附件应以全角冒号开头，实际 {t[:16]!r}")
                continue
            if lp is None or abs(lp - want_left) > 2:
                errors.append(f"规范九：附件应左空 2 字（{want_left:.0f}pt），实际 {lp}pt")
        else:
            # 续行：整体缩进应再多出「附件：」三字，使顺序号上下对齐
            want2 = want_left + (f["size"] or 16.0) * 3
            if not re.match(r"^\d{1,2}[.．]", t):
                errors.append(f"规范九：多附件续行应以顺序号开头，实际 {t[:16]!r}")
            if lp is None or abs(lp - want2) > 2:
                errors.append(f"规范九：附件续行应与上一行附件名称首字对齐"
                              f"（{want2:.0f}pt），实际 {lp}pt")
        if t.rstrip()[-1] in "。；，、：":
            errors.append(f"规范九：附件名称后不应有标点，实际 {t[-6:]!r}")
    if att:
        info.append(f"规范九：附件说明 {len(att)} 行，格式已校验")
        # 多个附件应编顺序号
        if len(att) > 1 and not re.match(r"附件：\d", att[0].text.strip()):
            warns.append("规范九：多个附件建议按 GB/T 9704 编顺序号（附件：1. ××）")

    # 九之二、附件页：另面编排、3 号黑体顶格、标题居中
    labels = [p for p in att_pages if ATT_LABEL_RE.match(p.text.strip())]
    if att_pages:
        n_desc = len(att) if att else 0
        info.append(f"附件页 {len(labels)} 个：" +
                    "、".join(p.text.strip() for p in labels))
        if len(labels) != n_desc:
            warns.append(f"附件说明 {n_desc} 项，但只生成了 {len(labels)} 个附件页"
                         f"（在 attachments 项里补 blocks 即可自动生成）")
        for p in labels:
            f = eff_fmt(p, df)
            lp = left_pt(p)
            if f["east"] and "黑体" not in f["east"]:
                errors.append(f"规范九：附件标识「{p.text.strip()}」应为 3 号黑体，"
                              f"实际 {f['east']}")
            if f["size"] and abs(f["size"] - 16.0) > 0.3:
                errors.append(f"规范九：附件标识应为 3 号（16pt），实际 {f['size']}pt")
            if lp not in (None, 0, 0.0):
                errors.append(f"规范九：附件标识应顶格，实际左缩进 {lp}pt")
    elif att:
        info.append("提示：附件只有说明没有页面。在 attachments 里给该项补 "
                    "blocks（如签到表、计票表），脚本会另起一页生成")

    # 十、发文机关署名（只在正文部分找，附件页在署名之后，会干扰倒推）
    paras = body
    sign_i = None
    for i in range(len(paras) - 1, -1, -1):
        t = paras[i].text.strip()
        if re.search(r"\d{4}年\d{1,2}月\d{1,2}日", t) and len(t) <= 16:
            sign_i = i
            break
    if sign_i is None:
        warns.append("规范十：未找到成文日期（如 2026年10月19日）")
    else:
        # 倒推：跳过尾部无关空段 → 收集署名块（末尾连续非空段）→ 数其前的空行数。
        # 不能直接数日期前的空行，因为日期上面还有署名单位那一行。
        j = sign_i
        block = []
        while j >= 0 and paras[j].text.strip():
            block.append(j)
            j -= 1
        blanks = 0
        while j >= 0 and not paras[j].text.strip():
            blanks += 1
            j -= 1
        date_p = paras[sign_i]
        centered = is_align(date_p, "CENTER") or is_align(date_p, "RIGHT")
        info.append(f"规范十：署名块 {len(block)} 行，其前有空行 {blanks} 行，"
                    f"日期居中或右对齐={centered}")
        if blanks < 3:
            errors.append(f"规范十：署名应距最后一行正文 3 个空行，实际只有 {blanks} 行")
        if not centered:
            errors.append("规范十：成文日期应居中或右对齐编排")

    # 一、标题（仅 plain 版式有独立标题行）
    if layout == "plain":
        title = next((p for p in d.paragraphs
                      if p.text.strip() and not p.text.strip().startswith("附件")
                      and not H1_RE.match(p.text.strip())
                      and p.alignment is not None
                      and is_align(p, "CENTER")), None)
        if title is None:
            warns.append("规范一：未找到居中标题行")
        else:
            f = eff_fmt(title, df)
            info.append(f"规范一：标题「{title.text.strip()[:20]}」 "
                        f"{f['size']}pt {f['east']}")
            if f["size"] is None or abs(f["size"] - 22.0) > 0.3:
                errors.append(f"规范一：标题应为 2 号（22pt），实际 {f['size']}pt")
            if f["east"] and "小标宋" not in f["east"]:
                warns.append(f"规范一：标题应为方正小标宋简体，实际 {f['east']}"
                             f"（本机缺该字体时退化为华文中宋）")
    else:
        # 封面版式：标题由封面承载，同样按「2 号 + 小标宋 + 居中」核对
        cand = None
        for p in d.paragraphs:
            if not p.text.strip() or not is_align(p, "CENTER"):
                continue
            f = eff_fmt(p, df)
            if f["size"] and abs(f["size"] - 22.0) < 0.4:
                cand = (p, f)
                break
        if cand is None:
            warns.append("规范一：封面版式下未找到 2 号标题行（标题由封面承载）")
        else:
            p, f = cand
            info.append(f"规范一：封面标题「{p.text.strip()[:20]}」"
                        f"{f['size']}pt {f['east']} 居中")
            if f["east"] and "小标宋" not in f["east"]:
                warns.append(f"规范一：标题应为方正小标宋简体，实际 {f['east']}")


def is_toc_row(p):
    return "\t" in p.text


def check_cover_fit(d, errors, warns, info):
    """封面必须只占一页：把首节各段高度累加，与版心高度比对。

    图片按 wp:extent 的 cy 计，文字按固定行距或字号估算，
    上下段间距一并计入。超出版心即判错——这正是「封面溢出到第二页」的成因。
    """
    cover = []
    for p in d.paragraphs:
        cover.append(p)
        ppr = p._p.pPr
        if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
            break
    total = 0.0
    for p in cover:
        h = 0.0
        for dr in p._element.findall(".//" + qn("w:drawing")):
            ext = dr.find(".//" + qn("wp:extent"))
            if ext is not None:
                h += int(ext.get("cy")) / 12700.0     # EMU → pt
        pf = p.paragraph_format
        if h == 0:
            ls = pf.line_spacing
            if ls is not None and hasattr(ls, "pt"):
                h = ls.pt
            elif p.text.strip():
                f = eff_fmt(p)
                h = (f["size"] or 16.0) * 1.3
        if pf.space_before is not None:
            h += pf.space_before.pt
        if pf.space_after is not None:
            h += pf.space_after.pt
        total += h
    s0 = d.sections[0]
    avail = s0.page_height.pt - s0.top_margin.pt - s0.bottom_margin.pt
    info.append(f"封面高度 {total:.0f}pt / 版心 {avail:.0f}pt")
    if total > avail - 2:
        errors.append(f"封面内容 {total:.0f}pt 已顶满版心 {avail:.0f}pt，"
                      f"会被挤到第二页；请压缩封面字号或图宽")
    elif total > avail * 0.99:
        warns.append(f"封面已用到底 {total / avail:.0%}，微调字号或活动名长度就可能溢出")


def last_sect_start(d):
    """最后一个分节符之后的段落下标。"""
    idx = 0
    for i, p in enumerate(d.paragraphs):
        ppr = p._p.pPr
        if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
            idx = i + 1
    return idx


# ---------------------------------------------------------------- 主流程
def run(path, style="official", layout="cover", doc_type="plan"):
    d = docx.Document(path)
    errors, warns, info = [], [], []
    secs = d.sections
    df = d.styles["Normal"] if "Normal" in [s.name for s in d.styles] else None

    # ---------------- 页面
    s0 = secs[0]
    pw, ph = emu2cm(s0.page_width), emu2cm(s0.page_height)
    if abs(pw - 21.0) > 0.1 or abs(ph - 29.7) > 0.1:
        errors.append(f"页面应为 A4 21×29.7cm，实际 {pw}×{ph}cm")
    for i, s in enumerate(secs):
        m = [emu2cm(s.top_margin), emu2cm(s.bottom_margin),
             emu2cm(s.left_margin), emu2cm(s.right_margin)]
        if max(abs(x - y) for x, y in
               zip(m, (2.54, 2.54, 3.17, 3.17))) > 0.05:
            warns.append(f"第{i + 1}节页边距 上{m[0]}/下{m[1]}/左{m[2]}/右{m[3]}cm，"
                         f"应 2.54/2.54/3.17/3.17")
    info.append(f"节数：{len(secs)}"
                + ("（封面 / 目录 / 正文 应为 3 节）" if layout == "cover"
                   else "（plain 版式首页即正文，通常只有 1 节）"))

    # ---------------- 封面标识（仅封面版式要求）
    imgs = []
    for p in d.paragraphs:
        for r in p.runs:
            for dr in r._element.findall(".//" + qn("w:drawing")):
                ext = dr.find(".//" + qn("wp:extent"))
                if ext is not None:
                    imgs.append((emu2cm(int(ext.get("cx"))),
                                 emu2cm(int(ext.get("cy")))))
    if layout == "cover":
        if not imgs:
            warns.append("封面没有标识图片（若档案里选了 variant=none，可忽略）")
        else:
            w, h = imgs[0]
            info.append(f"封面标识 {w}×{h}cm")
            if w > 14.75:
                errors.append(f"封面标识宽 {w}cm 超出正文栏宽(14.66cm)")
            ratio = _first_media_ratio(path)
            if ratio:
                if abs((w / h) - ratio) / ratio > 0.06:
                    warns.append(f"标识显示宽高比 {w / h:.2f} 与原图 {ratio:.2f} "
                                 f"不一致，可能被拉伸")
                else:
                    info.append(f"标识比例与原图一致（{ratio:.2f}）")
        check_cover_fit(d, errors, warns, info)
    elif imgs:
        info.append(f"版内图片 {len(imgs)} 张")

    # ---------------- 表格
    for ti, tb in enumerate(d.tables):
        info.append(f"表 {ti + 1}：{len(tb.rows)} 行 × {len(tb.columns)} 列")

    # ---------------- 正文概览
    body_start = last_sect_start(d)
    counter = Counter()
    n_body = bad_indent = bad_spacing = 0
    for p in d.paragraphs[body_start:]:
        t = p.text.strip()
        if "\t" in p.text or len(t) < 15 or (H1_RE.match(t) and len(t) <= 12):
            continue
        f = eff_fmt(p, df)
        if not f["size"]:
            continue
        counter[f["size"]] += 1
        n_body += 1
        if ind_chars(p) not in (2, 2.0):
            bad_indent += 1
        if p.paragraph_format.line_spacing is None:
            bad_spacing += 1
    if n_body == 0:
        errors.append("未找到正文段落")
    # 封面信息行、表格说明、居中口号等本就不缩进，阈值放宽到 25%
    if bad_indent > max(3, n_body * 0.25):
        warns.append(f"{bad_indent}/{n_body} 个正文段落未设首行缩进 2 字符"
                     f"（居中、表格说明等允许例外）")
    if bad_spacing > max(2, n_body * 0.15):
        warns.append(f"{bad_spacing}/{n_body} 个正文段落未设行距")
    main = counter.most_common(1)[0][0] if counter else None
    info.append(f"正文段落 {n_body} 个，主字号 {main}pt")

    # ---------------- 章节（核心必查，其余按体例提示）
    # 目录与正文的一级标题文字完全相同，靠「首次出现 = 目录 / 末次出现 = 正文」区分。
    # 这样 academy 体例（目录不带制表符与页码）也能正确识别。
    pos = defaultdict(list)
    for i, p in enumerate(d.paragraphs):
        if "\t" in p.text:                      # 目录行里的页码与制表符先剥掉
            key = p.text.split("\t")[0].strip()
        else:
            key = p.text.strip()
        if H1_RE.match(key) and len(key) <= 14:
            pos[key].append(i)
    toc_idx = {v[0] for v in pos.values() if len(v) > 1}
    toc = [t for t, v in pos.items() if len(v) > 1]
    h1 = [t for t, v in pos.items() for i in [v[-1]] if i not in toc_idx]
    if doc_type == "summary":
        expect, core = CHAPT_SUMMARY, CORE_SUMMARY
    elif doc_type == "meeting":
        expect, core = CHAPT_MEETING, CORE_MEETING
    else:
        expect, core = CHAPT.get(style, CHAPT["official"]), CORE
    info.append(f"一级标题 {len(h1)} 个：{h1}")
    for ch in core:
        if not chapter_hit(ch, h1):
            errors.append(f"缺少核心章节：{ch}")
    missing = [c for c in expect if not chapter_hit(c, h1)]
    if missing:
        warns.append(f"按 {style} 体例，建议补齐章节：{'、'.join(missing)}")
    extra = [h for h in h1 if not any(chapter_hit(c, [h]) for c in expect)
             and "经费" not in h]      # 经费预算另有专门提示，不重复报
    if extra:
        info.append(f"体例外的自定章节（可接受）：{extra}")
    if doc_type == "summary":
        info.append("总结体例：不设经费预算等策划类章节")
    elif doc_type == "meeting":
        info.append("纪要体例：不设经费预算等策划类章节，核心是议定事项")
        # 会议基本情况：标题下、第一个一级标题前的「时间：/地点：/主持：…」行
        head = []
        for p in d.paragraphs:
            text = p.text.strip()
            if H1_RE.match(text) and len(text) <= 14 and head:
                break
            if "：" in text[:6] or ":" in text[:6]:
                head.append(text)
        hit = [f for f in MEETING_FIELDS
               if any(f in t.replace("：", ":").split(":")[0] for t in head)]
        info.append("会议基本情况 %d 行，含：%s" % (
            len(head), "、".join(hit) if hit else "无"))
        lack = [f for f in MEETING_FIELDS if f not in hit]
        if len(lack) >= 3:
            errors.append("会议基本情况缺少：%s（纪要至少要写时间、地点、"
                          "主持人、记录人、出席人员）" % "、".join(lack))
        elif lack:
            warns.append("会议基本情况建议补上：%s" % "、".join(lack))
    elif any("经费" in h for h in h1):
        info.append("经费预算：已列（请核对金额、数量与实际支出口径）")
    else:
        info.append("提示：涉及物资与支出的活动建议增设「经费预算」章节，"
                    "无经费也写明「无经费」，便于审核")

    # ---------------- 目录（toc 已在上一区块与正文分离）
    info.append(f"目录条目 {len(toc)} 条 / 正文一级标题 {len(h1)} 个")
    if layout == "plain":
        # plain 版式首页即正文，按设计不生成目录页
        info.append("plain 版式无目录页（设计如此）")
    elif style != "academy":
        if h1 and len(toc) < len(h1):
            warns.append(f"目录条目 {len(toc)} 少于章节数 {len(h1)}")
        if not toc and h1:
            warns.append("未生成目录")

    # ---------------- 页眉页脚
    if style == "academy":
        info.append("院级体例：无页眉页脚、不编页码，与参考样例一致")
    elif style == "official":
        # 《公文格式设置规范》全文条款里没有页眉要求；普通公文（非红头文件）
        # 不加版头，只编页码。所以这里只验页码。
        ftr = None
        for f in (secs[-1].footer, secs[-1].even_page_footer):
            if f.paragraphs and f._element.findall(".//" + qn("w:fldChar")):
                ftr = f
                break
        if ftr is None:
            errors.append("页脚缺少 PAGE 域（页码不会自动更新）")
        else:
            intoken = "".join(re.findall(
                r"<w:instrText[^>]*>([^<]*)</w:instrText>", ftr._element.xml))
            info.append(f"页码：{'PAGE' in intoken and 'PAGE 域已嵌入' or '域异常'}")
        if imgs or any(p.text.strip() for p in secs[-1].header.paragraphs):
            info.append("注：official 版式按 GB/T 9704 不设页眉（非红头文件）")
    else:
        hdr = " ".join(p.text for p in secs[-1].header.paragraphs).strip()
        if not hdr:
            warns.append("正文节缺页眉标题")
        else:
            info.append(f"页眉：{hdr}")
        ftr = secs[-1].footer
        if not ftr.paragraphs or not ftr._element.findall(".//" + qn("w:fldChar")):
            warns.append("页脚缺少 PAGE 域（页码不会自动更新）")

    # ---------------- 公文合规
    if style == "official":
        check_official(d, path, layout, errors, warns, info)

    # ---------------- 文本质量
    full = "\n".join(p.text for p in d.paragraphs)
    half = re.findall(r"[\u4e00-\u9fa5][,;!?]|[,;!?][\u4e00-\u9fa5]"
                      r"|[\u4e00-\u9fa5]\.(?!\d)", full)
    if half:
        errors.append(f"中文语境出现半角标点 {len(half)} 处，如 {half[:5]}")
    dup = re.findall(r"(的的|了了|是是|在在|和和|，，|。。|、、)", full)
    if dup:
        errors.append(f"重复字/标点 {len(dup)} 处：{set(dup)}")
    sp = [s for s in re.findall(r"[\u4e00-\u9fa5]  +[\u4e00-\u9fa5]", full)
          if "目" not in s and "录" not in s]
    if sp:
        warns.append(f"中文之间出现连续空格 {len(sp)} 处")
    if full.count("（") != full.count("）"):
        errors.append(f"全角括号不配对：左 {full.count('（')} 右 {full.count('）')}")
    if full.count("“") != full.count("”"):
        errors.append(f"中文引号不配对：左 {full.count('“')} 右 {full.count('”')}")

    # ---------------- 落款 / 字数
    has_sign = any(re.search(r"\d{4}年\d{1,2}月\d{1,2}日", p.text)
                   for p in d.paragraphs)
    if not has_sign:
        warns.append("未找到成文日期／策划日期落款")
    words = len(re.sub(r"\s", "", full))
    info.append(f"全文字符数（含标点）：{words}")
    if doc_type == "meeting":
        if words < 500:
            warns.append(f"全文仅 {words} 字，纪要充分展开通常 600 字以上")
    elif words < 2000:
        warns.append(f"全文仅 {words} 字，策划书通常 2000 字以上")

    hits = [f for f in FACTS if f in full]
    if hits:
        info.append("以下校情词请与实际情况核对：" + "、".join(hits))

    return {"file": os.path.basename(path), "style": style, "layout": layout,
            "errors": errors, "warnings": warns, "info": info,
            "stats": {"paras": len(d.paragraphs), "chars": words,
                      "sections": len(secs), "images": len(imgs),
                      "tables": len(d.tables)}}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", help="把报告写入 JSON")
    ap.add_argument("--style", default="official",
                    choices=["official", "plan", "academy"])
    ap.add_argument("--layout", default="cover", choices=["cover", "plain"])
    ap.add_argument("--doc-type", default="plan",
                    choices=["plan", "summary", "meeting"],
                    help="plan=活动策划书（默认）；summary=活动总结；"
                         "meeting=会议纪要（章节集与核心章节均不同）")
    args = ap.parse_args()

    r = run(args.docx, args.style, args.layout, args.doc_type)
    print(f"=== {r['file']}  [{r['style']} / {r['layout']} / {args.doc_type}] ===")
    for i in r["info"]:
        print("  · " + i)
    if r["warnings"]:
        print("  [warn]")
        for w in r["warnings"]:
            print("    ! " + w)
    if r["errors"]:
        print("  [error]")
        for e in r["errors"]:
            print("    x " + e)
    if not r["errors"] and not r["warnings"]:
        print("  全部检查通过")
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(r, f, ensure_ascii=False, indent=2)
    return 1 if r["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
