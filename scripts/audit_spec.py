# -*- coding: utf-8 -*-
"""《公文格式设置规范》逐条审计

规范原文共八条（附件文件《公文格式设置规范.docx》）：
  一、标题      2 号方正小标宋简，居中
  二、正文      3 号仿宋GB2312
  三、层次      一、/（一）/1./（1）；一级 3 号黑体，二级 3 号楷体，三、四级同正文
  四、附件说明  3 号仿宋GB2312，正文下空一行，左空 2 字，全角冒号，名称后不标点
  五、署名      3 号仿宋GB2312，距正文末 3 个空行，以成文日期为准居中
  六、数字      Times New Roman
  七、段落      行距 28 磅，不允许标点溢出
  八、对齐      两端对齐

本脚本不猜、不看渲染图，直接读 docx 的 XML 下判断：
  · 字号从 w:sz（半磅）读，1 号=28pt…3 号=16pt、2 号=22pt
  · 字体从 w:rFonts/@w:eastAsia 读，数字走 @w:ascii
  · 行距从 w:spacing/@w:line + @w:lineRule 读
  · 缩进从 w:ind/@w:firstLineChars（按字符）读
用法：python audit_spec.py 文件.docx [--verbose]
退出码：0 全部通过；1 有用例不通过
"""
import re
import sys
import zipfile

from docx import Document
from docx.oxml.ns import qn

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

FONT_BODY = "仿宋_GB2312"
FONT_H1 = "黑体"
FONT_H2 = "楷体_GB2312"
FONT_TITLE = "方正小标宋简体"
FONT_NUM = "Times New Roman"
SZ_BODY = 32        # 3 号 16pt → w:sz 半磅 = 32
SZ_TITLE = 44       # 2 号 22pt → 44
LINE_28 = 560       # 28pt → twips
H2_LIMIT = 20       # 第九条：二级标题（不含序数）不超过 20 字
SIGN_LIMIT = 18     # 第九条：落款单位单行不超过 18 字

RE_H1 = re.compile(r"^[一二三四五六七八九十]+、")
RE_H2 = re.compile(r"^（[一二三四五六七八九十]+）")
RE_H3 = re.compile(r"^\d{1,2}\.[\u00a0 ]")
RE_H4 = re.compile(r"^（\d{1,2}）")
RE_ATT = re.compile(r"^附件：")
RE_BADDOT = re.compile(r"[。；，、,;\.]$")


# ------------------------------------------------------------------ 读取工具
def para_text(p):
    return "".join(t.text or "" for t in p.iter(W + "t"))


def runs_of(p):
    return list(p.iter(W + "r"))


def run_font(r):
    rPr = r.find(W + "rPr")
    if rPr is None:
        return None, None
    rf = rPr.find(W + "rFonts")
    ea = rf.get(W + "eastAsia") if rf is not None else None
    asc = rf.get(W + "ascii") if rf is not None else None
    return ea, asc


def run_size(r):
    rPr = r.find(W + "rPr")
    if rPr is None:
        return None
    sz = rPr.find(W + "sz")
    return int(sz.get(W + "val")) if sz is not None else None


def p_attr(p, tag, attr):
    pPr = p.find(W + "pPr")
    if pPr is None:
        return None
    el = pPr.find(W + tag)
    if el is None:
        return None
    return el.get(W + attr)


def has_p(p, tag):
    pPr = p.find(W + "pPr")
    return pPr is not None and pPr.find(W + tag) is not None


def body_sections(doc):
    """按 w:sectPr 把正文切成 [封面, 目录, 正文…]，返回段落列表（含表格）。"""
    chunks, cur = [], []
    for child in doc.element.body.iterchildren():
        if child.tag in (W + "p", W + "tbl"):
            cur.append(child)
            if child.tag == W + "p":
                pPr = child.find(W + "pPr")
                if pPr is not None and pPr.find(W + "sectPr") is not None:
                    chunks.append(cur)
                    cur = []
        elif child.tag == W + "sectPr":
            pass
    if cur:
        chunks.append(cur)
    return chunks


# ------------------------------------------------------------------ 审计主体
class Report:
    def __init__(self):
        self.rows = []          # (clause_no, clause_name, ok, detail)
        self.errors = []

    def add(self, no, name, ok, detail=""):
        self.rows.append((no, name, ok, detail))

    def fail(self, msg):
        self.errors.append(msg)


def classify(p):
    """判定段落角色，用于比对预期格式。"""
    txt = para_text(p).strip()
    if not txt:
        return "blank", txt
    # 2 号小标宋标题行（plain 版式的正文标题）单列一类，由第一条规范管辖
    for r in runs_of(p):
        if run_size(r) == SZ_TITLE and run_font(r)[0] == FONT_TITLE:
            return "title", txt
    if RE_ATT.match(txt):
        return "attach", txt
    if RE_H1.match(txt):
        return "h1", txt
    if RE_H2.match(txt):
        return "h2", txt
    if RE_H4.match(txt):
        return "h4", txt
    if RE_H3.match(txt):
        return "h3", txt
    return "body", txt


def find_sign_block(paras):
    """识别署名块：末尾的「成文日期」+ 其上若干同侧对齐的单位行，返回 (索引集合, 上方空行数)。

    只认居中或右对齐的非空段，遇到正文（两端对齐）立即停——否则会把正文末段算进署名。
    右对齐是 official 的默认落款方式（右空四字），所以要一并识别。
    """
    date_idx = None
    for i in range(len(paras) - 1, -1, -1):
        txt = para_text(paras[i]).strip()
        if re.match(r"^\d{4}年\d{1,2}月\d{1,2}日$", txt):
            date_idx = i
            break
    if date_idx is None:
        return set(), 0
    idxs = {date_idx}
    j = date_idx - 1
    while j >= 0:
        txt = para_text(paras[j]).strip()
        if not txt:
            break
        if p_attr(paras[j], "jc", "val") in ("center", "right") \
                and not RE_H1.match(txt) \
                and not RE_H2.match(txt) and len(txt) <= 40:
            idxs.add(j)
            j -= 1
            continue
        break
    blanks = 0
    k = j
    while k >= 0 and not para_text(paras[k]).strip():
        blanks += 1
        k -= 1
    return idxs, blanks


def audit(path, verbose=False):
    doc = Document(path)
    chunks = body_sections(doc)
    rep = Report()

    # 正文 chunk = 最后一个（含附件页）；封面/目录不参与正文条款
    main = chunks[-1] if chunks else []
    paras = [c for c in main if c.tag == W + "p"]
    tables = [c for c in main if c.tag == W + "tbl"]
    sign_idx, sign_blanks = find_sign_block(paras)

    # 三块切分：正文 → 附件说明 → 附件（另面编排）。
    # 附件页的「附件N」是 3 号黑体顶格，附件标题居中，都不受正文条款约束。
    def _first(pred):
        for i, p in enumerate(paras):
            if pred(i, p):
                return i
        return None

    att_note_idx = _first(lambda i, p: para_text(p).strip().startswith("附件："))
    att_page_idx = _first(
        lambda i, p: re.match(r"^附件\d*$", para_text(p).strip()) is not None
        and all(run_font(r)[0] == FONT_H1 for r in runs_of(p)
                if "".join(x.text or "" for x in r.iter(W + "t")).strip()))
    body_end = min([x for x in (att_note_idx, att_page_idx, len(paras)) if x is not None])
    # 附件说明块：首行「附件：」+ 其后左缩进与名称对齐的续行
    note_idx = set()
    if att_note_idx is not None:
        note_idx.add(att_note_idx)
        j = att_note_idx + 1
        while j < len(paras) and j < (att_page_idx or len(paras)):
            txt = para_text(paras[j]).strip()
            if not txt:
                break
            left = p_attr(paras[j], "ind", "left")
            if left is not None and int(left) >= 900:
                note_idx.add(j)
                j += 1
                continue
            break

    def role_of(i):
        if i in sign_idx:
            return "sign", para_text(paras[i]).strip()
        if i in note_idx:
            return "attach", para_text(paras[i]).strip()
        return classify(paras[i])

    # ---------------- 一、标题（2 号方正小标宋简体、居中）
    title_ok, title_detail = False, "未找到 2 号小标宋标题"
    for p in doc.element.body.iter(W + "p"):
        txt = para_text(p).strip()
        if not txt or len(txt) > 60:
            continue
        for r in runs_of(p):
            if run_size(r) == SZ_TITLE and (run_font(r)[0] == FONT_TITLE):
                jc = p_attr(p, "jc", "val")
                if jc in ("center", None):
                    title_ok = True
                    title_detail = f"「{txt}」2 号 {FONT_TITLE} 居中"
                    break
        if title_ok:
            break
    rep.add(1, "标题 2 号方正小标宋简体、居中", title_ok, title_detail)

    # ---------------- 二、正文 3 号仿宋GB2312
    bad_body = []
    for i, p in enumerate(paras[:body_end]):
        role, txt = role_of(i)
        if role in ("blank", "attach", "sign", "title",
                    "h1", "h2", "h3", "h4"):
            continue
        for r in runs_of(p):
            t = "".join(x.text or "" for x in r.iter(W + "t"))
            if not t.strip():
                continue
            ea, _ = run_font(r)
            sz = run_size(r)
            if ea != FONT_BODY or sz != SZ_BODY:
                bad_body.append((role, txt[:26], ea, sz))
                break
    rep.add(2, f"正文段落 3 号（{SZ_BODY//2}pt）{FONT_BODY}",
            not bad_body,
            "全部符合" if not bad_body else f"{len(bad_body)} 段不符，例：{bad_body[:3]}")

    # ---------------- 三、层次序数 + 各级字体
    lvl_font = {"h1": FONT_H1, "h2": FONT_H2, "h3": FONT_BODY, "h4": FONT_BODY}
    bad_lvl, order_seq, order_bad = [], [], []
    for i, p in enumerate(paras[:body_end]):
        role, txt = role_of(i)
        if role not in lvl_font:
            continue
        want = lvl_font[role]
        for r in runs_of(p):
            t = "".join(x.text or "" for x in r.iter(W + "t"))
            if not t.strip():
                continue
            ea, _ = run_font(r)
            if ea != want or run_size(r) != SZ_BODY:
                bad_lvl.append((role, txt[:24], ea, run_size(r)))
                break
        order_seq.append(role)
        # 逐级：出现三级前必须有二级，出现四级前必须有三级
        if role == "h3" and "h2" not in order_seq:
            order_bad.append(("跳级 1.→ 无（一）", txt[:24]))
        if role == "h4" and "h3" not in order_seq:
            order_bad.append(("跳级（1）→ 无 1.", txt[:24]))
    rep.add(3, "层次：一、黑体／（一）楷体／1.（1）仿宋，序数不跳级",
            not bad_lvl and not order_bad,
            "全部符合" if not (bad_lvl or order_bad)
            else f"字体 {len(bad_lvl)} 处 / 序数 {len(order_bad)} 处，例：{(bad_lvl + order_bad)[:3]}")

    # ---------------- 四、附件说明
    atts = [paras[i] for i in range(len(paras)) if role_of(i)[0] == "attach"]
    att_bad = []
    for p in atts:
        txt = para_text(p).strip()
        ind = p_attr(p, "ind", "left")
        first = txt.startswith("附件：")
        # 首行左空 2 字（640twips）；多附件的续行再让出「附件：」三字（320×3）
        want_left = 640 if first else 1600
        ok_left = ind is not None and abs(int(ind) - want_left) <= 60
        # 只有首行带「附件：」，且必须是全角冒号
        ok_colon = ("：" in txt and ":" not in txt.split("：")[0]) if first else True
        ok_nodot = not RE_BADDOT.search(txt)
        font_ok = all(run_font(r)[0] == FONT_BODY
                      for r in runs_of(p)
                      if "".join(x.text or "" for x in r.iter(W + "t")).strip())
        if not (ok_left and ok_colon and ok_nodot and font_ok):
            att_bad.append((txt[:22], f"左缩进={ind}(应{want_left})",
                            f"冒号={ok_colon}", f"无尾标点={ok_nodot}",
                            f"字体={font_ok}"))
    rep.add(4, "附件说明：左空 2 字、全角冒号、名称后无标点",
            not att_bad,
            (f"{len(atts)} 行全部符合" if not att_bad
             else f"{att_bad}"))

    # ---------------- 五、署名
    sign_ok, sign_detail = False, "未识别到署名块"
    if sign_idx:
        dp = paras[max(sign_idx)]
        jc = p_attr(dp, "jc", "val")
        font_bad = [run_font(r)[0] for r in runs_of(dp)
                    if "".join(x.text or "" for x in r.iter(W + "t")).strip()
                    and run_font(r)[0] != FONT_BODY]
        aligns = {p_attr(paras[i], "jc", "val") for i in sign_idx}
        # 全块同一侧（居中或右对齐），日期行必须随大流
        ok_align = len(aligns) == 1 and aligns <= {"center", "right"} and jc in aligns
        sign_ok = sign_blanks >= 3 and ok_align and not font_bad
        sign_detail = (f"日期「{para_text(dp).strip()}」其上空白段 {sign_blanks} 个、"
                       f"署名 {len(sign_idx)} 行、对齐={aligns or '未设置'}、"
                       f"字体={'仿宋_GB2312' if not font_bad else font_bad}")
    rep.add(5, "署名：距正文 3 个空行、整块居中或右对齐、3 号仿宋", sign_ok, sign_detail)

    # ---------------- 六、数字 Times New Roman
    bad_num = []
    for p in doc.element.body.iter(W + "p"):
        for r in runs_of(p):
            t = "".join(x.text or "" for x in r.iter(W + "t"))
            if not re.search(r"\d", t):
                continue
            _, asc = run_font(r)
            if asc != FONT_NUM:
                bad_num.append((t[:20], asc))
    rep.add(6, "数字统一 Times New Roman", not bad_num,
            "全部符合" if not bad_num else f"{len(bad_num)} 处，例：{bad_num[:3]}")

    # ---------------- 七、行距 28 磅 + 不溢出标点
    bad_line, bad_punct = [], []
    for i, p in enumerate(paras):
        role, txt = role_of(i)
        if role in ("blank", "title"):
            continue
        line = p_attr(p, "spacing", "line")
        rule = p_attr(p, "spacing", "lineRule") or "auto"
        if line is None or int(line) != LINE_28 or rule != "exact":
            bad_line.append((txt[:22], line, rule))
        if p.find(W + "pPr") is None or p.find(W + "pPr").find(W + "overflowPunct") is None:
            bad_punct.append(txt[:22])
    # 文档级兜底：w:settings/w:compat/w:overflowPunct
    doc_level = False
    with zipfile.ZipFile(path) as z:
        s = z.read("word/settings.xml").decode("utf-8", "ignore")
        doc_level = "<w:overflowPunct" in s
    punct_ok = not bad_punct or doc_level
    rep.add(7, "行距固定 28 磅、标点不溢出",
            not bad_line and punct_ok,
            f"行距不符 {len(bad_line)} 段 / 缺 overflowPunct {len(bad_punct)} 段"
            + (f"，文档级已开启" if doc_level else "")
            + ("" if not bad_line else f"，例：{bad_line[:3]}"))

    # ---------------- 八、两端对齐
    bad_jc = []
    for i, p in enumerate(paras[:body_end]):
        role, txt = role_of(i)
        if role in ("blank", "attach", "sign"):
            continue
        jc = p_attr(p, "jc", "val")
        if role in ("body", "h1", "h2", "h3", "h4") and jc not in ("both", None):
            bad_jc.append((txt[:22], jc))
    rep.add(8, "正文两端对齐", not bad_jc,
            "全部符合" if not bad_jc else f"{len(bad_jc)} 段，例：{bad_jc[:3]}")

    # ---------------- 九、体例（本 skill 追加，不在《规范》八条之内）
    # 三条都只在 official 版式下成立，读结构不读观感：
    #   9.1 次级标题「（一）××」不宜超过 20 字，否则半页楷体与正文分不开
    #   9.2 落款单位一行不宜超过 18 字，过长应拆作「学院 / 班级」两行
    #   9.3 封面：班级名与活动名同字体；活动名第二行（副标题）右对齐
    style_bad = []
    for i, p in enumerate(paras[:body_end]):
        role, txt = role_of(i)
        if role == "h2":
            bare = re.sub(r"^（[一二三四五六七八九十百]+）", "", txt)
            if len(bare) > H2_LIMIT:
                style_bad.append(f"二级标题 {len(bare)} 字：{bare[:14]}…")
    for i in sorted(sign_idx):
        t = para_text(paras[i]).strip()
        if re.match(r"^\d{4}年", t):
            continue
        if len(t) > SIGN_LIMIT:
            style_bad.append(f"落款 {len(t)} 字：{t[:14]}…")

    # 封面项只在 cover 版式（封面 / 目录 / 正文 3 节）下检查；
    # plain 版式没有封面，22pt 小标宋标题行是正文标题，不适用这两条
    if len(chunks) >= 3:
        cover_ps = [p for p in (chunks[0] if chunks else [])
                    if p.tag == W + "p" and para_text(p).strip()]
        title_rows = [p for p in cover_ps
                      if any(run_size(r) == SZ_TITLE and run_font(r)[0] == FONT_TITLE
                             for r in runs_of(p))]
        if title_rows:
            first = cover_ps.index(title_rows[0])
            above = cover_ps[:first]
            if above:
                head_runs = [run_font(r)[0] for r in runs_of(above[-1])
                             if "".join(x.text or "" for x in r.iter(W + "t")).strip()]
                if head_runs and head_runs[0] != FONT_TITLE:
                    style_bad.append(
                        f"封面班级名用 {head_runs[0]}，应与活动名同为 {FONT_TITLE}")
            if len(title_rows) > 1:
                jc2 = p_attr(title_rows[1], "jc", "val")
                # 副标题两种排法都合规：右对齐（主题+副题）或全居中（title_align=center）
                if jc2 not in ("right", "center"):
                    style_bad.append(f"活动名第二行须右对齐或居中，实际={jc2}")
    rep.add(9, "体例：次级标题≤20 字、落款≤18 字、封面字体与副题对齐",
            not style_bad,
            "全部符合" if not style_bad else f"{len(style_bad)} 处：{style_bad[:3]}")

    # ---------------- 附加：网格与页码（GB 支撑项）
    extra = []
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    pitch = re.findall(r'<w:docGrid[^/]*w:linePitch="(\d+)"', xml)
    extra.append(("文档网格 linePitch=560（对应 28 磅）",
                  bool(pitch) and all(p == "560" for p in pitch), str(set(pitch))))
    extra.append(("段落总段数", True, f"{len(paras)} 段 / 表格 {len(tables)} 个"))

    # ---------------- 输出
    print(f"\n文件：{path}")
    print(f"{'条':<3}{'规范条款':<40}{'结果':<6}")
    print("-" * 78)
    all_ok = True
    for no, name, ok, detail in rep.rows:
        all_ok = all_ok and ok
        print(f"{no:<3}{name:<40}{'通过' if ok else '未通过':<6}")
        if detail and (verbose or not ok):
            print(f"     {detail}")
    print("-" * 78)
    for name, ok, detail in extra:
        print(f"  {'·' if ok else '!'} {name}：{detail}")
    print("-" * 78)
    if all_ok:
        print("八条全部通过")
    else:
        print("存在未通过项，见上")
    return 0 if all_ok else 1


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    sys.exit(audit(sys.argv[1], "--verbose" in sys.argv))
