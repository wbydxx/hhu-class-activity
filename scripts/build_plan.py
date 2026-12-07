# -*- coding: utf-8 -*-
"""命令行入口：内容 JSON -> 公文版 .docx（活动策划书 / 活动总结 / 会议纪要）

默认产出**公文版**（正文严格按《公文格式设置规范》/ GB/T 9704-2012）。

用法：
  python build_plan.py content.json -o 策划书.docx                 # 公文版 + 封面目录
  python build_plan.py content.json -o 策划书.docx --layout plain   # 纯公文，无封面无目录
  python build_plan.py content.json -o 策划书.docx --gov-margin     # 用 GB 版心
  python build_plan.py content.json -o 策划书.docx --style plan     # 学院策划书版（非公文）
  python build_plan.py content.json -o 策划书.docx --no-toc
  python build_plan.py content.json -o 策划书.docx --logo school-college   # 换封面标识
  python build_plan.py 纪要.json -o 纪要.docx --doc-type meeting    # 会议纪要
  python build_plan.py content.json -o 策划书.docx --pdf            # 顺带转 PDF 目检
  python build_plan.py --fonts                                      # 查看字体回退情况

目录页码：默认先出探针版 → 用 WPS/Word 转 PDF → 定位各章页码 → 回填正式版。
机器上没有 WPS/Word/pywin32 时自动降级为「只画点线不写页码」。
"""
import argparse
import datetime
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import hhu_docx  # noqa: E402

try:
    from profile import load_profile, resolve_logo
    _PROFILE = load_profile()
except Exception:
    _PROFILE = {}
    resolve_logo = None
DEFAULT_CLASS = _PROFILE.get("class_short") or "本班"
DEFAULT_ORG = _PROFILE.get("college_full") or ""
TITLE_WRAP = 16

CN_MAP = {"〇": 0, "一": 1, "二": 2, "三": 3, "四": 4,
          "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def _wrap_title(text, width=TITLE_WRAP):
    text = text.strip()
    if len(text) <= width:
        return [text]
    for sep in ("——", "·", "：", "，", " "):
        idx = text.find(sep)
        if 0 < idx < len(text) - 1 and idx <= width + 4:
            return [text[:idx + len(sep)].strip(),
                    text[idx + len(sep):].strip()]
    return [text[:width], text[width:]]


def parse_cn_date(s):
    """「二〇二六年十月」→ (2026, 10, None)；解析不出返回 None。"""
    if not s:
        return None
    m = re.match(r"^([〇一二三四五六七八九]{4})年(.*?)月$", s)
    if not m:
        return None
    year = int("".join(str(CN_MAP[c]) for c in m.group(1)))
    ms = m.group(2)
    if ms.isdigit():
        month = int(ms)
    else:
        if ms == "十":
            month = 10
        elif ms.startswith("十") and len(ms) == 2:
            month = 10 + CN_MAP.get(ms[1], 0)
        else:
            month = CN_MAP.get(ms, None)
    if not month:
        return None
    return year, month, None


def normalize(meta):
    """补齐派生字段，调用方只需填写活动本身的信息。"""
    m = dict(meta)
    m.setdefault("style", "official")        # 默认公文版
    # doc_type：plan=策划书（封面+目录+正文）；summary=活动总结；
    #            meeting=会议纪要。后两者都是纯公文，无封面无目录。
    m.setdefault("doc_type", "plan")
    if m["doc_type"] in ("summary", "meeting"):
        m.setdefault("layout", "plain")
        m.setdefault("toc", False)
    else:
        m.setdefault("layout", "cover")
        m.setdefault("toc", m.get("layout") == "cover")
    cls = (m.get("class_name") or DEFAULT_CLASS).strip()
    m["class_name"] = cls
    m.setdefault("class_full_name", f"{DEFAULT_ORG}{cls}")

    # 封面标识：content.json 里写了 logo 就用它（变体名 / 图片路径都认），
    # 没写才走班级档案。两者都没有时回落内置「校徽 + 校名」。
    if resolve_logo is not None:
        src = m.get("logo") or _PROFILE.get("logo") or "school"
        logo_path, logo_w = resolve_logo(src)
        m["logo_path"] = str(logo_path) if logo_path else ""
        m["logo_width"] = logo_w
    # 主办默认取本班团支部（符合「主办必本班、可含或含团支部」的约定）；
    # 不再自动补承办——是否标承办、联合主办由写 content 时显式决定，
    # 避免自动塞一行截断的「××班委」。
    m.setdefault("organizer", f"{m['class_full_name']}{_PROFILE.get('organizer_suffix') or ''}")

    at = m.get("activity_title") or ""
    if isinstance(at, str):
        m["activity_title"] = _wrap_title(at)
    m["activity_title_str"] = "".join(m["activity_title"])

    today = datetime.date.today()
    if not m.get("date_cn"):
        m["date_cn"] = hhu_docx.build_date_cn(today.year, today.month)

    # 成文日期：GB/T 9704 要求阿拉伯数字标全年月日
    if not m.get("doc_date"):
        got = parse_cn_date(m.get("date_cn"))
        y, mo = (got[0], got[1]) if got else (today.year, today.month)
        m["doc_date"] = (y, mo, today.day if (y, mo) ==
                         (today.year, today.month) else 1)
    dd = m["doc_date"]
    if isinstance(dd, str):
        dd = tuple(int(x) for x in re.findall(r"\d+", dd))
    m["sign_date"] = m.get("sign_date") or hhu_docx.build_date_arabic(*dd)

    if not m.get("header_text"):
        m["header_text"] = f"{cls}「{m['activity_title_str']}」活动"
    # 落款单位：公文版要写发文机关全称
    if not m.get("sign_unit"):
        m["sign_unit"] = m.get("organizer") if m.get("style") == "official" \
            else m.get("class_full_name")

    for i, sec in enumerate(m.get("sections", []), 1):
        if sec["title"][0] not in "一二三四五六七八九十":
            sec["title"] = f"{hhu_docx.cn_section(i)}、{sec['title']}"
    return m


def to_pdf(docx_path, pdf_path=None):
    """用 WPS / Word COM 转 PDF。"""
    pdf_path = pdf_path or os.path.splitext(docx_path)[0] + ".pdf"
    try:
        import win32com.client as win32
    except ImportError:
        print("[pdf] 未安装 pywin32，跳过")
        return None
    import pythoncom
    pythoncom.CoInitialize()
    for prog in ("Kwps.Application", "Word.Application"):
        try:
            app = win32.Dispatch(prog)
        except Exception:
            continue
        try:
            try:
                app.Visible = False
            except Exception:
                pass
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            d = app.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
            try:
                d.Fields.Update()
            except Exception:
                pass
            d.ExportAsFixedFormat(os.path.abspath(pdf_path), 17)
            d.Close(0)
            app.Quit()
            print(f"[pdf] {pdf_path}")
            return pdf_path
        except Exception as e:
            print(f"[pdf] {prog} 失败: {e}")
            try:
                app.Quit()
            except Exception:
                pass
    return None


def sign_orphan(pdf_path):
    """是否存在「只剩落款」的页（GB/T 9704 要求署名与正文同面）。

    落款可能被推到正文之后、附件页之前的独立一页，所以要逐页找
    成文日期所在页，而不是只看最后一页。判据：该页文本行数很少
    （落款 2-3 行 + 页码），且含成文日期。
    """
    try:
        import pymupdf
    except ImportError:
        return False
    doc = pymupdf.open(pdf_path)
    orphan = False
    for pg in doc:
        raw = pg.get_text()
        lines = [l.strip() for l in raw.splitlines() if l.strip()]
        # pymupdf 会在中文与数字之间插空格（「2026 年10 月29 日」），先压掉
        flat = re.sub(r"\s+", "", raw)
        if len(lines) <= 4 and re.search(r"\d{4}年\d{1,2}月\d{1,2}日", flat):
            orphan = True
            break
    doc.close()
    return orphan


def locate_pages(pdf_path, titles, header_text=None):
    """定位各章标题所在页，换算成正文页码（正文从第 1 页起）。

    锚点用「一、活动背景」这种带层次序数的整行标题，而不是裸标题：
    裸标题会误命中附件名（如「附件：1. 2026级软件工程2班第一次全体班会签到表」
    里就含活动全名），也会误命中目录页。加编号后唯一性足够。
    """
    try:
        import pymupdf
    except ImportError:
        return {}
    doc = pymupdf.open(pdf_path)
    texts = [p.get_text() for p in doc]
    norm = lambda s: (s or "").replace(" ", "").replace("·", "") \
        .replace("　", "").replace("\u00a0", "")

    def has(page_text, needle):
        return needle in norm(page_text)

    # 1) 先找目录页：含「目录」且至少命中一半标题
    toc_idx = None
    for i, t in enumerate(texts):
        if not has(t, "目录"):
            continue
        if sum(1 for x in titles if has(t, norm(x))) >= len(titles) // 2:
            toc_idx = i
            break
    start = (toc_idx + 1) if toc_idx is not None else 0

    # 2) 逐章按「一、标题」定位，且页码必须单调不减（防止回头命中目录或附件）
    page_map = {}
    cursor = start
    for n, title in enumerate(titles, start=1):
        tk = norm(title)
        for name in (f"{hhu_docx.cn_num(n)}、{tk}", tk):
            found = None
            for i in range(cursor, len(texts)):
                if has(texts[i], name):
                    found = i
                    break
            if found is not None:
                page_map[title] = found - start + 1
                cursor = found
                break
    doc.close()
    return page_map


def main():
    ap = argparse.ArgumentParser(description="内容 JSON -> 公文版 docx（策划书 / 总结 / 纪要）")
    ap.add_argument("content", nargs="?", help="内容 JSON 路径")
    ap.add_argument("-o", "--out", help="输出 docx 路径")
    ap.add_argument("--style", choices=["official", "plan", "academy"],
                    help="official=公文版（默认，按《公文格式设置规范》）；"
                         "plan=班级策划书体例；academy=院级策划书体例")
    ap.add_argument("--layout", choices=["cover", "plain"],
                    help="cover=封面+目录+正文（默认），plain=纯公文无封面")
    ap.add_argument("--doc-type", choices=["plan", "summary", "meeting"],
                    help="plan=活动策划书（默认）；summary=活动总结；"
                         "meeting=会议纪要。后两者自动无封面无目录")
    ap.add_argument("--logo",
                    help="封面标识：school（默认，校徽+校名）/ school-college "
                         "（含院名）/ emblem / name / none，也可直接给图片路径")
    ap.add_argument("--gov-margin", action="store_true",
                    help="使用 GB/T 9704 版心（上37mm 左28mm，版心156×225mm）")
    ap.add_argument("--no-toc", action="store_true", help="不生成目录页")
    ap.add_argument("--pdf", action="store_true",
                    help="同时输出 PDF。仅供本地目检用，交付物只给 docx，不要加这个参数")
    ap.add_argument("--no-auto-toc", action="store_true", help="不自动校准目录页码")
    ap.add_argument("--font-mode", choices=["spec", "local"], default=None,
                    help="spec=字体名按规范写（默认，文件合规）；"
                         "local=写本机可用字体（预览所见即所得）")
    ap.add_argument("--fonts", action="store_true", help="打印字体回退情况")
    args = ap.parse_args()

    if args.fonts:
        import fonts
        print(fonts.report())
        miss = fonts.missing()
        if miss:
            print("规范要求但本机未安装：" + "、".join(miss))
            print("  → 生成的 docx 仍按规范字体名声明（合规优先），"
                  "本机显示由 Word/WPS 自动替换；")
            print("  → 若只想看本机显示效果，加 --font-mode local。")
        return 0

    if not args.content:
        ap.error("缺少内容 JSON 路径")

    with open(args.content, encoding="utf-8") as f:
        meta = json.load(f)

    if args.style:
        meta["style"] = args.style
    if args.layout:
        meta["layout"] = args.layout
    if args.doc_type:
        meta["doc_type"] = args.doc_type
    if args.logo:
        meta["logo"] = args.logo
    if args.gov_margin:
        meta["gov_margin"] = True
    if args.no_toc:
        meta["toc"] = False
    if args.font_mode:
        meta["font_mode"] = args.font_mode

    meta = normalize(meta)
    out = os.path.abspath(args.out or os.path.splitext(args.content)[0] + ".docx")

    titles = [s["title"] for s in meta["sections"]]
    need_toc = meta.get("toc", True) and meta.get("layout") == "cover" \
        and not args.no_auto_toc
    # 落款同面探测对所有版式都跑：纯公文总结同样可能把落款挤到单独一页
    # （GB/T 9704 要求署名与正文同面），不能只在校目录页码时才检查。
    probe = os.path.join(os.path.dirname(out), "_probe_plan.docx")
    pdf = None
    if need_toc or meta.get("doc_type") == "summary":
        hhu_docx.build(meta, probe)
        pdf = to_pdf(probe)
    if need_toc and pdf:
        page_map = locate_pages(pdf, titles, meta.get("header_text"))
        if page_map and len(page_map) == len(titles):
            meta["page_map"] = page_map
            print("[toc] 页码：" + "  ".join(f"{k}={v}"
                                             for k, v in page_map.items()))
        else:
            print(f"[toc] 页码定位不完整（{len(page_map)}/{len(titles)}），"
                  f"目录将不显示页码")
    if pdf and sign_orphan(pdf):
        # 逐档压缩署名前的 3 个空行（12 → 6 磅），直到落款与正文同面
        for pt in (12, 6):
            meta["sign_tight"] = pt
            hhu_docx.build(meta, probe)
            pdf2 = to_pdf(probe, pdf)
            if pdf2 and not sign_orphan(pdf2):
                print(f"[sign] 落款原被推到单独一页，"
                      f"署名前空行压至 {pt} 磅后回到正文页")
                break
        else:
            meta.pop("sign_tight", None)
            print("[sign] 落款仍无法与正文同面（末页内容过多），"
                  "建议精简正文或减少附件说明")
    if pdf is not None:
        for f in (probe, os.path.splitext(probe)[0] + ".pdf"):
            try:
                os.remove(f)
            except OSError:
                pass

    hhu_docx.build(meta, out)
    print(f"[docx] {out}")

    if args.pdf:
        to_pdf(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
