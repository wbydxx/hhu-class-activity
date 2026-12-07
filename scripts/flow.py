# -*- coding: utf-8 -*-
"""交互流程编排：问 -> 答 -> 记 -> 生成 -> 回执，一步一个命令。

设计原则（为什么不是一个大脚本全自动跑完）：
    策划书、总结、纪要都必须先拿到活动事实。全自动等于替你猜事实，
    猜错就要整份返工。所以这里把流程拆成可停顿的五步，每一步都能
    单独跑、单独看结果，中途退出也不丢进度（进度记在会话文件里）。

用法：
    python scripts/flow.py status                          看进度和下一步
    python scripts/flow.py ask                             问下一题（一次只一题）
    python scripts/flow.py ask --all                       一次列出全部待问
    python scripts/flow.py answer title=读书分享会 time=11月20日
    python scripts/flow.py answer venue=默认                 表示这一项按默认
    python scripts/flow.py draft                           用档案+答案生成骨架 JSON
    python scripts/flow.py build                           生成 docx 并跑两道校验
    python scripts/flow.py receipt                         出回执卡（交付时贴给使用者）
    python scripts/flow.py reset [--phase plan]            清空会话重来

阶段：plan=策划书 / summary=活动总结 / meeting=会议纪要
"""
import argparse
import json
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
ASSETS = ROOT / "assets"
sys.path.insert(0, str(HERE))

import intake          # noqa: E402
import session as sess  # noqa: E402
from profile import (LOGO_HINTS, LOGO_VARIANTS, load_profile,  # noqa: E402
                     logo_report)

PY = sys.executable
PHASE_NAME = intake.PHASE_NAME
CN = "〇一二三四五六七八九"
PENDING_MARK = "【待写"

# 回执里把内部 id 翻成人话，使用者不用看英文字段名
Q_LABEL = {
    "title": "活动名称", "time": "时间", "venue": "地点", "audience": "面向对象",
    "organizer": "主办与承办", "logo": "封面标识", "extras": "附件",
    "actual": "实际执行情况", "extra": "补充情况", "naming": "数据与点名",
    "receiver": "用途", "kind": "会议名称", "when_where": "时间地点形式",
    "who": "主持、记录与出席", "topics": "讨论与结论", "tasks": "任务分工",
    "names": "是否写姓名", "scope": "发送范围",
}


# ------------------------------------------------------------------ 中文日期
def cn_small(n):
    """1-31 -> 中文。"""
    n = int(n)
    if n < 10:
        return CN[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + CN[n - 10]
    if n % 10 == 0:
        return CN[n // 10] + "十"
    return CN[n // 10] + "十" + CN[n % 10]


def cn_year(y):
    return "".join(CN[int(c)] for c in str(y))


def parse_when(text, today=None):
    """从人话里抽年月日：'2026年11月20日晚上' / '11月20日' / '本月'。"""
    today = today or datetime.now()
    text = str(text or "")
    y = re.search(r"(20\d{2})\s*年", text)
    m = re.search(r"(\d{1,2})\s*月", text)
    d = re.search(r"(\d{1,2})\s*[日号]", text)
    year = int(y.group(1)) if y else today.year
    month = int(m.group(1)) if m else today.month
    if not 1 <= month <= 12:
        month = today.month
    day = int(d.group(1)) if d else None
    if day is not None and not 1 <= day <= 31:
        day = None
    return year, month, day


def date_cn(text):
    year, month, _ = parse_when(text)
    return "%s年%s月" % (cn_year(year), cn_small(month))


def time_line(text):
    """正文「活动时间及地点」里的时间句：公文正文用阿拉伯数字，与成品一致。"""
    year, month, day = parse_when(text)
    raw = str(text or "").strip()
    clock = re.search(r"(\d{1,2}\s*[:：]\s*\d{2}\s*[—\-~至到]\s*\d{1,2}\s*[:：]\s*\d{2})", raw)
    if not clock:
        clock = re.search(r"(\d{1,2}\s*[:：]\s*\d{2})", raw)
    week = re.search(r"[（(]\s*(周[一二三四五六日天])\s*[)）]", raw)
    if day:
        head = "%d年%d月%d日" % (year, month, day)
    else:
        head = "%d年%d月（具体日期另行通知）" % (year, month)
    if week:
        head += "（%s）" % week.group(1)
    if clock:
        head += clock.group(1).replace("：", ":").replace(" ", "")
    return head


def split_org(text, default_org, default_co):
    """「A 主办，B 承办」-> (A, B)；只给一个单位就当主办单位。"""
    t = str(text or "").strip()
    if not t:
        return default_org, default_co
    if "承办" in t:
        head, tail = t.split("承办", 1)
        head = re.sub(r"主办|[，,]", "", head).strip()
        tail = tail.strip(" 　，,。；;")
        return (head or default_org), (tail or default_co)
    return re.sub(r"主办", "", t).strip(" 　，,。；;") or default_org, default_co


# ------------------------------------------------------------------ 问题清单
def phase_questions(phase, profile, content=None):
    known, ask = intake.questions(phase, profile, content)
    return known, ask


def todo_of(phase, profile, data, content=None):
    """未答的题（保持 intake 原顺序：必填项在前，标识这种拦路项不会被挤掉）。"""
    _, ask = phase_questions(phase, profile, content)
    done = sess.answered_ids(data, phase)
    todo = [q for q in ask if q["id"] not in done]
    # 必填项永远排最前，避免「问了三条却都不是核心问题」
    return [q for q in todo if q.get("required")] + [q for q in todo if not q.get("required")]


CONTENT_SUFFIX = {"plan": "-content.json", "meeting": "-minutes-content.json"}


def content_path(data, phase):
    saved = (data.get("deliverables") or {}).get("content_" + phase)
    if saved:
        p = Path(saved)
        if not p.is_absolute():
            p = Path.cwd() / p
        if p.is_file():
            return p
    act = sess.safe_name(data.get("activity") or "")
    cand = Path.cwd() / (act + CONTENT_SUFFIX.get(phase, "-content.json"))
    return cand if cand.is_file() else None


def read_content(path):
    try:
        with open(str(path), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


# ------------------------------------------------------------------ 骨架生成
def _meta_plan(profile, ans):
    short = profile.get("class_short") or "班级"
    college = profile.get("college_full") or ""
    title = ans.get("title") or "班级活动"
    default_org = "%s%s班委" % (college, short)
    default_co = ("%s%s" % (college, short) +
                  (profile.get("organizer_suffix") or ""))
    organizer, co = split_org(ans.get("organizer"), default_org, default_co)
    return {
        "_draft_from": "flow.py draft",
        "_todo": "把正文里所有【待写…】段落换成真实内容，然后 flow.py build",
        "class_name": short,
        "class_full_name": "%s%s" % (college, short),
        "organizer": organizer,
        "co_organizer": co,
        "activity_title": split_title(title),
        "date_cn": date_cn(ans.get("time") or ""),
        "header_text": "%s %s" % (short, title),
        "attachments": [] if ans.get("extras_budget") == "不需要经费预算表" else ["活动人员安排表", "经费预算表"],
    }


def split_title(title, max_len=20):
    t = str(title or "").strip()
    if len(t) <= max_len:
        return [t]
    head = t[:max_len]
    for sep in ("，", "、", "·", "；", " "):
        idx = head.rfind(sep)
        if idx >= 6:
            return [t[:idx].strip("，、·； "), t[idx + 1:].strip()]
    return [t[:max_len], t[max_len:]]


def skeleton_plan(profile, ans):
    meta = _meta_plan(profile, ans)
    count = int(profile.get("student_count") or 0)
    audience = ans.get("audience") or (
        "%s全体同学，共 %d 人" % (profile.get("class_short") or "本班", count) if count
        else "本班全体同学")
    venue = ans.get("venue") or profile.get("default_venue") or "学院教室"
    platform = profile.get("report_platform") or ""
    advisor = profile.get("advisor_title") or "班导师"

    meta["sections"] = [
        {"title": "活动背景", "blocks": [
            {"type": "p", "text": PENDING_MARK + "】写清为什么要办：学院或上级的具体要求、班级当前的真实问题（学风、凝聚力、阶段任务），两三段，落到事实上，不写「为了丰富生活」这类空话。"}]},
        {"title": "活动主题", "blocks": [
            {"type": "p", "text": PENDING_MARK + "】一句主题 + 两三句说明主题含义，与活动名呼应，不超过 200 字。"}]},
        {"title": "活动目的及意义", "blocks": [
            {"type": "p", "text": PENDING_MARK + "】分点写 3—4 条具体目的（能力、关系、学风等），每条要能对应后面的活动流程，不写套话。"}]},
        {"title": "活动时间及地点", "blocks": [
            {"type": "plain", "text": "时间：" + time_line(ans.get("time") or "")},
            {"type": "plain", "text": "地点：" + str(venue)},
            {"type": "p", "text": PENDING_MARK + "】说明场地如何借用、是否需要报备" +
             ("（依托%s完成）" % platform if platform else "") + "。"}]},
        {"title": "活动面向对象", "blocks": [
            {"type": "plain", "text": str(audience)}]},
        {"title": "活动流程", "blocks": [
            {"type": "h2", "text": "（一）前期准备"},
            {"type": "p", "text": PENDING_MARK + "】筹备分工、材料准备、通知与报名方式，写到可执行。"},
            {"type": "h2", "text": "（二）活动开展"},
            {"type": "p", "text": PENDING_MARK + "】按时间段写清每个环节做什么、谁负责、大致时长；与「活动目的」逐条对应。"},
            {"type": "h2", "text": "（三）后期收尾"},
            {"type": "p", "text": PENDING_MARK + "】场地清理、材料归档、总结与反馈收集。"}]},
        {"title": "活动可行性分析", "blocks": [
            {"type": "h2", "text": "（一）人员保障"},
            {"type": "p", "text": PENDING_MARK + "】班团组织统筹，%s指导。" % advisor},
            {"type": "h2", "text": "（二）场地与物资条件"},
            {"type": "p", "text": PENDING_MARK + "】结合「%s」的实际条件说明。" % venue},
            {"type": "h2", "text": "（三）时间安排"},
            {"type": "p", "text": PENDING_MARK + "】避开课程与考试周，说明时间冲突的应对。"},
            {"type": "h2", "text": "（四）安全与合规"},
            {"type": "p", "text": PENDING_MARK + "】人身安全、场地安全、内容合规，写明责任人。"}]},
        {"title": "注意事项", "blocks": [
            {"type": "list", "items": [
                PENDING_MARK + "】按实际补充 3—5 条，覆盖纪律、安全、应急联系人、突发情况处置。"]}]},
        {"title": "经费预算", "blocks": [
            {"type": "p", "text": PENDING_MARK + "】列出支出项与金额；无支出就写「本次活动不向学生收取任何费用」。"}]},
    ]
    return meta


def skeleton_meeting(profile, ans):
    short = profile.get("class_short") or "班级"
    college = profile.get("college_full") or ""
    kind = ans.get("kind") or "班委筹备会"
    when = ans.get("when_where") or ""
    who = ans.get("who") or ""

    v = re.search(r"(教学楼|实验楼|会议室|报告厅|活动室|教室)[^\s，,。；;]{0,14}", when)
    if not v:
        v = re.search(r"([\u4e00-\u9fa5]{2,10}(?:会议室|报告厅|活动室))", when)
    form = "线上" if "线上" in when or "腾讯会议" in when else "线下"
    host = re.search(r"([\u4e00-\u9fa5]{2,6})(?=主持)", who)
    rec = re.search(r"([\u4e00-\u9fa5]{2,6})(?=记录)", who)

    at = re.search(r"应到\s*(\d+)\s*人", who)
    actual = re.search(r"实到\s*(\d+)\s*人", who)
    if at and actual:
        attend = "班委成员应到%s人，实到%s人" % (at.group(1), actual.group(1))
    elif at:
        attend = "应到%s人，实到人数待补" % at.group(1)
    else:
        attend = "【待补】应到、实到人数"
    if re.search(r"无[人]?请假|没人请假|全员出席", who):
        leave = "无"
    else:
        lv = re.search(r"([\u4e00-\u9fa5]{2,6})请假", who)
        leave = lv.group(1) if lv else "无"

    info = [
        "会议时间：" + time_line(when),
        "会议地点：" + (v.group(0) if v else "【待补】"),
        "会议形式：" + form,
        "主持人：" + (host.group(1) if host else "班长"),
        "记录人：" + (rec.group(1) if rec else "学习委员"),
        "出席人员：" + attend,
        "请假人员：" + leave,
    ]
    meta = {
        "_draft_from": "flow.py draft",
        "_todo": "把正文里所有【待写…】段落换成真实内容，然后 flow.py build",
        "doc_type": "meeting",
        "class_name": short,
        "class_full_name": "%s%s" % (college, short),
        "organizer": "%s%s班委" % (college, short),
        "sign_unit": "%s%s班委" % (college, short),
        "gov_title": ("%s%s" % (short, kind)) if short not in kind else kind,
        "activity_title": kind,
        "date_cn": date_cn(when),
        "doc_date": date_cn(when),
        "header_text": "%s %s" % (short, kind),
        "meeting_info": info,
        "sections": [
            {"title": "会议议题", "blocks": [
                {"type": "list", "items": [PENDING_MARK + "】把讨论的议题拆成 2—4 条，一条一件事。"]}]},
            {"title": "讨论情况", "blocks": [
                {"type": "p", "text": PENDING_MARK + "】按议题顺序记录：谁提出、讨论要点、有无分歧、各方理由。"}]},
            {"title": "议定事项", "blocks": [
                {"type": "list", "items": [PENDING_MARK + "】逐条写「决定了什么」，可执行、可核对，这是纪要核心章节。"]}]},
            {"title": "任务分工", "blocks": [
                {"type": "list", "items": [PENDING_MARK + "】事项 + 责任职务 + 完成时限，不写具体人名。"]}]},
        ],
    }
    if (ans.get("names") or "").startswith("写"):
        meta["minutes"] = {"write_names": True}
    return meta


# ------------------------------------------------------------------ 渲染
def render_status(data, profile, phase):
    bar = "=" * 60
    out = [bar, "班级活动材料 · 进度", bar]
    src = profile.get("_source")
    out.append("档案：%s" % src)
    out.append("班级：%s    学院：%s" % (
        profile.get("class_short") or "未填写",
        profile.get("college_full") or "未填写"))
    out.append("封面标识：%s" % logo_report(profile.get("logo")))
    if profile.get("_is_example"):
        out.append("！当前是虚构示例档案，生成的材料会带「示例大学」，先跑 init_profile.py 换成你们班。")
    out.append("会话：%s" % sess.path_for())
    out.append("")
    for ph in ("plan", "summary", "meeting"):
        done = len(sess.answered_ids(data, ph))
        todo = len(todo_of(ph, profile, data, content_path(data, ph) and read_content(content_path(data, ph))))
        mark = "→" if ph == phase else " "
        out.append("%s %s：已答 %d 条，待答 %d 条" % (mark, PHASE_NAME[ph], done, todo))
    out.append("")
    out.append("下一步：" + next_step(data, profile, phase))
    return "\n".join(out)


def render_question(data, profile, phase, q):
    all_todo = todo_of(phase, profile, data, content_path(data, phase) and read_content(content_path(data, phase)))
    idx = all_todo.index(q) + 1 if q in all_todo else 1
    left = len(all_todo) - idx
    tail = ("· 还剩 %d 题" % left) if left else "· 最后一题"
    out = ["【%s · 第 %d 题 %s】" % (PHASE_NAME[phase], idx, tail), ""]
    out.append(q["q"])
    out.append("")
    if q.get("required"):
        out.append("这一项必须由你提供，没有默认值 —— 它决定整篇的主线。")
    else:
        out.append("默认：%s" % q["default"])
    if q.get("options"):
        out.append("")
        for opt in q["options"]:
            out.append("  " + opt)
    out.append("")
    out.append("为什么问：" + q["why"])
    out.append("")
    out.append("答法（回一句就行）：")
    if q.get("options"):
        out.append("  · 「①」或「只有校徽和校名」")
        out.append("  · 拿不准就说「默认」")
    elif q.get("required"):
        out.append("  · 直接说你的情况，例如「%s」" % short_example(q))
        out.append("  · 拿不准就先说个大概，我按你说的写，不替你编细节")
    else:
        out.append("  · 直接说你的情况，例如「%s」" % short_example(q))
        out.append("  · 不想答就说「默认」，我按「%s」写，并在回执里标出来" % q["default"])
    return "\n".join(out)


def short_example(q):
    examples = {
        "title": "叫「书香伴成长」读书分享会，主题是读书与成长",
        "time": "11月20日晚上七点到九点",
        "venue": "教学楼A301",
        "audience": "全班加上班导师，大概35人",
        "organizer": "班委主办，团支部承办",
        "kind": "班委筹备会，就叫「读书分享会筹备会」",
        "when_where": "11月18日晚七点，教学楼A302，线下",
        "who": "班长主持，学习委员记录，班委应到7人实到7人，没人请假",
        "topics": "一是定活动时间，二是分筹备任务，三是定资料印制",
        "tasks": "资料由学习委员两周内汇编完，宣传由宣传委员提前三天发通知",
        "actual": "按时办了，地点换成A301，实到32人",
        "extra": "有同学建议下次加分组讨论；投影临时坏了，改用纸质材料",
        "naming": "不点名，写人数就行",
        "names": "不写姓名，用职务",
    }
    return examples.get(q["id"], q["default"])


def next_step(data, profile, phase):
    if profile.get("_is_example"):
        return "python scripts/init_profile.py   （先把档案换成你们班的信息）"
    todo = todo_of(phase, profile, data, content_path(data, phase) and read_content(content_path(data, phase)))
    if todo:
        return "python scripts/flow.py ask   （下一题：%s）" % todo[0]["q"][:26]
    if phase == "summary":
        return "答案齐了：直接写 300—400 字总结贴出来，不需要生成文档"
    cp = content_path(data, phase)
    if cp is None:
        return "python scripts/flow.py draft   （按档案+答案生成骨架 JSON）"
    content = read_content(cp)
    if has_pending(content):
        left = pending_titles(content)
        return "填正文：%s 里还有 %d 章是占位（%s）" % (
            cp.name, len(left), "、".join(left[:3]) + ("…" if len(left) > 3 else ""))
    if not (data.get("deliverables") or {}).get(phase):
        return "python scripts/flow.py build   （生成 docx 并校验）"
    return "python scripts/flow.py receipt   （出回执卡，贴给使用者确认）"


def has_pending(content):
    text = json.dumps(content, ensure_ascii=False)
    return PENDING_MARK in text


def pending_titles(content):
    out = []
    for sec in content.get("sections", []):
        text = json.dumps(sec, ensure_ascii=False)
        if PENDING_MARK in text:
            out.append(str(sec.get("title") or "?"))
    return out


# ------------------------------------------------------------------ 子命令
def cmd_status(args):
    data = sess.load(args.session)
    profile = load_profile(args.profile)
    print(render_status(data, profile, args.phase or data.get("phase") or "plan"))
    return 0


def cmd_ask(args):
    data = sess.load(args.session)
    phase = args.phase or data.get("phase") or "plan"
    profile = load_profile(args.profile)
    cp = content_path(data, phase)
    content = read_content(cp) if cp else {}
    todo = todo_of(phase, profile, data, content)

    if not todo:
        print("【%s】这一阶段要问的都答完了，共 %d 条。" % (
            PHASE_NAME[phase], len(sess.answered_ids(data, phase))))
        print("下一步：" + next_step(data, profile, phase))
        return 0

    if args.all:
        for i, q in enumerate(todo, 1):
            print("%d. %s" % (i, q["q"]))
            print("   默认：%s" % q["default"])
            if q.get("options"):
                for opt in q["options"]:
                    print("     " + opt)
        print("")
        print("一次只问一题更好推进：python scripts/flow.py ask （不带 --all）")
        return 0

    print(render_question(data, profile, phase, todo[0]))
    print("")
    print("记下答案：python scripts/flow.py answer %s=\"…\"" % todo[0]["id"])
    return 0


def cmd_answer(args):
    data = sess.load(args.session)
    phase = args.phase or data.get("phase") or "plan"
    profile = load_profile(args.profile)
    if not args.pairs:
        print("要这样写：python scripts/flow.py answer title=读书分享会")
        return 2

    _, ask = phase_questions(phase, profile)
    known_ids = {q["id"]: q for q in ask}
    lines = []
    for pair in args.pairs:
        if "=" not in pair:
            print("跳过（缺少等号）：" + pair)
            continue
        key, val = pair.split("=", 1)
        key = key.strip()
        val = val.strip()
        q = known_ids.get(key)
        assumed = sess.is_default_text(val)
        if q and q.get("required") and assumed:
            print("这一项没有默认值，不能按默认：「%s」" % q["q"])
            print("说个大概也行，例如：answer %s=\"%s\"" % (key, short_example(q)))
            return 2
        if assumed:
            val = q["default"] if q else "（按默认）"
        elif key == "logo" and val in ("①", "1"):
            val = "school"
        elif key == "logo":
            val = _logo_value(val)
        if not q:
            lines.append("  · %s = %s（不在本题库里，仍已记录）" % (key, val))
        elif assumed:
            lines.append("  · %s 按默认：「%s」" % (q["q"][:20], val))
        else:
            lines.append("  · %s = 「%s」" % (key, val))
        sess.set_answer(data, phase, key, val, assumed=assumed)
        if key == "logo":
            data["logo_variant"] = val
            written = persist_logo(profile, val)
            if written:
                lines.append("    （已写回档案，之后不再问）" + str(written))

    data["phase"] = phase
    p = sess.save(data, args.session)
    print("已记下 %d 条：" % len([1 for x in args.pairs if "=" in x]))
    print("\n".join(lines))
    print("")
    print("会话已保存：" + str(p))
    todo = todo_of(phase, profile, data, content_path(data, phase) and read_content(content_path(data, phase)))
    if todo:
        print("还剩 %d 题。下一题：%s" % (len(todo), todo[0]["q"]))
        print("继续：python scripts/flow.py ask")
    else:
        print("这一阶段问完了。下一步：" + next_step(data, profile, phase))
    return 0


def _logo_value(text):
    low = str(text).lower()
    for key, words in (("school", ("校徽和校名", "校徽+校名", "school", "①")),
                       ("school-college", ("学院名", "院名", "college", "②")),
                       ("emblem", ("只要校徽", "只校徽", "emblem", "③")),
                       ("name", ("只要校名", "只校名", "name", "④")),
                       ("none", ("不放图", "不要图", "none", "⑤"))):
        if any(w in text or w in low for w in words):
            return key
    if any(ch in text for ch in ("\\", "/", ".")) or text.lower().endswith((".png", ".jpg")):
        return "custom:" + text
    return "school"


def persist_logo(profile, value):
    """把选定的标识写回班级档案，做到「答一次，以后不再问」。

    只在档案是使用者自己的文件时写；示例档案、只读位置一律不动。
    """
    src = profile.get("_source")
    if not src or profile.get("_is_example"):
        return None
    path = Path(src)
    if not path.is_file():
        return None
    try:
        with open(str(path), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if not isinstance(data, dict):
            return None
    except Exception:
        return None

    if value.startswith("custom:"):
        logo = {"variant": "custom", "file": value.split(":", 1)[1], "width": 0.62}
    else:
        rel, width = LOGO_VARIANTS.get(value, (None, 0.62))
        logo = {"variant": value, "file": "", "width": width}
    data["logo"] = logo
    data["logo_confirmed"] = True
    with open(str(path), "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return path


def logo_text(value):
    val = str(value or "")
    if val.startswith("custom:"):
        return "自备图片：" + val.split(":", 1)[1]
    return LOGO_HINTS.get(val, val)


def cmd_draft(args):
    data = sess.load(args.session)
    phase = args.phase or data.get("phase") or "plan"
    profile = load_profile(args.profile)

    if phase == "summary":
        print("活动总结不需要文档骨架：把 300—400 字直接写出来贴给使用者即可。")
        print("要正式文档时，说一句「按公文格式排成文档」，走 plan 阶段。")
        return 0

    todo = todo_of(phase, profile, data, None)
    required_left = [q for q in todo if q.get("required")]
    if required_left:
        print("还差必答项，先别生成骨架：")
        for q in required_left:
            print("  · " + q["q"])
        print("")
        print("先回答：python scripts/flow.py ask")
        return 2

    ans = {k: v.get("value") if isinstance(v, dict) else v
           for k, v in (data.get("answers", {}).get(phase) or {}).items()}

    content = skeleton_meeting(profile, ans) if phase == "meeting" else skeleton_plan(profile, ans)
    name = sess.safe_name(data.get("activity") or ("%s%s" % (
        profile.get("class_short") or "班级", PHASE_NAME[phase])))
    out = Path(args.out) if args.out else Path.cwd() / (
        name + CONTENT_SUFFIX.get(phase, "-content.json"))
    with open(str(out), "w", encoding="utf-8") as fh:
        json.dump(content, fh, ensure_ascii=False, indent=2)

    data.setdefault("deliverables", {})["content_" + phase] = str(out)
    data["phase"] = phase
    sess.save(data, args.session)

    left = pending_titles(content)
    print("骨架已生成：" + str(out))
    print("章节 %d 个，其中 %d 章是占位（%s）。" % (
        len(content.get("sections", [])), len(left), "、".join(left)))
    print("")
    print("下一步：把每个「%s…】」段落换成真实内容。" % PENDING_MARK)
    print("填完再跑：python scripts/flow.py build   （还有占位它会拦住，不会出半成品）")
    return 0


def cmd_build(args):
    data = sess.load(args.session)
    phase = args.phase or data.get("phase") or "plan"
    profile = load_profile(args.profile)

    if phase == "summary":
        print("活动总结按口径只出文字，不生成 docx / pdf，也不调用 build。")
        print("直接写 300—400 字；需要正式文档时说一声，走 plan 阶段排。")
        return 0

    todo = todo_of(phase, profile, data, None)
    if [q for q in todo if q.get("required")] and not args.force:
        print("还有必答项没答，先问：python scripts/flow.py ask")
        return 2

    cp = Path(args.content) if args.content else content_path(data, phase)
    if cp is None:
        print("没找到内容文件。先生成骨架：python scripts/flow.py draft")
        return 2
    content = read_content(cp)
    if not content:
        print("内容文件读不出来或不是 JSON 对象：" + str(cp))
        return 2

    if has_pending(content) and not args.force:
        left = pending_titles(content)
        print("还不能生成：%s 里还有 %d 章是占位。" % (cp.name, len(left)))
        for t in left:
            print("  · " + t)
        print("")
        print("填完再来。确实要先看版式，加 --force（成品会带占位文字，不要交出去）。")
        return 2

    doc_type = str(content.get("doc_type") or "plan")
    stem = cp.stem
    for suffix in ("-minutes-content", "-content"):
        if stem.endswith(suffix):
            stem = stem[:-len(suffix)]
            break
    if doc_type == "meeting":
        out = Path(args.out) if args.out else Path.cwd() / ("%s会议纪要.docx" % stem)
        build_cmd = [PY, str(HERE / "build_plan.py"), str(cp), "-o", str(out)]
        verify_cmd = [PY, str(HERE / "verify_docx.py"), str(out),
                      "--layout", "plain", "--doc-type", "meeting"]
        audit_cmd = None
    else:
        out = Path(args.out) if args.out else Path.cwd() / ("%s策划书.docx" % stem)
        build_cmd = [PY, str(HERE / "build_plan.py"), str(cp), "-o", str(out)]
        verify_cmd = [PY, str(HERE / "verify_docx.py"), str(out)]
        audit_cmd = [PY, str(HERE / "audit_spec.py"), str(out)]

    print("生成：" + out.name)
    rc = run(build_cmd)
    if rc != 0:
        print("生成失败，按上面的报错排查（多为内容 JSON 字段问题）。")
        return rc
    if not out.is_file():
        print("命令返回成功但没找到文件：" + str(out))
        return 3

    print("校验：综合自检")
    rc1 = run(verify_cmd)
    rc2 = 0
    if audit_cmd:
        print("校验：公文八条审计")
        rc2 = run(audit_cmd)

    data.setdefault("deliverables", {})[phase] = str(out)
    data["deliverables"]["verify_" + phase] = rc1 == 0 and rc2 == 0
    data["phase"] = phase
    sess.save(data, args.session)

    print("")
    if rc1 == 0 and rc2 == 0:
        print("两道校验都通过：" + str(out))
        print("下一步：python scripts/flow.py receipt   （出回执卡）")
    else:
        print("校验未通过，先按上面的条目修正内容再重新 build。")
    return 0 if (rc1 == 0 and rc2 == 0) else 1


def run(cmd):
    proc = subprocess.run([str(c) for c in cmd], capture_output=True,
                          text=True, encoding="utf-8", errors="replace")
    tail = (proc.stdout or "").strip().split("\n")
    for line in tail[-14:]:
        print("  " + line)
    if proc.returncode != 0 and proc.stderr.strip():
        for line in proc.stderr.strip().split("\n")[-8:]:
            print("  ! " + line)
    return proc.returncode


def answer_text(key, entry):
    """回执里把答案翻成人话（标识给中文说明，其余原样）。"""
    val = entry.get("value")
    return logo_text(val) if key == "logo" else val


def cmd_receipt(args):
    data = sess.load(args.session)
    phase = args.phase or data.get("phase") or "plan"
    profile = load_profile(args.profile)
    bar = "=" * 60
    out = [bar, "回执卡 · " + PHASE_NAME[phase], bar]
    out.append("活动：%s" % (data.get("activity") or "（未命名）"))
    out.append("档案：%s" % (profile.get("_source") or "未找到"))
    out.append("       %s / %s / %s 人" % (
        profile.get("class_short") or "未填",
        profile.get("college_full") or "未填",
        profile.get("student_count") or "?"))

    answers = data.get("answers", {}).get(phase) or {}
    given = [(k, v) for k, v in answers.items() if not v.get("assumed")]
    assumed = [(k, v) for k, v in answers.items() if v.get("assumed")]
    out.append("")
    out.append("【你给的事实 %d 条】" % len(given))
    for k, v in given:
        out.append("  · %s = %s" % (Q_LABEL.get(k, k), answer_text(k, v)))
    if assumed:
        out.append("【按默认填的 %d 条 · 交付时要说明】" % len(assumed))
        for k, v in assumed:
            out.append("  · %s = %s" % (Q_LABEL.get(k, k), answer_text(k, v)))

    deliv = (data.get("deliverables") or {}).get(phase)
    out.append("")
    out.append("【交付物】")
    if deliv:
        p = Path(deliv)
        size = "%.0f KB" % (p.stat().st_size / 1024) if p.is_file() else "文件缺失"
        out.append("  · %s（%s）" % (p.name, size))
        out.append("    " + str(p))
        ok = (data.get("deliverables") or {}).get("verify_" + phase)
        if ok:
            out.append("  · 校验：" + ("综合自检（纪要体例）通过" if phase == "meeting"
                                    else "综合自检 + 公文八条审计 均通过"))
        else:
            out.append("  · 校验：" + ("未通过" if ok is False else "未跑"))
    elif phase == "summary":
        out.append("  · 一段 300—400 字文字（不含文档，按口径直接给）")
    else:
        out.append("  · 尚未生成，先跑 flow.py build")

    facts = profile.get("fact_words") or []
    out.append("")
    out.append("【请使用者核对】")
    if facts:
        out.append("  · 校情词：%s —— 是否与本班实际一致" % "、".join(facts))
    out.append("  · 时间、地点、人数是否与实际相符（按默认填的项尤其要看一眼）")
    out.append("  · 主承办口径、附件是否需要")
    return "\n".join(out)


def cmd_reset(args):
    data = sess.load(args.session)
    sess.reset(data, None if args.phase in (None, "all") else args.phase)
    p = sess.save(data, args.session)
    print("已清空%s：%s" % ("全部会话" if args.phase in (None, "all") else PHASE_NAME[args.phase], p))
    return 0


def main():
    ap = argparse.ArgumentParser(
        description="班级活动材料的交互流程：问 -> 答 -> 记 -> 生成 -> 回执")
    ap.add_argument("--session", help="会话文件路径（默认工作目录 .activity-session.json）")
    ap.add_argument("--profile", help="班级档案路径（默认自动查找）")
    ap.add_argument("--phase", choices=("plan", "summary", "meeting", "all"),
                    help="指定阶段，默认沿用会话里的当前阶段")
    sub = ap.add_subparsers(dest="cmd")

    sub.add_parser("status", help="看进度和下一步")
    p_ask = sub.add_parser("ask", help="问下一题")
    p_ask.add_argument("--all", action="store_true", help="一次列出全部待问")
    p_ans = sub.add_parser("answer", help="记账：key=value，多个用空格隔开")
    p_ans.add_argument("pairs", nargs="*", help='例如 title=读书分享会 time="11月20日"')
    p_draft = sub.add_parser("draft", help="生成 content.json 骨架")
    p_draft.add_argument("--out", help="输出路径")
    p_build = sub.add_parser("build", help="生成 docx 并校验")
    p_build.add_argument("--content", help="指定 content.json")
    p_build.add_argument("--out", help="指定 docx 输出路径")
    p_build.add_argument("--force", action="store_true", help="允许占位状态下生成（仅看版式）")
    sub.add_parser("receipt", help="出回执卡")
    p_reset = sub.add_parser("reset", help="清空会话")

    args = ap.parse_args()
    handlers = {"status": cmd_status, "ask": cmd_ask, "answer": cmd_answer,
                "draft": cmd_draft, "build": cmd_build,
                "receipt": cmd_receipt, "reset": cmd_reset}
    if not args.cmd:
        return cmd_status(args)
    return handlers[args.cmd](args)


if __name__ == "__main__":
    sys.exit(main())
