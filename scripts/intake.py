# -*- coding: utf-8 -*-
"""生成前询问单：把「该问使用者什么」变成一条命令。

为什么要有这个脚本：
    技能最怕「拿到就闷头写」。校情、时间、地点、人数、标识这些一旦猜错，
    整份稿子都要返工。这个脚本按当前阶段列出**必须问的几件事**，并给出
    默认值——使用者答不上来也能按默认往下走，不会卡住。

用法：
    python scripts/intake.py --phase plan                       写策划书前
    python scripts/intake.py --phase summary                    写活动总结前
    python scripts/intake.py --phase summary --content 活动.json 已有内容文件时，少问几项
    python scripts/intake.py --phase meeting                    写会议纪要前
    python scripts/intake.py --phase plan --json                给程序读（自检用）

约定：
    · 每个阶段最多先问 3 条，其余按默认值出稿，交付时再说明哪些是假设。
    · 「已明确」的项不再问——档案里写过的，直接用。
"""
import argparse
import json
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from profile import load_profile, logo_report  # noqa: E402

PHASES = ("plan", "summary", "meeting")
PHASE_NAME = {"plan": "活动策划书", "summary": "活动总结", "meeting": "会议纪要"}
LOGO_OPTIONS = [
    ("① 只有校徽和校名", "school", "默认。任何学校都能用，不会串校"),
    ("② 再加学院名", "school-college", "内置图是本校素材，换学校要自备图片"),
    ("③ 只要校徽", "emblem", "简洁，适合内部材料"),
    ("④ 只要校名", "name", "纯文字标识"),
    ("⑤ 不放图", "none", "封面纯文字"),
    ("⑥ 用我们自己的图片", "custom", "需要提供 png / jpg 路径"),
]


def _blank(value):
    if value is None:
        return True
    text = str(value).strip()
    return not text or text.startswith("{{")


def _n(value, fallback):
    try:
        return int(value)
    except (TypeError, ValueError):
        return fallback


def _load_content(path):
    if not path:
        return {}
    try:
        with open(str(path), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception as exc:
        print("[提示] 内容文件读取失败，按没有该文件处理：" + str(exc))
        return {}


def _known_profile(profile):
    """档案里已经填好、不必再问的项。"""
    known = []
    if not _blank(profile.get("class_short")):
        known.append(("班级", str(profile["class_short"])))
    if not _blank(profile.get("college_full")):
        known.append(("学院全称", str(profile["college_full"])))
    if _n(profile.get("student_count"), 0) > 0:
        known.append(("班级人数", "%d 人" % _n(profile["student_count"], 0)))
    if not _blank(profile.get("default_venue")):
        known.append(("常用场地", str(profile["default_venue"])))
    if not _blank(profile.get("report_platform")):
        known.append(("报备平台", str(profile["report_platform"])))
    if not _blank(profile.get("credit_name")):
        known.append(("学时/学分", str(profile["credit_name"])))
    return known


def _content_facts(content):
    """从已有 content.json 抽出既定事实，总结阶段靠它少问。"""
    facts = []
    name = content.get("activity_title")
    if isinstance(name, list):
        name = "".join(str(x) for x in name)
    if not _blank(name):
        facts.append(("活动名称", str(name)))
    if not _blank(content.get("date_cn")):
        facts.append(("活动年月", str(content["date_cn"])))
    for sec in content.get("sections", []):
        title = str(sec.get("title") or "")
        if "时间" in title or "地点" in title:
            for blk in sec.get("blocks", []):
                text = str(blk.get("text") or "")
                if text.startswith(("时间", "地点", "频次")):
                    facts.append(("已写明", text))
            break
    return facts


def questions(phase, profile, content=None):
    """返回 (known, ask)；ask 内每条是 dict，便于 --json 与自检断言。"""
    content = content or {}
    known = _known_profile(profile)
    ask = []

    if phase == "plan":
        if not profile.get("logo_confirmed"):
            ask.append({
                "id": "logo",
                "q": "封面上的标识用哪一种？",
                "default": "① 只有校徽和校名",
                "options": ["%s —— %s" % (label, hint) for label, _, hint in LOGO_OPTIONS],
                "why": "默认只用校徽和校名，避免把别的学校/学院的院名印到你们封面上",
            })
        else:
            known.append(("封面标识", logo_report(profile.get("logo"))))
        ask += [
            {"id": "title", "q": "这次活动叫什么名字？主题是什么？",
             "default": "必须由你提供", "required": True,
             "why": "封面标题、页眉、落款都靠它"},
            {"id": "time", "q": "什么时候办？办多久？",
             "default": "本月内，半天（具体日期可写「另行通知」）",
             "why": "公文版要写中文年月与成文日期"},
            {"id": "venue", "q": "在哪办？",
             "default": str(profile.get("default_venue") or "学院教室"),
             "why": "要在「活动时间及地点」里写明，并说明是否需报备"},
            {"id": "audience", "q": "面向谁、预计多少人参加？",
             "default": "%d 人（本班全体）" % _n(profile.get("student_count"), 30),
             "why": "「活动面向对象」要写人数，方便审批"},
            {"id": "organizer", "q": "主办单位写谁？要不要再列一个承办单位？",
             "default": "%s%s班委" % (
                 profile.get("college_full") or "", profile.get("class_short") or "班级"),
             "why": "落款与封面单位行。主办必须是本班；要写「××团支部承办」就说一声"},
        ]
        ask.append({
            "id": "extras",
            "q": "要不要附经费预算表、签到表？",
            "default": "预算表照做（无支出就写「不收费」），签到表按需",
            "why": "附件页会单独排版，加不加影响总页数",
            "optional": True,
        })

    elif phase == "summary":
        for item in _content_facts(content):
            known.append(item)
        ask += [
            {"id": "actual", "q": "活动按计划办成了吗？时间、地点、到场人数有没有变？",
             "default": "按策划正常举行，人数以实际签到为准",
             "why": "总结的第一句就是事实，变了必须改，不能照抄策划"},
            {"id": "extra", "q": "有什么要补充的？（临时调整、突发情况、同学反馈、做出的成果）",
             "default": "无特别情况",
             "why": "这是总结里唯一无法从策划书推出来的部分"},
            {"id": "naming", "q": "要不要写具体数据、点名表扬？",
             "default": "不点名，只写人数与整体反馈",
             "why": "个人信息能不写就不写，也免得漏掉谁"},
        ]
        ask.append({
            "id": "receiver",
            "q": "这段总结交给谁、用在哪？",
            "default": "班级群通报 / 材料报送",
            "why": "决定口吻与是否需要「不足与下一步」",
            "optional": True,
        })

    elif phase == "meeting":
        write_names = bool((profile.get("minutes") or {}).get("write_names"))
        ask += [
            {"id": "kind", "q": "这是什么会？正式名称叫什么？",
             "default": "班委筹备会 / 活动总结会（按活动名自动拼）",
             "why": "纪要标题、页眉、归档名都用它"},
            {"id": "when_where", "q": "什么时间、在哪开、线下还是线上？",
             "default": "本月，%s，线下" % (profile.get("default_venue") or "学院教室"),
             "why": "「会议基本情况」第一二行"},
            {"id": "who", "q": "谁主持、谁记录？应到多少、实到多少、谁请假？",
             "default": "班长主持、学习委员记录，班委应到齐、无人请假",
             "why": "缺这两行，纪要就不是纪要了"},
            {"id": "topics", "q": "讨论了哪几件事，最后怎么定的？有分歧的请说明双方理由。",
             "default": "必须由你提供", "required": True,
             "why": "纪要的核心，只有你能提供"},
            {"id": "tasks", "q": "定了哪些事、谁负责、什么时候完成？",
             "default": "写「由班团组织统筹」，不写具体人名",
             "why": "议定事项要可执行、可核对"},
            {"id": "names", "q": "纪要里写不写真实姓名？",
             "default": "不写（用「班长」「学习委员」这类职务）" if not write_names else "写姓名",
             "why": "人名是个人信息，能不写就不写"},
        ]
        ask.append({
            "id": "scope", "q": "纪要发给谁？",
            "default": "班委群内部存档",
            "why": "决定要不要「需进一步确认事项」这一节",
            "optional": True,
        })
    else:
        raise ValueError("未知阶段：" + str(phase))
    return known, ask


def _render(phase, profile, known, ask):
    out = []
    bar = "=" * 60
    out.append(bar)
    out.append("生成前询问单 · " + PHASE_NAME.get(phase, phase))
    out.append(bar)
    out.append("档案：" + str(profile.get("_source", "未找到")))
    if profile.get("_is_example"):
        out.append("注意：当前是虚构示例档案，还没填你们班的信息。")
    out.append("班级：%s    学院：%s" % (
        profile.get("class_short") or "未填写",
        profile.get("college_full") or "未填写"))

    if known:
        out.append("")
        out.append("【已经明确的，不用再问】")
        for label, value in known:
            out.append("  · %s：%s" % (label, value))

    must = [q for q in ask if not q.get("optional")]
    optional = [q for q in ask if q.get("optional")]
    # 必填项（没有默认值）永远排前面，保证「这一稿的核心问题」一定被问到；
    # 其余按原顺序补到 3 条为止。
    must = [q for q in must if q.get("required")] + \
           [q for q in must if not q.get("required")]
    # 一次只问 3 条：问太多，新使用者会直接放弃，改成先出稿再回头确认
    round1, rest = must[:3], must[3:]

    out.append("")
    out.append("【第一轮先问这 %d 条】" % len(round1))
    for i, q in enumerate(round1, 1):
        out.append("  %d. %s" % (i, q["q"]))
        out.append("     默认：%s" % q["default"])
        if q.get("options"):
            for opt in q["options"]:
                out.append("       " + opt)
        out.append("     为什么问：" + q["why"])

    if rest:
        out.append("")
        out.append("【这 %d 项先按默认出稿，交付时注明，想改再告诉我】" % len(rest))
        for q in rest:
            out.append("  · %s  默认：%s" % (q["q"], q["default"]))

    if optional:
        out.append("")
        out.append("【可选，答不上来就按默认】")
        for q in optional:
            out.append("  · %s  默认：%s" % (q["q"], q["default"]))

    out.append("")
    out.append("【可以直接照抄的提问】")
    for i, q in enumerate(round1, 1):
        tail = "这项必须你提供" if q.get("required") \
            else "不说就按「%s」写" % q["default"]
        out.append("  Q%d：%s（%s）" % (i, q["q"], tail))

    if phase == "plan" and not profile.get("logo_confirmed"):
        out.append("")
        out.append("【标识选定后怎么记】")
        out.append("  把答案写回班级档案，之后就不再重复问：")
        out.append('  "logo": {"variant": "school"},  "logo_confirmed": true')

    out.append("")
    out.append("答不上来的项按默认值出稿，交付时注明「按假设填写」即可，不要编事实。")
    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser(description="生成前询问单：列出这一阶段必须问清的事")
    ap.add_argument("--phase", choices=PHASES, default="plan")
    ap.add_argument("--profile", help="班级档案路径（默认自动查找）")
    ap.add_argument("--content", help="已有的 content.json，用于少问几项")
    ap.add_argument("--json", action="store_true", help="输出 JSON，便于程序处理")
    args = ap.parse_args()

    profile = load_profile(args.profile)
    content = _load_content(args.content)
    known, ask = questions(args.phase, profile, content)

    if args.json:
        payload = {
            "phase": args.phase,
            "phase_name": PHASE_NAME.get(args.phase),
            "profile": str(profile.get("_source", "")),
            "is_example": bool(profile.get("_is_example")),
            "known": [{"label": k, "value": v} for k, v in known],
            "ask": ask,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    print(_render(args.phase, profile, known, ask))
    return 0


if __name__ == "__main__":
    sys.exit(main())
