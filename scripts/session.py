# -*- coding: utf-8 -*-
"""会话状态：记住「已经问过什么、答了什么、生成到哪一步」。

为什么要有这个模块：
    intake.py 只负责「该问什么」。但一问一答之后，答案没有落盘，
    下次换个人、换个阶段，同一批问题会被再问一遍——这是最伤体验的地方。
    本模块把答案写进工作目录的 .activity-session.json，谁读都能知道进度。

会话文件结构：
    {
      "version": 1,
      "phase": "plan",                     # 当前阶段
      "activity": "读书分享会",             # 活动短名，用于文件命名
      "answers": {
        "plan":    {"title": {"value": "...", "assumed": false}},
        "summary": {},
        "meeting": {}
      },
      "history": [...],                    # 追加式流水，便于回溯
      "deliverables": {"plan": "xxx.docx"}
    }

答案统一存成 {"value": 文本, "assumed": 是否按默认}：
    assumed=true 表示使用者没给、按默认值写的，交付时要在回执里点名。
"""
import json
import os
import re
from datetime import datetime
from pathlib import Path

FILENAME = ".activity-session.json"
PHASES = ("plan", "summary", "meeting")

# 这些取值表示「按默认来」，不必再追着问
DEFAULT_WORDS = {"", "默认", "按默认", "默认吧", "你看着办", "随便", "都行",
                 "default", "-", "无", "没有", "不知道"}


def path_for(explicit=None):
    if explicit:
        return Path(explicit)
    env = os.environ.get("ACTIVITY_SESSION")
    if env:
        return Path(env)
    return Path.cwd() / FILENAME


def blank():
    return {"version": 1, "phase": "plan", "activity": "",
            "answers": {}, "history": [], "deliverables": {}}


def load(explicit=None):
    p = path_for(explicit)
    data = blank()
    if p.is_file():
        try:
            with open(str(p), "r", encoding="utf-8") as fh:
                raw = json.load(fh)
            if isinstance(raw, dict):
                data.update(raw)
        except Exception:
            pass  # 会话文件坏了不该让整个流程失败，按新会话继续
    if not isinstance(data.get("answers"), dict):
        data["answers"] = {}
    for ph in PHASES:
        data["answers"].setdefault(ph, {})
    if not isinstance(data.get("history"), list):
        data["history"] = []
    if not isinstance(data.get("deliverables"), dict):
        data["deliverables"] = {}
    return data


def save(data, explicit=None):
    p = path_for(explicit)
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(str(p), "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return p


def get(data, phase, qid):
    """取一条答案（dict）或 None。"""
    return (data.get("answers", {}).get(phase) or {}).get(qid)


def value_of(data, phase, qid, fallback=""):
    item = get(data, phase, qid)
    if not item:
        return fallback
    return item.get("value") or fallback


def answered_ids(data, phase):
    return set((data.get("answers", {}).get(phase) or {}).keys())


def set_answer(data, phase, qid, value, assumed=False):
    entry = {"value": str(value).strip(), "assumed": bool(assumed)}
    data.setdefault("answers", {}).setdefault(phase, {})[qid] = entry
    data.setdefault("history", []).append({
        "at": datetime.now().isoformat(timespec="seconds"),
        "phase": phase, "id": qid, "value": entry["value"],
        "assumed": entry["assumed"],
    })
    if qid == "title" and entry["value"]:
        data["activity"] = entry["value"]
    return entry


def is_default_text(text):
    return str(text or "").strip() in DEFAULT_WORDS


def safe_name(text, limit=28):
    """活动名 -> 能当文件名的短名。"""
    name = re.sub(r'[\\/:*?"<>|\r\n\t]', "", str(text or "")).strip()
    name = name.replace("“", "「").replace("”", "」")
    name = re.sub(r"\s+", "", name)
    if len(name) > limit:
        name = name[:limit]
    return name or "班级活动"


def reset(data, phase=None):
    if phase and phase in PHASES:
        data.setdefault("answers", {})[phase] = {}
        data.get("deliverables", {}).pop(phase, None)
    else:
        data["answers"] = {ph: {} for ph in PHASES}
        data["deliverables"] = {}
        data["activity"] = ""
        data["history"] = []
    data["phase"] = "plan"
    return data
