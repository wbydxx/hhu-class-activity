# -*- coding: utf-8 -*-
"""班级档案加载：所有校情与班级信息的唯一来源。

查找顺序（命中即返回）：
    1. 调用方显式传入的路径
    2. 环境变量 CLASS_PROFILE
    3. 当前工作目录下的 class-profile.json / .class-profile.json
    4. 技能包内 assets/class-profile.example.json（示例兜底，标记 _is_example）

脚本一律通过本模块取校情，禁止在代码里写死学校、班级、楼宇、平台名称。
封面标识同样走本模块：档案里写 variant 或直接给图片路径，引擎不再自带默认图。
"""
import json
import os
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL_ROOT = HERE.parent
ASSETS = SKILL_ROOT / "assets"
EXAMPLE = ASSETS / "class-profile.example.json"
TEMPLATE = ASSETS / "class-profile.template.json"

# 内置标识变体 -> (相对 assets 的文件, 封面宽度占版心比例)
# 默认 school：只有校徽与校名，跨学校可用；院名版属于本校素材，换校须自带替换。
LOGO_VARIANTS = {
    "school": ("logos/school.png", 0.62),
    "school-college": ("logos/school-college.png", 1.0),
    "emblem": ("logos/emblem.png", 0.20),
    "name": ("logos/name.png", 0.46),
    "none": (None, 0.0),
}

# 旧版档案与旧 content.json 里可能出现的老文件名，做静默兼容
LEGACY_LOGOS = {
    "logo_school.png": ("school", 0.62),
    "logo_combo.png": ("school-college", 1.0),
    "logo_emblem.jpeg": ("emblem", 0.20),
    "logo_name.png": ("name", 0.46),
}

LOGO_HINTS = {
    "school": "只有校徽与校名（默认，任何学校可用）",
    "school-college": "校徽 + 校名 + 学院名（换学校需自备图片）",
    "emblem": "只有校徽",
    "name": "只有校名（书法字）",
    "custom": "你们自己的图片（png / jpg）",
    "none": "封面不放图，纯文字",
}


def _read(path):
    with open(str(path), "r", encoding="utf-8") as fh:
        data = json.load(fh)
    if not isinstance(data, dict):
        raise ValueError("班级档案必须是 JSON 对象：" + str(path))
    return data


def load_profile(path=None):
    """返回班级档案 dict，附带 _source 与 _is_example 两个元字段。"""
    candidates = []
    if path:
        candidates.append(Path(path))
    env = os.environ.get("CLASS_PROFILE")
    if env:
        candidates.append(Path(env))
    candidates.append(Path.cwd() / "class-profile.json")
    candidates.append(Path.cwd() / ".class-profile.json")

    for item in candidates:
        if item.is_file():
            try:
                data = _read(item)
            except Exception as exc:
                raise RuntimeError("班级档案读取失败 %s：%s" % (item, exc))
            data["_source"] = str(item)
            data["_is_example"] = False
            return data

    data = _read(EXAMPLE)
    data["_source"] = str(EXAMPLE)
    data["_is_example"] = True
    return data


def resource(name):
    """取技能包内 assets/ 下资源的绝对路径。"""
    return ASSETS / name


# ------------------------------------------------------------------ 标识图还原
B64_DIR = ASSETS / "logos" / "_b64"
_logos_restored = False


def restore_logos():
    """标识图在仓库里以 base64 存放，首次使用时还原成 png。

    这样做的原因：图片是二进制，用文本协议分发时容易损坏；
    存成 base64 能保证 clone 下来的包和作者本地的包完全一致。
    还原失败不报错——封面会自动降级为不放图，稿子照样能出。
    """
    global _logos_restored
    if _logos_restored:
        return
    _logos_restored = True
    if not B64_DIR.is_dir():
        return
    import base64
    for item in B64_DIR.glob("*.b64"):
        target = B64_DIR.parent / item.name[:-4]
        if target.is_file():
            continue
        try:
            target.write_bytes(base64.b64decode(item.read_text(encoding="ascii")))
        except Exception:
            continue


# ------------------------------------------------------------------ 封面标识
def normalize_logo(raw):
    """把档案里各种写法统一成 {"variant","file","width"}。

    支持三种写法：
        "school"                                  变体名
        "logo_combo.png"                          旧版文件名（兼容）
        {"variant": "custom", "file": "校徽.png"}  完整写法
        "D:/素材/校徽.png"                         直接给路径 = custom
    """
    if isinstance(raw, dict):
        variant = str(raw.get("variant") or "").strip() or "school"
        if variant not in LOGO_VARIANTS and variant != "custom":
            variant = "school"
        width = raw.get("width")
        try:
            width = float(width) if width is not None else None
        except (TypeError, ValueError):
            width = None
        if width is not None and not (0 < width <= 1.5):
            width = None
        return {"variant": variant,
                "file": (raw.get("file") or "").strip(),
                "width": width}

    if isinstance(raw, str) and raw.strip():
        text = raw.strip()
        if text in LOGO_HINTS:
            return {"variant": text, "file": "", "width": None}
        if text in LEGACY_LOGOS:
            return {"variant": LEGACY_LOGOS[text][0], "file": "", "width": None}
        if "/" in text or "\\" in text or "." in text:
            return {"variant": "custom", "file": text, "width": None}
    return {"variant": "school", "file": "", "width": None}


def _locate(file_name):
    """在 assets/ 与 assets/logos/ 里找图片，返回绝对路径或 None。"""
    p = Path(file_name)
    if p.is_absolute():
        return p if p.is_file() else None
    for base in (ASSETS, ASSETS / "logos"):
        cand = base / file_name
        if cand.is_file():
            return cand
    return None


def resolve_logo(raw):
    """档案里的 logo 写法 -> (图片绝对路径 or None, 封面宽度比例)。

    返回 None 表示封面不放图（variant=none 或文件不存在），引擎会自动留白，
    不会报错中断 —— 缺素材时要能降级出稿，而不是拒绝生成。
    """
    info = normalize_logo(raw)
    variant, file_name = info["variant"], info["file"]

    restore_logos()
    width = info["width"]
    if variant == "custom":
        path = _locate(file_name) if file_name else None
        if path is None:
            return None, 0.0
        return path, width or 0.62
    if variant == "none":
        return None, 0.0
    rel, default_w = LOGO_VARIANTS[variant]
    path = _locate(rel)
    return path, width or default_w


def logo_report(raw):
    """一行文字描述当前标识，供 init_profile / selfcheck / 询问单使用。"""
    info = normalize_logo(raw)
    path, width = resolve_logo(info)
    name = {"school": "校徽 + 校名", "school-college": "校徽 + 校名 + 学院名",
            "emblem": "只有校徽", "name": "只有校名",
            "custom": "自备图片", "none": "不放图"}[info["variant"]]
    if path is None:
        if info["variant"] == "none":
            return "封面不放图（variant=none）"
        return "未找到图片：%s（将降级为不放图）" % (info["file"] or info["variant"])
    return "%s  ->  %s（宽度 %d%%）" % (name, path, round(width * 100))
