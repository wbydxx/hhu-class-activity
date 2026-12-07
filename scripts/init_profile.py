# -*- coding: utf-8 -*-
"""首次使用：生成班级档案，并探测本机环境。

用法：
    python scripts/init_profile.py                   生成空白档案到当前目录
    python scripts/init_profile.py --from-example   用示例值生成，便于先试跑
    python scripts/init_profile.py --out ./my.json 指定输出位置
    python scripts/init_profile.py --force         覆盖已有档案
    python scripts/init_profile.py --check         只探测环境，不写文件
    python scripts/init_profile.py --logo school-college   同时定下封面标识
"""
import argparse
import json
import shutil
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from profile import (  # noqa: E402
    EXAMPLE, LOGO_HINTS, LOGO_VARIANTS, TEMPLATE, load_profile, logo_report,
)


def probe():
    print("本机环境：")
    print("  Python " + sys.version.split()[0] + "  (" + sys.executable + ")")
    for mod, label, hint in (
        ("docx", "python-docx", "pip install python-docx"),
        ("PIL", "Pillow", "pip install Pillow"),
    ):
        try:
            __import__(mod)
            print("  [OK]   " + label)
        except Exception:
            print("  [缺失] " + label + "  ->  " + hint)
    try:
        import win32com.client  # noqa: F401
        print("  [OK]   pywin32（可用 Word/WPS 自动校准目录页码）")
    except Exception:
        print("  [降级] 未装 pywin32：目录只画点线不写页码，不影响交付")
    print("  公文字体：建议装 方正小标宋简体 / 仿宋_GB2312 / 楷体_GB2312；")
    print("             缺字体时由 Word/WPS 自动回退，交付文件仍合规。")


def main():
    ap = argparse.ArgumentParser(description="初始化班级档案")
    ap.add_argument("--out", default="class-profile.json")
    ap.add_argument("--from-example", action="store_true")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--logo", choices=list(LOGO_VARIANTS) + ["custom"],
                    help="封面标识：school（默认，校徽+校名）/ school-college "
                         "（含院名）/ emblem / name / none / custom")
    args = ap.parse_args()

    probe()
    current = load_profile()
    print("\n当前生效档案：" + current["_source"])
    print("  班级：" + str(current.get("class_short", "未填写")))
    print("  封面标识：" + logo_report(current.get("logo")))
    if current["_is_example"]:
        print("  提示：正在用技能包内的示例档案，尚未初始化本班档案。")

    if args.check:
        print("\n可换的标识：" + "、".join(
            "%s（%s）" % (k, v) for k, v in LOGO_HINTS.items()))
        print("下一步：python scripts/intake.py --phase plan   # 看这一稿要问什么")
        return 0

    target = Path(args.out).resolve()
    if target.exists() and not args.force:
        print("\n档案已存在，未覆盖：" + str(target))
        print("需要重建请加 --force")
        return 0
    target.parent.mkdir(parents=True, exist_ok=True)
    source = EXAMPLE if args.from_example else TEMPLATE
    shutil.copy2(str(source), str(target))

    if args.logo:
        data = json.loads(target.read_text(encoding="utf-8"))
        data["logo"] = {"variant": args.logo, "file": "", "width": None}
        data["logo_confirmed"] = True
        target.write_text(json.dumps(data, ensure_ascii=False, indent=2),
                          encoding="utf-8")
        print("\n封面标识已定为：" + args.logo + "（之后不再询问）")

    print("\n已生成班级档案：" + str(target))
    if args.from_example:
        print("内容来自虚构示例，可直接试跑；正式使用前请改成真实信息。")
    else:
        print("这是空白模板：把所有 {{...}} 占位符换成你们班的信息即可。")
    print("\n接着做两件事：")
    print("  1) 编辑档案，填上学校、学院、班级、人数、常用场地")
    print("  2) python scripts/intake.py --phase plan   # 看这一稿要问你什么")
    return 0


if __name__ == "__main__":
    sys.exit(main())
