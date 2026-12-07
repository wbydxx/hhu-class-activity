# -*- coding: utf-8 -*-
"""一键自检：环境 -> 档案 -> 标识 -> 策划书与纪要各出一次 -> 规范校验 -> 交互流程回归。

用法：python scripts/selfcheck.py
退出码 0 = 全部通过；输出可直接存档，作为「材料齐全可复现」的佐证。
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
PY = sys.executable
ASSETS = ROOT / "assets"
DEMO_DIR = ASSETS / "demo"
DEMO = DEMO_DIR / "sample-output.docx"
DEMO_MINUTES = DEMO_DIR / "sample-minutes.docx"


def step(title, args):
    print("\n--- " + title + " ---")
    proc = subprocess.run(
        [PY] + [str(a) for a in args],
        capture_output=True, text=True,
        encoding="utf-8", errors="replace",
    )
    out = ((proc.stdout or "") + (proc.stderr or "")).strip()
    if out:
        print(out[-2500:])
    print("结果：退出码 " + str(proc.returncode))
    return proc.returncode


def check_logos(profile):
    """封面标识矩阵：每种变体都要能解析到图（none 除外），默认必须是校名校徽版。"""
    from profile import LOGO_VARIANTS, logo_report, resolve_logo
    print("\n--- 0/6 封面标识 ---")
    ok = True
    for variant in LOGO_VARIANTS:
        path, width = resolve_logo({"variant": variant})
        if variant == "none":
            good = path is None
        else:
            good = bool(path) and Path(path).is_file()
        print("  [%s] %-14s %s" % ("OK" if good else "缺失", variant,
                                   logo_report({"variant": variant})))
        ok = ok and good
    default_path, default_w = resolve_logo(profile.get("logo"))
    print("  当前档案默认：" + logo_report(profile.get("logo")))
    if default_path and "school-college" in str(default_path):
        print("  ! 默认用的是「含学院名」的图：换学校会串校，"
              "确认这是你们要的效果")
    return 0 if ok else 1


def flow_suite():
    """交互流程回归：问 -> 答 -> 记 -> 生成 -> 回执，每一步都断言。

    这一段的作用不是测排版，而是测「新使用者的那几步不会被卡住」：
    必答项不能被默认糊过去、答过的不再问、占位没填不许出稿、
    两个阶段的内容文件不能互相串。
    """
    print("\n--- 6/6 交互流程（问→答→记→生成→回执） ---")
    tmp = Path(tempfile.mkdtemp(prefix="flowcheck-"))
    fails = []

    def run(args):
        proc = subprocess.run([PY] + [str(a) for a in args], cwd=str(tmp),
                              capture_output=True, text=True,
                              encoding="utf-8", errors="replace")
        return proc.returncode, (proc.stdout or "") + (proc.stderr or "")

    def expect(name, cond, detail=""):
        print("  [%s] %s%s" % ("OK" if cond else "失败", name,
                               "" if cond else "  <- " + detail[:90]))
        if not cond:
            fails.append(name)

    try:
        rc, out = run([HERE / "init_profile.py", "--from-example", "--force"])
        expect("初始化档案", rc == 0 and (tmp / "class-profile.json").is_file(), out)

        rc, out = run([HERE / "flow.py", "status"])
        expect("status 给出下一步", rc == 0 and "下一步" in out, out)

        rc, out = run([HERE / "flow.py", "ask"])
        expect("第一题是必答项", rc == 0 and "必须由你提供" in out, out)

        rc, out = run([HERE / "flow.py", "answer", "title=默认"])
        expect("必答项拒绝按默认", rc == 2, out)

        rc, out = run([HERE / "flow.py", "answer",
                       "title=测试分享会", "time=11月20日19:00—20:30"])
        expect("记账成功", rc == 0 and "已记下" in out, out)

        rc, out = run([HERE / "flow.py", "ask"])
        expect("答过的不再问（下一题是标识）", "标识" in out, out)

        rc, out = run([HERE / "flow.py", "answer", "logo=①", "venue=默认",
                       "audience=默认", "organizer=默认", "extras=默认"])
        profile_file = tmp / "class-profile.json"
        try:
            saved = json.loads(profile_file.read_text(encoding="utf-8"))
        except Exception:
            saved = {}
        expect("标识写回档案，下次不再问", saved.get("logo_confirmed") is True, out)

        rc, out = run([HERE / "flow.py", "ask"])
        expect("问完后不再罗列问题", "都答完了" in out, out)

        rc, out = run([HERE / "flow.py", "draft"])
        contents = list(tmp.glob("*-content.json"))
        expect("生成骨架文件", rc == 0 and len(contents) == 1, out)
        body = contents[0].read_text(encoding="utf-8") if contents else ""
        expect("骨架带占位标记", "【待写" in body)

        rc, out = run([HERE / "flow.py", "build"])
        expect("占位没填时拦住不出稿", rc == 2, out)

        shutil.copy(str(ASSETS / "example-plan.json"), str(tmp / "done.json"))
        rc, out = run([HERE / "flow.py", "build", "--content", "done.json"])
        expect("完整内容能生成并过两道校验",
               rc == 0 and (tmp / "done策划书.docx").is_file(), out)

        rc, out = run([HERE / "flow.py", "receipt"])
        expect("回执卡列出交付物与假设", "回执卡" in out and "交付物" in out, out)

        rc, out = run([HERE / "flow.py", "--phase", "meeting", "ask"])
        expect("纪要第一题问的是讨论结论", "讨论" in out, out)

        rc, out = run([HERE / "flow.py", "--phase", "meeting", "answer",
                       "topics=定了时间与分工",
                       "when_where=11月18日19:00，教学楼A302，线下",
                       "who=班长主持，学习委员记录，班委应到7人实到7人，无人请假",
                       "kind=筹备会"])
        rc, out = run([HERE / "flow.py", "--phase", "meeting", "draft"])
        plan_file = tmp / "测试分享会-content.json"
        mins_file = tmp / "测试分享会-minutes-content.json"
        expect("纪要骨架独立命名，不覆盖策划书内容",
               mins_file.is_file() and plan_file.is_file(), out)
        if plan_file.is_file() and mins_file.is_file():
            try:
                plan_doc = json.loads(plan_file.read_text(encoding="utf-8"))
                mins_doc = json.loads(mins_file.read_text(encoding="utf-8"))
            except Exception:
                plan_doc, mins_doc = {}, {}
            expect("两个阶段的内容文件互不串味",
                   plan_doc.get("doc_type") in (None, "", "plan")
                   and mins_doc.get("doc_type") == "meeting")

        rc, out = run([HERE / "flow.py", "--phase", "summary", "build"])
        expect("总结不出文档", "不生成" in out, out)
    finally:
        shutil.rmtree(str(tmp), ignore_errors=True)

    if fails:
        print("  ! 未通过：" + "、".join(fails))
        return 1
    return 0


def main():
    print("=" * 58)
    print("hhu-class-activity 一键自检")
    print("=" * 58)
    print("解释器：" + PY)
    sys.path.insert(0, str(HERE))
    from profile import load_profile
    profile = load_profile()
    print("生效档案：" + profile["_source"])
    print("班级：" + str(profile.get("class_short", "未填写")))
    if profile["_is_example"]:
        print("注意：当前用示例档案，尚未初始化本班档案（不影响自检）。")

    DEMO_DIR.mkdir(parents=True, exist_ok=True)
    codes = [check_logos(profile)]
    codes.append(step(
        "1/6 用示例内容生成策划书",
        [HERE / "build_plan.py", ASSETS / "example-plan.json", "-o", DEMO],
    ))
    if codes[-1] != 0:
        print("\n生成失败，后续校验跳过。先按上方报错排查依赖与档案。")
        return 1
    codes.append(step("2/6 综合自检 verify_docx.py",
                      [HERE / "verify_docx.py", DEMO]))
    codes.append(step("3/6 公文八条审计 audit_spec.py",
                      [HERE / "audit_spec.py", DEMO]))
    codes.append(step(
        "4/6 生成会议纪要",
        [HERE / "build_plan.py", ASSETS / "example-minutes.json",
         "-o", DEMO_MINUTES],
    ))
    if codes[-1] == 0:
        codes.append(step(
            "5/6 纪要按照公文规范自检",
            [HERE / "verify_docx.py", DEMO_MINUTES,
             "--layout", "plain", "--doc-type", "meeting"],
        ))
    else:
        codes.append(1)
    codes.append(flow_suite())

    print("\n" + "=" * 58)
    if all(code == 0 for code in codes):
        print("全部通过。演示成品：")
        print("  策划书：" + str(DEMO))
        print("  会议纪要：" + str(DEMO_MINUTES))
        print("该文件与本次自检输出，可作为「可复现」佐证留存。")
        return 0
    print("存在未通过项，按上方报错修正后再打包。")
    return 1


if __name__ == "__main__":
    sys.exit(main())
