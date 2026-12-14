# -*- coding: utf-8 -*-
"""生成 AI 场景分诊模板 CSV —— Workbench 入口。

输出文件可直接用「30 分诊报告」脚本打开，填入 value/risk/cost 后重新运行。
"""

import argparse
import sys
from pathlib import Path


def _load_core():
    here = Path(__file__).resolve().parent
    repo = here.parents[2]
    candidates = [
        repo / "skills" / "hr-ai-scenario-triage" / "scripts",
        here.parent.parent / "skills" / "hr-ai-scenario-triage" / "scripts",
        here / "_core",
    ]
    for p in candidates:
        if (p / "triage.py").exists():
            sys.path.insert(0, str(p))
            import triage
            return triage
    raise SystemExit("未找到分诊核心模块，请确认仓库中包含 skills/hr-ai-scenario-triage/scripts/triage.py")


def main():
    ap = argparse.ArgumentParser(description="生成分诊模板")
    ap.add_argument("--output", default="",
                    help="输出 CSV 文件路径（可选；留空则打印到屏幕）")
    args = ap.parse_args()

    core = _load_core()
    if not args.output:
        core.print_template()
        print("\n提示：把上面的内容保存为 .csv，或设置「输出 CSV 文件路径」直接写入。",
              file=sys.stderr)
        return 0
    try:
        import io
        import contextlib
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            core.print_template()
        p = Path(args.output)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(buf.getvalue(), encoding="utf-8-sig")
        print("模板已写入：%s" % p)
    except OSError as e:
        print("写入失败：%s" % e, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
