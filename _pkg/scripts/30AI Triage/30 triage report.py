# -*- coding: utf-8 -*-
"""AI 场景分诊报告 —— Workbench 入口。

读取需求清单 CSV，输出价值×风险象限、ROI 档位、归属分流与自主等级建议。
核心逻辑复用 skills/hr-ai-scenario-triage/scripts/triage.py，不在此处重复实现。
"""

import argparse
import sys
from pathlib import Path


def _load_core():
    """从仓库的 skills 目录加载核心模块；兼容源码与发布包两种路径。"""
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
    raise SystemExit(
        "未找到分诊核心模块。请确认仓库中包含 skills/hr-ai-scenario-triage/scripts/triage.py。\n"
        "已尝试：" + "，".join(str(c) for c in candidates)
    )


def main():
    ap = argparse.ArgumentParser(description="AI 场景分诊报告")
    ap.add_argument("--csv", default="",
                    help="需求清单 CSV 文件（列：id,name,value,risk,cost,affects_others,quarter_ok）")
    ap.add_argument("--json", action="store_true", help="以 JSON 格式输出")
    args = ap.parse_args()

    core = _load_core()
    if not args.csv:
        print("请先选择需求清单 CSV 文件。没有清单可先运行「31 生成分诊模板」。")
        return 1
    try:
        rows = core.load(args.csv)
    except (ValueError, OSError) as e:
        print("读取失败：%s" % e, file=sys.stderr)
        return 1
    if not rows:
        print("清单为空。", file=sys.stderr)
        return 1
    print(core.render_json(rows) if args.json else core.render_markdown(rows))
    return 0


if __name__ == "__main__":
    sys.exit(main())
