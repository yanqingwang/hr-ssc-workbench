#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""HR AI 场景分诊 —— 把需求清单算成象限、档位与分流建议。

用法：
    python triage.py --init > candidates.csv      # 生成空白模板
    python triage.py candidates.csv               # Markdown 报告
    python triage.py candidates.csv --json        # JSON 输出
    python triage.py --self-test                  # 自检

设计原则：脚本只做机械计算（象限、档位、排序）。
所有分数必须由人填写 —— 它不猜。
"""

import argparse
import csv
import io
import json
import sys

FIELDS = ["id", "name", "value", "risk", "cost",
          "affects_others", "quarter_ok", "notes"]

HEADER_CN = {
    "id": "编号", "name": "需求名称",
    "value": "价值", "risk": "风险", "cost": "投入",
    "affects_others": "影响别人", "quarter_ok": "季度可交付", "notes": "备注",
}

TEMPLATE_ROWS = [
    ["1", "试用期提醒与跟进", "4", "2", "2", "n", "y", "每日 2h→0.5h，已跨国复用"],
    ["2", "考勤/报表拆分与校验", "4", "2", "2", "n", "y", "每月 15h→0.5h"],
    ["3", "政策知识库问答", "4", "3", "4", "y", "n", "需 COE/区域/HRBP 三方定口径"],
    ["4", "薪酬调整建议", "5", "5", "4", "y", "n", "法律责任不可撤回"],
    ["5", "个人助手零散用法", "2", "1", "1", "n", "y", ""],
    ["6", "合规判断自动化", "2", "5", "5", "y", "n", "价值不清、后果担不起"],
]


def _yn(val, field, rowid):
    v = str(val).strip().lower()
    if v in ("y", "yes", "1", "true", "是"):
        return "y"
    if v in ("n", "no", "0", "false", "否", ""):
        return "n"
    raise ValueError(f"第 {rowid} 行的 {field} 必须是 y/n，收到 {val!r}")


def _score5(val, field, rowid):
    try:
        n = int(str(val).strip())
    except ValueError:
        raise ValueError(f"第 {rowid} 行的 {field} 必须是 1-5 的整数，收到 {val!r}")
    if not 1 <= n <= 5:
        raise ValueError(f"第 {rowid} 行的 {field} 必须在 1-5 之间，收到 {n}")
    return n


def quadrant(value, risk):
    if value >= 4 and risk <= 2:
        return "① 优先做"
    if value >= 4 and risk >= 3:
        return "② 先设护栏再做"
    if value <= 3 and risk <= 2:
        return "③ 有空再说"
    return "④ 不做"


def tier(value, cost, quarter_ok):
    """档位：先按投入与价值定档，再看季度可交付性降档。"""
    if value >= 4 and cost <= 2:
        t = "第一档 立刻做"
    elif cost <= 3:
        t = "第二档 排期做"
    else:
        t = "第三档 暂缓"
    degraded = False
    if quarter_ok == "n" and t != "第三档 暂缓":
        t = "第三档 暂缓" if t == "第二档 排期做" else "第二档 排期做"
        degraded = True
    return t, degraded


def apply_quadrant(q, t):
    """象限优先：低价值项不进排期，不做的项直接标不做。"""
    if q == "④ 不做":
        return "—（不做）"
    if q == "③ 有空再说":
        return "第三档 暂缓"
    return t


def routing(affects_others):
    return "交给 Builder" if affects_others == "y" else "自己做"


def autonomy(value, risk):
    if value <= 3 and risk >= 3:
        return "—（不做）"
    if risk <= 2:
        return "L1–L2 观察/建议"
    if risk == 3:
        return "L3 批准后执行"
    return "L4 仅护栏内"


def priority_score(value, risk, cost):
    """用于同象限内排序：重价值、惩风险与投入。"""
    return value * 2 - risk - cost


def warnings_for(r):
    out = []
    v, risk, cost = r["value"], r["risk"], r["cost"]
    if r["quadrant"] == "④ 不做":
        return ["价值低且风险高：建议直接排除，不进入评估"]
    if r["quadrant"] == "③ 有空再说":
        return ["价值有限：可留给个人自行尝试，不必占用团队资源"]
    if v >= 4 and risk >= 4:
        out.append("高价值但高风险：必须先定护栏与人类负责人")
    if risk >= 4:
        out.append("涉敏感决策：确认「谁有权说停」")
    if cost >= 4:
        out.append("投入代价大：先算 ROI，并找季度内可验证的最小版本")
    if r["quarter_ok"] == "n" and r["tier"] != "第三档 暂缓":
        out.append("季度内难有可数交付物：已自动降档")
    if r["affects_others"] == "y" and cost <= 2:
        out.append("影响面大但投入小：注意别绕过验证直接铺开")
    if v >= 4 and risk <= 2 and cost <= 2 and not out:
        out.append("典型的第一档：可直接排期")
    return out


def load(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        missing = [c for c in ("id", "name", "value", "risk", "cost",
                               "affects_others", "quarter_ok") if c not in (reader.fieldnames or [])]
        if missing:
            raise ValueError(f"CSV 缺少字段：{', '.join(missing)}")
        rows = []
        for raw in reader:
            rid = (raw.get("id") or "").strip() or "?"
            r = {
                "id": rid,
                "name": (raw.get("name") or "").strip() or "(未命名)",
                "value": _score5(raw.get("value"), "value", rid),
                "risk": _score5(raw.get("risk"), "risk", rid),
                "cost": _score5(raw.get("cost"), "cost", rid),
                "affects_others": _yn(raw.get("affects_others"), "affects_others", rid),
                "quarter_ok": _yn(raw.get("quarter_ok"), "quarter_ok", rid),
                "notes": (raw.get("notes") or "").strip(),
            }
            r["quadrant"] = quadrant(r["value"], r["risk"])
            base_tier, r["degraded"] = tier(r["value"], r["cost"], r["quarter_ok"])
            r["tier"] = apply_quadrant(r["quadrant"], base_tier)
            r["routing"] = "—" if r["quadrant"] == "④ 不做" else routing(r["affects_others"])
            r["autonomy"] = autonomy(r["value"], r["risk"])
            r["score"] = priority_score(r["value"], r["risk"], r["cost"])
            r["warnings"] = warnings_for(r)
            rows.append(r)
    return rows


def sort_key(r):
    order = {"① 优先做": 0, "② 先设护栏再做": 1, "③ 有空再说": 2, "④ 不做": 3}
    return (order.get(r["quadrant"], 9), -r["score"], r["id"])


def render_markdown(rows):
    rows = sorted(rows, key=sort_key)
    buf = io.StringIO()
    w = buf.write

    w("## 分诊总表\n\n")
    w("| 编号 | 需求 | 价值 | 风险 | 投入 | 象限 | 档位 | 归属 | 自主等级 |\n")
    w("|---|---|---|---|---|---|---|---|---|\n")
    for r in rows:
        w(f"| {r['id']} | {r['name']} | {r['value']} | {r['risk']} | {r['cost']} "
          f"| {r['quadrant']} | {r['tier']} | {r['routing']} | {r['autonomy']} |\n")

    groups = [
        ("① 优先做", "建议动作：优先做"),
        ("② 先设护栏再做", "建议动作：先设护栏"),
        ("③ 有空再说", "建议动作：有空再说"),
        ("④ 不做", "建议动作：不做"),
    ]
    w("\n## 建议动作\n")
    for q, title in groups:
        items = [r for r in rows if r["quadrant"] == q]
        w(f"\n### {title}（{len(items)} 项）\n")
        if not items:
            w("- （无）\n")
            continue
        for r in items:
            w(f"- **{r['name']}**（{r['tier']}，{r['routing']}，{r['autonomy']}，优先级分 {r['score']}）\n")
            for warn in r["warnings"]:
                w(f"  - {warn}\n")

    w("\n## 待人工确认（脚本不替你判断）\n")
    w("- [ ] 每个需求的「谁有权说停」是否已有明确的人\n")
    w("- [ ] 高风险项的护栏方案（审批方式 / 审计 / 回滚）\n")
    w("- [ ] 第三档项目的 ROI 假设与季度内最小可验证版本\n")
    risky = [r for r in rows if r["risk"] >= 4 and r["quadrant"] != "④ 不做"]
    if risky:
        w("\n> 以下项目风险 ≥ 4，未定护栏前不要上线：\n")
        for r in risky:
            w(f"> - {r['name']}\n")
    return buf.getvalue()


def render_json(rows):
    return json.dumps({"count": len(rows), "items": sorted(rows, key=sort_key)},
                      ensure_ascii=False, indent=2)


def print_template():
    out = io.StringIO()
    wr = csv.writer(out)
    wr.writerow(FIELDS)
    for row in TEMPLATE_ROWS:
        wr.writerow(row)
    sys.stdout.write(out.getvalue())


def self_test():
    assert quadrant(5, 1) == "① 优先做"
    assert quadrant(5, 5) == "② 先设护栏再做"
    assert quadrant(2, 1) == "③ 有空再说"
    assert quadrant(2, 5) == "④ 不做"
    assert tier(4, 2, "y")[0] == "第一档 立刻做"
    assert tier(4, 3, "y")[0] == "第二档 排期做"
    assert tier(4, 5, "y")[0] == "第三档 暂缓"
    # 季度不可交付应降档
    assert tier(4, 2, "n")[0] == "第二档 排期做"
    assert tier(4, 3, "n")[0] == "第三档 暂缓"
    assert apply_quadrant("④ 不做", "第一档 立刻做") == "—（不做）"
    assert apply_quadrant("③ 有空再说", "第二档 排期做") == "第三档 暂缓"
    assert apply_quadrant("① 优先做", "第一档 立刻做") == "第一档 立刻做"
    assert routing("y") == "交给 Builder"
    assert routing("n") == "自己做"
    assert autonomy(2, 5) == "—（不做）"
    assert autonomy(4, 2) == "L1–L2 观察/建议"
    assert autonomy(4, 3) == "L3 批准后执行"
    assert autonomy(5, 5) == "L4 仅护栏内"
    assert priority_score(5, 1, 1) > priority_score(4, 2, 2)
    # 端到端：模板数据可被解析
    tmp = io.StringIO()
    wr = csv.writer(tmp)
    wr.writerow(FIELDS)
    for row in TEMPLATE_ROWS:
        wr.writerow(row)
    path = "/tmp/_triage_selftest.csv"
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(tmp.getvalue())
    rows = load(path)
    assert len(rows) == len(TEMPLATE_ROWS)
    assert any(r["quadrant"] == "④ 不做" for r in rows)
    md = render_markdown(rows)
    assert "分诊总表" in md and "待人工确认" in md
    print("self-test OK — %d cases" % len(rows))


def main(argv=None):
    ap = argparse.ArgumentParser(description="HR AI 场景分诊")
    ap.add_argument("csv", nargs="?", help="需求清单 CSV 路径")
    ap.add_argument("--init", action="store_true", help="输出空白模板到 stdout")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    ap.add_argument("--self-test", action="store_true", help="运行自检")
    args = ap.parse_args(argv)

    if args.self_test:
        self_test()
        return 0
    if args.init:
        print_template()
        return 0
    if not args.csv:
        ap.print_help()
        return 2
    try:
        rows = load(args.csv)
    except (ValueError, OSError) as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    if not rows:
        print("清单为空。", file=sys.stderr)
        return 1
    print(render_json(rows) if args.json else render_markdown(rows))
    return 0


if __name__ == "__main__":
    sys.exit(main())
