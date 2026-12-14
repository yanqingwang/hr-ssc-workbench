#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""triage.py 的单元测试。

运行：
    python -m unittest discover -s skills/hr-ai-scenario-triage/tests -v
"""

import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))

import triage  # noqa: E402


class TestRules(unittest.TestCase):
    def test_quadrant(self):
        self.assertEqual(triage.quadrant(5, 1), "① 优先做")
        self.assertEqual(triage.quadrant(4, 2), "① 优先做")
        self.assertEqual(triage.quadrant(4, 3), "② 先设护栏再做")
        self.assertEqual(triage.quadrant(5, 5), "② 先设护栏再做")
        self.assertEqual(triage.quadrant(3, 2), "③ 有空再说")
        self.assertEqual(triage.quadrant(1, 1), "③ 有空再说")
        self.assertEqual(triage.quadrant(3, 3), "④ 不做")
        self.assertEqual(triage.quadrant(1, 5), "④ 不做")

    def test_tier(self):
        self.assertEqual(triage.tier(4, 2, "y")[0], "第一档 立刻做")
        self.assertEqual(triage.tier(4, 3, "y")[0], "第二档 排期做")
        self.assertEqual(triage.tier(3, 2, "y")[0], "第二档 排期做")
        self.assertEqual(triage.tier(4, 5, "y")[0], "第三档 暂缓")

    def test_tier_degrades_when_not_quarter_deliverable(self):
        self.assertEqual(triage.tier(5, 2, "n")[0], "第二档 排期做")
        self.assertEqual(triage.tier(4, 3, "n")[0], "第三档 暂缓")

    def test_quadrant_overrides_tier(self):
        # 低价值不应排期
        self.assertEqual(triage.apply_quadrant("③ 有空再说", "第二档 排期做"), "第三档 暂缓")
        self.assertEqual(triage.apply_quadrant("④ 不做", "第一档 立刻做"), "—（不做）")
        self.assertEqual(triage.apply_quadrant("① 优先做", "第一档 立刻做"), "第一档 立刻做")

    def test_routing(self):
        self.assertEqual(triage.routing("y"), "交给 Builder")
        self.assertEqual(triage.routing("n"), "自己做")

    def test_autonomy(self):
        self.assertEqual(triage.autonomy(2, 5), "—（不做）")
        self.assertEqual(triage.autonomy(4, 2), "L1–L2 观察/建议")
        self.assertEqual(triage.autonomy(4, 3), "L3 批准后执行")
        self.assertEqual(triage.autonomy(5, 5), "L4 仅护栏内")

    def test_priority_order(self):
        # 高价值低风险低投入 应排在高价值高风险高投入 之前
        self.assertGreater(triage.priority_score(5, 1, 1), triage.priority_score(5, 5, 5))


class TestParsing(unittest.TestCase):
    def _write(self, text):
        import tempfile
        fd, path = tempfile.mkstemp(suffix=".csv")
        with os.fdopen(fd, "w", encoding="utf-8", newline="") as f:
            f.write(text)
        return path

    def test_load_and_render(self):
        csv_text = (
            "id,name,value,risk,cost,affects_others,quarter_ok,notes\n"
            "1,试用期提醒,4,2,2,n,y,\n"
            "2,薪酬调整,5,5,4,y,n,\n"
        )
        path = self._write(csv_text)
        try:
            rows = triage.load(path)
            self.assertEqual(len(rows), 2)
            self.assertEqual(rows[0]["quadrant"], "① 优先做")
            self.assertEqual(rows[1]["quadrant"], "② 先设护栏再做")
            md = triage.render_markdown(rows)
            self.assertIn("分诊总表", md)
            self.assertIn("待人工确认", md)
        finally:
            os.unlink(path)

    def test_rejects_out_of_range(self):
        path = self._write("id,name,value,risk,cost,affects_others,quarter_ok\n1,x,9,2,2,n,y\n")
        try:
            with self.assertRaises(ValueError):
                triage.load(path)
        finally:
            os.unlink(path)

    def test_rejects_missing_field(self):
        path = self._write("id,name,value,risk\n1,x,4,2\n")
        try:
            with self.assertRaises(ValueError):
                triage.load(path)
        finally:
            os.unlink(path)


if __name__ == "__main__":
    unittest.main()
