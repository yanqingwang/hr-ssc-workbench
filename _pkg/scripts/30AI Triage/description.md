# AI 场景分诊 · Workbench 使用说明

## 这个模块做什么

把一堆 HR / SSC 的 AI 需求，按统一规则排成「先做哪个、谁来做、要不要护栏」。

它是 `hr-ai-scenario-triage` Skill 在 Workbench 里的第一个可执行案例：
**Skill 提供判断方法，这里的脚本负责把方法跑起来。**

## 两个脚本

| 编号 | 脚本 | 作用 |
|---|---|---|
| 30 | `30 triage report.py` | 读取需求清单 CSV，输出分诊报告 |
| 31 | `31 triage template.py` | 生成空白模板 CSV |

## 典型用法

1. 先在 Workbench 里运行 **31 生成分诊模板**，得到一个 CSV（也可留空直接看屏幕输出）
2. 把 CSV 放到脚本目录或数据目录，用 Excel 打开填写：
   - `value` 价值 1–5
   - `risk` 风险 1–5（错了能不能兜住）
   - `cost` 投入 1–5
   - `affects_others` 是否影响别人 `y/n`
   - `quarter_ok` 一个季度内能否拿出可数交付物 `y/n`
3. 运行 **30 分诊报告**，在文件选择器里选这个 CSV
4. 输出会给出四张清单：优先做 / 先设护栏 / 有空再说 / 不做

## 治理规则（重要）

**脚本只做机械计算，分数必须由人填。**

它不会替你判断「值多少钱」「错了最坏是什么」「谁有权说停」。
输出末尾的「待人工确认」清单，需要人逐项回答后才能进入下一步。

价值、风险、投入的打分锚点见仓库：
`skills/hr-ai-scenario-triage/references/matrix.md`

分流规则（自己做 vs Builder）见：
`skills/hr-ai-scenario-triage/references/routing.md`

## 编号约定

本目录及脚本使用两位数字前缀（`30`、`31`），这是 Workbench 的治理准则：

- 文件夹两位数前缀 →  Modules 才会在菜单中显示
- 脚本两位数前缀 → 才会被识别为可运行脚本
- 下划线开头的辅助文件（如 `_core.py`）不会被运行

新增场景请继续用 `32`、`33`……，不要改用无编号名称。
