# HR SSC Workbench

HR 共享服务中心（SSC）的两件套：

1. **Workbench** —— 自解压、免安装、可移植的 Python 运行环境 + Web 脚本工作台，让不装 Python 的同事也能跑自动化脚本
2. **Skills** —— 可复用的判断方法，比如「一堆 AI 需求该先做哪个」

> 原名 `HR-Automation-Workbench`，为覆盖更广的 HR SSC 场景改名为 `HR SSC Workbench`。

---

## 一、Skills（判断方法）

### `hr-ai-scenario-triage` — HR AI 场景分诊

当手上有一堆 HR / SSC 的 AI 或自动化需求，需要判断**先做哪个、值不值得投、该交给谁**时使用。

**核心流程：四问 → 两轴 → 三档 → 分流**

| 步骤 | 内容 |
|---|---|
| 四问 | 值多少钱？错了最坏是什么？谁有权说停？一个季度能看到什么数？ |
| 两轴 | 价值 × 风险 → ①优先做 / ②先设护栏 / ③有空再说 / ④不做 |
| 三档 | 投入代价 → 立刻做 / 排期做 / 暂缓 |
| 分流 | 错了会影响别人吗？不会→自己做；会→交给 Builder |

**用法：**

```bash
# 生成空白模板
python skills/hr-ai-scenario-triage/scripts/triage.py --init > candidates.csv

# 填好后运行
python skills/hr-ai-scenario-triage/scripts/triage.py candidates.csv
python skills/hr-ai-scenario-triage/scripts/triage.py candidates.csv --json

# 自检
python skills/hr-ai-scenario-triage/scripts/triage.py --self-test
python -m unittest discover -s skills/hr-ai-scenario-triage/tests -v
```

**目录：**

```
skills/hr-ai-scenario-triage/
├── SKILL.md                 # 方法、四问、输出模板、常见错误
├── references/
│   ├── matrix.md            # 价值/风险打分锚点
│   └── routing.md           # 两类分流与 Builder
├── scripts/triage.py        # 打分与报告（仅标准库）
├── examples/candidates.csv  # 示例输入
└── tests/test_triage.py     # 10 个单元测试
```

> 脚本只做机械计算（象限、档位、排序、警告）。
> **所有分数必须由人填写 —— 它不猜。**

---

## 二、Workbench（运行环境）

免安装、可移植的 Python 运行环境 + Web 脚本工作台。

### This repository (code only)

| Path | What it is |
| --- | --- |
| `_app/` | Workbench web app (Flask) + settings GUI |
| `_pkg/scripts/` | Bundled automation scripts (onboarding, probation, data analysis) |
| `_pkg/data_default/` | Default profile data (task schedule template) |
| `wk/scripts/` | Default script folder used on first run |
| `Workbench.cmd` / `Settings.cmd` | Launchers |
| `README.txt` | Original bilingual readme |

### Not in this repository

- `_runtime/` — the bundled portable Python (~440 MB), shipped only in the release archive
- `wk/data/` — runtime data (HR/personal data is never committed)
- caches and artifacts (`*.db`, `__pycache__`, logs)

### Run

1. Download `Workbench.7z` from the latest **release** (or build your own).
2. Double-click `Workbench.cmd` → opens http://127.0.0.1:5000
3. `Settings.cmd` → choose script/data directories, workbench name, theme.

> Release archives must include `skills/` — the `30AI Triage` module reuses
> `skills/hr-ai-scenario-triage/scripts/triage.py` as its core and does not duplicate the logic.

### Script auto-discovery

- Folders and scripts prefixed with two digits become menu groups and runnable cards
  (e.g. `10onboarding/11_offer_bulk_send.py`).
- Adding a feature = add a number-prefixed folder + script; no app changes.

---

## 三、为什么放在一起

Workbench 解决「**跑得起来**」（环境、依赖、权限），Skills 解决「**该做什么**」（选场景、排优先级、定边界）。

两件事缺一不可：选错了场景，工具再顺手也是浪费；选对了场景却跑不起来，等于零。

## Security

No credentials or personal data are committed here.

Public-release sanitization:

- Company and entity names are replaced with generic examples (`Example Company`).
- DocuSign account / template IDs are placeholders (`REPLACE_WITH_TEMPLATE_ID`,
  `YOUR_DOCUSIGN_ACCOUNT_ID`) — set them via env vars or your own config.
- Sample personal data (ID numbers, bank accounts, phone numbers) are dummy zeros.
- The internal FX endpoint is no longer hardcoded; set `WORKBENCH_FX_INTERNAL_URL`
  if you need it.
- Flask session key is generated at runtime; set `WORKBENCH_SECRET_KEY` to persist it.
- `wk/data/` is never committed and is **not** included in release archives.

## License

仅供学习与内部参考使用。
