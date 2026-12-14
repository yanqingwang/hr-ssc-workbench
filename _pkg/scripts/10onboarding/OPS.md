# Dev 运维手册 — DocuSign Offer 批量发送

**最后更新**: 2026-08-15  
**模板**: MY_Offer_Example_Bulk_Send-DEV2 (a984ec81)  
**模板ID**: REPLACE_WITH_TEMPLATE_ID  
**账户**: EXAMPLE_ACCOUNT_ID (example-MY, demo.docusign.net)

---

## 1. 快速开始

```bash
cd /home/wang/wk/code/docusign-keys/DEV

# 从 XLSX 批量发送
python send_example_test.py --xlsx Sample-Bulk-Recipient.xlsx --status sent

# 从 CSV 批量发送
python send_example_test.py --csv example_test_batch.csv --status sent

# 仅验证不发（干运行）
python send_example_test.py --xlsx Sample-Bulk-Recipient.xlsx --dry-run

# 发送指定行
python send_example_test.py --xlsx Sample-Bulk-Recipient.xlsx --index 0 --status sent

# 使用内置样本发送
python send_example_test.py --status sent
```

---

## 2. 数据格式

### 2.1 XLSX/CSV 列前缀

| 前缀 | 用途 | 示例 |
|------|------|------|
| `HR Manager::` | HR 经理收件人 | `HR Manager::Email` |
| `Employee::` | 员工签署人字段 | `Employee::Full Name as Per IC` |
| `Document Generation::` | DocGen 合并字段 | `Document Generation::Job Title` |
| (无前缀) | 员工字段（裸格式） | `Full Name as Per IC` |

### 2.2 必填列

| 列名 | 说明 | 默认值 |
|------|------|--------|
| `Employee::Name` | 员工姓名 | **必填** |
| `Employee::Email` | 员工邮箱 | user2@example.com |
| `HR Manager::Email` | HR 经理邮箱 | user2@example.com |

### 2.3 XLSX 模板

参考文件: `Sample-Bulk-Recipient.xlsx` (153 列)

- 6 列 HR Manager
- 133 列 Employee (覆盖全部 126 个可填写模板标签)
- 14 列 Document Generation

---

## 3. 发送流程

脚本按以下 5 步执行:

```
[1] 获取模板结构 → 识别 126 个可填写标签 (25 个必填)
[2] 加载数据文件 → 解析 XLSX/CSV 行
[3] 预发送验证 → 所有必填字段必须有数据，否则报错
[4] 创建信封 → 发送到 DocuSign API
[5] 发送后验证 → 检查信封中标签值是否正确写入
```

### 3.1 预发送验证

- 检查每个必填 (`required=true`) 模板标签是否有对应数据
- 缺少必填数据 → 报错，拒绝发送
- 缺少选填数据 → 允许通过（警告）

### 3.2 发送后验证

- 创建信封后，从 API 读取实际标签值
- 对比输入数据，确认所有有数据的标签都已正确写入
- 如果验证失败且信封未发送 → 自动作废

---

## 4. 手机号发送 (SMS)

### 4.1 支持方式

- `Employee::PhoneNumber` → 员工 SMS 接收
- `HR Manager::PhoneNumber` → HR 经理 SMS 接收

### 4.2 手机号格式

| 格式 | 示例 |
|------|------|
| 带国家码 | `+00000000000` |
| 本地格式 | `012-3456789` |
| 纯数字 | `0123456789` |

### 4.3 SMS 降级

如果账户缺少 SMS 权限 (ACCOUNT_LACKS_PERMISSIONS)，脚本自动降级为邮件发送:
- HR Manager → 使用 `HR Manager::Email`
- Employee → 使用 `Employee::Email`

**当前状态**: DEV 账户 (EXAMPLE_ACCOUNT_ID) 未开通 SMS 权限，自动降级为邮件。

---

## 5. Document Generation (DocGen)

Offer Letter (DOCX) 使用 DocuSign DocGen 进行文档内容动态生成。

### 5.1 DocGen 字段 (14 个)

| 字段 | 类型 | 说明 |
|------|------|------|
| REQ_ID | TextBox | 需求编号 |
| Initiate_Date | Date | 发起日期 |
| Employee_Full_Name | TextBox | 员工全名 |
| Identification_Card_Number | TextBox | IC 号码 |
| Employee_Home_Address | TextBox | 家庭地址 |
| Job_Title | TextBox | 职位 |
| Band_Level_Role | TextBox | 职级 |
| Effective_Date | Date | 生效日期 |
| Currency | Select | 币种 (MYR/USD) |
| Monthly_Basic_Salary | Number | 月基本薪资 |
| Incentive_Rate | TextBox | 激励比例 |
| Probation_Period | TextBox | 试用期 |
| Month_s_Notice_Confirmed | Select | 确认通知月数 |
| Month_s_Written_Notice | Select | 书面通知月数 |

### 5.2 ⚠️ DocGen API 限制

**DocuSign API 不支持通过 API 设置 DocGen 字段值。**

DocGen 字段必须通过 Web UI 的 add-genforms 页面手动填写:
1. 在 DocuSign Web UI 打开模板
2. 点击 "Use" 使用模板
3. 在 add-genforms 页面填写 14 个 DocGen 字段
4. 继续添加字段并发送

---

## 6. 模板结构

### 6.1 文档清单 (5 个)

| 顺序 | 文档名 | 类型 | 说明 |
|------|--------|------|------|
| 1 | MY_Offer_Example_Bulk_Send.docx | DOCX (DocGen) | Offer Letter |
| 2 | MY_Onboarding_Notice_Collection_of_Personal_Data_Example.pdf | PDF | 个人信息收集通知 |
| 3 | MY_Onboarding_Employee_Acknowledgement-C_Example.pdf | PDF | 员工确认书 |
| 4 | MY_Onboarding_Attachment_Collection_Example.pdf | PDF | 附件采集 |
| 5 | MY_Onboarding_Employee_Profile_Form_Example.pdf | PDF | 员工信息表 |

### 6.2 角色与标签

| 角色 | 路由顺序 | 标签数 |
|------|---------|--------|
| HR Manager | 1 | 1 (签名) |
| Employee | 2 | 148 (含签名、全名、日期、文本、列表、数字、单选、附件) |

### 6.3 可填写标签分类

| 类型 | 数量 | 必填 |
|------|------|------|
| textTabs | 92 | 部分 |
| listTabs | 29 | 部分 |
| dateTabs | 7 | 部分 |
| numberTabs | 2 | 0 |
| radioGroupTabs | 3 | 0 |

---

## 7. 常见问题

### 部分变量不能完全填写

**原因**: XLSX 缺少对应的列。

**解决**: 检查 XLSX 是否包含全部 Employee:: 列。当前 `Sample-Bulk-Recipient.xlsx` 已包含 133 个 Employee 列，覆盖全部 126 个可填写标签。

### SMS 发送失败

**原因**: 账户未开通 SMS 权限。

**解决**: 脚本自动降级为邮件发送。如需开通 SMS，联系 DocuSign 支持。

### 信封已创建但选项卡值为空 (DEV 环境)

**原因**: DocuSign Demo 账户限制。当从模板创建信封时，API 传入的选项卡值无法写入模板自带的签署人，仅模板默认值生效。

**现状**: 
- 信封创建和发送正常
- 员工收到邮件后可打开填写
- 105/116 个选项卡可在线编辑
- 11 个自动编号字段（家庭/受益人序号）为模板锁定

**替代方案**: 
- PRD 环境行为可能不同
- 使用 CDP 自动化 (`scripts/docusign_bulk_send_cdp.js`)
- 候选人自行填写个人信息（标准 DocuSign 流程）

### DocGen 字段值不显示

**原因**: DocuSign API 不支持设置 DocGen 字段值。

**解决**: 通过 Web UI add-genforms 页面手动填写。

---

## 8. 测试验证记录

| 日期 | 测试项 | 结果 |
|------|--------|------|
| 2026-06-13 | XLSX 列补全 (116→153 列) | ✅ 全部 126 标签覆盖 |
| 2026-06-13 | 预发送验证 | ✅ 必填字段检查通过 |
| 2026-06-13 | 信封创建+发送 (env: 373b256a) | ✅ 63/63 标签值写入 |
| 2026-06-13 | PDF 验证 (5 个文档) | ✅ 数据出现在正确文档 |
| 2026-06-13 | SMS 降级测试 | ✅ 自动降级为邮件 |
| 2026-06-13 | PRD 模拟测试 | ✅ 创建→验证→作废 |
| 2026-06-21 | DEV2 模板创建 (a984ec81) | ✅ 从 PRD 完整复制含 DocGen |
| 2026-06-21 | V4 模板批量测试 (2 行) | ✅ 信封创建成功 |
| 2026-06-21 | CDP 批量发送脚本 | ✅ scripts/docusign_bulk_send_cdp.js |
| 2026-06-21 | Web 管理控制台 | ✅ 6 页面全部 200 |
| 2026-06-21 | DEV2 模板 105/116 标签可编辑 | ✅ 员工可在线修改

---

## 9. 文件清单

| 文件 | 路径 | 说明 |
|------|------|------|
| 批量发送脚本 | `DEV/send_example_test.py` | 主发送脚本 |
| 认证模块 | `DEV/docusign_auth.py` | JWT 认证 |
| XLSX 模板 | `DEV/Sample-Bulk-Recipient.xlsx` | 153 列数据模板 |
| CSV 模板 | `DEV/example_test_batch.csv` | CSV 格式模板 |
| RSA 私钥 | `DEV/docusign_private_v2.pem` | JWT 签名密钥 |
| 环境配置 | `DEV/.env` | IK/UserID/BaseURL |
| PRD 模拟 | `PRD/simulate_test.py` | 模拟测试（永不发送） |

---

## 10. 工作日志

### 2026-08-14 — 数字前缀脚本校验 & 数据统一到 data 文件夹

**背景**：所有数字开头的脚本（nn 前缀）需可在网页端运行，且产出数据统一存放在 `data/` 文件夹。

**改动**：
1. **报表(Dashboard)恢复**：`webapp/templates/workbench.html` 补回 `pane-dashboard` 面板与左侧「📊 报表」入口（之前面板 div 被移除导致不显示）。
2. **文件夹可见性**：`webapp/app.py` 的 `discover_folders()` 现在把所有数字前缀文件夹都纳入（即使内部无 .py 脚本），例如 `34 templates` / `20 Probation`。
3. **脚本可运行**：
   - 在 `C:\Run\python`（嵌入式 Python 3.14）安装缺失依赖 `PyMuPDF`(fitz)，供 `34 templates/11_offer_bulk_send.py` 使用。
   - `docusign_auth.py` 现位于 `lib/`。`api_run_script` 与 `_run_scheduled_task` 启动子进程时把 `DEV_DIR` 与 `DEV_DIR/lib` 加入 `PYTHONPATH`，脚本才能 `import docusign_auth`。
4. **定时任务可选脚本**：`workbench.html` 的定时脚本下拉框原来只列根目录脚本（`!filename.includes('/')`），现改为列出**所有 nn 前缀脚本**（脚本名以数字开头），含数字前缀文件夹内的脚本。
5. **数据统一**：下列脚本的产出目录统一改为 `DEV/data/<模块文件夹>/`：
   - `34 templates/45_docusign_daily_usage.py` → `data/34 templates/`
   - `34 templates/82_download_template.py` → `data/34 templates/`
   - `32 DocuSign Data/40_docusign_bulk_export_pdf.py` → `data/32 DocuSign Data/`（原 `bulk/`）
   - `32 DocuSign Data/42_docusign_data_export.py` → `data/32 DocuSign Data/`
   - `32 DocuSign Data/46_daily_usage_analyze.py` → 输入改读 `data/34 templates/45_docusign_usage_dev.csv`，输出 `data/32 DocuSign Data/`
   - `20 Probation/10 my_send_probation_review_reminders.py` → `last_workbook.json` 存 `data/20 Probation/`
   - `10/11/81` 仅调用 DocuSign API、不写本地数据，无需改动。
6. **清理**：删除各目录 `__pycache__`（字节码缓存，可自动重建）。

**校验**：9 个数字前缀脚本全部通过 `py_compile` 与导入校验（含 lib 路径）；`DEV/data/{20 Probation, 32 DocuSign Data, 34 templates}` 已自动创建。

**已确认（2026-08-15 完成）**：`00 data/` 历史数据目录已迁移并移除。产出文件按模块归入 `DEV/data/`：
- `42_*` / `46_data_usage_report.html` → `data/32 DocuSign Data/`
- `45_*` → `data/34 templates/`
- `scheduled_tasks.json`、`batch_send.db` → `data/`（代码从该路径读取，原仅存于 `00 data/`）
- `access_token.json`、`dashboard_cache.db` 在 `data/` 中已有更新（更新的）副本，`00 data/` 中的为过期重复，已丢弃。
`webapp/app.py:357` 的过期注释与本文档示例同步更新。

### 2026-08-14（续）— 修复 cmd 启动失败

**现象**：`DEV start_webapp.cmd` 无法启动，报错 `ModuleNotFoundError: No module named 'batchsend'`。

**根因与修复**：
1. `webapp/batch_send.py` 把 `DEV/30 bulk` 加入 `sys.path` 再 `import batchsend`，但 `batchsend` 包实际位于 `DEV/bulk/batchsend`（`30 bulk/batchsend` 不存在）。已将 `_BULK_DIR` 改为 `DEV/bulk`。
2. **嵌入式 Python 忽略 PYTHONPATH**：`C:\Run\python\python314._pth` 存在时，`PYTHONPATH` 不生效。脚本经网页子进程运行时无法 `import docusign_auth`（`DEV/lib`）与 `webapp`（`DEV/webapp`）。已在 `python314._pth` 追加两行绝对路径：`C:\Run\wk2\DEV` 与 `C:\Run\wk2\DEV\lib`。webapp 启动脚本里注入 `PYTHONPATH` 的改动对嵌入式 Python 无效，但作为非嵌入式环境下的兜底保留。

**验证**：
- `run_workbench_dev.py` 正常启动，`GET /`、`/api/folders`、`/api/scripts`、`/api/reports/list` 均返回 200。
- 9 个 nn 前缀脚本 `--help` 均可运行（导入 `docusign_auth`/`webapp`/`tkinter` 等解析成功）。
- 数据目录 `DEV/data/{20 Probation, 32 DocuSign Data, 34 templates}` 已按统一约定创建。

### 2026-08-15 — 迁移并移除 `00 data/`，确认 6 个数据路径脚本已更新

**背景**：按 Agents.md「所有缓存的数据，都在 data 文件夹」的统一约定，`00 data/` 为遗留历史数据目录，需将其内容并入 `DEV/data/` 后删除。

**迁移映射（已执行）**：
- `00 data/42_*`（6 个）、`46_data_usage_report.html` → `DEV/data/32 DocuSign Data/`
- `00 data/45_*`（3 个） → `DEV/data/34 templates/`
- `00 data/scheduled_tasks.json`、`batch_send.db` → `DEV/data/`（代码仅从该路径读取：app.py:137、bulk/batchsend/history.py:18；迁移前这两个文件只存在于 `00 data/`）
- `00 data/access_token.json`、`dashboard_cache.db` → **丢弃**：`DEV/data/` 中已有更新（更新的）副本，且为代码真正读写位置，旧副本为过期重复，丢弃不丢数据
- 完成后 `rmdir 00 data/`，目录已移除

**6 个数据路径脚本确认已更新**（均通过 `py_compile`，路径改写已落地）：
- `32 DocuSign Data/42_docusign_data_export.py`：`DATA_ROOT = _SCRIPT_DIR.parent / "data"`
- `32 DocuSign Data/46_daily_usage_analyze.py`：输入读 `data/34 templates/...`、输出 `data/32 DocuSign Data/`
- `32 DocuSign Data/40_docusign_bulk_export_pdf.py`：`BULK_DIR = _SCRIPT_DIR.parent / "data" / _SCRIPT_DIR.name`
- `34 templates/45_docusign_daily_usage.py`：`DATA_DIR = DATA_ROOT / _SCRIPT_DIR.name`
- `34 templates/82_download_template.py`：`DEFAULT_OUT = SCRIPT_DIR.parent / "data" / SCRIPT_DIR.name`
- `20 Probation/10 my_send_probation_review_reminders.py`：`DATA_DIR = BASE_DIR.parent / "data" / BASE_DIR.name`

**清理**：
- `webapp/app.py:357` 过期注释（示例引用 `00 data`）已修正为 `34 templates`。
- 本文档示例（文件夹可见性）与「待确认」条目改为「2026-08-15 已完成」。
- 代码中已无任何 `00 data` 引用；webapp `GET /` 返回 200，迁移后的 `scheduled_tasks.json`/`batch_send.db` 落在代码期望路径。

**遗留待定**：`20 Probation/V1/my_send_probation_review_reminders.py` 仍把 `last_workbook.json` 写在脚本自身目录下，未走 `data/`，与统一约定不一致，待用户决定是否一并统一。
