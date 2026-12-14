#### 

Probation Send Pipeline · Operations Manual

---

1. Objective

Chain all **Probation Review**-related sending tasks into a single pipeline:

1. **Reminder Emails** — Send probation milestone reminders to managers *(Initial / Reminder / Escalation / Overdue)*.
2. **Convert to DocuSign File** — Convert employees with "Assessment Form Received" status in the Tracking template into a DocuSign bulk-send file.
3. **Trigger Bulk Send + Write-back Status** — Initiate DocuSign bulk send via DEV Workbench and write "Sent" status back to Tracking.
4. **Check Signing Status + Write-back Confirmation** — After signing is complete, write `Confirmation Letter Issued = Yes` back to Tracking.

---

2. Script Inventory *(All located under `DEV\20Probation\`)*

| Script                                     | Purpose                                                                                   | Key Parameters                               |
| ------------------------------------------ | ----------------------------------------------------------------------------------------- | -------------------------------------------- |
| `20 my_send_probation_review_reminders.py` | Sends probation reminder emails to managers and records feedback status upon confirmation | `--workbook <xlsx>` `--dry-run` `--headless` |
| `22 probation_to_bulk.py`                  | Filters entries requiring sending and converts them into the import template              | `--mode convert`                             |
| `23 (Shared Utility)`                      | Invokes bulk send to dispatch the Probation Letter                                        | *(see script for params)*                    |
| `24 probation_confirmation.py`             | Post-send update — writes back signing confirmation results                               | `--job-id N` `--workbook <xlsx>`             |
| `25 probation_esign_send.py`               | Orchestrates Scripts 22, 23, and 24 — handles full file conversion and send workflow      | `--mode send`                                |

> 📁 **Workbook Memory:** All four scripts share `DEV\data\20Probation\last_workbook.json` to remember the last opened Tracking template.

---

3. One-Click Send *(Recommended Workflow)*

#### 3.1 First-Time Setup: Configure Template *(One-Time Only)*

The DocuSign template acts like a "bulk send sender profile" — select and save it once:

BASH📋 Copy

```bash
python "25 probation_esign_send.py" --mode configure
```

**What it does:**

- Automatically pulls the template list from DEV Workbench
- Selects the template whose name contains `MY_Probation_Plant`
- Writes the configuration to `DEV\20Probation\probation_send_config.json` *(includes `template_id` / `template_name` / `webapp_url`)*

**Optional — Explicit Template Specification:**

BASH📋 Copy

```bash
--mode configure --template-id <id>
```

> ✅ Once configured, **no template input is required for subsequent sends**
