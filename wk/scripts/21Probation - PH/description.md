# PH Probation Review Reminders — User Guide

> Applies to the DEV environment. All DEV validation sends go to user@example.com (see Agents.md). PRD is read-only.

---

## 1. What This Tool Does

Automatically sends **probation evaluation reminder emails** to managers, split into two groups:

- **Middle reminders** — mid-term evaluation (at the 3-month mark)
- **Final reminders** — final evaluation (at the 5-month mark)

Evaluation dates are **auto-calculated from the Hire Date** (+3 months / +5 months) — HR does not need to enter them manually.

## 2. When Reminders Are Sent

Each group sends two reminders before the evaluation due date, plus an overdue follow-up:

| Stage               | Trigger                                               |
| ------------------- | ----------------------------------------------------- |
| First Reminder      | 14–21 days before the evaluation date                 |
| Escalation Reminder | 1–7 days before the evaluation date                   |
| Overdue             | evaluation date has passed and no evaluation received |

Employee flow: **complete the Middle evaluation → record the result → then Final reminders start**.
Once a result is recorded for a group, that group's reminders stop (Middle stops when Middle Result has any value; Final stops when Final Result has any value).

**Stage handoff (never goes back):** as soon as the Final stage becomes actionable (the 5-Months date is within a reminder window or already overdue), only the Final email fires — the earlier Middle stage (including Middle Overdue) is not sent. So when BOTH the 3-month and 5-month evaluations are overdue, only the **Final Overdue** email is sent.

## 3. Expected Feedback Date

The **Expected Feedback Date** column in every email table is the date by which the manager should return the feedback — earlier than the evaluation date so HR has time to process it:

- **3-month (Middle) reminders**: Middle date **minus 7 days**
- **5-month (Final) reminders**: 5-Months date **minus 14 days**

## 4. Email Subjects

| Type              | Subject (maintained in the DL sheet)                             |
| ----------------- | ---------------------------------------------------------------- |
| Middle First      | [3rd Month] Performance Evaluation Reminder                      |
| Middle Escalation | [3rd Month] Escalation Performance Evaluation - 1 Week Remaining |
| Middle Overdue    | [3rd Month] Overdue Performance Evaluation                       |
| Final First       | [5th Month] Performance Evaluation Reminder                      |
| Final Escalation  | [5th Month] Escalation Performance Evaluation - 1 Week Remaining |
| Final Overdue     | [5th Month] Overdue Performance Evaluation                       |
| Final result Fail | [5th Month] Probation Evaluation Result - FAIL - Action Required |

Email body includes employee basic info — **Cost Center Name** and **GJF Title Job Title** — and the expected feedback date (Expected Feedback Date). Final reminders also show the Middle evaluation result, with **Fail highlighted in red bold**.

**Mail merge**: one email per manager, listing that manager's employees in a table (rows merged from the Tracking sheet). Every Middle/Final reminder email **attaches the assessment form** (`TEPH-HRM-F14- Rev.01-  EMPLOYEE CONFIRMATION ASSESSMENT FORM.xlsx`, located next to the workbook). The Final Fail notification carries no form.

## 5. Evaluation Result Handling

| Result            | Action                                                                                   |
| ----------------- | ---------------------------------------------------------------------------------------- |
| Middle = **Pass** | proceed to Final reminders                                                               |
| Middle = **Fail** | no separate email; **highlighted red** in the Final reminder                             |
| Final = **Pass**  | process complete                                                                         |
| Final = **Fail**  | extra **Final Fail notification** (Termination Process Required) to the manager, CC HRBP |

## 6. Notes

- **Dry-run before sending**: always use `--dry-run` (or `--outlook-mode draft`) to review drafts first.
- Email subjects/bodies are maintained in the `DL` sheet — edit the template, no code change needed.
- Probation period is 6 months; Middle evaluation is normally due at 3 months, Final evaluation at 5 months.
- If a run misses a stage window (e.g. the script was not run for a week), that stage is **not sent late** — the miss is reported as a "Skipped stage window" notice in the output.
