# Tutor Tracker

A small PowerShell script for Windows that logs tutor sessions in an Excel sheet and handles the payment cycle for you. You run it when a session happens, answer a pop-up, and it keeps count. After 12 sessions it asks whether the tutor has been paid and, if so, archives the sheet and starts a new one.

It runs only when you launch it, so nothing sits in the background using memory.

## What it does

1. Shows a small yellow pop-up in the bottom-right corner: "Did your tutor come today?"
2. If you click No, it exits and changes nothing.
3. If you click Yes, it opens `SalarySheet.xlsx` in a hidden Excel window and adds today's date on the first empty row.
4. Once the sheet holds 12 or more sessions, it asks "Did you pay the tutor?"
5. If you click Yes, it archives the sheet as `SalarySheet_Archive_Index_N.xlsx` and starts a fresh `SalarySheet.xlsx`.

If `SalarySheet.xlsx` does not exist yet, the script creates it.

## Requirements

- Windows with PowerShell 5.1 or newer
- Microsoft Excel installed (the script drives it through COM)
- Python 3 with `openpyxl`, only if you want to run the simulation

## Usage

Run the script from the project folder:

```powershell
powershell -STA -File .\tutor_alarm.ps1
```

The script relaunches itself in STA mode if needed, because the pop-up window requires it. You can also put a shortcut or scheduled task on it and have it fire at the time your tutor usually arrives.

The script finds its files relative to its own location, so `SalarySheet.xlsx` and the archives live in the same folder as `tutor_alarm.ps1`.

## The spreadsheet

| Cell or column | Contents |
| --- | --- |
| A | "Yes" for each session that happened |
| B | Date of each session (`MM/dd/yyyy`), stacked in order |
| C | Overdue bucket: dates of sessions after the 12th one |
| D1, D2 | "Total Sessions:" and `=COUNTA(B:B)-1` |
| E1, E2 | "Total Overdue:" and `=COUNTA(C:C)-1`, with a red background |

The counts live in fixed cells (D2 and E2) so rows never shift around.

## How the payment cycle works

The full specification is in [PROMPT.md](PROMPT.md). The short version:

**Logging.** After writing today's date to column B, the script reads D2, the session total. If it is above 12, the same date is also copied to column C. That means sessions 13 and later pile up in the overdue bucket while the tutor is still unpaid.

**Below 12 sessions.** The script saves and exits.

**12 or more sessions.** It asks whether the tutor has been paid.

- No: the script saves and exits. The red overdue count in E2 stays, and the next run asks again.
- Yes: it runs the rollover below.

**Rollover.** The order matters, because the overdue dates must survive the reset.

1. Copy every date in column C into memory.
2. Find the highest existing `SalarySheet_Archive_Index_N.xlsx` and save the current sheet as the next number. With no archives, the first one is index 1; with indexes 1 and 2, the next is 3.
3. Delete the old `SalarySheet.xlsx` and build a new one with the headers, the D2 and E2 formulas, and the red E2 cell.
4. If the saved list is empty, you were at exactly 12 sessions. The new sheet stays blank.
5. Otherwise the saved dates are written into column B of the new sheet, starting at row 2, each marked "Yes" in column A. Column C is left empty, so they count as the first sessions of the next cycle and the overdue count resets to zero.

For example, if you reach 15 sessions before paying, the 3 overdue dates become sessions 1 to 3 of the next cycle.

At the end the script releases every Excel COM object and runs garbage collection, so no stray `EXCEL.EXE` process is left running.

## Files

| File | Purpose |
| --- | --- |
| `tutor_alarm.ps1` | The main script |
| `PROMPT.md` | The specification the script was built from |
| `SalarySheet.xlsx` | The live sheet for the current cycle |
| `check_state.ps1` | Prints columns A, B, C and the D2 and E2 values from the sheet, for checking the current state. It opens the path `C:\projects\Tutor-Tracker\SalarySheet.xlsx`, so edit that line if your folder is elsewhere |
| `simulate_dry_run.py` | Re-creates the logic in Python with `openpyxl` and runs it through a full lifecycle: first session, sessions 2 to 12, overflow and rollover, a second rollover, a perfect 12-session reset, and real date values. It works in a temporary folder and never touches your real sheet |
| `AGENTS.md`, `opencode.json`, `.opencode/agents/auditor.md` | Configuration for the OpenCode coding assistant used to build and audit the script |

## Testing

To check the rollover logic without Excel or your real data:

```powershell
python simulate_dry_run.py
```

It prints a pass or fail line for each check and a summary at the end. It works in `/tmp/tutor_sim`, which Windows resolves to `\tmp\tutor_sim` on the current drive. The script deletes and recreates that folder on every run.

## Notes

- If the pop-up cannot open, the script falls back to a text prompt in the console.
- Errors are shown in a message box and as a warning in the console.
