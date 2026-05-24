# OpenCode Specification: Static KPI Dashboard Tutor Accountant (Sequential Archiving)

## 📋 Project Goal
Build a lightweight, state-driven session logger inside a native Windows environment using PowerShell. The script executes manually with zero idle background RAM overhead. It records dates simultaneously into a chronological timeline and an overflow bucket while updating fixed, dedicated KPI tracking cells in Columns E and F. It triggers a payroll clearance check and executes a state-preserving rollover loop with an automatic sequential archiver upon milestone approval.

## ⚙️ Target Environment & File Paths
- **Project Root:** `C:\tutor-tracker\`
- **Target Script Output:** `C:\tutor-tracker\tutor_alarm.ps1`
- **Master Excel File:** `C:\tutor-tracker\SalarySheet.xlsx`

---

## 📊 Spreadsheet Design & Static KPI Mapping
The layout relies on static tracking columns to avoid dynamic row shifts:
- **Column A:** `Tutor coming?`
- **Column B:** `Did he come?`
- **Column C:** `Date` (Master chronological timeline — stacks indefinitely)
- **Column D:** `Overdue Bucket` (Only captures dates that occur AFTER the 12th session milestone)
- **Cell E1:** Label text `"Total Sessions:"`
- **Cell E2:** Static Excel formula counting all dates in Column C (`=COUNTA(C:C)-1`)
- **Cell F1:** Label text `"Total Overdue:"`
- **Cell F2:** Static Excel formula counting all overflow entries in Column D (`=COUNTA(D:D)-1`). This cell must be styled with a bright red background.

---

## 🔄 Core Automation & State Handover Logic

1. **Verification Prompt:**
   - Launch a native Windows GUI box using `PresentationFramework`.
   - Prompt: `"Did your tutor come today?"` [Yes] / [No].
   - If **No**: Exit immediately.

2. **Data Logging Engine:**
   - If **Yes**: Open `SalarySheet.xlsx` natively via the COM object layer (`Excel.Application`) in hidden background mode.
   - Scan down **Column C** to find the first completely empty row at the bottom of the sheet.
   - Write the following entries:
     - **Column A:** `"Yes"`
     - **Column B:** `"Yes"`
     - **Column C:** Current Date (`MM/dd/yyyy`)
   - **Milestone Evaluation:** Read the current numeric value inside the calculated static cell **E2**.
     - If the session count is **greater than 12**: Also copy the current date string into **Column D** of that same row.

3. **Payroll Clearance & The State-Preserving Rollover Loop:**
   - Check the value of static cell **E2**. If **E2 >= 12**:
     - Prompt the user with a GUI Box: `"12 or more sessions reached! Has the tutor been paid for this cycle?"` [Yes] / [No].
     - **If NO (Defer State):** Save the workbook modifications, keep the red overdue indicators on Cell F2 intact, close Excel safely, and exit.
     - **If YES (Execution of Rollover Cycle):**
       
       #### 🛑 CRITICAL HANDOVER SEQUENCE:
       - **Step A (Memory Capture):** Before modifying any files, scan **Column D** starting from Row 2 down to the last used row. Extract all existing date strings from Column D and store them inside an in-memory PowerShell array variable (e.g., `$OverflowDates`).
       - **Step B (Hard Archive with Indexing):** - Search the `C:\tutor-tracker\` folder for any files matching the pattern `SalarySheet_Archive_Index_*.xlsx`.
         - Parse the integers at the end of those filenames to determine the highest existing index. 
         - If no archives exist, set `NextIndex = 1`. If archives exist (e.g., index 1 and index 2 are present), set `NextIndex = 3`.
         - Save and close the active file, archiving it exactly as `C:\tutor-tracker\SalarySheet_Archive_Index_[NextIndex].xlsx`.
       - **Step C (Fresh Re-initialization):** Overwrite or clear the active file path to create a brand-new, clean template named exactly `SalarySheet.xlsx`.
       - **Step D (Header & Formula Seed):** Write the original standard headers to Row 1 (`Tutor coming?`, `Did he come?`, `Date`, `Overdue Bucket`, `Total Sessions:`, `Total Overdue:`). Apply `=COUNTA(C:C)-1` to **E2**, apply `=COUNTA(D:D)-1` to **F2**, and color **F2** bright red.
       - **Step E (The Loop Reset):** Evaluate the count of elements inside the `$OverflowDates` array variable.
         - *If the array is empty:* Save the file and exit cleanly. This marks a perfect 12-session reset.
         - *If the array contains dates:* Run a `foreach` loop over the array. Paste those exact dates back into **Column C** of the brand-new file starting at Row 2. Populate Columns A and B for those rows with `"Yes"`. Leave Column D completely blank for these rows on the new sheet to reset the tracking deficit.
       - **Step F (Final Commit):** Save the new workbook modifications and close the Excel background application cleanly.

   - If the value of cell **E2** is less than 12:
     - Save workbook modifications and close Excel safely.

---

## 🛠️ Instructions for OpenCode Compiler
Generate the complete, robust PowerShell script implementing this exact state handover structure. Ensure proper COM garbage collection (`[System.Runtime.InteropServices.Marshal]::ReleaseComObject`) is executed on all Excel application objects at script termination to prevent orphaned background processes.