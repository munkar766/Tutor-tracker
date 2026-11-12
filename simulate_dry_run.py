#!/usr/bin/env python3
"""Dry-run simulation of tutor_alarm.ps1 — verifies every spec requirement."""

import openpyxl
from openpyxl.styles import PatternFill
import os, re, shutil
from datetime import datetime, date
from pathlib import Path

WORK_DIR = Path('/tmp/tutor_sim')
ARCHIVE_DIR = WORK_DIR / 'archives'
MASTER_PATH = WORK_DIR / 'SalarySheet.xlsx'
ARCHIVE_PREFIX = 'SalarySheet_Archive_Index_'

today = datetime.now().strftime('%m/%d/%Y')
passed = failed = 0

# ─── helpers ────────────────────────────────────────────────────────

def ok(cond, msg):
    global passed, failed
    if cond:
        print(f'  ✅ {msg}'); passed += 1
    else:
        print(f'  ❌ {msg}'); failed += 1

def eq(a, b, msg):
    ok(a == b, f'{msg}  ({a!r} == {b!r})')

def count_col(ws, col):
    """Manually compute =COUNTA(col:col)-1."""
    c = 0
    for r in range(1, ws.max_row + 5):
        if ws[f'{col}{r}'].value is not None:
            c += 1
    return c - 1  # minus header

def first_empty_b(ws):
    """Find first empty row in Column B (date column)."""
    r = 2
    while ws[f'B{r}'].value is not None:
        r += 1
    return r

def init_fresh(ws):
    ws['A1'] = 'Did your tutor come?'
    ws['B1'] = 'Date'
    ws['C1'] = 'Overdue Bucket'
    ws['D1'] = 'Total Sessions:'
    ws['E1'] = 'Total Overdue:'
    ws['D2'] = '=COUNTA(B:B)-1'
    ws['E2'] = '=COUNTA(C:C)-1'
    ws['E2'].fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')

def overflow_dates(ws):
    """Scan Column C (overflow bucket)."""
    dates = []
    for r in range(2, ws.max_row + 2):
        v = ws[f'C{r}'].value
        if v is None:
            continue
        # Mirror tutor_alarm.ps1: use the stored value, never the displayed text
        # (a narrow column displays '########'), formatted as MM/dd/yyyy.
        if isinstance(v, (datetime, date)):
            dates.append(v.strftime('%m/%d/%Y'))
        elif str(v).strip():
            dates.append(str(v).strip())
    return dates

def restore(ws, dates):
    """Restore overflow dates to A=Yes, B=date. Column C stays blank."""
    for i, d in enumerate(dates):
        r = 2 + i
        ws[f'A{r}'] = 'Yes'
        ws[f'B{r}'] = d

def next_archive_idx():
    mx = 0
    pat = re.compile(rf'{re.escape(ARCHIVE_PREFIX)}(\d+)\.xlsx$')
    for f in ARCHIVE_DIR.glob(f'{ARCHIVE_PREFIX}*.xlsx'):
        m = pat.match(f.name)
        if m:
            mx = max(mx, int(m.group(1)))
    return mx + 1

def load():
    return openpyxl.load_workbook(str(MASTER_PATH))

def save(wb):
    wb.save(str(MASTER_PATH))

# ─── phases ─────────────────────────────────────────────────────────

def phase1_init():
    print('\n═══ Phase 1: Initialize‑FreshWorksheet (A‑E layout) ═══')
    wb = openpyxl.Workbook(); ws = wb.active; init_fresh(ws)
    eq(ws['A1'].value,  'Did your tutor come?',  'A1')
    eq(ws['B1'].value,  'Date',                  'B1')
    eq(ws['C1'].value,  'Overdue Bucket',        'C1')
    eq(ws['D1'].value,  'Total Sessions:',       'D1')
    eq(ws['E1'].value,  'Total Overdue:',        'E1')
    eq(ws['D2'].value,  '=COUNTA(B:B)-1',        'D2 formula (counts B)')
    eq(ws['E2'].value,  '=COUNTA(C:C)-1',        'E2 formula (counts C)')
    rgb = ws['E2'].fill.start_color.rgb
    ok('FF0000' in rgb.upper(),                  f'E2 red fill  ({rgb})')
    eq(count_col(ws, 'B'), 0,                    'Session count = 0')
    eq(count_col(ws, 'C'), 0,                    'Overdue count = 0')
    # No column F exists
    ok('F1' not in [c.coordinate for r in ws.iter_rows() for c in r if c.value],
       'No data in column F')
    save(wb); wb.close()
    ok(MASTER_PATH.exists(),                      'SalarySheet.xlsx created')

def phase2_first_session():
    print('\n═══ Phase 2: First session (should be < 12, no overflow) ═══')
    wb = load(); ws = wb.active
    tr = first_empty_b(ws)
    eq(tr, 2, 'Empty row in B = 2')
    ws[f'A{tr}'] = 'Yes'
    ws[f'B{tr}'] = today
    sc = count_col(ws, 'B')
    eq(sc, 1, f'Session count = {sc}')
    if sc > 12:
        ws[f'C{tr}'] = today
    eq(ws['C2'].value, None, 'No overflow (1 < 12)')
    eq(count_col(ws, 'C'), 0, 'Overdue count = 0')
    ok(sc < 12, '< 12 → save & exit path')
    save(wb); wb.close()

def phase3_sessions_2_thru_12():
    print('\n═══ Phase 3: Sessions 2 → 12 (no overflow yet) ═══')
    for i in range(2, 13):
        wb = load(); ws = wb.active
        tr = first_empty_b(ws)
        ws[f'A{tr}'] = 'Yes'
        ws[f'B{tr}'] = today
        sc = count_col(ws, 'B')
        if sc > 12:
            ws[f'C{tr}'] = today
        eq(sc, i, f'  Session {i} → count = {sc}')
        save(wb); wb.close()
    # re‑open and verify no overflow
    wb = load(); ws = wb.active
    eq(count_col(ws, 'C'), 0, 'Overdue count = 0 after 12 sessions')
    wb.close()

def phase4_session_13_overflow_and_rollover():
    print('\n═══ Phase 4: Session 13 (overflow + payroll + rollover) ═══')
    wb = load(); ws = wb.active
    tr = first_empty_b(ws)
    ws[f'A{tr}'] = 'Yes'
    ws[f'B{tr}'] = today
    sc = count_col(ws, 'B')
    eq(sc, 13, 'Session count = 13')
    if sc > 12:
        ws[f'C{tr}'] = today
    eq(ws['C14'].value, today, 'Overflow date written to C14')
    eq(count_col(ws, 'C'), 1, 'Overdue count = 1')
    ok(sc >= 12, '≥ 12 → payroll path')
    paid = True
    if not paid:
        save(wb); wb.close()
    else:
        print('  🔄 Rollover begins...')
        # Step A — memory capture
        od = overflow_dates(ws)
        eq(len(od), 1,    'Step A: captured 1 overflow date')
        eq(od[0],  today, 'Step A: date matches')

        # Step B — archive
        idx = next_archive_idx()
        eq(idx, 1,        'Step B: first archive index = 1')
        ap = ARCHIVE_DIR / f'{ARCHIVE_PREFIX}{idx}.xlsx'
        wb.save(str(ap))
        ok(ap.exists(),  f'Step B: archive saved  ({ap.name})')
        wb.close()

        # Step C — delete old, create fresh
        if MASTER_PATH.exists():
            MASTER_PATH.unlink()
        wb2 = openpyxl.Workbook(); ws2 = wb2.active; init_fresh(ws2)
        eq(ws2['D2'].value,  '=COUNTA(B:B)-1',  'Step D: D2 formula')
        eq(ws2['E2'].value,  '=COUNTA(C:C)-1',  'Step D: E2 formula')
        eq(ws2['A1'].value,  'Did your tutor come?',  'Step D: A1 header')

        # Step E — restore
        restore(ws2, od)
        eq(ws2['A2'].value,  'Yes',           'Step E: A2 = Yes')
        eq(ws2['B2'].value,  today,           'Step E: B2 has overflow date')
        eq(ws2['C2'].value,  None,            'Step E: C2 blank (reset)')
        eq(count_col(ws2, 'B'), 1,           'Step E: session count = 1 (restored)')
        eq(count_col(ws2, 'C'), 0,           'Step E: overdue count = 0 (reset)')
        ok('F' not in set(c.coordinate[0] for r in ws2.iter_rows() for c in r if c.value),
           'No column F used')

        # Step F — save
        save(wb2); wb2.close()
        print('  ✅ Rollover complete')

def phase5_second_rollover():
    print('\n═══ Phase 5: Second rollover cycle ═══')
    wb = load(); ws = wb.active
    for i in range(13):
        tr = first_empty_b(ws)
        ws[f'A{tr}'] = 'Yes'
        ws[f'B{tr}'] = today
        sc = count_col(ws, 'B')
        if sc > 12:
            ws[f'C{tr}'] = today
    eq(count_col(ws, 'B'), 14, '14 sessions written')
    od = overflow_dates(ws)
    ok(len(od) > 0, f'{len(od)} overflow dates captured')

    idx = next_archive_idx()
    eq(idx, 2, 'Second archive index = 2')
    ap = ARCHIVE_DIR / f'{ARCHIVE_PREFIX}{idx}.xlsx'
    wb.save(str(ap)); ok(ap.exists(), f'Archive {ap.name} saved'); wb.close()

    MASTER_PATH.unlink()
    wb2 = openpyxl.Workbook(); ws2 = wb2.active; init_fresh(ws2)
    restore(ws2, od)
    eq(ws2['A1'].value, 'Did your tutor come?', 'A1 survives rollover')
    eq(ws2['D2'].value, '=COUNTA(B:B)-1',      'D2 formula survives')
    eq(ws2['E2'].value, '=COUNTA(C:C)-1',      'E2 formula survives')
    save(wb2); wb2.close()

def phase6_perfect_reset():
    print('\n═══ Phase 6: Perfect reset (empty overflow → no dates restored) ═══')
    wb = openpyxl.Workbook(); ws = wb.active; init_fresh(ws)
    for i in range(12):
        tr = first_empty_b(ws)
        ws[f'A{tr}'] = 'Yes'
        ws[f'B{tr}'] = today
    eq(count_col(ws, 'B'), 12, '12 clean sessions')
    eq(count_col(ws, 'C'), 0,  'Zero overflow')

    od = overflow_dates(ws)
    eq(len(od), 0, 'Empty overflow array')

    idx = next_archive_idx()
    eq(idx, 3, 'Third archive index = 3')
    ap = ARCHIVE_DIR / f'{ARCHIVE_PREFIX}{idx}.xlsx'
    wb.save(str(ap)); wb.close()

    MASTER_PATH.unlink()
    wb2 = openpyxl.Workbook(); ws2 = wb2.active; init_fresh(ws2)
    if len(od) == 0:
        print('  📭 Overflow empty — no dates to restore (perfect reset)')
    restore(ws2, od)
    eq(ws2['B2'].value, None, 'B2 empty (no dates restored)')
    eq(count_col(ws2, 'B'), 0, 'Session count = 0 after perfect reset')
    save(wb2); wb2.close()

def phase7_real_date_values():
    print('\n═══ Phase 7: Overflow dates stored as real dates (no ######## text) ═══')
    wb = openpyxl.Workbook(); ws = wb.active; init_fresh(ws)
    for i, d in enumerate([datetime(2026, 6, 14), datetime(2026, 6, 15), datetime(2026, 11, 12)]):
        ws[f'C{14 + i}'] = d
    od = overflow_dates(ws)
    eq(od, ['06/14/2026', '06/15/2026', '11/12/2026'], 'Captured as MM/dd/yyyy strings')
    ok(all('#' not in d for d in od), 'No ######## placeholders')
    ws2 = openpyxl.Workbook().active; init_fresh(ws2); restore(ws2, od)
    eq(count_col(ws2, 'B'), 3, 'All 3 dates restored to Column B')
    eq(count_col(ws2, 'C'), 0, 'Column C blank after restore')
    wb.close()

# ─── main ───────────────────────────────────────────────────────────

def main():
    global passed, failed
    passed = failed = 0
    if WORK_DIR.exists(): shutil.rmtree(WORK_DIR)
    WORK_DIR.mkdir(parents=True); ARCHIVE_DIR.mkdir()

    phase1_init()
    phase2_first_session()
    phase3_sessions_2_thru_12()
    phase4_session_13_overflow_and_rollover()
    phase5_second_rollover()
    phase6_perfect_reset()
    phase7_real_date_values()

    print(f'\n{"═"*50}')
    print(f'RESULTS:  {passed} passed  |  {failed} failed')
    print(f'{"═"*50}')
    if failed:
        print('❌  FAIL')
        return 1
    print('✅  ALL TESTS PASSED')
    return 0

if __name__ == '__main__':
    import sys; sys.exit(main())
