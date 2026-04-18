# Smoke Test Checklist

## Baseline Scope

This checklist validates the current business behavior across `Sheet1/2/3/4` after each major change.

## Preconditions

- Python process starts with:
  - `python แทนคำไทย.py --watch-excel <target.xlsx>`
- Workbook contains sheets:
  - `Sheet1`, `Sheet2`, `Sheet3`, `Sheet4`
- Files exist:
  - `data/vocab.json`
  - `data/แทนคำ.json`

## Test Cases

1. `Sheet1` monitor flow
   - Put Chinese text in `Sheet1!A1`.
   - Expect output in `Sheet1!C1` with `TRANSLATION_PREFIX`.
   - Expect replacement uses `vocab.json` only.

2. `Sheet1` engine unavailable fallback behavior
   - Simulate unavailable `VocabEngine` (or invalid vocab load).
   - Expect `Sheet1!C1` keeps source text (no Thai-Thai replacement fallback).

3. `Sheet2` extract vocab flow
   - Put source block in `Sheet2!A1`.
   - Expect extracted rows written to `Sheet2!E:H` starting at row 2.

4. `Sheet2` Thai-to-Thai replacement flow
   - Put Thai text in `Sheet2!A1` containing known `แทนคำ.json` keys.
   - Expect replaced output at `Sheet2!C1`.

5. `Sheet3` auto pipeline from formulas
   - Link `Sheet3!A` from formulas (not manual typing).
   - Change upstream data.
   - Expect `Sheet3!C` updates automatically without pressing Enter.

6. `Sheet3` source reference
   - Ensure matching/validation references `Sheet1!A1`.
   - Verify color status in `Sheet3!C` follows match result.

7. `Sheet2!I` mirror behavior
   - Update `Sheet3!C` values and colors.
   - Expect `Sheet2!I` mirrors value + background color.
   - Expect stale rows in `Sheet2!I` are cleared when source shrinks.

8. `Sheet4` sync basic insert
   - Add new row with `chinese/thai`.
   - Save workbook.
   - Expect status `✅ บันทึกแล้ว` and `vocab.json` updated.

9. `Sheet4` canonical duplicate/conflict message clarity
   - Add simplified/traditional duplicate candidate.
   - Save workbook.
   - Expect status explicitly mentions matching traditional form.

10. `Sheet4` stale status cleanup
    - Reduce upstream data range.
    - Save workbook.
    - Expect old status cells in `Sheet4!C` are cleared.

## Pass Criteria

- All 10 cases pass.
- No unexpected event loop hangs.
- No uncaught exceptions in runtime logs.
