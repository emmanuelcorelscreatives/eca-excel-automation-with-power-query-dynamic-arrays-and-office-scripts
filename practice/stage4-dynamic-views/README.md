# Stage 4: native Excel dynamic-array learner files (lessons 24–25)

The saved lessons contain precise recipes but no actual workbook/input downloads. These files supply the exact source rows in named Excel tables, clear output sheets, formula text files, verification blanks and a worked solution. **These are native-target input workbooks, not Python-computed Excel results.** Formula anchors are deliberately empty: paste the supplied formulas into Excel's formula bar and let the native engine create the spill. This avoids pretending that a minimal OOXML writer has generated Excel's dynamic-array metadata. FormulaMap contains text copies (prefixed with a visible apostrophe); use the `.txt` files for pasting.

No account, install or network exercise is included. Use an already available local desktop Excel with FILTER, SORT, UNIQUE, LET, XLOOKUP and spill-reference support. If unavailable, inspect files/expected arithmetic but mark native observations **not verified**. Do not fall back to legacy implicit intersection or insert `@` operators. Use disposable copies; never use a production workbook.

## Lesson 24 — exception and performance views

1. Open [starter/MonthlyView_Input.xlsx](lesson24/starter/MonthlyView_Input.xlsx). It has `tblDeptMonth` on SummaryData and `tblExceptions` on ExceptionsData, matching the saved lesson's schemas. Periods are **text** (`M2026-10`), not Excel dates. These differ from the date-based examples in lessons20–22; do not mix them. Clean [summary CSV](lesson24/starter/summary.csv) and [exceptions CSV](lesson24/starter/exceptions.csv) are alternatives, not live workbook connections.
2. On ReportView, verify B2 is M2026-10. Paste the entire one-line formula from each file below into the indicated cell's formula bar. Do not include an apostrophe or code fence. English Excel syntax is supplied; a localized Excel may require translated function names/separators.

| Cell | Formula file | Role |
| --- | --- | --- |
| A6 | [ReportView-A6.txt](lesson24/formulas/ReportView-A6.txt) | Sorted exceptions |
| G6 | [ReportView-G6.txt](lesson24/formulas/ReportView-G6.txt) | Distinct sorted selected keys |
| H6 | [ReportView-H6.txt](lesson24/formulas/ReportView-H6.txt) | Actual lookup for G6# |
| I6 | [ReportView-I6.txt](lesson24/formulas/ReportView-I6.txt) | Target lookup for G6# |
| J6 | [ReportView-J6.txt](lesson24/formulas/ReportView-J6.txt) | Numeric differences |
| L2 | [ReportView-L2.txt](lesson24/formulas/ReportView-L2.txt) | **Additive duplicate-key guard**; not in the original recipe |

3. Keep A:C and G:J below row5 reserved for spills, outside tables. L2 should read OK. Baseline October: R103/D20/Missing owner; R108/D30/Invalid amount. Performance rows: D10 120/100/**20**, D20 85/90/**-5**, D30 40/50/**-10**. The exception record's amount is not encoded in this fixture; do not equate its issue label with a calculated rejection total.
4. Add **inside** tblDeptMonth `M2026-10,D40,70,65`; add **inside** tblExceptions `M2026-10,R111,D10,Missing owner`. Confirm the table ranges actually grow and formulas remain unchanged. Expected: 3 sorted exceptions R103/R108/R111; four performance rows D10/D20/D30/D40 with differences 20,-5,-10,5. Actual total 315, target305, difference10. Compare the [solution input workbook](lesson24/solution/MonthlyView_Input.xlsx), [summary CSV](lesson24/solution/summary.csv) and [exceptions CSV](lesson24/solution/exceptions.csv). The solution has the added inputs, not cached outputs; paste the **same** formulas to reproduce its view.
5. Select M2026-09: R088/D10/Missing owner and D10 95/100/-5. Select M2026-12: A6 `No exceptions`, G6 `No summary for period`, H6:J6 blank. Restore October.
6. In another scratch copy add a second selected D10 summary row with arbitrary numbers: L2 must show **Duplicate summary key**. HOLD even if H/I still show a plausible first match. The saved lookup recipe returns the first matching key and does not itself enforce uniqueness. Remove only your duplicate, not valid source records. This guard is supplemental; it does not certify all upstream data or refresh state. The lab starts from controlled workbook tables, not an unverified live Power Query refresh.

## Lesson 25 — growth and reversible spill failure

1. Open [starter/Challenge_Input.xlsx](lesson25/starter/Challenge_Input.xlsx). Stage contains the exact four source rows in `tblStage`; Period values are text `2026-10`, not the lesson24 `M2026-10` labels. [Clean initial CSV](lesson25/starter/stage.csv) is also supplied.
2. Paste [View-H5.txt](lesson25/formulas/View-H5.txt) into **View!H5**. Expected H5:K6: Sales/Exception/125 then Support/Exception/80 (each with period2026-10). Initial matching amount205; Operations300 is excluded by status, September Sales40 by period.
3. Enter `2026-10,Marketing,Exception,95` as an appended **table** row Stage!A6:D6. Expected H5:K7: Marketing95, Sales125, Support80; sum300. Do not type into a spill cell. Compare [solution input workbook](lesson25/solution/Challenge_Input.xlsx) and [solution CSV](lesson25/solution/stage.csv), which retain the growth row.
4. Preserve the H5 formula, clear **the anchor H5**, enter `BLOCK_TEST` in I7, then restore the **identical** H5 formula. Expected H5 `#SPILL!`: I7 lies within the intended three-row/four-column result. Do not try to type into I7 while it is still owned by a working spill. Inspect the intended border and error helper. Clear only the deliberate marker. The sorted result should return without formula changes, and I7 should now display **Support** as part of the restored spill, not remain empty. If the cell contains real information, move it safely instead of deleting it.
5. Complete Verification Observed/Decision/Evidence only after actual inspection. Keep the added row and saved failing evidence, not just the repaired screenshot. Do not label the input solution workbook a native PASS. Output ranges, current table membership and unchanged anchor formula are all required observations.

## Reproducibility and limits

[expected.json](expected.json) is the worked arithmetic and row-order key. Native recalculation, spill allocation, guard evaluation and error-display behavior were **not run**. No M or OfficeScript is required for these original formula objectives. The builder creates starter/solution inputs and paste-ready Excel formulas; Python is not a substitute calculation engine.

From the complete repo, Python standard library only:

```sh
python3 practice/stage4-dynamic-views/tools/build_lab.py
python3 practice/stage4-dynamic-views/tests/test_lab.py
```

The builder overwrites only generated files in this lab. Save learner edits elsewhere first. Offline checks inspect exact source/formula extraction, independent expected arithmetic, OOXML inputs and blank anchors, not Excel formula execution. Other stages and original resources remain unchanged.
