# Lesson 31 — Classification error invisible to amount reconciliation

This lab fills the lesson's missing runnable starter/solution gap: both source states have **2 records and 2050.00**, but only the corrected state satisfies the classification rule. The approved map is D20 → Capital; D10 → Operating. All names and amounts are synthetic. No account or external service is required.

## Downloads and setup

Use this folder as a complete download, keeping these paths:

- [Starter workbook](starter/Audit_Starter_2026-04.xlsx), [faulted April input](starter/2026-04.csv), [approved map](starter/approved-map.csv).
- [Solution workbook](solution/Audit_Solution_2026-04.xlsx), [corrected April input](solution/2026-04.csv), [unchanged approved map](solution/approved-map.csv).
- [Expected arithmetic](expected.json), [builder](tools/build_lab.py), [offline tests](tests/test_lab.py).

The workbooks contain **snapshots**, not live CSV connections. No embedded M, Office Script, macro or external relationship is supplied. Editing a CSV does not update a workbook. Do not put both input versions in an ingestion folder; do not mix this schema with the earlier January–March pack. Source `Period` is text `2026-04` and amounts are numeric. Preserve your starter before making changes.

## Exercise

1. Before opening the solution, inspect starter CSV and approved map. Compute accepted amount: 1250.00 + 800.00 = **2050.00**. Both records are loaded; no count or amount discrepancy can identify the wrong classification.
2. In a disposable starter workbook copy, inspect `AcceptedRows` and `ApprovedMap`. Recalculate locally in Excel if available. Read Audit B3/B6/B8/B9/B10/B12 and record your **actual** observations on Observation. Formula outputs are deliberately not pre-cached, so viewers that do not calculate Excel formulas may show blanks.
3. Expected starter results: count 2; amount 2050.00; mismatches **1** (R104: Operating vs expected Capital); key errors 0; fixture controls **FAIL**; overall **HOLD**. Save a failed copy and the original CSV. Do not change the lookup or remove R104 to force a pass.
4. Repair exactly one cell, `Accepted!D2`, from `Operating` to `Capital`. If practicing the separate connected lesson workflow, instead correct only that field in the scratch working CSV and refresh the existing loaded query outputs. A CSV edit alone does not refresh these supplied snapshots. Keep the failed input intact.
5. Expected repaired results: count 2; amount 2050.00; mismatch count **0**; key errors 0; fixture controls **PASS**. Compare against the separate solution workbook/CSV. Overall stays **HOLD** because Audit B11 is `NOT VERIFIED`; no other workbook controls, refresh or operator checks have been observed. Do not replace B11 with PASS just to obtain a green result. This local fixture is not a monthly close acceptance package.
6. On another disposable copy, duplicate D20 in ApprovedMap, or remove D20 entirely. Expected for R104: `KEY ERROR`, 1 unresolved/duplicate-key record and fixture FAIL, even if the duplicate has the same classification. Restore the map from the immutable CSV. Classification comparison uses Excel `EXACT`: lowercase or padded `Capital` is a mismatch. Key comparison in Excel COUNTIF/MATCH is case-insensitive; the fixtures deliberately use canonical uppercase keys, and the Python checks do not claim case-insensitive key equivalence.

Use the original lesson's evidence note to distinguish failed observation, corrective action and separately verified repair. Leave observed values empty until actually checked. The solution is an expected-data state, not evidence that native Excel was run.

## Offline checks

From the repository root, Python standard library only:

```sh
PYTHONDONTWRITEBYTECODE=1 python3 practice/lesson-31/tools/build_lab.py
python3 practice/lesson-31/tests/test_lab.py
python3 practice/tests/test_pack.py
node practice/tests/test_office_script.cjs
```

The builder overwrites only this lab's generated inputs, workbooks and expected JSON. Preserve learner copies elsewhere first. The three lesson-specific tests check arithmetic, the single-cell correction, key-failure expectations, actual OOXML input values, table ranges, relationship targets and exact formula text. They do **not** evaluate formulas or execute Excel, M or Office Scripts. Native Excel recalculation, query refresh, API compatibility and independent operator evidence remain unverified. No install, host change or account call is needed or performed.
