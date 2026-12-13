# Monthly reporting: offline practice pack

Start with [Monthly_Report_TEST.xlsx](workbooks/Monthly_Report_TEST.xlsx). It is a synthetic, disconnected workbook with January–March data, named tables, and audit formulas. It is **not** an accepted report, and it does not embed queries, scripts, or external connections. Download the whole pack for the linked files. Keep an untouched copy and do all work in a disposable copy.

## 1. Reconcile the baseline (lessons 12, 18, 27)

On **FileEvidence**, compare each filename with [data/baseline](data/baseline/). On **Audit**, compare B2:B8 after Excel recalculates with the expected column. A zero difference only shows agreement between those particular checks; it does not authorize release.

| Month | Source rows | Accepted | Rejected | Accepted amount |
| --- | ---: | ---: | ---: | ---: |
| January | 2 | 2 | 0 | 125.50 |
| February | 2 | 1 | 1 | 40.00 |
| March | 2 | 2 | 0 | 65.00 |
| Total | 6 | 5 | 1 | 230.50 |

F002 is the second data record (`SourceRow` 3, counting the header as 1); `RawAmount` is `invalid`. Do not invent a source amount or treat it as zero. `SourceRow` numbers logical CSV records, not physical lines when quoted values contain newlines. The [department-month solution](expected/summary-baseline.csv) sums to 5 records and 230.50. These are expected checks, not observed Excel calculations.

### Install the supplied M queries locally (optional Excel exercise)

1. In desktop Excel with Power Query and a local folder connector, create a Text parameter named `pSourceFolder` set to an **absolute** path to a scratch folder containing copies of only the three baseline CSVs. Never point it at the pack root, shared drive, or production folder. The query reads immediate children named `monthly_*.csv` and requires exact ordered headers. A header-only file is not represented in row-derived `qFileEvidence`; compare the input file inventory separately and hold on unexpected empty/missing files.
2. Create blank queries named exactly as below and paste the entire corresponding file into each Advanced Editor. Use **Only Create Connection** for `qIngestion`. Leave `tblDepartments` intact. It is the only workbook table read by M.
3. For this exercise, load each output as a table to its own new sheet. Keep the snapshot tables until you inspect the loaded outputs; then, in the disposable copy only, remove the old **tables** and rename the new tables to the names below. Excel can rewrite structured references when tables are deleted/renamed: re-enter the original B2:B8 formulas from the untouched snapshot **as text of the formulas**, not by copying linked cells from another workbook. Check that every reference points to a local table. Subsequent refreshes use those same tables and formulas. Do not paste over query-owned data; change only the input folder/files and lookup table.

| Query | Load as |
| --- | --- |
| [qIngestion](power-query/qIngestion.pq) | Connection only |
| [qAccepted](power-query/qAccepted.pq) | `tblAccepted` |
| [qRejected](power-query/qRejected.pq) | `tblRejected` |
| [qFileEvidence](power-query/qFileEvidence.pq) | `tblFileEvidence` |
| [qDeptMonthly](power-query/qDeptMonthly.pq) | `tblDeptMonthly` |

Refresh the **loaded outputs**, not just the editor previews, and inspect every query status. Even when the arithmetic balances, don't use a stale `tblDeptMonthly` after a failed refresh. `qDeptMonthly` blocks duplicate/blank lookup keys, blank names, and unmatched accepted rows before grouping; resolve them upstream, never by silently dropping rows. For the baseline this pack records a **HOLD** because F002 is unresolved. A successful script preview in a test copy would not change that decision.

## 2. Add April without rewriting formulas (lessons 24, 44)

Add [the clean April CSV](data/fresh-period/monthly_2026-04.csv) to the scratch source drop; keep all three baseline files unchanged. Before refresh, predict April counts and amounts. In a clear worksheet area outside any table, enter `2026-04` as **text** in B2, then enter this formula in A5 (English Excel syntax):

```excel
=FILTER(tblDeptMonthly[[Department]:[Amount]],tblDeptMonthly[Period]=B2,"No accepted groups")
```

Expected April spill: Operations / 1 / 50.00 and Sales / 2 / 95.00; combined 3 and 145.00. File evidence across all months becomes 9 source / 8 accepted / 1 rejected, accepted 375.50. The snapshot's benchmark column is for January–March only; compare April against these figures. Test a nonexistent month (message, not a numeric zero), then block one cell of the April spill (expect `#SPILL!`; remove the blocker). The historical F002 remains visible; this exercise does not waive it.

## 3. Test report preparation without an account (lessons 34–37)

The [script source](office-scripts/PrepareMonthlyReport.ts) consumes `tblDeptMonthly` by **header name**, not by sheet position. It does not refresh or approve anything. Run the Node test below to check first write, same-input rerun, shrinking output, and validation-before-write using a local fake workbook. Do not copy the script into a live tenant for this pack. If a separately authorized operator later runs it in Excel, use only a dedicated disposable `Report_*` sheet (e.g. `Report_2026_04`). The script replaces that sheet's used contents, and its marker is a guard against accidental overwrites, not an ownership or permissions check. Keep personal data outside it. Inspect the result before treating it as an output; an Excel API error during writes is not an atomic rollback.

## 4. Controlled failure and handover (lessons 42, 45, 48–49)

Keep the baseline folder and snapshot unchanged. In a **separate** candidate copy and scratch source folder use only [the challenge April file](data/challenge/monthly_2026-04.csv), not the clean April file. First use the normal lookup: C001 (D99) is accepted by ingestion but blocks summary as unmatched; C002 has an invalid date and a preserved numeric raw amount of 50.00; C003 has an invalid amount and cannot be totaled. Expected count equation: 3 = 1 + 2; accepted amount 100.00. Then substitute the rows from [the duplicate lookup](data/challenge/departments-duplicate.csv) into `tblDepartments`; D20 occurs twice, independently blocking summary. **HOLD** both runs, skip report preparation, preserve rejected rows and the failed copy. Reopen the untouched baseline as a recovery rehearsal and compare its counts/amounts with the saved benchmark. Recovery of the practice copy is not sign-off. Record actual observations in the existing lesson 48/49 evidence forms; leave unperformed checks blank.

## Separate lesson inputs

The clean, directly usable CSVs in `data/lesson-05`, `lesson-09`, `lesson-13`, and `lesson-42` are extracted from the existing lesson resources; do not mix these different schemas into the baseline drop. Lesson 05 has 7 rows totaling 670.75. Lesson 09 uses day-month-year and decimal comma, retains leading-zero IDs and contains a quoted multiline field. Lesson 13 has 5 source rows totaling 450, including the invalid-date row with amount 50. Lesson 42 intentionally carries an invalid date and a numeric source amount of 78. Keep each layout intact.

## Rebuild and check offline

From repo root (Python 3.10+ and Node 24; no installs or account calls):

```sh
python3 practice/tools/build_pack.py
python3 practice/tests/test_pack.py
node practice/tests/test_office_script.cjs
```

The builder rewrites generated CSVs, lesson 12 M copies, the expected benchmark, and the snapshot. Never run it over learner edits you wish to keep. The tests independently compute expected arithmetic, inspect workbook XML, and execute the Office Script against an in-memory fake. They do **not** execute M, calculate Excel formulas, verify Excel API compatibility, test refresh/recovery in Excel, or prove independent operator readiness.

## Lesson-specific continuation

[Lesson 31 starter and solution](lesson-31/README.md) isolates a classification fault that preserves both record count and amount; includes disconnected workbooks and clean CSVs.

[Stage 3 reference-query and key-integrity lab (lessons 16–19)](stage3-key-integrity/README.md) uses the exact lesson 19 data to show a 250.00 overstatement, diagnose unmatched and duplicate lookup keys, and reconcile the corrected summary.

[Stage 4 native Excel learner files (lessons 24–25)](stage4-dynamic-views/README.md) supply named-table starter/solution inputs, exact formula text and separate growth/spill checks, without claiming native execution.
