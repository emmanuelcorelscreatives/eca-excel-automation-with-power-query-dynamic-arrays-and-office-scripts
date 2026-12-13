# Stage 3 lab: lookups, reference queries, and refresh dependencies

This is an additive lab for lessons 16–19, using the **exact five accepted records and two lookup states from lesson 19**. It starts at the accepted-data boundary so you can isolate failures in joins rather than rerun ingestion. Lesson 18’s August/September guided example is a different fixture and remains unchanged. The [starter workbook](starter/Stage3_Starter.xlsx) and [solution workbook](solution/Stage3_Solution.xlsx) are disconnected snapshots with named input tables and clearly labeled expected outputs, not refreshed models. Keep an untouched starter and work in a separate copy.

## Exercise 1 — Prove that a left outer join can inflate totals

Open the starter or inspect its [accepted CSV](starter/accepted.csv) and [seeded lookup CSV](starter/department-map.csv). Before reading the solution, answer:

1. What is the input grain? Which key is **supposed** to be unique, and in which table? Can two accepted records legitimately share that key?
2. For a left outer merge, list the `RecordID` values that expand to two rows and the record whose Department is null. Would an inner join make the resulting total safe?
3. Declare the output grain before grouping. Why is a Month/Department total insufficient evidence that the lookup is sound?

Use `Joined Diagnostic`, `Unmatched`, `Duplicate Keys`, and `Summary Diagnostic` in the starter as inspectable expected rows. All amounts are numeric, `Month` is text `2026-10`, and a blank Department in a diagnostic CSV or snapshot means a null match, not a department name.

## Exercise 2 — Create and document reference queries (optional native Excel)

Use an already available desktop Excel edition with Power Query, in an isolated disposable local copy. No install or account is part of this lab. Create blank queries in the order below; paste the corresponding `.pq` into each Advanced Editor. Use **Only Create Connection** for shared query inputs. Do not duplicate source-selection logic. The only source tables are `AcceptedRows` and `DepartmentMap`; do not load any query back over those tables or over the disconnected snapshots. Load the diagnostic and validated results to **new** sheets, at distinct locations. For the deliberately failing starter, inspect `qValidatedSummary` in the editor and defer loading it until after correcting the lookup if the UI will not load an erroring query.

| Query / source | Direct inputs | Expected use |
| --- | --- | --- |
| [qAccepted](power-query/qAccepted.pq) | Excel table `AcceptedRows` | Connection only; typed accepted records |
| [qDepartmentMap](power-query/qDepartmentMap.pq) | Excel table `DepartmentMap` | Connection only; typed lookup; no silent dedupe |
| [qDuplicateKeys](power-query/qDuplicateKeys.pq) | `qDepartmentMap` | Audit output: keys with more than one row |
| [qUnmatchedKeys](power-query/qUnmatchedKeys.pq) | `qAccepted`, `qDepartmentMap` | Audit output: left anti accepted records |
| [qJoinedDiagnostic](power-query/qJoinedDiagnostic.pq) | `qAccepted`, `qDepartmentMap` | Diagnostic detail: left outer then expand |
| [qSummaryDiagnostic](power-query/qSummaryDiagnostic.pq) | `qJoinedDiagnostic` | Diagnostic Month/Department groups; not for release |
| [qValidatedSummary](power-query/qValidatedSummary.pq) | `qDuplicateKeys`, `qUnmatchedKeys`, `qSummaryDiagnostic` | Blocks on either key exception; reuses the same grouping, no duplicate logic |

Document these direct edges and the assumptions: stable canonical uppercase keys (no normalization makes changes silently), exact source column names, text period, numeric amounts, nonblank required values, a unique approved lookup key, and source changes made only in the input tables. Currency type is used for amounts in this specific fixture. This is not a general file-admission or duplicate-transaction validator. An editor preview is not proof that worksheet loads refreshed. Inspect **Queries & Connections** and loaded tables after refresh; stop on any error or stale output, even if a previous summary remains visible. Connection dependencies describe data flow, not a guarantee of Excel UI completion order.

## Exercise 3 — Correct the source, not the results

Preserve the seeded state and write down the two defects. The synthetic approved correction is to **replace D20/Sales Legacy with D40/Finance**: keep D20/Sales and all five accepted rows untouched. Compare your edited table with the [approved lookup CSV](solution/department-map.csv). If exercising M, refresh the **same queries** in the repaired copy and check both audit outputs before loading or using `qValidatedSummary`. If not using Excel, compare the two small CSV states and run the offline checks. The [solution accepted CSV](solution/accepted.csv) must be byte-identical to the starter’s.

### Worked solution and independent check

| Check | Seeded | Approved correction |
| --- | --- | --- |
| Accepted rows / amount | 5 / 1050.00 | 5 / 1050.00 |
| Left anti result | R004 / D40 / 400.00 | Header only / no data records |
| Duplicate key result | D20, 2 lookup rows | Header only / no data records |
| Left outer expanded detail | 7 / 1300.00 | 5 / 1050.00 |
| Validated summary | Expected error; **HOLD** | Expected 4 groups / 1050.00; native verification still required |

Accepted data is one row per `RecordID`; both R002 (200.00) and R005 (50.00) legitimately share D20. Each gains one extra match for Sales Legacy, so expansion adds **250.00**. R004 retains its 400.00 in the left outer result, with a null department. An inner join would discard 400.00 while still adding 250.00: it would misleadingly retain **6 rows totaling 900.00**. The intended grouped grain is one row per `(Month, Department)` **after** cardinality checks, not per transaction and not per raw lookup row. Corrected amounts: Finance 400.00 (1), Operations 100.00 (1), Sales 250.00 (2), Support 300.00 (1); five records and 1050.00 in total.

The [expected artifacts](expected/) include the expanded, unmatched, duplicate and grouped rows for each state; compare sets or sort consistently, since the detail queries do not promise an order. Use the original lesson 19 review record for **actual** observed inputs, loaded audits, correction, and corrected counts/totals. Before approving a real report, verify all applicable controls, not just these fixture checks.

## Offline reproducibility and evidence boundary

From the complete repository (Python 3.10+, standard library only):

```sh
python3 practice/stage3-key-integrity/tools/build_lab.py
python3 practice/stage3-key-integrity/tests/test_lab.py
```

The builder reads the preserved lesson 19 resource and existing workbook helper. It regenerates inputs and snapshots only in this lab; preserve learner edits separately first. The check uses local cached fixture files, independent arithmetic, OOXML readback, and static M dependency checks. It does **not** run M, calculate formulas, refresh Excel, invoke Office Scripts, or prove workbook/API/operator acceptance. No native runtime was used. The optional Excel path is an exercise specification, not an execution receipt.
