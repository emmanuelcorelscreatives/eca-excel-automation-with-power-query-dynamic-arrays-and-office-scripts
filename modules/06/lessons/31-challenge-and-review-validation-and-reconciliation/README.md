# 31. Challenge and review: Validation and reconciliation

[Course index](../../../../README.md)

## Learning objective

Demonstrate a visible audit failure for a seeded missing file or wrong classification and verify its correction.

## Materials

- [April classification challenge fixture](resources/01-April-classification-challenge-fixture.txt) — Provide a small, reproducible source case and the expected states for an existing department-classification audit.
- [Audit review evidence note](resources/02-Audit-review-evidence-note.txt) — Retain the failed observation, its input evidence, the corrective action, and the separately verified repaired observation.

## Offline starter and solution

The [classification audit lab](../../../../practice/lesson-31/README.md) supplies separate failed and repaired workbooks, clean April CSVs, an approved map and deterministic arithmetic. Both states total 2050.00, exposing why amount reconciliation alone misses this fault. Native Excel results must still be observed.

## Check your understanding

A consequential input problem is visible, and the repaired case passes its check.

## Next lesson

Next, learn how an Office Script reads and prepares the workbook.
