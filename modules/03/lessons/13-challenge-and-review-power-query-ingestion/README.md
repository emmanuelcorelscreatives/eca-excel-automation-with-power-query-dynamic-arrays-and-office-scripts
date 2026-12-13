# 13. Challenge and review: Power Query ingestion

[Course index](../../../../README.md)

## Learning objective

Diagnose a seeded malformed row and reconcile source counts and totals to ingestion outputs.

## Materials

- [2026-09.csv](resources/01-2026-09.csv) — Unchanged comparison extract for the ingestion challenge.
- [2026-10.csv](resources/02-2026-10.csv) — Changed extract containing the invalid date to diagnose.
- [IngestionCheck.txt](resources/03-IngestionCheck.txt) — Record source expectations separately from results read after refresh.

Download the [clean September and October inputs](../../../../practice/data/lesson-13/); these use the lesson 13 schema, not lesson 12’s.

## Check your understanding

The changed extract is accounted for, including the row the query rejected.

## Next lesson

Next, enrich the accepted data with controlled joins.
