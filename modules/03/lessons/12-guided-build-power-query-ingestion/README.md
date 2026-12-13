# 12. Guided build: Power Query ingestion

[Course index](../../../../README.md)

## Learning objective

Build and verify a query combining the supplied monthly extracts with accepted and rejected row evidence.

## Materials

- [Practice monthly CSV files](resources/01-Practice-monthly-CSV-files.txt) — Create the three small, schema-consistent source files used in the demonstration. Save each block under its stated filename as UTF-8 plain text in the same source folder.
- [qIngestion Power Query expression](resources/02-qIngestion-Power-Query-expression.txt) — Paste into the Advanced Editor of qIngestion after creating the Text parameter pSourceFolder.
- [qAccepted Power Query expression](resources/03-qAccepted-Power-Query-expression.txt) — Paste into the Advanced Editor of the qAccepted reference query.
- [qRejected Power Query expression](resources/04-qRejected-Power-Query-expression.txt) — Paste into the Advanced Editor of the qRejected reference query.
- [qFileEvidence Power Query expression](resources/05-qFileEvidence-Power-Query-expression.txt) — Paste into the Advanced Editor of the qFileEvidence reference query.
- [Practice-file comparison values](resources/06-Practice-file-comparison-values.txt) — Compare loaded file-level evidence with counts and usable amounts calculated directly from the practice CSV contents.

Use the [offline practice pack](../../../../practice/README.md) for raw CSVs and paste-ready versions of the four queries.

## Check your understanding

The workbook can ingest the supplied months and account for accepted and rejected rows.

## Next lesson

Next, challenge the query with an extract that should not pass unnoticed.
