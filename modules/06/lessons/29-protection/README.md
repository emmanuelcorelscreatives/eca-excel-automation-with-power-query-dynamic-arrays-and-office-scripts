# 29. Protection

[Course index](../../../../README.md)

## Learning objective

Configure sheet protection that discourages accidental formula edits while preserving intended inputs.

## Materials

Use a disposable Excel workbook copy. If you already have a sheet with designated editable inputs and protected-formula targets, use those cells. To reproduce the lesson’s `Controls` sheet from a blank worksheet, enter:

| Cell | Enter |
| --- | --- |
| A3 | `Reporting period` |
| B3 | `October 2026` (displayed input) |
| A4 | `Report owner` |
| B4 | `Operations` |
| C7 | `=IF(B3="","Missing period","Ready")` |
| C8 | `=IF(B4="","Missing owner","Ready")` |

C7 is the formula shown in the lesson. C8 is a companion owner check for this practice setup. Start with both formula cells locked and the sheet unprotected; both should display `Ready` with the supplied inputs. Unlock **only B3:B4**, then protect the sheet. Change B3 to `November 2026` and restore `October 2026`; the input edit should be accepted. Try typing `Test` into C7: expect the edit to be blocked and the original C7 formula to remain. Check both outcomes in the Excel client you are using. Sheet protection is an accidental-edit safeguard, not an access control.

## Check your understanding

Operators can use designated inputs while report formulas are less exposed to accidental edits.

## Next lesson

Next, gather the checks into one readable audit dashboard.
