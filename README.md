# Excel and Data Entry Samples

Three practice workbooks and one source PDF, built to show spreadsheet structure, PDF-to-Excel transfer and data cleaning. **Every name, phone number, email and amount is made up.** The files carry a SAMPLE label, use no macros, and open in Excel and LibreOffice.

The full walkthrough is in **[USER_GUIDE.md](USER_GUIDE.md)** (English, then Arabic). A printable copy is in [USER_GUIDE.pdf](USER_GUIDE.pdf).

## Files

| File | What it shows |
| --- | --- |
| `SAMPLE_Client_Student_Management_System.xlsx` | School records: dashboard, student list with marks and attendance, report card by student ID, settings. Pass rate, averages, grades and ranks calculate themselves. |
| `SAMPLE_Client_PDF_to_Excel_Invoice_Register.xlsx` | An October invoice register typed from the PDF, with a quality-check sheet that compares the printed totals against Excel's own sums. |
| `SAMPLE_Invoice_Register_Oct2026.pdf` | The source document for the invoice workbook. |
| `SAMPLE_Client_Data_Cleaning_Before_After.xlsx` | A messy customer list cleaned with formulas: names, seven phone formats, four date formats, text amounts, bad emails, city spellings and repeats, with a before/after summary. |

Skills on show: VLOOKUP, INDEX/MATCH, SUMIFS, COUNTIFS, RANK, TRIM/PROPER/SUBSTITUTE, data validation, conditional formatting, charts, named ranges and sheet protection.

## How to edit

1. Download a workbook and open it in Excel or LibreOffice. GitHub's preview is not a spreadsheet editor.
2. Save a copy before changing anything, and keep the SAMPLE labels if you reuse the fictional records.
3. Read the colours: blue text is something you type, grey cells are formulas, yellow cells are settings you can change.
4. The formula cells are locked without a password. To add rows, unprotect the sheet (Review, then Unprotect Sheet), copy the last row down, and extend any summary ranges that stop short of the new rows.
5. In the student workbook, `Settings` drives the pass mark, minimum attendance, term length, grade scale and class list. Change a value there and every sheet follows.
6. In the invoice workbook, type new invoices on `Invoice_Data` and copy the formula cells from the row above. `Quality Check` compares the PDF totals with Excel's totals; the deliberate 90 EGP short-print on INV-2610 is there to show how a source error is found and documented.
7. In the cleaning workbook, keep `Raw_Data` untouched, clean on `Clean_Data`, and paste `Final_Unique` as values after changing the raw list.
8. Recalculate before sharing, and check that every check row still says PASS.

## Notes

- The data is fictional and labelled as a sample. Nothing here is a live student system, a real invoice register or a claim of paid client work.
- No macros, no external links and no personal data.
