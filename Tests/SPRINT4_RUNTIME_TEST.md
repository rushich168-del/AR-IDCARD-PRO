# Sprint 4 Runtime Test

## Purpose

Validate the hardened AR-IDCARD-PRO pipeline manually with AR-CORE v1.0.

## Setup

1. Put five test photos in `Photos/`.
2. Match each file name to the `PhotoFileName` column in `Excel/Sample_IDCard_Data.xlsx`.
3. Confirm `Templates/IDCard_Template.docx` exists.
4. Open the macro host document or workbook used for testing.
5. Import or reference AR-CORE v1.0 modules.
6. Import AR-IDCARD-PRO modules from `Source/`.

## Dry Run

Run:

```text
GenerateIDCardsDryRun
```

Expected dry-run result:

- Excel workbook is read.
- Required headers are validated.
- Required row fields are validated.
- Photo references are checked.
- No DOCX files are generated.
- No PDF files are generated.
- A log file is written to `Logs/`.
- A dry-run summary report is written to `Output/Reports/`.

## Full Run

Run:

```text
GenerateIDCards
```

Expected full-run result:

- 5 rows processed.
- 5 successful records.
- 5 DOCX files in `Output/DOCX/`.
- 5 PDF files in `Output/PDF/`.
- 1 log file in `Logs/`.
- 1 summary report in `Output/Reports/`.
- Output filenames include ID and FullName.
- Duplicate output names receive a numeric suffix.

## Process Cleanup Check

After the run, open Task Manager or PowerShell and verify no new orphan processes remain:

```powershell
Get-Process WINWORD,EXCEL -ErrorAction SilentlyContinue
```

Expected result:

- No extra `WINWORD.EXE` process remains from AR-IDCARD-PRO.
- No extra `EXCEL.EXE` process remains from AR-IDCARD-PRO.

## Manual Verification

- Open each DOCX and confirm placeholders are replaced.
- Open each PDF and confirm layout and photo placement.
- Review the log for warnings or row failures.
- Review the summary report counts.
