# Test Plan

Current status: v1.0 stable release. Manual runtime validation passed.

AR-IDCARD-PRO v1.0 testing validates Excel data, Word template generation, photo handling, DOCX output, PDF export, reports, logs, and cleanup.

## Stable Release Validation

- Confirm `Templates/IDCard_Template.docx` exists.
- Confirm `Excel/Sample_IDCard_Data.xlsx` has the required `IDCards` worksheet columns.
- Run `GenerateIDCards`.
- Confirm DOCX output in `Output/DOCX/`.
- Confirm PDF output in `Output/PDF/`.
- Confirm summary report in `Output/Reports/`.
- Confirm log file in `Logs/`.
- Run `GenerateIDCardsDryRun` before full generation.
- Confirm dry run does not create DOCX/PDF files.
- Confirm five records process successfully.
- Confirm five DOCX files are generated.
- Confirm five PDF files are generated.
- Confirm photos are inserted.
- Confirm failed records count is 0.
- Confirm no orphan Word or Excel processes remain.

## Manual Test Cases

- Normal generation with five sample rows.
- Missing Excel file.
- Missing Word template.
- Missing required Excel column.
- Missing photo file.
- Valid photo insertion.
- Blank `ID`.
- Blank `FullName`.
- Duplicate ID/name output.
- DOCX output verification.
- PDF output verification.
- Summary report verification.
- Log verification.
- Cleanup/no orphan Word or Excel processes.
- Unsupported photo extension.
- Missing `Photos/` folder.

See `Tests/SPRINT4_RUNTIME_TEST.md` for current runtime steps.

Use `Tests/SPRINT5_RELEASE_VALIDATION.md` as the release sign-off checklist.
