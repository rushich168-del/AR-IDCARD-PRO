# Runtime Notes

Current status: v1.0 stable release. Manual runtime validation passed.

AR-IDCARD-PRO uses AR-CORE v1.0 as a shared dependency. AR-CORE modules are not duplicated in this repository.

## COM/VBE Automation Note

During Codex validation, automated Word COM/VBE hosting previously hung before the macro could execute. No generated output was produced during that attempt, and the hidden Word process was stopped.

Because of that environment-specific behavior, manual Word runtime validation was used for release sign-off.

v1.0 validation results are recorded in `Tests/SPRINT5_RELEASE_VALIDATION.md`.

## Safe Cleanup Expectations

A successful manual run should:

- Close the Excel workbook through AR-CORE ExcelReader.
- Close each generated Word document after save/export.
- Quit the Word application instance opened by AR-CORE WordEngine.
- Leave no new orphan `WINWORD.EXE` or `EXCEL.EXE` processes.

## Known Limitations

- v1.0 generates front-side cards only.
- v1.0 generates one card per DOCX/PDF.
- QR codes, barcodes, back-side layouts, and multiple cards per page are planned future work.
- Missing photos are tolerated and logged. v1.0 release validation passed with five valid test photos and 0 missing photos.
