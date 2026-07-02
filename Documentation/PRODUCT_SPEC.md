# AR-IDCARD-PRO Product Spec

Current status: v1.0-rc1 package pending manual runtime validation.

AR-IDCARD-PRO generates professional front-side ID cards from Excel data using Microsoft Word templates and AR-CORE v1.0 shared automation services.

## v1.0 Scope

- Read student/employee data from `Excel/Sample_IDCard_Data.xlsx`.
- Replace Word placeholders.
- Insert photos from `Photos/`.
- Generate front-side ID cards.
- Export DOCX files to `Output/DOCX/`.
- Export PDF files to `Output/PDF/`.
- Write summary reports to `Output/Reports/`.
- Write logs to `Logs/`.
- Support dry-run validation before full generation.

v1.0 supports one front-side card per generated DOCX/PDF.

## Excel Sample

`Excel/Sample_IDCard_Data.xlsx` contains five sample rows for manual validation.

Required columns:

- `ID`
- `FullName`
- `ClassOrDepartment`
- `RollOrEmployeeNo`
- `Designation`
- `BloodGroup`
- `Phone`
- `Email`
- `Address`
- `IssueDate`
- `ValidUntil`
- `PhotoFileName`

## Product-Specific Source Modules

- `ARID_Main.bas`
- `ARID_Config.bas`
- `ARID_DataMapper.bas`
- `ARID_PhotoInserter.bas`
- `ARID_TemplateController.bas`
- `ARID_SummaryReport.bas`
- `ARID_Version.bas`

## AR-CORE Rule

AR-CORE modules must not be duplicated in this repository.

## Release Status

v1.0 final release requires successful dry-run and full runtime validation.
