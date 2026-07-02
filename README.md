# AR-IDCARD-PRO

Professional front-side ID card generation powered by AR-CORE.

## What AR-IDCARD-PRO Does

AR-IDCARD-PRO generates professional front-side ID cards from Excel student or employee data using a Microsoft Word template, photo insertion, DOCX output, PDF export, logging, and summary reporting.

Current status: v1.0 stable release. Manual runtime validation passed.

## v1.0 Scope

- Read Excel student/employee data.
- Replace Word placeholders.
- Insert photos automatically when available.
- Continue processing when photos are missing.
- Generate front-side ID cards.
- Export DOCX files.
- Export PDF files.
- Write logs.
- Generate a summary report.
- Support dry-run validation before full generation.

v1.0 is front-side only and generates one card per DOCX/PDF.

## Excel Sample

Sample workbook:

`Excel/Sample_IDCard_Data.xlsx`

Worksheet:

`IDCards`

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

## Word Template

Template:

`Templates/IDCard_Template.docx`

The template includes:

- ID CARD title
- Front-side card layout
- Visible `<<PHOTO>>` photo box marker
- Text placeholders for all required ID card fields

## Photo Folder Usage

Store source photos in `Photos/`.

The Excel `PhotoFileName` column references files such as `student_001.jpg`. During generation, AR-IDCARD-PRO resolves each filename against `Photos/` and replaces `<<PHOTO>>` with the image when available.

If the photo is missing, the card still generates and the run logs a missing-photo warning.

See `Documentation/PHOTO_GUIDE.md` for photo preparation rules.

## AR-CORE Dependency Rule

AR-IDCARD-PRO uses AR-CORE v1.0 as a shared dependency/reference.

Do not copy AR-CORE modules into this repository. Shared modules such as utilities, logging, file management, Excel reading, placeholder replacement, Word automation, PDF export, and version management belong exclusively to AR-CORE.

## Product-Specific Source Modules

- `ARID_Main.bas`
- `ARID_Config.bas`
- `ARID_DataMapper.bas`
- `ARID_PhotoInserter.bas`
- `ARID_TemplateController.bas`
- `ARID_SummaryReport.bas`
- `ARID_Version.bas`

## How To Run

Import AR-CORE v1.0 modules and AR-IDCARD-PRO modules into the same Word VBA project, then run:

```text
GenerateIDCards
```

For validation without DOCX/PDF generation, run:

```text
GenerateIDCardsDryRun
```

## Output Folders

- `Output/DOCX/` - Generated Word ID card files.
- `Output/PDF/` - Generated PDF ID card files.
- `Output/Reports/` - Summary reports.
- `Logs/` - Runtime logs.

Generated outputs and logs are ignored by Git. `.gitkeep` files preserve folder structure.

## Runtime Testing

Use `Tests/SPRINT5_RELEASE_VALIDATION.md` for release validation results and `Tests/SPRINT4_RUNTIME_TEST.md` for the full manual runtime procedure. Runtime notes and the previous Codex COM/VBE automation hang are documented in `Documentation/RUNTIME_NOTES.md`.

v1.0 manual runtime validation has passed with dry run, full generation, 5 DOCX files, 5 PDF files, photo insertion, logs, summary report, and 0 failed records.

## User Guide

See `Documentation/USER_GUIDE.md` for Excel preparation, photo preparation, template editing, dry-run execution, full generation, outputs, logs, and troubleshooting.

## Future Roadmap

- QR code support.
- Barcode support.
- Front and back layouts.
- Multiple cards per page.
- Print-sheet optimization.
- Batch printing.

## License

AaryaRushi Automation Labs
