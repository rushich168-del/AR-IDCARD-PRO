# AR-IDCARD-PRO v1.0 Release Notes

Release status: v1.0 stable release validated.

## Product Summary

AR-IDCARD-PRO generates professional front-side ID cards from Excel student or employee data using a Microsoft Word template and AR-CORE v1.0 shared automation services.

## v1.0 Features

- Read ID card data from `Excel/Sample_IDCard_Data.xlsx`.
- Validate required Excel headers and required row fields.
- Replace Word placeholders in `Templates/IDCard_Template.docx`.
- Insert photos from `Photos/` using the `PhotoFileName` column.
- Continue processing when photos are missing.
- Generate one DOCX per record.
- Export one PDF per record.
- Write runtime logs.
- Write summary reports.
- Support dry-run validation through `GenerateIDCardsDryRun`.

## Required Input Structure

Workbook:

```text
Excel/Sample_IDCard_Data.xlsx
```

Worksheet:

```text
IDCards
```

Required columns:

```text
ID
FullName
ClassOrDepartment
RollOrEmployeeNo
Designation
BloodGroup
Phone
Email
Address
IssueDate
ValidUntil
PhotoFileName
```

## Photo Handling

Photos must be placed in:

```text
Photos/
```

Supported formats:

```text
jpg, jpeg, png
```

If a photo is missing or unsupported, the generated card uses `Photo not available`, logs a warning, and continues processing.

## Outputs

- DOCX files: `Output/DOCX/`
- PDF files: `Output/PDF/`
- Summary reports: `Output/Reports/`
- Logs: `Logs/`

## Known Limitations

- Front-side ID cards only.
- One card per generated DOCX/PDF.
- No QR code support in v1.0.
- No barcode support in v1.0.
- No back-side layout in v1.0.
- No multiple-cards-per-page layout in v1.0.

## Future Roadmap

- QR code support.
- Barcode support.
- Front and back layouts.
- Multiple cards per page.
- Print-sheet optimization.
- Batch printing.

## Runtime Validation Status

Runtime validation passed on 2026-07-02.

- Dry run passed.
- Full `GenerateIDCards` run passed.
- 5 records processed.
- 5 DOCX generated.
- 5 PDF generated.
- Photos inserted.
- 0 failed records.
- Logs and summary reports created.
- No orphan `WINWORD.EXE` or `EXCEL.EXE` processes.
