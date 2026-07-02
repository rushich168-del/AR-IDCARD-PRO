# User Guide

AR-IDCARD-PRO generates front-side ID cards from Excel data, Word templates, and photo files using AR-CORE v1.0.

## Prepare Excel Data

Use:

```text
Excel/Sample_IDCard_Data.xlsx
```

Worksheet name:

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

Keep `ID` and `FullName` filled for every row. These values are also used in output filenames.

## Prepare Photos

Place photos in:

```text
Photos/
```

The `PhotoFileName` column must match the file name in `Photos/`.

Supported formats:

```text
jpg, jpeg, png
```

Use portrait photos with consistent crop, good lighting, and a plain background. See `Documentation/PHOTO_GUIDE.md` for details.

## Edit the Word Template

Template path:

```text
Templates/IDCard_Template.docx
```

Keep these placeholders in the template:

```text
<<ID>>
<<FullName>>
<<ClassOrDepartment>>
<<RollOrEmployeeNo>>
<<Designation>>
<<BloodGroup>>
<<Phone>>
<<Email>>
<<Address>>
<<IssueDate>>
<<ValidUntil>>
<<PHOTO>>
```

`<<PHOTO>>` marks the photo insertion area.

## Run Dry Run

Import or reference AR-CORE v1.0 modules and import AR-IDCARD-PRO modules into the same Word VBA project.

Run:

```text
GenerateIDCardsDryRun
```

Dry run validates the workbook, rows, filenames, and photo references. It does not generate DOCX or PDF files.

## Run Full Generation

After dry run passes, run:

```text
GenerateIDCards
```

The macro generates one DOCX and one PDF per valid Excel row.

## Output Locations

- DOCX files: `Output/DOCX/`
- PDF files: `Output/PDF/`
- Summary reports: `Output/Reports/`
- Logs: `Logs/`

Generated files are ignored by Git.

## Logs and Summary Report

The log records:

- Run start
- AR-CORE version
- Input paths
- Row count
- Missing photo warnings
- Generated records
- Final summary

The summary report records:

- Mode
- Total processed
- Validated records
- Successful records
- Failed records
- DOCX generated
- PDF generated
- Missing photos

## Troubleshooting

If the Excel workbook is missing, confirm `Excel/Sample_IDCard_Data.xlsx` exists.

If the template is missing, confirm `Templates/IDCard_Template.docx` exists.

If photos are not inserted, confirm files are in `Photos/`, names match `PhotoFileName`, and extensions are `jpg`, `jpeg`, or `png`.

If no output appears, run `GenerateIDCardsDryRun` first and check `Logs/` and `Output/Reports/`.

If Word or Excel remains open after a failed run, close the process manually and review `Documentation/RUNTIME_NOTES.md`.
