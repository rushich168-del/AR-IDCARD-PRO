# Sprint 3 Runtime Test

## Purpose

Validate the first working AR-IDCARD-PRO pipeline using AR-CORE v1.0.

## Prerequisites

- Import or reference AR-CORE v1.0 modules in the same VBA project.
- Import AR-IDCARD-PRO modules from `Source/`.
- Confirm `Excel/Sample_IDCard_Data.xlsx` exists.
- Confirm `Templates/IDCard_Template.docx` exists.

## Photo Setup

Place photos in:

```text
Photos/
```

The sample workbook references:

- `student_001.jpg`
- `student_002.jpg`
- `employee_014.jpg`
- `employee_027.jpg`
- `student_005.jpg`

If a photo is missing, the run should continue, log a warning, and place `Photo not available` where `<<PHOTO>>` appears.

## How To Run

Run the product entry point:

```text
GenerateIDCards
```

## Expected DOCX Outputs

Generated Word files should appear in:

```text
Output/DOCX/
```

Expected naming pattern:

```text
IDCard_<ID>_<FullName>.docx
```

## Expected PDF Outputs

Generated PDF files should appear in:

```text
Output/PDF/
```

Expected naming pattern:

```text
IDCard_<ID>_<FullName>.pdf
```

## Expected Logs

Runtime logs should appear in:

```text
Logs/
```

Logs should include:

- Run start
- AR-CORE version
- Rows found
- Generated card entries
- Missing photo warnings, if any
- Run summary

## Expected Report

A summary report should appear in:

```text
Output/Reports/
```

The report should include:

- Total processed
- Successful records
- Failed records
- DOCX generated
- PDF generated
- Missing photos
