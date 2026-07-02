# AR-IDCARD-PRO Template Placeholder Guide

AR-IDCARD-PRO v1.0 uses a Microsoft Word template for one front-side ID card per generated DOCX/PDF.

## Expected Placeholders

- `<<ID>>`
- `<<FullName>>`
- `<<ClassOrDepartment>>`
- `<<RollOrEmployeeNo>>`
- `<<Designation>>`
- `<<BloodGroup>>`
- `<<Phone>>`
- `<<Email>>`
- `<<Address>>`
- `<<IssueDate>>`
- `<<ValidUntil>>`
- `<<PHOTO>>`

## Photo Marker

`<<PHOTO>>` is the photo insertion marker.

Photos are loaded from `Photos/` using the `PhotoFileName` column in `Excel/Sample_IDCard_Data.xlsx`.

## v1.0 Scope

v1.0 supports one front-side card per generated DOCX/PDF.

Future versions may support multiple cards per page and back-side layouts.
