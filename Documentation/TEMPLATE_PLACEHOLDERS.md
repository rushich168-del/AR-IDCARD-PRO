# Template Placeholders

Current status: v1.0-rc1 package pending manual runtime validation.

AR-IDCARD-PRO Word templates use text placeholders for front-side ID card data.

## v1.0 Placeholder Contract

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

## Photo Insertion Convention

`<<PHOTO>>` is the photo insertion marker.

Photos are loaded from `Photos/` using the `PhotoFileName` column in `Excel/Sample_IDCard_Data.xlsx`.

v1.0 supports one front-side card per generated DOCX/PDF. Future versions may support multiple cards per page and back-side layouts.

Do not remove `<<PHOTO>>` from `Templates/IDCard_Template.docx`; it is required for photo insertion.
