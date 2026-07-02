# AR-CORE Integration

Current status: v1.0-rc1 package pending manual runtime validation.

AR-IDCARD-PRO depends on AR-CORE v1.0 as a shared dependency/reference.

Do not copy AR-CORE modules into this repository.

## AR-CORE Services Used

- `Version_IsCompatible`
- `Version_GetFullInfo`
- `File_CombinePath`
- `File_FileExists`
- `File_FolderExists`
- `File_CreateFolderRecursive`
- `Excel_OpenWorkbook`
- `Excel_GetWorksheet`
- `Excel_ReadHeaders`
- `Excel_ValidateRequiredHeaders`
- `Excel_GetLastRow`
- `Excel_GetValueByHeader`
- `Excel_CloseWorkbook`
- `Placeholder_CreateMap`
- `Placeholder_Add`
- `Placeholder_ReplaceInWordDocument`
- `Word_OpenApplication`
- `Word_CreateDocumentFromTemplate`
- `Word_SaveAsDocument`
- `Word_CloseDocument`
- `Word_Quit`
- `PDF_ExportWordDocument`
- `Logger_Initialize`
- `Logger_Info`
- `Logger_Warning`
- `Logger_Error`
- `Logger_Close`
- `Utils_GetTimestamp`
- `Utils_SanitizeFileName`

## Product-Specific Logic

Photo insertion and ID-card-specific mapping remain in AR-IDCARD-PRO modules.

## Dry Run

`GenerateIDCardsDryRun` uses AR-CORE file, logger, ExcelReader, utilities, and version services while intentionally skipping AR-CORE WordEngine/PDFExporter generation calls.
