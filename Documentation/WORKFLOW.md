# AR-IDCARD-PRO Workflow

Current status: v1.0-rc1 package pending manual runtime validation.

AR-IDCARD-PRO uses AR-CORE v1.0 and does not duplicate AR-CORE modules.

```text
Excel data -> Validation/dry run -> Word template -> Placeholder replacement -> Photo insertion -> DOCX -> PDF -> Reports -> Logs
```

## Runtime Flow

1. `GenerateIDCards` resolves project paths.
2. The product validates `Excel/Sample_IDCard_Data.xlsx` and `Templates/IDCard_Template.docx`.
3. AR-CORE Logger starts a run log in `Logs/`.
4. AR-CORE ExcelReader reads the `IDCards` worksheet.
5. ARID_DataMapper validates columns and builds placeholder maps.
6. `GenerateIDCardsDryRun` can validate rows and photo references without creating DOCX/PDF files.
7. AR-CORE WordEngine creates one document from the template per row during a full run.
8. AR-CORE PlaceholderEngine replaces text placeholders.
9. ARID_PhotoInserter replaces `<<PHOTO>>` with an image when available.
10. AR-CORE WordEngine saves DOCX files to `Output/DOCX/`.
11. AR-CORE PDFExporter exports PDF files to `Output/PDF/`.
12. ARID_SummaryReport writes a text report to `Output/Reports/`.
13. AR-CORE Logger writes completion details.

## Release Validation Flow

1. Prepare five matching photo files in `Photos/`.
2. Run `GenerateIDCardsDryRun`.
3. Review dry-run log and summary report.
4. Run `GenerateIDCards`.
5. Verify 5 DOCX files, 5 PDF files, log, report, and no orphan Office processes.
