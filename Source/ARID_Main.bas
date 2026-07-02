Attribute VB_Name = "ARID_Main"
Option Explicit

' =============================================================================
' AR-IDCARD-PRO Main Entry Point
' -----------------------------------------------------------------------------
' Product-specific orchestration for front-side ID card generation.
'
' Shared engine services are provided by AR-CORE and are not duplicated here.
' =============================================================================

Private Const REQUIRED_CORE_VERSION As String = "1.0.0"

Public Sub GenerateIDCards()
    ARID_RunIDCardPipeline False
End Sub

Public Sub GenerateIDCardsDryRun()
    ARID_RunIDCardPipeline True
End Sub

Private Sub ARID_RunIDCardPipeline(ByVal dryRun As Boolean)
    On Error GoTo ErrorHandler

    Dim projectRoot As String
    Dim excelPath As String
    Dim templatePath As String
    Dim photoFolderPath As String
    Dim outputDocxFolderPath As String
    Dim outputPdfFolderPath As String
    Dim reportFolderPath As String
    Dim logFolderPath As String
    Dim logFilePath As String
    Dim summary As ARID_RunSummary
    Dim loggerInitialized As Boolean

    projectRoot = ARID_ResolveProjectRoot()
    excelPath = File_CombinePath(File_CombinePath(projectRoot, ARID_EXCEL_FOLDER_NAME), ARID_SAMPLE_EXCEL_NAME)
    templatePath = File_CombinePath(File_CombinePath(projectRoot, ARID_TEMPLATE_FOLDER_NAME), ARID_TEMPLATE_NAME)
    photoFolderPath = File_CombinePath(projectRoot, ARID_PHOTO_FOLDER_NAME)
    outputDocxFolderPath = File_CombinePath(File_CombinePath(projectRoot, ARID_OUTPUT_FOLDER_NAME), ARID_DOCX_OUTPUT_FOLDER_NAME)
    outputPdfFolderPath = File_CombinePath(File_CombinePath(projectRoot, ARID_OUTPUT_FOLDER_NAME), ARID_PDF_OUTPUT_FOLDER_NAME)
    reportFolderPath = File_CombinePath(File_CombinePath(projectRoot, ARID_OUTPUT_FOLDER_NAME), ARID_REPORT_OUTPUT_FOLDER_NAME)
    logFolderPath = File_CombinePath(projectRoot, ARID_LOG_FOLDER_NAME)

    If Not Version_IsCompatible(REQUIRED_CORE_VERSION) Then
        Err.Raise vbObjectError + 10000, "ARID_Main.GenerateIDCards", _
                  "AR-CORE " & REQUIRED_CORE_VERSION & " or later is required. Found " & Version_GetCoreVersion() & "."
    End If

    File_CreateFolderRecursive outputDocxFolderPath
    File_CreateFolderRecursive outputPdfFolderPath
    File_CreateFolderRecursive reportFolderPath
    File_CreateFolderRecursive logFolderPath

    ARID_ValidateRequiredPaths excelPath, templatePath, photoFolderPath

    logFilePath = File_CombinePath(logFolderPath, ARID_PRODUCT_NAME & "_" & Utils_GetTimestamp() & ".log")
    Logger_Initialize logFilePath
    loggerInitialized = True

    Logger_Info ARID_GetVersionInfo() & " started."
    Logger_Info "Using " & Version_GetFullInfo()
    Logger_Info "Project root: " & projectRoot
    Logger_Info "Excel workbook: " & excelPath
    Logger_Info "Word template: " & templatePath
    Logger_Info "Photos folder: " & photoFolderPath
    If dryRun Then Logger_Info "Dry run mode enabled. DOCX/PDF files will not be generated."

    summary = ARID_GenerateIDCardsFromWorkbook(excelPath, templatePath, photoFolderPath, outputDocxFolderPath, outputPdfFolderPath, dryRun)
    ARID_WriteSummaryReport summary, reportFolderPath

    Logger_Info "Run completed."
    Logger_Info ARID_BuildSummaryText(summary)
    Logger_Close
    loggerInitialized = False
    Exit Sub

ErrorHandler:
    Dim errorNumber As Long
    Dim errorDescription As String

    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    If loggerInitialized Then
        Logger_Error "Fatal error: " & errorDescription
        Logger_Close
    End If
    On Error GoTo 0
    Err.Raise errorNumber, "ARID_Main.ARID_RunIDCardPipeline", errorDescription
End Sub

Private Sub ARID_ValidateRequiredPaths(ByVal excelPath As String, _
                                       ByVal templatePath As String, _
                                       ByVal photoFolderPath As String)
    On Error GoTo ErrorHandler

    If Not File_FileExists(excelPath) Then
        Err.Raise vbObjectError + 10001, "ARID_Main.ARID_ValidateRequiredPaths", "Excel sample workbook not found: " & excelPath
    End If

    If Not File_FileExists(templatePath) Then
        Err.Raise vbObjectError + 10002, "ARID_Main.ARID_ValidateRequiredPaths", "Word ID card template not found: " & templatePath
    End If

    If Not File_FolderExists(photoFolderPath) Then
        Err.Raise vbObjectError + 10007, "ARID_Main.ARID_ValidateRequiredPaths", "Photos folder not found: " & photoFolderPath
    End If
    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_ValidateRequiredPaths", Err.Description
End Sub

Private Function ARID_ResolveProjectRoot() As String
    On Error GoTo ErrorHandler

    Dim candidates As Variant
    Dim index As Long
    Dim candidatePath As String
    Dim parentPath As String

    candidates = Array(ARID_GetThisDocumentPath(), ARID_GetActiveDocumentPath(), CurDir$)

    For index = LBound(candidates) To UBound(candidates)
        candidatePath = Trim$(CStr(candidates(index)))
        If Len(candidatePath) > 0 Then
            If ARID_IsProjectRoot(candidatePath) Then
                ARID_ResolveProjectRoot = candidatePath
                Exit Function
            End If

            parentPath = ARID_GetParentPath(candidatePath)
            If ARID_IsProjectRoot(parentPath) Then
                ARID_ResolveProjectRoot = parentPath
                Exit Function
            End If
        End If
    Next index

    Err.Raise vbObjectError + 10003, "ARID_Main.ARID_ResolveProjectRoot", "Unable to resolve AR-IDCARD-PRO project root."

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_ResolveProjectRoot", Err.Description
End Function

Private Function ARID_IsProjectRoot(ByVal folderPath As String) As Boolean
    On Error GoTo ErrorHandler

    If Len(Trim$(folderPath)) = 0 Then
        ARID_IsProjectRoot = False
    Else
        ARID_IsProjectRoot = File_FolderExists(File_CombinePath(folderPath, ARID_EXCEL_FOLDER_NAME)) _
                             And File_FolderExists(File_CombinePath(folderPath, ARID_TEMPLATE_FOLDER_NAME)) _
                             And File_FolderExists(File_CombinePath(folderPath, "Source"))
    End If
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_IsProjectRoot", Err.Description
End Function

Private Function ARID_GetThisDocumentPath() As String
    On Error GoTo ErrorHandler

    ARID_GetThisDocumentPath = ThisDocument.Path
    Exit Function

ErrorHandler:
    ARID_GetThisDocumentPath = ""
End Function

Private Function ARID_GetActiveDocumentPath() As String
    On Error GoTo ErrorHandler

    ARID_GetActiveDocumentPath = ActiveDocument.Path
    Exit Function

ErrorHandler:
    ARID_GetActiveDocumentPath = ""
End Function

Private Function ARID_GetParentPath(ByVal pathText As String) As String
    On Error GoTo ErrorHandler

    Dim normalizedPath As String
    Dim slashPosition As Long

    normalizedPath = Replace$(Trim$(pathText), "/", "\")
    Do While Len(normalizedPath) > 3 And Right$(normalizedPath, 1) = "\"
        normalizedPath = Left$(normalizedPath, Len(normalizedPath) - 1)
    Loop

    slashPosition = InStrRev(normalizedPath, "\")
    If slashPosition > 0 Then
        ARID_GetParentPath = Left$(normalizedPath, slashPosition - 1)
    Else
        ARID_GetParentPath = ""
    End If
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_GetParentPath", Err.Description
End Function

Private Function ARID_GenerateIDCardsFromWorkbook(ByVal excelPath As String, _
                                                  ByVal templatePath As String, _
                                                  ByVal photoFolderPath As String, _
                                                  ByVal outputDocxFolderPath As String, _
                                                  ByVal outputPdfFolderPath As String, _
                                                  ByVal dryRun As Boolean) As ARID_RunSummary
    On Error GoTo ErrorHandler

    Dim summary As ARID_RunSummary
    Dim workbook As Object
    Dim worksheet As Object
    Dim headerMap As Object
    Dim wordApp As Object
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim missingColumns As String
    Dim outputRegistry As Object

    summary = ARID_CreateEmptySummary()
    summary.DryRunMode = dryRun

    Logger_Info "Opening ID card workbook: " & excelPath
    Set workbook = Excel_OpenWorkbook(excelPath, True)
    Set worksheet = Excel_GetWorksheet(workbook, "IDCards")
    Set headerMap = Excel_ReadHeaders(worksheet, 1)

    missingColumns = ARID_ValidateRequiredColumns(headerMap)
    If Len(missingColumns) > 0 Then
        Err.Raise vbObjectError + 10004, "ARID_Main.ARID_GenerateIDCardsFromWorkbook", _
                  "ID card workbook is missing required columns: " & missingColumns
    End If

    lastRow = Excel_GetLastRow(worksheet, 1)
    If lastRow < 2 Then
        Logger_Warning "No ID card rows found."
        GoTo CleanExit
    End If

    summary.TotalProcessed = lastRow - 1
    Logger_Info "ID card rows found: " & CStr(summary.TotalProcessed)

    Set outputRegistry = CreateObject("Scripting.Dictionary")
    outputRegistry.CompareMode = 1
    If Not dryRun Then Set wordApp = Word_OpenApplication(False)

    For rowNumber = 2 To lastRow
        If ARID_ProcessRow(worksheet, rowNumber, headerMap, wordApp, templatePath, photoFolderPath, outputDocxFolderPath, outputPdfFolderPath, outputRegistry, summary, dryRun) Then
            summary.SuccessfulRecords = summary.SuccessfulRecords + 1
        Else
            summary.FailedRecords = summary.FailedRecords + 1
        End If
    Next rowNumber

CleanExit:
    On Error Resume Next
    If Not workbook Is Nothing Then Excel_CloseWorkbook workbook, False
    If Not wordApp Is Nothing Then Word_Quit wordApp
    On Error GoTo 0

    ARID_GenerateIDCardsFromWorkbook = summary
    Exit Function

ErrorHandler:
    Dim errorNumber As Long
    Dim errorDescription As String

    errorNumber = Err.Number
    errorDescription = Err.Description

    On Error Resume Next
    If Not workbook Is Nothing Then Excel_CloseWorkbook workbook, False
    If Not wordApp Is Nothing Then Word_Quit wordApp
    On Error GoTo 0

    Err.Raise errorNumber, "ARID_Main.ARID_GenerateIDCardsFromWorkbook", errorDescription
End Function

Private Function ARID_ProcessRow(ByVal worksheet As Object, _
                                 ByVal rowNumber As Long, _
                                 ByVal headerMap As Object, _
                                 ByVal wordApp As Object, _
                                 ByVal templatePath As String, _
                                 ByVal photoFolderPath As String, _
                                 ByVal outputDocxFolderPath As String, _
                                 ByVal outputPdfFolderPath As String, _
                                 ByVal outputRegistry As Object, _
                                 ByRef summary As ARID_RunSummary, _
                                 ByVal dryRun As Boolean) As Boolean
    On Error GoTo ErrorHandler

    Dim idValue As String
    Dim fullName As String
    Dim photoFileName As String
    Dim photoPath As String
    Dim baseName As String
    Dim docxPath As String
    Dim pdfPath As String
    Dim placeholderMap As Object
    Dim wordDocument As Object
    Dim photoInserted As Boolean

    idValue = ARID_GetFieldValue(worksheet, rowNumber, headerMap, "ID")
    fullName = ARID_GetFieldValue(worksheet, rowNumber, headerMap, "FullName")
    photoFileName = ARID_GetFieldValue(worksheet, rowNumber, headerMap, "PhotoFileName")

    If Len(Trim$(idValue)) = 0 Then
        Err.Raise vbObjectError + 10005, "ARID_Main.ARID_ProcessRow", "ID cannot be empty at row " & CStr(rowNumber) & "."
    End If
    If Len(Trim$(fullName)) = 0 Then
        Err.Raise vbObjectError + 10006, "ARID_Main.ARID_ProcessRow", "FullName cannot be empty at row " & CStr(rowNumber) & "."
    End If
    ARID_ValidateRequiredRowFields worksheet, rowNumber, headerMap

    baseName = ARID_BuildUniqueOutputBaseName(idValue, fullName, outputDocxFolderPath, outputPdfFolderPath, outputRegistry)
    docxPath = File_CombinePath(outputDocxFolderPath, baseName & ".docx")
    pdfPath = File_CombinePath(outputPdfFolderPath, baseName & ".pdf")
    photoPath = File_CombinePath(photoFolderPath, photoFileName)

    summary.ValidatedRecords = summary.ValidatedRecords + 1

    If Len(Trim$(photoFileName)) = 0 Then
        summary.MissingPhotos = summary.MissingPhotos + 1
        Logger_Warning "PhotoFileName is blank for " & idValue & " - " & fullName & "."
        photoPath = ""
    ElseIf Not ARID_IsSupportedPhotoFile(photoFileName) Then
        summary.MissingPhotos = summary.MissingPhotos + 1
        Logger_Warning "Unsupported photo file type for " & idValue & " - " & fullName & ": " & photoFileName
        photoPath = ""
    ElseIf Not File_FileExists(photoPath) Then
        summary.MissingPhotos = summary.MissingPhotos + 1
        Logger_Warning "Photo file missing for " & idValue & " - " & fullName & ": " & photoPath
        photoPath = ""
    End If

    If dryRun Then
        Logger_Info "Dry-run validated ID card " & idValue & " for " & fullName & "."
        ARID_ProcessRow = True
        Exit Function
    End If

    Set placeholderMap = ARID_BuildPlaceholderMap(worksheet, rowNumber, headerMap)
    Set wordDocument = Word_CreateDocumentFromTemplate(wordApp, templatePath)

    Placeholder_ReplaceInWordDocument wordDocument, placeholderMap
    photoInserted = ARID_InsertPhoto(wordDocument, photoPath)
    If Not photoInserted Then
        Logger_Warning "Photo missing or not inserted for " & idValue & " - " & fullName & ": " & photoPath
    End If

    Word_SaveAsDocument wordDocument, docxPath, 16
    summary.DocxGenerated = summary.DocxGenerated + 1

    PDF_ExportWordDocument wordDocument, pdfPath, True
    summary.PdfGenerated = summary.PdfGenerated + 1

    Word_CloseDocument wordDocument, False
    Set wordDocument = Nothing

    Logger_Info "Generated ID card " & idValue & " for " & fullName & "."
    ARID_ProcessRow = True
    Exit Function

ErrorHandler:
    Dim errorDescription As String

    errorDescription = Err.Description
    On Error Resume Next
    If Not wordDocument Is Nothing Then Word_CloseDocument wordDocument, False
    Logger_Error "ID card failed at row " & CStr(rowNumber) & " [" & idValue & " | " & fullName & "]: " & errorDescription
    On Error GoTo 0
    ARID_ProcessRow = False
End Function

Private Function ARID_BuildOutputBaseName(ByVal idValue As String, ByVal fullName As String) As String
    On Error GoTo ErrorHandler

    ARID_BuildOutputBaseName = "IDCard_" & Utils_SanitizeFileName(idValue) & "_" & Utils_SanitizeFileName(fullName)
    If Len(Trim$(ARID_BuildOutputBaseName)) = Len("IDCard_") Then
        Err.Raise vbObjectError + 10008, "ARID_Main.ARID_BuildOutputBaseName", "Output filename cannot be empty after sanitizing ID and FullName."
    End If
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_BuildOutputBaseName", Err.Description
End Function

Private Function ARID_BuildUniqueOutputBaseName(ByVal idValue As String, _
                                                ByVal fullName As String, _
                                                ByVal outputDocxFolderPath As String, _
                                                ByVal outputPdfFolderPath As String, _
                                                ByVal outputRegistry As Object) As String
    On Error GoTo ErrorHandler

    Dim baseName As String
    Dim candidateName As String
    Dim suffix As Long

    baseName = ARID_BuildOutputBaseName(idValue, fullName)
    candidateName = baseName
    suffix = 1

    Do
        If Not outputRegistry.Exists(candidateName) _
           And Not File_FileExists(File_CombinePath(outputDocxFolderPath, candidateName & ".docx")) _
           And Not File_FileExists(File_CombinePath(outputPdfFolderPath, candidateName & ".pdf")) Then
            outputRegistry.Add candidateName, True
            ARID_BuildUniqueOutputBaseName = candidateName
            Exit Function
        End If

        suffix = suffix + 1
        candidateName = baseName & "_" & CStr(suffix)
    Loop

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_BuildUniqueOutputBaseName", Err.Description
End Function

Private Function ARID_IsSupportedPhotoFile(ByVal photoFileName As String) As Boolean
    On Error GoTo ErrorHandler

    ARID_IsSupportedPhotoFile = ARID_IsSupportedPhotoExtension(photoFileName)
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_Main.ARID_IsSupportedPhotoFile", Err.Description
End Function
