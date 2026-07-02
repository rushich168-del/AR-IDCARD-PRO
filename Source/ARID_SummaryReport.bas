Attribute VB_Name = "ARID_SummaryReport"
Option Explicit

' =============================================================================
' AR-IDCARD-PRO Summary Report
' -----------------------------------------------------------------------------
' Product-specific run statistics and text report output.
' =============================================================================

Public Type ARID_RunSummary
    DryRunMode As Boolean
    TotalProcessed As Long
    ValidatedRecords As Long
    SuccessfulRecords As Long
    DocxGenerated As Long
    PdfGenerated As Long
    MissingPhotos As Long
    FailedRecords As Long
End Type

Public Function ARID_CreateEmptySummary() As ARID_RunSummary
    Dim summary As ARID_RunSummary

    ARID_CreateEmptySummary = summary
End Function

Public Function ARID_BuildSummaryText(ByRef summary As ARID_RunSummary) As String
    On Error GoTo ErrorHandler

    ARID_BuildSummaryText = _
        "Mode: " & IIf(summary.DryRunMode, "Dry run", "Generate") & vbCrLf & _
        "Total processed: " & CStr(summary.TotalProcessed) & vbCrLf & _
        "Validated records: " & CStr(summary.ValidatedRecords) & vbCrLf & _
        "Successful records: " & CStr(summary.SuccessfulRecords) & vbCrLf & _
        "Failed records: " & CStr(summary.FailedRecords) & vbCrLf & _
        "DOCX generated: " & CStr(summary.DocxGenerated) & vbCrLf & _
        "PDF generated: " & CStr(summary.PdfGenerated) & vbCrLf & _
        "Missing photos: " & CStr(summary.MissingPhotos)
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_SummaryReport.ARID_BuildSummaryText", Err.Description
End Function

Public Sub ARID_WriteSummaryReport(ByRef summary As ARID_RunSummary, ByVal reportFolderPath As String)
    On Error GoTo ErrorHandler

    Dim reportPath As String
    Dim fileNumber As Integer

    File_CreateFolderRecursive reportFolderPath
    reportPath = File_CombinePath(reportFolderPath, "IDCard_Summary_" & Utils_GetTimestamp() & ".txt")

    fileNumber = FreeFile
    Open reportPath For Output As #fileNumber
    Print #fileNumber, ARID_PRODUCT_NAME & " Summary Report"
    Print #fileNumber, ARID_GetVersionInfo()
    Print #fileNumber, "Mode: " & IIf(summary.DryRunMode, "Dry run", "Generate")
    Print #fileNumber, String$(40, "-")
    Print #fileNumber, ARID_BuildSummaryText(summary)
    Close #fileNumber
    Exit Sub

ErrorHandler:
    Dim errorNumber As Long
    Dim errorDescription As String

    errorNumber = Err.Number
    errorDescription = Err.Description

    On Error Resume Next
    If fileNumber <> 0 Then Close #fileNumber
    On Error GoTo 0
    Err.Raise errorNumber, "ARID_SummaryReport.ARID_WriteSummaryReport", errorDescription
End Sub
