Attribute VB_Name = "ARID_DataMapper"
Option Explicit

' =============================================================================
' AR-IDCARD-PRO Data Mapper
' -----------------------------------------------------------------------------
' Product-specific mapping between Excel row fields and Word placeholders.
' =============================================================================

Public Function ARID_GetRequiredColumns() As Variant
    ARID_GetRequiredColumns = Array( _
        "ID", _
        "FullName", _
        "ClassOrDepartment", _
        "RollOrEmployeeNo", _
        "Designation", _
        "BloodGroup", _
        "Phone", _
        "Email", _
        "Address", _
        "IssueDate", _
        "ValidUntil", _
        "PhotoFileName")
End Function

Public Function ARID_GetTemplatePlaceholders() As Variant
    ARID_GetTemplatePlaceholders = Array( _
        "<<ID>>", _
        "<<FullName>>", _
        "<<ClassOrDepartment>>", _
        "<<RollOrEmployeeNo>>", _
        "<<Designation>>", _
        "<<BloodGroup>>", _
        "<<Phone>>", _
        "<<Email>>", _
        "<<Address>>", _
        "<<IssueDate>>", _
        "<<ValidUntil>>", _
        "<<PHOTO>>")
End Function

Public Function ARID_BuildPlaceholderMap(ByVal worksheet As Object, _
                                         ByVal rowNumber As Long, _
                                         ByVal headerMap As Object) As Object
    On Error GoTo ErrorHandler

    Dim placeholderMap As Object
    Dim columns As Variant
    Dim index As Long
    Dim columnName As String

    Set placeholderMap = Placeholder_CreateMap()
    columns = ARID_GetRequiredColumns()

    For index = LBound(columns) To UBound(columns)
        columnName = CStr(columns(index))
        If columnName <> "PhotoFileName" Then
            Placeholder_Add placeholderMap, columnName, ARID_FormatFieldValue(columnName, Excel_GetValueByHeader(worksheet, rowNumber, headerMap, columnName))
        End If
    Next index

    Set ARID_BuildPlaceholderMap = placeholderMap
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_DataMapper.ARID_BuildPlaceholderMap", Err.Description
End Function

Public Function ARID_GetFieldValue(ByVal worksheet As Object, _
                                   ByVal rowNumber As Long, _
                                   ByVal headerMap As Object, _
                                   ByVal fieldName As String) As String
    On Error GoTo ErrorHandler

    ARID_GetFieldValue = Excel_GetValueByHeader(worksheet, rowNumber, headerMap, fieldName)
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_DataMapper.ARID_GetFieldValue", Err.Description
End Function

Public Function ARID_ValidateRequiredColumns(ByVal headerMap As Object) As String
    On Error GoTo ErrorHandler

    ARID_ValidateRequiredColumns = Excel_ValidateRequiredHeaders(headerMap, ARID_GetRequiredColumns())
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_DataMapper.ARID_ValidateRequiredColumns", Err.Description
End Function

Public Sub ARID_ValidateRequiredRowFields(ByVal worksheet As Object, _
                                          ByVal rowNumber As Long, _
                                          ByVal headerMap As Object)
    On Error GoTo ErrorHandler

    If Len(Trim$(ARID_GetFieldValue(worksheet, rowNumber, headerMap, "ID"))) = 0 Then
        Err.Raise vbObjectError + 10200, "ARID_DataMapper.ARID_ValidateRequiredRowFields", "ID cannot be empty at row " & CStr(rowNumber) & "."
    End If

    If Len(Trim$(ARID_GetFieldValue(worksheet, rowNumber, headerMap, "FullName"))) = 0 Then
        Err.Raise vbObjectError + 10201, "ARID_DataMapper.ARID_ValidateRequiredRowFields", "FullName cannot be empty at row " & CStr(rowNumber) & "."
    End If
    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, "ARID_DataMapper.ARID_ValidateRequiredRowFields", Err.Description
End Sub

Public Function ARID_FormatFieldValue(ByVal fieldName As String, ByVal fieldValue As String) As String
    On Error GoTo ErrorHandler

    If (StrComp(fieldName, "IssueDate", vbTextCompare) = 0 _
        Or StrComp(fieldName, "ValidUntil", vbTextCompare) = 0) _
        And IsDate(fieldValue) Then
        ARID_FormatFieldValue = Format$(CDate(fieldValue), "yyyy-mm-dd")
    Else
        ARID_FormatFieldValue = Trim$(fieldValue)
    End If
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_DataMapper.ARID_FormatFieldValue", Err.Description
End Function
