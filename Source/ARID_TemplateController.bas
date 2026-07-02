Attribute VB_Name = "ARID_TemplateController"
Option Explicit

' =============================================================================
' AR-IDCARD-PRO Template Controller
' -----------------------------------------------------------------------------
' Product-specific template rules.
'
' Future AR-CORE services:
' - WordEngine for template document creation
' - PlaceholderEngine for text replacement
'
' v1.0 scope:
' - Front-side ID card layout only
' - One card per generated DOCX/PDF
' =============================================================================

Public Function ARID_IsFrontSideOnly() As Boolean
    ARID_IsFrontSideOnly = True
End Function

Public Function ARID_IsSupportedPhotoExtension(ByVal fileName As String) As Boolean
    On Error GoTo ErrorHandler

    Dim extensionText As String
    Dim dotPosition As Long

    dotPosition = InStrRev(fileName, ".")
    If dotPosition = 0 Then
        ARID_IsSupportedPhotoExtension = False
        Exit Function
    End If

    extensionText = LCase$(Mid$(fileName, dotPosition + 1))
    ARID_IsSupportedPhotoExtension = (extensionText = "jpg" Or extensionText = "jpeg" Or extensionText = "png")
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_TemplateController.ARID_IsSupportedPhotoExtension", Err.Description
End Function
