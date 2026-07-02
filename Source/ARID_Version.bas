Attribute VB_Name = "ARID_Version"
Option Explicit

' =============================================================================
' AR-IDCARD-PRO Version
' -----------------------------------------------------------------------------
' Product-specific version metadata.
' =============================================================================

Public Const ARID_VERSION_PRODUCT_NAME As String = "AR-IDCARD-PRO"
Public Const ARID_VERSION_NUMBER As String = "v1.0"
Public Const ARID_RELEASE_CHANNEL As String = "stable"

Public Function ARID_GetVersionInfo() As String
    ARID_GetVersionInfo = ARID_VERSION_PRODUCT_NAME & " " & ARID_VERSION_NUMBER & " (" & ARID_RELEASE_CHANNEL & ")"
End Function
