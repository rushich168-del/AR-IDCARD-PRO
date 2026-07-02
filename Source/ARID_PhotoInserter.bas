Attribute VB_Name = "ARID_PhotoInserter"
Option Explicit

' =============================================================================
' AR-IDCARD-PRO Photo Inserter
' -----------------------------------------------------------------------------
' Product-specific photo insertion logic for the <<PHOTO>> marker.
' =============================================================================

Private Const PHOTO_MARKER As String = "<<PHOTO>>"

Public Function ARID_InsertPhoto(ByVal wordDocument As Object, _
                                 ByVal photoPath As String) As Boolean
    On Error GoTo ErrorHandler

    Dim photoRange As Object
    Dim insertedPhoto As Object

    If wordDocument Is Nothing Then
        Err.Raise vbObjectError + 10100, "ARID_PhotoInserter.ARID_InsertPhoto", "Word document object cannot be Nothing."
    End If

    Set photoRange = ARID_FindPhotoMarker(wordDocument)
    If photoRange Is Nothing Then
        ARID_InsertPhoto = False
        Exit Function
    End If

    If Len(Trim$(photoPath)) = 0 Or Not File_FileExists(photoPath) Then
        photoRange.Text = "Photo not available"
        ARID_InsertPhoto = False
        Exit Function
    End If

    photoRange.Text = ""
    Set insertedPhoto = photoRange.InlineShapes.AddPicture(photoPath, False, True)
    insertedPhoto.LockAspectRatio = True
    insertedPhoto.Height = 90

    ARID_InsertPhoto = True
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_PhotoInserter.ARID_InsertPhoto", Err.Description
End Function

Private Function ARID_FindPhotoMarker(ByVal wordDocument As Object) As Object
    On Error GoTo ErrorHandler

    Dim searchRange As Object

    Set searchRange = wordDocument.Content
    With searchRange.Find
        .ClearFormatting
        .Text = PHOTO_MARKER
        .Forward = True
        .Wrap = 0
        .Format = False
        .MatchCase = False
        If .Execute Then
            Set ARID_FindPhotoMarker = searchRange
        Else
            Set ARID_FindPhotoMarker = Nothing
        End If
    End With
    Exit Function

ErrorHandler:
    Err.Raise Err.Number, "ARID_PhotoInserter.ARID_FindPhotoMarker", Err.Description
End Function
