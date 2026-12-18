Attribute VB_Name = "modMain"
Option Explicit

Public Const DEBUG_ON As Boolean = False

Public Const abs_start = 1
Public MaxRow As Long
Public MaxCol As Integer
Public blnExitErrorLoop As Boolean

Global IsExpress As Boolean

Public cnRweb As ADODB.Connection

' ## Used by various forms that make use of the frmSelectWell form
Public strSelectedWell As String
Public strSelectedWellID As String
Public blnSelectedWellSuccess As Boolean

Public Sub RWEB_Close()
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If
End Sub


Public Sub RWEB_Open()
    If cnRweb.State <> adStateOpen Then
        cnRweb.Open
    End If
End Sub


'Format a string value for SQL Server by
'enclosing in single quotes (') and replacing
'any embedded single quotes (') with two single quotes ('')
Public Function SqlChar(ByVal sTxt As String) As String
    
'   'If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
'      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
'         SqlChar = sTxt
'      Else
'         SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
'      End If
'   Else
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
'   End If
End Function

Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
Dim Msg As String
Static intErrorMsgCount As Integer
Dim boxResult As VbMsgBoxResult

    intErrorMsgCount = intErrorMsgCount + 1
    If intErrorMsgCount = 6 Then
        boxResult = MsgBox("R-WEB has detected several error messages have occurred. " _
        & vbCrLf _
        & "Do you want to try exiting this loop?", _
        vbQuestion + vbYesNo, "Multiple Error Messages")
        If boxResult = vbNo Then intErrorMsgCount = 0
        If boxResult = vbYes Then
            blnExitErrorLoop = True
            intErrorMsgCount = 0
            Exit Sub
        End If
    End If
    
    
    If Not intErrorMsgCount > 5 Then
        If Not IsMissing(err_severity) Then
            Select Case err_severity
                Case 1
                    Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "A fatal error has occurred.  This application will close." _
                        & vbCr & vbCr & "Error " & err_no & " from " & module_name & ": " & err_desc
                    MsgBox Msg, vbCritical + vbOKOnly, "Unexpected Error"
                Case Else
                    Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
                    MsgBox Msg, vbOKOnly, "Unexpected Error"
            End Select
        Else
            Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
            MsgBox Msg, vbOKOnly, "Unexpected Error"
        End If
    End If
    
    App.LogEvent Now() & " Error: " & err_no & " from " & module_name & ": " & err_desc
'    If Not (objTextStream Is Nothing) Then
'        Msg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & err_no & " from " & module_name & ": " & err_desc
'        objTextStream.WriteLine Msg
'    End If
    
    
   Screen.MousePointer = vbDefault

  Exit Sub
  
  
End Sub




Public Function MakeBookmark(Index As Long) As Variant

' This support function is used only by the tdbgrid
' support functions. It is not used directly by the
' unbound events. It is a good idea to create a
' MakeBookmark function such that all bookmarks can be
' created in the same way. Thus the method by which
' bookmarks are created is consistent and easy to
' modify. This function creates a bookmark when given
' an array row index.

' Since we have data stored in an array, we will just
' use the array index as our bookmark. We will convert

' it to a string first, using the CStr function.
     
    MakeBookmark = CStr(Index)
End Function


Public Function GetRelativeBookmark(Bookmark As Variant, OffSet As Long) As Variant
' GetRelativeBookmark is used to get a bookmark for a
' row that is a specified number of rows away from the
' given row. Offset specifies the number of rows to
' move. A positive Offset indicates that the desired
' row is after the one referred to by Bookmark, and a
' negative Offset means it is before the one referred
' to by Bookmark.
    
    Dim Index As Long
    
' Compute the row index for the desired row
    Index = IndexFromBookmark(Bookmark, OffSet)

    If Index < abs_start Or Index >= MaxRow + abs_start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(Index)
    End If
End Function

Public Function IndexFromBookmark(Bookmark As Variant, OffSet As Long) As Long
' This support function is used only by the remaining
' (tdbg) support functions. It is not used directly by the
' unbound events.

' IndexFromBookmark computes the row index that
' corresponds to a row that is (Offset) rows from the
' row specified by the Bookmark parameter. For example,
' if Bookmark refers to the index 50 of the dataset
' array and Offset = -10, then IndexFromBookmark will
' return 50 + (-10), or 40. Thus to get the index of

' the row specified by the bookmark itself, call
' IndexFromBookmark with an Offset of 0. If the given
' Bookmark is Null, it refers to BOF or EOF. If
' Offset < 0, the grid is requesting rows before the
' row specified by Bookmark, and so we must be at EOF
' because prior rows do not exist for BOF. Conversely,
' if Offset > 0, we are at BOF.
    
    Dim Index As Long
    
    If IsNull(Bookmark) Then
        If OffSet < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            Index = MaxRow + OffSet + abs_start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            Index = -1 + OffSet + abs_start
        End If
    Else
        ' Convert string to long integer
        Index = Val(Bookmark) + OffSet
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If Index >= abs_start And Index < MaxRow + abs_start Then
       IndexFromBookmark = Index
    Else
       IndexFromBookmark = -9999
    End If
End Function


