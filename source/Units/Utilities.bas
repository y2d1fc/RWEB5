Attribute VB_Name = "Utilities"
Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
    
    Dim msg As String
  
    If Not IsMissing(err_severity) Then
        Select Case err_severity
            Case 1
                msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "A fatal error has occurred.  This application will close." _
                    & vbCr & vbCr & "Error " & err_no & " from " & module_name & ": " & err_desc
                MsgBox msg, vbCritical + vbOKOnly, "Unexpected Error"
            Case Else
                msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
                MsgBox msg, vbOKOnly, "Unexpected Error"
        End Select
    Else
        msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
        MsgBox msg, vbOKOnly, "Unexpected Error"
    End If
    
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



Public Function GetDecimalSeparator() As String
   GetDecimalSeparator = Mid(Format(1.234), 2, 1)
End Function

Public Function GetThousandSeparator() As String
   Dim strDecimal As String
   strDecimal = GetDecimalSeparator()
   
   If strDecimal = "." Then
      GetThousandSeparator = ","
   Else
      GetThousandSeparator = "."
   End If
End Function
