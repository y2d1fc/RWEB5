Attribute VB_Name = "modLogError"
Option Explicit

Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
Dim Msg As String
  
'   If bSplashVisible Then
'      Call SetWindowPos(frmSplash.hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
'      frmSplash.ZOrder
'   End If
   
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
    
'    If Not (objTextStream Is Nothing) Then
'        Msg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & err_no & " from " & module_name & ": " & err_desc
'        objTextStream.WriteLine Msg
'    End If
    
'   If bSplashVisible Then
'      Call SetWindowPos(frmSplash.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
'   End If
    
   Screen.MousePointer = vbDefault

  Exit Sub
  
  
End Sub

