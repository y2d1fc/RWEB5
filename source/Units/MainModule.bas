Attribute VB_Name = "MainModule"
Option Explicit





Sub main()

  
  Const General_User = 4              ' read-only access
  Const Admin_User = 1                ' can set passwords but no other access
  Const WellSite_User = 3             ' read and write, except reference and passwords
  Const Ops_User = 2                  ' read and write, except passwords
  Const Programmer = 99               ' programmer access
  
  Dim Sec_Level As Integer
  Dim sMsg As String
  Dim strConn As String
  Dim dField As String
  
' Get database connection string.
  App.Title = "R-Web SQL"
  OpenSettingsRS
  strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
  If strConn = "" Then
     sMsg = "There is no connection established for the R-Web database."
     MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
     CloseSettingsRS
     Exit Sub
  End If
  
' Get current output units display setting
  dField = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
  If dField = "" Then
    dField = "MetricUnits_Id"
    UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", dField
    SaveSettingsRS
  End If
  
  CloseSettingsRS
  
  Sec_Level = Ops_User 'Programmer
  
  Load frmSetCategoryUnits
  With frmSetCategoryUnits
    .dField = dField
    .strConn = strConn
    .bProgrammer = (Sec_Level = Programmer)
    .Initialise
    .RefetchData
    .Show vbModal
    
  End With
  
  
End Sub

Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
    
    Dim msg As String
  
    If Not IsMissing(err_severity) Then
        Select Case err_severity
            Case 1
                msg = "Please contact Stenning.  A fatal error has occurred.  This application will close." _
                    & vbCr & vbCr & "Error " & err_no & " from " & module_name & ": " & err_desc
                MsgBox msg, vbCritical + vbOKOnly, "Unexpected Error"
            Case Else
                msg = "Please contact Stenning.  Error " & err_no & " from " & module_name & ": " & err_desc
                MsgBox msg, vbOKOnly, "Unexpected Error"
        End Select
    Else
        msg = "Please contact Stenning.  Error " & err_no & " from " & module_name & ": " & err_desc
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
