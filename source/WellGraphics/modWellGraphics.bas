Attribute VB_Name = "modWellGraphics"
Option Explicit

Global Config As Object 'Configuration.SettingFile
Global Const Guid_Empty As String = "00000000-0000-0000-0000-000000000000"
Global gUserName As String
Global cnRweb As ADODB.Connection   ' R-Web database connection object

Public Cur_DataSource As String     ' current data source for reference lookups
Public Cur_UserSet As Long          ' current user set of  formation tops
Public Cur_DisplayUnit As String    ' column in tbl_Unit_Conversions to use for output conversion

Public WellId As String             ' Current Well ID
Public HoleId As String             ' Current Hole ID
Public sProjectName As String       ' Current Project Name
Public sWellName As String          ' Current Well name & sWellType
Public sWellType As String          ' Current Hole type
Public bWellOpen As Boolean         ' There is a current well

Public ParentHoles() As Variant     ' Array to make Parent hole data visible in a sidetrack well

Public sLocalPath As String
Public objBag As PropertyBag
Public objCurrentUser As clsLogin
Public objTextStream As Scripting.TextStream


Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
Dim Msg As String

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

    If Not (objTextStream Is Nothing) Then
        Msg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & err_no & " from " & module_name & ": " & err_desc
        objTextStream.WriteLine Msg
    End If


   Screen.MousePointer = vbDefault

  Exit Sub


End Sub

'Format a string value for SQL Server by
'enclosing in single quotes (') and replacing
'any embedded single quotes (') with two single quotes ('')
Public Function SqlChar(ByVal sTxt As String) As String

   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
         SqlChar = sTxt
      Else
         SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
      End If
   Else
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
   End If
End Function

'Format a GUID value for SQL Server by
'enclosing in single quotes (') and removing
'any leading & trailing braces {}
Public Function SqlGUID(ByVal sTxt As String) As String
    If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
        SqlGUID = sTxt
    ElseIf InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
        SqlGUID = sTxt
    Else: sTxt = Replace(sTxt, "{", "")
        SqlGUID = "'" & Replace(sTxt, "}", "") & "'"

    End If
End Function

Public Sub UpdateParentHoles()
Dim iHoles As Long, i As Long
Dim sSQL As String
Dim rs_RelatedHoles As ADODB.Recordset
Dim cu As PDSIUOM.uom
Dim fld As ADODB.Field

   On Error GoTo 0
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit

    'build array to be used for creating parent hole filter
    'ShowStatus ("Looking for related holes...")
    RWEB_Open
    iHoles = 0
    ReDim ParentHoles(1 To 5, iHoles)
    sSQL = "SELECT HoleID, ParentHoleID, ko_depth, td_drillermd, WellType,Sidetrack From tblSideTrack"

    Set rs_RelatedHoles = New ADODB.Recordset

    rs_RelatedHoles.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_RelatedHoles.ActiveConnection = Nothing
    RWEB_Close

    If rs_RelatedHoles.RecordCount > 0 Then
        rs_RelatedHoles.MoveFirst
        If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
            rs_RelatedHoles.Find "HoleId =" & SqlGUID(HoleId)
        Else
            rs_RelatedHoles.Find "HoleId =" & SqlChar(HoleId)
        End If

        Do While True
            If rs_RelatedHoles.EOF Then Exit Do

            If Not IsNull(rs_RelatedHoles!ParentHoleID) Then
                iHoles = iHoles + 1
                ReDim Preserve ParentHoles(1 To 5, iHoles)
                ParentHoles(1, iHoles) = rs_RelatedHoles!ParentHoleID & ""
                Set fld = rs_RelatedHoles.Fields("KO_Depth")
                ParentHoles(2, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.value)
                ParentHoles(3, iHoles) = rs_RelatedHoles!HoleId
                Set fld = rs_RelatedHoles.Fields("td_drillermd")
                ParentHoles(4, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.value)
                ParentHoles(5, iHoles) = rs_RelatedHoles!WellType
                rs_RelatedHoles.MoveFirst
                rs_RelatedHoles.Find "HoleID = " & SqlChar(ParentHoles(1, iHoles))

                If rs_RelatedHoles.EOF Then Exit Do

                'This only occurs if Sidetrack linked to itself
                If rs_RelatedHoles.Fields("ParentHoleID").value = rs_RelatedHoles.Fields("HoleID") Then
                     Exit Do
                End If
            Else
                    Exit Do
            End If
        Loop
        rs_RelatedHoles.Close
        Set rs_RelatedHoles = Nothing
    End If

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, "Main.UpdateParentHoles"
    Resume Next 'exit_sub

End Sub


Public Sub RWEB_Open()
    If cnRweb.State <> adStateOpen Then
        cnRweb.Open
    End If
End Sub


Public Sub RWEB_Close()
On Error Resume Next
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If
End Sub


Public Sub ReleaseObject(obj)
   If Not (obj Is Nothing) Then
      Set obj = Nothing
   End If
End Sub

Public Sub FontFormControls(ByVal oForm As Object)
Dim oCtrl As VB.Control
Dim oGridCtrl As Object 'TrueDBGrid80.TDBGrid
Dim oDropDown As Object 'TDBDropDown
Dim oOLEDropDown As Object 'TrueOleDBGrid80.TDBDropDown
Dim oStyle As Object 'TrueDBGrid80.Style
Dim oColumn As Object 'TrueDBGrid80.Column

   On Error Resume Next
   oForm.FontName = "Tahoma"

   On Error GoTo err_handler

   For Each oCtrl In oForm.Controls

      Select Case TypeName(oCtrl)

         Case "TDBGrid"
            Set oGridCtrl = oCtrl
            oGridCtrl.Font.Name = "Tahoma"
            For Each oStyle In oGridCtrl.Styles
               oStyle.Font.Name = "Tahoma"
               If oStyle.Name = "Heading" Then
                  oStyle.Font.Bold = False
               End If
            Next

            With oGridCtrl.Splits(0)
               .CaptionStyle.Font.Name = "Tahoma"
               .EditorStyle.Font.Name = "Tahoma"
               .EvenRowStyle.Font.Name = "Tahoma"
               .Font.Name = "Tahoma"
               .FooterFont.Name = "Tahoma"
               .FooterStyle.Font.Name = "Tahoma"
               .HeadFont.Name = "Tahoma"
               .HeadFont.Bold = False

               .HeadingStyle.Font.Name = "Tahoma"
               .HeadingStyle.Font.Bold = False
               .HighlightRowStyle.Font.Name = "Tahoma"
               .InactiveStyle.Font.Name = "Tahoma"
               .OddRowStyle.Font.Name = "Tahoma"
               .SelectedStyle.Font.Name = "Tahoma"
               .Style.Font.Name = "Tahoma"

               For Each oColumn In .Columns
                  With oColumn
                     'oColumn.CaptionStyle.Font.Name = "Tahoma"
                     .EditorStyle.Font.Name = "Tahoma"
                     'oColumn.EvenRowStyle.Font.Name = "Tahoma"
                     .Font.Name = "Tahoma"
                     .FooterFont.Name = "Tahoma"
                     .FooterStyle.Font.Name = "Tahoma"
                     .HeadFont.Name = "Tahoma"
                     .HeadFont.Bold = False
                     .HeadingStyle.Font.Name = "Tahoma"
                     .HeadingStyle.Font.Bold = False
                     'oColumn.HighlightRowStyle.Font.Name = "Tahoma"
                     'oColumn.InactiveStyle.Font.Name = "Tahoma"
                     'oColumn.OddRowStyle.Font.Name = "Tahoma"
                     'oColumn.SelectedStyle.Font.Name = "Tahoma"
                     .Style.Font.Name = "Tahoma"
                  End With
               Next
            End With

            With oGridCtrl
               .CaptionStyle.Font.Name = "Tahoma"
               .EditorStyle.Font.Name = "Tahoma"
               .EvenRowStyle.Font.Name = "Tahoma"
               .Font.Name = "Tahoma"
               .FooterFont.Name = "Tahoma"
               .FooterStyle.Font.Name = "Tahoma"
               .HeadFont.Name = "Tahoma"
               .HeadFont.Bold = False
               .HeadingStyle.Font.Name = "Tahoma"
               .HeadingStyle.Font.Bold = False
               .HighlightRowStyle.Font.Name = "Tahoma"
               .InactiveStyle.Font.Name = "Tahoma"
               .OddRowStyle.Font.Name = "Tahoma"
               .SelectedStyle.Font.Name = "Tahoma"
               .Style.Font.Name = "Tahoma"
            End With

         Case "TDBDropDown"
            On Error Resume Next
            Set oDropDown = oCtrl
            If Err.Number = 0 Then
               oDropDown.Font.Name = "Tahoma"

               For Each oStyle In oDropDown.Styles
                  oStyle.Font.Name = "Tahoma"
               Next
               With oDropDown
                  .EvenRowStyle.Font.Name = "Tahoma"
                  .Font.Name = "Tahoma"
                  .FooterFont.Name = "Tahoma"
                  .FooterStyle.Font.Name = "Tahoma"
                  .HeadFont.Name = "Tahoma"
                  .HeadingStyle.Font.Name = "Tahoma"
                  .HighlightRowStyle.Font.Name = "Tahoma"
                  'oDropDown.InactiveStyle.Font.Name = "Tahoma"
                  .OddRowStyle.Font.Name = "Tahoma"
                  'oDropDown.SelectedStyle.Font.Name = "Tahoma"
                  .Style.Font.Name = "Tahoma"
               End With
            Else
               Set oOLEDropDown = oCtrl
               oDropDown.Font.Name = "Tahoma"

               For Each oStyle In oDropDown.Styles
                  oStyle.Font.Name = "Tahoma"
               Next
               With oDropDown
                  .EvenRowStyle.Font.Name = "Tahoma"
                  .Font.Name = "Tahoma"
                  .FooterFont.Name = "Tahoma"
                  .FooterStyle.Font.Name = "Tahoma"
                  .HeadFont.Name = "Tahoma"
                  .HeadingStyle.Font.Name = "Tahoma"
                  .HighlightRowStyle.Font.Name = "Tahoma"
                  'oDropDown.InactiveStyle.Font.Name = "Tahoma"
                  .OddRowStyle.Font.Name = "Tahoma"
                  'oDropDown.SelectedStyle.Font.Name = "Tahoma"
                  .Style.Font.Name = "Tahoma"
               End With
            End If

         Case "Frame", "TextBox", "ComboBox", "Label", "PictureBox", "CommandButton", "OptionButton", "CheckBox"
            oCtrl.FontName = "Tahoma"

         Case "RichTextBox"
            oCtrl.SelFontName = "Tahoma"

         Case "MaskEdBox"
            oCtrl.Font.Name = "Tahoma"
         Case "TreeView", "StatusBar"
            oCtrl.Font.Name = "Tahoma"
         Case "DTPicker"
               'oCtrl.Enabled = False
               oCtrl.Font.Name = "Tahoma"
         Case "SSTab", "Toolbar", "CommonDialog", "CoolBar", "ImageList", "Timer", "Menu"
               'Do nothing

         Case Else

            If TypeName(oCtrl) = "TDBGrid" Then
            ElseIf TypeName(oCtrl) = "ProgressBar" Or TypeName(oCtrl) = "Line" Or TypeName(oCtrl) = "Animation" Then
               'Do nothing
            ElseIf TypeName(oCtrl) = "PDSIGraph" Or TypeName(oCtrl) = "Image" Or TypeName(oCtrl) = "VScrollBar" Or TypeName(oCtrl) = "UpDown" Then
               'Do nothing
            ElseIf TypeName(oCtrl) = "ListView" Or TypeName(oCtrl) = "ListBox" Or TypeName(oCtrl) = "FileListBox" Or TypeName(oCtrl) = "MonthView" Then
               oCtrl.Font.Name = "Tahoma"
            ElseIf TypeName(oCtrl) = "Shape" Then
               'Do nothing
            Else
               Debug.Print TypeName(oCtrl), oCtrl.Name
               oCtrl.Font = "Tahoma"
               oCtrl.FontName = "Tahoma"
            End If
      End Select
   Next

exit_sub:
   Exit Sub

err_handler:
   Resume Next
   Resume exit_sub
Resume

End Sub

Public Sub Initialize()
    ReDim ParentHoles(1 To 5, 0)
    
    If cnRweb Is Nothing Then
        Set cnRweb = New ADODB.Connection
        cnRweb.CursorLocation = adUseClient
    End If
End Sub
