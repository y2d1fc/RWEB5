VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmImportDefinition 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Wizard"
   ClientHeight    =   5610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8490
   Icon            =   "frmImportDefinition.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtFirstData 
      Height          =   315
      Left            =   2220
      TabIndex        =   17
      Text            =   "3"
      Top             =   2340
      Width           =   945
   End
   Begin VB.TextBox txtUnitsLine 
      Height          =   315
      Left            =   2220
      TabIndex        =   16
      Text            =   "2"
      Top             =   2040
      Width           =   945
   End
   Begin VB.TextBox txtHeaderLine 
      Height          =   315
      Left            =   2220
      TabIndex        =   15
      Text            =   "1"
      Top             =   1740
      Width           =   945
   End
   Begin VB.PictureBox Picture1 
      Height          =   2145
      Left            =   270
      ScaleHeight     =   2085
      ScaleWidth      =   7665
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   2790
      Width           =   7725
      Begin MSFlexGridLib.MSFlexGrid flxPreview 
         Height          =   1875
         Left            =   0
         TabIndex        =   14
         Top             =   0
         Width           =   3945
         _ExtentX        =   6959
         _ExtentY        =   3307
         _Version        =   393216
         ForeColorFixed  =   -2147483640
         BackColorSel    =   12582912
         BackColorBkg    =   -2147483644
         GridColor       =   -2147483640
         GridColorFixed  =   -2147483640
         BorderStyle     =   0
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Frame fraDelimiter 
      Caption         =   "Choose the delimiter that seperates your fields:"
      Height          =   585
      Left            =   270
      TabIndex        =   6
      Top             =   1050
      Width           =   6615
      Begin VB.TextBox txtOther 
         Height          =   285
         Left            =   6000
         MaxLength       =   3
         TabIndex        =   12
         Top             =   225
         Width           =   330
      End
      Begin VB.OptionButton optDelimiter 
         Caption         =   "&Other"
         Height          =   195
         Index           =   4
         Left            =   5160
         TabIndex        =   11
         Top             =   255
         Width           =   735
      End
      Begin VB.OptionButton optDelimiter 
         Caption         =   "&Space"
         Height          =   195
         Index           =   3
         Left            =   3960
         TabIndex        =   10
         Top             =   255
         Width           =   855
      End
      Begin VB.OptionButton optDelimiter 
         Caption         =   "&Comma"
         Height          =   195
         Index           =   2
         Left            =   2760
         TabIndex        =   9
         Top             =   255
         Width           =   855
      End
      Begin VB.OptionButton optDelimiter 
         Caption         =   "S&emicolon"
         Height          =   195
         Index           =   1
         Left            =   1320
         TabIndex        =   8
         Top             =   255
         Width           =   1095
      End
      Begin VB.OptionButton optDelimiter 
         Caption         =   "&Tab"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   255
         Value           =   -1  'True
         Width           =   615
      End
   End
   Begin VB.PictureBox picInfo 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   885
      Left            =   0
      ScaleHeight     =   885
      ScaleWidth      =   8490
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Specify delimiter and positional information of the import data file."
         Height          =   195
         Left            =   690
         TabIndex        =   5
         Top             =   420
         Width           =   4530
      End
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Specify Import Data Layout"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   4
         Top             =   180
         Width           =   2325
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   2160
      TabIndex        =   2
      Top             =   5070
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   1050
      TabIndex        =   1
      Top             =   5070
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   3450
      TabIndex        =   0
      Top             =   5070
      Width           =   1125
   End
   Begin VB.Label Label4 
      Caption         =   "First Data Line"
      Height          =   345
      Left            =   270
      TabIndex        =   20
      Top             =   2340
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "Units Line"
      Height          =   345
      Left            =   270
      TabIndex        =   19
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Column Header Line"
      Height          =   345
      Left            =   270
      TabIndex        =   18
      Top             =   1740
      Width           =   1575
   End
End
Attribute VB_Name = "frmImportDefinition"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIImport.StdFunctions

Private intIndex As Long
Private strDelimiter As String
Private FileName As String

Private Sub cmdBack_Click()
StdFuncs.TraceMsg "--Data Layout <Back>"
   If IsNumeric(txtHeaderLine.Text) Then
      StdFuncs.LineNoHeader = CLng(txtHeaderLine.Text)
   End If
   If IsNumeric(txtUnitsLine.Text) Then
      StdFuncs.LineNoUnit = CLng(txtUnitsLine.Text)
   End If
   If IsNumeric(txtFirstData.Text) Then
      StdFuncs.LineNoData = CLng(txtFirstData.Text)
   End If
   
   If optDelimiter(0).Value = True Then
      StdFuncs.DelimChar = Chr$(9)
   ElseIf optDelimiter(1).Value = True Then
      StdFuncs.DelimChar = ";"
   ElseIf optDelimiter(2).Value = True Then
      StdFuncs.DelimChar = ","
   ElseIf optDelimiter(3).Value = True Then
      StdFuncs.DelimChar = " "
   ElseIf optDelimiter(4).Value = True Then
      StdFuncs.DelimChar = txtOther.Text
   End If
   
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
StdFuncs.TraceMsg "--Data Layout <Click>"
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim lHeaderLine As Long
Dim lUnitsLine As Long
Dim lDataLine As Long
Dim lCurLine As Long

Dim bHaveHeader As Boolean
Dim bHaveUnits As Boolean
Dim sHeader As String
Dim sTxt As String
Dim sUnits As String
Dim sArray() As String
Dim lVar As Long

Dim lErr As Long
Dim sErr As String
   
   On Error GoTo err_handler

StdFuncs.TraceMsg "--Data Layout <Next>"

   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(StdFuncs.ImportFileName, ForReading)

   'Grab the column definitions
   Set colCurveMNEM = New Collection
   Set colCurveUNIT = New Collection
   
   If IsNumeric(txtHeaderLine.Text) Then
      lHeaderLine = CLng(txtHeaderLine.Text)
   End If
   If IsNumeric(txtUnitsLine.Text) Then
      lUnitsLine = CLng(txtUnitsLine.Text)
   End If
   If IsNumeric(txtFirstData.Text) Then
      lDataLine = CLng(txtFirstData.Text)
   End If
   
   If (lHeaderLine <= 0) Or (lUnitsLine <= 0) Or (lDataLine <= 0) Then
      MsgBox "Import file must have a Header line and a Units line and a First Data line set.", vbExclamation ', "Import File Format"
      'Screen.MousePointer = vbDefault
      Exit Sub
   End If
   
   bHaveHeader = False
   bHaveUnits = False
   
   
   'Skip Header
   'Do While lCurLine < lHeader And Not (oTS.AtEndOfStream)
   Do While (Not oTS.AtEndOfStream) And Not ((bHaveHeader = True) And (bHaveUnits = True))
      sTxt = oTS.ReadLine
      lCurLine = lCurLine + 1
      
      If lHeaderLine = lCurLine Then
         sHeader = sTxt
         bHaveHeader = True
      End If
   
      If lUnitsLine = lCurLine Then
         sUnits = sTxt
         bHaveUnits = True
      End If
   Loop
   
   
   'Column headings
   If Not bHaveHeader Then
      MsgBox "Header line not found in Import file", vbExclamation ', "Import File Format"
      'Screen.MousePointer = vbDefault
      Exit Sub
   Else
      sArray = Split(sHeader, strDelimiter)
      For lVar = 0 To UBound(sArray)
         colCurveMNEM.Add sArray(lVar)
      Next
   End If
   
   'Column units
   If Not bHaveUnits Then
      MsgBox "Units line not found in Import file", vbExclamation ', "Import File Format"
      'Screen.MousePointer = vbDefault
      Exit Sub
   Else
      sArray = Split(sUnits, strDelimiter)
      For lVar = 0 To UBound(sArray)
         colCurveUNIT.Add sArray(lVar)
      Next
   End If
      
   StdFuncs.LineNoHeader = lHeaderLine
   StdFuncs.LineNoUnit = lUnitsLine
   StdFuncs.LineNoData = lDataLine
   
   If optDelimiter(0).Value = True Then
      StdFuncs.DelimChar = Chr$(9)
   ElseIf optDelimiter(1).Value = True Then
      StdFuncs.DelimChar = ";"
   ElseIf optDelimiter(2).Value = True Then
      StdFuncs.DelimChar = ","
   ElseIf optDelimiter(3).Value = True Then
      StdFuncs.DelimChar = " "
   ElseIf optDelimiter(4).Value = True Then
      StdFuncs.DelimChar = txtOther.Text
   End If
   
   State = wzNext
   Unload Me

exit_sub:
   Exit Sub
   
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   LogError lErr, sErr, App.EXEName & "\" & Me.Name & ".cmdNext_Click()"
   Resume exit_sub
Resume

End Sub


Private Sub Form_Load()
Dim lErr As Long
Dim sErr As String
   
   On Error GoTo err_handler
StdFuncs.TraceMsg "--Data Layout form loading"
   
   Me.AutoRedraw = True
   
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth, picInfo.Top + picInfo.Height + Screen.TwipsPerPixelY), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth - Screen.TwipsPerPixelX, picInfo.Top + picInfo.Height), vb3DShadow
   
   cmdCancel.Top = Me.ScaleHeight - cmdCancel.Height - (Screen.TwipsPerPixelY * 10)
   cmdCancel.Left = Me.ScaleWidth - cmdCancel.Width - (Screen.TwipsPerPixelX * 10)
   
   cmdNext.Left = cmdCancel.Left - cmdNext.Width - (Screen.TwipsPerPixelX * 10)
   cmdNext.Top = cmdCancel.Top
   
   cmdBack.Left = cmdNext.Left - cmdBack.Width
   cmdBack.Top = cmdCancel.Top
  
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 13))-(Me.ScaleWidth, cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 14))-(Me.ScaleWidth - (Screen.TwipsPerPixelX * 1), cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DShadow
   
   cmdNext.Enabled = False
   State = wzCancel

   fraDelimiter.Left = (Screen.TwipsPerPixelX * 8)
   fraDelimiter.Width = Me.ScaleWidth - ((Screen.TwipsPerPixelX * 8) * 2)
   fraDelimiter.Top = (picInfo.Top + picInfo.Height) + (Screen.TwipsPerPixelY * 4)
   
   txtHeaderLine.Top = (fraDelimiter.Top + fraDelimiter.Height) + (Screen.TwipsPerPixelY * 6)
   txtUnitsLine.Top = txtHeaderLine.Top + txtHeaderLine.Height
   txtFirstData.Top = txtUnitsLine.Top + txtUnitsLine.Height
   
   Picture1.Left = (Screen.TwipsPerPixelX * 8)
   Picture1.Width = Me.ScaleWidth - ((Screen.TwipsPerPixelX * 8) * 2)
   'Picture1.Top = (fraDelimiter.Top + fraDelimiter.Height) + (Screen.TwipsPerPixelY * 6)
   Picture1.Top = txtFirstData.Top + txtFirstData.Height + (Screen.TwipsPerPixelY * 6)
   Picture1.Height = cmdCancel.Top - (Screen.TwipsPerPixelY * 13) - (Screen.TwipsPerPixelY * 8) - Picture1.Top
   
   With Picture1
      flxPreview.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight
   End With

   txtHeaderLine.Text = CStr(StdFuncs.LineNoHeader)
   txtUnitsLine.Text = CStr(StdFuncs.LineNoUnit)
   txtFirstData.Text = CStr(StdFuncs.LineNoData)
   
   If StdFuncs.DelimChar = Chr$(9) Then
      optDelimiter(0).Value = True 'Tab
      Call optDelimiter_Click(0)
   ElseIf StdFuncs.DelimChar = ";" Then
      optDelimiter(1).Value = True
      'Call optDelimiter_Click(1)  'Semi-colon
   ElseIf StdFuncs.DelimChar = "," Then
      optDelimiter(2).Value = True  'Comma
   ElseIf StdFuncs.DelimChar = " " Then
      optDelimiter(3).Value = True 'Space
   Else
      optDelimiter(4).Value = True 'Other
      txtOther.Text = StdFuncs.DelimChar
      'Call txtOther_Change
   End If

StdFuncs.TraceMsg "--Data Layout form loaded"

exit_sub:
   Exit Sub
   
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   LogError lErr, sErr, App.EXEName & "\" & Me.Name & ".Form_Load()"
   Resume exit_sub
Resume

End Sub


Private Sub optDelimiter_Click(Index As Integer)
StdFuncs.TraceMsg "----optDelimiter_Click(" & Index & ")"
   intIndex = Index
   Select Case Index
      Case 0
         PreviewASCII vbTab
      Case 1
         PreviewASCII ";"
      Case 2
         PreviewASCII ","
      Case 3
         PreviewASCII " "
      Case 4
         On Error Resume Next
         txtOther.SetFocus
   End Select
StdFuncs.TraceMsg "----optDelimiter_Click() finished"

End Sub


Private Sub PreviewASCII(Delimiter As String)
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim lRow As Long
Dim sTxt As String
Dim sArray() As String
Dim nCols As Long
Dim nLineCols As Long
Dim lVar As Long

Dim iStart As Long
Dim iOfs As Long
Dim sBuf As String
Dim colLineData As Collection
Dim sColBuf As String

Dim lErr As Long
Dim sErr As String

   On Error GoTo err_handler
StdFuncs.TraceMsg "----PreviewASCII()"
   
   strDelimiter = Delimiter
   Set oFS = New Scripting.FileSystemObject
StdFuncs.TraceMsg "------Pre Process"
   Set oTS = oFS.OpenTextFile(StdFuncs.ImportFileName, ForReading, , TristateFalse)

   'Pre Process
StdFuncs.TraceMsg "------Process opened file"
   lRow = 0
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      
      If Delimiter <> " " Then
         sArray = Split(sTxt, Delimiter)
         
         nLineCols = UBound(sArray) + 1
      Else
         Set colLineData = New Collection
         
         sBuf = sTxt
         iStart = 1
         iOfs = InStr(iStart, sBuf, Delimiter)
         Do While iOfs > 0
            If iOfs > 0 Then
               If Delimiter = " " Then
                  Do While iOfs = iStart
                     iStart = iStart + 1
                     iOfs = InStr(iStart, sBuf, Delimiter)
                  Loop
               End If
               If iOfs > 0 Then
                  sColBuf = Mid$(sBuf, 1, iOfs - 1)
                  sBuf = Mid$(sBuf, iOfs + 1)
               Else
                  sColBuf = sBuf    'Last column   (space delimitered)
                  sBuf = ""
               End If
            Else
               sColBuf = sBuf       'Last column   (delimitered)
               sBuf = ""
            End If
            colLineData.Add Trim$(sColBuf)
            
            iStart = 1
            iOfs = InStr(iStart, sBuf, Delimiter)
         Loop
   
         If sBuf <> "" Then
            sColBuf = sBuf
            sBuf = ""
            colLineData.Add Trim$(sColBuf)
         End If
         nLineCols = colLineData.Count
      End If
      
      If nLineCols > nCols Then
         nCols = nLineCols
      End If
      
      
      lRow = lRow + 1
      
      If lRow >= 150 Then
         Exit Do
      End If
   Loop
   
StdFuncs.TraceMsg "------ncols: " & nCols
   
   flxPreview.Cols = nCols + 1
   flxPreview.FixedCols = 1
   flxPreview.ColWidth(0) = (Screen.TwipsPerPixelX * 21)
   flxPreview.Rows = 1
   flxPreview.Row = 0
   For lVar = 1 To nCols  '- 1
      flxPreview.Col = lVar
      flxPreview.Text = "Field" & Format$(lVar, "0")
   Next
   
   
StdFuncs.TraceMsg "------Process"
   Set oTS = oFS.OpenTextFile(StdFuncs.ImportFileName, ForReading)
StdFuncs.TraceMsg "------Process opened file"

   lRow = 0
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
'If lRow > 92 Then
'   Stop
'End If
      If Delimiter <> " " Then
         sArray = Split(sTxt, Delimiter)
         
         nLineCols = UBound(sArray) + 1
'''''''''''''''
      Else
         Set colLineData = New Collection
         
         sBuf = sTxt
         iStart = 1
         iOfs = InStr(iStart, sBuf, Delimiter)
         Do While iOfs > 0
            If iOfs > 0 Then
               If Delimiter = " " Then
                  Do While iOfs = iStart
                     iStart = iStart + 1
                     iOfs = InStr(iStart, sBuf, Delimiter)
                  Loop
               End If
               If iOfs > 0 Then
                  sColBuf = Mid$(sBuf, 1, iOfs - 1)
                  sBuf = Mid$(sBuf, iOfs + 1)
               Else
                  sColBuf = sBuf    'Last column   (space delimitered)
                  sBuf = ""
               End If
            Else
               sColBuf = sBuf       'Last column   (delimitered)
               sBuf = ""
            End If
            colLineData.Add Trim$(sColBuf)
            
            iStart = 1
            iOfs = InStr(iStart, sBuf, Delimiter)
         Loop
   
         If sBuf <> "" Then
            sColBuf = sBuf
            sBuf = ""
            colLineData.Add Trim$(sColBuf)
         End If
      End If
'''''''''''''''
      
      flxPreview.Rows = flxPreview.Rows + 1  'Add a row
      flxPreview.Row = flxPreview.Rows - 1   'Point to last row
      flxPreview.Col = 0
      flxPreview.Text = flxPreview.Row
      If Delimiter <> " " Then
         For lVar = 0 To nLineCols - 1
            flxPreview.Col = lVar + 1
            flxPreview.Text = sArray(lVar)
         Next
      Else
         For lVar = 1 To colLineData.Count
            flxPreview.Col = lVar
            flxPreview.Text = colLineData(lVar)
         Next
      End If
      
      lRow = lRow + 1
      
      If lRow >= 150 Then
         Exit Do
      End If
   Loop
StdFuncs.TraceMsg "------Rows: " & flxPreview.Rows
   
StdFuncs.TraceMsg "------Process preview loaded"
   
   'Set height of all rows
StdFuncs.TraceMsg "------set RowHeight"
   flxPreview.RowHeight(-1) = (Screen.TwipsPerPixelY * 15)
   
   
   lRow = CLng(txtHeaderLine.Text)
   If lRow <= (flxPreview.Rows - 1) Then
      flxPreview.TopRow = lRow
   Else
      On Error Resume Next
      flxPreview.Row = 1
      flxPreview.TopRow = 1
   End If
   
   cmdNext.Enabled = True

StdFuncs.TraceMsg "----PreviewASCII()"

exit_sub:
   ReleaseObject oTS
   ReleaseObject oFS
   Exit Sub
   
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
StdFuncs.TraceMsg "----PreviewASCII error: " & lErr & ": " & sErr
    LogError lErr, sErr, App.EXEName & "\" & Me.Name & ".PreviewASCII()"
   Resume exit_sub
Resume
End Sub


Private Sub txtFirstData_GotFocus()
   txtFirstData.SelStart = 0
   txtFirstData.SelLength = Len(txtFirstData.Text)
End Sub


Private Sub txtHeaderLine_Change()
Dim lRow As Long

   If IsNumeric(txtHeaderLine.Text) Then
      lRow = CLng(txtHeaderLine.Text)
      If lRow <= (flxPreview.Rows - 1) Then
         flxPreview.TopRow = lRow
      End If
   
      txtUnitsLine.Text = CStr(lRow + 1)
      txtFirstData.Text = CStr(lRow + 2)
   End If

End Sub


Private Sub txtHeaderLine_GotFocus()
   txtHeaderLine.SelStart = 0
   txtHeaderLine.SelLength = Len(txtHeaderLine.Text)
End Sub


Private Sub txtOther_Change()
    PreviewASCII txtOther
End Sub


Private Sub txtOther_GotFocus()
   txtOther.SelStart = 0
   txtOther.SelLength = Len(txtOther.Text)
End Sub

Private Sub txtUnitsLine_GotFocus()
   txtUnitsLine.SelStart = 0
   txtUnitsLine.SelLength = Len(txtUnitsLine.Text)
End Sub
