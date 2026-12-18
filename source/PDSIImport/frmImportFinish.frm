VERSION 5.00
Begin VB.Form frmImportFinish 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Wizard"
   ClientHeight    =   5610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8490
   Icon            =   "frmImportFinish.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picProcessHolder 
      BackColor       =   &H00000000&
      ForeColor       =   &H0000FF00&
      Height          =   285
      Left            =   1740
      ScaleHeight     =   225
      ScaleWidth      =   4695
      TabIndex        =   6
      Top             =   2610
      Width           =   4755
      Begin VB.Label lblProcess 
         Caption         =   "Processing Depth"
         Height          =   195
         Left            =   30
         TabIndex        =   9
         Top             =   0
         Width           =   1320
      End
      Begin VB.Label lblProcessDepth 
         Caption         =   "999999999"
         Height          =   195
         Left            =   1350
         TabIndex        =   8
         Top             =   0
         Width           =   930
      End
      Begin VB.Label lblProcessSection 
         Caption         =   "- Mud Weight Out Conversion"
         Height          =   195
         Left            =   2280
         TabIndex        =   7
         Top             =   0
         Width           =   2340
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
         Caption         =   "You have completed the steps required to process the import data file."
         Height          =   195
         Left            =   690
         TabIndex        =   5
         Top             =   420
         Width           =   4935
      End
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Completing The Import"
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
         Width           =   1920
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Import"
      Height          =   345
      Left            =   2160
      TabIndex        =   2
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   1050
      TabIndex        =   1
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   3450
      TabIndex        =   0
      Top             =   4290
      Width           =   1125
   End
End
Attribute VB_Name = "frmImportFinish"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIImport.StdFunctions

Private colSurvey As Collection
Private colMudAdd As CMuds
Private colGasAdd As CGases
Private szTableUOM As String

Dim rsData As ADODB.Recordset

Private Sub cmdBack_Click()
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
'   StdFuncs.ExportOpenFile = (chkOpenFile.Value = vbChecked)
   
   cmdBack.Enabled = False
   cmdNext.Enabled = False
   cmdCancel.Enabled = False
   
   ImportData
   
   cmdBack.Enabled = True
   cmdNext.Enabled = True
   cmdCancel.Enabled = True
   
   State = wzFinish
   Unload Me
End Sub


Private Sub Form_Load()
'Width=7440
'Height=5910

   On Error Resume Next
   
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
   
   State = wzCancel
   
   picProcessHolder.TabStop = False
   picProcessHolder.Enabled = False
   picProcessHolder.Visible = False
   
   lblProcessDepth.Left = lblProcess.Left + lblProcess.Width
   lblProcessSection.Left = lblProcessDepth.Left + lblProcessDepth.Width
   
   lblProcess.Caption = ""
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   
   lblProcess.BackColor = picProcessHolder.BackColor
   lblProcess.ForeColor = picProcessHolder.ForeColor
   lblProcessDepth.BackColor = picProcessHolder.BackColor
   lblProcessDepth.ForeColor = picProcessHolder.ForeColor
   lblProcessSection.BackColor = picProcessHolder.BackColor
   lblProcessSection.ForeColor = picProcessHolder.ForeColor
   
End Sub


Sub ImportData()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim bInComment As Boolean
Dim bInCommand As Boolean

Dim bInParameter As Boolean
Dim bInCurve As Boolean
Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInWell As Boolean

Dim iOfs As Long
Dim iStart As Long
Dim sTxt As String

Dim LASVersion As Single
Dim LASDelim As String
Dim sParamKey As String
Dim sParamValue As String
Dim nLines As Long

Dim colLineData As Collection
Dim sBuf As String
Dim sColBuf As String
Dim szFieldFind As String

Dim sSQL As String
Dim sngNull As Double 'Single
Dim dblStartDepth As Double
Dim dblStopDepth As Double
Dim dblStepDepth As Double

Dim bAddIt As Boolean
Dim bOverwriteIt As Boolean
Dim bAllowOverwrite As Boolean
Dim bAllowAppend As Boolean
Dim sDepth As String

Dim bFound As Boolean
Dim bCancelFind As Boolean
Dim dblVal As Double
Dim dblMaxDepthStored As Double
Dim dblMaxDepth As Double

Dim oGas As CGas
Dim oMud As CMud
Dim oSurveyPt As CSurveyPt
Dim lHeaderLine As Long, lUnitsLine As Long, lFirstLineData As Long, lCurLine As Long
Dim bHaveHeader As Boolean, bHaveUnits As Boolean
Dim bFirstDepthToProc As Boolean
Dim sMsg As String

   On Error GoTo err_handler
   
   bFirstDepthToProc = True
   
   Screen.MousePointer = vbHourglass
   
   If Me.StdFuncs.ImportModule = wzGasData Then
      szTableUOM = "tblMLGasData"
      szFieldFind = "LagDepthMD"
   ElseIf Me.StdFuncs.ImportModule = wzDrillingData Then
      szTableUOM = "tblMLData"
      szFieldFind = "DepthMD"
   ElseIf Me.StdFuncs.ImportModule = wzSurveyData Then
      szTableUOM = "Dir_Survey_Station"
      szFieldFind = "Survey_Depth"
   End If
   
   bAllowOverwrite = True
   bAllowAppend = True
   
   picProcessHolder.Enabled = True
   picProcessHolder.Visible = True

   lblProcess.Caption = "Fetching Depth"
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   DoEvents

   Set colGasAdd = New CGases
   Set colMudAdd = New CMuds
   Set colSurvey = New Collection
   
   'dblMaxDepthStored = 0
   'Set rs = New ADODB.Recordset
   'sSQL = "SELECT MAX(LagDepthMD) FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
   'RWEB_Open
   ''rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   'rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   'If rs.State = adStateOpen Then
   '   If Not rs.EOF Then
   '      If Not IsNull(rs.Fields(0).Value) Then
   '         dblMaxDepthStored = Format(g_CU.getX("tblMLGasData", "LagDepthMD", rs.Fields(0).Value), "0.000")
   '      End If
   '   End If
   'End If
   'RWEB_Close
   
   RWEB_Open
   Set rsData = New ADODB.Recordset
   If StdFuncs.ImportModule = wzGasData Then
      sSQL = "SELECT * FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID) & " ORDER BY LagDepthMD "
      rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   ElseIf StdFuncs.ImportModule = wzDrillingData Then
      sSQL = "SELECT * FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID) & " ORDER BY DepthMD "
      rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   ElseIf StdFuncs.ImportModule = wzSurveyData Then
      sSQL = "SELECT * FROM Dir_Survey_Station WHERE Dir_Survey_ID=" & SqlChar(g_SurveyID) & " ORDER BY Survey_Depth "
      rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   End If
   Set rsData.ActiveConnection = Nothing
   RWEB_Close
   
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(StdFuncs.ImportFileName, ForReading)
   
   If StdFuncs.UsingLASFile Then
      LASDelim = " "
      StdFuncs.DelimChar = " "
   Else
      LASDelim = StdFuncs.DelimChar
   End If
   sngNull = -999.25
   StdFuncs.NullValue = sngNull
   dblStartDepth = 0
   dblStopDepth = 0
   dblStepDepth = 0
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   If Not StdFuncs.UsingLASFile Then
      lHeaderLine = StdFuncs.LineNoHeader
      lUnitsLine = StdFuncs.LineNoUnit
      lFirstLineData = StdFuncs.LineNoData
      lCurLine = 1
      
      bHaveHeader = False
      bHaveUnits = False
   
'      'Skip Header & Units
'      'Do While lCurLine < lHeader And Not (oTS.AtEndOfStream)
'      Do While (Not oTS.AtEndOfStream) And Not ((bHaveHeader = True) And (bHaveUnits = True))
'         sTxt = oTS.ReadLine
'         lCurLine = lCurLine + 1
'
'         If lHeaderLine = lCurLine Then
'            'sHeader = sTxt
'            bHaveHeader = True
'         End If
'
'         If lUnitsLine = lCurLine Then
'            'sUnits = sTxt
'            bHaveUnits = True
'         End If
'      Loop
   
      'Find first data line
      Do While lCurLine < lFirstLineData And Not (oTS.AtEndOfStream)
         sTxt = oTS.ReadLine
         lCurLine = lCurLine + 1
      Loop
   
   End If
   
   Do While Not oTS.AtEndOfStream
      nLines = oTS.Line
'      lblProcessLine.Caption = Format$(nLines)
'      lblProcessLine.Refresh
            
      sTxt = oTS.ReadLine
      If Trim$(sTxt) = "" Then
         GoTo GetNextImportRecord
      End If
      
      DoEvents
      
      If StdFuncs.UsingLASFile Then
         bInComment = (Left$(sTxt, 1) = "#")
         bInCommand = (Left$(sTxt, 1) = "~")
         
         If bInCommand Then
   
            If Left$(sTxt, 2) = "~A" Then
               bInWell = False
               bInAsciiLog = True
               bInVersion = False
               bInParameter = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~V" Then
               bInWell = False
               bInVersion = True
               bInAsciiLog = False
               bInParameter = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~P" Then
               bInWell = False
               bInParameter = True
               bInVersion = False
               bInAsciiLog = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~C" Then
               bInWell = False
               bInCurve = True
               bInVersion = False
               bInAsciiLog = False
               bInParameter = False
            ElseIf Left$(sTxt, 2) = "~W" Then
               bInWell = True
               bInCurve = False
               bInVersion = False
               bInAsciiLog = False
               bInParameter = False
            Else
               bInWell = False
               bInCurve = False
               bInVersion = False
               bInAsciiLog = False
               bInParameter = False
            End If
         End If
   
         If Not bInCommand Then
            If bInComment Then
               'Debug.Print sTxt
            End If
            
            If bInVersion Then
               'Debug.Print sTxt
               If Not bInComment Then
                  'Debug.Print sTxt
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     sTxt = Mid$(sTxt, iOfs + 1)
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     Else
                        sParamValue = Trim$(sTxt)
                     End If
                     
                     If UCase(sParamKey) = "VERS" Then
                        On Error Resume Next
                        LASVersion = Val(sParamValue)
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "DLM" Then
                        On Error Resume Next
                        LASDelim = sParamValue
                        If LASDelim = "SPACE" Then
                           LASDelim = Chr$(32)
                        ElseIf LASDelim = "COMMA" Then
                           LASDelim = Chr$(44)
                        ElseIf LASDelim = "TAB" Then
                           LASDelim = Chr$(9)
                        End If
                        
                        StdFuncs.DelimChar = LASDelim
                        
                        On Error GoTo err_handler
                     End If
                  End If
               End If
            End If 'If bInVersion Then
         
            If bInWell And (Trim$(sTxt) <> "") Then 'And (Not bInComment) Then
               'Debug.Print sTxt
               If Not bInComment Then
                  'Debug.Print sTxt
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     sTxt = Mid$(sTxt, iOfs + 1)
                     
                     'Remove trailing comment
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     Else
                        sParamValue = Trim$(sTxt)
                     End If
                     
                     'Remove leading Unit
                     iStart = 1
                     iOfs = InStr(iStart, sParamValue, " ")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sParamValue, iOfs))
                     End If
                     
                     If UCase(sParamKey) = "STRT" Then
                        On Error Resume Next
                        dblStartDepth = Val(sParamValue)
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "STOP" Then
                        On Error Resume Next
                        dblStopDepth = Val(sParamValue)
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "STEP" Then
                        On Error Resume Next
                        dblStepDepth = Val(sParamValue)
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "NULL" Then
                        On Error Resume Next
                        sngNull = Val(sParamValue)
                        On Error GoTo err_handler
                     End If
                     
                  End If
               End If
            End If   'If bInWell
         
            If bInParameter Then
               'Debug.Print sTxt
            End If
         
            If bInCurve Then
               'Debug.Print sTxt
            End If
         
         
            If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
               'Stop
               'find first field - DEPTH
   
               'iStart = 1
               'iOfs = InStr(iStart, sTxt, LASDelim)
               'Do While iOfs = iStart
               '   iStart = iStart + 1
               '   iOfs = InStr(iStart, sTxt, LASDelim)
               'Loop
               
               sBuf = sTxt
         
               Set colLineData = New Collection
         
               iStart = 1
               iOfs = InStr(iStart, sBuf, LASDelim)
               Do While iOfs > 0
                  If iOfs > 0 Then
                     If LASDelim = " " Then
                        Do While iOfs = iStart
                           iStart = iStart + 1
                           iOfs = InStr(iStart, sBuf, LASDelim)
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
                  iOfs = InStr(iStart, sBuf, LASDelim)
               Loop
         
               If sBuf <> "" Then
                  sColBuf = sBuf
                  sBuf = ""
                  colLineData.Add Trim$(sColBuf)
               End If
               
               
               '...Should now have complete line data from the Import file
               
               sDepth = 0
               'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))) Then
               If IsNumeric(colLineData(colMap(1))) Then
                  'sDepth = sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
                  sDepth = colLineData(colMap(1))
               End If
                  
               lblProcessDepth.Caption = sDepth 'Format$(.LagDepthMD)
               DoEvents
               
   'Check if record exists
               If CDbl(sDepth) > dblMaxDepth Then
                  With rsData
                     bAddIt = False
                     bOverwriteIt = False
                     bFound = False
                     bCancelFind = False
                     dblVal = 0
                     
                     If CDbl(sDepth) <= StdFuncs.MaxDepthStored Then ' dblMaxDepthStored Then 'Check if bypass for overwrite
                      If bAllowOverwrite Then
                        '.Find "LagDepthMD=" & Format(cu.storeY("tblMLGasData", "LagDepthMD", CDbl(sDepth)), "0.000")
   
                        .Find szFieldFind & ">=" & g_CU.storeY(szTableUOM, szFieldFind, CDbl(sDepth))  'szFieldFind="LagDepthMD"
                        If .EOF = False Then
                           dblVal = Format(g_CU.getX(szTableUOM, szFieldFind, rsData.Fields(szFieldFind).Value), "0.000")
                           'sngVal = CSng(sngVal)
                           'sngVal = CDbl(sngVal)
                           
                           If dblVal = CDbl(sDepth) Then
                              bFound = True
                           End If
                        Else
                           dblVal = CDbl(sDepth) + 1
                        End If
                           
                        If Not bFound Then
                           If sDepth < dblVal Then
                              Do While Not .BOF And Not bFound And Not bCancelFind
                                 .MovePrevious
                                 If Not .BOF Then
                                    dblVal = Format(g_CU.getX(szTableUOM, szFieldFind, rsData.Fields(szFieldFind).Value), "0.000")
                                    'sngVal = CSng(sngVal)
                                    'sngVal = CDbl(sngVal)
                                    If dblVal = CDbl(sDepth) Then
                                       bFound = True
                                    Else
                                       If dblVal > CDbl(sDepth) Then
                                          bCancelFind = True
                                       End If
                                    End If
                                 End If
                              Loop
                           Else
                              Do While Not .EOF And Not bFound And Not bCancelFind
                                 .MoveNext
                                 If Not .EOF Then
                                    dblVal = Format(g_CU.getX(szTableUOM, szFieldFind, rsData.Fields(szFieldFind).Value), "0.000")
                                    'sngVal = CSng(sngVal)
                                    'sngVal = CDbl(sngVal)
                                    If dblVal = CDbl(sDepth) Then
                                       bFound = True
                                    Else
                                       If dblVal < CDbl(sDepth) Then
                                          bCancelFind = True
                                       End If
                                    End If
                                 End If
                              Loop
                           End If
                        End If
                     
                        'If .EOF = True Or .BOF = True Then 'Doesn't exist
                        If Not bFound Then 'Doesn't exist
                           bAddIt = True
                           'Set oGas = New CGas
                        Else
                           If bAllowOverwrite Then
                              bOverwriteIt = True
                              'Set oGas = New CGas
                           End If
                        End If
                      
                      End If  'If bAllowOverwrite Then
                     
                     Else
                        If bAllowAppend Then
                           bAddIt = True
                        End If
                     End If   'If CDbl(sDepth) <= sngMaxDepthStored Then 'Check if bypass for overwrite
                     
         
                     If bOverwriteIt Or bAddIt Then
                     
                        'Put data into collection
                        '-------------------------
                        If StdFuncs.ImportModule = wzGasData Then
                           If bOverwriteIt Then
                              AddGasRecord colLineData, bOverwriteIt, rsData.Fields("GDAuto").Value
                           Else
                              AddGasRecord colLineData, bOverwriteIt, ""
                           End If
                        
                        ElseIf StdFuncs.ImportModule = wzDrillingData Then
                           If bOverwriteIt Then
                              AddDrillingRecord colLineData, bOverwriteIt, rsData.Fields("MLDAuto").Value
                           Else
                              AddDrillingRecord colLineData, bOverwriteIt, ""
                           End If
                        ElseIf StdFuncs.ImportModule = wzSurveyData Then
                           If bOverwriteIt Then
                              AddSurveyRecord colLineData, bOverwriteIt, rsData.Fields("Station_ID").Value
                           Else
                              AddSurveyRecord colLineData, bOverwriteIt, ""
                           End If
                        End If
                     End If 'If bOverwriteIt Or bAddIt Then
               
                  End With
               End If   'If CDbl(sDepth) > dblMaxDepth Then
            End If   'If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
      
         End If 'If not bInCommand then
   
      Else
         
         'Using standard text file
   
         'Check if empty
         sBuf = Replace(sTxt, LASDelim, "")
         If Trim$(sBuf) = "" Then
            GoTo GetNextImportRecord
         End If
         
         sBuf = sTxt
         Set colLineData = New Collection
   
         iStart = 1
         iOfs = InStr(iStart, sBuf, LASDelim)
         Do While iOfs > 0
            If iOfs > 0 Then
               If LASDelim = " " Then
                  Do While iOfs = iStart
                     iStart = iStart + 1
                     iOfs = InStr(iStart, sBuf, LASDelim)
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
            iOfs = InStr(iStart, sBuf, LASDelim)
         Loop
   
         If sBuf <> "" Then
            sColBuf = sBuf
            sBuf = ""
            colLineData.Add Trim$(sColBuf)
         End If
         
         
         '...Should now have complete line data from the Import file
         
         sDepth = 0
         'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))) Then
         
         If StdFuncs.ImportModule <> wzSurveyData Then
            If colMap(1) <= colLineData.Count Then
               If IsNumeric(colLineData(colMap(1))) Then
                  'sDepth = sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
                  sDepth = colLineData(colMap(1))
               End If
            End If
         Else
            If colMap(2) <= colLineData.Count Then
               If IsNumeric(colLineData(colMap(2))) Then
                  'sDepth = sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
                  sDepth = colLineData(colMap(2))
               End If
            End If
         End If
         lblProcessDepth.Caption = sDepth 'Format$(.LagDepthMD)
         DoEvents
         
         If bFirstDepthToProc Then
            bFirstDepthToProc = False
            
            If (StdFuncs.ImportModule = wzDrillingData) Or (StdFuncs.ImportModule = wzGasData) Then
            
               If StdFuncs.MaxDepthStored > 0 Then
                  
                  If sDepth >= StdFuncs.MaxDepthStored Then
                     sMsg = ""
                     sMsg = "Potential Gap in import data found." & vbCrLf & vbCrLf
                     sMsg = sMsg & "Last depth processed:  " & Format$(StdFuncs.MaxDepthStored, "0.00") & vbCrLf
                     sMsg = sMsg & "Starting import depth:  " & Format$(sDepth, "0.00")
                     
                     If sMsg <> "" Then
                        sMsg = sMsg & vbCrLf & vbCrLf & "Do you want to continue the Import?"
                        If MsgBox(sMsg, vbYesNo + vbQuestion, "Import Depth Check") = vbNo Then
                           'WizState = wzCancel
                           StdFuncs.WizardState = wzCancel
                           GoTo exit_sub
                        End If
                     End If
                  End If 'If sDepth >= StdFuncs.MaxDepthStored Then
                  
               End If 'If StdFuncs.MaxDepthStored > 0 Then
            End If 'If (StdFuncs.ImportModule = wzDrillingData) Or (StdFuncs.ImportModule = wzGasData) Then
         End If 'If bFirstDepthToProc Then
         
'Check if record exists
         If CDbl(sDepth) >= dblMaxDepth Then
            With rsData
               bAddIt = False
               bOverwriteIt = False
               bFound = False
               bCancelFind = False
               dblVal = 0
               
               If CDbl(sDepth) <= StdFuncs.MaxDepthStored Then 'dblMaxDepthStored Then 'Check if bypass for overwrite
                If bAllowOverwrite Then
                  '.Find "LagDepthMD=" & Format(cu.storeY("tblMLGasData", "LagDepthMD", CDbl(sDepth)), "0.000")

                  .Find szFieldFind & ">=" & g_CU.storeY(szTableUOM, szFieldFind, CDbl(sDepth))  'szFieldFind="LagDepthMD"
                  If .EOF = False Then
                     dblVal = Format(g_CU.getX(szTableUOM, szFieldFind, rsData.Fields(szFieldFind).Value), "0.000")
                     'sngVal = CSng(sngVal)
                     'sngVal = CDbl(sngVal)
                     
                     If dblVal = CDbl(sDepth) Then
                        bFound = True
                     End If
                  Else
                     dblVal = CDbl(sDepth) + 1
                  End If
                     
                  If Not bFound Then
                     If sDepth < dblVal Then
                        Do While Not .BOF And Not bFound And Not bCancelFind
                           .MovePrevious
                           If Not .BOF Then
                              dblVal = Format(g_CU.getX(szTableUOM, szFieldFind, rsData.Fields(szFieldFind).Value), "0.000")
                              'sngVal = CSng(sngVal)
                              'sngVal = CDbl(sngVal)
                              If dblVal = CDbl(sDepth) Then
                                 bFound = True
                              Else
                                 If dblVal > CDbl(sDepth) Then
                                    bCancelFind = True
                                 End If
                              End If
                           End If
                        Loop
                     Else
                        Do While Not .EOF And Not bFound And Not bCancelFind
                           .MoveNext
                           If Not .EOF Then
                              dblVal = Format(g_CU.getX(szTableUOM, szFieldFind, rsData.Fields(szFieldFind).Value), "0.000")
                              'sngVal = CSng(sngVal)
                              'sngVal = CDbl(sngVal)
                              If dblVal = CDbl(sDepth) Then
                                 bFound = True
                              Else
                                 If dblVal < CDbl(sDepth) Then
                                    bCancelFind = True
                                 End If
                              End If
                           End If
                        Loop
                     End If
                  End If
               
                  'If .EOF = True Or .BOF = True Then 'Doesn't exist
                  If Not bFound Then 'Doesn't exist
                     bAddIt = True
                     'Set oGas = New CGas
                  Else
                     If bAllowOverwrite Then
                        bOverwriteIt = True
                        'Set oGas = New CGas
                     End If
                  End If
                
                End If  'If bAllowOverwrite Then
               
               Else
                  If bAllowAppend Then
                     bAddIt = True
                  End If
               End If   'If CDbl(sDepth) <= sngMaxDepthStored Then 'Check if bypass for overwrite
               
   
               If bOverwriteIt Or bAddIt Then
               
                  'Put data into collection
                  '-------------------------
                  If StdFuncs.ImportModule = wzGasData Then
                     If bOverwriteIt Then
                        AddGasRecord colLineData, bOverwriteIt, rsData.Fields("GDAuto").Value
                     Else
                        AddGasRecord colLineData, bOverwriteIt, ""
                     End If
                  
                  ElseIf StdFuncs.ImportModule = wzDrillingData Then
                     If bOverwriteIt Then
                        AddDrillingRecord colLineData, bOverwriteIt, rsData.Fields("MLDAuto").Value
                     Else
                        AddDrillingRecord colLineData, bOverwriteIt, ""
                     End If
                  
                  ElseIf StdFuncs.ImportModule = wzSurveyData Then
                     If bOverwriteIt Then
                        AddSurveyRecord colLineData, bOverwriteIt, rsData.Fields("Station_ID").Value
                     Else
                        AddSurveyRecord colLineData, bOverwriteIt, ""
                     End If
                  End If
               End If 'If bOverwriteIt Or bAddIt Then
         
            End With
         End If   'If CDbl(sDepth) > dblMaxDepth Then
      End If

GetNextImportRecord:
   Loop
   
   '...Should now have complete collection of import data
   
   
   'Conversions
   '============
   
   lblProcess.Caption = "Processing Depth" ' & sDepth
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   DoEvents
   
   If StdFuncs.ImportModule = wzGasData Then
      GasDataUOMConversion
   ElseIf StdFuncs.ImportModule = wzDrillingData Then
      DrillingDataUOMConversion
   ElseIf StdFuncs.ImportModule = wzSurveyData Then
      SurveyDataUOMConversion
   End If
 
   
   'Save Away
   '----------
   
   lblProcess.Caption = "Saving Depth" ' & oMud.DepthMD
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   
   If StdFuncs.ImportModule = wzGasData Then
      SaveGasData
   ElseIf StdFuncs.ImportModule = wzDrillingData Then
      SaveDrillingData
   ElseIf StdFuncs.ImportModule = wzSurveyData Then
      SaveSurveyData
   End If
   
   
exit_sub:

   ReleaseObject rsData
   RWEB_Close
   
   ReleaseObject oGas
   ReleaseObject oMud
'   ReleaseObject colGasUpdate
'   ReleaseObject colGasAdd
   
   ReleaseObject oTS
   ReleaseObject oFS
   Screen.MousePointer = vbDefault
'   Me.Enabled = True
'
'   If bUnload Then
'      Unload Me
'   End If
   Exit Sub
   
err_handler:
   'Me.Enabled = True
   LogError Err.Number, Err.Description, App.EXEName & "\" & Me.Name & ".ImportData()"
   Resume exit_sub
Resume
End Sub


Private Sub AddSurveyRecord(ByVal colData As Collection, ByVal bOverwrite As Boolean, ByVal sRecID As String)
Dim oSurveyPoint As CSurveyPt
Dim nCountFoundDataFields As Long
Dim iCol As Integer

   On Error Resume Next
   nCountFoundDataFields = colData.Count
   If nCountFoundDataFields = 0 Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
   Set oSurveyPoint = New CSurveyPt
   
   With oSurveyPoint
      If bOverwrite Then
         .SurveyPointID = sRecID  'rs.Fields("MLDAuto").Value
      End If
      .MeasuredDepth = CDbl(colData(colMap(2)))

      'Comments
      iCol = 1
      .Comments = StdFuncs.NullValue
      If colMap(1) <> -1 And (colMap(1) <= nCountFoundDataFields) Then
         'If IsNumeric(colData(colMap(2))) Then
            .Comments = colData(colMap(1))
         'End If
      End If

      'Inclination
      iCol = 3
      .Inclination = StdFuncs.NullValue
      If colMap(3) <> -1 And (colMap(3) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(3))) Then
            .Inclination = CDbl(colData(colMap(3)))
         End If
      End If

      'Azimuth
      iCol = 4
      .Azimuth = StdFuncs.NullValue
      If colMap(4) <> -1 And (colMap(4) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(4))) Then
            .Azimuth = CDbl(colData(colMap(4)))
         End If
      End If

      'TrueVerticalDepth
      iCol = 5
      .TrueVerticalDepth = StdFuncs.NullValue
      If colMap(5) <> -1 And (colMap(5) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(5))) Then
            .TrueVerticalDepth = CDbl(colData(colMap(5)))
         End If
      End If

      'TrueVerticalDepthSS
      iCol = 6
      .TrueVerticalDepthSS = StdFuncs.NullValue
      If colMap(6) <> -1 And (colMap(6) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(6))) Then
            .TrueVerticalDepthSS = CDbl(colData(colMap(6)))
         End If
      End If

      'VerticalSection
      iCol = 7
      .VerticalSection = StdFuncs.NullValue
      If colMap(7) <> -1 And (colMap(7) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(7))) Then
            .VerticalSection = CDbl(colData(colMap(7)))
         End If
      End If

      'NorthSouth
      iCol = 8
      .NorthSouth = StdFuncs.NullValue
      If colMap(8) <> -1 And (colMap(8) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(8))) Then
            .NorthSouth = CDbl(colData(colMap(8)))
         End If
      End If

      'EastWest
      iCol = 9
      .EastWest = StdFuncs.NullValue
      If colMap(9) <> -1 And (colMap(9) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(9))) Then
            .EastWest = CDbl(colData(colMap(9)))
         End If
      End If

      'DogLegSeverity
      iCol = 10
      .DogLegSeverity = StdFuncs.NullValue
      If colMap(10) <> -1 And (colMap(10) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(10))) Then
            .DogLegSeverity = CDbl(colData(colMap(10)))
         End If
      End If

      'BuildRate
      iCol = 11
      .BuildRate = StdFuncs.NullValue
      If colMap(11) <> -1 And (colMap(11) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(11))) Then
            .BuildRate = CDbl(colData(colMap(11)))
         End If
      End If

      'TurnRate
      iCol = 12
      .TurnRate = StdFuncs.NullValue
      If colMap(12) <> -1 And (colMap(12) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(12))) Then
            .TurnRate = CDbl(colData(colMap(12)))
         End If
      End If

      'Northing
      iCol = 13
      .Northing = StdFuncs.NullValue
      If colMap(13) <> -1 And (colMap(13) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(13))) Then
            .Northing = CDbl(colData(colMap(13)))
         End If
      End If

      'Easting
      iCol = 14
      .Easting = StdFuncs.NullValue
      If colMap(14) <> -1 And (colMap(14) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(14))) Then
            .Easting = CDbl(colData(colMap(14)))
         End If
      End If

      'AS-20140430
      If (StdFuncs.ImportGeoPosition) Then
      
         'Lat Degree
         iCol = 15
         .LatDegree = StdFuncs.NullValue
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If IsNumeric(colData(colMap(iCol))) Then
               .LatDegree = CDbl(colData(colMap(iCol)))
            End If
         End If
      
         'Lat Min
         iCol = 16
         .LatMinute = StdFuncs.NullValue
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If IsNumeric(colData(colMap(iCol))) Then
               .LatMinute = CDbl(colData(colMap(iCol)))
            End If
         End If
      
         'Lat Sec
         iCol = 17
         .LatSecond = StdFuncs.NullValue
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If IsNumeric(colData(colMap(iCol))) Then
               .LatSecond = CDbl(colData(colMap(iCol)))
            End If
         End If
      
         'Lat Hemi
         iCol = 18   'not imported but calculates Lat Degrees directly
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If colData(colMap(iCol)) = "S" Then
               .LatDegree = -1 * .LatDegree
            End If
         End If
         
         
         'Long Degree
         iCol = 19
         .LongDegree = StdFuncs.NullValue
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If IsNumeric(colData(colMap(iCol))) Then
               .LongDegree = CDbl(colData(colMap(iCol)))
            End If
         End If
      
         'Long Min
         iCol = 20
         .LongMinute = StdFuncs.NullValue
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If IsNumeric(colData(colMap(iCol))) Then
               .LongMinute = CDbl(colData(colMap(iCol)))
            End If
         End If
      
         'Long Sec
         iCol = 21
         .LongSecond = StdFuncs.NullValue
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If IsNumeric(colData(colMap(iCol))) Then
               .LongSecond = CDbl(colData(colMap(iCol)))
            End If
         End If
      
         'Long Hemi
         iCol = 22   'not imported but calcuLonges Long Degrees directly
         If colMap(iCol) <> -1 And (colMap(iCol) <= nCountFoundDataFields) Then
            If colData(colMap(iCol)) = "W" Then
               .LongDegree = -1 * .LongDegree
            End If
         End If
         
      
      End If
      
      
   End With
   
   colSurvey.Add oSurveyPoint

exit_sub:
   Exit Sub
   
err_handler:
   StdFuncs.TraceMsg "Error AddSurveyRecord: " & Format$(iCol)
   
   Resume exit_sub
Resume
End Sub


Private Sub AddDrillingRecord(ByVal colData As Collection, ByVal bOverwrite As Boolean, ByVal sRecID As String)
Dim oMud As CMud
Dim nCountFoundDataFields As Long
Dim iCol As Integer

   On Error Resume Next
   nCountFoundDataFields = colData.Count
   If nCountFoundDataFields = 0 Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
   Set oMud = New CMud
   
   With oMud
      If bOverwrite Then
         .MudID = sRecID 'rs.Fields("MLDAuto").Value
      End If
      .DepthMD = CDbl(colData(colMap(1)))

      'ROP
      iCol = 2
      .ROP = StdFuncs.NullValue
      If colMap(2) <> -1 And (colMap(2) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(2))) Then
            .ROP = CDbl(colData(colMap(2)))
         End If
      End If

      'Torque
      iCol = 3
      .Torque = StdFuncs.NullValue
      If colMap(3) <> -1 And (colMap(3) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(3))) Then
            .Torque = CDbl(colData(colMap(3)))
         End If
      End If

      'WOB
      iCol = 4
      .WOB = StdFuncs.NullValue
      If colMap(4) <> -1 And (colMap(4) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(4))) Then
            .WOB = CDbl(colData(colMap(4)))
         End If
      End If

      'MudWeightIn
      iCol = 5
      .MudWeightIn = StdFuncs.NullValue
      If colMap(5) <> -1 And (colMap(5) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(5))) Then
            .MudWeightIn = CDbl(colData(colMap(5)))
         End If
      End If

      'MudWeightOut
      iCol = 6
      .MudWeightOut = StdFuncs.NullValue
      If colMap(6) <> -1 And (colMap(6) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(6))) Then
            .MudWeightOut = CDbl(colData(colMap(6)))
         End If
      End If

      'TempIn
      iCol = 7
      .TempIn = StdFuncs.NullValue
      If colMap(7) <> -1 And (colMap(7) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(7))) Then
            .TempIn = CDbl(colData(colMap(7)))
         End If
      End If

      'TempOut
      iCol = 8
      .TempOut = StdFuncs.NullValue
      If colMap(8) <> -1 And (colMap(8) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(8))) Then
            .TempOut = CDbl(colData(colMap(8)))
         End If
      End If

      'DXC
      iCol = 9
      .DXC = StdFuncs.NullValue
      If colMap(9) <> -1 And (colMap(9) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(9))) Then
            .DXC = CDbl(colData(colMap(9)))
         End If
      End If

      'RPM
      iCol = 10
      .RPM = StdFuncs.NullValue
      If colMap(10) <> -1 And (colMap(10) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(10))) Then
            .RPM = CDbl(colData(colMap(10)))
         End If
      End If

      'SPP
      iCol = 11
      .SPP = StdFuncs.NullValue
      If colMap(11) <> -1 And (colMap(11) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(11))) Then
            .SPP = CDbl(colData(colMap(11)))
         End If
      End If

      'FlowRate
      iCol = 12
      .FlowRate = StdFuncs.NullValue
      If colMap(12) <> -1 And (colMap(12) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(12))) Then
            .FlowRate = CDbl(colData(colMap(12)))
         End If
      End If

      'RotatingHrs
      iCol = 13
      .RotatingHrs = StdFuncs.NullValue
      If colMap(13) <> -1 And (colMap(13) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(13))) Then
            .RotatingHrs = CDbl(colData(colMap(13)))
         End If
      End If

      'DrillHrs
      iCol = 14
      .DrillHrs = StdFuncs.NullValue
      If colMap(14) <> -1 And (colMap(14) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(14))) Then
            .DrillHrs = CDbl(colData(colMap(14)))
         End If
      End If

      'Bitm
      iCol = 15
      .Bitm = StdFuncs.NullValue
      If colMap(15) <> -1 And (colMap(15) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(15))) Then
            .Bitm = CDbl(colData(colMap(15)))
         End If
      End If

      'BitRevs
      iCol = 16
      .BitRevs = StdFuncs.NullValue
      If colMap(16) <> -1 And (colMap(16) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(16))) Then
            .BitRevs = CDbl(colData(colMap(16)))
         End If
      End If

      'PVT
      iCol = 17
      .PVT = StdFuncs.NullValue
      If colMap(17) <> -1 And (colMap(17) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(17))) Then
            .PVT = CDbl(colData(colMap(17)))
         End If
      End If

   End With
   
   colMudAdd.AddItem oMud

exit_sub:
   Exit Sub
   
err_handler:
   StdFuncs.TraceMsg "Error AddDrillingRecord: " & Format$(iCol)
   Resume exit_sub
Resume
End Sub


Private Sub AddGasRecord(ByVal colData As Collection, ByVal bOverwrite As Boolean, ByVal sRecID As String)
Dim oGas As CGas
Dim nCountFoundDataFields As Long
Dim iCol As Integer

   On Error Resume Next
   nCountFoundDataFields = colData.Count
   If nCountFoundDataFields = 0 Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
   Set oGas = New CGas
   With oGas
      If bOverwrite Then
         .GasID = sRecID 'rs.Fields("GDAuto").Value
      End If
      'If colData.Count >= 1 Then
         .LagDepthMD = CDbl(colData(1))
      'End If
'      lblProcessDepth.Caption = Format$(.LagDepthMD)
'      DoEvents
      
      'TotalGas
      iCol = 2
      .TotalGas = StdFuncs.NullValue
      If colMap(2) <> -1 And (colMap(2) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(2))) Then
            .TotalGas = CDbl(colData(colMap(2)))
         End If
      End If
            
      'C1
      iCol = 3
      .C1 = StdFuncs.NullValue
      If colMap(3) <> -1 And (colMap(3) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(3))) Then
            .C1 = CDbl(colData(colMap(3)))
         End If
      End If
      
      'C2
      iCol = 4
      .C2 = StdFuncs.NullValue
      If colMap(4) <> -1 And (colMap(4) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(4))) Then
            .C2 = CDbl(colData(colMap(4)))
         End If
      End If
      
      'C3
      iCol = 5
      .C3 = StdFuncs.NullValue
      If colMap(5) <> -1 And (colMap(5) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(5))) Then
            .C3 = CDbl(colData(colMap(5)))
         End If
      End If
      
      'iC4
      iCol = 6
      .iC4 = StdFuncs.NullValue
      If colMap(6) <> -1 And (colMap(6) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(6))) Then
            .iC4 = CDbl(colData(colMap(6)))
         End If
      End If
      
      'nC4
      iCol = 7
      .nC4 = StdFuncs.NullValue
      If colMap(7) <> -1 And (colMap(7) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(7))) Then
            .nC4 = CDbl(colData(colMap(7)))
         End If
      End If
      
      'iC5
      iCol = 8
      .iC5 = StdFuncs.NullValue
      If colMap(8) <> -1 And (colMap(8) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(8))) Then
            .iC5 = CDbl(colData(colMap(8)))
         End If
      End If
      
      'nC5
      iCol = 9
      .nC5 = StdFuncs.NullValue
      If colMap(9) <> -1 And (colMap(9) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(9))) Then
            .nC5 = CDbl(colData(colMap(9)))
         End If
      End If
      
      
      '==========================================================
      'YFC20250929 Penambahan Field From Source UnOrganic
      '==========================================================
      'YFC-20221111
      'TotalGas
      iCol = 10
      .TotalGasIn = StdFuncs.NullValue
      If colMap(10) <> -1 And (colMap(10) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(10))) Then
            .TotalGasIn = CDbl(colData(colMap(10)))
         End If
      End If
            
      'C1
      iCol = 11
      .C1In = StdFuncs.NullValue
      If colMap(11) <> -1 And (colMap(11) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(11))) Then
            .C1In = CDbl(colData(colMap(11)))
         End If
      End If
      
      'C2
      iCol = 12
      .C2In = StdFuncs.NullValue
      If colMap(12) <> -1 And (colMap(12) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(12))) Then
            .C2In = CDbl(colData(colMap(12)))
         End If
      End If
      
      'C3
      iCol = 13
      .C3In = StdFuncs.NullValue
      If colMap(13) <> -1 And (colMap(13) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(13))) Then
            .C3In = CDbl(colData(colMap(13)))
         End If
      End If
      
      'iC4
      iCol = 14
      .iC4In = StdFuncs.NullValue
      If colMap(14) <> -1 And (colMap(14) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(14))) Then
            .iC4In = CDbl(colData(colMap(14)))
         End If
      End If
      
      'nC4
      iCol = 15
      .nC4In = StdFuncs.NullValue
      If colMap(15) <> -1 And (colMap(15) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(15))) Then
            .nC4In = CDbl(colData(colMap(15)))
         End If
      End If
      
      'iC5
      iCol = 16
      .iC5In = StdFuncs.NullValue
      If colMap(16) <> -1 And (colMap(16) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(16))) Then
            .iC5In = CDbl(colData(colMap(16)))
         End If
      End If
      
      'nC5
      iCol = 17
      .nC5In = StdFuncs.NullValue
      If colMap(17) <> -1 And (colMap(17) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(17))) Then
            .nC5In = CDbl(colData(colMap(17)))
         End If
      End If
      
      
      
      
      'TotalGas
      iCol = 18
      .TotalGasNet = StdFuncs.NullValue
      If colMap(18) <> -1 And (colMap(18) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(18))) Then
            .TotalGasNet = CDbl(colData(colMap(18)))
         End If
      End If
            
      'C1
      iCol = 19
      .C1Net = StdFuncs.NullValue
      If colMap(19) <> -1 And (colMap(19) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(19))) Then
            .C1Net = CDbl(colData(colMap(19)))
         End If
      End If
      
      'C2
      iCol = 20
      .C2Net = StdFuncs.NullValue
      If colMap(20) <> -1 And (colMap(20) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(20))) Then
            .C2Net = CDbl(colData(colMap(20)))
         End If
      End If
      
      'C3
      iCol = 21
      .C3Net = StdFuncs.NullValue
      If colMap(21) <> -1 And (colMap(21) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(21))) Then
            .C3Net = CDbl(colData(colMap(21)))
         End If
      End If
      
      'iC4
      iCol = 22
      .iC4Net = StdFuncs.NullValue
      If colMap(22) <> -1 And (colMap(22) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(22))) Then
            .iC4Net = CDbl(colData(colMap(22)))
         End If
      End If
      
      'nC4
      iCol = 23
      .nC4Net = StdFuncs.NullValue
      If colMap(23) <> -1 And (colMap(23) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(23))) Then
            .nC4Net = CDbl(colData(colMap(23)))
         End If
      End If
      
      'iC5
      iCol = 24
      .iC5Net = StdFuncs.NullValue
      If colMap(24) <> -1 And (colMap(24) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(24))) Then
            .iC5Net = CDbl(colData(colMap(24)))
         End If
      End If
      
      'nC5
      iCol = 25
      .nC5Net = StdFuncs.NullValue
      If colMap(25) <> -1 And (colMap(25) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(25))) Then
            .nC5Net = CDbl(colData(colMap(25)))
         End If
      End If
      '==========================================================
            
            
      'ARS-20120625
      iCol = 26
      .CO2 = StdFuncs.NullValue
      If colMap(26) <> -1 And (colMap(26) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(26))) Then
            .CO2 = CDbl(colData(colMap(26)))
         End If
      End If

      iCol = 27
      .H2S = StdFuncs.NullValue
      If colMap(27) <> -1 And (colMap(27) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(27))) Then
            .H2S = CDbl(colData(colMap(27)))
         End If
      End If
      'end of ARS-20120625
      
      '==========================================================
      'YFC20250929 Penambahan Field From Source UnOrganic
      '==========================================================
      'He
      iCol = 28
      .He = StdFuncs.NullValue
      If colMap(28) <> -1 And (colMap(28) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(28))) Then
            .He = CDbl(colData(colMap(28)))
         End If
      End If
      
      'H2
      iCol = 29
      .H2 = StdFuncs.NullValue
      If colMap(29) <> -1 And (colMap(29) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(29))) Then
            .H2 = CDbl(colData(colMap(29)))
         End If
      End If
      
      'Argon
      iCol = 30
      .Argon = StdFuncs.NullValue
      If colMap(30) <> -1 And (colMap(30) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(30))) Then
            .Argon = CDbl(colData(colMap(30)))
         End If
      End If
      
      'O2
      iCol = 31
      .O2 = StdFuncs.NullValue
      If colMap(31) <> -1 And (colMap(31) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(31))) Then
            .O2 = CDbl(colData(colMap(31)))
         End If
      End If
            
      'N2
      iCol = 32
      .N2 = StdFuncs.NullValue
      If colMap(32) <> -1 And (colMap(32) <= nCountFoundDataFields) Then
         If IsNumeric(colData(colMap(32))) Then
            .N2 = CDbl(colData(colMap(32)))
         End If
      End If
      '==========================================================
      
      
      colGasAdd.AddItem oGas
      
   End With

exit_sub:
   Exit Sub
   
err_handler:
   StdFuncs.TraceMsg "Error AddGasRecord: " & Format$(iCol)
   Resume exit_sub
Resume
End Sub


Private Sub SurveyDataUOMConversion()
Dim oSurveyPoint As CSurveyPt

   On Error GoTo err_handler
   
   If colMap(3) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Inclination Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.Inclination <> StdFuncs.NullValue) And (.Inclination <> 0) Then
               'lblProcess.Caption = "Processing Depth " & .DepthMD & " - ROP Conversion"
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .Inclination = g_CU.storeY(szTableUOM, "Inclination", .Inclination)
            End If
         End With
      Next
   End If
   
   If colMap(4) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Azimuth Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.Azimuth <> StdFuncs.NullValue) And (.Azimuth <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .Azimuth = g_CU.storeY(szTableUOM, "Azimuth", .Azimuth)
            End If
         End With
      Next
   End If
   
   If colMap(5) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- TVD Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.TrueVerticalDepth <> StdFuncs.NullValue) And (.TrueVerticalDepth <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .TrueVerticalDepth = g_CU.storeY(szTableUOM, "TVDRT", .TrueVerticalDepth)
            End If
         End With
      Next
   End If
   
   If colMap(6) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- TVDSS Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.TrueVerticalDepthSS <> StdFuncs.NullValue) And (.TrueVerticalDepthSS <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .TrueVerticalDepthSS = g_CU.storeY(szTableUOM, "TVDSS", .TrueVerticalDepthSS)
            End If
         End With
      Next
   End If
   
   If colMap(7) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Vertical Section In Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.VerticalSection <> StdFuncs.NullValue) And (.VerticalSection <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .VerticalSection = g_CU.storeY(szTableUOM, "Vert_Section", .VerticalSection)
            End If
         End With
      Next
   End If
   
   If colMap(8) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- NS Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.NorthSouth <> StdFuncs.NullValue) And (.NorthSouth <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .NorthSouth = g_CU.storeY(szTableUOM, "Local_Y", .NorthSouth)
            End If
         End With
      Next
   End If
   
   If colMap(9) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- EW Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.EastWest <> StdFuncs.NullValue) And (.EastWest <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .EastWest = g_CU.storeY(szTableUOM, "Local_X", .EastWest)
            End If
         End With
      Next
   End If
   
   If colMap(10) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- DLS Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.DogLegSeverity <> StdFuncs.NullValue) And (.DogLegSeverity <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .DogLegSeverity = g_CU.storeY(szTableUOM, "DLS", .DogLegSeverity)
            End If
         End With
      Next
   End If
   
   If colMap(11) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- BuildRate Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.BuildRate <> StdFuncs.NullValue) And (.BuildRate <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .BuildRate = g_CU.storeY(szTableUOM, "Build_Rate", .BuildRate)
            End If
         End With
      Next
   End If
   
   If colMap(12) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- WalkRate Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.TurnRate <> StdFuncs.NullValue) And (.TurnRate <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               .TurnRate = g_CU.storeY(szTableUOM, "Walk_Rate", .TurnRate)
            End If
         End With
      Next
   End If
   
   If colMap(13) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Northing Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.Northing <> StdFuncs.NullValue) And (.Northing <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               '.SPP = g_CU.storeY(szTableUOM, "SPP", .SPP)
            End If
         End With
      Next
   End If
   
   If colMap(14) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Easting Conversion"
      For Each oSurveyPoint In colSurvey
         With oSurveyPoint
            If (.Easting <> StdFuncs.NullValue) And (.Easting <> 0) Then
               lblProcessDepth.Caption = .MeasuredDepth
               DoEvents
               '.FlowRate = g_CU.storeY(szTableUOM, "FlowRate", .FlowRate)
            End If
         End With
      Next
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   StdFuncs.TraceMsg "Error SurveyDataUOMConversion"
   Resume exit_sub
Resume

End Sub


Private Sub DrillingDataUOMConversion()
Dim oMud As CMud

   On Error GoTo err_handler
   
   If colMap(2) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- ROP Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.ROP <> StdFuncs.NullValue) And (.ROP <> 0) Then
               'lblProcess.Caption = "Processing Depth " & .DepthMD & " - ROP Conversion"
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .ROP = g_CU.storeY(szTableUOM, "ROP", .ROP)
            End If
         End With
      Next
   End If
   
   If colMap(3) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Torque Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.Torque <> StdFuncs.NullValue) And (.Torque <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .Torque = g_CU.storeY(szTableUOM, "Torque", .Torque)
            End If
         End With
      Next
   End If
   
   If colMap(4) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- WOB Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.WOB <> StdFuncs.NullValue) And (.WOB <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .WOB = g_CU.storeY(szTableUOM, "WOB", .WOB)
            End If
         End With
      Next
   End If
   
   If colMap(5) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Mud Weight In Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.MudWeightIn <> StdFuncs.NullValue) And (.MudWeightIn <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .MudWeightIn = g_CU.storeY(szTableUOM, "MWIn", .MudWeightIn)
            End If
         End With
      Next
   End If
   
   If colMap(6) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Mud Weight Out Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.MudWeightOut <> StdFuncs.NullValue) And (.MudWeightOut <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .MudWeightOut = g_CU.storeY(szTableUOM, "MWOut", .MudWeightOut)
            End If
         End With
      Next
   End If
   
   If colMap(7) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- TempIn Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.TempIn <> StdFuncs.NullValue) And (.TempIn <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .TempIn = g_CU.storeY(szTableUOM, "TempIn", .TempIn)
            End If
         End With
      Next
   End If
   
   If colMap(8) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- TempOut Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.TempOut <> StdFuncs.NullValue) And (.TempOut <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .TempOut = g_CU.storeY(szTableUOM, "TempOut", .TempOut)
            End If
         End With
      Next
   End If
   
   'If colMap(9) <> -1 Then
      '.DXC = Unitless
      'For Each oMud In colMud
      '   With oMud
      '      If (.DXC <> sngNull) And (.DXC <> 0) Then
      '         lblProcess.Caption = "Processing Depth " & .DepthMD & " - DXC Conversion"
      '         DoEvents
      '         .DXC = g_CU.storeY(szTableUOM, "DXC", .DXC)
      '      End If
      '   End With
      'Next
   'End If
   
   If colMap(10) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- RPM Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.RPM <> StdFuncs.NullValue) And (.RPM <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .RPM = g_CU.storeY(szTableUOM, "RPM", .RPM)
            End If
         End With
      Next
   End If
   
   If colMap(11) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- SPP Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.SPP <> StdFuncs.NullValue) And (.SPP <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .SPP = g_CU.storeY(szTableUOM, "SPP", .SPP)
            End If
         End With
      Next
   End If
   
   If colMap(12) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- FlowRate Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.FlowRate <> StdFuncs.NullValue) And (.FlowRate <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .FlowRate = g_CU.storeY(szTableUOM, "FlowRate", .FlowRate)
            End If
         End With
      Next
   End If
   
   If colMap(13) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- RotatingHrs Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.RotatingHrs <> StdFuncs.NullValue) And (.RotatingHrs <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .RotatingHrs = g_CU.storeY(szTableUOM, "RotatingHrs", .RotatingHrs)
            End If
         End With
      Next
   End If
   
   If colMap(14) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- DrillHrs Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.DrillHrs <> StdFuncs.NullValue) And (.DrillHrs <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .DrillHrs = g_CU.storeY(szTableUOM, "DrillHrs", .DrillHrs)
            End If
         End With
      Next
   End If
   
   If colMap(15) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Bitm Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.Bitm <> StdFuncs.NullValue) And (.Bitm <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .Bitm = g_CU.storeY(szTableUOM, "Bitm", .Bitm)
            End If
         End With
      Next
   End If
   
   'If colMap(16) <> -1 Then
      '.BitRevs = Unitless
      'For Each oMud In colMud
      '   With oMud
      '      If (.BitRevs <> sngNull) And (.BitRevs <> 0) Then
      '         lblProcess.Caption = "Processing Depth " & .DepthMD & " - BitRevs Conversion"
      '         DoEvents
      '         .BitRevs = g_CU.storeY(szTableUOM, "BitRevs", .BitRevs)
      '      End If
      '   End With
      'Next
   'End If
   
   If colMap(17) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- PVT Conversion"
      For Each oMud In colMudAdd
         With oMud
            If (.PVT <> StdFuncs.NullValue) And (.PVT <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .PVT = g_CU.storeY(szTableUOM, "PVT", .PVT)
            End If
         End With
      Next
   End If

exit_sub:
   Exit Sub
   
err_handler:
   StdFuncs.TraceMsg "Error DrillingDataUOMConversion"
   Resume exit_sub
Resume
End Sub


Private Sub GasDataUOMConversion()
Dim oGas As CGas

   On Error GoTo err_handler
   
   If colMap(2) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Total Gas Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.TotalGas <> StdFuncs.NullValue) And (.TotalGas <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .TotalGas = g_CU.storeY(szTableUOM, "TotalGas", .TotalGas)
            End If
         End With
      Next
   End If
   
   If colMap(3) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C1 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C1 <> StdFuncs.NullValue) And (.C1 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C1 = g_CU.storeY(szTableUOM, "C1", .C1)
            End If
         End With
      Next
   End If
   
   If colMap(4) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C2 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C2 <> StdFuncs.NullValue) And (.C2 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C2 = g_CU.storeY(szTableUOM, "C2", .C2)
            End If
         End With
      Next
   End If
   
   If colMap(5) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C3 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C3 <> StdFuncs.NullValue) And (.C3 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C3 = g_CU.storeY(szTableUOM, "C3", .C3)
            End If
         End With
      Next
   End If
   
   If colMap(6) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- iC4 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.iC4 <> StdFuncs.NullValue) And (.iC4 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .iC4 = g_CU.storeY(szTableUOM, "iC4", .iC4)
            End If
         End With
      Next
   End If
   
   If colMap(7) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- nC4 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.nC4 <> StdFuncs.NullValue) And (.nC4 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .nC4 = g_CU.storeY(szTableUOM, "nC4", .nC4)
            End If
         End With
      Next
   End If
   
   If colMap(8) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- iC5 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.iC5 <> StdFuncs.NullValue) And (.iC5 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .iC5 = g_CU.storeY(szTableUOM, "iC5", .iC5)
            End If
         End With
      Next
   End If
   
   If colMap(9) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- nC5 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.nC5 <> StdFuncs.NullValue) And (.nC5 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .nC5 = g_CU.storeY(szTableUOM, "nC5", .nC5)
            End If
         End With
      Next
   End If
   
   '==========================================================
   'YFC20250929 Penambahan Field From Source UnOrganic
   '==========================================================
   'YFC-20221111
   If colMap(10) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Total Gas In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.TotalGasIn <> StdFuncs.NullValue) And (.TotalGasIn <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .TotalGasIn = g_CU.storeY(szTableUOM, "TotalGasIn", .TotalGasIn)
            End If
         End With
      Next
   End If
   
   If colMap(11) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C1 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C1In <> StdFuncs.NullValue) And (.C1In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C1In = g_CU.storeY(szTableUOM, "C1In", .C1In)
            End If
         End With
      Next
   End If
   
   If colMap(12) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C2 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C2In <> StdFuncs.NullValue) And (.C2In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C2In = g_CU.storeY(szTableUOM, "C2In", .C2In)
            End If
         End With
      Next
   End If
   
   If colMap(13) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C3 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C3In <> StdFuncs.NullValue) And (.C3In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C3In = g_CU.storeY(szTableUOM, "C3In", .C3In)
            End If
         End With
      Next
   End If
   
   If colMap(14) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- iC4 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.iC4In <> StdFuncs.NullValue) And (.iC4In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .iC4In = g_CU.storeY(szTableUOM, "iC4In", .iC4In)
            End If
         End With
      Next
   End If
   
   If colMap(15) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- nC4 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.nC4In <> StdFuncs.NullValue) And (.nC4In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .nC4In = g_CU.storeY(szTableUOM, "nC4In", .nC4In)
            End If
         End With
      Next
   End If
   
   If colMap(16) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- iC5 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.iC5In <> StdFuncs.NullValue) And (.iC5In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .iC5In = g_CU.storeY(szTableUOM, "iC5In", .iC5In)
            End If
         End With
      Next
   End If
   
   If colMap(17) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- nC5 In Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.nC5In <> StdFuncs.NullValue) And (.nC5In <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .nC5In = g_CU.storeY(szTableUOM, "nC5In", .nC5In)
            End If
         End With
      Next
   End If
   
   
   
   
   
   
   If colMap(18) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Total Gas Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.TotalGasNet <> StdFuncs.NullValue) And (.TotalGasNet <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .TotalGasNet = g_CU.storeY(szTableUOM, "TotalGasNet", .TotalGasNet)
            End If
         End With
      Next
   End If
   
   If colMap(19) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C1 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C1Net <> StdFuncs.NullValue) And (.C1Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C1Net = g_CU.storeY(szTableUOM, "C1Net", .C1Net)
            End If
         End With
      Next
   End If
   
   If colMap(20) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C2 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C2Net <> StdFuncs.NullValue) And (.C2Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C2Net = g_CU.storeY(szTableUOM, "C2Net", .C2Net)
            End If
         End With
      Next
   End If
   
   If colMap(21) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- C3 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.C3Net <> StdFuncs.NullValue) And (.C3Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .C3Net = g_CU.storeY(szTableUOM, "C3Net", .C3Net)
            End If
         End With
      Next
   End If
   
   If colMap(22) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- iC4 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.iC4Net <> StdFuncs.NullValue) And (.iC4Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .iC4Net = g_CU.storeY(szTableUOM, "iC4Net", .iC4Net)
            End If
         End With
      Next
   End If
   
   If colMap(23) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- nC4 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.nC4Net <> StdFuncs.NullValue) And (.nC4Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .nC4Net = g_CU.storeY(szTableUOM, "nC4Net", .nC4Net)
            End If
         End With
      Next
   End If
   
   If colMap(24) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- iC5 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.iC5Net <> StdFuncs.NullValue) And (.iC5Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .iC5Net = g_CU.storeY(szTableUOM, "iC5Net", .iC5Net)
            End If
         End With
      Next
   End If
   
   If colMap(25) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- nC5 Net Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.nC5Net <> StdFuncs.NullValue) And (.nC5Net <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .nC5Net = g_CU.storeY(szTableUOM, "nC5Net", .nC5Net)
            End If
         End With
      Next
   End If
   '==========================================================


    'ARS-20120625

    If colMap(26) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- CO2 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.CO2 <> StdFuncs.NullValue) And (.CO2 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .CO2 = g_CU.storeY(szTableUOM, "CO2", .CO2)
            End If
         End With
      Next
   End If

   If colMap(27) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- H2S Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.H2S <> StdFuncs.NullValue) And (.H2S <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .H2S = g_CU.storeY(szTableUOM, "H2S", .H2S)
            End If
         End With
      Next
   End If

    'end of ARS-20120625
    
    '==========================================================
   'YFC20250929 Penambahan Field From Source UnOrganic
   '==========================================================
    If colMap(28) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Helium Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.He <> StdFuncs.NullValue) And (.He <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .He = g_CU.storeY(szTableUOM, "He", .He)
            End If
         End With
      Next
   End If
   
   If colMap(29) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- H2 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.H2 <> StdFuncs.NullValue) And (.H2 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .H2 = g_CU.storeY(szTableUOM, "H2", .H2)
            End If
         End With
      Next
   End If
   
   If colMap(30) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Argon Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.Argon <> StdFuncs.NullValue) And (.Argon <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .Argon = g_CU.storeY(szTableUOM, "Argon", .Argon)
            End If
         End With
      Next
   End If
   
   If colMap(31) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- O2 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.O2 <> StdFuncs.NullValue) And (.O2 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .O2 = g_CU.storeY(szTableUOM, "O2", .O2)
            End If
         End With
      Next
   End If

   If colMap(32) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- N2 Conversion"
      For Each oGas In colGasAdd
         With oGas
            If (.N2 <> StdFuncs.NullValue) And (.N2 <> 0) Then
               lblProcessDepth.Caption = .LagDepthMD
               DoEvents
               .N2 = g_CU.storeY(szTableUOM, "N2", .N2)
            End If
         End With
      Next
   End If
   '==========================================================

exit_sub:
   Exit Sub
   
err_handler:
   StdFuncs.TraceMsg "Error GasDataUOMConversion"
   Resume exit_sub
Resume
End Sub


Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
   ReleaseObject rsData
   ReleaseObject colSurvey
   ReleaseObject colMudAdd
   ReleaseObject colGasAdd
End Sub


Private Sub SaveSurveyData()
Dim oSuveyPoint As CSurveyPt
Dim sSQL As String
Dim lSurveySeq As Long

   On Error GoTo err_handler
   
   RWEB_Open
   Set rsData.ActiveConnection = g_Conn
   
   lSurveySeq = 0
   
   For Each oSuveyPoint In colSurvey
      
'      lblProcess.Caption = "Saving Depth " & oGas.LagDepthMD
'      DoEvents
      lblProcessDepth.Caption = oSuveyPoint.MeasuredDepth
      DoEvents
      
      If oSuveyPoint.SurveyPointID = "" Then
         rsData.AddNew
         lSurveySeq = lSurveySeq + 1
         
         rsData.Fields("Dir_Survey_ID").Value = g_SurveyID
         rsData.Fields("Station_Seq").Value = lSurveySeq
      Else
         'oGas.GasID = Replace(oGas.GasID, "{", "")
         'oGas.GasID = Replace(oGas.GasID, "}", "")
         
         'rs.Find "GDAuto=" & SqlChar(oGas.GasID)
         rsData.Close
         sSQL = "SELECT * FROM Dir_Survey_Station WHERE Station_ID=" & SqlChar(oSuveyPoint.SurveyPointID)
         rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
         
         If rsData.BOF Or rsData.EOF Then
            GoTo TryNext
         End If
      End If
      
      rsData.Fields("Survey_Entry_Type").Value = "Imp"
      rsData.Fields("Survey_Point_Type_ID").Value = "Nml"
      
      If oSuveyPoint.SurveyPointID = "" Then
         'rsData.Fields("HoleID").Value = g_HoleID
      
         'Final conversion
         oSuveyPoint.MeasuredDepth = g_CU.storeY(szTableUOM, "Survey_Depth", oSuveyPoint.MeasuredDepth)
      
         rsData.Fields("Survey_Depth").Value = oSuveyPoint.MeasuredDepth
      End If
      
   'End If
   
      If colMap(3) <> -1 Then
         If oSuveyPoint.Inclination <> StdFuncs.NullValue Then
            rsData.Fields("Inclination").Value = oSuveyPoint.Inclination
         Else
            rsData.Fields("Inclination").Value = Null
         End If
      End If
      
      If colMap(4) <> -1 Then
         If oSuveyPoint.Azimuth <> StdFuncs.NullValue Then
            rsData.Fields("Azimuth").Value = oSuveyPoint.Azimuth
         Else
            rsData.Fields("Azimuth").Value = Null
         End If
      End If
      
      If colMap(5) <> -1 Then
         If oSuveyPoint.TrueVerticalDepth <> StdFuncs.NullValue Then
            rsData.Fields("TVDRT").Value = oSuveyPoint.TrueVerticalDepth
         Else
            rsData.Fields("TVDRT").Value = Null
         End If
      End If
      
      If colMap(6) <> -1 Then
         If oSuveyPoint.TrueVerticalDepthSS <> StdFuncs.NullValue Then
            rsData.Fields("TVDSS").Value = oSuveyPoint.TrueVerticalDepthSS
         Else
            rsData.Fields("TVDSS").Value = Null
         End If
      End If
      
      If colMap(7) <> -1 Then
         If oSuveyPoint.VerticalSection <> StdFuncs.NullValue Then
            rsData.Fields("Vert_Section").Value = oSuveyPoint.VerticalSection
         Else
            rsData.Fields("Vert_Section").Value = Null
         End If
      End If
      
      If colMap(8) <> -1 Then
         If oSuveyPoint.NorthSouth <> StdFuncs.NullValue Then
            rsData.Fields("Local_Y").Value = oSuveyPoint.NorthSouth
         Else
            rsData.Fields("Local_Y").Value = Null
         End If
      End If
      
      If colMap(9) <> -1 Then
         If oSuveyPoint.EastWest <> StdFuncs.NullValue Then
            rsData.Fields("Local_X").Value = oSuveyPoint.EastWest
         Else
            rsData.Fields("Local_X").Value = Null
         End If
      End If
      
      If colMap(10) <> -1 Then
         If oSuveyPoint.DogLegSeverity <> StdFuncs.NullValue Then
            rsData.Fields("DLS").Value = oSuveyPoint.DogLegSeverity
         Else
            rsData.Fields("DLS").Value = Null
         End If
      End If
      
      If colMap(11) <> -1 Then
         If oSuveyPoint.BuildRate <> StdFuncs.NullValue Then
            rsData.Fields("Build_Rate").Value = oSuveyPoint.BuildRate
         Else
            rsData.Fields("Build_Rate").Value = Null
         End If
      End If
      
      If colMap(12) <> -1 Then
         If oSuveyPoint.TurnRate <> StdFuncs.NullValue Then
            rsData.Fields("Walk_Rate").Value = oSuveyPoint.TurnRate
         Else
            rsData.Fields("Walk_Rate").Value = Null
         End If
      End If
      
      If colMap(13) <> -1 Then
         If oSuveyPoint.Northing <> StdFuncs.NullValue Then
            rsData.Fields("UTM_Y").Value = oSuveyPoint.Northing
         Else
            rsData.Fields("UTM_Y").Value = Null
         End If
      End If
      
      If colMap(14) <> -1 Then
         If oSuveyPoint.Easting <> StdFuncs.NullValue Then
            rsData.Fields("UTM_X").Value = oSuveyPoint.Easting
         Else
            rsData.Fields("UTM_X").Value = Null
         End If
      End If
      
      If oSuveyPoint.Comments <> CStr(StdFuncs.NullValue) Then
         rsData.Fields("Comments").Value = oSuveyPoint.Comments
      Else
         rsData.Fields("Comments").Value = Null
      End If
      
      rsData.Fields("Survey_Type_ID").Value = StdFuncs.SurveyTypeID
      
      'AS-20140430
      If (StdFuncs.ImportGeoPosition) Then
         
         'Latitude Degree
         If colMap(15) <> -1 Then
            If oSuveyPoint.LatDegree <> StdFuncs.NullValue Then
               rsData.Fields("Lat_Deg").Value = oSuveyPoint.LatDegree
            Else
               rsData.Fields("Lat_Deg").Value = Null
            End If
         End If
         
         'Latitude Minute
         If colMap(16) <> -1 Then
            If oSuveyPoint.LatMinute <> StdFuncs.NullValue Then
               rsData.Fields("Lat_Min").Value = oSuveyPoint.LatMinute
            Else
               rsData.Fields("Lat_Min").Value = Null
            End If
         End If
         
         'Latitude Second
         If colMap(17) <> -1 Then
            If oSuveyPoint.LatSecond <> StdFuncs.NullValue Then
               rsData.Fields("Lat_Sec").Value = oSuveyPoint.LatSecond
            Else
               rsData.Fields("Lat_Sec").Value = Null
            End If
         End If
         
'         'Latitude Hemisphere
'         'if value = N, Lat_Deg is positive value
'         'if value <> N, we assume the value is S, Lat_Deg is negative value
'         If colMap(18) <> -1 Then
'            If oSuveyPoint.LatHemi <> StdFuncs.NullValue And _
'               oSuveyPoint.LatDegree <> StdFuncs.NullValue Then
'
'                  If UCase(oSuveyPoint.LatHemi) <> "N" Then
'                     rsData.Fields("Lat_Deg").Value = -1 * rsData.Fields("Lat_Deg").Value
'                  End If
'
'            End If
'         End If
         
         
         
         'Longitude Degree
         If colMap(19) <> -1 Then
            If oSuveyPoint.LongDegree <> StdFuncs.NullValue Then
               rsData.Fields("Long_Deg").Value = oSuveyPoint.LongDegree
            Else
               rsData.Fields("Long_Deg").Value = Null
            End If
         End If
         
         'Longitude Minute
         If colMap(20) <> -1 Then
            If oSuveyPoint.LongMinute <> StdFuncs.NullValue Then
               rsData.Fields("Long_Min").Value = oSuveyPoint.LongMinute
            Else
               rsData.Fields("Long_Min").Value = Null
            End If
         End If
         
         'Longitude Second
         If colMap(21) <> -1 Then
            If oSuveyPoint.LongSecond <> StdFuncs.NullValue Then
               rsData.Fields("Long_Sec").Value = oSuveyPoint.LongSecond
            Else
               rsData.Fields("Long_Sec").Value = Null
            End If
         End If
         
'         'Longitude Hemisphere
'         'if value = E, Long_Deg is positive value
'         'if value <> E, we assume the value is W, Long_Deg is negative value
'         If colMap(22) <> -1 Then
'            If oSuveyPoint.LongHemi <> StdFuncs.NullValue And _
'               oSuveyPoint.LongDegree <> StdFuncs.NullValue Then
'
'                  If UCase(oSuveyPoint.LongHemi) <> "E" Then
'                     rsData.Fields("Long_Deg").Value = -1 * rsData.Fields("Long_Deg").Value
'                  End If
'
'            End If
'         End If
         
      End If
      
      
      rsData.Update
      'rs.UpdateBatch
TryNext:
   Next
   RWEB_Close
   
exit_sub:
   ReleaseObject oSuveyPoint
   Exit Sub
   
err_handler:
   'Me.Enabled = True
   LogError Err.Number, Err.Description, App.EXEName & "\" & Me.Name & ".SaveSurveyData()"
   Resume exit_sub
Resume
End Sub


Private Sub SaveGasData()
Dim oGas As CGas
Dim sSQL As String

   On Error GoTo err_handler
   
   RWEB_Open
   Set rsData.ActiveConnection = g_Conn
   For Each oGas In colGasAdd
      
'      lblProcess.Caption = "Saving Depth " & oGas.LagDepthMD
'      DoEvents
      lblProcessDepth.Caption = oGas.LagDepthMD
      DoEvents
      
      If oGas.GasID = "" Then
         rsData.AddNew
      Else
         'oGas.GasID = Replace(oGas.GasID, "{", "")
         'oGas.GasID = Replace(oGas.GasID, "}", "")
         
         'rs.Find "GDAuto=" & SqlChar(oGas.GasID)
         rsData.Close
         sSQL = "SELECT * FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID) & " AND GDAuto=" & SqlChar(oGas.GasID)
         rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
         
         If rsData.BOF Or rsData.EOF Then
            rsData.Close
            sSQL = "SELECT * FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
            RWEB_Open
            'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
            rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
            rsData.Find "GDAuto=" & SqlChar(oGas.GasID)
            If rsData.BOF Or rsData.EOF Then
               GoTo TryNext
            End If
         End If
      End If
      
      If oGas.GasID = "" Then
         rsData.Fields("HoleID").Value = g_HoleID
      
         'Final conversion
         oGas.LagDepthMD = g_CU.storeY(szTableUOM, "LagDepthMD", oGas.LagDepthMD)
      
         rsData.Fields("LagDepthMD").Value = oGas.LagDepthMD
      End If
      
   'End If
   
      If colMap(2) <> -1 Then
         If oGas.TotalGas <> StdFuncs.NullValue Then
            rsData.Fields("TotalGas").Value = oGas.TotalGas
         Else
            rsData.Fields("TotalGas").Value = Null
         End If
      End If
      
      If colMap(3) <> -1 Then
         If oGas.C1 <> StdFuncs.NullValue Then
            rsData.Fields("C1").Value = oGas.C1
         Else
            rsData.Fields("C1").Value = Null
         End If
      End If
      
      If colMap(4) <> -1 Then
         If oGas.C2 <> StdFuncs.NullValue Then
            rsData.Fields("C2").Value = oGas.C2
         Else
            rsData.Fields("C2").Value = Null
         End If
      End If
      
      If colMap(5) <> -1 Then
         If oGas.C3 <> StdFuncs.NullValue Then
            rsData.Fields("C3").Value = oGas.C3
         Else
            rsData.Fields("C3").Value = Null
         End If
      End If
      
      If colMap(6) <> -1 Then
         If oGas.iC4 <> StdFuncs.NullValue Then
            rsData.Fields("iC4").Value = oGas.iC4
         Else
            rsData.Fields("iC4").Value = Null
         End If
      End If
      
      If colMap(7) <> -1 Then
         If oGas.nC4 <> StdFuncs.NullValue Then
            rsData.Fields("nC4").Value = oGas.nC4
         Else
            rsData.Fields("nC4").Value = Null
         End If
      End If
      
      If colMap(8) <> -1 Then
         If oGas.iC5 <> StdFuncs.NullValue Then
            rsData.Fields("iC5").Value = oGas.iC5
         Else
            rsData.Fields("iC5").Value = Null
         End If
      End If
      
      If colMap(9) <> -1 Then
         If oGas.nC5 <> StdFuncs.NullValue Then
            rsData.Fields("nC5").Value = oGas.nC5
         Else
            rsData.Fields("nC5").Value = Null
         End If
      End If
      
      '==========================================================
      'YFC20250929 Penambahan Field From Source UnOrganic
      '==========================================================
      If colMap(10) <> -1 Then
         If oGas.TotalGasIn <> StdFuncs.NullValue Then
            rsData.Fields("TotalGasIn").Value = oGas.TotalGasIn
         Else
            rsData.Fields("TotalGasIn").Value = Null
         End If
      End If
      
      If colMap(11) <> -1 Then
         If oGas.C1In <> StdFuncs.NullValue Then
            rsData.Fields("C1In").Value = oGas.C1In
         Else
            rsData.Fields("C1In").Value = Null
         End If
      End If
      
      If colMap(12) <> -1 Then
         If oGas.C2In <> StdFuncs.NullValue Then
            rsData.Fields("C2In").Value = oGas.C2In
         Else
            rsData.Fields("C2In").Value = Null
         End If
      End If
      
      If colMap(13) <> -1 Then
         If oGas.C3In <> StdFuncs.NullValue Then
            rsData.Fields("C3In").Value = oGas.C3In
         Else
            rsData.Fields("C3In").Value = Null
         End If
      End If
      
      If colMap(14) <> -1 Then
         If oGas.iC4In <> StdFuncs.NullValue Then
            rsData.Fields("iC4In").Value = oGas.iC4In
         Else
            rsData.Fields("iC4In").Value = Null
         End If
      End If
      
      If colMap(15) <> -1 Then
         If oGas.nC4In <> StdFuncs.NullValue Then
            rsData.Fields("nC4In").Value = oGas.nC4In
         Else
            rsData.Fields("nC4In").Value = Null
         End If
      End If
      
      If colMap(16) <> -1 Then
         If oGas.iC5In <> StdFuncs.NullValue Then
            rsData.Fields("iC5In").Value = oGas.iC5In
         Else
            rsData.Fields("iC5In").Value = Null
         End If
      End If
      
      If colMap(17) <> -1 Then
         If oGas.nC5In <> StdFuncs.NullValue Then
            rsData.Fields("nC5In").Value = oGas.nC5In
         Else
            rsData.Fields("nC5In").Value = Null
         End If
      End If
      
      
      
      If colMap(18) <> -1 Then
         If oGas.TotalGasNet <> StdFuncs.NullValue Then
            rsData.Fields("TotalGasNet").Value = oGas.TotalGasNet
         Else
            rsData.Fields("TotalGasNet").Value = Null
         End If
      End If
      
      If colMap(19) <> -1 Then
         If oGas.C1Net <> StdFuncs.NullValue Then
            rsData.Fields("C1Net").Value = oGas.C1Net
         Else
            rsData.Fields("C1Net").Value = Null
         End If
      End If
      
      If colMap(20) <> -1 Then
         If oGas.C2Net <> StdFuncs.NullValue Then
            rsData.Fields("C2Net").Value = oGas.C2Net
         Else
            rsData.Fields("C2Net").Value = Null
         End If
      End If
      
      If colMap(21) <> -1 Then
         If oGas.C3Net <> StdFuncs.NullValue Then
            rsData.Fields("C3Net").Value = oGas.C3Net
         Else
            rsData.Fields("C3Net").Value = Null
         End If
      End If
      
      If colMap(22) <> -1 Then
         If oGas.iC4Net <> StdFuncs.NullValue Then
            rsData.Fields("iC4Net").Value = oGas.iC4Net
         Else
            rsData.Fields("iC4Net").Value = Null
         End If
      End If
      
      If colMap(23) <> -1 Then
         If oGas.nC4Net <> StdFuncs.NullValue Then
            rsData.Fields("nC4Net").Value = oGas.nC4Net
         Else
            rsData.Fields("nC4Net").Value = Null
         End If
      End If
      
      If colMap(24) <> -1 Then
         If oGas.iC5Net <> StdFuncs.NullValue Then
            rsData.Fields("iC5Net").Value = oGas.iC5Net
         Else
            rsData.Fields("iC5Net").Value = Null
         End If
      End If
      
      If colMap(25) <> -1 Then
         If oGas.nC5Net <> StdFuncs.NullValue Then
            rsData.Fields("nC5Net").Value = oGas.nC5Net
         Else
            rsData.Fields("nC5Net").Value = Null
         End If
      End If
      '==========================================================

      
      'ARS-20120625
      If colMap(26) <> -1 Then
         If oGas.CO2 <> StdFuncs.NullValue Then
            rsData.Fields("CO2").Value = oGas.CO2
         Else
            rsData.Fields("CO2").Value = Null
         End If
      End If
      
      If colMap(27) <> -1 Then
         If oGas.H2S <> StdFuncs.NullValue Then
            rsData.Fields("H2S").Value = oGas.H2S
         Else
            rsData.Fields("H2S").Value = Null
         End If
      End If
      'end of ARS-20120625
      
      '==========================================================
      'YFC20250929 Penambahan Field From Source UnOrganic
      '==========================================================
      If colMap(28) <> -1 Then
         If oGas.He <> StdFuncs.NullValue Then
            rsData.Fields("He").Value = oGas.He
         Else
            rsData.Fields("He").Value = Null
         End If
      End If
      
      If colMap(29) <> -1 Then
         If oGas.H2 <> StdFuncs.NullValue Then
            rsData.Fields("H2").Value = oGas.H2
         Else
            rsData.Fields("H2").Value = Null
         End If
      End If
      
      If colMap(30) <> -1 Then
         If oGas.Argon <> StdFuncs.NullValue Then
            rsData.Fields("Argon").Value = oGas.Argon
         Else
            rsData.Fields("Argon").Value = Null
         End If
      End If
      
      If colMap(31) <> -1 Then
         If oGas.O2 <> StdFuncs.NullValue Then
            rsData.Fields("O2").Value = oGas.O2
         Else
            rsData.Fields("O2").Value = Null
         End If
      End If
      
      If colMap(32) <> -1 Then
         If oGas.N2 <> StdFuncs.NullValue Then
            rsData.Fields("N2").Value = oGas.N2
         Else
            rsData.Fields("N2").Value = Null
         End If
      End If
      '==========================================================

      rsData.Update
      'rs.UpdateBatch
TryNext:
   Next
   RWEB_Close
   
exit_sub:
   ReleaseObject oGas
   Exit Sub
   
err_handler:
   'Me.Enabled = True
   LogError Err.Number, Err.Description, App.EXEName & "\" & Me.Name & ".SaveGasData()"
   Resume exit_sub
Resume
End Sub


Private Sub SaveDrillingData()
Dim oMud As CMud
Dim sSQL As String

On Error GoTo err_handler

   RWEB_Open
   Set rsData.ActiveConnection = g_Conn
   For Each oMud In colMudAdd
      
      'lblProcess.Caption = "Saving Depth " & oMud.DepthMD
      lblProcessDepth.Caption = oMud.DepthMD
      DoEvents
      
      If oMud.MudID = "" Then
         rsData.AddNew
      Else
         
         'rs.Find "MLDAuto=" & SqlChar(oMud.MudID)
         rsData.Close
         sSQL = "SELECT * FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID) & " AND MLDAuto=" & SqlChar(oMud.MudID)
         rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
         
         If rsData.BOF Or rsData.EOF Then
            rsData.Close
            sSQL = "SELECT * FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID)
            RWEB_Open
            'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
            rsData.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
            rsData.Find "MLDAuto=" & SqlChar(oMud.MudID)
            If rsData.BOF Or rsData.EOF Then
               GoTo TryNext
            End If
         End If
      End If
      
      If oMud.MudID = "" Then
         rsData.Fields("HoleID").Value = g_HoleID
      
         'Final conversion
         oMud.DepthMD = g_CU.storeY(szTableUOM, "DepthMD", oMud.DepthMD)
      
         rsData.Fields("DepthMD").Value = oMud.DepthMD
      End If
      
   
      If colMap(2) <> -1 Then
         If oMud.ROP <> StdFuncs.NullValue Then
            rsData.Fields("ROP").Value = oMud.ROP
         Else
            rsData.Fields("ROP").Value = Null
         End If
      End If
   
      If colMap(3) <> -1 Then
         If oMud.Torque <> StdFuncs.NullValue Then
            rsData.Fields("Torque").Value = oMud.Torque
         Else
            rsData.Fields("Torque").Value = Null
         End If
      End If
   
      If colMap(4) <> -1 Then
         If oMud.WOB <> StdFuncs.NullValue Then
            rsData.Fields("WOB").Value = oMud.WOB
         Else
            rsData.Fields("WOB").Value = Null
         End If
      End If
   
      If colMap(5) <> -1 Then
         If oMud.MudWeightIn <> StdFuncs.NullValue Then
            rsData.Fields("MWIn").Value = oMud.MudWeightIn
         Else
            rsData.Fields("MWIn").Value = Null
         End If
      End If
   
      If colMap(6) <> -1 Then
         If oMud.MudWeightOut <> StdFuncs.NullValue Then
            rsData.Fields("MWOut").Value = oMud.MudWeightOut
         Else
            rsData.Fields("MWOut").Value = Null
         End If
      End If
   
      If colMap(7) <> -1 Then
         If oMud.TempIn <> StdFuncs.NullValue Then
            rsData.Fields("TempIn").Value = oMud.TempIn
         Else
            rsData.Fields("TempIn").Value = Null
         End If
      End If
   
      If colMap(8) <> -1 Then
         If oMud.TempOut <> StdFuncs.NullValue Then
            rsData.Fields("TempOut").Value = oMud.TempOut
         Else
            rsData.Fields("TempOut").Value = Null
         End If
      End If
   
      If colMap(9) <> -1 Then
         If oMud.DXC <> StdFuncs.NullValue Then
            rsData.Fields("DXC").Value = oMud.DXC
         Else
            rsData.Fields("DXC").Value = Null
         End If
      End If
   
      If colMap(10) <> -1 Then
         If oMud.RPM <> StdFuncs.NullValue Then
            rsData.Fields("RPM").Value = oMud.RPM
         Else
            rsData.Fields("RPM").Value = Null
         End If
      End If
   
      If colMap(11) <> -1 Then
         If oMud.SPP <> StdFuncs.NullValue Then
            rsData.Fields("SPP").Value = oMud.SPP
         Else
            rsData.Fields("SPP").Value = Null
         End If
      End If
   
      If colMap(12) <> -1 Then
         If oMud.FlowRate <> StdFuncs.NullValue Then
            rsData.Fields("FlowRate").Value = oMud.FlowRate
         Else
            rsData.Fields("FlowRate").Value = Null
         End If
      End If
   
      If colMap(13) <> -1 Then
         If oMud.RotatingHrs <> StdFuncs.NullValue Then
            rsData.Fields("RotatingHrs").Value = oMud.RotatingHrs
         Else
            rsData.Fields("RotatingHrs").Value = Null
         End If
      End If
   
      If colMap(14) <> -1 Then
         If oMud.DrillHrs <> StdFuncs.NullValue Then
            rsData.Fields("DrillHrs").Value = oMud.DrillHrs
         Else
            rsData.Fields("DrillHrs").Value = Null
         End If
      End If
   
      If colMap(15) <> -1 Then
         If oMud.Bitm <> StdFuncs.NullValue Then
            rsData.Fields("Bitm").Value = oMud.Bitm
         Else
            rsData.Fields("Bitm").Value = Null
         End If
      End If
   
      If colMap(16) <> -1 Then
         If oMud.BitRevs <> StdFuncs.NullValue Then
            rsData.Fields("BitRevs").Value = oMud.BitRevs
         Else
            rsData.Fields("BitRevs").Value = Null
         End If
      End If
   
      If colMap(17) <> -1 Then
         If oMud.PVT <> StdFuncs.NullValue Then
            rsData.Fields("PVT").Value = oMud.PVT
         Else
            rsData.Fields("PVT").Value = Null
         End If
      End If
   
    
      rsData.Update
      'rs.UpdateBatch
TryNext:
   Next
   RWEB_Close
   
   
exit_sub:
   ReleaseObject oMud
   Exit Sub
   
err_handler:
   'Me.Enabled = True
   LogError Err.Number, Err.Description, App.EXEName & "\" & Me.Name & ".SaveDrillingData()"
   Resume exit_sub
Resume
End Sub

