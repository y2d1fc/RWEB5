VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Begin VB.Form frmSWCDescRep 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SWC Description Report"
   ClientHeight    =   3948
   ClientLeft      =   2496
   ClientTop       =   2832
   ClientWidth     =   6336
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3948
   ScaleWidth      =   6336
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   4560
      TabIndex        =   9
      Top             =   0
      Width           =   1695
      Begin VB.CommandButton btnPrint 
         Caption         =   "Print"
         Height          =   375
         Left            =   240
         TabIndex        =   11
         Top             =   840
         Width           =   1215
      End
      Begin VB.CommandButton btnPreview 
         Caption         =   "Preview"
         Height          =   375
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Data dsSWCShots 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "SWC Shot Table"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Close"
      Height          =   375
      Left            =   4800
      TabIndex        =   7
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select SWC Cuttings"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   2160
      Visible         =   0   'False
      Width           =   4335
      Begin VB.OptionButton optAll 
         Caption         =   "Print all Cuttings for this Well"
         Height          =   255
         Left            =   360
         TabIndex        =   4
         Top             =   360
         Value           =   -1  'True
         Width           =   2895
      End
      Begin VB.OptionButton optSome 
         Caption         =   "Print all cuttings between the interval :"
         Height          =   375
         Left            =   360
         TabIndex        =   3
         Top             =   600
         Width           =   3375
      End
      Begin VB.TextBox txtTop 
         Height          =   375
         Left            =   960
         TabIndex        =   2
         Top             =   1080
         Width           =   1095
      End
      Begin VB.TextBox txtBottom 
         Height          =   375
         Left            =   2880
         TabIndex        =   1
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Data dsSWCCuttings 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   "C:\MYDOCU~1\GEOSYS\WELL.MDB"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   300
         Left            =   2640
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "SWC Descriptions Table"
         Top             =   120
         Visible         =   0   'False
         Width           =   1140
      End
      Begin Crystal.CrystalReport crSWCCuttings 
         Left            =   3840
         Top             =   120
         _ExtentX        =   593
         _ExtentY        =   593
         _Version        =   348160
         WindowLeft      =   0
         WindowTop       =   0
         WindowTitle     =   "Cuttings Description Preview"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowControls  =   -1  'True
         ProgressDialog  =   -1  'True
         PrintFileLinesPerPage=   60
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Top"
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Bottom"
         Height          =   255
         Left            =   2160
         TabIndex        =   5
         Top             =   1080
         Width           =   615
      End
   End
   Begin VB.PictureBox dbgSWCShots 
      Height          =   1935
      Left            =   120
      ScaleHeight     =   1884
      ScaleWidth      =   4284
      TabIndex        =   8
      Top             =   120
      Width           =   4335
   End
End
Attribute VB_Name = "frmSWCDescRep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Private dTop As Double
Private dBottom As Double
Private dTopSeq As Double
Private dBottomSeq As Double

Public RetVal As Integer

Private Sub btnCancel_Click()
    Hide
End Sub


Private Sub btnHelp_Click()

End Sub

Private Sub btnPreview_Click()
    Dim i As Integer
    Dim sMsg As String
    
    
    If (optAll.Value) Or (optSome.Value And ValidateInterval) Then
        frmSWCDescRep.Enabled = False
        
        PrintSWCCuttingsReport (True)
        frmSWCDescRep.Enabled = True
    Else
        sMsg = "     Not a valid Interval." & Chr$(13) _
             & "Top and Bottom should be numeric, " & Chr$(13) _
             & "with Top less than/equal to Bottom"
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "Not a valid Interval")
    End If

End Sub


Private Sub btnPrint_Click()
    Dim i As Integer
    Dim sMsg As String
    
    If (optAll.Value) Or (optSome.Value And ValidateInterval) Then
        frmSWCDescRep.Enabled = False
        PrintSWCCuttingsReport (False)
        frmSWCDescRep.Enabled = True
    Else
        sMsg = "     Not a valid Interval." & Chr$(13) _
             & "Top and Bottom should be numeric, " & Chr$(13) _
             & "with Top less than/equal to Bottom"
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "Not a valid Interval")
    End If

End Sub

Private Sub dbgSWCShots_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
' Call HighlightGridRow(dbgSWCShots, dsSWCShots)

End Sub

Private Sub dbgSWCShots_SelChange(Cancel As Integer)
 '   Call HighlightGridRow(dbgSWCShots, dsSWCShots)
    Cancel = True

End Sub


Private Sub optAll_Click()
    txtTop.Enabled = False
    txtBottom.Enabled = False

End Sub


Private Sub optSome_Click()
    txtTop.Enabled = True
    txtBottom.Enabled = True

End Sub


Private Sub txtBottom_GotFocus()
    optSome.Value = True
End Sub


Private Sub txtTop_GotFocus()
    optSome.Value = True
End Sub



Public Sub Initialise()
    Dim sMsg As String
    Dim i As Integer
    Dim iRunNumber As Integer
    
    ' Default = all SWC cuttings
    optAll.Value = True
    txtTop.Enabled = False
    txtBottom.Enabled = False
    
    'Set up Shot Data Source
    iRunNumber = frmSWCSelectRun.dsSWCHeader.Recordset.Fields("Run Number").Value
    dsSWCShots.DatabaseName = sDBPathName
    dsSWCShots.RecordSource = "SELECT * FROM [SWC Shot Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & "AND [Header Sequence] = " & Str$(iRunNumber) _
                            & ") ORDER BY [Shot Number] ASC"
                            
    dsSWCShots.Refresh
  ' dbgSWCShots.Rebind
    dbgSWCShots.Refresh
    
    If Not dsSWCShots.Recordset.EOF Then
  '      HighLightCurrentGridRow
    End If
    
    
    ' Setup cuttings data source
    dsSWCCuttings.DatabaseName = sDBPathName
    dsSWCCuttings.RecordSource = "SELECT * FROM [SWC Descriptions Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & "AND [Header Sequence] = " & Str$(iRunNumber) _
                            & ") ORDER BY [Shot Sequence] ASC," _
                            & " [Sequence] ASC"
    dsSWCCuttings.Refresh
    
    If dsSWCCuttings.Recordset.EOF Then
        ' No SWC cuttings to print
        sMsg = "     There are no SWC cuttings for this Well." & Chr$(13) _
             & "Use Edit | Descriptions | Cuttings to add SWC cuttings"
    
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "SWC Cuttings Report")
        RetVal = Cancel
    Else
        ' There's at least one cutting!
        dsSWCShots.Recordset.MoveFirst
        dTop = dsSWCShots.Recordset.Fields("Shot Number").Value
        dTopSeq = dsSWCShots.Recordset.Fields("Sequence").Value
        dsSWCShots.Recordset.MoveLast
        dBottom = dsSWCShots.Recordset.Fields("Shot Number").Value
        dBottomSeq = dsSWCShots.Recordset.Fields("Sequence").Value
        txtTop.Text = Str$(dTop)
        txtBottom.Text = Str$(dBottom)
        RetVal = OK
    End If
    
    Centre Me

End Sub

Private Sub HighLightCurrentGridRow()

'    Dim i As Integer
'    Dim bm As String
'
'
'    ' Clear the list of bookmarks
'    For i = 0 To dbgSWCShots.SelBookmarks.Count - 1
'        dbgSWCShots.SelBookmarks.Remove (i)
'    Next i
'
'    ' Add the current row to the bookmarks
'    ' dbgSWCShots.SelBookmarks.Add (dbgSWCShots.Bookmark)
'    dbgSWCShots.SelBookmarks.Add dsSWCShots.Recordset.Bookmark
'
'    ' Kill off that pesky cursor
'    dbgSWCShots.Col = 0
    
    ' Do things if there is a current cutting

End Sub

Private Sub PrintSWCCuttingsReport(bPreview As Boolean)
    Dim i  As Integer
    Dim sMsg As String
    Dim sGeos As String
    Dim sCrysFile As String
    Dim iJobNo As Integer
    Dim bError As Boolean
    Dim hWndCrystal As Integer
    Dim rcSet As Recordset
    Dim dbDummy As Database
    Dim bm As Variant
    Dim iRunNumber As Integer
    
    ShowStatus ("Loading SWC Cuttings Report...")
    Screen.MousePointer = 11
    iRunNumber = frmSWCSelectRun.dsSWCHeader.Recordset.Fields("Run Number").Value

    If bPEOpen Then
        dsSWCShots.Recordset.FindFirst "[Shot Number] = " & S2D(txtTop)
        dTopSeq = dsSWCShots.Recordset.Fields("Sequence").Value
        dsSWCShots.Recordset.FindFirst "[Shot Number] = " & S2D(txtBottom)
        dBottomSeq = dsSWCShots.Recordset.Fields("Sequence").Value
        
        dTop = dTopSeq
        dBottom = dBottomSeq
        
        sCrysFile = sCurrPath & "SWCDescp.rpt"
        If FileExist(sCrysFile) Then
            crSWCCuttings.ReportFileName = sCrysFile
            
            sMsg = "({SWC Descriptions Table.Well Sequence}=" & Str$(WellID) & ") " _
                    & "AND ({SWC Descriptions Table.Header Sequence}= " & Str$(iRunNumber) & ") "
            
            ' Modify the selection formula if only some cuttings are printed
            If (optSome.Value) Then
                sMsg = sMsg & "and ({SWC Descriptions Table.Shot Sequence}<=" & Str$(dBottom) _
                          & ") and ({SWC Descriptions Table.Shot Sequence}>=" & Str$(dTop) & ")"
            End If
            Debug.Print sMsg
            
            crSWCCuttings.SelectionFormula = sMsg
            If bPreview Then
                crSWCCuttings.WindowTitle = "SWC Cuttings Description Report Preview"
                crSWCCuttings.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
                crSWCCuttings.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
                crSWCCuttings.WindowLeft = 25
                crSWCCuttings.WindowTop = 25
                crSWCCuttings.Destination = 0
            Else
                crSWCCuttings.Destination = 1
            End If
            
            'Get Geologists
            On Error Resume Next
                Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
                Set rcSet = dbDummy.OpenRecordset("SELECT DISTINCT First([Name]) AS [Names] FROM [People] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) & " AND [Position]= 'Geologist'" _
                            & ")  GROUP BY[Name] HAVING Count([Name]) > 0")
                If Not rcSet.EOF Then
                    'rcSet.FindFirst "Date = #" & Format(ddate, "m/d/yy") & "#"
                    rcSet.MoveLast
                    i = rcSet.RecordCount
                    Debug.Print i
                    rcSet.MoveFirst
                    Debug.Print rcSet.Fields("Names").Value
                    sGeos = ""
                    Do While Not rcSet.EOF
                        sGeos = sGeos & rcSet.Fields("Names").Value & "   "
                        rcSet.MoveNext
                    Debug.Print sGeos
                    Loop
                    sGeos = Str(sGeos)
                Else
                    sGeos = ""
                End If
                rcSet.Close
                dbDummy.Close
                'crSWCCuttings.Formulas(0) = "Geologists= " & "'" & sGeos & "'"
            On Error GoTo 0
            
            'Send Current Date to Crystal - Inserts the wrong date in the Date field.
            'crSWCCuttings.Formulas(1) = "Date= Date (" & Str$(Year(Date)) & "," & Str$(Month(Date)) & "," & Str$(Day(Date)) & ")"
            
            
            
            ' Change the database locations
            ' There are only 12 tables in the morning report!
            ' Change this line if further tables are added!
            For i = 0 To 11
                crSWCCuttings.DataFiles(i) = sDBPathName
            Next i
            
            ' Start the Preview
            'On Error Resume Next
            '    crCuttings.Action = 1
            'On Error GoTo 0
            
            i = crSWCCuttings.PrintReport
            If (i <> 0) Then
                i = MsgBox("Print Engine Error : " & crSWCCuttings.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
            End If

            
            If crSWCCuttings.LastErrorNumber <> 0 Then
                crSWCCuttings.LastErrorNumber = 0
                i = MsgBox("Print Engine Error : " & crSWCCuttings.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
            Else
                ShowStatus ("")
                Screen.MousePointer = 0
                ' Wait here for the user to close the window
                If bPreview Then
                    hWndCrystal = GetActiveWindow()
                    While (IsWindow(hWndCrystal))
                        DoEvents
                    Wend
                End If
            End If
        End If
    Else
        sMsg = "Can't find file 'SWCDESCP.RPT' - should be in " & sShortName & " directory"
        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "SWC Descriptions")
    End If

End Sub

Private Function ValidateInterval() As Boolean

    
    If (IsValidDouble(txtTop)) And (IsValidDouble(txtBottom)) Then
        If (S2D(txtTop) <= S2D(txtBottom)) Then
            ValidateInterval = True
        Else
            ValidateInterval = False
        End If
    Else
        ValidateInterval = False
    End If

End Function

