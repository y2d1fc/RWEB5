VERSION 4.00
Begin VB.Form frmCuttRep 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cuttings Description Report"
   ClientHeight    =   2610
   ClientLeft      =   1845
   ClientTop       =   1590
   ClientWidth     =   6030
   ControlBox      =   0   'False
   Height          =   3015
   HelpContextID   =   1520
   Left            =   1785
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   Top             =   1245
   Width           =   6150
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4560
      TabIndex        =   10
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "Print"
      Height          =   375
      Left            =   4560
      TabIndex        =   9
      Top             =   720
      Width           =   1335
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Print Preview"
      Height          =   375
      Left            =   4560
      TabIndex        =   8
      Top             =   240
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Cuttings"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4215
      Begin VB.Data dsCuttings 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   ""
         Exclusive       =   0   'False
         Height          =   300
         Left            =   120
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   1920
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.TextBox txtBottom 
         Height          =   375
         Left            =   2880
         TabIndex        =   5
         Top             =   1680
         Width           =   1095
      End
      Begin VB.TextBox txtTop 
         Height          =   375
         Left            =   2880
         TabIndex        =   4
         Top             =   1200
         Width           =   1095
      End
      Begin VB.OptionButton optSome 
         Caption         =   "Print all cuttings between the interval :"
         Height          =   375
         Left            =   360
         TabIndex        =   3
         Top             =   840
         Width           =   3375
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Print all Cuttings for this Well"
         Height          =   255
         Left            =   360
         TabIndex        =   0
         Top             =   480
         Value           =   -1  'True
         Width           =   2895
      End
      Begin Crystal.CrystalReport crCuttings 
         Left            =   120
         Top             =   1440
         _version        =   327680
         _extentx        =   741
         _extenty        =   741
         _stockprops     =   0
         reportfilename  =   ""
         destination     =   0
         windowleft      =   0
         windowtop       =   0
         windowwidth     =   490
         windowheight    =   300
         windowtitle     =   "Cuttings Description Preview"
         windowborderstyle=   2
         windowcontrolbox=   -1  'True
         windowmaxbutton =   -1  'True
         windowminbutton =   -1  'True
         copiestoprinter =   1
         printfilename   =   ""
         printfiletype   =   0
         selectionformula=   ""
         groupselectionformula=   ""
         connect         =   ""
         username        =   ""
         reportsource    =   0
         boundreportheading=   ""
         boundreportfooter=   0   'False
         sqlquery        =   ""
         discardsaveddata=   0   'False
         windowcontrols  =   -1  'True
         printerdriver   =   ""
         printername     =   ""
         printerport     =   ""
         detailcopies    =   1
         printerstartpage=   0
         printerstoppage =   0
         printercollation=   2
         windowstate     =   0
         marginleft      =   0
         marginright     =   0
         margintop       =   0
         marginbottom    =   0
         printfileuserptnumberfmt=   0   'False
         printfileuserptdatefmt=   0   'False
         printfilecharsepseperator=   ""
         printfilecharsepquote=   ""
         emailsubject    =   ""
         emailmessage    =   ""
         emailtolist     =   ""
         emailcclist     =   ""
         emailvimbcclist =   ""
         progressdialog  =   -1  'True
         exchangeprofile =   ""
         exchangepassword=   ""
         exchangefolder  =   ""
         printfileodbcsource=   ""
         printfileodbcuser=   ""
         printfileodbcpassword=   ""
         printfileodbctable=   ""
         printfilelinesperpage=   60
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Bottom"
         Height          =   255
         Left            =   2160
         TabIndex        =   7
         Top             =   1680
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Top"
         Height          =   255
         Left            =   2280
         TabIndex        =   6
         Top             =   1200
         Width           =   495
      End
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   135
      Left            =   1320
      TabIndex        =   1
      Top             =   840
      Width           =   15
   End
End
Attribute VB_Name = "frmCuttRep"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit


Private dTop As Double
Private dBottom As Double

Public RetVal As Integer
Public Sub Initialise()
    
    Dim sMsg As String
    Dim i As Integer
    
    ' Default = all cuttings
    optAll.Value = True
    txtTop.Enabled = False
    txtBottom.Enabled = False
    
    ' Setup cuttings data source
    dsCuttings.DatabaseName = sDBPathName
    dsCuttings.RecordSource = "SELECT * FROM [Cuttings Description Header Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & ") ORDER BY [Interval Top Depth] ASC," _
                            & " [Interval Bottom Depth] ASC"
    dsCuttings.Refresh
    
    If dsCuttings.Recordset.EOF Then
        ' No cuttings to print
        sMsg = "     There are no cuttings for this Well." & Chr$(13) _
             & "Use Edit | Descriptions | Cuttings to add cuttings"
    
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "Cuttings Report")
        RetVal = Cancel
    Else
        ' There's at least one cutting!
        dsCuttings.Recordset.MoveFirst
        dTop = dsCuttings.Recordset.Fields("Interval Top Depth").Value
        dsCuttings.Recordset.MoveLast
        dBottom = dsCuttings.Recordset.Fields("Interval Bottom Depth").Value
        txtTop.Text = Str$(dTop)
        txtBottom.Text = Str$(dBottom)
        RetVal = OK
    End If
    
    Centre Me

End Sub


Private Sub PrintCuttingsReport(bPreview As Boolean)
    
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
    
    ShowStatus ("Loading Cuttings Report...")
    Screen.MousePointer = 11
    If bPEOpen Then
        dTop = S2D(txtTop)
        dBottom = S2D(txtBottom)
        
        sCrysFile = sCurrPath & "cuttings.rpt"
        If FileExist(sCrysFile) Then
            crCuttings.ReportFileName = sCrysFile
            
            'sMsg = "({Well Table.Well}='" & Trim(sWellName) & "') "
            sMsg = "({Cuttings Description Header Table.Well Sequence}=" & Str$(WellID) & ") "
'           sMsg = "({Well Table.Sequence}=" & Str$(WellID) & ") "
            
            ' Modify the selection formula if only some cuttings are printed
            If (optSome.Value) Then
                sMsg = sMsg & "and ({Cuttings Description Header Table.Interval Top Depth}<" & Str$(dBottom) _
                          & ") and ({Cuttings Description Header Table.Interval Bottom Depth}>" & Str$(dTop) & ")"
            End If
            
            
            crCuttings.SelectionFormula = sMsg
            If bPreview Then
                crCuttings.WindowTitle = "Cuttings Description Report Preview"
                crCuttings.WindowWidth = Screen.width / Screen.TwipsPerPixelX - 50
                crCuttings.WindowHeight = Screen.height / Screen.TwipsPerPixelY - 50
                crCuttings.WindowLeft = 25
                crCuttings.WindowTop = 25
                crCuttings.Destination = 0
            Else
                crCuttings.Destination = 1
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
                crCuttings.Formulas(0) = "Geologists= " & "'" & sGeos & "'"
            On Error GoTo 0
            
            'Send Current Date to Crystal - Inserts the wrong date in the Date field.
            crCuttings.Formulas(1) = "Date= Date (" & Str$(Year(Date)) & "," & Str$(Month(Date)) & "," & Str$(Day(Date)) & ")"
            
            
            
            ' Change the database locations
            ' There are only 12 tables in the morning report!
            ' Change this line if further tables are added!
            For i = 0 To 11
                crCuttings.DataFiles(i) = sDBPathName
            Next i
            
            ' Start the Preview
            'On Error Resume Next
            '    crCuttings.Action = 1
            'On Error GoTo 0
            
            i = crCuttings.PrintReport
            If (i <> 0) Then
                i = MsgBox("Print Engine Error : " & crCuttings.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
            End If

            
            If crCuttings.LastErrorNumber <> 0 Then
                crCuttings.LastErrorNumber = 0
                i = MsgBox("Print Engine Error : " & crCuttings.LastErrorString, _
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
        sMsg = "Can't find file 'CUTTINGS.RPT' - should be in " & sShortName & " directory"
        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "Morning Report")
    End If
    'frmCuttRep.Hide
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


Private Sub btnCancel_Click()
    Hide
End Sub


Private Sub btnPreview_Click()
    
    Dim i As Integer
    Dim sMsg As String
    
    
    If (optAll.Value) Or (optSome.Value And ValidateInterval) Then
        frmCuttRep.Enabled = False
        PrintCuttingsReport (True)
        frmCuttRep.Enabled = True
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
        frmCuttRep.Enabled = False
        PrintCuttingsReport (False)
        frmCuttRep.Enabled = True
    Else
        sMsg = "     Not a valid Interval." & Chr$(13) _
             & "Top and Bottom should be numeric, " & Chr$(13) _
             & "with Top less than/equal to Bottom"
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "Not a valid Interval")
    End If
    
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


