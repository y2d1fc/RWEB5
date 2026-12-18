VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FrmImport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Text Import Wizard"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6885
   Icon            =   "FrmImport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   6885
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrUnload 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   2040
      Top             =   5880
   End
   Begin VB.PictureBox picHeader 
      BackColor       =   &H00FFFFFF&
      Height          =   975
      Left            =   -120
      ScaleHeight     =   915
      ScaleWidth      =   7035
      TabIndex        =   33
      Top             =   -120
      Visible         =   0   'False
      Width           =   7095
      Begin VB.Label lblStep 
         BackStyle       =   0  'Transparent
         Caption         =   "What delimiter seperates your fields?  Select the appropriate delimiter and see how your text is affected in the preview below."
         Height          =   495
         Left            =   240
         TabIndex        =   35
         Top             =   465
         Width           =   6135
      End
      Begin VB.Image Image1 
         Height          =   750
         Left            =   6000
         Picture         =   "FrmImport.frx":0442
         Top             =   120
         Width           =   960
      End
      Begin VB.Label lblHeader 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Choose a Data Source and Destination"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   34
         Top             =   200
         Width           =   3720
      End
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   1560
      Top             =   5850
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   120
      TabIndex        =   19
      Top             =   5850
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "< &Previous"
      Enabled         =   0   'False
      Height          =   375
      Left            =   2800
      TabIndex        =   18
      Top             =   5850
      Width           =   1215
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "&Next >"
      Height          =   375
      Left            =   4080
      TabIndex        =   17
      Top             =   5850
      Width           =   1215
   End
   Begin VB.CommandButton cmdFinish 
      Caption         =   "&Finish"
      Default         =   -1  'True
      Enabled         =   0   'False
      Height          =   375
      Left            =   5520
      TabIndex        =   16
      Top             =   5850
      Width           =   1215
   End
   Begin VB.PictureBox picWizard 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5295
      Index           =   3
      Left            =   0
      Picture         =   "FrmImport.frx":2A04
      ScaleHeight     =   5295
      ScaleWidth      =   6975
      TabIndex        =   36
      Top             =   350
      Visible         =   0   'False
      Width           =   6975
      Begin VB.CheckBox chkFix 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Automatically Fix Invalid Field Names"
         Height          =   255
         Left            =   3720
         TabIndex        =   39
         Top             =   2640
         Value           =   1  'Checked
         Width           =   2895
      End
      Begin VB.TextBox txtName 
         Height          =   285
         Left            =   3720
         TabIndex        =   15
         Top             =   2280
         Width           =   2895
      End
      Begin VB.Label lblPercent 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   4590
         TabIndex        =   38
         Top             =   3720
         Width           =   60
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Table Name:"
         Height          =   195
         Left            =   2640
         TabIndex        =   37
         Top             =   2280
         Width           =   915
      End
   End
   Begin VB.PictureBox picWizard 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5620
      Index           =   0
      Left            =   0
      Picture         =   "FrmImport.frx":2D676
      ScaleHeight     =   5625
      ScaleWidth      =   6975
      TabIndex        =   28
      Top             =   0
      Width           =   6975
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   $"FrmImport.frx":5B108
         Height          =   1035
         Left            =   3120
         TabIndex        =   32
         Top             =   1320
         Width           =   3090
      End
      Begin VB.Label lblWelcome 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Text Import Wizard"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   3405
         TabIndex        =   31
         Top             =   360
         Width           =   2445
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5535
      Index           =   1
      Left            =   0
      ScaleHeight     =   5535
      ScaleWidth      =   6975
      TabIndex        =   20
      Top             =   0
      Visible         =   0   'False
      Width           =   6975
      Begin VB.CommandButton cmdTo 
         Caption         =   "..."
         Height          =   285
         Left            =   5880
         TabIndex        =   3
         Top             =   1920
         Width           =   375
      End
      Begin VB.CommandButton cmdFrom 
         Caption         =   "..."
         Height          =   285
         Left            =   5880
         TabIndex        =   1
         Top             =   1560
         Width           =   375
      End
      Begin VB.TextBox txtTo 
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Top             =   1920
         Width           =   3975
      End
      Begin VB.TextBox txtFrom 
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   1560
         Width           =   3975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Import &To:"
         Height          =   255
         Index           =   1
         Left            =   480
         TabIndex        =   30
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Import &From:"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   29
         Top             =   1560
         Width           =   975
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5535
      Index           =   2
      Left            =   0
      ScaleHeight     =   5535
      ScaleWidth      =   6855
      TabIndex        =   21
      Top             =   0
      Visible         =   0   'False
      Width           =   6855
      Begin VB.Frame fraDelimiter 
         Caption         =   "Choose the delimiter that seperates your fields:"
         Height          =   735
         Left            =   120
         TabIndex        =   25
         Top             =   960
         Width           =   6615
         Begin VB.OptionButton optDelimiter 
            Caption         =   "&Tab"
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   4
            Top             =   350
            Value           =   -1  'True
            Width           =   615
         End
         Begin VB.OptionButton optDelimiter 
            Caption         =   "S&emicolon"
            Height          =   195
            Index           =   1
            Left            =   1320
            TabIndex        =   5
            Top             =   350
            Width           =   1095
         End
         Begin VB.OptionButton optDelimiter 
            Caption         =   "&Comma"
            Height          =   195
            Index           =   2
            Left            =   2760
            TabIndex        =   6
            Top             =   350
            Width           =   855
         End
         Begin VB.OptionButton optDelimiter 
            Caption         =   "&Space"
            Height          =   195
            Index           =   3
            Left            =   3960
            TabIndex        =   7
            Top             =   350
            Width           =   855
         End
         Begin VB.OptionButton optDelimiter 
            Caption         =   "&Other"
            Height          =   195
            Index           =   4
            Left            =   5160
            TabIndex        =   8
            Top             =   350
            Width           =   735
         End
         Begin VB.TextBox txtOther 
            Height          =   285
            Left            =   6000
            TabIndex        =   9
            Top             =   320
            Width           =   330
         End
      End
      Begin VB.CheckBox chkFirstRow 
         Caption         =   "&First Row Contains Field Names"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   1870
         Width           =   2655
      End
      Begin VB.ComboBox cboQualifier 
         Height          =   315
         Left            =   5880
         TabIndex        =   11
         Text            =   "cboQualifier"
         Top             =   1860
         Width           =   855
      End
      Begin VB.Frame fraOptions 
         Caption         =   "Field Options"
         Height          =   735
         Left            =   120
         TabIndex        =   22
         Top             =   2760
         Width           =   6615
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   4560
            TabIndex        =   13
            Top             =   280
            Width           =   1695
         End
         Begin VB.TextBox txtField 
            Height          =   285
            Left            =   1440
            TabIndex        =   12
            Top             =   280
            Width           =   1530
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Field Name:"
            Height          =   195
            Index           =   0
            Left            =   480
            TabIndex        =   24
            Top             =   315
            Width           =   840
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Data Type:"
            Height          =   195
            Index           =   1
            Left            =   3600
            TabIndex        =   23
            Top             =   315
            Width           =   795
         End
      End
      Begin MSFlexGridLib.MSFlexGrid flxPreview 
         Height          =   1845
         Left            =   120
         TabIndex        =   14
         Top             =   3600
         Width           =   6645
         _ExtentX        =   11721
         _ExtentY        =   3254
         _Version        =   393216
         ForeColorFixed  =   -2147483640
         BackColorSel    =   12582912
         BackColorBkg    =   -2147483644
         GridColor       =   -2147483640
         GridColorFixed  =   -2147483640
         BorderStyle     =   0
         Appearance      =   0
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Text &Qualifier:"
         Height          =   195
         Left            =   4680
         TabIndex        =   27
         Top             =   1875
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   $"FrmImport.frx":5B1DB
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   26
         Top             =   2280
         Width           =   6735
      End
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   7080
      Y1              =   5655
      Y2              =   5655
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6960
      Y1              =   5640
      Y2              =   5640
   End
End
Attribute VB_Name = "FrmImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'ASCII import wizard by Richard Gardner
'April 17th, 2000

Private aryNameAndType As Variant
Private aryFields As Variant
Private intIndex As Integer
Private intStep As Integer
Private ASCIIFileName As String
Private AccessFileName As String
Private AccessTableName As String
Private Edited As Boolean
Private strDelimiter As String
Private Complete As Boolean


Private Sub ImportASCII()
    Dim dbMain As Database
    Dim rsMain As Recordset
    Dim intFound As Integer
    Dim strLine As String
    Dim intLoop As Integer
    Dim strFields As String
    Dim lngFileLen As Long
    Dim lngProgress As Long
    'Validate
    picWizard(3).MousePointer = vbHourglass
    If Dir(AccessFileName) = "" Or AccessFileName = "" Or ASCIIFileName = "" Or Dir(ASCIIFileName) = "" Then
        Err.Raise 100, "Import", "Bad File Name"
    End If
    lngFileLen = FileLen(ASCIIFileName)
    lngProgress = lngFileLen / 100
    Set dbMain = OpenDatabase(AccessFileName)
    On Error Resume Next
    dbMain.Execute "DROP TABLE " & AccessTableName & ";"
    On Error GoTo ErrHndl
    'Compile field information
    strFields = ""
    For intLoop = 1 To UBound(aryNameAndType)
        strFields = strFields & aryNameAndType(intLoop, 1) & " " & aryNameAndType(intLoop, 2) & ", "
    Next intLoop
    strFields = Mid(strFields, 1, Len(strFields) - 2)
    strFields = Replace(strFields, "AUTONUMBER", "COUNTER")
    dbMain.Execute "CREATE TABLE " & AccessTableName & "(" & strFields & ");"
    'Now import the text file into the new database
    Set rsMain = dbMain.OpenRecordset(AccessTableName)
    Open ASCIIFileName For Input As #1
    'Remove first row if it contains field names
    If chkFirstRow.Value = 1 Then
        Line Input #1, strLine
    End If
    On Error Resume Next
    Do While Not EOF(1)
        Line Input #1, strLine
        'Remove text qualifiers
        If InStr(strLine, cboQualifier.Text) <> 0 Then strLine = Replace(strLine, cboQualifier.Text, "")
        lngBytes = lngBytes + Len(strLine)
        rsMain.AddNew
        For intLoop = 1 To Len(strLine)
            intFound = InStr(strLine, strDelimiter)
            If intFound = 0 Then
                rsMain.Fields(intLoop - 1).Value = Trim$(strLine)
                Exit For
            End If
            rsMain.Fields(intLoop - 1).Value = Trim$(Mid(strLine, 1, intFound - 1))
            strLine = Mid(strLine, intFound + 1)
        Next intLoop
        rsMain.Update
        DoEvents
        'update progress
        lblPercent = Abs(CInt((lngBytes / lngFileLen) * 100 - 1)) & "% Complete"
    Loop
    Close #1
    DoEvents
    dbMain.Close
    picWizard(3).MousePointer = vbNormal
    lblPercent = "100% Complete"
    tmrUnload.Enabled = True
    Exit Sub
ErrHndl:
    Close
    picWizard(3).MousePointer = vbNormal
    cmdNext.Enabled = True
    cmdPrevious.Enabled = True
    cmdFinish.Enabled = False
    picWizard(intStep).Visible = False
    intStep = 2
    picWizard(intStep).Visible = True
    MsgBox Err.Description, vbInformation, "Error:"
End Sub

Private Function PreviewASCII(Delimiter As String)
    Dim intFound As Integer
    Dim intLoop As Integer
    Dim intRows As Integer
    Dim intStart As Integer
    Dim strLine As String
    Dim strGrid As String

    ReDim aryFields(0)
    ReDim aryNameAndType(0, 1 To 2)

    strDelimiter = Delimiter

    flxPreview.Clear
    flxPreview.Cols = 0
    flxPreview.Rows = 1

    FileName = ASCIIFileName

    On Error GoTo ErrHndl

    'Validate again
    If Dir(FileName) = "" Or FileName = "" Then
        ASCIIFileName = ""
        txtFrom = ""
        picWizard(intStep).Visible = False
        intStep = 1
        picWizard(intStep).Visible = True
        MsgBox "Bad file name!", vbInformation, "Error:"
        Exit Function
    End If

    'Remove junk from tablename

    'First, see how many fields there are
    Open FileName For Input As #1
    Line Input #1, strLine
    Close #1

    For intLoop = 1 To Len(strLine)
        intFound = InStr(strLine, Delimiter)
        If intFound = 0 Then
            ReDim Preserve aryFields(1 To UBound(aryFields) + 1)
            aryFields(intLoop) = Trim$(strLine)
            Exit For
        End If
        ReDim Preserve aryFields(1 To UBound(aryFields) + 1)
        aryFields(intLoop) = Trim$(Mid(strLine, 1, intFound - 1))
        strLine = Mid(strLine, intFound + 1)
    Next intLoop

    ReDim aryNameAndType(1 To UBound(aryFields), 1 To 2)
    For intLoop = 1 To UBound(aryFields)
        If chkFirstRow.Value = 1 Then
            aryNameAndType(intLoop, 1) = aryFields(intLoop)
        Else
            aryNameAndType(intLoop, 1) = "Field" & intLoop
        End If
        aryNameAndType(intLoop, 2) = "TEXT"
    Next intLoop

    'Add the columns
    For intLoop = 1 To UBound(aryFields)
        flxPreview.Cols = flxPreview.Cols + 1
        flxPreview.Col = intLoop - 1
        flxPreview.Row = 0
        flxPreview.Text = aryFields(intLoop)
    Next intLoop

    'Fill the grid with about 7 rows of data
    Open FileName For Input As #1

    intRows = 1
    flxPreview.Rows = 2

    Do While Not EOF(1)
        Line Input #1, strLine
        'Insert this row into the grid
        For intLoop = 1 To UBound(aryFields)
            intFound = InStr(strLine, Delimiter)
            If intFound = 0 Then
                strGrid = Trim$(strLine)
            Else
                strGrid = Trim$(Mid(strLine, 1, intFound - 1))
                strLine = Trim$(Mid(strLine, intFound + 1))
            End If
            'Insert strGrid
            flxPreview.Col = intLoop - 1
            flxPreview.Row = intRows
            flxPreview.Text = strGrid
        Next intLoop
        intLoop = intLoop + 1
        If intRows = 7 Then Exit Do
        intRows = intRows + 1
        flxPreview.Rows = flxPreview.Rows + 1
    Loop
    Close #1

    'Display the column captions
    flxPreview.Row = 0
    For intLoop = 1 To UBound(aryFields)
        flxPreview.Col = intLoop - 1
        flxPreview.Text = aryFields(intLoop)
    Next intLoop

    flxPreview.Rows = flxPreview.Rows - 1

    If chkFirstRow.Value = False Then
        flxPreview.Row = 0
        For intLoop = 1 To UBound(aryFields)
            flxPreview.Col = intLoop - 1
            flxPreview.Text = aryNameAndType(intLoop, 1)
        Next intLoop
    Else
        flxPreview.RemoveItem 1
    End If

    cmdFinish.Enabled = True

    Exit Function

ErrHndl:
    MsgBox Err.Description, vbInformation, "Error:"

End Function

Private Sub cboType_Click()
    SaveType
End Sub

Private Sub cboType_Change()
    SaveType
End Sub

Private Sub SaveType()
    If flxPreview.Col = -1 Then Exit Sub
    aryNameAndType(flxPreview.Col + 1, 2) = cboType.Text
End Sub

Private Sub chkFirstRow_Click()
    optDelimiter_Click (intIndex)
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdFinish_Click()
    Dim intLoop As Integer
    Dim strTrashCan As String
    Dim strTrash As String
    'check for junk and duplicate names
    Randomize
    cmdFinish.Enabled = False
    cmdPrevious.Enabled = False
    For intLoop = 1 To UBound(aryNameAndType, 1)
        If InStr(strTrashCan, aryNameAndType(intLoop, 1)) <> 0 Then
            If chkFix.Value = 1 Then
                aryNameAndType(intLoop, 1) = aryNameAndType(intLoop, 1) & Rnd * 100
            Else
                MsgBox "Duplicate field name '" & aryNameAndType(intLoop, 1) & "'", vbInformation, "Text Import Wizard"
                picWizard(intStep).Visible = False
                picWizard(2).Visible = True
                intStep = 2
                cmdNext.Enabled = True
                cmdFinish.Enabled = True
                Exit Sub
            End If
        Else
            strTrashCan = strTrashCan & "|" & aryNameAndType(intLoop, 1)
            strTrash = RemoveJunk(CStr(aryNameAndType(intLoop, 1)))
            If Len(strTrash) <> Len(aryNameAndType(intLoop, 1)) Or Len(strTrash) = 0 Then
                If chkFix.Value = 1 Then
                    aryNameAndType(intLoop, 1) = RemoveJunk(CStr(aryNameAndType(intLoop, 1)))
                    If Len(aryNameAndType(intLoop, 1)) = 0 Then aryNameAndType(intLoop, 1) = "Field" & intLoop
                Else
                    MsgBox "Invalid field name '" & aryNameAndType(intLoop, 1) & "'", vbInformation, "Text Import Wizard"
                    picWizard(intStep).Visible = False
                    picWizard(2).Visible = True
                    intStep = 2
                    cmdNext.Enabled = True
                    cmdFinish.Enabled = True
                    Exit Sub
                End If
            End If
        End If
    Next intLoop
    strTrash = txtName
    If Len(RemoveJunk(txtName)) <> Len(strTrash) Or Len(strTrash) = 0 Then
        If chkFix.Value = 1 Then
            txtName = RemoveJunk(CStr(txtName))
            If Len(txtName) = 0 Then txtName = "Table1"
        Else
            MsgBox "Invalid Table Name '" & txtName & "'", vbInformation, "Text Import Wizard"
            picWizard(intStep).Visible = False
            picWizard(3).Visible = True
            intStep = 3
            cmdNext.Enabled = True
            cmdFinish.Enabled = True
            Exit Sub
        End If
    End If
    ImportASCII
End Sub

Private Sub cmdFrom_Click()
    Dim intFound As Integer
    CD1.DialogTitle = "All Files"
    CD1.Filter = "All Files|*.*"
    CD1.ShowOpen
    ASCIIFileName = CD1.FileName
    If Len(CD1.FileName) > 25 Then
        intFound = InStr(20, CD1.FileName, "\")
        If intFound <> 0 Then
            CD1.FileName = Mid(ASCIIFileName, 1, intFound) & "...\" & CD1.FileTitle
        End If
    End If
    txtFrom = CD1.FileName
    CD1.FileName = ""
End Sub

Private Sub cmdTo_Click()
    Dim intFound As Integer
    CD1.DialogTitle = "Microsoft Access Files"
    CD1.Filter = "Microsoft Access Files|*.mdb"
    CD1.ShowOpen
    AccessFileName = CD1.FileName
    If Len(CD1.FileName) > 25 Then
        intFound = InStr(20, CD1.FileName, "\")
        If intFound <> 0 Then
            CD1.FileName = Mid(AccessFileName, 1, intFound) & "...\" & CD1.FileTitle
        End If
    End If
    txtTo = CD1.FileName
    If cmdNext.Enabled Then cmdNext.SetFocus
    CD1.FileName = ""
End Sub

Private Sub cmdNext_Click()
    If intStep = 0 Then cmdNext.Enabled = False: CheckFileNames
    cmdPrevious.Enabled = True
    picWizard(intStep).Visible = False
    intStep = intStep + 1
    If intStep + 1 = picWizard.Count Then cmdNext.Enabled = False
    If intStep = picWizard.Count Then intStep = intStep - 1
    picWizard(intStep).Visible = True
    picHeader.Visible = True
    DisplayCaption
    If intStep = 3 Then cmdFinish.Enabled = True
End Sub

Private Sub cmdPrevious_Click()
    picWizard(intStep).Visible = False
    cmdNext.Enabled = True
    cmdFinish.Enabled = False
    If intStep <= 1 Then picHeader.Visible = False: cmdPrevious.Enabled = False
    If intStep = 0 Then intStep = intStep + 1
    intStep = intStep - 1
    picWizard(intStep).Visible = True
    DisplayCaption
End Sub

Private Sub DisplayCaption()
    Select Case intStep
        Case 1
            lblHeader = "Choose a Data Source and Destination"
            lblStep = "Locate the ASCII Text file you wish to import data from and then locate the " & _
                    "Microsoft Acccess Database file to import data into."
            txtFrom.SetFocus
        Case 2
            lblHeader = "Specify Field Information"
            lblStep = "What delimiter seperates your fields?  Select the appropriate delimiter and " & _
                    "see how your text is affected in the preview below."
            'Since this is the screen where the preview is displayed, we need to refresh the preview grid
            If Not Edited Then Call optDelimiter_Click(intIndex)
            flxPreview.SetFocus
        Case 3
            lblHeader = "Finished!"
            lblStep = "Choose a Table Name for the Imported Text"
            txtName.SetFocus
            txtName.SelStart = 0
            txtName.SelLength = Len(txtName)
    End Select
End Sub

Private Sub flxPreview_Click()
    If flxPreview.Rows = 0 Then Exit Sub
    flxPreview.Row = 0
    flxPreview.RowSel = flxPreview.Rows - 1
    If flxPreview.Col = -1 Then Exit Sub
    txtField = aryNameAndType(flxPreview.Col + 1, 1)
    cboType.Text = aryNameAndType(flxPreview.Col + 1, 2)
    txtField.SetFocus
    txtField.SelStart = 0
    txtField.SelLength = Len(txtField)
End Sub

Private Sub Form_Load()
    flxPreview.Cols = 0
    cboQualifier.AddItem Chr$(34)
    cboQualifier.AddItem "'"
    cboQualifier.AddItem "{none}"
    cboQualifier.Text = "{none}"
    cboType.AddItem "DOUBLE"
    cboType.AddItem "NUMBER"
    cboType.AddItem "TEXT"
    cboType.AddItem "MEMO"
    cboType.AddItem "DATE/TIME"
    cboType.AddItem "CURRENCY"
    cboType.AddItem "AUTONUMBER"
    cboType.AddItem "YES/NO"
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not Complete Then
        Dim Answer As VbMsgBoxResult
        Answer = MsgBox("Cancel the Text Import Wizard?", vbQuestion + vbYesNo + vbDefaultButton2, "Text Import Wizard")
        If Answer = vbNo Then Cancel = True: Exit Sub
    End If
    Unload Me
    End 'Just incase it's stuck in the importing function
End Sub

Private Sub optDelimiter_Click(Index As Integer)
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
            txtOther.SetFocus
    End Select
End Sub

Private Sub tmrUnload_Timer()
    Complete = True
    Unload Me
End Sub

Private Sub txtField_Change()
    If flxPreview.Col = -1 Then Exit Sub
    aryNameAndType(flxPreview.Col + 1, 1) = txtField
    flxPreview.Row = 0
    flxPreview.Text = txtField
    flxPreview.RowSel = flxPreview.Rows - 1
End Sub

Private Sub txtField_LostFocus()
    Edited = True
End Sub

Private Sub txtName_Change()
    AccessTableName = txtName
End Sub

Private Sub txtTo_Change()
    CheckFileNames
End Sub

Private Sub txtFrom_Change()
    CheckFileNames
End Sub

Private Sub txtTo_LostFocus()
    If InStr(txtTo, "...") = 0 Then ASCIIFileName = txtTo
End Sub

Private Sub txtFrom_LostFocus()
    If InStr(txtFrom, "...") = 0 Then ASCIIFileName = txtFrom
End Sub

Private Sub txtOther_Change()
    PreviewASCII txtOther
End Sub

Private Sub CheckFileNames()
    If InStr(ASCIIFileName, "...") <> 0 Then txtFrom = "": ASCIIFileName = ""
    If InStr(AccessFileName, "...") <> 0 Then txtTo = "": AccessFileName = ""
    If Dir(ASCIIFileName) <> "" And txtFrom <> "" And Dir(AccessFileName) <> "" And txtTo <> "" Then
        cmdNext.Enabled = True
    Else
        cmdNext.Enabled = False
        cmdFinish.Enabled = False
    End If
End Sub

Private Function RemoveJunk(strData As String)
    Dim lngLoop As Long
    Dim strTmp As String
    Dim strChar As String
    For lngLoop = 1 To Len(strData)
        strChar = Mid(strData, lngLoop, 1)
        If strChar Like "[A-Z]" Or strChar Like "[a-z]" Or strChar Like "[0-9]" Then
            strTmp = strTmp & Mid(strData, lngLoop, 1)
        End If
        DoEvents
    Next lngLoop
    If Mid(strTmp, 1, 1) Like "#" Then strTmp = ""
    RemoveJunk = strTmp
End Function
