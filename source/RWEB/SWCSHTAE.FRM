VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmSWCShotsAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sidewall Cores"
   ClientHeight    =   6405
   ClientLeft      =   2820
   ClientTop       =   1365
   ClientWidth     =   6525
   Icon            =   "SWCSHTAE.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6405
   ScaleWidth      =   6525
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   21
      Top             =   5880
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   1680
      TabIndex        =   20
      Top             =   5880
      Width           =   1215
   End
   Begin VB.Frame Frame5 
      Caption         =   "Comments"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   240
      TabIndex        =   0
      Top             =   4440
      Width           =   6015
      Begin VB.TextBox txtSWCComments 
         Height          =   855
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   19
         Top             =   360
         Width           =   5655
      End
   End
   Begin TabDlg.SSTab sstSWCShots 
      Height          =   4095
      Left            =   240
      TabIndex        =   22
      Top             =   120
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   7223
      _Version        =   393216
      Tabs            =   4
      Tab             =   3
      TabsPerRow      =   4
      TabHeight       =   520
      TabCaption(0)   =   "Shots"
      TabPicture(0)   =   "SWCSHTAE.frx":000C
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame3"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Bullets"
      TabPicture(1)   =   "SWCSHTAE.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame6"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Log Data"
      TabPicture(2)   =   "SWCSHTAE.frx":0044
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame1"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Recovery"
      TabPicture(3)   =   "SWCSHTAE.frx":0060
      Tab(3).ControlEnabled=   -1  'True
      Tab(3).Control(0)=   "Frame2"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).ControlCount=   1
      Begin VB.Frame Frame3 
         Caption         =   "Shots"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2295
         Left            =   -74520
         TabIndex        =   40
         Top             =   600
         Width           =   4935
         Begin VB.TextBox txtSWCDepth 
            Height          =   375
            Left            =   2040
            TabIndex        =   3
            Top             =   1560
            Width           =   2535
         End
         Begin VB.TextBox txtSWCNumber 
            Height          =   375
            Left            =   2040
            TabIndex        =   2
            Top             =   960
            Width           =   2535
         End
         Begin VB.TextBox txtSWCShotNumber 
            Height          =   375
            Left            =   2040
            TabIndex        =   1
            Top             =   360
            Width           =   2535
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "SWC Depth"
            Height          =   255
            Index           =   11
            Left            =   480
            TabIndex        =   43
            Top             =   1680
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "SWC Number"
            Height          =   255
            Index           =   12
            Left            =   480
            TabIndex        =   42
            Top             =   1080
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Shot Number"
            Height          =   255
            Index           =   13
            Left            =   480
            TabIndex        =   41
            Top             =   480
            Width           =   1455
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Bullets"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   -74520
         TabIndex        =   34
         Top             =   600
         Width           =   4935
         Begin VB.TextBox txtSWCChargeType 
            Height          =   375
            Left            =   2040
            TabIndex        =   6
            Top             =   1200
            Width           =   2535
         End
         Begin VB.TextBox txtSWCWireLength 
            Height          =   375
            Left            =   2040
            TabIndex        =   8
            Top             =   2160
            Width           =   2535
         End
         Begin VB.TextBox txtSWCChargeSize 
            Height          =   375
            Left            =   2040
            TabIndex        =   7
            Top             =   1665
            Width           =   2535
         End
         Begin VB.ComboBox cmbRingSize 
            Height          =   375
            Left            =   2040
            TabIndex        =   5
            Top             =   720
            Width           =   2535
         End
         Begin VB.ComboBox cmbBulletType 
            Height          =   375
            Left            =   2040
            TabIndex        =   4
            Top             =   240
            Width           =   2535
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Charge Type"
            Height          =   255
            Index           =   17
            Left            =   480
            TabIndex        =   39
            Top             =   1320
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Wire Length"
            Height          =   255
            Index           =   18
            Left            =   480
            TabIndex        =   38
            Top             =   2280
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Charge Size"
            Height          =   255
            Index           =   19
            Left            =   480
            TabIndex        =   37
            Top             =   1800
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Ring Size"
            Height          =   255
            Index           =   20
            Left            =   480
            TabIndex        =   36
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Bullet Type"
            Height          =   255
            Index           =   21
            Left            =   480
            TabIndex        =   35
            Top             =   360
            Width           =   1455
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Results"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   480
         TabIndex        =   29
         Top             =   600
         Width           =   4935
         Begin VB.TextBox txtSWCTensionPull 
            Height          =   375
            Left            =   2040
            TabIndex        =   15
            Top             =   240
            Width           =   2535
         End
         Begin VB.TextBox txtSWCRecoveryLength 
            Height          =   375
            Left            =   2025
            TabIndex        =   16
            Top             =   720
            Width           =   2535
         End
         Begin VB.ComboBox cmbResult 
            Height          =   375
            Left            =   2040
            TabIndex        =   18
            Top             =   1680
            Width           =   2535
         End
         Begin VB.ComboBox cmbRecoveryQuality 
            Height          =   375
            Left            =   2040
            TabIndex        =   17
            Top             =   1200
            Width           =   2535
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Tension Pull (klbs)"
            Height          =   255
            Index           =   6
            Left            =   480
            TabIndex        =   33
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Result"
            Height          =   255
            Index           =   5
            Left            =   480
            TabIndex        =   32
            Top             =   1800
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Recovery Length (mm)"
            Height          =   255
            Index           =   4
            Left            =   240
            TabIndex        =   31
            Top             =   840
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Recovery Quality"
            Height          =   255
            Index           =   3
            Left            =   480
            TabIndex        =   30
            Top             =   1320
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Log Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3135
         Left            =   -74520
         TabIndex        =   23
         Top             =   600
         Width           =   4935
         Begin VB.TextBox txtSWCGR 
            Height          =   375
            Left            =   2040
            TabIndex        =   14
            Top             =   2640
            Width           =   2535
         End
         Begin VB.TextBox txtSWCSonic 
            Height          =   375
            Left            =   2040
            TabIndex        =   12
            Top             =   1665
            Width           =   2535
         End
         Begin VB.TextBox txtSWCHoleSize 
            Height          =   375
            Left            =   2040
            TabIndex        =   13
            Top             =   2145
            Width           =   2535
         End
         Begin VB.ComboBox cmbFormations 
            Height          =   375
            Left            =   2040
            TabIndex        =   9
            Top             =   240
            Width           =   2535
         End
         Begin VB.ComboBox cmbExpectedLithology 
            Height          =   375
            Left            =   2040
            TabIndex        =   11
            Top             =   1200
            Width           =   2535
         End
         Begin VB.ComboBox cmbShotType 
            Height          =   375
            Left            =   2040
            TabIndex        =   10
            Top             =   720
            Width           =   2535
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Gamma Ray (API)"
            Height          =   255
            Index           =   7
            Left            =   240
            TabIndex        =   44
            Top             =   2760
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Sonic Delta t (usec/m)"
            Height          =   255
            Index           =   15
            Left            =   240
            TabIndex        =   28
            Top             =   1800
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Shot Type"
            Height          =   255
            Index           =   14
            Left            =   480
            TabIndex        =   27
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Caliper Hole Size ("")"
            Height          =   255
            Index           =   2
            Left            =   480
            TabIndex        =   26
            Top             =   2280
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Expected Lithology"
            Height          =   255
            Index           =   1
            Left            =   480
            TabIndex        =   25
            Top             =   1320
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Formation"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   24
            Top             =   360
            Width           =   1695
         End
      End
   End
End
Attribute VB_Name = "frmSWCShotsAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public RetVal As Integer
Private bEditSWCShot As Boolean
Private bInsertSWCShot As Boolean
'Private rs_Shots As dao.Recordset, db As dao.Database

Public Sub InitialiseAdd()
On Error Resume Next
    Dim sSQL As String
    
    Caption = "Add SWC Shot"
    btnOK.Caption = "Add"
    btnCancel.Visible = True
    bEditSWCShot = False
    txtSWCShotNumber.Text = ""
    txtSWCNumber = ""
    txtSWCDepth.Text = ""
    txtSWCComments.Text = ""
    
    txtSWCChargeType.Text = ""
    txtSWCChargeSize.Text = ""
    txtSWCWireLength.Text = ""
    
    txtSWCGR.Text = ""
    txtSWCSonic.Text = ""
    txtSWCHoleSize.Text = ""
    txtSWCTensionPull.Text = ""
    txtSWCRecoveryLength.Text = ""
    
    
End Sub
Private Sub btnCancel_Click()
    RetVal = Cancel
    Hide
End Sub
Private Sub btnOK_Click()
    On Error Resume Next
    Dim sError As String
    ' Validate this information
    sError = ValidateSWCShots()
    If Len(sError) = 0 Then
        ' No validation errors
        ' Tell the calling function everything is hunky dory
        RetVal = OK
        ' Hide the form
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If

End Sub
Private Sub cmbBulletType_GotFocus()
    sstSWCShots.Tab = 1
End Sub
Private Sub cmbExpectedLithology_GotFocus()
    sstSWCShots.Tab = 2
End Sub

Private Sub cmbFormations_GotFocus()
    sstSWCShots.Tab = 2
End Sub

Private Sub cmbRecoveryQuality_GotFocus()
    sstSWCShots.Tab = 3
End Sub
Private Sub cmbResult_GotFocus()
    sstSWCShots.Tab = 3
End Sub
Private Sub cmbRingSize_GotFocus()
    sstSWCShots.Tab = 1
End Sub
Private Sub cmbShotType_GotFocus()
   sstSWCShots.Tab = 2
End Sub
Private Sub ComboBox1_Change()

End Sub


Private Sub Form_Activate()
    sstSWCShots.Tab = 0
    txtSWCShotNumber.SetFocus
End Sub

Private Sub Form_Load()
  Dim sSQL As String
  Dim rs_Formations As dao.Recordset
  
' setup formations combo
  sSQL = "SELECT [Well Formation Tops Table].[Formation Name] FROM [Well Table] INNER JOIN" _
    & " [Well Formation Tops Table] ON [Well Table].Sequence = " _
    & " [Well Formation Tops Table].[Well Sequence]" _
    & " WHERE ((([Well Formation Tops Table].[Well Sequence])= " & WellID & "))" _
    & " ORDER BY [Well Formation Tops Table].[Depth Prognosis MD]"
  Set Db = OpenDatabase(sdbpathname)
  Set rs_Formations = Db.OpenRecordset(sSQL, dbOpenForwardOnly)
  cmbFormations.Clear
  Do While Not rs_Formations.EOF
    cmbFormations.AddItem rs_Formations![Formation Name]
    rs_Formations.MoveNext
  Loop
  rs_Formations.Close
  Set rs_Formations = Nothing
  cmbFormations.Enabled = cmbFormations.ListCount > 0

' setup bullet types combo
  cmbBulletType.Clear
  Call SetupBulletType(cmbBulletType)
  cmbRingSize.Clear
  Call SetupRingSize(cmbRingSize)
  
' setup shot types combo
  cmbShotType.Clear
  Call SetupShotType(cmbShotType)
  
' setup expected lithologies combo
  cmbExpectedLithology.Clear
  Call SetupExpectedLithology(cmbExpectedLithology)
  
' setup recovery quality combo
  cmbRecoveryQuality.Clear
  Call SetupRecoveryQuality(cmbRecoveryQuality)
    
' setup result combo
  cmbResult.Clear
  Call SetupResult(cmbResult)
    
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    ' Block the user's cancel
    
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If

End Sub
Private Sub SetupBulletType(c As Control)
c.AddItem "Combo"
c.AddItem "Hard Rock - Standard"
c.AddItem "Hard Rock - Pinapple"
c.AddItem "California Soft"
c.AddItem "Texas Soft"
c.AddItem "Universal"
c.AddItem "Unspecified"
End Sub
Private Sub SetupRingSize(c As Control)
c.AddItem "Small"
c.AddItem "Medium"
c.AddItem "Large"
c.AddItem "Unspecified"
c.AddItem "No Ring"
End Sub
Private Sub SetupShotType(c As Control)
c.AddItem "Evaluation"
c.AddItem "Palynology"
c.AddItem "Other"
End Sub
Private Sub SetupExpectedLithology(c As Control)
    c.AddItem "Anhydrite"
    c.AddItem "Basalt"
    c.AddItem "Breccia"
    c.AddItem "Calcarenite"
    c.AddItem "Calcilutite"
    c.AddItem "Calcisiltite"
    c.AddItem "Chert"
    c.AddItem "Claystone"
    c.AddItem "Coal"
    c.AddItem "Conglomerate"
    c.AddItem "Coquina"
    c.AddItem "Dolerite"
    c.AddItem "Dolomite"
    c.AddItem "Gypsum"
    c.AddItem "Halite"
    c.AddItem "Limestone"
    c.AddItem "Marl"
    c.AddItem "Metasediments"
    c.AddItem "Mudstone"
    c.AddItem "Sandstone"
    c.AddItem "Shale"
    c.AddItem "Siltstone"
    c.AddItem "Volcanics"
End Sub
Private Sub SetupRecoveryQuality(c As Control)
c.AddItem "No Recovery"
c.AddItem "Very Poor"
c.AddItem "Poor"
c.AddItem "Fair"
c.AddItem "Good"
c.AddItem "Very Good"
c.AddItem "Excellent"
End Sub
Private Sub SetupResult(c As Control)
c.AddItem "Bought"
c.AddItem "Rejected"
c.AddItem "Empty"
c.AddItem "Lost In Hole"
c.AddItem "Misfire"
End Sub
Private Sub txtSWCChargeSize_GotFocus()
    sstSWCShots.Tab = 1
End Sub

Private Sub txtSWCChargeSize_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCChargeType_GotFocus()
    sstSWCShots.Tab = 1
End Sub
Private Sub txtSWCChargeType_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    Call TruncateField(txtSWCChargeType, 25)
  End If
    
End Sub
Private Function ValidateSWCShots()
    Dim sShotBM As String
    Dim sSQL As String
    Dim rsDunny As dao.Recordset
    
    On Error GoTo err_handler
   
    ValidateSWCShots = ""
    ' Mandatory fields
    If Not (Len(txtSWCShotNumber.Text) > 0) Then
        ValidateSWCShots = "Shot Number" & VMANDATORY
        Call MoveToTextBox(txtSWCShotNumber)
    ElseIf Not (Len(txtSWCNumber.Text) > 0) Then
        ValidateSWCShots = "SWC Number" & VMANDATORY
        Call MoveToTextBox(txtSWCNumber)
    ElseIf Not (Len(txtSWCDepth.Text) > 0) Then
        ValidateSWCShots = "SWC Depth" & VMANDATORY
        Call GotoTextBox(txtSWCDepth)
    End If
    'Check Double Fields
    If Not (IsValidDouble(txtSWCShotNumber.Text)) Then
        ValidateSWCShots = "Shot Number " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCShotNumber)
    ElseIf Not (IsValidDouble(txtSWCNumber.Text)) Then
        ValidateSWCShots = "SWC Number" & VNOTDOUBLE
        Call MoveToTextBox(txtSWCNumber)
    ElseIf Not (IsValidDouble(txtSWCDepth.Text)) Then
        ValidateSWCShots = "SWC Depth " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCDepth)
    ElseIf Not (IsValidDouble(txtSWCChargeSize.Text)) Then
        ValidateSWCShots = "Charge Size " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCChargeSize)
    ElseIf Not (IsValidDouble(txtSWCSonic.Text)) Then
        ValidateSWCShots = "Sonic " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCSonic)
    ElseIf Not (IsValidDouble(txtSWCGR.Text)) Then
        ValidateSWCShots = "GR " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCGR)
    ElseIf Not (IsValidDouble(txtSWCHoleSize.Text)) Then
        ValidateSWCShots = "Caliper Hole Size  " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCHoleSize)
    ElseIf Not (IsValidDouble(txtSWCWireLength.Text)) Then
        ValidateSWCShots = "Wire Length " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCWireLength)
    ElseIf Not (IsValidDouble(txtSWCTensionPull.Text)) Then
        ValidateSWCShots = "Tension Pull " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCTensionPull)
    ElseIf Not (IsValidDouble(txtSWCRecoveryLength.Text)) Then
        ValidateSWCShots = "SWC Recovery  " & VNOTDOUBLE
        Call MoveToTextBox(txtSWCRecoveryLength)
    End If
   'Check For Duplicate Shot Numbers, SWC Numbers and SWC Depths
    If Len(ValidateSWCShots) = 0 And Not (bEditSWCShot) And Not (bInsertSWCShot) Then
        sSQL = "SELECT * FROM [SWC Shot Table]" _
            & " WHERE [Well Sequence]=" & Str$(WellID) _
            & " AND [Header Sequence] = " & frmSWCMain.dsSWCLoggingSuite.Recordset.Fields("Sequence").Value _
            & " AND [Run Sequence] = " & frmSWCMain.dsSWCLoggingRuns.Recordset.Fields("Sequence").Value _
            & " ORDER BY [Sequence]"
        Set rsDunny = Db.OpenRecordset(sSQL, dbOpenDynaset)
        On Error Resume Next
        rsDunny.MoveLast
        On Error GoTo err_handler
        If Not rsDunny.EOF Then
            rsDunny.MoveFirst
            Dim lCount As Long
            lCount = rsDunny.RecordCount
'           Debug.Print lCount
            rsDunny.FindFirst "[Shot Number] = " & txtSWCShotNumber.Text
            If Not rsDunny.NoMatch Then
                ValidateSWCShots = " Shot Number" & VDUPLICATE
                Call MoveToTextBox(txtSWCShotNumber)
            End If
            rsDunny.FindFirst "[SWC Number] = " & txtSWCNumber.Text
            If Not rsDunny.NoMatch Then
                ValidateSWCShots = " SWC Number" & VDUPLICATE
                Call MoveToTextBox(txtSWCNumber)
            End If
            rsDunny.FindFirst "[SWC Depth] = " & txtSWCDepth.Text
            If Not rsDunny.NoMatch Then
                ValidateSWCShots = " SWC Depth" & VDUPLICATE
                Call MoveToTextBox(txtSWCDepth)
            End If
            Set rsDunny = Nothing
        End If
    End If

   'Check for zero length memo field.
   'If Not (Len(txtSWCComments.Text) > 0) Then
   '    txtSWCComments.Text = "<none>"
   'End If

End Function
Public Sub InitialiseEdit()
    On Error Resume Next
    
    ' Set up the edit screen
    Caption = "Edit SWC Shots  -  " & frmSWC.rs_Shots![Shot Number").Value
    btnOK.Caption = "OK"
    bEditSWCShot = True
    'btnOK.left = (frmSWCShotsAE.width - btnOK.width) / 2
   
    btnCancel.Visible = True
    'txtSWCDepth.SetFocus
    bStopChanges = False
    
End Sub
Public Sub InitialiseInsert()
    
    Caption = "Insert SWC Shot"
    btnOK.Caption = "Insert"
    btnCancel.Visible = True
    bEditSWCShot = False
    bInsertSWCShot = True
  
    txtSWCShotNumber.Text = ""
    txtSWCNumber = ""
    txtSWCDepth.Text = ""
    txtSWCComments.Text = ""
    txtSWCChargeType.Text = ""
    txtSWCChargeSize.Text = ""
    txtSWCWireLength.Text = ""
    txtSWCGR.Text = ""
    txtSWCSonic.Text = ""
    txtSWCHoleSize.Text = ""
    txtSWCTensionPull.Text = ""
    txtSWCRecoveryLength.Text = ""

End Sub
Private Sub txtSWCDepth_GotFocus()
    sstSWCShots.Tab = 0
End Sub

Private Sub txtSWCDepth_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCGR_GotFocus()
    sstSWCShots.Tab = 2
End Sub

Private Sub txtSWCGR_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCHoleSize_GotFocus()
    sstSWCShots.Tab = 2
End Sub

Private Sub txtSWCHoleSize_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCNumber_GotFocus()
    sstSWCShots.Tab = 0
End Sub

Private Sub txtSWCNumber_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCRecoveryLength_GotFocus()
    sstSWCShots.Tab = 3
End Sub

Private Sub txtSWCRecoveryLength_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCShotNumber_GotFocus()
    sstSWCShots.Tab = 0
End Sub

Private Sub txtSWCShotNumber_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCSonic_GotFocus()
    sstSWCShots.Tab = 2
End Sub

Private Sub txtSWCSonic_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCTensionPull_GotFocus()
        sstSWCShots.Tab = 3
End Sub

Private Sub txtSWCTensionPull_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub

Private Sub txtSWCWirelength_GotFocus()
    sstSWCShots.Tab = 1
End Sub


Private Sub txtSWCWireLength_KeyPress(keyascii As Integer)
  If keyascii = 13 Then
    SendKeys "{TAB}"
  Else
    '
  End If
End Sub
