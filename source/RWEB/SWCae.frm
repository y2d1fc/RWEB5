VERSION 5.00
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Begin VB.Form frmSWCAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SWC - Add / Edit"
   ClientHeight    =   6210
   ClientLeft      =   2370
   ClientTop       =   1620
   ClientWidth     =   6075
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6210
   ScaleWidth      =   6075
   ShowInTaskbar   =   0   'False
   Begin VB.Data dsSWCLoggingRuns 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\MYDOCU~1\GEOSYS\WELL.MDB"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Wireline Run Table"
      Top             =   5760
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Data dsSWCLoggingSuite 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\MYDOCU~1\GEOSYS\WELL.MDB"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   4560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Wireline Header Table"
      Top             =   5760
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   12
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   1920
      TabIndex        =   11
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "SWC - Header Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5535
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5775
      Begin VB.TextBox txtGunType 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   3120
         Width           =   3375
      End
      Begin VB.TextBox txtHoleSize 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   2640
         Width           =   3375
      End
      Begin VB.TextBox txtMudWeight 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   2160
         Width           =   3375
      End
      Begin VB.TextBox txtMudType 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   1680
         Width           =   3375
      End
      Begin VB.TextBox txtSuite 
         Height          =   375
         Left            =   5280
         TabIndex        =   2
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtCorrelationRef 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   5040
         Width           =   3375
      End
      Begin VB.TextBox txtGeologists 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   4560
         Width           =   3375
      End
      Begin VB.TextBox txtEngineers 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   4080
         Width           =   3375
      End
      Begin VB.TextBox txtServiceCompany 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   3600
         Width           =   3375
      End
      Begin VB.TextBox txtSWCRunNumber 
         Height          =   375
         Left            =   5280
         TabIndex        =   3
         Top             =   720
         Width           =   375
      End
      Begin VB.TextBox txtRunDate 
         BackColor       =   &H00C0C0C0&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   1200
         Width           =   3375
      End
      Begin MSDBCtls.DBCombo dbcSWCLoggingRuns 
         Bindings        =   "SWCae.frx":0000
         Height          =   315
         Left            =   1800
         TabIndex        =   26
         Top             =   720
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   "Run Number"
         BoundColumn     =   "Run Number"
         Text            =   "dbcSWCLoggingRuns"
      End
      Begin MSDBCtls.DBCombo dbcSWCLoggingSuite 
         Bindings        =   "SWCae.frx":001F
         DataField       =   "Run Number"
         DataSource      =   "dsSWCLoggingRuns"
         Height          =   315
         Left            =   1800
         TabIndex        =   25
         Top             =   240
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   "Suite"
         BoundColumn     =   "Suite"
         Text            =   "dbcSWCLoggingSuite"
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Gun Type"
         Height          =   255
         Left            =   360
         TabIndex        =   24
         Top             =   3240
         Width           =   1335
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Size (Inches)"
         Height          =   255
         Left            =   360
         TabIndex        =   23
         Top             =   2760
         Width           =   1335
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Weight (ppg)"
         Height          =   255
         Left            =   360
         TabIndex        =   22
         Top             =   2280
         Width           =   1335
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Type"
         Height          =   255
         Left            =   480
         TabIndex        =   21
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Logging Suite"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Correlation Reference"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   5160
         Width           =   1575
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Geologists"
         Height          =   255
         Left            =   600
         TabIndex        =   17
         Top             =   4680
         Width           =   1095
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Engineers"
         Height          =   255
         Left            =   600
         TabIndex        =   16
         Top             =   4200
         Width           =   1095
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Company"
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   3720
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "SWC Run Number"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "SWC Run Date"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1320
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmSWCAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public RetVal As Integer
Private isAdd As Boolean

Public sLoggingSuite As String
Public sSWCRunDate As String
Public sSWCRunNumber As String
Public sMudType As String
Public sMudWeight As String
Public sHoleSize As String
Public sGunType As String
Public sServiceCompany As String
Public sEngineers As String
Public sGeologists As String
Public sCorrelationRef As String



Private Sub btnCancel_Click()
    RetVal = Cancel
    Hide

End Sub


Public Sub InitialiseAdd()
    
    ' We're adding a new SWC Run
    RetVal = OK
    isAdd = True
    btnOK.Caption = "Add"
    frmSWCAddEdit.Caption = "Add SWC Run"
    
    ' Display the initial information on the form
    txtSuite.Text = ""
    txtRunDate.Text = Date
    txtSWCRunNumber.Text = ""
    txtMudType.Text = ""
    txtMudWeight.Text = ""
    txtHoleSize.Text = ""
    txtGunType.Text = ""
    txtServiceCompany.Text = ""
    txtEngineers.Text = ""
    txtGeologists.Text = ""
    txtCorrelationRef.Text = ""
    
    Centre Me
    

End Sub

Private Sub btnOK_Click()
    Dim sError As String
    
    ' Validate this information
    sError = ValidateSWCHeader()
    
    If Len(sError) = 0 Then
        ' No validation errors
        sLoggingSuite = txtSuite.Text
        sSWCRunDate = txtRunDate.Text
        sSWCRunNumber = txtSWCRunNumber.Text
        sMudType = txtMudType.Text
        sMudWeight = txtMudWeight.Text
        sHoleSize = txtHoleSize.Text
        sGunType = txtGunType.Text
        sServiceCompany = txtServiceCompany.Text
        sEngineers = txtEngineers.Text
        sGeologists = txtGeologists.Text
        sCorrelationRef = txtCorrelationRef.Text
        ' Tell the calling function everything is hunky dory
        RetVal = OK
    
        ' Hide the form
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If

End Sub



Private Function ValidateSWCHeader()
    
    ' Target Validation goes here
    ValidateSWCHeader = ""
    
    ' Mandatory fields
    If Not (Len(txtSuite.Text) > 0) Then
        ValidateSWCHeader = "Suite" & VMANDATORY
        Call MoveToTextBox(txtSuite)
    ElseIf Not (Len(txtSWCRunNumber.Text) > 0) Then
        ValidateSWCHeader = "Run Number" & VMANDATORY
        Call MoveToTextBox(txtSWCRunNumber)
    ElseIf Not (Len(txtRunDate.Text) > 0) Then
        ValidateSWCHeader = "Run Date" & VMANDATORY
        Call MoveToTextBox(txtRunDate)
    ElseIf Not (IsValidDouble(txtMudWeight.Text)) Then
        ValidateSWCHeader = "Mud Weight " & VNOTDOUBLE
        Call MoveToTextBox(txtMudWeight)
    ElseIf Not (IsValidDouble(txtHoleSize.Text)) Then
        ValidateSWCHeader = "Hole Size" & VNOTDOUBLE
        Call MoveToTextBox(txtHoleSize)
    ElseIf Not (IsValidLong(txtSWCRunNumber.Text)) Then
        ValidateSWCHeader = "Hole Size " & VNOTLONG
        Call MoveToTextBox(txtSWCRunNumber)
    ElseIf Not (IsValidDate(txtRunDate.Text)) Then
        ValidateSWCHeader = "Date " & VNOTDATE
        Call MoveToTextBox(txtRunDate)

    
    End If

    
    
End Function

Public Sub InitialiseEdit()
    ' We're editing an existing SWC Header Record
    RetVal = OK
    isAdd = False
    btnOK.Caption = "OK"
    frmSWCAddEdit.Caption = "Edit Existing SWC Run"
    
    'Initialise the Loggingsuite data control and combo control
    dsSWCLoggingSuite.DatabaseName = sDBPathName
    dsSWCLoggingSuite.RecordSource = "SELECT * FROM [Wireline Header Table] " _
                                    & " ORDER BY [Suite]"
    dsMudSWCLoggingSuite.Refresh

    'Initialise the Logging Run Data and Combo Controls
    dsSWCLoggingRuns.DatabaseName = sDBPathName
    dsSWCLoggingRuns.RecordSource = "SELECT * FROM [Wireline Run Table] " _
                                    & " ORDER BY [Run Number]"
    dsMudSWCLoggingRuns.Refresh
    


    ' Display the initial information on the form
    dsSWCLoggingSuite.Recordset.FindFirst "[Suite] = " & sLoggingSuite
    cmbSWCLoggingSuite.Text = dsSWCLoggingSuite.Recordset.Fields("Suite").Value
    txtRunDate.Text = dsSWCloggingSuite.Recordset.Fields("
    txtServiceCompany.Text = sServiceCompany
    dbcSWCLoggingSuite.Text = sLoggingSuite
    txtSuite.Text = sLoggingSuite
    txtSWCRunNumber.Text = sSWCRunNumber
    txtMudType.Text = sMudType
    txtMudWeight.Text = sMudWeight
    txtHoleSize.Text = sHoleSize
    txtEngineers.Text = sEngineers
    txtGeologists.Text = sGeologists
    txtCorrelationRef.Text = sCorrelationRef
    txtGunType.Text = sGunType
    
    Centre Me

End Sub

Private Sub Form_Activate()
    txtSuite.SetFocus
End Sub

Private Sub txtCorrelationRef_KeyPress(KeyAscii As Integer)
Call TruncateField(txtCorrelationRef, 25)

End Sub


Private Sub txtEngineers_KeyPress(KeyAscii As Integer)
Call TruncateField(txtEngineers, 50)
End Sub


Private Sub txtGeologists_KeyPress(KeyAscii As Integer)
Call TruncateField(txtGeologists, 50)
End Sub


Private Sub txtGunType_KeyPress(KeyAscii As Integer)
Call TruncateField(txtGunType, 25)
End Sub


Private Sub txtMudType_KeyPress(KeyAscii As Integer)
Call TruncateField(txtMudType, 25)
End Sub


Private Sub txtRunDate_KeyPress(KeyAscii As Integer)
Call TruncateField(txtRunDate, 8)
End Sub


Private Sub txtServiceCompany_KeyPress(KeyAscii As Integer)
Call TruncateField(txtServiceCompany, 25)
End Sub


Private Sub txtSuite_KeyPress(KeyAscii As Integer)
Call TruncateField(txtSuite, 25)
End Sub


