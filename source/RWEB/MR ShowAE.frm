VERSION 5.00
Begin VB.Form frmShowsAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Show Interval - Add / Edit"
   ClientHeight    =   4470
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8070
   ClipControls    =   0   'False
   HelpContextID   =   55
   Icon            =   "MR ShowAE.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   4470
   ScaleWidth      =   8070
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Add Show"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   6600
      TabIndex        =   14
      Top             =   120
      Width           =   1335
      Begin VB.CommandButton btnAddShow 
         Caption         =   "&Add Show"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   6720
      TabIndex        =   13
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   6720
      TabIndex        =   12
      Top             =   3240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Show Interval"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4185
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6225
      Begin VB.TextBox txtShow 
         Height          =   1695
         Left            =   810
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   2340
         Width           =   4575
      End
      Begin VB.TextBox txtPercentRange 
         Height          =   315
         Left            =   2880
         TabIndex        =   4
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtBottomDepth 
         Height          =   315
         Left            =   2880
         TabIndex        =   3
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox txtTopDepth 
         Height          =   315
         Left            =   2880
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtMRDate 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   2880
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Show Description"
         Height          =   255
         Left            =   270
         TabIndex        =   11
         Top             =   2100
         Width           =   1815
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Percent Range"
         Height          =   255
         Left            =   480
         TabIndex        =   10
         Top             =   1710
         Width           =   2295
      End
      Begin VB.Label lblBottomDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Bottom Depth (x)"
         Height          =   255
         Left            =   480
         TabIndex        =   9
         Top             =   1260
         Width           =   2295
      End
      Begin VB.Label lblTopDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Top Depth (x)"
         Height          =   255
         Left            =   480
         TabIndex        =   8
         Top             =   780
         Width           =   2295
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Morning Report Date"
         Height          =   255
         Left            =   480
         TabIndex        =   7
         Top             =   300
         Width           =   2295
      End
   End
End
Attribute VB_Name = "frmShowsAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public dDate As Date
Public Retval As Integer
Private lOldButtonLeft As Long


Private Sub btnAddShow_Click()
'Dim dbShowqry As DAO.Database
'Dim rsShowqry As DAO.Recordset
Dim i As Integer
Dim sMsg
Dim sString As String
Dim sOld As String
'Dim bShows As Boolean
Dim sTopDepth, sBottomDepth As String
    
    
    Screen.MousePointer = vbHourglass
    
    ValidateInterval
    If Retval = ok Then
        sString = ""
        frmMorning.sReportText = ""
        ' Set up the screen
        
        CuttingsHeader_bEdit = False     ' Used by Sub Initialise, which is now
        CuttingsHeader_bShows = True     ' called by frmCuttingsHeader.Form_Load
                                         ' This change is to allow tdbgrid to initialise
                                         ' properly in unbound extended mode.
    
        Load frmCuttingsHeader
        Screen.MousePointer = vbDefault
        
        If frmCuttingsHeader.Retval = vbCancel Then
          Unload frmCuttingsHeader
        Else
       
     '    bShows = True
     '    Call frmCuttingsHeader.Initialise(False, True)  ## see comment above
          frmCuttingsHeader.Show vbModal
 
          sString = sString & frmMorning.sReportText
    
          i = txtShow.SelStart
          sOld = txtShow.Text
          txtShow.Text = Left$(sOld, i) & sString & _
            Mid$(sOld, i + 1, Len(sOld))
        End If
        
    End If
    Screen.MousePointer = vbDefault
End Sub
Private Sub btnCancel_Click()
    Retval = Cancel
    Hide
End Sub
Private Sub btnOK_Click()
    If ValidateInterval Then
        Retval = ok
        Hide
    End If
End Sub
Private Sub Form_Activate()
    txtTopDepth.SetFocus
End Sub

Private Sub Form_Load()
   FontFormControls Me
   
   'Security
   LockFormControls Me
   btnCancel.Enabled = True
   
End Sub


Private Sub txtBottomDepth_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys vbTab
End Sub

Private Sub txtBottomDepth_Validate(Cancel As Boolean)
  If Len(Trim(txtBottomDepth)) = 0 Then
    Cancel = False
    txtBottomDepth = ""
    Exit Sub
  End If
  
  If Not IsNumeric(txtBottomDepth.Text) Then
    MsgBox "Bottom Depth Must be numeric.", vbOKOnly, "Numeric Error"
    Call MoveToTextBox(txtBottomDepth)
    Cancel = True
  End If
End Sub

Private Sub txtPercentRange_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys vbTab
End Sub


Public Sub Initialise()
    Dim i As Integer
    'xCentre Me
End Sub


Public Sub InitialiseAdd()
    Initialise
    Me.Caption = "Add Hydrocarbon Show Interval"
    btnOk.Caption = "Add"
    btnCancel.Visible = True
    ControlsChanged Me, True
End Sub

Public Sub InitialiseEdit()
   Initialise
   If bWriteOK Then
      Me.Caption = "Edit Hydrocarbon Show Interval"
   Else
      Me.Caption = "View Hydrocarbon Show Interval"
   End If
   
   btnOk.Caption = "OK"
   btnCancel.Visible = True
   ControlsChanged Me, False
End Sub

Private Function ValidateInterval()
    Dim sValidate As String
    Dim i As Integer
    sValidate = ""
    ValidateInterval = False
    ' Interval* fields  are mandatory
    If Not (IsValidDouble(txtTopDepth.Text)) Or Len(txtTopDepth.Text) = 0 Then
            sValidate = "Top_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtTopDepth)
            GoTo ValidationError
    ElseIf (Not (IsValidDouble(txtBottomDepth.Text))) Or Len(txtBottomDepth.Text) = 0 Then
            sValidate = "Bottom_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtBottomDepth)
            GoTo ValidationError
    ElseIf Not (S2D(txtBottomDepth.Text)) > (S2D(txtTopDepth.Text)) Then
            sValidate = "Bottom_Depth Not Greater Than Top_Depth."
            Call MoveToTextBox(txtBottomDepth)
            GoTo ValidationError
    End If
    ValidateInterval = True
    Retval = ok
Exit Function
ValidationError:
    ' A validation error has occurred
     MsgBox (VERRORMSG & sValidate)
    ValidateInterval = False
    Retval = Cancel

End Function



Private Sub txtTopDepth_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys vbTab
End Sub

Private Sub txtTopDepth_Validate(Cancel As Boolean)
  
  If Len(Trim(txtTopDepth)) = 0 Then
    Cancel = False
    txtTopDepth = ""
    Exit Sub
  End If
  
  If Not IsNumeric(txtTopDepth.Text) Then
    MsgBox "Top Depth Must be numeric.", vbOKOnly, "Numeric Error"
    Call MoveToTextBox(txtTopDepth)
    Cancel = True
  End If

End Sub
