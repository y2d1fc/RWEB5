VERSION 5.00
Begin VB.Form frmPartnerAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Interest"
   ClientHeight    =   2655
   ClientLeft      =   1215
   ClientTop       =   2055
   ClientWidth     =   7245
   ControlBox      =   0   'False
   HelpContextID   =   44
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2655
   ScaleWidth      =   7245
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3720
      TabIndex        =   4
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "Add"
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Interest Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   6975
      Begin VB.TextBox txtParticipatingInterest 
         Height          =   315
         Left            =   1890
         TabIndex        =   2
         Top             =   1380
         Width           =   1245
      End
      Begin VB.TextBox txtBlockInterest 
         Height          =   315
         Left            =   1890
         TabIndex        =   1
         Top             =   900
         Width           =   1245
      End
      Begin VB.TextBox txtPartner 
         Height          =   315
         Left            =   1890
         MaxLength       =   50
         TabIndex        =   0
         Top             =   420
         Width           =   4935
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Participating Interest %"
         Height          =   375
         Left            =   30
         TabIndex        =   9
         Top             =   1470
         Width           =   1785
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Block Interest %"
         Height          =   375
         Left            =   480
         TabIndex        =   8
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Partner"
         Height          =   375
         Left            =   450
         TabIndex        =   7
         Top             =   480
         Width           =   1335
      End
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Well :"
      Height          =   375
      Left            =   360
      TabIndex        =   6
      Top             =   960
      Width           =   495
   End
End
Attribute VB_Name = "frmPartnerAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 44
Option Explicit
Dim isAdd As Boolean
Public Retval As Integer
Public sPartner As String
Public fBlockInterest As Double
Public fParticipatingInterest As Double


Public Sub InitialiseAdd()
    Retval = ok
    isAdd = True
    btnAction.Caption = "Add"
    frmPartnerAddEdit.Caption = "Add Interest"
      ' Display the initial information on the form
    txtPartner.Text = ""
    txtBlockInterest.Text = ""
    txtParticipatingInterest.Text = ""
    ControlsChanged Me, True
    'xCentre Me
End Sub


Public Sub InitialiseEdit()
    ' We're editing an existing Partner
    Retval = ok
    isAdd = False
    btnAction.Caption = "OK"
    frmPartnerAddEdit.Caption = "Edit Existing Interest"
    ' Display the initial information on the form
    txtPartner.Text = sPartner
    txtBlockInterest.Text = fBlockInterest
    txtParticipatingInterest.Text = fParticipatingInterest
    ControlsChanged Me, False
    'xCentre Me
    
    LockFormControls Me
    btnCancel.Enabled = True
    
End Sub


Private Function ValidatePartner() As String
    
    ' Partner Validation goes here
    ValidatePartner = ""
    
    ' Mandatory fields
    If Not (Len(Trim(txtPartner.Text)) > 0) Then
        ValidatePartner = "Partner" & VMANDATORY
        Call MoveToTextBox(txtPartner)
        
    ' Double fields contain numeric info only
    ElseIf Not (IsValidDouble(txtBlockInterest.Text)) Then
        ValidatePartner = "Block_Interest" & VNOTDOUBLE
        Call MoveToTextBox(txtBlockInterest)

    ElseIf Not (IsValidDouble(txtParticipatingInterest.Text)) Then
        ValidatePartner = "Participating_Interest" & VNOTDOUBLE
        Call MoveToTextBox(txtParticipatingInterest)
        
    ' Block_Interest < 100
    ElseIf S2D(txtBlockInterest.Text) > 100# Then
        ValidatePartner = "Block_Interest must be less than/equal to 100.0"
        Call MoveToTextBox(txtBlockInterest)

    ' Participating_Interest < 100
    ElseIf S2D(txtParticipatingInterest.Text) > 100# Then
        ValidatePartner = "Participating_Interest must be less than/equal to 100.0"
        Call MoveToTextBox(txtParticipatingInterest)
        
    End If

End Function


Private Sub btnAction_Click()
Dim sError As String
    
   ' Validate this information
   sError = ValidatePartner()
   
   If Len(sError) = 0 Then
      ' No validation errors
      sPartner = txtPartner.Text
      fBlockInterest = val(txtBlockInterest.Text)
      fParticipatingInterest = val(txtParticipatingInterest.Text)
      
      ' Tell the calling function everything is hunky dory
      Retval = ok
      Hide
   Else
      MsgBox (VERRORMSG & sError)
   End If
End Sub


Private Sub btnCancel_Click()
   Retval = Cancel
   Hide
End Sub


Private Sub Form_Activate()
   On Error Resume Next
   txtPartner.SetFocus
End Sub


Private Sub Form_Load()
    ' ## Configure uniform font style for all controls
    modMain.FontFormControls Me
    
    ' ## Check module level security
    modMain.LockFormControls Me, "EDITWELL"
End Sub

Private Sub Form_Resize()
Dim sCtrlWidth As Single

   sCtrlWidth = btnAction.Width + btnCancel.Width + (Screen.TwipsPerPixelX * 8)
   btnAction.Left = (Me.ScaleWidth / 2) - (sCtrlWidth / 2)
   btnCancel.Left = btnAction.Left + btnAction.Width + (Screen.TwipsPerPixelX * 8)
   
End Sub


Private Sub txtBlockInterest_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
      SendKeys "{TAB}"
   Else
      'Call TruncateField(txtBlockInterest, 11) '7) 'Allow 100.1234567
   End If
End Sub


Private Sub txtParticipatingInterest_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
      SendKeys "{TAB}"
   Else
      'Call TruncateField(txtParticipatingInterest, 11) '7) 'Allow 100.1234567
   End If
End Sub


Private Sub txtPartner_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
      SendKeys "{TAB}"
   Else
      'Call TruncateField(txtPartner, 50)
   End If
End Sub

