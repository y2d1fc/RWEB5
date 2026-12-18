VERSION 5.00
Begin VB.Form frmPlugAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Cement Plugs"
   ClientHeight    =   4125
   ClientLeft      =   1920
   ClientTop       =   2370
   ClientWidth     =   5385
   ControlBox      =   0   'False
   HelpContextID   =   46
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4125
   ScaleWidth      =   5385
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2865
      TabIndex        =   6
      Top             =   3690
      Width           =   1095
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "&Add"
      Height          =   375
      Left            =   1425
      TabIndex        =   5
      Top             =   3690
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cement Plug Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3435
      Left            =   210
      TabIndex        =   7
      Top             =   120
      Width           =   4965
      Begin VB.TextBox txtPlugName 
         Height          =   315
         Left            =   2490
         MaxLength       =   15
         TabIndex        =   1
         Top             =   720
         Width           =   1815
      End
      Begin VB.TextBox txtComments 
         Height          =   975
         Left            =   480
         MaxLength       =   80
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   2130
         Width           =   3975
      End
      Begin VB.TextBox txtTop 
         Height          =   315
         Left            =   2490
         MaxLength       =   8
         TabIndex        =   3
         Top             =   1425
         Width           =   1215
      End
      Begin VB.TextBox txtBottom 
         Height          =   315
         Left            =   2490
         MaxLength       =   8
         TabIndex        =   2
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtPlugNumber 
         Height          =   315
         Left            =   2490
         MaxLength       =   3
         TabIndex        =   0
         Top             =   375
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Plug Name"
         Height          =   255
         Left            =   615
         TabIndex        =   13
         Top             =   780
         Width           =   1785
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   375
         Left            =   330
         TabIndex        =   12
         Top             =   1860
         Width           =   915
      End
      Begin VB.Label lblTop_Plug 
         Alignment       =   1  'Right Justify
         Caption         =   "Top Depth (x MDRT)"
         Height          =   255
         Left            =   615
         TabIndex        =   11
         Top             =   1485
         Width           =   1785
      End
      Begin VB.Label lblBottom 
         Alignment       =   1  'Right Justify
         Caption         =   "Bottom Depth (x MDRT)"
         Height          =   255
         Left            =   615
         TabIndex        =   10
         Top             =   1110
         Width           =   1785
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Plug Number"
         Height          =   255
         Left            =   615
         TabIndex        =   9
         Top             =   435
         Width           =   1785
      End
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Well :"
      Height          =   375
      Left            =   360
      TabIndex        =   8
      Top             =   960
      Width           =   495
   End
End
Attribute VB_Name = "frmPlugAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 46
Option Explicit
Dim isAdd As Boolean
Public Retval As Integer
Public lPlugNumber As Long
Public fBottom As Variant
Public fTop As Variant
Public sComments As String
Public sPlugName As String 'ARS-20130126

Public Sub InitialiseAdd()
    ' We're adding a new Plug
    Retval = ok
    isAdd = True
    btnAction.Caption = "Add"
    frmPlugAddEdit.Caption = "Add Plug"
    ' Display the initial information on the form
    txtPlugNumber.Text = ""
    txtBottom.Text = ""
    txtTop.Text = ""
    txtComments.Text = ""
    txtPlugName.Text = ""   'ARS-20130126
End Sub
Public Sub InitialiseEdit()
  ' We're editing an existing Plug
    Retval = ok
    isAdd = False
    btnAction.Caption = "OK"
    frmPlugAddEdit.Caption = "Edit Existing Plug"
    
  ' Display the initial information on the form
    txtPlugNumber.Text = lPlugNumber
    txtBottom.Text = IIf(IsNull(fBottom), "", Format(fBottom, "0.00"))
    txtTop.Text = IIf(IsNull(fTop), "", Format(fTop, "0.00"))
    txtComments.Text = "" & Trim(sComments)
    
    txtPlugName.Text = "" & Trim(sPlugName) 'ARS-20130126
    
   LockFormControls Me, "EDITWELL"
   btnCancel.Enabled = True
   
End Sub
Private Function ValidatePlug() As String
   ' Plug Validation goes here
    ValidatePlug = ""
    ' Mandatory fields
    If Not (Len(txtPlugNumber.Text) > 0) Then
        ValidatePlug = "Plug_Number" & VMANDATORY
        Call MoveToTextBox(txtPlugNumber)
    ' Long fields contain long data only
    ElseIf Not (IsValidLong(txtPlugNumber.Text)) Then
        ValidatePlug = "Plug_Number" & VNOTVALIDNUMERIC
        Call MoveToTextBox(txtPlugNumber)
    ElseIf Not (IsValidDouble(txtBottom.Text)) Then
        ValidatePlug = "Bottom" & VNOTDOUBLE
        Call MoveToTextBox(txtBottom)
    ElseIf Not (IsValidDouble(txtTop.Text)) Then
        ValidatePlug = "Top" & VNOTDOUBLE
        Call MoveToTextBox(txtTop)
    ElseIf (S2D(txtBottom.Text) < S2D(txtTop.Text)) Then
        ValidatePlug = "Bottom must be LOWER than Top"
        Call MoveToTextBox(txtBottom)
    End If
End Function
Private Sub btnAction_Click()
    Dim sError As String
        ' Validate this information
    sError = ValidatePlug()
    If Len(sError) = 0 Then
        ' No validation errors
        On Error Resume Next
            lPlugNumber = S2L(txtPlugNumber.Text)
            fBottom = S2D(txtBottom.Text)
            fTop = S2D(txtTop.Text)
            sComments = txtComments.Text
            sPlugName = txtPlugName.Text   'ARS-20130126
        On Error GoTo 0
        ' Tell the calling function everything is hunky dory
        Retval = ok
        ' Hide the form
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
    txtPlugNumber.SetFocus
    txtPlugNumber.DataChanged = False
    txtBottom.DataChanged = False
    txtTop.DataChanged = False
    txtComments.DataChanged = False
    txtPlugName.DataChanged = False 'ARS-20130126
End Sub

Private Sub Form_Load()
  'xCentre Me
   FontFormControls Me
End Sub

Private Sub txtBottom_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    SendKeys "{TAB}"
  Else
    'Call TruncateField(txtBottom, 8)
  End If
End Sub
Private Sub txtComments_KeyPress(KeyAscii As Integer)
   'Call TruncateField(txtComments, 80)
End Sub
Private Sub txtPlugName_KeyPress(KeyAscii As Integer)
    'ARS-20130126
  If KeyAscii = 13 Then
    SendKeys "{TAB}"
  Else
    'Call TruncateField(txtPlugName, 15)
  End If
End Sub

Private Sub txtPlugNumber_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    SendKeys "{TAB}"
  Else
    'Call TruncateField(txtPlugNumber, 3)
  End If
End Sub
Private Sub txtTop_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    SendKeys "{TAB}"
  Else
    'Call TruncateField(txtTop, 8)
  End If
End Sub


