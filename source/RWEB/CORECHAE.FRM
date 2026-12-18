VERSION 5.00
Begin VB.Form frmCoreChipAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Core Chip Add / Edit"
   ClientHeight    =   3090
   ClientLeft      =   3150
   ClientTop       =   3855
   ClientWidth     =   6345
   ControlBox      =   0   'False
   HelpContextID   =   6
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3090
   ScaleWidth      =   6345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3120
      TabIndex        =   8
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   1680
      TabIndex        =   7
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Core Chips"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6015
      Begin VB.TextBox txtCoreChipComments 
         Height          =   855
         Left            =   1770
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   1320
         Width           =   4095
      End
      Begin VB.TextBox txtCoreChipDepth 
         Height          =   315
         Left            =   1770
         TabIndex        =   2
         Top             =   840
         Width           =   1815
      End
      Begin VB.TextBox txtCoreChipNumber 
         Height          =   315
         Left            =   1770
         TabIndex        =   1
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   1320
         Width           =   1425
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Core Chip Depth (x)"
         Height          =   255
         Left            =   30
         TabIndex        =   5
         Top             =   900
         Width           =   1635
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Core Chip Number"
         Height          =   255
         Left            =   90
         TabIndex        =   4
         Top             =   420
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmCoreChipAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 6
Option Explicit


Public Retval As Integer
Public dEarliestDate As Date

Private bStopChanges As Boolean

'Private sCap As String
'Private Cu As Geol_UOM.UOM


Function InitialiseAdd()

   On Error Resume Next
    
   ' Set up the Add screen
   Caption = "Add Core Chips"
   btnOK.Caption = "Add"
   btnCancel.Visible = True
   txtCoreChipNumber.Text = ""
   txtCoreChipDepth.Text = ""
   txtCoreChipComments.Text = ""
   
   bStopChanges = False
   ControlsChanged Me, True
   'xCentre Me
  
'   Set Cu = New Geol_UOM.UOM
'   Cu.Load
'
'   sCap = Label2.Caption
'   Label2.Caption = Mid(sCap, 1, InStr(sCap, _
'      "(x")) & Cu.Label("Core_Chips_Table", "Chip_Depth") & Mid(sCap, InStr(sCap, "(x") + 2)
'
'   ReleaseObject Cu
    
End Function


Function InitialiseEdit()
      
    Dim lBackColour As Long
    Dim bLocked As Boolean
    Dim i As Long
    
    
    On Error GoTo err_handler
  
    
  ' Set security
    lBackColour = IIf(bWriteOK And modMain.blnWriteCoring, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
    bLocked = IIf(bWriteOK And modMain.blnWriteCoring, False, True)
    
    
    
  ' Set up the Add screen
    Caption = "Edit Core Chip"
    btnOK.Caption = "OK"
    btnOK.Enabled = bWriteOK And modMain.blnWriteCoring
    btnCancel.Visible = True
    
    txtCoreChipNumber.Locked = bLocked
    txtCoreChipDepth.Locked = bLocked
    txtCoreChipComments.Locked = bLocked
    
    txtCoreChipNumber.BackColor = lBackColour
    txtCoreChipDepth.BackColor = lBackColour
    txtCoreChipComments.BackColor = lBackColour
    
    bStopChanges = False
    ControlsChanged Me, False
    
    'xCentre Me
'   Set Cu = New Geol_UOM.UOM
'   Cu.Load
'
'   sCap = Label2.Caption
'   Label2.Caption = Mid(sCap, 1, InStr(sCap, _
'      "(x")) & Cu.Label("Core_Chips_Table", "Chip_Depth") & Mid(sCap, InStr(sCap, "(x") + 2)
    
    
    
exit_function:
'   ReleaseObject Cu
   Exit Function
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
   Resume exit_function
      

End Function


Private Function Validate() As String
    On Error GoTo err_handler
    
    Validate = ""
    
    ' Mandatory fields
        
    If Not (Len(txtCoreChipNumber.Text) > 0) Then
        Validate = "Number" & VMANDATORY
        Call MoveToTextBox(txtCoreChipNumber)
        
    ElseIf Not (Len(txtCoreChipDepth.Text) > 0) Then
        Validate = "Depth" & VMANDATORY
        Call MoveToTextBox(txtCoreChipDepth)
        
    ' Double fields contain long data only
    ElseIf Not (IsValidDouble(txtCoreChipNumber.Text)) Then
        Validate = "Number" & VNOTDOUBLE
        Call MoveToTextBox(txtCoreChipNumber)

    ElseIf Not (IsValidDouble(txtCoreChipDepth.Text)) Then
        Validate = "Depth" & VNOTDOUBLE
        Call MoveToTextBox(txtCoreChipDepth)
    End If
        
    ' Interval = Bottom - Top
'    ElseIf ((S2L(txtBottom.Text) - S2L(txtTop.Text)) <> S2L(txtInterval)) Then
'        Validate = "Interval = Bottom - Top_Depths"
'        Call MoveToTextBox(txtInterval)
'    End If

    
    If Len(txtCoreChipComments.Text) = 0 Then
        txtCoreChipComments.Text = sEmptyMemo
    End If
    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Validate"
  Resume exit_function
  
End Function

Private Sub btnOK_Click()
    On Error Resume Next
    
    Dim sValidate As String
  
  ' Validation
    sValidate = Validate
    
    If Len(sValidate) = 0 Then
        Retval = ok
        Hide
    Else
        MsgBox (VERRORMSG & sValidate)
    End If
    
End Sub


Private Sub btnCancel_Click()
    Retval = Cancel
    Hide
End Sub


Private Sub Form_Activate()
    txtCoreChipNumber.SetFocus
End Sub

Private Sub Form_Load()
   FontFormControls Me
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    ' Block the user's cancel
    
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If


End Sub
