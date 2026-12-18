VERSION 4.00
Begin VB.Form frmLithAddEdit 
   HelpContextID   =  120
   Caption         =   "Add/Edit Lithology"
   ClientHeight    =   3120
   ClientLeft      =   1290
   ClientTop       =   2115
   ClientWidth     =   6255
   ControlBox      =   0   'False
   Height          =   3525
   KeyPreview      =   -1  'True
   Left            =   1230
   LinkTopic       =   "Form1"
   ScaleHeight     =   3120
   ScaleWidth      =   6255
   Top             =   1770
   Width           =   6375
   Begin VB.CommandButton btnDescribe 
      Caption         =   "Describe..."
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   2640
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "OK"
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   2640
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   10
      Top             =   2640
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Lithology Information"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   6015
      Begin VB.CheckBox chkTotal 
         Caption         =   "Total all lithologies to 100%. "
         Height          =   495
         Left            =   1800
         TabIndex        =   7
         Top             =   1800
         Value           =   1  'Checked
         Width           =   3735
      End
      Begin VB.ComboBox cmbLithQual 
         Height          =   315
         ItemData        =   "LITHAE.frx":0000
         Left            =   1800
         List            =   "LITHAE.frx":0031
         TabIndex        =   5
         Top             =   840
         Width           =   2295
      End
      Begin VB.ComboBox cmbLithology 
         Height          =   315
         ItemData        =   "LITHAE.frx":00DC
         Left            =   1800
         List            =   "LITHAE.frx":0125
         TabIndex        =   0
         Top             =   360
         Width           =   2295
      End
      Begin VB.TextBox txtLithPC 
         Height          =   405
         Left            =   1800
         TabIndex        =   6
         Top             =   1320
         Width           =   3975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Lithology"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1575
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Lithology %"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Lithology Qualifier"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   960
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmLithAddEdit"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit


Public RetVal As Integer
Public Description As String
Public Fluorescence As String





Function InitialiseAdd()
    
    ' Set up the Add screen
    Caption = "Add Lithology"
    btnAction.Caption = "Add"
    btnCancel.Visible = True
    cmbLithology.Text = ""
    cmbLithQual.Text = ""
    txtLithPC.Text = ""
    chkTotal.Value = 0  ' unchecked as default
    chkTotal.Enabled = True
    
    Centre Me

End Function

Function InitialiseEdit()
    
    ' Set up the Add screen
    Caption = "Edit Lithology"
    btnAction.Caption = "OK"
    btnCancel.Visible = True
    chkTotal.Value = 2  ' grayed
    chkTotal.Enabled = False

    Centre Me

End Function


Private Function Validate() As String
    
    Validate = ""
    
    ' Mandatory fields
    If Not (Len(cmbLithology.Text) > 0) Then
        Validate = "Lithology" & VMANDATORY
        Call MoveToTextBox(cmbLithology)
        
'    ElseIf Not (Len(cmbLithQual.Text) > 0) Then
'        Validate = "Lithology Qualifier" & VMANDATORY
'        Call MoveToTextBox(cmbLithQual)
            
    ElseIf ((Len(txtLithPC.Text) = 0) And (chkTotal.Value <> 1)) Then
        Validate = "Either 'Lithology %' or 'Total to 100%' is mandatory"
        Call MoveToTextBox(txtLithPC)
    
    ' Double fields contain long data only
    ElseIf ((chkTotal.Value <> 1) And Not (IsValidDouble(txtLithPC.Text))) Then
        Validate = "Lithology %" & VNOTDOUBLE
        Call MoveToTextBox(txtLithPC)

    End If

End Function

Private Sub btnAction_Click()

    Dim sValidate As String
    ' Validation
    sValidate = Validate
    
    If Len(sValidate) = 0 Then
        RetVal = OK
        Hide
    Else
        MsgBox (VERRORMSG & sValidate)
    End If
    
End Sub


Private Sub btnCancel_Click()
    RetVal = cancel
    Hide
End Sub

Private Sub btnDescribe_Click()
    
    If DOLOAD Then
        Load frmLithDesc
    End If
    frmLithDesc.txtDescription.Text = Description
    frmLithDesc.txtFluorescence.Text = Fluorescence
    If (Len(cmbLithQual.Text) > 0) And (Len(cmbLithology.Text) > 0) Then
        frmLithDesc.lblThisLithology.Caption = cmbLithQual.Text & " " & cmbLithology.Text _
                                               & " "
        If (Len(txtLithPC.Text) > 0) Then
            frmLithDesc.lblThisLithology.Caption = frmLithDesc.lblThisLithology.Caption _
                                                    & txtLithPC.Text & "%"
        End If
    Else
        frmLithDesc.lblThisLithology.Caption = "Incomplete information for current lithology"
    End If
    
    frmLithDesc.Show vbModal
    
    Description = frmLithDesc.txtDescription.Text
    Fluorescence = frmLithDesc.txtFluorescence.Text
    
    If DOUNLOAD Then
        Unload frmLithDesc
    End If
End Sub


Private Sub chkTotal_Click()
    If chkTotal.Value = 1 Then
        txtLithPC.Enabled = False
        txtLithPC.Text = "N/A"
    Else
        txtLithPC.Enabled = True
        txtLithPC.Text = ""
    End If
End Sub


Private Sub cmbLithology_KeyPress(KeyAscii As Integer)
    Call TruncateField(cmbLithology, 25)
End Sub


Private Sub cmbLithQual_KeyPress(KeyAscii As Integer)
    Call TruncateField(cmbLithQual, 25)
End Sub


Private Sub Form_Activate()
    cmbLithology.SetFocus
End Sub

Private Sub Form_QueryUnload(cancel As Integer, unloadmode As Integer)

    ' Block the user's cancel
    
    If (unloadmode = vbFormControlMenu) Then
        cancel = StandardCancelHandler
    End If


End Sub



Private Sub txtLithPC_KeyPress(KeyAscii As Integer)
    Call TruncateField(txtLithPC, 3)

End Sub


