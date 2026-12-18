VERSION 4.00
Begin VB.Form frmMudAddEdit 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Add/Edit Casings"
   ClientHeight    =   4890
   ClientLeft      =   2460
   ClientTop       =   2325
   ClientWidth     =   7530
   Height          =   5295
   Left            =   2400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4890
   ScaleWidth      =   7530
   Top             =   1980
   Width           =   7650
   Begin VB.Frame Frame2 
      Caption         =   "Well Info"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   240
      TabIndex        =   16
      Top             =   120
      Width           =   6975
      Begin VB.Label lblWellName 
         Height          =   375
         Left            =   1560
         TabIndex        =   18
         Top             =   240
         Width           =   5295
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Well Name :"
         Height          =   375
         Left            =   360
         TabIndex        =   17
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "Add"
      Height          =   375
      Left            =   2280
      TabIndex        =   2
      Top             =   4440
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Casing Information"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   6975
      Begin VB.TextBox txtHoleSize 
         Height          =   375
         Left            =   1560
         TabIndex        =   14
         Top             =   2760
         Width           =   2535
      End
      Begin VB.TextBox txtCasingOD 
         Height          =   375
         Left            =   1560
         TabIndex        =   13
         Top             =   2280
         Width           =   2535
      End
      Begin VB.TextBox txtCasingID 
         Height          =   375
         Left            =   1560
         TabIndex        =   11
         Top             =   1800
         Width           =   2535
      End
      Begin VB.TextBox txtWeight 
         Height          =   375
         Left            =   1560
         TabIndex        =   9
         Top             =   1320
         Width           =   2535
      End
      Begin VB.TextBox txtShoe 
         Height          =   375
         Left            =   1560
         TabIndex        =   7
         Top             =   840
         Width           =   2535
      End
      Begin VB.TextBox txtString 
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   360
         Width           =   5295
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Size"
         Height          =   375
         Left            =   120
         TabIndex        =   15
         Top             =   2760
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing OD"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing ID"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Weight"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Shoe"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "String"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Well :"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   495
   End
End
Attribute VB_Name = "frmMudAddEdit"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit


' Private
Dim isadd As Boolean



' Public
' Return value = {OK,CANCEL}
Public RetVal As Integer

' Mud information
Public sString As String
Public fShoe As Double
Public fWeight As Double
Public fMudID As Double
Public fMudOD As Double
Public fHoleSize As Double

Public Sub InitialiseAdd()
    
    ' We're adding a new Mud
    RetVal = OK
    isadd = True
    btnAction.Caption = "Add"
    frmMudAddEdit.Caption = "Add Mud"
    
End Sub


Public Sub InitialiseEdit()
    
    ' We're editing an existing Mud
    RetVal = OK
    isadd = False
    btnAction.Caption = "OK"
    frmMudAddEdit.Caption = "Edit Existing Mud"
    
    ' Display the initial information on the form
    txtString.Text = sString
    txtShoe.Text = fShoe
    txtWeight.Text = fWeight
    txtMudID.Text = fMudID
    txtMudOD.Text = fMudOD
    txtHoleSize.Text = fHoleSize

    
End Sub

Private Function ValidateMud() As String
    
    ' Mud Validation goes here
    ValidateMud = ""
    
    ' Mandatory fields
    If Not (Len(txtString.Text) > 0) Then
        ValidateMud = "String" & VMANDATORY
        Call MoveToTextBox(txtString)
        
    ElseIf Not (Len(txtShoe.Text) > 0) Then
        ValidateMud = "Shoe" & VMANDATORY
        Call MoveToTextBox(txtShoe)
        
    ' Double fields contain numeric info only
    ElseIf Not (IsValidDouble(txtShoe.Text)) Then
        ValidateMud = "Shoe" & VNOTDOUBLE
        Call MoveToTextBox(txtShoe)

    ElseIf Not (IsValidDouble(txtWeight.Text)) Then
        ValidateMud = "Weight" & VNOTDOUBLE
        Call MoveToTextBox(txtWeight)

    ElseIf Not (IsValidDouble(txtMudID.Text)) Then
        ValidateMud = "Mud ID" & VNOTDOUBLE
        Call MoveToTextBox(txtMudID)
        
    ElseIf Not (IsValidDouble(txtMudOD.Text)) Then
        ValidateMud = "Mud OD" & VNOTDOUBLE
        Call MoveToTextBox(txtMudOD)
        
    ElseIf Not (IsValidDouble(txtHoleSize.Text)) Then
        ValidateMud = "Hole Size" & VNOTDOUBLE
        Call MoveToTextBox(txtHoleSize)
        
    End If

End Function

Private Sub btnAction_Click()
    
    Dim sError As String
    
    ' Validate this information
    sError = ValidateMud()
    
    If Len(sError) = 0 Then
        ' No validation errors
        sString = txtString.Text
        fShoe = Val(txtShoe.Text)
        fWeight = Val(txtWeight.Text)
        fMudID = Val(txtMudID.Text)
        fMudOD = Val(txtMudOD.Text)
        fHoleSize = Val(txtHoleSize.Text)
    
        ' Tell the calling function everything is hunky dory
        RetVal = OK
    
        ' Hide the form
        frmMudAddEdit.Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If

End Sub


Private Sub btnCancel_Click()
    frmMudAddEdit.Hide
    RetVal = CANCEL
End Sub

Private Sub Form_Resize()
    
    ' Put the well name on the form
    lblWellName = sWellName
    
End Sub


