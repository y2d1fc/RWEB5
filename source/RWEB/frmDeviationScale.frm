VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmDeviationScale 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Deviation Scale"
   ClientHeight    =   1575
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3585
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1575
   ScaleWidth      =   3585
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   465
      TabIndex        =   4
      Top             =   1065
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1815
      TabIndex        =   3
      Top             =   1065
      Width           =   1215
   End
   Begin VB.TextBox txtMaxScale 
      Height          =   315
      Left            =   1785
      TabIndex        =   2
      Text            =   "0"
      Top             =   525
      Width           =   1005
   End
   Begin VB.TextBox txtLargestValue 
      BackColor       =   &H8000000F&
      Height          =   315
      Left            =   1785
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "0"
      Top             =   135
      Width           =   990
   End
   Begin MSComCtl2.UpDown updnMaxScale 
      Height          =   315
      Left            =   3615
      TabIndex        =   0
      Top             =   1215
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   556
      _Version        =   393216
      OrigLeft        =   3660
      OrigTop         =   1350
      OrigRight       =   3915
      OrigBottom      =   1665
      Enabled         =   -1  'True
   End
   Begin VB.Label lblMaxScale 
      Caption         =   "Maximum Scale"
      Height          =   195
      Left            =   105
      TabIndex        =   8
      Top             =   585
      Width           =   1245
   End
   Begin VB.Label Label1 
      Caption         =   "Largest Dev. Value"
      Height          =   195
      Left            =   105
      TabIndex        =   7
      Top             =   195
      Width           =   1605
   End
   Begin VB.Label lblLGVUnit 
      Height          =   255
      Left            =   2865
      TabIndex        =   6
      Top             =   225
      Width           =   375
   End
   Begin VB.Label lblMaxScaleUnit 
      Caption         =   "Label2"
      Height          =   255
      Left            =   2865
      TabIndex        =   5
      Top             =   585
      Width           =   375
   End
End
Attribute VB_Name = "frmDeviationScale"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'ARS-20130529

Public bOK As Boolean
Public sMaxScale As Single
Public sMaxAllowed As Single
Public sCaption As String
Private cu As UOM
Private stbl As String
Private sGasLabel As String



Public Sub InitForm()
   bOK = False
   If sCaption <> "" Then
      Me.Caption = sCaption
   End If
   If sGasLabel = "Units" Then
    txtLargestValue.Text = Format$(sMaxAllowed, "0")
    txtMaxScale.Text = Format$(sMaxScale, "0")
   ElseIf sGasLabel = "%" Then
    txtLargestValue.Text = Format$(sMaxAllowed, "0.000")
    txtMaxScale.Text = Format$(sMaxScale, "0.000")
   End If
   
End Sub


Private Sub CancelButton_Click()
   Unload Me
End Sub


Private Sub Form_Load()
   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   sGasLabel = cu.Label("tblMLGasData", "TotalGas")
   lblLGVUnit.Caption = sGasLabel
   lblMaxScaleUnit.Caption = sGasLabel
   Set cu = Nothing
   FontFormControls Me
End Sub

Private Sub OKButton_Click()

    If Not IsInputValid Then
        Exit Sub
    End If
    
    bOK = True
    sMaxScale = CSng(txtMaxScale.Text)
    Unload Me
    
End Sub


Private Sub txtMaxScale_KeyPress(KeyAscii As Integer)
   'If KeyAscii < 48 Or KeyAscii > 57 Then
      'KeyAscii = 0
   'End If
End Sub

Private Sub txtMaxScale_Validate(Cancel As Boolean)
'   If txtMaxScale.Text > sMaxAllowed Then
'      txtMaxScale.Text = Format$(sMaxAllowed, "0.00")
'   End If
End Sub

Private Function IsInputValid() As Boolean
    
    IsInputValid = False
    
    If Trim$(txtMaxScale.Text) = "" Then
        MsgBox "Please enter max scale.", vbExclamation
        txtMaxScale.SetFocus
        Exit Function
    End If
    
    If Not IsNumeric(txtMaxScale.Text) Then
        MsgBox "Please enter a numeric value.", vbExclamation
        txtMaxScale.SetFocus
        Exit Function
    End If
    
    If Not IsSingle(Trim$(txtMaxScale.Text)) Then
        MsgBox "Please enter a valid numeric value.", vbExclamation
        txtMaxScale.SetFocus
        Exit Function
    End If
    
'    If CSng(Trim$(txtMaxScale.Text)) > sMaxAllowed Then
'        txtMaxScale.Text = txtLargestValue.Text
'    End If
    
    IsInputValid = True
    
End Function

Private Function IsSingle(ByVal value As String) As Boolean
    
    On Error GoTo ErrorHandler

    Dim temp As Single
    temp = CSng(value)
    IsSingle = True
    
    Exit Function
    
ErrorHandler:
    
    IsSingle = False
    
End Function

