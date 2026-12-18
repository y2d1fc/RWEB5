VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmGasScale 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gas Scale"
   ClientHeight    =   1605
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   3615
   Icon            =   "frmGasScale.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1605
   ScaleWidth      =   3615
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComCtl2.UpDown updnMaxScale 
      Height          =   315
      Left            =   3630
      TabIndex        =   4
      Top             =   1230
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
   Begin VB.TextBox txtLargestValue 
      BackColor       =   &H8000000F&
      Height          =   315
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "0"
      Top             =   150
      Width           =   990
   End
   Begin VB.TextBox txtMaxScale 
      Height          =   315
      Left            =   1800
      TabIndex        =   3
      Text            =   "0"
      Top             =   540
      Width           =   1005
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1830
      TabIndex        =   6
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   480
      TabIndex        =   5
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lblMaxScaleUnit 
      Caption         =   "Label2"
      Height          =   255
      Left            =   2880
      TabIndex        =   8
      Top             =   600
      Width           =   375
   End
   Begin VB.Label lblLGVUnit 
      Height          =   255
      Left            =   2880
      TabIndex        =   7
      Top             =   240
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Largest Gas Value"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   210
      Width           =   1605
   End
   Begin VB.Label lblMaxScale 
      Caption         =   "Maximum Scale"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   1245
   End
End
Attribute VB_Name = "frmGasScale"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bOK As Boolean
Public sMaxScale As Single
Public sMaxAllowed As Single
Public sCaption As String
Private cu As UOM
Private stbl As String
Private sGasLabel As String

Public IsDeviationScale As Boolean  'ARS-20130529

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
    Else
        If IsDeviationScale Then
            txtLargestValue.Text = Format$(sMaxAllowed, "0.00")
            txtMaxScale.Text = Format$(sMaxScale, "0.00")
        End If
    End If
   
    'updnMaxScale.Max = sMaxAllowed
    'updnMaxScale.Value = sMaxScale
   
End Sub


Private Sub CancelButton_Click()
   Unload Me
End Sub


Private Sub Form_Load()
    Set cu = New UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    If Not IsDeviationScale Then
        sGasLabel = cu.Label("tblMLGasData", "TotalGas")
        Label1.Caption = "Largest Gas Value"
    Else
        sGasLabel = cu.Label("Dir_Survey_Station", "Inclination")
        Label1.Caption = "Largest Dev. Value"
    End If
    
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
