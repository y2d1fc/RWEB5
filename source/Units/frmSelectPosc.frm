VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmAddPosc 
   Caption         =   "POSC Reference Units"
   ClientHeight    =   2730
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7005
   Icon            =   "frmSelectPosc.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2730
   ScaleWidth      =   7005
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   300
      Left            =   0
      ScaleHeight     =   240
      ScaleWidth      =   6945
      TabIndex        =   1
      Top             =   0
      Width           =   7008
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   252
         Left            =   3090
         TabIndex        =   5
         Top             =   0
         Width           =   612
      End
      Begin VB.CommandButton cmdPreview 
         Height          =   252
         Left            =   1320
         Picture         =   "frmSelectPosc.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   0
         Width           =   252
      End
      Begin VB.CommandButton cmdHelp 
         Height          =   252
         Left            =   720
         Picture         =   "frmSelectPosc.frx":0974
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   0
         Width           =   252
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   252
         Left            =   6330
         TabIndex        =   2
         Top             =   0
         Width           =   612
      End
   End
   Begin TrueOleDBGrid60.TDBGrid tdbgPOSC 
      Align           =   1  'Align Top
      Height          =   2412
      Left            =   0
      OleObjectBlob   =   "frmSelectPosc.frx":0A76
      TabIndex        =   0
      Top             =   300
      Width           =   7008
   End
End
Attribute VB_Name = "frmAddPosc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rs_POSC As ADODB.Recordset
Dim cn As ADODB.Connection
Public Sub RefetchData()
  
  
  Dim ssql As String
  
  Set rs_POSC = Nothing
  
  ssql = "SELECT Posc_Conv.[ref_customary_unit_of_measure], " _
    & "Posc_Conv.[ref_si_unit_of_measure], Posc_Conv.[factor_a], " _
    & "Posc_Conv.[factor_b], Posc_Conv.[factor_c], Posc_Conv.[factor_d], " _
    & "Posc_Conv.Unit_Id From Posc_Conv ORDER BY " _
    & "Posc_Conv.[ref_customary_unit_of_measure]"
    
  Set rs_POSC = New ADODB.Recordset
  rs_POSC.CursorLocation = adUseClient
  Set cn = New ADODB.Connection
  Set cn = frmSetCategoryUnits.cnn
  cn.Open
  rs_POSC.Open ssql, cn, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_POSC.ActiveConnection = Nothing
  cn.Close
  
  tdbgPOSC.DataSource = rs_POSC
 
  rs_POSC.ActiveConnection = Nothing
  cn.Close
  Set cn = Nothing
 
End Sub

Private Sub cmdClose_Click()
  Me.Hide
End Sub

Private Sub Form_Load()

  RefetchData
 
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Cancel = True
  If Me.Visible Then
    Me.Hide
    frmAddNewUnit.optPOSC = False
  End If
End Sub

Private Sub Form_Resize()
  If WindowState <> vbMinimized Then
    cmdClose.Move Me.Width - cmdClose.Width - 50, 0, cmdClose.Width, cmdClose.Height
    cmdHelp.Move Me.ScaleWidth - cmdHelp.Width - 50 - cmdClose.Width - 50, 0, cmdHelp.Width, cmdHelp.Height
    cmdPreview.Move Me.ScaleWidth - cmdHelp.Width - 50 - cmdPreview.Width _
      - 50 - cmdClose.Width - 50, 0, cmdPreview.Height
    tdbgPOSC.Move 0, Picture1.Height, _
      Me.ScaleWidth, Me.ScaleHeight - Picture1.Height
  End If
End Sub



Private Sub Form_Unload(Cancel As Integer)
  Set rs_POSC = Nothing
End Sub



Private Sub tdbgPOSC_SelChange(Cancel As Integer)
  tdbgPOSC.SetFocus
End Sub
