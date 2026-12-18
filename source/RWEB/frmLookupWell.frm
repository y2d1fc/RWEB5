VERSION 5.00
Begin VB.Form frmLookupWell 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Well"
   ClientHeight    =   4320
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4365
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   4365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Wells"
      Height          =   3735
      Left            =   45
      TabIndex        =   2
      Top             =   15
      Width           =   4275
      Begin VB.ListBox lstWell 
         Height          =   3375
         Left            =   75
         TabIndex        =   3
         Top             =   285
         Width           =   4110
      End
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   780
      TabIndex        =   1
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2340
      TabIndex        =   0
      Top             =   3840
      Width           =   1215
   End
End
Attribute VB_Name = "frmLookupWell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim sSelectedWellId As String
Dim sSelectedWellName As String
Dim rsWell As ADODB.Recordset

Public Property Get SelectedWellId() As String
   SelectedWellId = sSelectedWellId
End Property

Public Property Get SelectedWellName() As String
   SelectedWellName = sSelectedWellName
End Property

Private Sub LoadWells()
   Dim sSql As String
   
   On Error GoTo err_handler
   
   sSql = "Select Seq, Well from Well_Table order by Well"
   
   Set rsWell = New ADODB.Recordset
   rsWell.CursorLocation = adUseClient
   
   RWEB_Open
   rsWell.open sSql, cnRweb, adOpenStatic, adLockReadOnly
   Set rsWell.ActiveConnection = Nothing
   RWEB_Close
   
   lstWell.Clear
   
   If rsWell.RecordCount > 0 Then
      rsWell.MoveFirst
      Do While Not rsWell.EOF
         lstWell.AddItem rsWell("Well").value
         rsWell.MoveNext
      Loop
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".LoadWells()"
   Resume exit_sub
   
End Sub

Private Sub CancelButton_Click()
   sSelectedWellId = vbNullString
   sSelectedWellName = vbNullString
   Me.Hide
End Sub

Private Sub Form_Load()
   FontFormControls Me
   
   sSelectedWellId = vbNullString
   sSelectedWellName = vbNullString
   
   LoadWells
   
End Sub

Private Sub OKButton_Click()
   Dim selectedIndex As Integer
   selectedIndex = lstWell.ListIndex + 1
   
   If (rsWell.RecordCount > 0) Then
      rsWell.AbsolutePosition = selectedIndex
      sSelectedWellId = rsWell("Seq")
      sSelectedWellName = rsWell("Well")
   End If
   
   Me.Hide
End Sub
