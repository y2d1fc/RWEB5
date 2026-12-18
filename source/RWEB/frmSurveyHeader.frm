VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmSurveyHeader 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SurveyHeader"
   ClientHeight    =   4275
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10200
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4275
   ScaleWidth      =   10200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox Check1 
      Caption         =   "Default Survey"
      Height          =   375
      Left            =   8520
      TabIndex        =   6
      Top             =   1920
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      Caption         =   "Surveys"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   8520
      TabIndex        =   3
      Top             =   120
      Width           =   1575
      Begin VB.CommandButton btnPreview 
         Caption         =   "&Preview..."
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   840
         Width           =   1095
      End
      Begin VB.CommandButton btnSurveys 
         Caption         =   "&Surveys..."
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8760
      TabIndex        =   2
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Data dsSH 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   480
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Survey Header File"
      Top             =   3600
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame Frame1 
      Caption         =   "Survey Header Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8295
      Begin TrueDBGrid80.TDBGrid tdbgSH 
         Bindings        =   "frmSurveyHeader.frx":0000
         Height          =   3615
         Left            =   120
         OleObjectBlob   =   "frmSurveyHeader.frx":0013
         TabIndex        =   1
         Top             =   240
         Width           =   8055
      End
   End
End
Attribute VB_Name = "frmSurveyHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnClose_Click()
Unload Me
End Sub

Public Sub Initialise()
Dim i As Integer
On Error Resume Next
    ' Ensure we're using the right database!
    dsSH.DatabaseName = sdbpathname
    frmSurveyHeader.Caption = sAppName & "  -  " & Trim(sWellName)
    dsSH.RecordSource = "SELECT [Survey Header File].* FROM [Survey Header File]" _
            & " WHERE ((([Survey Header File].[Well Sequence])= " & WellID & "))" _
            & " ORDER BY [Survey Header File].[Date]"
    dsSH.Refresh
    
    If Not dsSH.Recordset.EOF Then
           dsSH.Recordset.MoveFirst
    End If
    
    tdbgSH.Rebind
    tdbgSH.Refresh
    
    btnPreview.Enabled = True
    Centre Me

End Sub

Private Sub btnSurveys_Click()
    Screen.MousePointer = 11
    ShowStatus ("Loading Survey Data Form " & Trim(sWellName) & "...")
    If DOLOAD Then
        Load frmSurveyData
    End If
    'frmSurveyData.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmSurveyData.Show vbModal
    ShowStatus ("")

End Sub

Private Sub tdbgSH_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
Select Case ColIndex
Case 0
    If Not IsValidDate(tdbgSH.Text) Then
        MsgBox "Enter a valid Date."
        Cancel = True
    End If
Case 5, 6, 7, 8, 9
    If Not IsValidDouble(tdbgSH.Text) Then
        MsgBox "Enter Numeric Data Only."
        Cancel = True
    End If
End Select
End Sub

Private Sub tdbgSH_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 17 Then
    tdbgSH.EditActive = True
End If
End Sub

Private Sub tdbgSH_OnAddNew()
dsSH.Recordset.Fields("Well Sequence").Value = WellID
End Sub
