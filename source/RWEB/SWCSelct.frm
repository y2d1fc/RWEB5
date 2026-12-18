VERSION 5.00
Begin VB.Form frmSWCSelectRun 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sidewall Core Reports"
   ClientHeight    =   2208
   ClientLeft      =   1440
   ClientTop       =   1932
   ClientWidth     =   7500
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2208
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5760
      TabIndex        =   6
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   5760
      TabIndex        =   5
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Select Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   5280
      TabIndex        =   2
      Top             =   120
      Width           =   2055
      Begin VB.OptionButton optSWCShots 
         Caption         =   "SWC Descriptions"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.OptionButton optSWCShots 
         Caption         =   "SWC Shot Summary"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Sidewall Core Header"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4935
      Begin VB.Data dsSWCHeader 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   300
         Left            =   2280
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "SWC Header Table"
         Top             =   960
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.PictureBox dbgSWCHeader 
         Height          =   1470
         Left            =   120
         ScaleHeight     =   1428
         ScaleWidth      =   4524
         TabIndex        =   1
         Top             =   240
         Width           =   4575
      End
   End
End
Attribute VB_Name = "frmSWCSelectRun"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public RetVal As Integer
Public iRunNumber As Integer




Public Sub Initialise()
    Dim sMsg As String
    Dim i As Integer
    
    ' Default = all SWC cuttings
    optSWCShots(1).Value = True
    
    'Set up Shot Data Source
    dsSWCHeader.DatabaseName = sDBPathName
    dsSWCHeader.RecordSource = "SELECT * FROM [SWC Header Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & ") ORDER BY [Sequence] ASC"
                            
    dsSWCHeader.Refresh
  '  dbgSWCHeader.Rebind
    dbgSWCHeader.Refresh
    
    If Not dsSWCHeader.Recordset.EOF Then
   '     HighLightCurrentGridRow
    End If
    
    
    
    If dsSWCHeader.Recordset.EOF Then
        ' No SWC Runs to select from
        sMsg = "     There are no SWC Runs for this Well." & Chr$(13) _
             & "Use Edit | Descriptions | Sidewall Cores to add SWC cuttings"
    
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "SWC Selection Report")
        RetVal = Cancel
    Else
        ' There's at least one cutting!
        RetVal = OK
    End If
    
    Centre Me

End Sub

Private Sub btnCancel_Click()
    Hide
End Sub

Private Sub btnOK_Click()

    Dim sMsg As String
    Dim dummy As String

    ' If there is no current record, then flag an
    ' error box
    If (dsSWCHeader.Recordset.AbsolutePosition = -1) Then
        sMsg = "No SWC Run to edit." & Chr$(10) & _
                Chr$(13) & "Use Edit | Descriptions | Sidewall Cores to add a run"
        dummy = MsgBox(sMsg, vbOKOnly + vbExclamation, sAppName)
    Else
        If optSWCShots(0) = True Then
        ' Load Shots selection form
        
        
        Else
            ' Load Description Selection Form
            Screen.MousePointer = 11
            ShowStatus ("Loading SWC Cuttings Selection Form...")
            Load frmSWCDescRep
            frmSWCDescRep.Initialise
            ShowStatus ("")
            Screen.MousePointer = 0
    
            If frmSWCDescRep.RetVal <> Cancel Then
                frmSWCDescRep.Show vbModal
            End If
            Unload frmSWCDescRep
            ShowStatus ("")
            Screen.MousePointer = 0
            'If DOUNLOAD Then
            '    Unload frmCuttRep
            'End If
        End If
    End If
End Sub

Private Sub dbgSWCHeader_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
 '   Call HighlightGridRow(dbgSWCHeader, dsSWCHeader)
End Sub


Private Sub dbgSWCHeader_SelChange(Cancel As Integer)
     '   Call HighlightGridRow(dbgSWCHeader, dsSWCHeader)
        Cancel = True
End Sub




