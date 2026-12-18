VERSION 4.00
Begin VB.Form frmImportWellDAta 
   Caption         =   "Import Well Data"
   ClientHeight    =   3480
   ClientLeft      =   2490
   ClientTop       =   1005
   ClientWidth     =   4665
   Height          =   3885
   Left            =   2430
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   3480
   ScaleWidth      =   4665
   Top             =   660
   Width           =   4785
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2400
      TabIndex        =   7
      Top             =   3000
      Width           =   1455
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   600
      TabIndex        =   6
      Top             =   3000
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Import Well Data"
      Height          =   2775
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4335
      Begin VB.CheckBox chkWell 
         Caption         =   "Import Targets"
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   2160
         Width           =   2175
      End
      Begin VB.CheckBox chkWell 
         Caption         =   "Import Interests"
         Height          =   375
         Index           =   3
         Left            =   2880
         TabIndex        =   4
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CheckBox chkWell 
         Caption         =   "Import Formation Tops"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   1800
         Width           =   2175
      End
      Begin VB.CheckBox chkWell 
         Caption         =   "Import Casing"
         Height          =   375
         Index           =   4
         Left            =   2880
         TabIndex        =   2
         Top             =   1800
         Width           =   1335
      End
      Begin VB.CheckBox chkWell 
         Caption         =   "Import Well Data"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   1440
         Width           =   2175
      End
      Begin MSDBCtls.DBCombo dbcWell 
         Bindings        =   "IMPORTDA.frx":0000
         Height          =   315
         Left            =   240
         TabIndex        =   10
         Top             =   600
         Width           =   3855
         _version        =   65536
         _extentx        =   6800
         _extenty        =   556
         _stockprops     =   77
         forecolor       =   0
         backcolor       =   16777215
         style           =   2
         listfield       =   "Well"
         boundcolumn     =   "Well"
      End
      Begin VB.Label Label2 
         Caption         =   "Select Data to Import"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1200
         Width           =   2415
      End
      Begin VB.Label Label1 
         Caption         =   "Select Well"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   2295
      End
   End
   Begin VB.Data dsWellImport 
      Connect         =   "Access"
      DatabaseName    =   "C:\MYDOCU~1\GEOIS\WELL.MDB"
      Exclusive       =   0   'False
      Height          =   300
      Left            =   3360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Well Table"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1140
   End
End
Attribute VB_Name = "frmImportWellDAta"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit

Public RetVal As Integer
Private sCurrRecord As String
Private Sub btnCancel_Click()
    RetVal = Cancel
    Hide
End Sub






Private Sub btnOK_Click()

Dim i As Integer
Dim rsDummy, rsCurrWell As Recordset
Dim sMsg As String
Dim bChecked As Boolean
Dim dbDummy, dbCurrWell As Database
Dim avarRecord As Variant
Dim intField As Integer
Dim sWellToImport As String


'Check to See if any Check Boxes are selected.
bChecked = False
For i = 0 To 4
    If chkWell(i).Value = 1 Then
       bChecked = True
    End If
Next i

dsWellImport.Recordset.Bookmark = sCurrRecord
sWellToImport = dsWellImport.Recordset.Fields("Sequence").Value


If Not bChecked Then
    sMsg = "No Check Boxes Selected." & Chr$(13) & "Select a check box to import data"
    i = MsgBox(sMsg, vbOKOnly + vbInformation, "No Check Box Selected")
Else
    For i = 0 To 4
        If chkWell(i).Value = 1 Then
            Select Case i
                Case 0  'Imports Well Data
                        ShowStatus ("Accessing Data...")
                        ' Open the well table for the selected well
                        Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
                        Set rsDummy = dbDummy.OpenRecordset("SELECT * FROM [Well Table] Where [Sequence] = " _
                        & Str$(sWellToImport))
                        If Not rsDummy.EOF Then
                            'avarRecord = rsDummy.GetRows(1)
                            Set dbCurrWell = Workspaces(0).OpenDatabase(sDBPathName)
                            Set rsCurrWell = dbCurrWell.OpenRecordset("SELECT * FROM [Well Table] Where [Sequence] = " _
                            & Str$(WellID))
                            
                        End If
                End Select
        End If
    Next i
End If
Hide
End Sub

Private Sub dbcWell_Click(Area As Integer)

    ' If the user has selected a valid record,
    ' then enable the OK button
    On Error GoTo NoRecord
        If (Len(dbcWell.SelectedItem) > 0) Then
            sCurrRecord = dbcWell.SelectedItem
            Debug.Print sCurrRecord
            btnOK.Enabled = True
        Else
            sCurrRecord = ""
            btnOK.Enabled = False
        End If
    On Error Resume Next
    
    Exit Sub
    
NoRecord:
    btnOK.Enabled = False
    sCurrRecord = ""
    On Error Resume Next

End Sub

Private Sub dsWellImport_Validate(Action As Integer, Save As Integer)

End Sub

Private Sub Form_Activate()
    dbcWell.SetFocus
End Sub

Public Sub Initialise()
    Dim sMsg As String
    Dim i As Integer
    
    ' Setup the data control
    ' If the database can't be found, then prompt
    '   for the path. * NOT IMPLEMENTED YET*
    dsWellImport.DatabaseName = sDBPathName
    dsWellImport.RecordSource = "SELECT * from [Well Table] ORDER BY [Sequence]"
    dsWellImport.Refresh
    
    If dsWellImport.Recordset.EOF Then
        sMsg = "No wells in database." & Chr$(13) & "Use File|New to add a new well"
        i = MsgBox(sMsg, vbOKOnly + vbInformation, "No wells in database")
        RetVal = Cancel
        Hide
    Else
        RetVal = OK
    End If
    
    
    ' Selection not valid until a well selected
    btnOK.Enabled = False
    
    ' Unselect the current record.  Guard
    ' against Error 3021 = no current record
    On Error Resume Next
        dsWellImport.Recordset.MoveFirst
        dsWellImport.Recordset.MovePrevious
    On Error GoTo 0
    
    Centre Me



End Sub
