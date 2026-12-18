VERSION 4.00
Begin VB.Form frmMud 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "View Mud"
   ClientHeight    =   4995
   ClientLeft      =   1260
   ClientTop       =   1485
   ClientWidth     =   6660
   Height          =   5400
   Left            =   1200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   6660
   Top             =   1140
   Width           =   6780
   Begin VB.Frame Frame1 
      Caption         =   "Mud Type"
      Height          =   855
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   6135
      Begin VB.OptionButton optOil 
         Caption         =   "Oil based"
         Height          =   255
         Left            =   3360
         TabIndex        =   9
         Top             =   360
         Width           =   2295
      End
      Begin VB.OptionButton optWater 
         Caption         =   "Water based"
         Height          =   255
         Left            =   720
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   2295
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   3120
      TabIndex        =   5
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton btnEditMud 
      Caption         =   "Edit"
      Height          =   375
      Left            =   1680
      TabIndex        =   4
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton btnAddMud 
      Caption         =   "Add New..."
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   5160
      TabIndex        =   2
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Data dsMud 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\MYDOCU~1\GEOIS\WELL.MDB"
      Exclusive       =   0   'False
      Height          =   300
      Left            =   4920
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Well Mud Table"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid dbgMudOil 
      Bindings        =   "MUD.frx":0000
      Height          =   2655
      Left            =   240
      OleObjectBlob   =   "MUD.frx":0011
      TabIndex        =   10
      Top             =   1680
      Visible         =   0   'False
      Width           =   6150
   End
   Begin VB.Label lblWellName 
      DataField       =   "Well"
      DataSource      =   "frmWellEdit.WellDataSource"
      Height          =   375
      Left            =   960
      TabIndex        =   6
      Top             =   240
      Width           =   5415
   End
   Begin VB.Label Label1 
      Caption         =   "Well :"
      Height          =   375
      Left            =   480
      TabIndex        =   1
      Top             =   240
      Width           =   735
   End
   Begin MSDBGrid.DBGrid dbgMudWater 
      Bindings        =   "MUD.frx":249F
      Height          =   2655
      Left            =   240
      OleObjectBlob   =   "MUD.frx":24B0
      TabIndex        =   0
      Top             =   1680
      Width           =   6150
   End
End
Attribute VB_Name = "frmMud"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit


Public Sub Initialise()


End Sub



Private Sub UpdateMudList()
    ' Get all of the Muds for this well
    dsMud.RecordSource = "SELECT * FROM [Well Mud Table] WHERE [Well Sequence] = " & Str$(WellID) & " ORDER BY [Sequence]"
    dsMud.Refresh
    lblWellName.Caption = sWellName
End Sub

Private Sub ReceiveMudInfo()

    ' Receive the current Mud information from the Add/Edit screen
    
    dsMud.Recordset.Fields("String").Value = frmMudAddEdit.sString
    dsMud.Recordset.Fields("Shoe").Value = frmMudAddEdit.fShoe
    dsMud.Recordset.Fields("Weight").Value = frmMudAddEdit.fWeight
    dsMud.Recordset.Fields("Mud ID").Value = frmMudAddEdit.fMudID
    dsMud.Recordset.Fields("Mud OD").Value = frmMudAddEdit.fMudOD
    dsMud.Recordset.Fields("Hole Size").Value = frmMudAddEdit.fHoleSize
    
End Sub

Private Sub SendMudInfo()

    ' Send the current Mud information to the Add/Edit screen
    
    frmMudAddEdit.sString = dsMud.Recordset.Fields("String").Value
    frmMudAddEdit.fShoe = dsMud.Recordset.Fields("Shoe").Value
    frmMudAddEdit.fWeight = dsMud.Recordset.Fields("Weight").Value
    frmMudAddEdit.fMudID = dsMud.Recordset.Fields("Mud ID").Value
    frmMudAddEdit.fMudOD = dsMud.Recordset.Fields("Mud OD").Value
    frmMudAddEdit.fHoleSize = dsMud.Recordset.Fields("Hole Size").Value

End Sub


Private Sub btnAddMud_Click()

    Dim iNewSequence As Long
    Dim dummy As Recordset
    
    frmMudAddEdit.Show 1
    
    If frmMudAddEdit.RetVal = OK Then
    
        ' Get the new sequence number
        ' The new sequence number is one larger
        ' than the lowest sequence number for all
        ' of the wells, not just the current one
        On Error Resume Next
            Err.Number = 0
            dsMud.Recordset.MoveLast
            If Err.Number = 0 Then
                iNewSequence = dsMud.Recordset.Fields("Sequence").Value + 1
            Else
                iNewSequence = 1
            End If
        On Error GoTo 0
        
        ' The return values have been validated, add the wellid and
        ' Mud sequence and update the database
        dsMud.Recordset.AddNew
        
        ReceiveMudInfo
        dsMud.Recordset.Fields("Well Sequence").Value = WellID
        dsMud.Recordset.Fields("Sequence").Value = iNewSequence
        
        dsMud.Recordset.Update
        dbgMudOil.ReBind
        dbgMudWater.ReBind
        dbgMudOil.Refresh
        dbgMudWater.Refresh
        
    End If
    
    Unload frmMudAddEdit
    
End Sub


Private Sub btnDelete_Click()

    Dim dummy As Integer
    Dim bm As String

    If dbgMud.SelBookmarks.Count > 0 Then

        If (MsgBox("Delete this Mud?", vbYesNo + vbQuestion, "Mud Delete") = vbYes) Then
            On Error GoTo CantDelete
                dsMud.Recordset.Delete
                dsMud.Recordset.MoveFirst
                dbgMud.ReBind
                dbgMud.Refresh
            On Error GoTo 0
        End If
    Else
        bm = "No Mud selected" & Chr$(10) & Chr$(13) & "Select using the arrow pointer"
        dummy = MsgBox(bm, vbOKOnly + vbExclamation, "Mud Delete")
    End If
    Exit Sub


CantDelete:
    bm = "Not a valid mud"
    dummy = MsgBox(bm, vbOKOnly + vbExclamation, "Target Delete")
    
End Sub

Private Sub btnEditMud_Click()
    
    Dim dummy As Integer
    Dim sMsg As String
    
    ' If there is no current record, then flag an
    ' error box
    If (dsMud.Recordset.AbsolutePosition = -1) Then
        sMsg = "No Muds to edit." & Chr$(10) & _
                Chr$(13) & "Use Add New to add a new Mud"
        dummy = MsgBox(sMsg, vbOK + vbExclamation, sAppName)
    Else
    
    
        ' Passes the field values for the current record to MudAddEdit form
        Load frmMudAddEdit
        
        SendMudInfo
        frmMudAddEdit.InitialiseEdit
        
        frmMudAddEdit.Show 1
        
        If frmMudAddEdit.RetVal = OK Then
            ' The return values have been validated, update the database
            dsMud.Recordset.Edit
            ReceiveMudInfo
            dsMud.Recordset.Update
            dbgMud.ReBind
            dbgMud.Refresh
        End If
        
        Unload frmMudAddEdit
        
    End If

End Sub

Private Sub btnOK_Click()
  
    ' unload this form
    Unload frmMud
  
End Sub







Private Sub Form_Load()
    
    ' Ensure we're using the right database!
    dsMud.DatabaseName = sDBPathname
    
    UpdateMudList
    Centre Me
End Sub


Private Sub txtBitSize_Change()
    Dim i As Integer
    Dim sMsg As String
    If Len(txtBitSize.Text) <= 10 Then
        frmWellEdit.WellDataSource.Recordset.Edit
        frmWellEdit.WellDataSource.Recordset.Fields("Bit Size").Value = txtBitSize
        frmWellEdit.WellDataSource.Recordset.Update
    Else
        sMsg = "Bit size restricted to 10 characters"
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "View Muds")
        txtBitSize.Text = Left$(txtBitSize, 10)
     End If
End Sub


Private Sub optOil_Click()
    optOil.Value = True
    optWater.Value = False
    dbgMudOil.Visible = True
    dbgMudWater.Visible = False
End Sub

Private Sub optWater_Click()
    optWater.Value = True
    optOil.Value = False
    dbgMudWater.Visible = True
    dbgMudOil.Visible = False
End Sub


