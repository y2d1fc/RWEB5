VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmWLPressureViewSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pressure Views"
   ClientHeight    =   5565
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   10110
   HelpContextID   =   75
   Icon            =   "frmWLPressureViewSelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   10110
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ListView lvwViews 
      Height          =   4995
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   8811
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   7140
      TabIndex        =   1
      Top             =   5130
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   5820
      TabIndex        =   0
      Top             =   5130
      Width           =   1215
   End
End
Attribute VB_Name = "frmWLPressureViewSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public ReturnOK As Boolean
Public ViewID As String
Public RunID As String
Public IsWirelinePressure As Boolean
Public DeleteMode As Boolean
Public CurrentView As String
Public CurrentViewDeleted As Boolean


Public Sub ShowViews()
Dim i As Long, j As Long, k As Long
Dim rs_clone As ADODB.Recordset
Dim NodeKey As String
Dim sHoleName As String
Dim mnuOK As Boolean

Dim rs_Recordset As ADODB.Recordset
  
Dim sThisProjectID As String
Dim sThisWellID As String
Dim sThisHoleID As String
Dim sThisSuiteID As String
Dim sThisRunID As String

Dim sOldProjectID As String
Dim sOldWellID As String
Dim sOldHoleID As String
Dim sOldSuiteID As String
Dim sOldRunID As String

Dim ors As ADODB.Recordset
Dim sSQL As String
Dim oColHeader As ColumnHeader
Dim oListItem As ListItem
Dim oListSubItem As ListSubItem

   On Error GoTo err_handler
   
   sSQL = " SELECT  Descr,WLPView.PVAuto,Definitive,UserID,Created, sec_UserName, Modified "
   sSQL = sSQL & " FROM WLPView INNER JOIN tblSecurity_User ON WLPView.UserID=tblSecurity_User.Sec_User "
   'On time vs. depth, Sidetrack Hole ID is hidden at WLPView_DataRun.DataID
   'since the WLPView.WRAuto have constraint to table Wireline_Run_Table
   If (Not IsWirelinePressure) Then
    sSQL = sSQL & " INNER JOIN WLPView_DataRun ON WLPView_DataRun.PVAuto = WLPView.PVAuto "
   End If
   If RunID <> "" Then
      If (IsWirelinePressure) Then
        sSQL = sSQL & " WHERE WRAuto=" & SqlChar(RunID)
      Else
        sSQL = sSQL & " WHERE WRAuto IS NULL AND WLPView_DataRun.DataID =" & SqlChar(RunID)
      End If
      If DeleteMode Then
         sSQL = sSQL & " AND WLPView.UserID=" & SqlChar(gUserID)
      End If
   Else
      If DeleteMode Then
         sSQL = sSQL & " WHERE WLPView.UserID=" & SqlChar(gUserID)
      End If
   End If
   
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly
   Set ors.ActiveConnection = Nothing
   RWEB_Close


   'ListView1.ColumnHeaderIcons = 'imgSort
   lvwViews.ColumnHeaders.Clear
   lvwViews.ListItems.Clear
   lvwViews.Visible = True
   
   lvwViews.View = lvwReport ''vwDatabase
   'If ListView1.View = lvwIcon Then
       lvwViews.Sorted = False
   'Else
   '    ListView1.Sorted = True
   'End If
   lvwViews.Arrange = lvwAutoTop
   lvwViews.LabelWrap = True 'False
   lvwViews.ToolTipText = "" 'Fart"
   Set oColHeader = lvwViews.ColumnHeaders.Add(, , "Description", 4000, lvwColumnLeft)
   'ListView1.ColumnHeaders.Add , , ""  'Empty one
   
   lvwViews.ColumnHeaders.Add , , "Definitive", 855, lvwColumnRight  ', "imgTable"
   lvwViews.ColumnHeaders.Add , , "Created", 1620, lvwColumnRight ', "imgTable"
   lvwViews.ColumnHeaders.Add , , "User", 1440, lvwColumnRight ', "imgTable"
   lvwViews.ColumnHeaders.Add , , "Modified", 1575, lvwColumnRight ', "imgTable"
        
   DoEvents
        
           
   Do While Not ors.EOF
      'Set objListItem = ListView1.ListItems.Add() ',  objTable.Name, objTable.Name, "imgTable", "imgTable")
      If Not IsNull(ors.Fields("Descr").Value) Then
         Set oListItem = lvwViews.ListItems.Add(, ors.Fields("PVAuto").Value, ors.Fields("Descr").Value)      ',  objTable.Name, objTable.Name, "imgTable", "imgTable")
      Else
         Set oListItem = lvwViews.ListItems.Add(, ors.Fields("PVAuto").Value, "")
      End If
      
      'Definitive
      If ors.Fields("Definitive").Value <> 0 Then
         Set oListSubItem = oListItem.ListSubItems.Add(, , "Definitive")
         oListItem.Bold = True
      Else
         Set oListSubItem = oListItem.ListSubItems.Add(, , " ")
      End If
      
      'Created
      If Not IsNull(ors.Fields("Created").Value) Then
         Set oListSubItem = oListItem.ListSubItems.Add(, , Format$(ors.Fields("Created").Value, "dd-Mmm-yyyy HH:nn"))
      Else
         Set oListSubItem = oListItem.ListSubItems.Add(, , " ")
      End If
      
      'User
      If Not IsNull(ors.Fields("sec_UserName").Value) Then
         Set oListSubItem = oListItem.ListSubItems.Add(, , ors.Fields("sec_UserName").Value)
      Else
         Set oListSubItem = oListItem.ListSubItems.Add(, , " ")
      End If
      
      'Modified
      If Not IsNull(ors.Fields("Modified").Value) Then
         Set oListSubItem = oListItem.ListSubItems.Add(, , Format$(ors.Fields("Modified").Value, "dd-Mmm-yyyy HH:nn"))
      Else
         Set oListSubItem = oListItem.ListSubItems.Add(, , " ")
      End If
      
      ors.MoveNext
   Loop

   If lvwViews.ListItems.Count > 0 Then
      OKButton.Enabled = True
   Else
'      OKButton.Enabled = False
   End If

exit_sub:
   ReleaseObject oListSubItem
   ReleaseObject oListItem
   ReleaseObject oColHeader
   ReleaseObject ors
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ShowViews()"
   Resume exit_sub
Resume
End Sub

Private Sub CancelButton_Click()
   ReturnOK = False
   ViewID = ""
   Unload Me
End Sub

Private Sub Form_Initialize()
  IsWirelinePressure = True
End Sub

Private Sub Form_Load()

   FontFormControls Me
   
   ReturnOK = False
   ViewID = ""
   CurrentViewDeleted = False
   
   If DeleteMode Then
      OKButton.Caption = "Delete"
   End If
   
   OKButton.Enabled = False
   
   ShowViews
End Sub


Private Sub Form_Resize()
   lvwViews.Width = Me.ScaleWidth - (lvwViews.Left * 2)
   CancelButton.Left = Me.ScaleWidth - CancelButton.Width - (Screen.TwipsPerPixelX * 4)
   OKButton.Left = CancelButton.Left - OKButton.Width - (Screen.TwipsPerPixelX * 4)
End Sub

Private Sub OKButton_Click()
Dim idx As Long
Dim bInTrans As Boolean
Dim sDeleteID As String

   On Error GoTo err_handler
   
   If Not DeleteMode Then
      ReturnOK = True
      ViewID = lvwViews.SelectedItem.Key
      Unload Me
   Else
      
      If MsgBox("Do you really want to delete the view '" & lvwViews.SelectedItem.Text & "'?", vbQuestion + vbYesNo, "Confirm View Deletion") = vbNo Then
         GoTo exit_sub
      End If
      
      sDeleteID = lvwViews.SelectedItem.Key
      idx = lvwViews.SelectedItem.index
      
      'Delete it
      RWEB_Open
      cnRweb.BeginTrans
      bInTrans = True
         
      If sDeleteID <> "" Then
         If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
            NavDeleteForeignKey "WLPView", sDeleteID, 0, False, True
         Else
            RWEB_Open
            cnRweb.Execute "DELETE FROM WLPView WHERE PVAuto=" & SqlChar(sDeleteID)
            RWEB_Close
         End If
      End If
   
      RWEB_Open
      cnRweb.CommitTrans
      bInTrans = False
      
      If sDeleteID = CurrentView Then
         CurrentViewDeleted = True
      End If
      
      lvwViews.ListItems.Remove idx
      
      If lvwViews.ListItems.Count = 0 Then
         OKButton.Enabled = False
      Else
         If idx > lvwViews.ListItems.Count Then
            idx = idx - 1
         End If
         lvwViews.ListItems(idx).Selected = True
      End If
   End If

exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   If Not DeleteMode Then
      LogError Err.Number, Err.Description, Me.Name & ".OKButton_Click()"
   Else
      LogError Err.Number, Err.Description, Me.Name & ".DeleteButton_Click()"
   End If
   If bInTrans Then
      RWEB_Open
      cnRweb.RollbackTrans
   End If
   Resume exit_sub
End Sub

Public Property Let Title(ByVal NewTitle As String)
  Caption = NewTitle
End Property

Public Property Get Title() As String
  Title = Caption
End Property
