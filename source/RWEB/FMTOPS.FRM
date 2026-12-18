VERSION 5.00
Begin VB.Form frmFormationTops 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Formation Tops Report"
   ClientHeight    =   1335
   ClientLeft      =   3105
   ClientTop       =   3870
   ClientWidth     =   5025
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1335
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboUserSet 
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Text            =   "Combo1"
      Top             =   240
      Width           =   2895
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   3465
      TabIndex        =   4
      Top             =   765
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrintPreview 
      Caption         =   "Print Pre&view"
      Height          =   375
      Left            =   3480
      TabIndex        =   3
      Top             =   240
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Formation Tops"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   690
      Width           =   2925
      Begin VB.OptionButton optSortTops 
         Caption         =   "Print in Custom Units"
         Height          =   495
         Index           =   3
         Left            =   240
         TabIndex        =   6
         Top             =   1320
         Width           =   2415
      End
      Begin VB.OptionButton optSortTops 
         Caption         =   "Print in API Units"
         Height          =   495
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   960
         Width           =   2415
      End
      Begin VB.OptionButton optSortTops 
         Caption         =   "Print in Imperial Units"
         Height          =   495
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   2415
      End
      Begin VB.OptionButton optSortTops 
         Caption         =   "Print in Metric Units"
         Height          =   495
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   2415
      End
   End
End
Attribute VB_Name = "frmFormationTops"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdCancel_Click()
  Hide
  Unload Me
End Sub

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub cmdPrintPreview_Click()

On Error GoTo err_handler
   
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""UserSet=" & cboUserSet.ItemData(cboUserSet.ListIndex) & """ ""DefaultReport=Default_Formation_Tops_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=FormationTops"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   If (strWaitMessage <> "") Then
'               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
   End If
   
   Screen.MousePointer = vbDefault


'Dim crxDatabaseField As CRAXDRT.DatabaseFieldDefinition
'Dim crxTable As CRAXDRT.DatabaseTable
'Dim sSql As String
'Dim sParentFilter As String
'Dim i As Integer
'Dim cu As PDSIUOM.UOM
'
'Set cu = New PDSIUOM.UOM
'cu.connectionString = cnRweb.connectionString
'cu.Load cu.connectionString, Cur_DisplayUnit
'
'On Error GoTo err_handler
'ShowStatus ("Loading Formation Tops Report...")
'Screen.MousePointer = vbHourglass
'frmFormationTops.Enabled = False
'sSql = "{Well_Formation_Tops_Table.HoleId} = " & SqlReportChar(Current.Well.HoleID) _
'  & " AND {Well_Formation_Tops_Table.UserSetID} = " & cboUserSet.ItemData(cboUserSet.ListIndex)
'
'' build parent hole filter to make top-hole data visible (& read only!)
'sParentFilter = ""
'If UBound(ParentHoles, 2) > 0 Then
'  For i = 1 To UBound(ParentHoles, 2)
'    If Not IsNull(ParentHoles(2, i)) Then
'      sParentFilter = sParentFilter _
'        & " OR ({Well_Formation_Tops_Table.HoleID} = " & SqlReportChar(ParentHoles(1, i)) _
'        & " AND {Well_Formation_Tops_Table.Actual_Prognosis_MD} <= " _
'        & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i))) _
'        & " AND {Well_Formation_Tops_Table.UserSetID} = " _
'        & cboUserSet.ItemData(cboUserSet.ListIndex) & ") "
'
'        '& ParentHoles(2, i)
'    End If
'  Next
'End If
'
''Load the report and pass the paramaeters to it
'sSql = sSql & sParentFilter
'frmCRViewer.ReportName = "Tops.rpt"
'frmCRViewer.RecordSelectionFormula = sSql
'frmCRViewer.Caption = "Crystal Reports - Formation Tops Report"
'Load frmCRViewer
'If Not (crxDatabaseField Is Nothing) Then Set crxDatabaseField = Nothing
'If Not (crxTable Is Nothing) Then Set crxTable = Nothing
'frmCRViewer.Show vbModal
'ShowStatus ("Ready")
'Screen.MousePointer = vbDefault
'Unload frmCRViewer
'frmFormationTops.Enabled = True
'frmFormationTops.SetFocus

exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPreview.Click"
   Resume Next 'exit_sub

End Sub


Private Sub Form_Load()
On Error GoTo err_handler

  Dim rs As ADODB.Recordset
  Dim sSql As String
  Dim i As Long
  
  Frame1.Visible = False
    
   FontFormControls Me
   
  optSortTops(0).value = (Cur_DisplayUnit = "MetricUnits_Id")

' Populate data source combo:-
  Set rs = New ADODB.Recordset
  rs.CursorLocation = adUseClient
  sSql = "SELECT UserSetID, UserSetName FROM LU_UserSet " _
      & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
      & " ORDER BY UserSetName"
      
  RWEB_Open
  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  RWEB_Close
  
  cboUserSet.Clear
 
  If rs.RecordCount > 0 Then
    Do While Not rs.EOF
      cboUserSet.AddItem rs!UserSetName
      cboUserSet.ItemData(cboUserSet.NewIndex) = rs!UserSetID
      If rs!UserSetID = Cur_UserSet Then
        cboUserSet.ListIndex = cboUserSet.NewIndex
      End If
      rs.MoveNext
    Loop
  End If
  
  rs.Close
  Set rs = Nothing
  
exit_sub:
   RWEB_Close
   Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_load"
    Resume exit_sub


End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo err_handler
OpenSettingsRS sLocalPath
UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", Cur_DisplayUnit
SaveSettingsRS
CloseSettingsRS

exit_sub:
    Exit Sub
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Unload"
    Resume exit_sub
End Sub

Private Sub optSortTops_Click(index As Integer)
On Error GoTo err_handler
If Me.Visible = False Then
    Exit Sub
End If
OpenSettingsRS sLocalPath
If index = 0 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
ElseIf index = 1 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "ImperialUnits_Id"
ElseIf index = 2 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "API_Units_Id"
ElseIf index = 3 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "CustomUnits_Id"
End If
SaveSettingsRS
CloseSettingsRS

exit_sub:
    Exit Sub
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".optSortTops_Click"
    Resume exit_sub
End Sub
