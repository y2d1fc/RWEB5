VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form Form1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB XML Well Export/Import"
   ClientHeight    =   9600
   ClientLeft      =   45
   ClientTop       =   540
   ClientWidth     =   10005
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9600
   ScaleWidth      =   10005
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboWell 
      Height          =   315
      Left            =   1770
      Style           =   2  'Dropdown List
      TabIndex        =   18
      Top             =   660
      Width           =   3315
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   6270
      Top             =   3690
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin VB.CheckBox chkExportDrillingData 
      Caption         =   "Export Drilling Data"
      Height          =   405
      Left            =   7350
      TabIndex        =   17
      Top             =   1710
      Width           =   2085
   End
   Begin VB.CheckBox chkExportGasData 
      Caption         =   "Export Gas Data"
      Height          =   405
      Left            =   7350
      TabIndex        =   16
      Top             =   1350
      Width           =   2085
   End
   Begin VB.CheckBox chkExportWell 
      Caption         =   "Export Well"
      Height          =   405
      Left            =   7350
      TabIndex        =   15
      Top             =   990
      Value           =   1  'Checked
      Width           =   2085
   End
   Begin VB.CheckBox chkExportLookups 
      Caption         =   "Export Lookups"
      Height          =   405
      Left            =   7350
      TabIndex        =   14
      Top             =   630
      Width           =   2085
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   285
      Left            =   150
      TabIndex        =   13
      Top             =   4560
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.TextBox txtImportDB 
      Height          =   285
      Left            =   1740
      TabIndex        =   12
      Text            =   "RWEB_JKT2"
      Top             =   3300
      Width           =   2535
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "Import from XML"
      Height          =   495
      Left            =   1440
      TabIndex        =   10
      Top             =   3780
      Width           =   1635
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export to XML"
      Height          =   495
      Left            =   3240
      TabIndex        =   1
      Top             =   1140
      Width           =   1635
   End
   Begin VB.TextBox txtHistory 
      Height          =   4515
      Left            =   90
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   4950
      Width           =   9765
   End
   Begin VB.Label Label5 
      Caption         =   "Import Database:"
      Height          =   345
      Left            =   270
      TabIndex        =   11
      Top             =   3330
      Width           =   1485
   End
   Begin VB.Label lblProcess 
      Caption         =   "Processing..."
      Height          =   555
      Left            =   270
      TabIndex        =   9
      Top             =   1740
      Width           =   4215
   End
   Begin VB.Label Label4 
      Caption         =   "Well:"
      Height          =   345
      Left            =   240
      TabIndex        =   8
      Top             =   720
      Width           =   1485
   End
   Begin VB.Label lblDBName 
      Caption         =   "(DB)"
      Height          =   345
      Left            =   1800
      TabIndex        =   7
      Top             =   420
      Width           =   1605
   End
   Begin VB.Label lblDBServer 
      Caption         =   "(Server)"
      Height          =   345
      Left            =   1800
      TabIndex        =   6
      Top             =   90
      Width           =   1605
   End
   Begin VB.Label Label2 
      Caption         =   "Database:"
      Height          =   345
      Left            =   240
      TabIndex        =   5
      Top             =   420
      Width           =   1485
   End
   Begin VB.Label Label1 
      Caption         =   "Database Server:"
      Height          =   345
      Left            =   240
      TabIndex        =   4
      Top             =   90
      Width           =   1485
   End
   Begin VB.Label lblNumRecs 
      Caption         =   "Label1"
      Enabled         =   0   'False
      Height          =   315
      Left            =   1410
      TabIndex        =   3
      Top             =   1380
      Visible         =   0   'False
      Width           =   2085
   End
   Begin VB.Label lblTable 
      Caption         =   "Label1"
      Enabled         =   0   'False
      Height          =   255
      Left            =   1410
      TabIndex        =   2
      Top             =   1110
      Visible         =   0   'False
      Width           =   2025
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsSQL As ADODB.Recordset
'Dim rsDest As ADODB.Recordset
'Dim rsSource As ADODB.Recordset
'
'Dim cnSQL As ADODB.Connection
'
'Dim cnSource As ADODB.Connection
'Dim cnDest As ADODB.Connection
'
'Dim bDestOracle As Boolean
'Dim bDestMSAccess As Boolean
'
'Dim sSQLConServer As String
'Dim sSQLConDB As String
Dim colDescribedTable As Collection
Dim bCancelCopy As Boolean

Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim oXMLDoc As MSXML2.DOMDocument
Dim oNode As MSXML2.IXMLDOMNode
'y Dim cu As New PDSIUOM.uom
Dim cnImp As ADODB.Connection

Dim nExportedDataRows As Long
Dim nCurrentImport As Long

Dim colWellSeq As Collection

Private Sub cmdCopySrc_To_Dest_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'
'
'   EnableControls False
'
'   If cnSource.State <> adStateClosed Then
'      cnSource.Close
'   End If
'   cnSource.Open
'
'   If cnDest.State <> adStateClosed Then
'      cnDest.Close
'   End If
'   cnDest.Open
'
'   sTxtHistory = ""
'   txtHistory.Text = sTxtHistory
'
'dtStart = Now
' sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
''Set rsTables = New ADODB.Recordset
'Set rsTables = cnDest.OpenSchema(adSchemaTables)
''rsTables.Open sSQL, cnDest
'
'If rsTables.State <> adStateClosed Then
' Do While Not rsTables.EOF
'
'   sTable = rsTables.Fields("TABLE_NAME").Value
'   If Left$(UCase(sTable), 4) = "MSYS" Then
'      GoTo NextTable
'   End If
'   If UCase(rsTables.Fields("TABLE_TYPE")) <> "TABLE" Then
'      GoTo NextTable
'   End If
'   lblTable.Caption = sTable
'   'lNumRecs = 0
'   'lblNumRecs.Caption = CStr(lNumRecs)
'
'   DoEvents
'
'   'Set rsSQL = New ADODB.Recordset
'   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL
'
'   On Error Resume Next
'   On Error GoTo 0
'
'   sSQL = "select * from [" & sTable & "]"
'   Set rsSource = New ADODB.Recordset
'   rsSource.Open sSQL, cnSource, adOpenForwardOnly, adLockReadOnly
'   If rsSource.State = adStateOpen Then
'   'cnDest.Execute "DELETE * FROM [" & sTable & "]"
'
'      Set rsDest = New ADODB.Recordset
'      rsDest.Open sSQL, cnDest, adOpenStatic, adLockOptimistic
'
'      If rsDest.State = adStateOpen Then
'         If rsDest.RecordCount = 0 Then
'
'            Do While Not rsSource.EOF
'               rsDest.AddNew
'               For lVar = 0 To rsSource.Fields.Count - 1
'                  rsDest.Fields(rsSource.Fields(lVar).Name) = rsSource.Fields(lVar).Value
'               Next
'
'               On Error Resume Next
'               rsDest.Update
'               If Err.Number <> 0 Then
'                  If Err.Number = -2147217887 Then
'                     sTxtHistory = "Did not add Records to " & UCase(sTable) & " - Requires a related record" & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'                     GoTo NextTable
'                  Else
'                     sTxtHistory = "Did not add Records to " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'                     GoTo NextTable
'                  End If
'               End If
'               'rsDest.Cancel
'               rsSource.MoveNext
'            Loop
'         Else
'            'Already populated
'            GoTo NextTable
'         End If
'      End If
'
'   End If
'
'   If Err.Number <> 0 Then
'      'If Err.Number = -2147217900 Then
'      '   'MsgBox Err.Number & ": " & Err.Description
'      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'      '   txtHistory.Text = sTxtHistory
'      '   GoTo NextTable
'      'Else
'      If Err.Number <> -2147217865 Then
'         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
'         If Err.Number = -2147217900 Then
'            'MsgBox Err.Number & ": " & Err.Description
'            sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         Else
'            sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         End If
'      End If
'   Else
'      sTxtHistory = "Added Records to " & UCase(sTable) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'   End If
'   On Error GoTo 0
'
'
'
'   'cnORA.Execute "DELETE FROM " & sTable
'
'NextTable:
'   rsTables.MoveNext
'   DoEvents
'   On Error GoTo 0
' Loop
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'End If
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnSource Is Nothing) Then
'      If cnSource.State <> adStateClosed Then
'         cnSource.Close
'      End If
'      'Set cnDest = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      'Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'   EnableControls True
'
'
End Sub


Private Sub cmdDropTables_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'
'
'   EnableControls False
'
'   'Set DL = New MSDASC.DataLinks
'   'Set cnDest = DL.PromptNew
'
'   bDestOracle = optDataDestination(0).Value
'   bDestMSAccess = Not bDestOracle
'
'   Set cnSQL = New ADODB.Connection
'   cnSQL.Provider = "SQLOLEDB"
'   cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   Set cnDest = New ADODB.Connection
'   'cnORA.Provider = "ORAOLEDB.ORACLE"
'   'cnORA.Properties("Prompt") = adPromptAlways 'Complete
'   'cnORA.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;'"
'   'cnORA.ConnectionString = "DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;"
'   'cnORA.ConnectionString = "Provider=MSDAORA;Password=power;User ID=rweb_login;Data Source=rwebora;Persist Security Info=True"
'
'   'cnORA.ConnectionString = "Provider=ADsDSOObject;Password=power;User ID=rweb_login;Encrypt Password=False;Data Source=RWEBORA;Location=RWEBORA.pdsint;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648"
'   'cnORA.ConnectionString = "Provider=OraOLEDB.Oracle.1;Persist Security Info=False;User ID="";Data Source="";Extended Properties="""
'   If bDestOracle Then
'      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
'      cnDest.Open
'   End If
'
'   If bDestMSAccess Then
'      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
'      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
'      On Error Resume Next
'      cnDest.Open
'      If Err.Number <> 0 Then
'         If Err.Number = -2147217843 Then
'            On Error GoTo 0
'            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
'            cnDest.Open
'         Else
'            On Error GoTo 0
'            cnDest.Open
'         End If
'      End If
'   End If
'
'   On Error GoTo 0
'
'   sTable = "tblAdmin"
'   sTable = "tblSecurity_User"
'   sTable = "LU_sec_UserType"
'   sTable = "tblDataSource"
'   sTable = "LU_UserSet"
'   sTable = "Well_Table"
'   sTable = "tblSidetrack"
'
'   sTxtHistory = ""
'   txtHistory.Text = sTxtHistory
'
'dtStart = Now
' sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'Set rsTables = New ADODB.Recordset
'sSQL = "SELECT * FROM sysobjects "
'sSQL = sSQL & " WHERE type='U' "
''tbl_Unit_Conversions
''sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
''sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
''sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
''sSQL = sSQL & "   ) "
'
'
'sSQL = sSQL & " ORDER BY sysobjects.name "
'
'rsTables.Open sSQL, cnSQL
'
'If rsTables.State <> adStateClosed Then
' Do While Not rsTables.EOF
'
'
'   sTable = rsTables.Fields(0).Value
'   sORATable = rsTables.Fields(0).Value
'
'   If sTable = "Cuttings_Description_Header_Table" And bDestOracle Then
'      sORATable = "CuttingsDescriptionHeaderTable"
'   End If
'   If sTable = "Wireline_Pressure_Gradient_Table" And bDestOracle Then
'      sORATable = "WirelinePressureGradientTable"
'   End If
'
'   lblTable.Caption = sTable
'   lNumRecs = 0
'   lblNumRecs.Caption = CStr(lNumRecs)
'
'   DoEvents
'
'   Set rsSQL = New ADODB.Recordset
'   rsSQL.Open "SELECT * FROM " & sTable, cnSQL
'
'   On Error Resume Next
'   cnDest.Execute "DROP TABLE " & sORATable
'   If Err.Number <> 0 Then
'      'If Err.Number = -2147217900 Then
'      '   'MsgBox Err.Number & ": " & Err.Description
'      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'      '   txtHistory.Text = sTxtHistory
'      '   GoTo NextTable
'      'Else
'      If Err.Number <> -2147217865 Then
'         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
'         If Err.Number = -2147217900 Then
'            'MsgBox Err.Number & ": " & Err.Description
'            sTxtHistory = "Did not drop TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         Else
'            sTxtHistory = "Did not drop TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         End If
'      End If
'   Else
'      sTxtHistory = "Dropped TABLE " & UCase(sORATable) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'   End If
'   On Error GoTo 0
'
'
'
'   'cnORA.Execute "DELETE FROM " & sTable
'
'   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
'      GoTo NextTable
'   End If
'
'NextTable:
'   rsTables.MoveNext
'   DoEvents
'   On Error GoTo 0
' Loop
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'End If
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'   EnableControls True
End Sub


Private Sub cmdEmptyDestTables_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'
'
'   EnableControls False
'
'   If cnDest.State <> adStateClosed Then
'      cnDest.Close
'   End If
'   cnDest.Open
'
'   'sSQL = "SELECT Name "
'   sSQL = "SELECT * "
'   sSQL = sSQL & " FROM MSysObjects "
'   sSQL = sSQL & " WHERE Type=1"
'   'sTable = "tblAdmin"
'   'sTable = "tblSecurity_User"
'   'sTable = "LU_sec_UserType"
'   'sTable = "tblDataSource"
'   'sTable = "LU_UserSet"
'   'sTable = "Well_Table"
'   'sTable = "tblSidetrack"
'
'   sTxtHistory = ""
'   txtHistory.Text = sTxtHistory
'
'dtStart = Now
' sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'Set rsTables = New ADODB.Recordset
'sSQL = "SELECT * FROM sysobjects "
'sSQL = sSQL & " WHERE type='U' "
'   sSQL = "SELECT * "
'   sSQL = sSQL & " FROM MSysObjects "
'   sSQL = sSQL & " WHERE Type=1"
''tbl_Unit_Conversions
''sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
''sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
''sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
''sSQL = sSQL & "   ) "
'
'
'sSQL = sSQL & " ORDER BY name "
'Set rsTables = cnDest.OpenSchema(adSchemaTables)
''rsTables.Open sSQL, cnDest
'
'If rsTables.State <> adStateClosed Then
' Do While Not rsTables.EOF
'
'   sTable = rsTables.Fields("TABLE_NAME").Value
'   If Left$(UCase(sTable), 4) = "MSYS" Then
'      GoTo NextTable
'   End If
'   If UCase(rsTables.Fields("TABLE_TYPE")) <> "TABLE" Then
'      GoTo NextTable
'   End If
'   lblTable.Caption = sTable
'   'lNumRecs = 0
'   'lblNumRecs.Caption = CStr(lNumRecs)
'
'   DoEvents
'
'   'Set rsSQL = New ADODB.Recordset
'   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL
'
'   On Error Resume Next
'   'cnDest.Execute "DELETE * FROM [" & sTable & "]"
'   cnDest.Execute "DELETE  FROM [" & sTable & "]"
'   If Err.Number <> 0 Then
'      'If Err.Number = -2147217900 Then
'      '   'MsgBox Err.Number & ": " & Err.Description
'      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'      '   txtHistory.Text = sTxtHistory
'      '   GoTo NextTable
'      'Else
'      If Err.Number <> -2147217865 Then
'         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
'         If Err.Number = -2147217900 Then
'            'MsgBox Err.Number & ": " & Err.Description
'            sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         Else
'            sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         End If
'      End If
'   Else
'      sTxtHistory = "Deleted Records from " & UCase(sTable) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'   End If
'   On Error GoTo 0
'
'
'
'   'cnORA.Execute "DELETE FROM " & sTable
'
'NextTable:
'   rsTables.MoveNext
'   DoEvents
'   On Error GoTo 0
' Loop
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'End If
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      'Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'   EnableControls True
'
End Sub


Private Sub cmdExportx_Click()
Dim lVar As Long
Dim lVal As Long
Dim dbVal As Double

Dim arByte() As Byte
Dim sGuid As String
Dim lOfs As Long
Dim sTable As String
Dim sORATable As String
Dim sCreateSQL As String
Dim sSQL As String
Dim DL As MSDASC.DataLinks
Dim sColumnSQL As String
Dim sBoolDefs() As String
Dim rsTables As ADODB.Recordset
Dim lNumRecs As Long
Dim sTxtHistory As String
Dim sCLOBDefs() As String
Dim dtStart As Date, dtEnd As Date
'y Dim cu As PDSIUOM.uom
Dim dblVal As Double
Dim dblValAfter As Double

Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim MSXML As MSXML2.DOMDocument
Dim o As MSXML2.IXMLDOMNode


   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.CreateTextFile(App.Path & "\RWEB_XML.xml", True)
   'Set msXML = New MSXML2.DOMDocument
   'msXML.appendChild
   EnableControls Me, False
   
   'Set DL = New MSDASC.DataLinks
   'Set cnDest = DL.PromptNew
   
'   Set cnSQL = New ADODB.Connection
'   cnSQL.Provider = "SQLOLEDB"
'   cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
   
   On Error GoTo 0
   
   sTable = "tblAdmin"
   sTable = "tblSecurity_User"
   sTable = "LU_sec_UserType"
   sTable = "tblDataSource"
   sTable = "LU_UserSet"
   sTable = "Well_Table"
   sTable = "tblSidetrack"
   sTable = "Gas_Table"
   
   sTxtHistory = ""
   txtHistory.Text = sTxtHistory
   
dtStart = Now
 sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory

'y   Set cu = New PDSIUOM.uom
   'cu.ConnectionString = cnSQL.ConnectionString
'y   cu.Load cnRweb.ConnectionString, Cur_DisplayUnit

Set rsTables = New ADODB.Recordset
sSQL = "SELECT * FROM sysobjects "
sSQL = sSQL & " WHERE type='U' "
'sSQL = sSQL & " AND name>'Morning_Report_Table'"
sSQL = sSQL & " AND name <>'TBLMLGASDATA'"
sSQL = sSQL & " AND name <>'TBLMLDATA'"
'sSQL = sSQL & " OR name='LWD_Tools'"
'sSQL = sSQL & " AND name='LU_Units'"
'sSQL = sSQL & " AND name='Well_Table'"
'sSQL = sSQL & " AND name='Cuttings_Description_Header_Table'"
'sSQL = sSQL & " AND name='Cuttings_Lithology_Table'"
'tbl_Unit_Conversions
'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'sSQL = sSQL & "   ) "
sSQL = sSQL & " ORDER BY sysobjects.name "
RWEB_Open

rsTables.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly
Dim sLabel As String
Dim sField As String
Dim bUpdate As Boolean
Dim bAnyUnits As Boolean

      oTS.WriteLine "<?xml version=" & Chr$(34) & "1.0" & Chr$(34) & "?>"
      oTS.WriteLine "<ROOT>"

If rsTables.State <> adStateClosed Then
 Do While Not rsTables.EOF
   
   
   sTable = rsTables.Fields(0).Value
   sORATable = rsTables.Fields(0).Value
   
   lblTable.Caption = sTable
   lNumRecs = 0
   lblNumRecs.Caption = CStr(lNumRecs)
   
   DoEvents
   
   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
      GoTo NextTable
   End If
   
   'If UCase(sTable) = "LU_LWD_TOOL_SPECS" Then
   '   GoTo NextTable
   'End If
   
   Set rsSQL = New ADODB.Recordset
   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL, adOpenStatic, adLockOptimistic
   rsSQL.Open "SELECT * FROM " & sTable, cnRweb, adOpenStatic, adLockOptimistic
   If rsSQL.State <> adStateClosed Then
      
           
      oTS.WriteLine "<" & sTable & ">"
      
      Do While Not rsSQL.EOF
      
         
         oTS.Write "<ROW "
               
         For lVar = 0 To rsSQL.Fields.Count - 1
         
            If rsSQL.Fields(lVar).Type <> 128 And (rsSQL.Fields(lVar).Type <> 205) Then
               If rsSQL.Fields(lVar).Name <> "rowguid" Then
                  If Not IsNull(rsSQL.Fields(lVar).Value) Then
                     sField = rsSQL.Fields(lVar).Value
                     If rsSQL.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                        oTS.Write " " & rsSQL.Fields(lVar).Name & "=" & FormatXML(Format$(rsSQL.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                     ElseIf rsSQL.Fields(lVar).Type = adDBDate Then   '135 Then
                        oTS.Write " " & rsSQL.Fields(lVar).Name & "=" & FormatXML(Format$(rsSQL.Fields(lVar).Value, "dd-Mmm-yyyy"))
                     Else
                        oTS.Write " " & rsSQL.Fields(lVar).Name & "=" & FormatXML(sField)
                     End If
                  End If
               End If
            End If
         Next
         
         oTS.Write ">"
         oTS.Write "</ROW>"
         oTS.WriteLine ""
         rsSQL.MoveNext
      
         lNumRecs = lNumRecs + 1
         lblNumRecs.Caption = CStr(lNumRecs)
         DoEvents
      Loop
      
      oTS.WriteLine "</" & sTable & ">"
      
   End If

      sTxtHistory = "Exported TABLE " & UCase(sORATable) & " - " & lNumRecs & " Record(s)" & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory

NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
      oTS.WriteLine "</ROOT>"
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
   ReleaseObject rsTables
   ReleaseObject rsSQL
   
   RWEB_Close
   'ReleaseObject cnRweb
   
   EnableControls Me, True
End Sub


Private Function SqlChar(ByVal sTxt As String) As String
   SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
End Function



Private Sub cmdGetDest_Click()
'Dim a As MSDASC.DataLinks
'
'   Set a = New MSDASC.DataLinks
'   Set cnDest = New ADODB.Connection
'   a.PromptEdit cnDest
'   txtDestDB.Text = cnDest.Properties("Data Source").Value
'
End Sub

Private Sub cmdGetSource_Click()
'Dim a As MSDASC.DataLinks
'
'   Set a = New MSDASC.DataLinks
'   Set cnSource = New ADODB.Connection
'   cnSource.Provider = "Microsoft.Jet.OLEDB.4.0"
'   a.PromptEdit cnSource
'   txtSrcDB.Text = cnSource.Properties("Data Source").Value
End Sub


'Private Sub cmdImport_Old_Click()
'Dim oDOM As MSXML2.DOMDocument
'Dim oNode As IXMLDOMNode
'Dim lVar As Long
'Dim oTables As IXMLDOMNode
'Dim oTable As IXMLDOMNode
'Dim sSQL As String
'Dim sColumnList As String
'Dim sColumnValList As String
'Dim lRows As Long
'Dim lCols As Long
'Dim sTxtHistory As String
'
'    sTxtHistory = ""
'   Set cnSQL = New ADODB.Connection
'   cnSQL.Provider = "SQLOLEDB"
'   cnSQL.Properties("Prompt") = adPromptComplete
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   Set oDOM = New MSXML2.DOMDocument
'
'   oDOM.async = False
'   oDOM.resolveExternals = False
'   oDOM.Load App.Path & "\RWEB_XML.xml"
'
'
'   Set oNode = oDOM.documentElement.firstChild
'   Set oTables = oDOM.childNodes(oDOM.childNodes.length - 1) 'should be at root
'   For lVar = 0 To oTables.childNodes.length - 1
'      Set oTable = oTables.childNodes(lVar)
'
'      sSQL = "SET IDENTITY_INSERT " & oTable.nodeName & " ON"
'      On Error Resume Next
'      cnSQL.Execute sSQL
'      On Error GoTo 0
'
'      For lRows = 0 To oTable.childNodes.length - 1
'         'oTable.childNodes(lrow).nodeName
'         sColumnList = ""
'         sColumnValList = ""
'
'         For lCols = 0 To oTable.childNodes(lRows).Attributes.length - 1
'            If lCols <> 0 Then
'               sColumnList = sColumnList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeName
'            Else
'               sColumnList = oTable.childNodes(lRows).Attributes(lCols).nodeName
'            End If
'
'            If lCols <> 0 Then
'               'sColumnValList = sColumnValList & "," & SQLChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
'               If oTable.childNodes(lRows).Attributes(lCols).nodeValue = "True" Then
'                  sColumnValList = sColumnValList & "," & SqlChar("1")
'               ElseIf oTable.childNodes(lRows).Attributes(lCols).nodeValue = "False" Then
'                  sColumnValList = sColumnValList & "," & SqlChar("0")
'               Else
'                  If (oTable.nodeName = "Morning_Report_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "Daily_Cost") Then
'                    sColumnValList = sColumnValList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  ElseIf (oTable.nodeName = "Well_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "AFE_Amount") Then
'                    sColumnValList = sColumnValList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  Else
'                    sColumnValList = sColumnValList & "," & SqlChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
'                  End If
'               End If
'            Else
'
'               If oTable.childNodes(lRows).Attributes(lCols).nodeValue = "True" Then
'                  sColumnValList = SqlChar("1")
'               ElseIf oTable.childNodes(lRows).Attributes(lCols).nodeValue = "False" Then
'                  sColumnValList = SqlChar("0")
'               Else
'                  If (oTable.nodeName = "Morning_Report_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "Daily_Cost") Then
'                    sColumnValList = oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  ElseIf (oTable.nodeName = "Well_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "AFE_Amount") Then
'                    sColumnValList = oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  Else
'                    sColumnValList = SqlChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
'                  End If
'               End If
'            End If
'         Next lCols
'
'         sSQL = "INSERT INTO " & oTable.nodeName
'         sSQL = sSQL & " (" & sColumnList & ") "
'         sSQL = sSQL & " VALUES( " & sColumnValList & ")"
'         cnSQL.Execute sSQL
'      Next lRows
'
'      sSQL = "SET IDENTITY_INSERT " & oTable.nodeName & " OFF"
'      On Error Resume Next
'      cnSQL.Execute sSQL
'      On Error GoTo 0
'
'
'      sTxtHistory = "Imported TABLE " & UCase(oTable.nodeName) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'      DoEvents
'
'   Next
'
'   Set oNode = oNode.firstChild
'   'oDOM.nodeName
'End Sub

Private Sub cmdPrimaryKeys_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim rsPKeys As ADODB.Recordset
'
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'
'   EnableControls False
'
'   bDestOracle = optDataDestination(0).Value
'   bDestMSAccess = Not bDestOracle
'
'   Set cnSQL = New ADODB.Connection
'   'cnSQL.Provider = "SQLOLEDB"
'   'cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   Set cnDest = New ADODB.Connection
'   If bDestOracle Then
'      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
'      cnDest.Open
'   End If
'
'   If bDestMSAccess Then
'      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
'      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
'      On Error Resume Next
'      cnDest.Open
'      If Err.Number <> 0 Then
'         If Err.Number = -2147217843 Then
'            On Error GoTo 0
'            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
'            cnDest.Open
'         Else
'            On Error GoTo 0
'            cnDest.Open
'         End If
'      End If
'   End If
'
'   On Error GoTo 0
'
'   sTxtHistory = txtHistory.Text
'   sTxtHistory = vbCrLf & "Primary Keys " & vbCrLf & vbCrLf & sTxtHistory
'   txtHistory.Text = sTxtHistory
'
'   dtStart = Now
'   sTxtHistory = "Started " & dtStart & vbCrLf & vbCrLf & sTxtHistory
'   txtHistory.Text = sTxtHistory
'
'   Set rsTables = New ADODB.Recordset
'   sSQL = "SELECT * FROM sysobjects "
'   sSQL = sSQL & " WHERE type='U' "
'   'tbl_Unit_Conversions
'   'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'   'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'   'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'   'sSQL = sSQL & "   ) "
'   sSQL = sSQL & " ORDER BY sysobjects.name "
'
'   rsTables.Open sSQL, cnSQL
'
'   If rsTables.State <> adStateClosed Then
'      Do While Not rsTables.EOF
'
'
'         sTable = rsTables.Fields(0).Value
'         sORATable = rsTables.Fields(0).Value
'
'         If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
'            GoTo NextPrimaryKeyTable
'         End If
'
'         Set rsPKeys = New ADODB.Recordset
'         sSQL = "sp_pkeys '" & sTable & "'"
'         'rsPKeys.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly, adCmdStoredProc
'         Set rsPKeys = cnSQL.Execute(sSQL)
''   sSQL = "ALTER TABLE Well_Table ADD CONSTRAINT Well_Table_Sequence_PK PRIMARY KEY nonclustered (Seq)"
''   cnRweb.Execute sSQL
'
'         If rsPKeys.State = adStateOpen Then
'            If Not rsPKeys.EOF Then
'               'If rsPKeys.RecordCount > 1 Then Stop
'
'               sSQL = "ALTER TABLE " & rsPKeys.Fields("Table_Name").Value
'               sSQL = sSQL & " ADD CONSTRAINT " & rsPKeys.Fields("PK_Name").Value & " PRIMARY KEY "
'               sSQL = sSQL & " ([" & rsPKeys.Fields("Column_Name").Value & "]"
'               rsPKeys.MoveNext
'               Do While Not rsPKeys.EOF
'                  sSQL = sSQL & ", [" & rsPKeys.Fields("Column_Name").Value & "]"
'                  rsPKeys.MoveNext
'               Loop
'               sSQL = sSQL & ")"
'
'               On Error Resume Next
'               cnDest.Execute sSQL
'               If Err.Number <> 0 Then
'                  If Err.Number = -2147217900 Then
'                     'MsgBox Err.Number & ": " & Err.Description
'                     sTxtHistory = "Did not create PRIMARY KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'                     GoTo NextPrimaryKeyTable
'                  Else
'                     sTxtHistory = "Did not create PRIMARY KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'                     GoTo NextPrimaryKeyTable
'                  End If
'               End If
'               On Error GoTo 0
'
'               sTxtHistory = "Created PRIMARY KEY " & UCase(sORATable) & vbCrLf & sTxtHistory
'               txtHistory.Text = sTxtHistory
'
'               DoEvents
'            End If
'         End If
'
'NextPrimaryKeyTable:
'         rsTables.MoveNext
'         DoEvents
'         On Error GoTo 0
'      Loop
'   End If
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'   EnableControls True
End Sub


Private Sub cmdRelationships_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim rsFKeys As ADODB.Recordset
'
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'
'Dim PK_Cols As String
'Dim FK_Cols As String
'Dim FK_Table As String
'Dim PK_Table As String
'Dim FK_Name As String
'Dim bCreateFK As Boolean
'
'   EnableControls False
'
'   bDestOracle = optDataDestination(0).Value
'   bDestMSAccess = Not bDestOracle
'
'   Set cnSQL = New ADODB.Connection
'   'cnSQL.Provider = "SQLOLEDB"
'   'cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   Set cnDest = New ADODB.Connection
'   If bDestOracle Then
'      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
'      cnDest.Open
'   End If
'
'   If bDestMSAccess Then
'      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
'      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
'      On Error Resume Next
'      cnDest.Open
'      If Err.Number <> 0 Then
'         If Err.Number = -2147217843 Then
'            On Error GoTo 0
'            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
'            cnDest.Open
'         Else
'            On Error GoTo 0
'            cnDest.Open
'         End If
'      End If
'   End If
'
'   On Error GoTo 0
'
'   sTxtHistory = txtHistory.Text
'   sTxtHistory = vbCrLf & "Foreign Keys " & vbCrLf & vbCrLf & sTxtHistory
'   txtHistory.Text = sTxtHistory
'
'   dtStart = Now
'   sTxtHistory = "Started " & dtStart & vbCrLf & vbCrLf & sTxtHistory
'   txtHistory.Text = sTxtHistory
'
'
'   Set rsTables = New ADODB.Recordset
'   sSQL = "SELECT * FROM sysobjects "
'   sSQL = sSQL & " WHERE type='U' "
'   'tbl_Unit_Conversions
'   'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'   'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'   'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'   'sSQL = sSQL & "   ) "
'   sSQL = sSQL & " ORDER BY sysobjects.name "
'
'   rsTables.Open sSQL, cnSQL
'
'   If rsTables.State <> adStateClosed Then
'      Do While Not rsTables.EOF
'
'
'         sTable = rsTables.Fields(0).Value
'         sORATable = rsTables.Fields(0).Value
'
'         If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
'            GoTo NextForeignKeyTable
'         End If
'
'         Set rsFKeys = New ADODB.Recordset
'         sSQL = "sp_fkeys @fktable_name='" & sTable & "'"
'         'rsFKeys.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly, adCmdStoredProc
'         rsFKeys.CursorType = adOpenStatic
'         rsFKeys.LockType = adLockReadOnly
'         Set rsFKeys = cnSQL.Execute(sSQL)
''   sSQL = "ALTER TABLE Well_Table ADD CONSTRAINT Well_Table_Sequence_PK PRIMARY KEY nonclustered (Seq)"
''   cnRweb.Execute sSQL
'
'         bCreateFK = False
'
'         If rsFKeys.State = adStateOpen Then
'            If Not rsFKeys.EOF Then
'               PK_Cols = ""
'               FK_Cols = ""
'               FK_Table = ""
'               PK_Table = ""
'               FK_Name = ""
'
'               If rsFKeys.RecordCount > 1 Then Stop
'               Do While Not rsFKeys.EOF
'                  'If rsFKeys.Fields("KEY_SEQ") <> 1 Then Stop
'                  If rsFKeys.Fields("KEY_SEQ") = 1 And FK_Name <> "" Then
'                     'Stop
'                     'Create Foreign Key
'
'                     If UCase(PK_Table) <> UCase("Well_Formation_Tops_Table") Then
'                        sSQL = "ALTER TABLE " & FK_Table
'                        'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
'                        sSQL = sSQL & " ADD CONSTRAINT " & FK_Name & " FOREIGN KEY "
'                        sSQL = sSQL & " (" & FK_Cols & ")"
'                        sSQL = sSQL & " REFERENCES " & PK_Table
'                        sSQL = sSQL & " (" & PK_Cols & ")"
'                        If UCase(PK_Table) <> UCase("Well_Formation_Tops_Table") Then
'                           sSQL = sSQL & "  ON DELETE CASCADE"
'                        End If
'                     Else
'                        sSQL = "ALTER TABLE " & FK_Table
'                        'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
'                        sSQL = sSQL & " ADD FOREIGN KEY "
'                        sSQL = sSQL & " (" & FK_Cols & ")"
'                        sSQL = sSQL & " REFERENCES " & PK_Table
'                        sSQL = sSQL & " (" & PK_Cols & ")"
'                        If UCase(PK_Table) <> UCase("Well_Formation_Tops_Table") Then
'                           sSQL = sSQL & "  ON DELETE CASCADE"
'                        End If
'                     End If
'
'                     On Error Resume Next
'                     cnDest.Execute sSQL
'                     If Err.Number <> 0 Then
'                        If Err.Number = -2147217900 Then
'                           'MsgBox Err.Number & ": " & Err.Description
'                           sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                           txtHistory.Text = sTxtHistory
'                           'MsgBox Err.Description
'                           'GoTo NextForeignKeyTable
'                        Else
'                           sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                           txtHistory.Text = sTxtHistory
'                           'MsgBox Err.Description
'                           'GoTo NextForeignKeyTable
'                        End If
'                     Else
'                        sTxtHistory = "Created FOREIGN KEY " & UCase(sORATable) & "(" & FK_Cols & ")" & vbCrLf & sTxtHistory
'                        txtHistory.Text = sTxtHistory
'
'                        DoEvents
'
'                     End If
'                     On Error GoTo 0
'
'                     PK_Cols = ""
'                     FK_Cols = ""
'                     FK_Table = ""
'                     PK_Table = ""
'                     FK_Name = ""
'
'                  End If
'
''                  sSQL = "ALTER TABLE " & rsFKeys.Fields("FKTABLE_NAME").Value
''                  'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
''                  sSQL = sSQL & " ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
''                  sSQL = sSQL & " ([" & rsFKeys.Fields("FKCOLUMN_NAME").Value & "])"
''                  sSQL = sSQL & " REFERENCES " & rsFKeys.Fields("PKTABLE_NAME").Value
''                  sSQL = sSQL & " ([" & rsFKeys.Fields("PKCOLUMN_NAME").Value & "])"
''                  sSQL = sSQL & "  ON DELETE CASCADE"
'
'
'                  If PK_Cols <> "" Then
'                     PK_Cols = PK_Cols & ","
'                  End If
'                  PK_Cols = PK_Cols & "[" & rsFKeys.Fields("PKCOLUMN_NAME").Value & "]"
'
'                  If FK_Cols <> "" Then
'                     FK_Cols = FK_Cols & ","
'                  End If
'                  FK_Cols = FK_Cols & "[" & rsFKeys.Fields("FKCOLUMN_NAME").Value & "]"
'                  FK_Table = rsFKeys.Fields("FKTABLE_NAME").Value
'                  PK_Table = rsFKeys.Fields("PKTABLE_NAME").Value
'                  FK_Name = rsFKeys.Fields("FK_Name").Value
'
'
'                  rsFKeys.MoveNext
'                  'Do While Not rsFKeys.EOF
'                  '   sSQL = sSQL & ", [" & rsFKeys.Fields("Column_Name").Value & "]"
'                  '   rsFKeys.MoveNext
'               Loop
'
'               If FK_Name <> "" Then
'                  sSQL = "ALTER TABLE " & FK_Table
'                  'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
'                  sSQL = sSQL & " ADD CONSTRAINT " & FK_Name & " FOREIGN KEY "
'                  sSQL = sSQL & " (" & FK_Cols & ")"
'                  sSQL = sSQL & " REFERENCES " & PK_Table
'                  sSQL = sSQL & " (" & PK_Cols & ")"
'                  sSQL = sSQL & "  ON DELETE CASCADE"
'
'                  On Error Resume Next
'                  cnDest.Execute sSQL
'                  If Err.Number <> 0 Then
'                     If Err.Number = -2147217900 Then
'                        'MsgBox Err.Number & ": " & Err.Description
'                        sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                        txtHistory.Text = sTxtHistory
'                        'MsgBox Err.Description
'                        'GoTo NextForeignKeyTable
'                     Else
'                        sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                        txtHistory.Text = sTxtHistory
'                        'MsgBox Err.Description
'                        'GoTo NextForeignKeyTable
'                     End If
'                  Else
'                     sTxtHistory = "Created FOREIGN KEY " & UCase(sORATable) & "(" & FK_Cols & ")" & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'
'                     DoEvents
'
'                  End If
'                  On Error GoTo 0
'               End If
'
''               sSQL = sSQL & ")"
'
''               On Error Resume Next
''               cnDest.Execute sSQL
''               If Err.Number <> 0 Then
''                  If Err.Number = -2147217900 Then
''                     'MsgBox Err.Number & ": " & Err.Description
''                     sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
''                     txtHistory.Text = sTxtHistory
''                     GoTo NextForeignKeyTable
''                  Else
''                     sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
''                     txtHistory.Text = sTxtHistory
''                     GoTo NextForeignKeyTable
''                  End If
''               End If
''               On Error GoTo 0
'
''               sTxtHistory = "Created FOREIGN KEY " & UCase(sORATable) & vbCrLf & sTxtHistory
''               txtHistory.Text = sTxtHistory
'
'               DoEvents
'            End If
'         End If
'
'NextForeignKeyTable:
'         rsTables.MoveNext
'         On Error GoTo 0
'         DoEvents
'      Loop
'   End If
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'   EnableControls True
'
End Sub


Private Sub cmdUniqueIndexes_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'Dim sTableID As String
'
'   EnableControls False
'
'   'Set DL = New MSDASC.DataLinks
'   'Set cnDest = DL.PromptNew
'
'   bDestOracle = optDataDestination(0).Value
'   bDestMSAccess = Not bDestOracle
'
'   Set cnSQL = New ADODB.Connection
'   cnSQL.Provider = "SQLOLEDB"
'   cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   Set cnDest = New ADODB.Connection
'   'cnORA.Provider = "ORAOLEDB.ORACLE"
'   'cnORA.Properties("Prompt") = adPromptAlways 'Complete
'   'cnORA.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;'"
'   'cnORA.ConnectionString = "DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;"
'   'cnORA.ConnectionString = "Provider=MSDAORA;Password=power;User ID=rweb_login;Data Source=rwebora;Persist Security Info=True"
'
'   'cnORA.ConnectionString = "Provider=ADsDSOObject;Password=power;User ID=rweb_login;Encrypt Password=False;Data Source=RWEBORA;Location=RWEBORA.pdsint;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648"
'   'cnORA.ConnectionString = "Provider=OraOLEDB.Oracle.1;Persist Security Info=False;User ID="";Data Source="";Extended Properties="""
'   If bDestOracle Then
'      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
'      cnDest.Open
'   End If
'
'   If bDestMSAccess Then
'      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
'      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
'      On Error Resume Next
'      cnDest.Open
'      If Err.Number <> 0 Then
'         If Err.Number = -2147217843 Then
'            On Error GoTo 0
'            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
'            cnDest.Open
'         Else
'            On Error GoTo 0
'            cnDest.Open
'         End If
'      End If
'   End If
'
'   On Error GoTo 0
'
'   sTable = "tblAdmin"
'   sTable = "tblSecurity_User"
'   sTable = "LU_sec_UserType"
'   sTable = "tblDataSource"
'   sTable = "LU_UserSet"
'   sTable = "Well_Table"
'   sTable = "tblSidetrack"
'
'   sTxtHistory = ""
'   txtHistory.Text = sTxtHistory
'
'dtStart = Now
' sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'Set rsTables = New ADODB.Recordset
'sSQL = "SELECT * FROM sysobjects "
'sSQL = sSQL & " WHERE type='U' "
''tbl_Unit_Conversions
''sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
''sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
''sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
''sSQL = sSQL & "   ) "
'
'
'sSQL = sSQL & " ORDER BY sysobjects.name "
'
'rsTables.Open sSQL, cnSQL
'
'If rsTables.State <> adStateClosed Then
' Do While Not rsTables.EOF
'
'
'   sTable = rsTables.Fields(0).Value
'   sORATable = rsTables.Fields(0).Value
'
'   If sTable = "Cuttings_Description_Header_Table" And bDestOracle Then
'      sORATable = "CuttingsDescriptionHeaderTable"
'   End If
'   If sTable = "Wireline_Pressure_Gradient_Table" And bDestOracle Then
'      sORATable = "WirelinePressureGradientTable"
'   End If
'
'   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
'      GoTo NextTable
'   End If
'
'   sTableID = rsTables.Fields("id").Value
'
'   lblTable.Caption = sTable
'   lNumRecs = 0
'   lblNumRecs.Caption = CStr(lNumRecs)
'
'   DoEvents
'
'   Set rsSQL = New ADODB.Recordset
'
'   sSQL = "select i.name IXName,ik.colid,c.name ColName "
'   sSQL = sSQL & " from sysobjects o,sysindexes i,sysindexkeys ik,syscolumns c"
'   sSQL = sSQL & " where o.parent_obj=" & sTableID
'   sSQL = sSQL & " and o.xtype='UQ'"
'   sSQL = sSQL & " and i.id = o.parent_obj"
'   sSQL = sSQL & " and i.name=o.name"
'   sSQL = sSQL & " and ik.id=i.id"
'   sSQL = sSQL & " and ik.indid=i.indid"
'   sSQL = sSQL & " and c.id=ik.id"
'   sSQL = sSQL & " and c.colid=ik.colid"
'
'   rsSQL.Open sSQL, cnSQL
'
'   If rsSQL.State <> adStateOpen Then
'      GoTo NextTable
'   End If
'
'   If rsSQL.EOF Then
'      GoTo NextTable
'   End If
'
'   sSQL = "ALTER TABLE " & sORATable
'   sSQL = sSQL & " ADD CONSTRAINT [" & rsSQL.Fields("IXName").Value & "] UNIQUE "
'   sSQL = sSQL & " ([" & rsSQL.Fields("ColName").Value & "])"
'
'   On Error Resume Next
'   cnDest.Execute sSQL
'   If Err.Number <> 0 Then
'      'If Err.Number = -2147217900 Then
'      '   'MsgBox Err.Number & ": " & Err.Description
'      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'      '   txtHistory.Text = sTxtHistory
'      '   GoTo NextTable
'      'Else
'      If Err.Number <> -2147217865 Then
'         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
'         If Err.Number = -2147217900 Then
'            'MsgBox Err.Number & ": " & Err.Description
'            sTxtHistory = "Did not add INDEX " & UCase(sORATable) & " (" & rsSQL.Fields("IXName").Value & ")" & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         Else
'            sTxtHistory = "Did not add INDEX " & UCase(sORATable) & " (" & rsSQL.Fields("IXName").Value & ")" & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'         End If
'      End If
'   Else
'      sTxtHistory = "Added INDEX " & UCase(sORATable) & " (" & rsSQL.Fields("IXName").Value & ")" & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'   End If
'   On Error GoTo 0
'
'
'
'   'cnORA.Execute "DELETE FROM " & sTable
'
'
'NextTable:
'   rsTables.MoveNext
'   DoEvents
'   On Error GoTo 0
' Loop
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'End If
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'   EnableControls True
End Sub


Private Sub cmdUpdateInUnits_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'Dim cu As Geol_UOM.uom
'Dim dblVal As Double
'Dim dblValAfter As Double
'
'   EnableControls False
'
'   'Set DL = New MSDASC.DataLinks
'   'Set cnDest = DL.PromptNew
'
'   Set cnSQL = New ADODB.Connection
'   cnSQL.Provider = "SQLOLEDB"
'   cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   On Error GoTo 0
'
'   sTable = "tblAdmin"
'   sTable = "tblSecurity_User"
'   sTable = "LU_sec_UserType"
'   sTable = "tblDataSource"
'   sTable = "LU_UserSet"
'   sTable = "Well_Table"
'   sTable = "tblSidetrack"
'   sTable = "Gas_Table"
'
'   sTxtHistory = ""
'   txtHistory.Text = sTxtHistory
'
'dtStart = Now
' sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'   Set cu = New Geol_UOM.uom
'   cu.ConnectionString = cnSQL.ConnectionString
'   cu.Load
'
'Set rsTables = New ADODB.Recordset
'sSQL = "SELECT * FROM sysobjects "
'sSQL = sSQL & " WHERE type='U' "
''sSQL = sSQL & " AND name='Well_Casing_Table'"
''sSQL = sSQL & " AND name='Gas_Table'"
''tbl_Unit_Conversions
''sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
''sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
''sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
''sSQL = sSQL & "   ) "
'sSQL = sSQL & " ORDER BY sysobjects.name "
'
'rsTables.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly
'Dim sLabel As String
'Dim sField As String
'Dim bUpdate As Boolean
'Dim bAnyUnits As Boolean
'
'If rsTables.State <> adStateClosed Then
' Do While Not rsTables.EOF
'
'
'   sTable = rsTables.Fields(0).Value
'   sORATable = rsTables.Fields(0).Value
'
'   lblTable.Caption = sTable
'   lNumRecs = 0
'   lblNumRecs.Caption = CStr(lNumRecs)
'
'   DoEvents
'
'   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
'      GoTo NextTable
'   End If
'
'   If UCase(sTable) = "LU_LWD_TOOL_SPECS" Then
'      GoTo NextTable
'   End If
'
'   Set rsSQL = New ADODB.Recordset
'   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL, adOpenStatic, adLockOptimistic
'   rsSQL.Open "SELECT * FROM " & sTable, cnSQL, adOpenStatic, adLockOptimistic
'   If rsSQL.State <> adStateClosed Then
'
'      Do While Not rsSQL.EOF
'
'         bUpdate = False
'         bAnyUnits = False
'         For lVar = 0 To (rsSQL.Fields.Count - 1)
'            sField = rsSQL.Fields(lVar).Name
'            On Error Resume Next
'            sLabel = ""
'            sLabel = cu.Label(sTable, sField)
'            If Err.Number = 0 Then
'               bAnyUnits = True
'               If Not IsNull(rsSQL.Fields(lVar).Value) Then
'                  dblVal = rsSQL.Fields(lVar).Value
'                  dblValAfter = cu.storeY(sTable, sField, dblVal)
'                  If dblVal <> dblValAfter Then
'                     'If MsgBox("Value changed [" & sField & "]" & vbCrLf & "Before: " & dblVal & " (" & sLabel & ")" & vbCrLf & "After: " & dblValAfter & vbCrLf & vbCrLf & "Try next table?", vbQuestion + vbYesNoCancel) = vbYes Then
'                     '   GoTo NextTable
'                        bUpdate = True
'                        rsSQL.Fields(lVar).Value = dblValAfter
'                     'End If
'                  End If
'               End If
'            End If
'         Next
'
'         If bUpdate Then
'            rsSQL.Update
'         End If
'
'         On Error GoTo 0
'         lNumRecs = lNumRecs + 1
'         lblNumRecs.Caption = CStr(lNumRecs)
'         DoEvents
'
'         If Not bAnyUnits Then
'            Exit Do
'         End If
'         rsSQL.MoveNext
'      Loop
'
'      sTxtHistory = "Update TABLE " & UCase(sORATable) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'
'      'sCreateSQL = "ALTER TABLE WELL_TABLE ADD CONSTRAINT DF_Well_Table_ArchiveFlag DEFAULT (0) FOR ARCHIVEFLAG"
'
'      lblNumRecs.Caption = CStr(lNumRecs)
'      DoEvents
'
'      If bAnyUnits Then
'         sTxtHistory = "     Updated " & CStr(lNumRecs) & " Record(s)" & vbCrLf & sTxtHistory
'      Else
'         sTxtHistory = "     No Units" & vbCrLf & sTxtHistory
'      End If
'      txtHistory.Text = sTxtHistory
'
'   End If
'
'NextTable:
'   rsTables.MoveNext
'   DoEvents
'   On Error GoTo 0
' Loop
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'End If
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'
'   EnableControls True
End Sub


Private Sub Command1_Click()
'Dim lVar As Long
'Dim lVal As Long
'Dim dbVal As Double
'
'Dim arByte() As Byte
'Dim sGuid As String
'Dim lOfs As Long
'Dim sTable As String
'Dim sORATable As String
'Dim sCreateSQL As String
'Dim sSQL As String
'Dim DL As MSDASC.DataLinks
'Dim sColumnSQL As String
'Dim sBoolDefs() As String
'Dim rsTables As ADODB.Recordset
'Dim lNumRecs As Long
'Dim sTxtHistory As String
'Dim sCLOBDefs() As String
'Dim dtStart As Date, dtEnd As Date
'
'   EnableControls False
'
'   'Set DL = New MSDASC.DataLinks
'   'Set cnDest = DL.PromptNew
'
'   bDestOracle = optDataDestination(0).Value
'   bDestMSAccess = Not bDestOracle
'
'   Set cnSQL = New ADODB.Connection
'   cnSQL.Provider = "SQLOLEDB"
'   cnSQL.Properties("Prompt") = adPromptComplete
'
'   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
'   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
'   cnSQL.Open
'
'   Set cnDest = New ADODB.Connection
'   'cnORA.Provider = "ORAOLEDB.ORACLE"
'   'cnORA.Properties("Prompt") = adPromptAlways 'Complete
'   'cnORA.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;'"
'   'cnORA.ConnectionString = "DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;"
'   'cnORA.ConnectionString = "Provider=MSDAORA;Password=power;User ID=rweb_login;Data Source=rwebora;Persist Security Info=True"
'
'   'cnORA.ConnectionString = "Provider=ADsDSOObject;Password=power;User ID=rweb_login;Encrypt Password=False;Data Source=RWEBORA;Location=RWEBORA.pdsint;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648"
'   'cnORA.ConnectionString = "Provider=OraOLEDB.Oracle.1;Persist Security Info=False;User ID="";Data Source="";Extended Properties="""
'   If bDestOracle Then
'      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
'      cnDest.Open
'   End If
'
'   If bDestMSAccess Then
'      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
'      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
'      On Error Resume Next
'      cnDest.Open
'      If Err.Number <> 0 Then
'         If Err.Number = -2147217843 Then
'            On Error GoTo 0
'            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
'            cnDest.Open
'         Else
'            On Error GoTo 0
'            cnDest.Open
'         End If
'      End If
'   End If
'
'   On Error GoTo 0
'
'   sTable = "tblAdmin"
'   sTable = "tblSecurity_User"
'   sTable = "LU_sec_UserType"
'   sTable = "tblDataSource"
'   sTable = "LU_UserSet"
'   sTable = "Well_Table"
'   sTable = "tblSidetrack"
'
'   sTxtHistory = ""
'   txtHistory.Text = sTxtHistory
'
'dtStart = Now
' sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'Set rsTables = New ADODB.Recordset
'sSQL = "SELECT * FROM sysobjects "
'sSQL = sSQL & " WHERE type='U' "
''tbl_Unit_Conversions
''sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
''sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
''sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
''sSQL = sSQL & "   ) "
'
'
'sSQL = sSQL & " ORDER BY sysobjects.name "
'
'rsTables.Open sSQL, cnSQL
'
'If rsTables.State <> adStateClosed Then
' Do While Not rsTables.EOF
'
'
'   sTable = rsTables.Fields(0).Value
'   sORATable = rsTables.Fields(0).Value
'
'   If sTable = "Cuttings_Description_Header_Table" And bDestOracle Then
'      sORATable = "CuttingsDescriptionHeaderTable"
'   End If
'   If sTable = "Wireline_Pressure_Gradient_Table" And bDestOracle Then
'      sORATable = "WirelinePressureGradientTable"
'   End If
'
'   lblTable.Caption = sTable
'   lNumRecs = 0
'   lblNumRecs.Caption = CStr(lNumRecs)
'
'   DoEvents
'
'   Set rsSQL = New ADODB.Recordset
'   rsSQL.Open "SELECT * FROM " & sTable, cnSQL
'
'   On Error Resume Next
'   cnDest.Execute "DROP TABLE " & sORATable
'   If Err.Number <> 0 Then
'      'If Err.Number = -2147217900 Then
'      '   'MsgBox Err.Number & ": " & Err.Description
'      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
'      '   txtHistory.Text = sTxtHistory
'      '   GoTo NextTable
'      'Else
'      If Err.Number <> -2147217865 Then
'         MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
'      End If
'   End If
'   On Error GoTo 0
'   'cnORA.Execute "DELETE FROM " & sTable
'
'   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
'      GoTo NextTable
'   End If
'
'   If rsSQL.State <> adStateClosed Then
'
'      'Create Table
'      ReDim sBoolDefs(0)
'
'      If bDestOracle Then
'         sCreateSQL = "CREATE TABLE " & UCase(sORATable) & " ("
'      Else
'         sCreateSQL = "CREATE TABLE [" & sORATable & "] ("
'      End If
'
'      For lVar = 0 To (rsSQL.Fields.Count - 1)
'         If lVar > 0 Then
'            sCreateSQL = sCreateSQL & ","
'         End If
'
'         If sORATable = "Survey_Data_Table" And rsSQL.Fields(lVar).Name = "Comment" And bDestOracle Then
'            sCreateSQL = sCreateSQL & UCase("Comments")
'         Else
'            If bDestOracle Then
'               sCreateSQL = sCreateSQL & UCase(rsSQL.Fields(lVar).Name)
'            Else
'               sCreateSQL = sCreateSQL & " [" & rsSQL.Fields(lVar).Name & "] "
'            End If
'         End If
'
'         Select Case rsSQL.Fields(lVar).Type
'            Case adGUID       'uniqueidentifier (72)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " NUMBER(32) "
'               ElseIf bDestMSAccess Then
'                  sCreateSQL = sCreateSQL & " UNIQUEIDENTIFIER " '" Replication ID "
'               Else
'                  sCreateSQL = sCreateSQL & " UNIQUEIDENTIFIER "
'               End If
'
'            Case adVarWChar   'nvarchar (202)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " VARCHAR2(" & rsSQL.Fields(lVar).DefinedSize & ") "
'               Else
'                  If bDestMSAccess Then
'                     sCreateSQL = sCreateSQL & " VARCHAR("
'                     If rsSQL.Fields(lVar).DefinedSize > 255 Then
'                        sCreateSQL = sCreateSQL & "255"
'                     Else
'                        sCreateSQL = sCreateSQL & rsSQL.Fields(lVar).DefinedSize
'                     End If
'                     sCreateSQL = sCreateSQL & ") "
'                  Else
'                     sCreateSQL = sCreateSQL & " NVARCHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
'                  End If
'               End If
'
'            Case adDouble     'float (5)
'               sCreateSQL = sCreateSQL & " FLOAT "
'
'            Case adInteger    'integer (3)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " NUMBER(10) "
'               Else
'                  sCreateSQL = sCreateSQL & " INTEGER "
'               End If
'
'            Case adDBTimeStamp     'datetime (135)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " DATE "
'               Else
'                  sCreateSQL = sCreateSQL & " DATETIME "
'               End If
'
'            Case adLongVarWChar   'ntext (203)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " CLOB "
'               Else
'                  sCreateSQL = sCreateSQL & " NTEXT "
'               End If
'
'            Case adBoolean        'bit (11)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " NUMBER(1) "
'               Else
'                  sCreateSQL = sCreateSQL & " BIT "
'               End If
'
'               ReDim Preserve sBoolDefs(UBound(sBoolDefs) + 1)
'               If bDestOracle Then
'                  sBoolDefs(UBound(sBoolDefs)) = UCase(rsSQL.Fields(lVar).Name)
'               Else
'                  sBoolDefs(UBound(sBoolDefs)) = rsSQL.Fields(lVar).Name
'               End If
'
'            Case adWChar          'nchar (130)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " CHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
'               Else
'                  If bDestMSAccess Then
'                     sCreateSQL = sCreateSQL & " CHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
'                  Else
'                     sCreateSQL = sCreateSQL & " NCHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
'                  End If
'               End If
'
'            Case adCurrency       'money (6)
'               If bDestOracle Then
'                  sCreateSQL = sCreateSQL & " NUMBER(19,4) "
'               Else
'                  sCreateSQL = sCreateSQL & " MONEY "
'               End If
'
'            Case Else
'               If rsSQL.Fields(lVar).Type = adChar Then  'char 129
'                  sCreateSQL = sCreateSQL & " CHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
'               ElseIf rsSQL.Fields(lVar).Type = adBinary Then   'timestamp 128
'                  If bDestOracle Then
'                     sCreateSQL = sCreateSQL & " NUMBER "
'                  Else
'                     sCreateSQL = sCreateSQL & " TIMESTAMP "
'                  End If
'               ElseIf rsSQL.Fields(lVar).Type = adSmallInt Then   'smallint 2
'                  If bDestOracle Then
'                     sCreateSQL = sCreateSQL & " NUMBER(6) "
'                  Else
'                     sCreateSQL = sCreateSQL & " SMALLINT "
'                  End If
'               ElseIf rsSQL.Fields(lVar).Type = adUnsignedTinyInt Then    'tinyint 17
'                  If bDestOracle Then
'                     sCreateSQL = sCreateSQL & " NUMBER(6) "
'                     MsgBox "Unknown type " & rsSQL.Fields(lVar).Type
'                  Else
'                     sCreateSQL = sCreateSQL & " TINYINT "
'                  End If
'               ElseIf rsSQL.Fields(lVar).Type = adVarChar Then    'varchar 200
'                  sCreateSQL = sCreateSQL & " VARCHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
'               ElseIf rsSQL.Fields(lVar).Type = adLongVarBinary Then     'image 205
'                  If bDestOracle Then
'                     sCreateSQL = sCreateSQL & " BLOB "
'                  Else
'                     sCreateSQL = sCreateSQL & " IMAGE "
'                  End If
'               ElseIf rsSQL.Fields(lVar).Type = adSingle Then      'real 4
'                  If bDestOracle Then
'                     sCreateSQL = sCreateSQL & " FLOAT "
'                  Else
'                     sCreateSQL = sCreateSQL & " REAL "
'                  End If
'               Else
'                  MsgBox "Unknown type " & rsSQL.Fields(lVar).Type
'               End If
'         End Select
'
'         If (rsSQL.Fields(lVar).Attributes And adFldMayBeNull) Or (rsSQL.Fields(lVar).Attributes And adFldIsNullable) Then
'            sCreateSQL = sCreateSQL & " NULL " & vbCr
'         Else
'            sCreateSQL = sCreateSQL & " NOT NULL "
'
'            If rsSQL.Fields(lVar).Type = adBoolean Then
'               If Not bDestOracle Then
'                  sCreateSQL = sCreateSQL & " DEFAULT 0"
'               End If
'            End If
'
'            sCreateSQL = sCreateSQL & vbCr
'         End If
'      Next
'
'      sCreateSQL = sCreateSQL & ")"
'
'      On Error Resume Next
'      cnDest.Execute sCreateSQL
'      If Err.Number <> 0 Then
'         If Err.Number = -2147217900 Then
'            'MsgBox Err.Number & ": " & Err.Description
'            sTxtHistory = "Did not create TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         Else
'            sTxtHistory = "Did not create TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'            GoTo NextTable
'         End If
'      End If
'      On Error GoTo 0
'
'      sTxtHistory = "Created TABLE " & UCase(sORATable) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'
'      'sCreateSQL = "ALTER TABLE WELL_TABLE ADD CONSTRAINT DF_Well_Table_ArchiveFlag DEFAULT (0) FOR ARCHIVEFLAG"
'      For lVar = 1 To UBound(sBoolDefs)
'         If bDestOracle Then
'            sCreateSQL = "ALTER TABLE " & UCase(sORATable) & " MODIFY (" & sBoolDefs(lVar) & " DEFAULT 0)"
'            cnDest.Execute sCreateSQL
'            sTxtHistory = "     Created DEFAULT " & UCase(sBoolDefs(lVar)) & vbCrLf & sTxtHistory
'            txtHistory.Text = sTxtHistory
'         Else
'         '   sCreateSQL = "ALTER TABLE " & sORATable & " ADD CONSTRAINT " & Left$("DF_" & Trim$(sORATable) & "_" & Trim$(sBoolDefs(lVar)), 32) & " DEFAULT (0) FOR " & sBoolDefs(lVar)
'         '   cnDest.Execute sCreateSQL
'         End If
'
'      Next
'
'      Set rsDest = New ADODB.Recordset
'      'rsORA.Open "WELL_TABLE", cnORA, adOpenDynamic, adLockOptimistic, adCmdTable
'      sSQL = "SELECT * FROM " & sORATable
'      'sSQL = "SELECT DataSourceID,Geological_Summary FROM " & sTable
'      rsDest.Open sSQL, cnDest, adOpenDynamic, adLockOptimistic
'      'rsORA.Open sSQL, cnORA, adOpenForwardOnly ', adLockOptimistic
'
'      'Copy data
'      Do While Not rsSQL.EOF
'
'         lNumRecs = lNumRecs + 1
'         If (lNumRecs Mod 50) = 0 Then
'            lblNumRecs.Caption = CStr(lNumRecs)
'            DoEvents
'         End If
'         ReDim sCLOBDefs(0)
'
'         rsDest.AddNew
'
'         For lVar = 0 To (rsSQL.Fields.Count - 1)
'            If Not IsNull(rsSQL.Fields(lVar).Value) Or (rsSQL.Fields(lVar).Type = adLongVarWChar) Then
'               If rsSQL.Fields(lVar).Type = adGUID Then
'                  lVal = 0
'                  sGuid = rsSQL.Fields(lVar).Value
'
'                  If bDestOracle Then
'                     sGuid = RemoveFromStr(sGuid, "{")   'Remove "}"
'                     sGuid = RemoveFromStr(sGuid, "}")   'Remove "}"
'                     sGuid = RemoveFromStr(sGuid, "-")   'Remove "-"
'
'                     arByte = GUID2ByteArray(sGuid)
'                     CopyMemory lVal, arByte(0), 4
'                     'CopyMemory arByte(0), lVal, 4
'
'                     rsDest.Fields(rsSQL.Fields(lVar).Name).Value = lVal  'CLng(GUID2ByteArray("EB77739CB17D11D5A285000039DC3080"))
'                  Else
'                     rsDest.Fields(rsSQL.Fields(lVar).Name).Value = sGuid
'                  End If
'               Else
'                  If rsSQL.Fields(lVar).Type = adLongVarWChar Then
'                     'Stop
'                     ReDim Preserve sCLOBDefs(UBound(sCLOBDefs) + 1)
'                     sCLOBDefs(UBound(sCLOBDefs)) = rsDest.Fields(lVar).Name
'                     'rsORA.Fields(lVar).AppendChunk Null
'                     'rsORA(lVar).AppendChunk Null
'                     'rsORA.Fields(lVar).AppendChunk rsSQL.Fields(lVar).Value
'                     'rsORA.Fields(lVar).Value = ""
'                     'rsORA.Fields(lvar).GetChunk
'                  Else
'                  'If Not IsNull(rsSQL.Fields(lVar).Value) Then
'                     On Error Resume Next
'                     If rsSQL.Fields(lVar).Name = "Comment" And sORATable = "Survey_Data_Table" And bDestOracle Then
'                        rsDest.Fields("Comments").Value = rsSQL.Fields(lVar).Value
'                     ElseIf rsSQL.Fields(lVar).Name = "SeqNo" And sORATable = "BitRunData" Then
'                        If bDestOracle Then
'                           rsDest.Fields(rsSQL.Fields(lVar).Name).Value = 0
'                        Else
'                        End If
'                     Else
'                        rsDest.Fields(rsSQL.Fields(lVar).Name).Value = rsSQL.Fields(lVar).Value
'                     End If
'                     If Err.Number <> 0 Then
'                        'If rsSQL.Fields(lVar).Type <> adBinary Then
'                           MsgBox Err.Number & ": " & Err.Description
'                        'End If
'                     End If
'                     On Error GoTo 0
'                  End If
'               End If
'            End If
'         Next
'
'
'         rsDest.Update
'
'         For lVar = 1 To UBound(sCLOBDefs)
'            rsDest.Fields(sCLOBDefs(lVar)).AppendChunk Null
'            If sCLOBDefs(lVar) = "Comments" And sORATable = "Survey_Data_Table" Then
'               If Not IsNull(rsSQL.Fields("Comment").Value) Then
'                  rsDest.Fields(sCLOBDefs(lVar)).AppendChunk rsSQL.Fields("Comment").Value
'               End If
'            Else
'               If Not IsNull(rsSQL.Fields(sCLOBDefs(lVar)).Value) Then
'                  rsDest.Fields(sCLOBDefs(lVar)).AppendChunk rsSQL.Fields(sCLOBDefs(lVar)).Value
'               End If
'            End If
'            rsDest.Update
'         Next
'
'         ReDim sCLOBDefs(0)
'         'rsORA.CancelUpdate
''         rsORA.UpdateBatch
'
'         rsSQL.MoveNext
'      Loop
'
'      lblNumRecs.Caption = CStr(lNumRecs)
'      DoEvents
'
'      sTxtHistory = "     Added " & CStr(lNumRecs) & " Record(s)" & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'
'   End If
'
'NextTable:
'   rsTables.MoveNext
'   DoEvents
'   On Error GoTo 0
' Loop
'
' dtEnd = Now
'
' sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
' txtHistory.Text = sTxtHistory
'
'End If
'
'
'   'Shut down
'   '==========
'   If Not (rsTables Is Nothing) Then
'      If rsTables.State <> adStateClosed Then
'         rsTables.Close
'      End If
'      Set rsTables = Nothing
'   End If
'
'   If Not (cnSQL Is Nothing) Then
'      If cnSQL.State <> adStateClosed Then
'         cnSQL.Close
'      End If
'      Set cnSQL = Nothing
'   End If
'
'   If Not (cnDest Is Nothing) Then
'      If cnDest.State <> adStateClosed Then
'         cnDest.Close
'      End If
'      Set cnDest = Nothing
'   End If
'
'   If Not (rsSQL Is Nothing) Then
'      If rsSQL.State <> adStateClosed Then
'         rsSQL.Close
'      End If
'      Set rsSQL = Nothing
'   End If
'
'
'   EnableControls True
End Sub




Private Function ReplaceWithLookup(ByVal sTable As String, ByVal sFieldName As String, ByVal sFieldVal As Variant, ByRef sLookupVal As String) As Boolean
Dim bReplace As Boolean
Dim sSQL As String
Dim oRS As ADODB.Recordset
Dim sReturnFieldName As String
Dim sReturnFieldVal As String

   bReplace = False
   sLookupVal = ""
   
   Select Case UCase(sTable)
      Case UCase("Well_Table")
         Select Case sFieldName
            Case "StatusID"
               sReturnFieldName = "Status"
               sSQL = "SELECT Class_Name FROM LU_Well_Classification WHERE WellClassID = " & SqlChar(sFieldVal)
         
            Case "PurposeID"
               sReturnFieldName = "Purpose"
               sSQL = "SELECT Class_Name FROM LU_Well_Classification WHERE WellClassID = " & SqlChar(sFieldVal)
            
            Case "Country_ID"
               sReturnFieldName = "Country"
               sSQL = "SELECT Country FROM LU_Country WHERE Country_ID = " & SqlChar(sFieldVal)
               
            Case "WEAuto"
               sReturnFieldName = "PermanentDatum"
               sSQL = "SELECT ElevationType FROM LU_Well_Elevations WHERE WEAuto = " & SqlChar(sFieldVal)
               
            Case "Datum_ID"
               sReturnFieldName = "Geodetic_Datum"
               sSQL = "SELECT Geodetic_Datum FROM LU_Geodetic_Datum WHERE Datum_ID = " & sFieldVal

            Case "Ellipsoid_ID"
               sReturnFieldName = "Ellipsoid"
               sSQL = "SELECT Ellipsoid FROM LU_Geodetic_Ellipsoid WHERE Ellipsoid_ID = " & sFieldVal

            Case "ContractorTypeLinkID"
               sReturnFieldName = "ContractorName"
               sSQL = "SELECT LU_MasterContractors.ContractorName"
               sSQL = sSQL & " FROM LU_MasterContractors, LU_ContractorTypeLink"
               sSQL = sSQL & " WHERE LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID"
               sSQL = sSQL & " AND LU_ContractorTypeLink.ContractorTypeLinkID=" & SqlChar(sFieldVal)

            Case "Project_ID"
               sReturnFieldName = "ProjectName"
               sSQL = "SELECT Project_Name FROM Well_Projects WHERE Project_ID=" & SqlChar(sFieldVal)
            
            Case "Slot_ID"
               sReturnFieldName = "SlotName"
               sSQL = "SELECT Slot_Name FROM Platform_Slots WHERE Slot_ID=" & SqlChar(sFieldVal)
         End Select
      
      Case UCase("Platform_Slots")
         Select Case sFieldName
            Case "Ref_Geoid_ID"
               sReturnFieldName = "Geodetic_Datum"
               sSQL = "SELECT Geodetic_Datum FROM LU_Geodetic_Datum WHERE Datum_ID = " & sFieldVal

            Case "Ref_Speroid_ID"
               sReturnFieldName = "Ellipsoid"
               sSQL = "SELECT Ellipsoid FROM LU_Geodetic_Ellipsoid WHERE Ellipsoid_ID = " & sFieldVal
         End Select
      
      Case UCase("tblSideTrack")
         Select Case sFieldName
            Case "HoleTypeID"
               sReturnFieldName = "Class_Name"
               sSQL = "SELECT Class_Name FROM LU_Well_Classification WHERE WellClassID=" & SqlChar(sFieldVal)
               sSQL = sSQL & " AND Class_Type='H'"
         End Select
         
      Case UCase("Well_Casing_Table")
         Select Case sFieldName
            Case "Test_Type_Code"
               sReturnFieldName = "Test_Type"
               sSQL = "SELECT Test_Type FROM LU_IntegrityCodeTable WHERE Test_Type_Code=" & SqlChar(sFieldVal)
         End Select
         
      Case UCase("Wireline_Header_Table")
         If sFieldName = "ContractorTypeLinkID" Then
            sReturnFieldName = "ContractorName"
            'sSQL = "SELECT Ellipsoid FROM LU_Geodetic_Ellipsoid"
            'sSQL = sSQL & " WHERE Ellipsoid_ID = " & sFieldVal
            sSQL = "SELECT LU_MasterContractors.ContractorName"
            sSQL = sSQL & " FROM LU_MasterContractors, LU_ContractorTypeLink"
            sSQL = sSQL & " WHERE LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID"
            sSQL = sSQL & " AND LU_ContractorTypeLink.ContractorTypeLinkID=" & SqlChar(sFieldVal)
         End If
         
      Case UCase("People")
         Select Case sFieldName
            Case "PositionID"
               sReturnFieldName = "PositionType"
               sSQL = "SELECT PositionType FROM LU_Positions WHERE PositionID=" & SqlChar(sFieldVal)
            Case "ContractorID"
               sReturnFieldName = "ContractorName"
               sSQL = "SELECT ContractorName FROM LU_MasterContractors WHERE ContractorID=" & SqlChar(sFieldVal)
               'sSQL = "SELECT ContractorType FROM LU_ContractorTypes,LU_ContractorTypeLink"
               'sSQL = sSQL & " WHERE LU_ContractorTypes.ContractorTypeID=LU_ContractorTypeLink.ContractorTypeID"
               'sSQL = sSQL & " AND ContractorTypeLinkID=" & SqlChar(sFieldVal)
         End Select
      
      Case UCase("Well_Targets_Table")
         If sFieldName = "GeometryTypeCode" Then
            sReturnFieldName = "GeometryDescr"
            sSQL = "SELECT GeometryDescr FROM GeometryTypes WHERE GeometryTypeCode = " & SqlChar(sFieldVal)
         End If
      
      Case UCase("Well_Formation_Tops_Table")
         If sFieldName = "UserSetID" Then
            sReturnFieldName = "UserSetName"
            sSQL = "SELECT UserSetName FROM LU_UserSet WHERE UserSetID = " & SqlChar(sFieldVal)
         ElseIf sFieldName = "BasinID" Then
            sReturnFieldName = "Basin_Name"
            sSQL = "SELECT Basin_Name FROM LU_Basins WHERE BasinID = " & SqlChar(sFieldVal)
         ElseIf sFieldName = "FormationID" Then
            sReturnFieldName = "Formation_Name"
            sSQL = "SELECT Formation_Name FROM LU_Formations WHERE FormationID = " & SqlChar(sFieldVal)
         End If
      
      Case UCase("Core_Descriptions_Table"), UCase("Cuttings_Lithology_Table"), UCase("tblMCoreDescriptions"), UCase("SWC_Descriptions_Table")
         If sFieldName = "Lithology_Qualifier" Then 'LU_Litho_Dictionary,Litho_ID,Long_Desc
            sReturnFieldName = "Qualifier"
            sSQL = "SELECT Long_Desc FROM LU_Litho_Dictionary WHERE Litho_ID = " & SqlChar(sFieldVal)
         ElseIf sFieldName = "Lithology" Then
            sReturnFieldName = "Lithology"
            sSQL = "SELECT Long_Desc FROM LU_Litho_Dictionary WHERE Litho_ID = " & SqlChar(sFieldVal)
         End If
      Case UCase("Dir_Survey_Hdr"), UCase("Dir_Survey_Station")
         If sFieldName = "Service_Company_ID" Then
            sReturnFieldName = "ServiceCompany"
            sSQL = "SELECT ContractorName FROM LU_MasterContractors WHERE ContractorID=" & SqlChar(sFieldVal)
         ElseIf sFieldName = "Survey_Type_ID" Then
            sReturnFieldName = "SurveyType"
            sSQL = "SELECT Survey_Type_Desc FROM LU_Srvy_Types WHERE Survey_Type_ID=" & SqlChar(sFieldVal)
         End If
'LWD_HEADER
      Case UCase("LWD_HEADER")
         If sFieldName = "ServiceCo_ID" Then
            sReturnFieldName = "ServiceCompany"
            sSQL = "SELECT ContractorName FROM LU_MasterContractors WHERE ContractorID=" & SqlChar(sFieldVal)
         ElseIf sFieldName = "BitRun_ID" Then
            sReturnFieldName = "BitRunNo"
            sSQL = "SELECT BitRunNo FROM BitRunData WHERE BitRun_ID=" & SqlChar(sFieldVal)
         End If
      
      Case UCase("LWD_OPS")
         If sFieldName = "Class_ID" Then
            sReturnFieldName = "Class"
            sSQL = "SELECT Class_Name FROM LU_LWD_Class WHERE Class_ID=" & SqlChar(sFieldVal)
         ElseIf sFieldName = "SubClass_ID" Then
            sReturnFieldName = "SubClass"
            sSQL = "SELECT SubClass_Name FROM LU_LWD_SubClass WHERE SubClass_ID=" & SqlChar(sFieldVal)
         End If
         
      Case UCase("LWD_TELEMETRY")
         If sFieldName = "TelemetryType_ID" Then
            sReturnFieldName = "TelemetryType"
            sSQL = "SELECT TelemetryType_Desc FROM LU_LWD_TELEMETRYTYPES WHERE TelemetryType_ID=" & SqlChar(sFieldVal)
         End If
         
      Case UCase("LWD_TOOLS")
         If sFieldName = "LU_Tool_ID" Then
            sReturnFieldName = "ToolMnemonic"
            sSQL = "SELECT ToolMnemonic FROM LU_LWD_TOOL_MNEMONICS,LU_LWD_TOOL_SPECS"
            sSQL = sSQL & " WHERE ToolSpec_ID=" & SqlChar(sFieldVal)
            sSQL = sSQL & " AND LU_LWD_TOOL_MNEMONICS.ToolMnemonic_ID=LU_LWD_TOOL_SPECS.ToolMnemonic_ID"
         End If
      
      Case UCase("LWD_DATA_ACQUISITION") 'LWD_DATA_ACQUISITION
         If sFieldName = "Data_Quality" Then
            sReturnFieldName = "DataQuality"
            sSQL = "SELECT Data_Quality_Desc FROM LU_LWD_DATAQUALITY WHERE Data_Quality_Id=" & SqlChar(sFieldVal)
         End If
      
      Case UCase("Contractors_Table"), UCase("Core_Header_Table"), UCase("tblMcores"), UCase("SWC_Shot_Table")
         
         Select Case sFieldName
            Case "FTAuto"
               sReturnFieldName = "Formation_Name"
               'sSQL = "SELECT Formation_Name FROM LU_Formations WHERE FormationID = " & SqlChar(sFieldVal)
               sSQL = "SELECT Formation_Name FROM Well_Formation_Tops_Table,LU_Formations"
               sSQL = sSQL & " WHERE FTAuto=" & SqlChar(sFieldVal)
               sSQL = sSQL & " AND LU_Formations.FormationID=Well_Formation_Tops_Table.FormationID"
            
            Case "ContractorTypeLinkID"
               'sReturnFieldName = "ContractorType"
               'sSQL = "SELECT ContractorName FROM LU_MasterContractors WHERE ContractorID=" & SqlChar(sFieldVal)
               'sSQL = "SELECT ContractorType FROM LU_ContractorTypes,LU_ContractorTypeLink"
               'sSQL = sSQL & " WHERE LU_ContractorTypes.ContractorTypeID=LU_ContractorTypeLink.ContractorTypeID"
               'sSQL = sSQL & " AND ContractorTypeLinkID=" & SqlChar(sFieldVal)
               sSQL = "SELECT ContractorName,ContractorType FROM LU_ContractorTypes,LU_ContractorTypeLink,LU_MasterContractors"
               sSQL = sSQL & " WHERE LU_ContractorTypes.ContractorTypeID=LU_ContractorTypeLink.ContractorTypeID"
               sSQL = sSQL & " AND LU_MasterContractors.ContractorID=LU_ContractorTypeLink.ContractorID"
               sSQL = sSQL & " AND ContractorTypeLinkID=" & SqlChar(sFieldVal)
               
            Set oRS = New ADODB.Recordset
            
            RWEB_Open
            oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oRS.ActiveConnection = Nothing
            RWEB_Close
            If oRS.State <> adStateClosed Then
               If Not oRS.EOF Then
                  If Not IsNull(oRS.Fields("ContractorName").Value) And (Not IsNull(oRS.Fields("ContractorType").Value)) Then
               
                     sLookupVal = "Contractor" & "=" & FormatXML(oRS.Fields(0).Value)
                     sLookupVal = sLookupVal & " ServiceType" & "=" & FormatXML(oRS.Fields(1).Value)
                     bReplace = True
               
                  End If
               End If
            End If
            
            sSQL = ""
               
         End Select
      
      Case UCase("Wireline_Ops_Table")
         If sFieldName = "WEAuto" Then
            sSQL = "SELECT Log_Description,Event_Description "
            sSQL = sSQL & " FROM Wireline_Event_Codes,Wireline_Log_Codes"
            sSQL = sSQL & " WHERE Wireline_Event_Codes.WEAuto=" & SqlChar(sFieldVal)
            sSQL = sSQL & " AND Wireline_Event_Codes.LCAuto=Wireline_Log_Codes.LCAuto"
            
            Set oRS = New ADODB.Recordset
            
            RWEB_Open
            oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oRS.ActiveConnection = Nothing
            RWEB_Close
            If oRS.State <> adStateClosed Then
               If Not oRS.EOF Then
                  If Not IsNull(oRS.Fields("Log_Description").Value) And (Not IsNull(oRS.Fields("Event_Description").Value)) Then
                     'sReturnFieldVal = oRS.Fields(0).Value
                     sLookupVal = "Log_Desc" & "=" & FormatXML(oRS.Fields(0).Value)
                     sLookupVal = sLookupVal & " Event_Desc" & "=" & FormatXML(oRS.Fields(1).Value)
                     bReplace = True
'                     If oRS.Fields(1).Value = "Log Main Pass" Then
'                     Stop
'                     End If
                  End If
               End If
            End If
            
            sSQL = ""
         End If
         
   End Select
   
   If sSQL <> "" Then
      Set oRS = New ADODB.Recordset
      
      RWEB_Open
      oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set oRS.ActiveConnection = Nothing
      RWEB_Close
      If oRS.State <> adStateClosed Then
         If Not oRS.EOF Then
            If Not IsNull(oRS.Fields(0).Value) Then
               sReturnFieldVal = oRS.Fields(0).Value
               sLookupVal = sReturnFieldName & "=" & FormatXML(sReturnFieldVal)
               bReplace = True
            End If
         End If
      End If
   End If
   
exit_function:
   ReleaseObject oRS
   RWEB_Close
   
   ReplaceWithLookup = bReplace
   Exit Function
   
End Function


Private Function NeedsUOM(ByVal sTbl As String, ByVal sFld As String) As Boolean
Dim sSQL As String
Dim oRS As ADODB.Recordset

   On Error GoTo err_handler
   
If sTbl = "Well_Targets_Table" Then
   If sFld <> "Lat_Sec" And sFld <> "Long_Sec" Then
      GoTo exit_function
   End If
ElseIf sTbl = "Morning_Report_Table" Then
   If sFld = "LastSurveyIncLination" Or sFld = "LastSurveyAzimuth" Or sFld = "HGS_pc_or_ppb" Then
      GoTo exit_function
   End If
End If
   
   Set oRS = New ADODB.Recordset
   
   sSQL = "SELECT HasNoUnits, InternalUnits_ID"
   sSQL = sSQL & " FROM tbl_Unit_Conversions "
   sSQL = sSQL & " WHERE TableName = " & SqlChar(sTbl)
   sSQL = sSQL & " AND FieldName = " & SqlChar(sFld)
   
   RWEB_Open
   oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   If oRS.State <> adStateClosed Then
      If Not oRS.EOF Then
         If Not IsNull(oRS.Fields("HasNoUnits").Value) Then
            If Not IsNull(oRS.Fields("InternalUnits_ID").Value) Then
               If oRS.Fields("HasNoUnits").Value = 0 Then
                  NeedsUOM = True
               End If
            End If
         End If
      End If
   End If
   
exit_function:
   ReleaseObject oRS
   RWEB_Close
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".NeedsUOM()"
   Resume exit_function
End Function


Private Sub cmdExport_Click()
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim sNewWellID As String
'Dim sNewHoleID As String

'Dim rsWrite As ADODB.Recordset
Dim lFieldNo As Long
Dim nlFields As Long
Dim sThisProjectID As String
Dim dNewElevation As Double
Dim dNewElevationSI As Double
Dim oControl As Control

Dim lVar As Long
Dim sTable As String
Dim sField As String, sFieldName As String
Dim lNumRecs As Long
Dim sTxtHistory As String
Dim sLookupVal As String
Dim sPlatformID As String
Dim sProjectID As String
Dim bNeedPlatform As Boolean
Dim sExportFileName As String

   On Error GoTo err_handler


'   bPerformingCopy = True

   
   dlgFile.DefaultExt = "xml"
   'dlgFile.FileName = App.Path & "\*.xml"
   'dlgFile.FileTitle = App.Path & "\*.xml"
   dlgFile.DialogTitle = "Save Export File As"
   dlgFile.InitDir = App.Path
   
   On Error Resume Next
   dlgFile.ShowSave
   If Err.Number <> 0 Then
      GoTo exit_sub
   End If
   sExportFileName = dlgFile.FileName
   
   On Error GoTo 0

   Screen.MousePointer = vbHourglass



WellID = colWellSeq(cboWell.ListIndex + 1)

   nExportedDataRows = 0
   
'y   Set cu = New PDSIUOM.uom
'y   cu.Load cnRweb.ConnectionString, Cur_DisplayUnit
   
   Set colDescribedTable = New Collection
   
   'OKButton.Enabled = False
'   For Each oControl In Me.Controls
'      oControl.Enabled = False
'   Next
   
   EnableControls Me, False
   
'   CancelButton.Enabled = True
'   CancelButton.MousePointer = vbArrow
   
'   sThisProjectID = dbProjects.Columns(0).Value
   
'   Set colCopyID = New CCopyIDs
'   Set colCopySidetrackIDs = New CCopyIDs
'   Set colDescribedTable = New Collection
   
   Set oFS = New Scripting.FileSystemObject
   'Set oTS = oFS.CreateTextFile(App.Path & "\RWEB_XML.xml", True)
   Set oTS = oFS.CreateTextFile(sExportFileName, True)
   
   oTS.WriteLine "<?xml version=" & Chr$(34) & "1.0" & Chr$(34) & "?>"
   oTS.WriteLine "<ROOT>"
   
'   ExportUOM
   
   RWEB_Open

'   cnRweb.BeginTrans
   
   
   lblProcess.Enabled = True
   lblProcess.Visible = True
   
   
'==============================
'  LOOKUPS
'==============================
   
   If chkExportLookups.Value = vbChecked Then
      ExportTable "tblDataSource"
      
      ExportTable "LU_MasterContractors"
      ExportTable "LU_ContractorTypes"
      ExportTable "LU_ContractorTypeLink"
      
      ExportTable "Gas_Types"
      ExportTable "GeometryTypes"
      ExportTable "Logos"
      'ExportTable "tblAdmin"
      ExportTable "LU_Country"
      ExportTable "LU_Basins"
      ExportTable "LU_Cat_Primary"
      ExportTable "LU_Cat_Main"
      ExportTable "LU_Cat_Minor"
      ExportTable "LU_Discuss"
      ExportTable "LU_Doc_Cat_Primary"
      ExportTable "LU_Doc_Cat_Main"
      ExportTable "LU_Doc_Cat_Minor"
      ExportTable "LU_Formations"
      ExportTable "LU_Geodetic_Ellipsoid"
      ExportTable "LU_Geodetic_Datum"
      ExportTable "LU_IntegrityCodeTable"
      ExportTable "LU_LithoType"
      ExportTable "LU_Litho_Dictionary"
      ExportTable "LU_UserSet"
      
      ExportTable "LU_LWD_CLASS"
      ExportTable "LU_LWD_DATAQUALITY"
      ExportTable "LU_LWD_SUBCLASS"
      ExportTable "LU_LWD_TELEMETRYTYPES"
      ExportTable "LU_LWD_TOOL_MEASTYPES"
      ExportTable "LU_LWD_TOOL_MNEMONICS"
      ExportTable "LU_LWD_TOOL_SPECS"        'After MeasType,Mnemonic,  ServiceCo (LU_MasterContractors)
      
      ExportTable "LU_Positions"
      ExportTable "LU_Reports"
      
      ExportTable "LU_Srvy_Types"
      ExportTable "LU_Well_Classification"
      ExportTable "LU_Well_Elevations"
      
      ExportTable "tblWLSTCodes"
      ExportTable "Wireline_Log_Codes"
      ExportTable "Wireline_Event_Codes"
      ExportTable "ShortCut_Table"
   End If


   If chkExportWell.Value = vbChecked Then
      
      '==============================
      '  PLATFORMS
      '==============================
   
      'Do I need platform?
      bNeedPlatform = False
      
      sSQL = "SELECT Slot_ID, Project_ID FROM Well_Table WHERE Seq = " & SqlChar(WellID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.State <> adStateClosed Then
         If Not rs.EOF Then
            If Not IsNull(rs.Fields(0).Value) Then
               bNeedPlatform = True
            End If
            If Not IsNull(rs.Fields(1).Value) Then
               sProjectID = rs.Fields(1).Value
            End If
         End If
      End If
      
   
   
      If bNeedPlatform Then
         lblProcess.Caption = "Exporting [PLATFORM]"
         DoEvents
         sSQL = "SELECT * FROM Platforms"
         Set rs = New ADODB.Recordset
         rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set rs.ActiveConnection = Nothing
         RWEB_Close
         
         If rs.State <> adStateClosed Then
            
            sTable = "Platforms"
            
            oTS.WriteLine "<" & sTable & ">"
            
            Do While Not rs.EOF
            'If Not rs.EOF Then
               
               sPlatformID = rs.Fields(0).Value
               
               'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
               oTS.Write "<ROW "
               
               For lVar = 0 To rs.Fields.Count - 1
               
                  If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                     sFieldName = rs.Fields(lVar).Name
                     If sFieldName <> "rowguid" Then
                        If Not IsNull(rs.Fields(lVar).Value) Then
                           sField = rs.Fields(lVar).Value
                           If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                              oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                           ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                              oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                           Else
                              
                              'Not replacing lookup of converting UOM
                              oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                              
      '                        If NeedsUOM(sTable, sFieldName) Then
      '                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
      '                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
      '                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
      '                        Else
      '                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
      '                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
      '                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
      '                              Else
      '                                 oTS.Write " " & sLookupVal
      '                              End If
      '                           End If
      '                        End If
                           End If
                        End If
                     End If
                  End If
               Next
            
               'oTS.Write ">"
               'oTS.WriteLine ""
               oTS.WriteLine ">"

               lNumRecs = lNumRecs + 1
               'lblNumRecs.Caption = CStr(lNumRecs)

               nExportedDataRows = nExportedDataRows + 1
               'lblNumRecs.Caption = CStr(lNumRecs)

               DoEvents

      ''''''   If Not bCancelCopy Then
               CopyRelatedTables "Platforms", sPlatformID, True
      ''''''   End If
      ''''''   If Not bCancelCopy Then
      ''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, False
      ''''''   End If
      ''''''
      ''''''   If bCancelCopy Then
      ''''''      GoTo cancel_process
      ''''''   End If
            
                'oTS.WriteLine "</" & sTable & "_ROW>"
                oTS.WriteLine "</ROW>"
               
               rs.MoveNext
      
            'End If
            Loop
            
            oTS.WriteLine "</" & sTable & ">"
         End If
         
      End If   'Do I need platform?
   
   
      '==============================
      '  WELL_PROJECT
      '==============================
      
      lblProcess.Caption = "Exporting [WELL_PROJECT]"
      DoEvents
      sSQL = "SELECT * FROM Well_Projects WHERE Project_ID=" & SqlChar(sProjectID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      If rs.State <> adStateClosed Then
         
         sTable = "Well_Projects"
         
         oTS.WriteLine "<" & sTable & ">"
         
         Do While Not rs.EOF
         'If Not rs.EOF Then
            
            sProjectID = rs.Fields(0).Value
            
            'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
            oTS.Write "<ROW "  '"<ROW "
            
            For lVar = 0 To rs.Fields.Count - 1
            
               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                  sFieldName = rs.Fields(lVar).Name
                  If sFieldName <> "rowguid" Then
                     If Not IsNull(rs.Fields(lVar).Value) Then
                        sField = rs.Fields(lVar).Value
                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                        Else
                           
                           'Not replacing lookup of converting UOM
                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                           
   '                        If NeedsUOM(sTable, sFieldName) Then
   '                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
   '                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
   '                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
   '                        Else
   '                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
   '                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
   '                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
   '                              Else
   '                                 oTS.Write " " & sLookupVal
   '                              End If
   '                           End If
   '                        End If
                        End If
                     End If
                  End If
               End If
            Next
         
            'oTS.Write ">"
            'oTS.WriteLine ""
            oTS.WriteLine ">"
         
            nExportedDataRows = nExportedDataRows + 1
         
            lNumRecs = lNumRecs + 1
            'lblNumRecs.Caption = CStr(lNumRecs)
            
            DoEvents
         
         
   ''''''   If Not bCancelCopy Then
   '         CopyRelatedTables "Platforms", sPlatformID, True
   ''''''   End If
   ''''''   If Not bCancelCopy Then
   ''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, False
   ''''''   End If
   ''''''
   ''''''   If bCancelCopy Then
   ''''''      GoTo cancel_process
   ''''''   End If
         
             'oTS.WriteLine "</" & sTable & "_ROW>"
             oTS.WriteLine "</ROW>"
            
            rs.MoveNext
   
         'End If
         Loop
         
         oTS.WriteLine "</" & sTable & ">"
      End If
   
   
   
      '==============================
      '  WELL_TABLE
      '==============================
   
      lblProcess.Caption = "Exporting [Well_Table]"
      DoEvents
      
   '   dNewElevation = CDbl(Val(txtElevation.Text))
   '   dNewElevationSI = cu.storeY("Well_Table", "Rig_RT_above_Datum", dNewElevation)
   '   dElevationDiff = dNewElevationSI - dOrigElevationSI
      
      
      sSQL = "SELECT * FROM Well_Table WHERE Seq = " & SqlChar(WellID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
   '   If chkRenameOrigWell.Value = vbChecked Then
   '      cnRweb.Execute "UPDATE Well_Table SET Well=" & SqlChar(txtWellRename.Text) & " WHERE Seq = " & SqlChar(WellID)
   '   End If
   '
   '   sNewWellID = CreateGUID
   '   colCopyID.Add WellID, sNewWellID
      
   'Debug.Print
   'Debug.Print "Well_Table" & ", ";
      
      If rs.State <> adStateClosed Then
         
         sTable = "Well_Table"
         
         oTS.WriteLine "<" & sTable & ">"
         
         'Do While Not rs.EOF
         If Not rs.EOF Then
            
            'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
            oTS.Write "<ROW "  '"<ROW "
            
            For lVar = 0 To rs.Fields.Count - 1
            
               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                  sFieldName = rs.Fields(lVar).Name
                  If sFieldName <> "rowguid" Then
                     If Not IsNull(rs.Fields(lVar).Value) Then
                        sField = rs.Fields(lVar).Value
                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                        Else
                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                                    
                           'Dont bother with Lookup replacement or UOM conversion
                           
   '                        If NeedsUOM(sTable, sFieldName) Then
   '                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
   '                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
   '                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
   '                        Else
   '                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
   '                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
   '                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
   '                              Else
   '                                 oTS.Write " " & sLookupVal
   '                              End If
   '                           End If
   '                        End If
                        End If
                     End If
                  End If
               End If
            Next
         
            'oTS.Write ">"
            'oTS.WriteLine ""
            oTS.WriteLine ">"
         
            nExportedDataRows = nExportedDataRows + 1
         
            lNumRecs = lNumRecs + 1
            'lblNumRecs.Caption = CStr(lNumRecs)
            
            DoEvents
         
         
   ''''''   If Not bCancelCopy Then
            CopyRelatedTables "Well_Table", WellID, True
   ''''''   End If
   ''''''   If Not bCancelCopy Then
            CopyRelatedTables "Well_Table", WellID, False
   ''''''   End If
   ''''''
   ''''''   If bCancelCopy Then
   ''''''      GoTo cancel_process
   ''''''   End If
         
            'oTS.WriteLine "</" & sTable & "_ROW>"
            oTS.WriteLine "</ROW>"
            
            rs.MoveNext
   
         End If
         'Loop
         
         oTS.WriteLine "</" & sTable & ">"
      End If
   
   End If
   
   
   If chkExportGasData.Value = vbChecked Then
      ExportMLData True
   End If
   
   If chkExportDrillingData.Value = vbChecked Then
      ExportMLData False
   End If
   
      'sTxtHistory = "Exported TABLE " & UCase(sORATable) & " - " & lNumRecs & " Record(s)" & vbCrLf & sTxtHistory
      'sTxtHistory = "Exported TABLE " & UCase(sTable) & " - " & lNumRecs & " Record(s)" & vbCrLf & sTxtHistory
      sTxtHistory = "Exported " & nExportedDataRows & " Record(s)" & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
   
'   Set rsWrite = New ADODB.Recordset
'   rsWrite.Open "SELECT * FROM Well_Table WHERE Seq=" & SqlChar(sNewWellID), cnRweb, adOpenForwardOnly, adLockOptimistic, adCmdText
'   nlFields = rs.Fields.Count
'   rsWrite.AddNew
'   For lFieldNo = 0 To nlFields - 1

'If rs.Fields(lFieldNo).Type = adDouble Then
'   Debug.Print rs.Fields(lFieldNo).Name & ", ";
'End If

'      If rs.Fields(lFieldNo).Name = "Rig_RT_above_Datum" Then
'         rsWrite.Fields(lFieldNo).Value = dNewElevationSI
'      Else
'         If Not IsNull(rs.Fields(lFieldNo).Value) Then
'            If rs.Fields(lFieldNo).Name = "rowguid" Then
'               'Ignore rowguid
'            ElseIf rs.Fields(lFieldNo).Name = "Seq" Then
'               rsWrite.Fields(lFieldNo).Value = sNewWellID
'            ElseIf rs.Fields(lFieldNo).Name = "Well" Then
'               rsWrite.Fields(lFieldNo).Value = txtWell.Text   'Well
'            ElseIf rs.Fields(lFieldNo).Name = "Project_ID" Then
'               rsWrite.Fields(lFieldNo).Value = sThisProjectID 'Project_ID
'            Else
'               If dElevationDiff = 0 Then
'                  rsWrite.Fields(lFieldNo).Value = rs.Fields(lFieldNo).Value
'               Else
'                  If CheckUpdateByElevationDiff("WELL_TABLE", rs.Fields(lFieldNo).Name) = True Then
'                     If rs.Fields(lFieldNo).Value <> 0 Then
'                        rsWrite.Fields(lFieldNo).Value = rs.Fields(lFieldNo).Value + dElevationDiff
'                     Else
'                        rsWrite.Fields(lFieldNo).Value = rs.Fields(lFieldNo).Value
'                     End If
'                  Else
'                     'If CheckUpdateComment("WELL_TABLE", rs.Fields(lFieldNo).Name) = True Then
'                     '   rsWrite.Fields(lFieldNo).Value = txtUpdateComments.Text & vbCrLf & rs.Fields(lFieldNo).Value
'                     'Else
'                        rsWrite.Fields(lFieldNo).Value = rs.Fields(lFieldNo).Value
'                     'End If
'                  End If
'               End If
'            End If
'         Else
'            'If CheckUpdateComment("WELL_TABLE", rs.Fields(lFieldNo).Name) = True Then
'            '   rsWrite.Fields(lFieldNo).Value = txtUpdateComments.Text
'            'End If
'         End If
'      End If
'   Next
'   rsWrite.Update
   
   'Loop through child tables
''''''   If Not bCancelCopy Then
''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, True
''''''   End If
''''''   If Not bCancelCopy Then
''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, False
''''''   End If
''''''
''''''   If bCancelCopy Then
''''''      GoTo cancel_process
''''''   End If
'GoTo exit_sub
   
'   sSQL = "SELECT * FROM tblSidetrack WHERE HoleID = " & SqlChar(WellID)
'   Set rs = New ADODB.Recordset
'   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'
'   sNewHoleID = CreateGUID
'   Set rsWrite = New ADODB.Recordset
'   rsWrite.Open "SELECT * FROM tblSidetrack WHERE HoleID=" & SqlChar(sNewHoleID), cnRweb, adOpenForwardOnly, adLockOptimistic, adCmdText
'   nlFields = rs.Fields.Count
'   rsWrite.AddNew
'
'   For lFieldNo = 0 To nlFields - 1
'      If rs.Fields(lFieldNo).Name <> "rowguid" Then
'         If Not IsNull(rs.Fields(lFieldNo).Value) Then
'
'            If rs.Fields(lFieldNo).Name = "HoleID" Then
'               rsWrite.Fields(lFieldNo).Value = sNewHoleID
'            ElseIf rs.Fields(lFieldNo).Name = "WellID" Then
'               rsWrite.Fields(lFieldNo).Value = sNewWellID
'            Else
'               rsWrite.Fields(lFieldNo).Value = rs.Fields(lFieldNo).Value
'            End If
'
'         End If
'      End If
'   Next
'   rsWrite.Update
      
      oTS.WriteLine "<EXPORT_COUNT RowCount=" & FormatXML(nExportedDataRows) & "/>"
      'oTS.WriteLine "</EXPORT_COUNT>"
      oTS.WriteLine "</ROOT>"
      oTS.Close
      
   'cnRweb.RollbackTrans
   lblProcess.Caption = "Well copy process complete"
   MsgBox "Well Exported"
   
   DoEvents

exit_sub:
   ReleaseObject oTS
   ReleaseObject oFS
   ReleaseObject rs
   
   RWEB_Close
   EnableControls Me, True
   Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdExport_Click()"
   Resume exit_sub
Resume
End Sub


Private Sub cmdImport_Click()
Dim oDOM As MSXML2.DOMDocument
Dim oNode As IXMLDOMNode
Dim lVar As Long
Dim oTables As IXMLDOMNode
Dim oTable As IXMLDOMNode
Dim sSQL As String
Dim sColumnList As String
Dim sColumnValList As String
Dim lRows As Long
Dim lCols As Long
Dim sTxtHistory As String
Dim sImportFileName As String

   Screen.MousePointer = vbHourglass

   On Error Resume Next
   dlgFile.DefaultExt = "xml"
   'dlgFile.FileName = App.Path & "\*.xml"
   'dlgFile.FileTitle = App.Path & "\*.xml"
   dlgFile.DialogTitle = "Select Import File to Load"
   dlgFile.InitDir = App.Path
   
   On Error Resume Next
   dlgFile.ShowOpen
   If Err.Number <> 0 Then
      GoTo exit_sub
   End If
   sImportFileName = dlgFile.FileName

   Screen.MousePointer = vbHourglass

   sTxtHistory = ""
   txtHistory.Text = ""
   
   Set cnImp = New ADODB.Connection
   cnImp.Provider = "SQLOLEDB"
   cnImp.Properties("Prompt") = adPromptComplete
   'cnImp.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnImp.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & txtImportDB.Text & ";Data Source=(local);Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnImp.Open
   
   Set oDOM = New MSXML2.DOMDocument

   oDOM.async = False
   oDOM.resolveExternals = False
   'oDOM.Load App.Path & "\RWEB_XML.xml"
   oDOM.Load sImportFileName
   
   Set oNode = oDOM.documentElement.firstChild
   Set oNode = oDOM.documentElement.lastChild
   If oNode.nodeName = "EXPORT_COUNT" Then
      On Error Resume Next
      nExportedDataRows = Val(oNode.Attributes(0).nodeValue)
      On Error GoTo 0
   End If
   
   ProgressBar1.Min = 0
   ProgressBar1.Value = 0
   ProgressBar1.Max = 100
   nCurrentImport = 0
   Set oTables = oDOM.childNodes(oDOM.childNodes.length - 1) 'should be at root
   For lVar = 0 To oTables.childNodes.length - 1
      
      Set oTable = oTables.childNodes(lVar)
      
      If oTable.nodeName <> "EXPORT_COUNT" Then
         ImportNode oTable
      End If

'      sSQL = "SET IDENTITY_INSERT " & oTable.nodeName & " ON"
'      On Error Resume Next
'      cnImp.Execute sSQL
'      On Error GoTo 0
'
'
'      For lRows = 0 To oTable.childNodes.length - 1
'         'oTable.childNodes(lrow).nodeName
'         sColumnList = ""
'         sColumnValList = ""
'
'         For lCols = 0 To oTable.childNodes(lRows).Attributes.length - 1
'            If lCols <> 0 Then
'               sColumnList = sColumnList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeName
'            Else
'               sColumnList = oTable.childNodes(lRows).Attributes(lCols).nodeName
'            End If
'
'            If lCols <> 0 Then
'               'sColumnValList = sColumnValList & "," & SQLChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
'               If oTable.childNodes(lRows).Attributes(lCols).nodeValue = "True" Then
'                  sColumnValList = sColumnValList & "," & SqlChar("1")
'               ElseIf oTable.childNodes(lRows).Attributes(lCols).nodeValue = "False" Then
'                  sColumnValList = sColumnValList & "," & SqlChar("0")
'               Else
'                  If (oTable.nodeName = "Morning_Report_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "Daily_Cost") Then
'                    sColumnValList = sColumnValList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  ElseIf (oTable.nodeName = "Well_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "AFE_Amount") Then
'                    sColumnValList = sColumnValList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  Else
'                    sColumnValList = sColumnValList & "," & SqlChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
'                  End If
'               End If
'            Else
'
'               If oTable.childNodes(lRows).Attributes(lCols).nodeValue = "True" Then
'                  sColumnValList = SqlChar("1")
'               ElseIf oTable.childNodes(lRows).Attributes(lCols).nodeValue = "False" Then
'                  sColumnValList = SqlChar("0")
'               Else
'                  If (oTable.nodeName = "Morning_Report_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "Daily_Cost") Then
'                    sColumnValList = oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  ElseIf (oTable.nodeName = "Well_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "AFE_Amount") Then
'                    sColumnValList = oTable.childNodes(lRows).Attributes(lCols).nodeValue
'                  Else
'                    sColumnValList = SqlChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
'                  End If
'               End If
'            End If
'         Next lCols
'
'         sSQL = "INSERT INTO " & oTable.nodeName
'         sSQL = sSQL & " (" & sColumnList & ") "
'         sSQL = sSQL & " VALUES( " & sColumnValList & ")"
'         cnImp.Execute sSQL
         
'         sSQL = "DELETE Well_Table WHERE Seq='{D95B45B1-CA59-46A3-AD94-95557712822D}'"
'         cnImp.Execute sSQL
'      Next lRows
'
'      sSQL = "SET IDENTITY_INSERT " & oTable.nodeName & " OFF"
'      On Error Resume Next
'      cnImp.Execute sSQL
'      On Error GoTo 0
'
'
'      sTxtHistory = "Imported TABLE " & UCase(oTable.nodeName) & vbCrLf & sTxtHistory
'      txtHistory.Text = sTxtHistory
'      DoEvents
   
   Next
   
   ProgressBar1.Value = ProgressBar1.Max

   'Set oNode = oNode.firstChild
   'oDOM.nodeName
   
exit_sub:
Screen.MousePointer = vbDefault
   Exit Sub
End Sub


Private Sub Form_Load()
Dim oRS As ADODB.Recordset
Dim sSQL As String

'   sSQLConServer = "TOSHIBA"
'   sSQLConDB = "RWEB5"
'
'   txtSrcServer.Text = sSQLConServer
'   txtSrcDatabase.Text = sSQLConDB
   lblProcess.Caption = ""
   
   cboWell.Clear
   Set colWellSeq = New Collection
   
   lblDBServer.Caption = cnRweb.Properties("Data Source")
   lblDBName.Caption = cnRweb.Properties("Initial Catalog")
   txtImportDB.Text = lblDBName.Caption

   RWEB_Open
   sSQL = "SELECT Seq,Well FROM Well_Table ORDER BY WELL" 'WHERE Seq=" & SqlChar(WellID)
   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If oRS.State <> adStateClosed Then
'      If Not oRS.EOF Then
'         lblWell.Caption = oRS.Fields("Well").Value
'      End If
      Do While Not oRS.EOF
         cboWell.AddItem oRS.Fields("Well").Value
         'cboWell.ItemData(cboWell.NewIndex) = 1
         colWellSeq.Add oRS.Fields("Seq").Value
         If oRS.Fields("Seq").Value = WellID Then
            cboWell.ListIndex = cboWell.NewIndex
         End If
         oRS.MoveNext
      Loop
   End If
   
   If cboWell.ListIndex = -1 And cboWell.ListCount <> 0 Then
      cboWell.ListIndex = 0
   End If
   
exit_sub:
   ReleaseObject oRS
   RWEB_Close
End Sub


Private Sub txtSrcDatabase_Change()
'   sSQLConDB = txtSrcDatabase.Text
End Sub


Private Sub txtSrcServer_Change()
'   sSQLConServer = txtSrcServer.Text
End Sub






Private Sub ExportUOM()
Dim oRS As ADODB.Recordset
Dim sSQL As String
Dim sTable As String
Dim sFieldName As String
Dim sUnitLabel As String


   oTS.WriteLine "<Units>"

   sSQL = "SELECT TableName,FieldName,Unit_Name,HasNoUnits"
   sSQL = sSQL & " FROM tbl_Unit_Conversions, LU_Units"
   
   Select Case Cur_DisplayUnit
      Case "MetricUnits_Id"
         sSQL = sSQL & " WHERE MetricUnits_Id=LU_Units.LU_Id "
         
      Case "ImperialUnits_Id"
         sSQL = sSQL & " WHERE ImperialUnits_Id=LU_Units.LU_Id "
      
      Case "API_Units_Id"
         sSQL = sSQL & " WHERE API_Units_Id=LU_Units.LU_Id "
         
      Case "CustomUnits_Id"
         sSQL = sSQL & " WHERE CustomUnits_Id=LU_Units.LU_Id "
   
      Case Else
         sSQL = sSQL & " WHERE MetricUnits_Id=LU_Units.LU_Id "
   End Select
   
   sSQL = sSQL & " AND tbl_Unit_Conversions.Unit_Cat_Id = LU_Units.Unit_Cat_ID"
   sSQL = sSQL & " ORDER BY TableName,FieldName"

   On Error GoTo err_handler

   Set oRS = New ADODB.Recordset
   oRS.CursorLocation = adUseClient
   RWEB_Open
   oRS.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close
   
   If oRS.State <> adStateClosed Then
   
      Do While Not oRS.EOF And Not bCancelCopy
         
         DoEvents
         
         sTable = ""
         sFieldName = ""
         sUnitLabel = ""

         If Not IsNull(oRS.Fields("HasNoUnits").Value) Then
            If oRS.Fields("HasNoUnits").Value = 0 Then
               If Not IsNull(oRS.Fields("TableName").Value) Then
                  sTable = oRS.Fields("TableName").Value
               End If
               If Not IsNull(oRS.Fields("FieldName").Value) Then
                  sFieldName = oRS.Fields("FieldName").Value
               End If
               If Not IsNull(oRS.Fields("Unit_Name").Value) Then
                  sUnitLabel = oRS.Fields("Unit_Name").Value
               End If
            End If
         End If
         
         If Not (sTable = "" Or sFieldName = "" Or sUnitLabel = "") Then
            'Spit XML
            oTS.Write "<Measure"
            oTS.Write " Table=" & FormatXML(sTable)
            oTS.Write " Field=" & FormatXML(sFieldName)
            oTS.Write " Unit=" & FormatXML(sUnitLabel)
            oTS.WriteLine "/>"
         End If
            
         oRS.MoveNext
      Loop
   End If
               
exit_sub:
   oTS.WriteLine "</Units>"
   
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ExportUOM()"
   Resume exit_sub
   Resume
End Sub





