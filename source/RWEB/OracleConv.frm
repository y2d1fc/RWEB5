VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   7245
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9915
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7245
   ScaleWidth      =   9915
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdImport 
      Caption         =   "Import"
      Height          =   525
      Left            =   7980
      TabIndex        =   28
      Top             =   5850
      Width           =   1245
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export"
      Height          =   525
      Left            =   6600
      TabIndex        =   27
      Top             =   5850
      Width           =   1245
   End
   Begin VB.CommandButton cmdUpdateInUnits 
      Caption         =   "Update in Units"
      Height          =   525
      Left            =   5190
      TabIndex        =   26
      Top             =   5850
      Width           =   1245
   End
   Begin VB.CommandButton cmdCopySrc_To_Dest 
      Caption         =   "Load into Dest"
      Height          =   525
      Left            =   3780
      TabIndex        =   25
      Top             =   5850
      Width           =   1245
   End
   Begin VB.CommandButton cmdEmptyDestTables 
      Caption         =   "Empty Dest"
      Height          =   525
      Left            =   2400
      TabIndex        =   24
      Top             =   5850
      Width           =   1245
   End
   Begin VB.PictureBox Picture1 
      Height          =   825
      Left            =   540
      ScaleHeight     =   765
      ScaleWidth      =   7575
      TabIndex        =   19
      Top             =   930
      Width           =   7635
      Begin VB.TextBox txtDestDB 
         Height          =   315
         Left            =   810
         TabIndex        =   23
         Top             =   390
         Width           =   6765
      End
      Begin VB.TextBox txtSrcDB 
         Height          =   315
         Left            =   810
         TabIndex        =   21
         Top             =   30
         Width           =   6765
      End
      Begin VB.Label lblDestDB 
         Caption         =   "Dest"
         Height          =   225
         Left            =   120
         TabIndex        =   22
         Top             =   480
         Width           =   885
      End
      Begin VB.Label lblSrcDB 
         Caption         =   "Source"
         Height          =   165
         Left            =   120
         TabIndex        =   20
         Top             =   120
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdGetDest 
      Caption         =   "Get Dest"
      Height          =   435
      Left            =   8190
      TabIndex        =   18
      Top             =   1320
      Width           =   1665
   End
   Begin VB.CommandButton cmdGetSource 
      Caption         =   "Get Source"
      Height          =   435
      Left            =   8190
      TabIndex        =   17
      Top             =   870
      Width           =   1665
   End
   Begin VB.TextBox txtSrcDatabase 
      Height          =   345
      Left            =   2100
      TabIndex        =   16
      Text            =   "RWEB5"
      Top             =   540
      Width           =   2865
   End
   Begin VB.TextBox txtSrcServer 
      Height          =   345
      Left            =   2100
      TabIndex        =   14
      Text            =   "TOSHIBA"
      Top             =   180
      Width           =   2865
   End
   Begin VB.CommandButton cmdUniqueIndexes 
      Caption         =   "Unique Indexes"
      Height          =   525
      Left            =   7080
      TabIndex        =   12
      Top             =   6120
      Width           =   1245
   End
   Begin VB.CommandButton cmdDropTables 
      Caption         =   "Drop Tables"
      Height          =   525
      Left            =   2760
      TabIndex        =   11
      Top             =   6120
      Width           =   1245
   End
   Begin VB.CommandButton cmdPrimaryKeys 
      Caption         =   "Primary Keys"
      Height          =   525
      Left            =   5640
      TabIndex        =   10
      Top             =   6120
      Width           =   1245
   End
   Begin VB.CommandButton cmdRelationships 
      Caption         =   "Relationships"
      Height          =   525
      Left            =   8520
      TabIndex        =   9
      Top             =   6120
      Width           =   1245
   End
   Begin VB.Frame Frame1 
      Caption         =   "Data Destination"
      Height          =   1065
      Left            =   180
      TabIndex        =   6
      Top             =   5850
      Width           =   2115
      Begin VB.OptionButton optDataDestination 
         Caption         =   "MS-Access"
         Height          =   315
         Index           =   1
         Left            =   240
         TabIndex        =   8
         Top             =   630
         Value           =   -1  'True
         Width           =   1785
      End
      Begin VB.OptionButton optDataDestination 
         Caption         =   "Oracle"
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   300
         Width           =   1785
      End
   End
   Begin VB.TextBox txtHistory 
      Height          =   3285
      Left            =   510
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   1
      Top             =   2490
      Width           =   8925
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Create Tables"
      Height          =   525
      Left            =   4200
      TabIndex        =   0
      Top             =   6120
      Width           =   1245
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "SQL Database"
      Height          =   195
      Left            =   480
      TabIndex        =   15
      Top             =   600
      Width           =   1050
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "SQL Server"
      Height          =   195
      Left            =   480
      TabIndex        =   13
      Top             =   240
      Width           =   825
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Records"
      Height          =   195
      Left            =   7980
      TabIndex        =   5
      Top             =   1950
      Width           =   600
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Table"
      Height          =   195
      Left            =   480
      TabIndex        =   4
      Top             =   1950
      Width           =   405
   End
   Begin VB.Label lblNumRecs 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H0000FF00&
      Height          =   345
      Left            =   8760
      TabIndex        =   3
      Top             =   1920
      Width           =   675
   End
   Begin VB.Label lblTable 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H0000FF00&
      Height          =   345
      Left            =   1020
      TabIndex        =   2
      Top             =   1920
      Width           =   5565
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsSQL As ADODB.Recordset
Dim rsDest As ADODB.Recordset
Dim rsSource As ADODB.Recordset

Dim cnSQL As ADODB.Connection

Dim cnSource As ADODB.Connection
Dim cnDest As ADODB.Connection

Dim bDestOracle As Boolean
Dim bDestMSAccess As Boolean

Dim sSQLConServer As String
Dim sSQLConDB As String


Private Sub cmdCopySrc_To_Dest_Click()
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

   
   EnableControls False
   
   If cnSource.State <> adStateClosed Then
      cnSource.Close
   End If
   cnSource.Open
   
   If cnDest.State <> adStateClosed Then
      cnDest.Close
   End If
   cnDest.Open
   
   sTxtHistory = ""
   txtHistory.Text = sTxtHistory
   
dtStart = Now
 sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory

'Set rsTables = New ADODB.Recordset
Set rsTables = cnDest.OpenSchema(adSchemaTables)
'rsTables.Open sSQL, cnDest

If rsTables.State <> adStateClosed Then
 Do While Not rsTables.EOF
   
   sTable = rsTables.Fields("TABLE_NAME").Value
   If Left$(UCase(sTable), 4) = "MSYS" Then
      GoTo NextTable
   End If
   If UCase(rsTables.Fields("TABLE_TYPE")) <> "TABLE" Then
      GoTo NextTable
   End If
   lblTable.Caption = sTable
   'lNumRecs = 0
   'lblNumRecs.Caption = CStr(lNumRecs)
   
   DoEvents
   
   'Set rsSQL = New ADODB.Recordset
   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL
   
   On Error Resume Next
   On Error GoTo 0
   
   sSQL = "select * from [" & sTable & "]"
   Set rsSource = New ADODB.Recordset
   rsSource.Open sSQL, cnSource, adOpenForwardOnly, adLockReadOnly
   If rsSource.State = adStateOpen Then
   'cnDest.Execute "DELETE * FROM [" & sTable & "]"
      
      Set rsDest = New ADODB.Recordset
      rsDest.Open sSQL, cnDest, adOpenStatic, adLockOptimistic
      
      If rsDest.State = adStateOpen Then
         If rsDest.RecordCount = 0 Then
         
            Do While Not rsSource.EOF
               rsDest.AddNew
               For lVar = 0 To rsSource.Fields.Count - 1
                  rsDest.Fields(rsSource.Fields(lVar).Name) = rsSource.Fields(lVar).Value
               Next
               
               On Error Resume Next
               rsDest.Update
               If Err.Number <> 0 Then
                  If Err.Number = -2147217887 Then
                     sTxtHistory = "Did not add Records to " & UCase(sTable) & " - Requires a related record" & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                     GoTo NextTable
                  Else
                     sTxtHistory = "Did not add Records to " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                     GoTo NextTable
                  End If
               End If
               'rsDest.Cancel
               rsSource.MoveNext
            Loop
         Else
            'Already populated
            GoTo NextTable
         End If
      End If
      
   End If
   
   If Err.Number <> 0 Then
      'If Err.Number = -2147217900 Then
      '   'MsgBox Err.Number & ": " & Err.Description
      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
      '   txtHistory.Text = sTxtHistory
      '   GoTo NextTable
      'Else
      If Err.Number <> -2147217865 Then
         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
         If Err.Number = -2147217900 Then
            'MsgBox Err.Number & ": " & Err.Description
            sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         Else
            sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         End If
      End If
   Else
      sTxtHistory = "Added Records to " & UCase(sTable) & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
   End If
   On Error GoTo 0
   
   
   
   'cnORA.Execute "DELETE FROM " & sTable
   
NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnSource Is Nothing) Then
      If cnSource.State <> adStateClosed Then
         cnSource.Close
      End If
      'Set cnDest = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      'Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If

   EnableControls True


End Sub


Private Sub cmdDropTables_Click()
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

   
   EnableControls False
   
   'Set DL = New MSDASC.DataLinks
   'Set cnDest = DL.PromptNew
   
   bDestOracle = optDataDestination(0).Value
   bDestMSAccess = Not bDestOracle
   
   Set cnSQL = New ADODB.Connection
   cnSQL.Provider = "SQLOLEDB"
   cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
   Set cnDest = New ADODB.Connection
   'cnORA.Provider = "ORAOLEDB.ORACLE"
   'cnORA.Properties("Prompt") = adPromptAlways 'Complete
   'cnORA.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;'"
   'cnORA.ConnectionString = "DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;"
   'cnORA.ConnectionString = "Provider=MSDAORA;Password=power;User ID=rweb_login;Data Source=rwebora;Persist Security Info=True"
   
   'cnORA.ConnectionString = "Provider=ADsDSOObject;Password=power;User ID=rweb_login;Encrypt Password=False;Data Source=RWEBORA;Location=RWEBORA.pdsint;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648"
   'cnORA.ConnectionString = "Provider=OraOLEDB.Oracle.1;Persist Security Info=False;User ID="";Data Source="";Extended Properties="""
   If bDestOracle Then
      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
      cnDest.Open
   End If
   
   If bDestMSAccess Then
      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
      On Error Resume Next
      cnDest.Open
      If Err.Number <> 0 Then
         If Err.Number = -2147217843 Then
            On Error GoTo 0
            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
            cnDest.Open
         Else
            On Error GoTo 0
            cnDest.Open
         End If
      End If
   End If
         
   On Error GoTo 0
   
   sTable = "tblAdmin"
   sTable = "tblSecurity_User"
   sTable = "LU_sec_UserType"
   sTable = "tblDataSource"
   sTable = "LU_UserSet"
   sTable = "Well_Table"
   sTable = "tblSidetrack"
   
   sTxtHistory = ""
   txtHistory.Text = sTxtHistory
   
dtStart = Now
 sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory

Set rsTables = New ADODB.Recordset
sSQL = "SELECT * FROM sysobjects "
sSQL = sSQL & " WHERE type='U' "
'tbl_Unit_Conversions
'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'sSQL = sSQL & "   ) "


sSQL = sSQL & " ORDER BY sysobjects.name "

rsTables.Open sSQL, cnSQL

If rsTables.State <> adStateClosed Then
 Do While Not rsTables.EOF
   
   
   sTable = rsTables.Fields(0).Value
   sORATable = rsTables.Fields(0).Value
   
   If sTable = "Cuttings_Description_Header_Table" And bDestOracle Then
      sORATable = "CuttingsDescriptionHeaderTable"
   End If
   If sTable = "Wireline_Pressure_Gradient_Table" And bDestOracle Then
      sORATable = "WirelinePressureGradientTable"
   End If
   
   lblTable.Caption = sTable
   lNumRecs = 0
   lblNumRecs.Caption = CStr(lNumRecs)
   
   DoEvents
   
   Set rsSQL = New ADODB.Recordset
   rsSQL.Open "SELECT * FROM " & sTable, cnSQL
   
   On Error Resume Next
   cnDest.Execute "DROP TABLE " & sORATable
   If Err.Number <> 0 Then
      'If Err.Number = -2147217900 Then
      '   'MsgBox Err.Number & ": " & Err.Description
      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
      '   txtHistory.Text = sTxtHistory
      '   GoTo NextTable
      'Else
      If Err.Number <> -2147217865 Then
         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
         If Err.Number = -2147217900 Then
            'MsgBox Err.Number & ": " & Err.Description
            sTxtHistory = "Did not drop TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         Else
            sTxtHistory = "Did not drop TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         End If
      End If
   Else
      sTxtHistory = "Dropped TABLE " & UCase(sORATable) & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
   End If
   On Error GoTo 0
   
   
   
   'cnORA.Execute "DELETE FROM " & sTable
   
   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
      GoTo NextTable
   End If
   
NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If

   EnableControls True
End Sub


Private Sub cmdEmptyDestTables_Click()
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
Dim rs As ADODB.Recordset

   
   EnableControls False
   
   If cnDest.State <> adStateClosed Then
      cnDest.Close
   End If
   cnDest.CommandTimeout = 120
   cnDest.Open
   
   'sSQL = "SELECT Name "
   sSQL = "SELECT * "
   sSQL = sSQL & " FROM MSysObjects "
   sSQL = sSQL & " WHERE Type=1"
   'sTable = "tblAdmin"
   'sTable = "tblSecurity_User"
   'sTable = "LU_sec_UserType"
   'sTable = "tblDataSource"
   'sTable = "LU_UserSet"
   'sTable = "Well_Table"
   'sTable = "tblSidetrack"
   
   sTxtHistory = ""
   txtHistory.Text = sTxtHistory
   
dtStart = Now
 sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory

Set rsTables = New ADODB.Recordset
sSQL = "SELECT * FROM sysobjects "
sSQL = sSQL & " WHERE type='U' "
   sSQL = "SELECT * "
   sSQL = sSQL & " FROM MSysObjects "
   sSQL = sSQL & " WHERE Type=1"
'tbl_Unit_Conversions
'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'sSQL = sSQL & "   ) "


sSQL = sSQL & " ORDER BY name "
Set rsTables = cnDest.OpenSchema(adSchemaTables)
'rsTables.Open sSQL, cnDest

If rsTables.State <> adStateClosed Then
 Do While Not rsTables.EOF
   
   sTable = rsTables.Fields("TABLE_NAME").Value
   If Left$(UCase(sTable), 4) = "MSYS" Then
      GoTo NextTable
   End If
   If UCase(rsTables.Fields("TABLE_TYPE")) <> "TABLE" Then
      GoTo NextTable
   End If
   lblTable.Caption = sTable
   'lNumRecs = 0
   'lblNumRecs.Caption = CStr(lNumRecs)
   
   DoEvents
   
   'Don't delete lookups
   If (sTable = "Posc_Conv") Or (sTable = "LU_sec_UserType") Or (sTable = "LU_Units") Or (sTable = "LU_Unit_Categories") Or (sTable = "tbl_Unit_Conversions") Or (sTable = "tblSecurity_User") Or (sTable = "tblAdmin") Then 'Or (sTable = "Well_User_Sec")
      GoTo NextTable
   End If
   
   'Set rsSQL = New ADODB.Recordset
   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL
   
   On Error Resume Next
   'cnDest.Execute "DELETE * FROM [" & sTable & "]"
   If (sTable = "tblMLData") Or (sTable = "tblMLGasData") Then
      'Grab a HoleID and delete it
      Set rs = New ADODB.Recordset
      rs.Open "SELECT DISTINCT HoleID FROM " & sTable, cnDest, adOpenForwardOnly, adLockReadOnly
      If rs.State = adStateOpen Then
         Do While Not rs.EOF
            
            cnDest.Execute "DELETE  FROM [" & sTable & "] WHERE HoleID='" & rs.Fields(0).Value & "'"
            If Err.Number <> 0 Then
               'If Err.Number = -2147217900 Then
               '   'MsgBox Err.Number & ": " & Err.Description
               '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
               '   txtHistory.Text = sTxtHistory
               '   GoTo NextTable
               'Else
               If Err.Number <> -2147217865 Then
                  'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
                  If Err.Number = -2147217900 Then
                     'MsgBox Err.Number & ": " & Err.Description
                     sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                     'GoTo NextTable
                     Exit Do
                  Else
                     sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                     'GoTo NextTable
                     Exit Do
                  End If
               End If
            Else
               sTxtHistory = "Deleted Records from " & UCase(sTable) & vbCrLf & sTxtHistory
               txtHistory.Text = sTxtHistory
               DoEvents
            End If
            rs.MoveNext
         Loop
      
         
         
      End If
   Else
   
      cnDest.Execute "DELETE  FROM [" & sTable & "]"
      If Err.Number <> 0 Then
         'If Err.Number = -2147217900 Then
         '   'MsgBox Err.Number & ": " & Err.Description
         '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
         '   txtHistory.Text = sTxtHistory
         '   GoTo NextTable
         'Else
         If Err.Number <> -2147217865 Then
            'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
            If Err.Number = -2147217900 Then
               'MsgBox Err.Number & ": " & Err.Description
               sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
               txtHistory.Text = sTxtHistory
               GoTo NextTable
            Else
               sTxtHistory = "Did not delete Records from " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
               txtHistory.Text = sTxtHistory
               GoTo NextTable
            End If
         End If
      Else
         sTxtHistory = "Deleted Records from " & UCase(sTable) & vbCrLf & sTxtHistory
         txtHistory.Text = sTxtHistory
      End If
   End If
   On Error GoTo 0
   
   
   
   'cnORA.Execute "DELETE FROM " & sTable
   
NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      'Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If

   EnableControls True

End Sub


Private Sub cmdExport_Click()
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
Dim cu As Geol_UOM.uom
Dim dblVal As Double
Dim dblValAfter As Double

Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim msXML As MSXML2.DOMDocument
Dim o As MSXML2.IXMLDOMNode


   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.CreateTextFile(App.Path & "\RWEB_XML.xml", True)
   'Set msXML = New MSXML2.DOMDocument
   'msXML.appendChild
   EnableControls False
   
   'Set DL = New MSDASC.DataLinks
   'Set cnDest = DL.PromptNew
   
   Set cnSQL = New ADODB.Connection
   cnSQL.Provider = "SQLOLEDB"
   cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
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

   Set cu = New Geol_UOM.uom
   cu.ConnectionString = cnSQL.ConnectionString
   cu.Load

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

rsTables.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly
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
   rsSQL.Open "SELECT * FROM " & sTable, cnSQL, adOpenStatic, adLockOptimistic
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
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If


   EnableControls True
End Sub


Private Function SQLChar(ByVal sTxt As String) As String
   SQLChar = "'" & Replace(sTxt, "'", "''") & "'"
End Function

Private Function FormatXML(ByVal sTxt As String) As String
   sTxt = Replace(sTxt, "<", "&#x3c;")   ' (<)
   sTxt = Replace(sTxt, ">", "&#x3e;")   ' (>)
   sTxt = Replace(sTxt, "'", "&#x27;")   ' (')
   sTxt = Replace(sTxt, "&", "&#x26;")   ' (")
   sTxt = Replace(sTxt, Chr$(34), "&#x22;")   ' (")
   sTxt = Replace(sTxt, Chr$(176), "&#xb0;")   ' (")
   sTxt = Replace(sTxt, Chr$(177), "&#xb1;")   ' (")
   sTxt = Replace(sTxt, Chr$(178), "&#xb2;")   ' (")
   sTxt = Replace(sTxt, Chr$(179), "&#xb3;")   ' (")
   sTxt = Replace(sTxt, Chr$(180), "&#xb4;")   ' (")
   sTxt = Replace(sTxt, Chr$(181), "&#xb5;")   ' (")
   sTxt = Replace(sTxt, Chr$(182), "&#xb6;")   ' (")
   sTxt = Replace(sTxt, Chr$(183), "&#xb7;")   ' (")
   sTxt = Replace(sTxt, Chr$(184), "&#xb8;")   ' (")
   sTxt = Replace(sTxt, Chr$(185), "&#xb9;")   ' (")
   sTxt = Replace(sTxt, Chr$(186), "&#xba;")   ' (")
   sTxt = Replace(sTxt, Chr$(187), "&#xbb;")   ' (")
   sTxt = Replace(sTxt, Chr$(188), "&#xbc;")   ' (")
   sTxt = Replace(sTxt, Chr$(189), "&#xbd;")   ' (")
   sTxt = Replace(sTxt, Chr$(190), "&#xbe;")   ' (")
   sTxt = Replace(sTxt, Chr$(184), "&#xbf;")   ' (")
   
   FormatXML = Chr$(34) & sTxt & Chr$(34)
End Function


Private Sub cmdGetDest_Click()
Dim a As MSDASC.DataLinks

   Set a = New MSDASC.DataLinks
   Set cnDest = New ADODB.Connection
   a.PromptEdit cnDest
   txtDestDB.Text = cnDest.Properties("Data Source").Value

End Sub

Private Sub cmdGetSource_Click()
Dim a As MSDASC.DataLinks

   Set a = New MSDASC.DataLinks
   Set cnSource = New ADODB.Connection
   cnSource.Provider = "Microsoft.Jet.OLEDB.4.0"
   a.PromptEdit cnSource
   txtSrcDB.Text = cnSource.Properties("Data Source").Value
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

    sTxtHistory = ""
   Set cnSQL = New ADODB.Connection
   cnSQL.Provider = "SQLOLEDB"
   cnSQL.Properties("Prompt") = adPromptComplete
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
   Set oDOM = New MSXML2.DOMDocument

   oDOM.async = False
   oDOM.resolveExternals = False
   oDOM.Load App.Path & "\RWEB_XML.xml"
   
   
   Set oNode = oDOM.documentElement.firstChild
   Set oTables = oDOM.childNodes(oDOM.childNodes.length - 1) 'should be at root
   For lVar = 0 To oTables.childNodes.length - 1
      Set oTable = oTables.childNodes(lVar)
      
      sSQL = "SET IDENTITY_INSERT " & oTable.nodeName & " ON"
      On Error Resume Next
      cnSQL.Execute sSQL
      On Error GoTo 0
      
      For lRows = 0 To oTable.childNodes.length - 1
         'oTable.childNodes(lrow).nodeName
         sColumnList = ""
         sColumnValList = ""
         
         For lCols = 0 To oTable.childNodes(lRows).Attributes.length - 1
            If lCols <> 0 Then
               sColumnList = sColumnList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeName
            Else
               sColumnList = oTable.childNodes(lRows).Attributes(lCols).nodeName
            End If
            
            If lCols <> 0 Then
               'sColumnValList = sColumnValList & "," & SQLChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
               If oTable.childNodes(lRows).Attributes(lCols).nodeValue = "True" Then
                  sColumnValList = sColumnValList & "," & SQLChar("1")
               ElseIf oTable.childNodes(lRows).Attributes(lCols).nodeValue = "False" Then
                  sColumnValList = sColumnValList & "," & SQLChar("0")
               Else
                  If (oTable.nodeName = "Morning_Report_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "Daily_Cost") Then
                    sColumnValList = sColumnValList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeValue
                  ElseIf (oTable.nodeName = "Well_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "AFE_Amount") Then
                    sColumnValList = sColumnValList & "," & oTable.childNodes(lRows).Attributes(lCols).nodeValue
                  Else
                    sColumnValList = sColumnValList & "," & SQLChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
                  End If
               End If
            Else
               
               If oTable.childNodes(lRows).Attributes(lCols).nodeValue = "True" Then
                  sColumnValList = SQLChar("1")
               ElseIf oTable.childNodes(lRows).Attributes(lCols).nodeValue = "False" Then
                  sColumnValList = SQLChar("0")
               Else
                  If (oTable.nodeName = "Morning_Report_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "Daily_Cost") Then
                    sColumnValList = oTable.childNodes(lRows).Attributes(lCols).nodeValue
                  ElseIf (oTable.nodeName = "Well_Table") And (oTable.childNodes(lRows).Attributes(lCols).nodeName = "AFE_Amount") Then
                    sColumnValList = oTable.childNodes(lRows).Attributes(lCols).nodeValue
                  Else
                    sColumnValList = SQLChar(oTable.childNodes(lRows).Attributes(lCols).nodeValue)
                  End If
               End If
            End If
         Next lCols
               
         sSQL = "INSERT INTO " & oTable.nodeName
         sSQL = sSQL & " (" & sColumnList & ") "
         sSQL = sSQL & " VALUES( " & sColumnValList & ")"
         cnSQL.Execute sSQL
      Next lRows
      
      sSQL = "SET IDENTITY_INSERT " & oTable.nodeName & " OFF"
      On Error Resume Next
      cnSQL.Execute sSQL
      On Error GoTo 0
      
      
      sTxtHistory = "Imported TABLE " & UCase(oTable.nodeName) & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
      DoEvents
   
   Next
   
   Set oNode = oNode.firstChild
   'oDOM.nodeName
End Sub

Private Sub cmdPrimaryKeys_Click()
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
Dim rsPKeys As ADODB.Recordset

Dim lNumRecs As Long
Dim sTxtHistory As String
Dim sCLOBDefs() As String
Dim dtStart As Date, dtEnd As Date
   
   EnableControls False
   
   bDestOracle = optDataDestination(0).Value
   bDestMSAccess = Not bDestOracle
   
   Set cnSQL = New ADODB.Connection
   'cnSQL.Provider = "SQLOLEDB"
   'cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
   Set cnDest = New ADODB.Connection
   If bDestOracle Then
      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
      cnDest.Open
   End If
   
   If bDestMSAccess Then
      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
      On Error Resume Next
      cnDest.Open
      If Err.Number <> 0 Then
         If Err.Number = -2147217843 Then
            On Error GoTo 0
            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
            cnDest.Open
         Else
            On Error GoTo 0
            cnDest.Open
         End If
      End If
   End If
         
   On Error GoTo 0

   sTxtHistory = txtHistory.Text
   sTxtHistory = vbCrLf & "Primary Keys " & vbCrLf & vbCrLf & sTxtHistory
   txtHistory.Text = sTxtHistory

   dtStart = Now
   sTxtHistory = "Started " & dtStart & vbCrLf & vbCrLf & sTxtHistory
   txtHistory.Text = sTxtHistory

   Set rsTables = New ADODB.Recordset
   sSQL = "SELECT * FROM sysobjects "
   sSQL = sSQL & " WHERE type='U' "
   'tbl_Unit_Conversions
   'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
   'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
   'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
   'sSQL = sSQL & "   ) "
   sSQL = sSQL & " ORDER BY sysobjects.name "
   
   rsTables.Open sSQL, cnSQL
   
   If rsTables.State <> adStateClosed Then
      Do While Not rsTables.EOF
   
   
         sTable = rsTables.Fields(0).Value
         sORATable = rsTables.Fields(0).Value

         If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
            GoTo NextPrimaryKeyTable
         End If

         Set rsPKeys = New ADODB.Recordset
         sSQL = "sp_pkeys '" & sTable & "'"
         'rsPKeys.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly, adCmdStoredProc
         Set rsPKeys = cnSQL.Execute(sSQL)
'   sSQL = "ALTER TABLE Well_Table ADD CONSTRAINT Well_Table_Sequence_PK PRIMARY KEY nonclustered (Seq)"
'   cnRweb.Execute sSQL
         
         If rsPKeys.State = adStateOpen Then
            If Not rsPKeys.EOF Then
               'If rsPKeys.RecordCount > 1 Then Stop
               
               sSQL = "ALTER TABLE " & rsPKeys.Fields("Table_Name").Value
               sSQL = sSQL & " ADD CONSTRAINT " & rsPKeys.Fields("PK_Name").Value & " PRIMARY KEY "
               sSQL = sSQL & " ([" & rsPKeys.Fields("Column_Name").Value & "]"
               rsPKeys.MoveNext
               Do While Not rsPKeys.EOF
                  sSQL = sSQL & ", [" & rsPKeys.Fields("Column_Name").Value & "]"
                  rsPKeys.MoveNext
               Loop
               sSQL = sSQL & ")"
            
               On Error Resume Next
               cnDest.Execute sSQL
               If Err.Number <> 0 Then
                  If Err.Number = -2147217900 Then
                     'MsgBox Err.Number & ": " & Err.Description
                     sTxtHistory = "Did not create PRIMARY KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                     GoTo NextPrimaryKeyTable
                  Else
                     sTxtHistory = "Did not create PRIMARY KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                     GoTo NextPrimaryKeyTable
                  End If
               End If
               On Error GoTo 0
               
               sTxtHistory = "Created PRIMARY KEY " & UCase(sORATable) & vbCrLf & sTxtHistory
               txtHistory.Text = sTxtHistory
            
               DoEvents
            End If
         End If
         
NextPrimaryKeyTable:
         rsTables.MoveNext
         DoEvents
         On Error GoTo 0
      Loop
   End If
   
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
   
   
   
   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If

   EnableControls True
End Sub


Private Sub cmdRelationships_Click()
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
Dim rsFKeys As ADODB.Recordset

Dim lNumRecs As Long
Dim sTxtHistory As String
Dim sCLOBDefs() As String
Dim dtStart As Date, dtEnd As Date

Dim PK_Cols As String
Dim FK_Cols As String
Dim FK_Table As String
Dim PK_Table As String
Dim FK_Name As String
Dim bCreateFK As Boolean

   EnableControls False
   
   bDestOracle = optDataDestination(0).Value
   bDestMSAccess = Not bDestOracle
   
   Set cnSQL = New ADODB.Connection
   'cnSQL.Provider = "SQLOLEDB"
   'cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
   Set cnDest = New ADODB.Connection
   If bDestOracle Then
      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
      cnDest.Open
   End If
   
   If bDestMSAccess Then
      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
      On Error Resume Next
      cnDest.Open
      If Err.Number <> 0 Then
         If Err.Number = -2147217843 Then
            On Error GoTo 0
            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
            cnDest.Open
         Else
            On Error GoTo 0
            cnDest.Open
         End If
      End If
   End If
         
   On Error GoTo 0

   sTxtHistory = txtHistory.Text
   sTxtHistory = vbCrLf & "Foreign Keys " & vbCrLf & vbCrLf & sTxtHistory
   txtHistory.Text = sTxtHistory

   dtStart = Now
   sTxtHistory = "Started " & dtStart & vbCrLf & vbCrLf & sTxtHistory
   txtHistory.Text = sTxtHistory

   
   Set rsTables = New ADODB.Recordset
   sSQL = "SELECT * FROM sysobjects "
   sSQL = sSQL & " WHERE type='U' "
   'tbl_Unit_Conversions
   'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
   'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
   'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
   'sSQL = sSQL & "   ) "
   sSQL = sSQL & " ORDER BY sysobjects.name "
   
   rsTables.Open sSQL, cnSQL
   
   If rsTables.State <> adStateClosed Then
      Do While Not rsTables.EOF
   
   
         sTable = rsTables.Fields(0).Value
         sORATable = rsTables.Fields(0).Value

         If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
            GoTo NextForeignKeyTable
         End If

         Set rsFKeys = New ADODB.Recordset
         sSQL = "sp_fkeys @fktable_name='" & sTable & "'"
         'rsFKeys.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly, adCmdStoredProc
         rsFKeys.CursorType = adOpenStatic
         rsFKeys.LockType = adLockReadOnly
         Set rsFKeys = cnSQL.Execute(sSQL)
'   sSQL = "ALTER TABLE Well_Table ADD CONSTRAINT Well_Table_Sequence_PK PRIMARY KEY nonclustered (Seq)"
'   cnRweb.Execute sSQL
         
         bCreateFK = False
         
         If rsFKeys.State = adStateOpen Then
            If Not rsFKeys.EOF Then
               PK_Cols = ""
               FK_Cols = ""
               FK_Table = ""
               PK_Table = ""
               FK_Name = ""
               
               If rsFKeys.RecordCount > 1 Then Stop
               Do While Not rsFKeys.EOF
                  'If rsFKeys.Fields("KEY_SEQ") <> 1 Then Stop
                  If rsFKeys.Fields("KEY_SEQ") = 1 And FK_Name <> "" Then
                     'Stop
                     'Create Foreign Key
                     
                     If UCase(PK_Table) <> UCase("Well_Formation_Tops_Table") Then
                        sSQL = "ALTER TABLE " & FK_Table
                        'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
                        sSQL = sSQL & " ADD CONSTRAINT " & FK_Name & " FOREIGN KEY "
                        sSQL = sSQL & " (" & FK_Cols & ")"
                        sSQL = sSQL & " REFERENCES " & PK_Table
                        sSQL = sSQL & " (" & PK_Cols & ")"
                        If UCase(PK_Table) <> UCase("Well_Formation_Tops_Table") Then
                           sSQL = sSQL & "  ON DELETE CASCADE"
                        End If
                     Else
                        sSQL = "ALTER TABLE " & FK_Table
                        'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
                        sSQL = sSQL & " ADD FOREIGN KEY "
                        sSQL = sSQL & " (" & FK_Cols & ")"
                        sSQL = sSQL & " REFERENCES " & PK_Table
                        sSQL = sSQL & " (" & PK_Cols & ")"
                        If UCase(PK_Table) <> UCase("Well_Formation_Tops_Table") Then
                           sSQL = sSQL & "  ON DELETE CASCADE"
                        End If
                     End If
                     
                     On Error Resume Next
                     cnDest.Execute sSQL
                     If Err.Number <> 0 Then
                        If Err.Number = -2147217900 Then
                           'MsgBox Err.Number & ": " & Err.Description
                           sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
                           txtHistory.Text = sTxtHistory
                           'MsgBox Err.Description
                           'GoTo NextForeignKeyTable
                        Else
                           sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
                           txtHistory.Text = sTxtHistory
                           'MsgBox Err.Description
                           'GoTo NextForeignKeyTable
                        End If
                     Else
                        sTxtHistory = "Created FOREIGN KEY " & UCase(sORATable) & "(" & FK_Cols & ")" & vbCrLf & sTxtHistory
                        txtHistory.Text = sTxtHistory
                     
                        DoEvents
                     
                     End If
                     On Error GoTo 0
                     
                     PK_Cols = ""
                     FK_Cols = ""
                     FK_Table = ""
                     PK_Table = ""
                     FK_Name = ""
                     
                  End If
                  
'                  sSQL = "ALTER TABLE " & rsFKeys.Fields("FKTABLE_NAME").Value
'                  'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
'                  sSQL = sSQL & " ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
'                  sSQL = sSQL & " ([" & rsFKeys.Fields("FKCOLUMN_NAME").Value & "])"
'                  sSQL = sSQL & " REFERENCES " & rsFKeys.Fields("PKTABLE_NAME").Value
'                  sSQL = sSQL & " ([" & rsFKeys.Fields("PKCOLUMN_NAME").Value & "])"
'                  sSQL = sSQL & "  ON DELETE CASCADE"
                  
                  
                  If PK_Cols <> "" Then
                     PK_Cols = PK_Cols & ","
                  End If
                  PK_Cols = PK_Cols & "[" & rsFKeys.Fields("PKCOLUMN_NAME").Value & "]"
                  
                  If FK_Cols <> "" Then
                     FK_Cols = FK_Cols & ","
                  End If
                  FK_Cols = FK_Cols & "[" & rsFKeys.Fields("FKCOLUMN_NAME").Value & "]"
                  FK_Table = rsFKeys.Fields("FKTABLE_NAME").Value
                  PK_Table = rsFKeys.Fields("PKTABLE_NAME").Value
                  FK_Name = rsFKeys.Fields("FK_Name").Value
                  
                  
                  rsFKeys.MoveNext
                  'Do While Not rsFKeys.EOF
                  '   sSQL = sSQL & ", [" & rsFKeys.Fields("Column_Name").Value & "]"
                  '   rsFKeys.MoveNext
               Loop

               If FK_Name <> "" Then
                  sSQL = "ALTER TABLE " & FK_Table
                  'sSQL = sSQL & " WITH NOCHECK ADD CONSTRAINT " & rsFKeys.Fields("FK_Name").Value & " FOREIGN KEY "
                  sSQL = sSQL & " ADD CONSTRAINT " & FK_Name & " FOREIGN KEY "
                  sSQL = sSQL & " (" & FK_Cols & ")"
                  sSQL = sSQL & " REFERENCES " & PK_Table
                  sSQL = sSQL & " (" & PK_Cols & ")"
                  sSQL = sSQL & "  ON DELETE CASCADE"
                  
                  On Error Resume Next
                  cnDest.Execute sSQL
                  If Err.Number <> 0 Then
                     If Err.Number = -2147217900 Then
                        'MsgBox Err.Number & ": " & Err.Description
                        sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
                        txtHistory.Text = sTxtHistory
                        'MsgBox Err.Description
                        'GoTo NextForeignKeyTable
                     Else
                        sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
                        txtHistory.Text = sTxtHistory
                        'MsgBox Err.Description
                        'GoTo NextForeignKeyTable
                     End If
                  Else
                     sTxtHistory = "Created FOREIGN KEY " & UCase(sORATable) & "(" & FK_Cols & ")" & vbCrLf & sTxtHistory
                     txtHistory.Text = sTxtHistory
                  
                     DoEvents
                  
                  End If
                  On Error GoTo 0
               End If
               
'               sSQL = sSQL & ")"
            
'               On Error Resume Next
'               cnDest.Execute sSQL
'               If Err.Number <> 0 Then
'                  If Err.Number = -2147217900 Then
'                     'MsgBox Err.Number & ": " & Err.Description
'                     sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'                     GoTo NextForeignKeyTable
'                  Else
'                     sTxtHistory = "Did not create FOREIGN KEY " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
'                     txtHistory.Text = sTxtHistory
'                     GoTo NextForeignKeyTable
'                  End If
'               End If
'               On Error GoTo 0
               
'               sTxtHistory = "Created FOREIGN KEY " & UCase(sORATable) & vbCrLf & sTxtHistory
'               txtHistory.Text = sTxtHistory
            
               DoEvents
            End If
         End If
         
NextForeignKeyTable:
         rsTables.MoveNext
         On Error GoTo 0
         DoEvents
      Loop
   End If
   
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
   
   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If

   EnableControls True

End Sub


Private Sub cmdUniqueIndexes_Click()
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
Dim sTableID As String

   EnableControls False
   
   'Set DL = New MSDASC.DataLinks
   'Set cnDest = DL.PromptNew
   
   bDestOracle = optDataDestination(0).Value
   bDestMSAccess = Not bDestOracle
   
   Set cnSQL = New ADODB.Connection
   cnSQL.Provider = "SQLOLEDB"
   cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
   Set cnDest = New ADODB.Connection
   'cnORA.Provider = "ORAOLEDB.ORACLE"
   'cnORA.Properties("Prompt") = adPromptAlways 'Complete
   'cnORA.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;'"
   'cnORA.ConnectionString = "DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;"
   'cnORA.ConnectionString = "Provider=MSDAORA;Password=power;User ID=rweb_login;Data Source=rwebora;Persist Security Info=True"
   
   'cnORA.ConnectionString = "Provider=ADsDSOObject;Password=power;User ID=rweb_login;Encrypt Password=False;Data Source=RWEBORA;Location=RWEBORA.pdsint;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648"
   'cnORA.ConnectionString = "Provider=OraOLEDB.Oracle.1;Persist Security Info=False;User ID="";Data Source="";Extended Properties="""
   If bDestOracle Then
      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
      cnDest.Open
   End If
   
   If bDestMSAccess Then
      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
      On Error Resume Next
      cnDest.Open
      If Err.Number <> 0 Then
         If Err.Number = -2147217843 Then
            On Error GoTo 0
            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
            cnDest.Open
         Else
            On Error GoTo 0
            cnDest.Open
         End If
      End If
   End If
         
   On Error GoTo 0
   
   sTable = "tblAdmin"
   sTable = "tblSecurity_User"
   sTable = "LU_sec_UserType"
   sTable = "tblDataSource"
   sTable = "LU_UserSet"
   sTable = "Well_Table"
   sTable = "tblSidetrack"
   
   sTxtHistory = ""
   txtHistory.Text = sTxtHistory
   
dtStart = Now
 sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory

Set rsTables = New ADODB.Recordset
sSQL = "SELECT * FROM sysobjects "
sSQL = sSQL & " WHERE type='U' "
'tbl_Unit_Conversions
'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'sSQL = sSQL & "   ) "


sSQL = sSQL & " ORDER BY sysobjects.name "

rsTables.Open sSQL, cnSQL

If rsTables.State <> adStateClosed Then
 Do While Not rsTables.EOF
   
   
   sTable = rsTables.Fields(0).Value
   sORATable = rsTables.Fields(0).Value
   
   If sTable = "Cuttings_Description_Header_Table" And bDestOracle Then
      sORATable = "CuttingsDescriptionHeaderTable"
   End If
   If sTable = "Wireline_Pressure_Gradient_Table" And bDestOracle Then
      sORATable = "WirelinePressureGradientTable"
   End If
   
   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
      GoTo NextTable
   End If
   
   sTableID = rsTables.Fields("id").Value
   
   lblTable.Caption = sTable
   lNumRecs = 0
   lblNumRecs.Caption = CStr(lNumRecs)
   
   DoEvents
   
   Set rsSQL = New ADODB.Recordset
   
   sSQL = "select i.name IXName,ik.colid,c.name ColName "
   sSQL = sSQL & " from sysobjects o,sysindexes i,sysindexkeys ik,syscolumns c"
   sSQL = sSQL & " where o.parent_obj=" & sTableID
   sSQL = sSQL & " and o.xtype='UQ'"
   sSQL = sSQL & " and i.id = o.parent_obj"
   sSQL = sSQL & " and i.name=o.name"
   sSQL = sSQL & " and ik.id=i.id"
   sSQL = sSQL & " and ik.indid=i.indid"
   sSQL = sSQL & " and c.id=ik.id"
   sSQL = sSQL & " and c.colid=ik.colid"
      
   rsSQL.Open sSQL, cnSQL
   
   If rsSQL.State <> adStateOpen Then
      GoTo NextTable
   End If
   
   If rsSQL.EOF Then
      GoTo NextTable
   End If
   
   sSQL = "ALTER TABLE " & sORATable
   sSQL = sSQL & " ADD CONSTRAINT [" & rsSQL.Fields("IXName").Value & "] UNIQUE "
   sSQL = sSQL & " ([" & rsSQL.Fields("ColName").Value & "])"
   
   On Error Resume Next
   cnDest.Execute sSQL
   If Err.Number <> 0 Then
      'If Err.Number = -2147217900 Then
      '   'MsgBox Err.Number & ": " & Err.Description
      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
      '   txtHistory.Text = sTxtHistory
      '   GoTo NextTable
      'Else
      If Err.Number <> -2147217865 Then
         'MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
         If Err.Number = -2147217900 Then
            'MsgBox Err.Number & ": " & Err.Description
            sTxtHistory = "Did not add INDEX " & UCase(sORATable) & " (" & rsSQL.Fields("IXName").Value & ")" & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         Else
            sTxtHistory = "Did not add INDEX " & UCase(sORATable) & " (" & rsSQL.Fields("IXName").Value & ")" & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
         End If
      End If
   Else
      sTxtHistory = "Added INDEX " & UCase(sORATable) & " (" & rsSQL.Fields("IXName").Value & ")" & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
   End If
   On Error GoTo 0
   
   
   
   'cnORA.Execute "DELETE FROM " & sTable
   
   
NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If
   
   EnableControls True
End Sub


Private Sub cmdUpdateInUnits_Click()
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
Dim cu As Geol_UOM.uom
Dim dblVal As Double
Dim dblValAfter As Double

   EnableControls False
   
   'Set DL = New MSDASC.DataLinks
   'Set cnDest = DL.PromptNew
   
   Set cnSQL = New ADODB.Connection
   cnSQL.Provider = "SQLOLEDB"
   cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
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

   Set cu = New Geol_UOM.uom
   cu.ConnectionString = cnSQL.ConnectionString
   cu.Load

Set rsTables = New ADODB.Recordset
sSQL = "SELECT * FROM sysobjects "
sSQL = sSQL & " WHERE type='U' "
'sSQL = sSQL & " AND name='Well_Casing_Table'"
'sSQL = sSQL & " AND name='Gas_Table'"
'tbl_Unit_Conversions
'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'sSQL = sSQL & "   ) "
sSQL = sSQL & " ORDER BY sysobjects.name "

rsTables.Open sSQL, cnSQL, adOpenStatic, adLockReadOnly
Dim sLabel As String
Dim sField As String
Dim bUpdate As Boolean
Dim bAnyUnits As Boolean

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
   
   If UCase(sTable) = "LU_LWD_TOOL_SPECS" Then
      GoTo NextTable
   End If
   
   Set rsSQL = New ADODB.Recordset
   'rsSQL.Open "SELECT * FROM " & sTable, cnSQL, adOpenStatic, adLockOptimistic
   rsSQL.Open "SELECT * FROM " & sTable, cnSQL, adOpenStatic, adLockOptimistic
   If rsSQL.State <> adStateClosed Then
      
      Do While Not rsSQL.EOF
         
         bUpdate = False
         bAnyUnits = False
         For lVar = 0 To (rsSQL.Fields.Count - 1)
            sField = rsSQL.Fields(lVar).Name
            On Error Resume Next
            sLabel = ""
            sLabel = cu.Label(sTable, sField)
            If Err.Number = 0 Then
               bAnyUnits = True
               If Not IsNull(rsSQL.Fields(lVar).Value) Then
                  dblVal = rsSQL.Fields(lVar).Value
                  dblValAfter = cu.storeY(sTable, sField, dblVal)
                  If dblVal <> dblValAfter Then
                     'If MsgBox("Value changed [" & sField & "]" & vbCrLf & "Before: " & dblVal & " (" & sLabel & ")" & vbCrLf & "After: " & dblValAfter & vbCrLf & vbCrLf & "Try next table?", vbQuestion + vbYesNoCancel) = vbYes Then
                     '   GoTo NextTable
                        bUpdate = True
                        rsSQL.Fields(lVar).Value = dblValAfter
                     'End If
                  End If
               End If
            End If
         Next
         
         If bUpdate Then
            rsSQL.Update
         End If
         
         On Error GoTo 0
         lNumRecs = lNumRecs + 1
         lblNumRecs.Caption = CStr(lNumRecs)
         DoEvents
         
         If Not bAnyUnits Then
            Exit Do
         End If
         rsSQL.MoveNext
      Loop
      
      sTxtHistory = "Update TABLE " & UCase(sORATable) & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
      
      'sCreateSQL = "ALTER TABLE WELL_TABLE ADD CONSTRAINT DF_Well_Table_ArchiveFlag DEFAULT (0) FOR ARCHIVEFLAG"
      
      lblNumRecs.Caption = CStr(lNumRecs)
      DoEvents
   
      If bAnyUnits Then
         sTxtHistory = "     Updated " & CStr(lNumRecs) & " Record(s)" & vbCrLf & sTxtHistory
      Else
         sTxtHistory = "     No Units" & vbCrLf & sTxtHistory
      End If
      txtHistory.Text = sTxtHistory
   
   End If

NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If


   EnableControls True
End Sub


Private Sub Command1_Click()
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

   EnableControls False
   
   'Set DL = New MSDASC.DataLinks
   'Set cnDest = DL.PromptNew
   
   bDestOracle = optDataDestination(0).Value
   bDestMSAccess = Not bDestOracle
   
   Set cnSQL = New ADODB.Connection
   cnSQL.Provider = "SQLOLEDB"
   cnSQL.Properties("Prompt") = adPromptComplete
   
   'cnSQL.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=SERVER_SQL;UID=sa;PWD=;APP=Visual Basic;WSID=DESKTOP02;DATABASE=SEDCO'"
   'cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=RWEB5_Master;Data Source=SERVER;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.ConnectionString = "Provider=SQLOLEDB.1;Password=power;User ID=rweb_login;Initial Catalog=" & sSQLConDB & ";Data Source=" & sSQLConServer & ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=DESKTOP02;Use Encryption for Data=False;Tag with column collation when possible=False"
   cnSQL.Open
   
   Set cnDest = New ADODB.Connection
   'cnORA.Provider = "ORAOLEDB.ORACLE"
   'cnORA.Properties("Prompt") = adPromptAlways 'Complete
   'cnORA.ConnectionString = "Provider=MSDASQL.1;Extended Properties='DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;'"
   'cnORA.ConnectionString = "DSN=RWEBORA;UID=rweb_login;PWD=power;SERVER=RWEBORA;"
   'cnORA.ConnectionString = "Provider=MSDAORA;Password=power;User ID=rweb_login;Data Source=rwebora;Persist Security Info=True"
   
   'cnORA.ConnectionString = "Provider=ADsDSOObject;Password=power;User ID=rweb_login;Encrypt Password=False;Data Source=RWEBORA;Location=RWEBORA.pdsint;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648"
   'cnORA.ConnectionString = "Provider=OraOLEDB.Oracle.1;Persist Security Info=False;User ID="";Data Source="";Extended Properties="""
   If bDestOracle Then
      cnDest.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=power;Persist Security Info=True;User ID=rweb_login;Data Source=rwebora;Extended Properties=;"
      cnDest.Open
   End If
   
   If bDestMSAccess Then
      'Provider=MSDataShape.1;Persist Security Info=False;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Data Provider=Microsoft.Jet.OLEDB.4.0
      cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=False"
      On Error Resume Next
      cnDest.Open
      If Err.Number <> 0 Then
         If Err.Number = -2147217843 Then
            On Error GoTo 0
            cnDest.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBDemo.mdb;Persist Security Info=True;Jet OLEDB:Database Password=power;"
            cnDest.Open
         Else
            On Error GoTo 0
            cnDest.Open
         End If
      End If
   End If
         
   On Error GoTo 0
   
   sTable = "tblAdmin"
   sTable = "tblSecurity_User"
   sTable = "LU_sec_UserType"
   sTable = "tblDataSource"
   sTable = "LU_UserSet"
   sTable = "Well_Table"
   sTable = "tblSidetrack"
   
   sTxtHistory = ""
   txtHistory.Text = sTxtHistory
   
dtStart = Now
 sTxtHistory = "Started " & dtStart & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory

Set rsTables = New ADODB.Recordset
sSQL = "SELECT * FROM sysobjects "
sSQL = sSQL & " WHERE type='U' "
'tbl_Unit_Conversions
'sSQL = sSQL & " AND (name='tblMLGasData'" ''tbl_Unit_Conversions'"  ' 'Well_Table' "
'sSQL = sSQL & "   OR name='Cuttings_Description_Header_Table' "
'sSQL = sSQL & "   OR name='Wireline_Pressure_Gradient_Table' "
'sSQL = sSQL & "   ) "


sSQL = sSQL & " ORDER BY sysobjects.name "

rsTables.Open sSQL, cnSQL

If rsTables.State <> adStateClosed Then
 Do While Not rsTables.EOF
   
   
   sTable = rsTables.Fields(0).Value
   sORATable = rsTables.Fields(0).Value
   
   If sTable = "Cuttings_Description_Header_Table" And bDestOracle Then
      sORATable = "CuttingsDescriptionHeaderTable"
   End If
   If sTable = "Wireline_Pressure_Gradient_Table" And bDestOracle Then
      sORATable = "WirelinePressureGradientTable"
   End If
   
   lblTable.Caption = sTable
   lNumRecs = 0
   lblNumRecs.Caption = CStr(lNumRecs)
   
   DoEvents
   
   Set rsSQL = New ADODB.Recordset
   rsSQL.Open "SELECT * FROM " & sTable, cnSQL
   
   On Error Resume Next
   cnDest.Execute "DROP TABLE " & sORATable
   If Err.Number <> 0 Then
      'If Err.Number = -2147217900 Then
      '   'MsgBox Err.Number & ": " & Err.Description
      '   sTxtHistory = "Did not create TABLE " & UCase(sTable) & " - " & Err.Description & vbCrLf & sTxtHistory
      '   txtHistory.Text = sTxtHistory
      '   GoTo NextTable
      'Else
      If Err.Number <> -2147217865 Then
         MsgBox "Drop Table" & vbCrLf & vbCrLf & Err.Number & ": " & Err.Description
      End If
   End If
   On Error GoTo 0
   'cnORA.Execute "DELETE FROM " & sTable
   
   If sTable = "dtproperties" Or sTable = "MSsubscription_properties" Or sTable = "x_cdsymb" Then
      GoTo NextTable
   End If
   
   If rsSQL.State <> adStateClosed Then
      
      'Create Table
      ReDim sBoolDefs(0)
      
      If bDestOracle Then
         sCreateSQL = "CREATE TABLE " & UCase(sORATable) & " ("
      Else
         sCreateSQL = "CREATE TABLE [" & sORATable & "] ("
      End If
      
      For lVar = 0 To (rsSQL.Fields.Count - 1)
         If lVar > 0 Then
            sCreateSQL = sCreateSQL & ","
         End If
         
         If sORATable = "Survey_Data_Table" And rsSQL.Fields(lVar).Name = "Comment" And bDestOracle Then
            sCreateSQL = sCreateSQL & UCase("Comments")
         Else
            If bDestOracle Then
               sCreateSQL = sCreateSQL & UCase(rsSQL.Fields(lVar).Name)
            Else
               sCreateSQL = sCreateSQL & " [" & rsSQL.Fields(lVar).Name & "] "
            End If
         End If
         
         Select Case rsSQL.Fields(lVar).Type
            Case adGUID       'uniqueidentifier (72)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " NUMBER(32) "
               ElseIf bDestMSAccess Then
                  sCreateSQL = sCreateSQL & " UNIQUEIDENTIFIER " '" Replication ID "
               Else
                  sCreateSQL = sCreateSQL & " UNIQUEIDENTIFIER "
               End If
            
            Case adVarWChar   'nvarchar (202)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " VARCHAR2(" & rsSQL.Fields(lVar).DefinedSize & ") "
               Else
                  If bDestMSAccess Then
                     sCreateSQL = sCreateSQL & " VARCHAR("
                     If rsSQL.Fields(lVar).DefinedSize > 255 Then
                        sCreateSQL = sCreateSQL & "255"
                     Else
                        sCreateSQL = sCreateSQL & rsSQL.Fields(lVar).DefinedSize
                     End If
                     sCreateSQL = sCreateSQL & ") "
                  Else
                     sCreateSQL = sCreateSQL & " NVARCHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
                  End If
               End If
            
            Case adDouble     'float (5)
               sCreateSQL = sCreateSQL & " FLOAT "
            
            Case adInteger    'integer (3)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " NUMBER(10) "
               Else
                  sCreateSQL = sCreateSQL & " INTEGER "
               End If
            
            Case adDBTimeStamp     'datetime (135)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " DATE "
               Else
                  sCreateSQL = sCreateSQL & " DATETIME "
               End If
               
            Case adLongVarWChar   'ntext (203)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " CLOB "
               Else
                  sCreateSQL = sCreateSQL & " NTEXT "
               End If
               
            Case adBoolean        'bit (11)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " NUMBER(1) "
               Else
                  sCreateSQL = sCreateSQL & " BIT "
               End If
               
               ReDim Preserve sBoolDefs(UBound(sBoolDefs) + 1)
               If bDestOracle Then
                  sBoolDefs(UBound(sBoolDefs)) = UCase(rsSQL.Fields(lVar).Name)
               Else
                  sBoolDefs(UBound(sBoolDefs)) = rsSQL.Fields(lVar).Name
               End If
               
            Case adWChar          'nchar (130)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " CHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
               Else
                  If bDestMSAccess Then
                     sCreateSQL = sCreateSQL & " CHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
                  Else
                     sCreateSQL = sCreateSQL & " NCHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
                  End If
               End If
               
            Case adCurrency       'money (6)
               If bDestOracle Then
                  sCreateSQL = sCreateSQL & " NUMBER(19,4) "
               Else
                  sCreateSQL = sCreateSQL & " MONEY "
               End If
               
            Case Else
               If rsSQL.Fields(lVar).Type = adChar Then  'char 129
                  sCreateSQL = sCreateSQL & " CHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
               ElseIf rsSQL.Fields(lVar).Type = adBinary Then   'timestamp 128
                  If bDestOracle Then
                     sCreateSQL = sCreateSQL & " NUMBER "
                  Else
                     sCreateSQL = sCreateSQL & " TIMESTAMP "
                  End If
               ElseIf rsSQL.Fields(lVar).Type = adSmallInt Then   'smallint 2
                  If bDestOracle Then
                     sCreateSQL = sCreateSQL & " NUMBER(6) "
                  Else
                     sCreateSQL = sCreateSQL & " SMALLINT "
                  End If
               ElseIf rsSQL.Fields(lVar).Type = adUnsignedTinyInt Then    'tinyint 17
                  If bDestOracle Then
                     sCreateSQL = sCreateSQL & " NUMBER(6) "
                     MsgBox "Unknown type " & rsSQL.Fields(lVar).Type
                  Else
                     sCreateSQL = sCreateSQL & " TINYINT "
                  End If
               ElseIf rsSQL.Fields(lVar).Type = adVarChar Then    'varchar 200
                  sCreateSQL = sCreateSQL & " VARCHAR(" & rsSQL.Fields(lVar).DefinedSize & ") "
               ElseIf rsSQL.Fields(lVar).Type = adLongVarBinary Then     'image 205
                  If bDestOracle Then
                     sCreateSQL = sCreateSQL & " BLOB "
                  Else
                     sCreateSQL = sCreateSQL & " IMAGE "
                  End If
               ElseIf rsSQL.Fields(lVar).Type = adSingle Then      'real 4
                  If bDestOracle Then
                     sCreateSQL = sCreateSQL & " FLOAT "
                  Else
                     sCreateSQL = sCreateSQL & " REAL "
                  End If
               Else
                  MsgBox "Unknown type " & rsSQL.Fields(lVar).Type
               End If
         End Select
         
         If (rsSQL.Fields(lVar).Attributes And adFldMayBeNull) Or (rsSQL.Fields(lVar).Attributes And adFldIsNullable) Then
            sCreateSQL = sCreateSQL & " NULL " & vbCr
         Else
            sCreateSQL = sCreateSQL & " NOT NULL "
            
            If rsSQL.Fields(lVar).Type = adBoolean Then
               If Not bDestOracle Then
                  sCreateSQL = sCreateSQL & " DEFAULT 0"
               End If
            End If
            
            sCreateSQL = sCreateSQL & vbCr
         End If
      Next
      
      sCreateSQL = sCreateSQL & ")"
      
      On Error Resume Next
      cnDest.Execute sCreateSQL
      If Err.Number <> 0 Then
         If Err.Number = -2147217900 Then
            'MsgBox Err.Number & ": " & Err.Description
            sTxtHistory = "Did not create TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         Else
            sTxtHistory = "Did not create TABLE " & UCase(sORATable) & " - " & Err.Description & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
            GoTo NextTable
         End If
      End If
      On Error GoTo 0
      
      sTxtHistory = "Created TABLE " & UCase(sORATable) & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
      
      'sCreateSQL = "ALTER TABLE WELL_TABLE ADD CONSTRAINT DF_Well_Table_ArchiveFlag DEFAULT (0) FOR ARCHIVEFLAG"
      For lVar = 1 To UBound(sBoolDefs)
         If bDestOracle Then
            sCreateSQL = "ALTER TABLE " & UCase(sORATable) & " MODIFY (" & sBoolDefs(lVar) & " DEFAULT 0)"
            cnDest.Execute sCreateSQL
            sTxtHistory = "     Created DEFAULT " & UCase(sBoolDefs(lVar)) & vbCrLf & sTxtHistory
            txtHistory.Text = sTxtHistory
         Else
         '   sCreateSQL = "ALTER TABLE " & sORATable & " ADD CONSTRAINT " & Left$("DF_" & Trim$(sORATable) & "_" & Trim$(sBoolDefs(lVar)), 32) & " DEFAULT (0) FOR " & sBoolDefs(lVar)
         '   cnDest.Execute sCreateSQL
         End If
      
      Next
      
      Set rsDest = New ADODB.Recordset
      'rsORA.Open "WELL_TABLE", cnORA, adOpenDynamic, adLockOptimistic, adCmdTable
      sSQL = "SELECT * FROM " & sORATable
      'sSQL = "SELECT DataSourceID,Geological_Summary FROM " & sTable
      rsDest.Open sSQL, cnDest, adOpenDynamic, adLockOptimistic
      'rsORA.Open sSQL, cnORA, adOpenForwardOnly ', adLockOptimistic
      
      'Copy data
      Do While Not rsSQL.EOF
         
         lNumRecs = lNumRecs + 1
         If (lNumRecs Mod 50) = 0 Then
            lblNumRecs.Caption = CStr(lNumRecs)
            DoEvents
         End If
         ReDim sCLOBDefs(0)
         
         rsDest.AddNew
         
         For lVar = 0 To (rsSQL.Fields.Count - 1)
            If Not IsNull(rsSQL.Fields(lVar).Value) Or (rsSQL.Fields(lVar).Type = adLongVarWChar) Then
               If rsSQL.Fields(lVar).Type = adGUID Then
                  lVal = 0
                  sGuid = rsSQL.Fields(lVar).Value
                  
                  If bDestOracle Then
                     sGuid = RemoveFromStr(sGuid, "{")   'Remove "}"
                     sGuid = RemoveFromStr(sGuid, "}")   'Remove "}"
                     sGuid = RemoveFromStr(sGuid, "-")   'Remove "-"
                     
                     arByte = GUID2ByteArray(sGuid)
                     CopyMemory lVal, arByte(0), 4
                     'CopyMemory arByte(0), lVal, 4
                     
                     rsDest.Fields(rsSQL.Fields(lVar).Name).Value = lVal  'CLng(GUID2ByteArray("EB77739CB17D11D5A285000039DC3080"))
                  Else
                     rsDest.Fields(rsSQL.Fields(lVar).Name).Value = sGuid
                  End If
               Else
                  If rsSQL.Fields(lVar).Type = adLongVarWChar Then
                     'Stop
                     ReDim Preserve sCLOBDefs(UBound(sCLOBDefs) + 1)
                     sCLOBDefs(UBound(sCLOBDefs)) = rsDest.Fields(lVar).Name
                     'rsORA.Fields(lVar).AppendChunk Null
                     'rsORA(lVar).AppendChunk Null
                     'rsORA.Fields(lVar).AppendChunk rsSQL.Fields(lVar).Value
                     'rsORA.Fields(lVar).Value = ""
                     'rsORA.Fields(lvar).GetChunk
                  Else
                  'If Not IsNull(rsSQL.Fields(lVar).Value) Then
                     On Error Resume Next
                     If rsSQL.Fields(lVar).Name = "Comment" And sORATable = "Survey_Data_Table" And bDestOracle Then
                        rsDest.Fields("Comments").Value = rsSQL.Fields(lVar).Value
                     ElseIf rsSQL.Fields(lVar).Name = "SeqNo" And sORATable = "BitRunData" Then
                        If bDestOracle Then
                           rsDest.Fields(rsSQL.Fields(lVar).Name).Value = 0
                        Else
                        End If
                     Else
                        rsDest.Fields(rsSQL.Fields(lVar).Name).Value = rsSQL.Fields(lVar).Value
                     End If
                     If Err.Number <> 0 Then
                        'If rsSQL.Fields(lVar).Type <> adBinary Then
                           MsgBox Err.Number & ": " & Err.Description
                        'End If
                     End If
                     On Error GoTo 0
                  End If
               End If
            End If
         Next
         
         
         rsDest.Update
         
         For lVar = 1 To UBound(sCLOBDefs)
            rsDest.Fields(sCLOBDefs(lVar)).AppendChunk Null
            If sCLOBDefs(lVar) = "Comments" And sORATable = "Survey_Data_Table" Then
               If Not IsNull(rsSQL.Fields("Comment").Value) Then
                  rsDest.Fields(sCLOBDefs(lVar)).AppendChunk rsSQL.Fields("Comment").Value
               End If
            Else
               If Not IsNull(rsSQL.Fields(sCLOBDefs(lVar)).Value) Then
                  rsDest.Fields(sCLOBDefs(lVar)).AppendChunk rsSQL.Fields(sCLOBDefs(lVar)).Value
               End If
            End If
            rsDest.Update
         Next
         
         ReDim sCLOBDefs(0)
         'rsORA.CancelUpdate
'         rsORA.UpdateBatch
         
         rsSQL.MoveNext
      Loop

      lblNumRecs.Caption = CStr(lNumRecs)
      DoEvents
   
      sTxtHistory = "     Added " & CStr(lNumRecs) & " Record(s)" & vbCrLf & sTxtHistory
      txtHistory.Text = sTxtHistory
   
   End If

NextTable:
   rsTables.MoveNext
   DoEvents
   On Error GoTo 0
 Loop
 
 dtEnd = Now
 
 sTxtHistory = "Started " & dtStart & ", Ended " & dtEnd & vbCrLf & sTxtHistory
 txtHistory.Text = sTxtHistory
 
End If


   'Shut down
   '==========
   If Not (rsTables Is Nothing) Then
      If rsTables.State <> adStateClosed Then
         rsTables.Close
      End If
      Set rsTables = Nothing
   End If
   
   If Not (cnSQL Is Nothing) Then
      If cnSQL.State <> adStateClosed Then
         cnSQL.Close
      End If
      Set cnSQL = Nothing
   End If
   
   If Not (cnDest Is Nothing) Then
      If cnDest.State <> adStateClosed Then
         cnDest.Close
      End If
      Set cnDest = Nothing
   End If
   
   If Not (rsSQL Is Nothing) Then
      If rsSQL.State <> adStateClosed Then
         rsSQL.Close
      End If
      Set rsSQL = Nothing
   End If


   EnableControls True
End Sub


Private Sub EnableControls(ByVal bEnable As Boolean)
Dim oCtrl As VB.Control
   
   For Each oCtrl In Me.Controls
      If TypeName(oCtrl) = "CommandButton" Or TypeName(oCtrl) = "Frame" Or TypeName(oCtrl) = "OptionButton" Then
         oCtrl.Enabled = bEnable
      End If
   Next
   Me.Enabled = bEnable
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Load()
   sSQLConServer = "TOSHIBA"
   sSQLConDB = "RWEB5"
   
   txtSrcServer.Text = sSQLConServer
   txtSrcDatabase.Text = sSQLConDB
End Sub


Private Sub txtSrcDatabase_Change()
   sSQLConDB = txtSrcDatabase.Text
End Sub


Private Sub txtSrcServer_Change()
   sSQLConServer = txtSrcServer.Text
End Sub
