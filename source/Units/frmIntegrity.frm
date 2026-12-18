VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmIntegrity 
   Caption         =   "Data Integrity Check"
   ClientHeight    =   7905
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5265
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmIntegrity.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7905
   ScaleWidth      =   5265
   StartUpPosition =   2  'CenterScreen
   Begin MSFlexGridLib.MSFlexGrid lstNew 
      Height          =   1905
      Left            =   150
      TabIndex        =   8
      Top             =   540
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   3360
      _Version        =   393216
      FixedCols       =   0
      AllowBigSelection=   0   'False
      ScrollBars      =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "OK"
      Height          =   405
      Left            =   4110
      TabIndex        =   3
      Top             =   7440
      Width           =   795
   End
   Begin VB.Frame Frame1 
      Caption         =   "Options"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   150
      TabIndex        =   2
      Top             =   6420
      Width           =   4905
      Begin VB.OptionButton optLeave 
         Caption         =   "Leave"
         Height          =   225
         Left            =   300
         TabIndex        =   5
         Top             =   540
         Width           =   1455
      End
      Begin VB.OptionButton optUpdate 
         Caption         =   "Add new fields, delete obsolete"
         Height          =   225
         Left            =   300
         TabIndex        =   4
         Top             =   240
         Width           =   2895
      End
   End
   Begin MSFlexGridLib.MSFlexGrid lstUnmatched 
      Height          =   1905
      Left            =   90
      TabIndex        =   9
      Top             =   3420
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   3360
      _Version        =   393216
      FixedCols       =   0
      AllowBigSelection=   0   'False
      ScrollBars      =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblStatus 
      Caption         =   "lbStatus"
      Height          =   405
      Left            =   1080
      TabIndex        =   7
      Top             =   5910
      Width           =   4035
   End
   Begin VB.Label Label3 
      Caption         =   "Status:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   210
      TabIndex        =   6
      Top             =   5910
      Width           =   705
   End
   Begin VB.Label Label2 
      Caption         =   "Obsolete Fields"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   90
      TabIndex        =   1
      Top             =   3030
      Width           =   2115
   End
   Begin VB.Label Label1 
      Caption         =   "New Fields"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   150
      Width           =   2205
   End
End
Attribute VB_Name = "frmIntegrity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rs_Tables As ADODB.Recordset
Dim cn As ADODB.Connection
Public iResult As Integer  '1=leave; 2=update






Private Sub cmdClose_Click()
  Dim i As Long
  
  On Error GoTo err_handler
  
  If optUpdate = True Then
    cn.Open
    
    If lstUnmatched.Rows > 1 Then
      For i = 1 To lstUnmatched.Rows - 1
        rs_Tables.Filter = "[TableName]='" & lstUnmatched.TextMatrix(i, 0) & "'" _
              & " AND [FieldName]='" & lstUnmatched.TextMatrix(i, 1) & "'"
        If rs_Tables.RecordCount > 0 Then
          cn.BeginTrans
          cn.Execute "Delete from tbl_Unit_Conversions where " _
            & "[TableName]='" & lstUnmatched.TextMatrix(i, 0) & "'" _
            & " AND [FieldName]='" & lstUnmatched.TextMatrix(i, 1) & "'"
          cn.CommitTrans
        End If
      Next
    End If
    If lstNew.Rows > 1 Then
      For i = 1 To lstNew.Rows - 1
        cn.BeginTrans
        cn.Execute "Insert into tbl_Unit_Conversions " _
          & "(TableName,FieldName,Unit_Cat_Id)" _
          & " Values('" & lstNew.TextMatrix(i, 0) & "', '" _
          & lstNew.TextMatrix(i, 1) & "', 0)"
        cn.CommitTrans
      Next
    End If
    
    cn.Close
    iResult = 2
  Else
    iResult = 1
  End If
    
  Hide
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click"
  Resume Next 'exit_sub
  
End Sub

Private Sub Form_Load()
  
  Dim cat1 As ADOX.Catalog
  Dim tbl1 As ADOX.Table
  Dim col1 As ADOX.Column
  Dim nRow As Long
  Dim nItem As Long
  Dim i As Long
  Dim iResult As Long
  Dim jResult As Long
  Dim ssql As String
  Dim logfile As String
  Dim myvar As Variant
  
  
  
  Dim worktables As XArrayDB
  
  On Error GoTo err_handler
  
  Screen.MousePointer = vbHourglass
  
  Set worktables = New XArrayDB
  worktables.ReDim 1, 0, 0, 1
  
  Set cat1 = New ADOX.Catalog
  Set cn = frmSetCategoryUnits.cnn
  cn.Open
  Set cat1.ActiveConnection = cn
  
  
  ssql = "SELECT " _
    & "tbl_Unit_Conversions.TableName, " _
    & "tbl_Unit_Conversions.FieldName, " _
    & "tbl_Unit_Conversions.InternalUnits_Id, " _
    & "tbl_Unit_Conversions.MetricUnits_Id, " _
    & "tbl_Unit_Conversions.ImperialUnits_Id, " _
    & "tbl_Unit_Conversions.API_Units_Id, " _
    & "tbl_Unit_Conversions.CustomUnits_Id, " _
    & "tbl_Unit_Conversions.Unit_Cat_Id, " _
    & "tbl_Unit_Conversions.HasNoUnits " _
    & "FROM tbl_Unit_Conversions " _
    & "ORDER BY TableName, FieldName"
  
  Set rs_Tables = New ADODB.Recordset
  rs_Tables.CursorLocation = adUseClient
  rs_Tables.Open ssql, frmSetCategoryUnits.cnn, _
    adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_Tables.ActiveConnection = Nothing
  rs_Tables.Properties("Update Criteria") = adCriteriaKey
  
  
  
  lstNew.Clear
  lstUnmatched.Clear
  
  lstNew.ColWidth(0) = lstNew.Width / 2
  lstNew.ColWidth(1) = lstNew.Width - lstNew.ColWidth(0)
  lstUnmatched.ColWidth(0) = lstNew.ColWidth(0)
  lstUnmatched.ColWidth(1) = lstNew.ColWidth(1)
  lstNew.TextMatrix(0, 0) = "Table Name"
  lstUnmatched.TextMatrix(0, 0) = "Table Name"
  lstNew.TextMatrix(0, 1) = "Field Name"
  lstUnmatched.TextMatrix(0, 1) = "Field Name"
  
  lstNew.Rows = 1
  lstUnmatched.Rows = 1
  
  
  
' Retrieve table names, and columns containing numeric data
  nRow = 0
  nItem = 0
  
  For Each tbl1 In cat1.Tables
    If tbl1.Type = "TABLE" Then
       For Each col1 In tbl1.Columns
            
         If ColumnTypeIsNumeric(col1.Type) Then
            nRow = nRow + 1
            worktables.AppendRows 1
            worktables(nRow, 0) = tbl1.Name
            worktables(nRow, 1) = col1.Name
            
       '    do we already have this field?
            rs_Tables.Filter = "[TableName]='" & tbl1.Name & "'" _
              & " AND [FieldName]='" & col1.Name & "'"
              
            If rs_Tables.RecordCount = 0 Then
       '      no - display in new list
              lstNew.AddItem tbl1.Name _
              & vbTab & col1.Name
              nItem = nItem + 1
            End If
            
         End If
       Next col1
    End If
  Next tbl1
  
  Set cat1 = Nothing
  Set tbl1 = Nothing
  

' Now see which tables and columns dont match (obsolete)
  worktables.QuickSort 1, nRow, 0, XORDER_ASCEND, XTYPE_STRING, _
    1, XORDER_ASCEND, XTYPE_STRING
  If rs_Tables.RecordCount > 0 Then
    rs_Tables.Filter = ""
    rs_Tables.MoveFirst
  End If
  nItem = 0
  Do While Not rs_Tables.EOF
    myvar = rs_Tables!TableName
    iResult = worktables.Find(1, 0, myvar)
    If iResult < 1 Then
      lstUnmatched.AddItem rs_Tables!TableName _
      & vbTab & rs_Tables!FieldName
      nItem = nItem + 1
    Else
      myvar = rs_Tables!FieldName
      jResult = worktables.Find(iResult, 1, myvar)
      If jResult < 1 Then
        lstUnmatched.AddItem rs_Tables!TableName _
        & vbTab & rs_Tables!FieldName
        nItem = nItem + 1
      Else
        If worktables(jResult, 0) <> rs_Tables!TableName Then
          lstUnmatched.AddItem rs_Tables!TableName _
          & vbTab & rs_Tables!FieldName
          nItem = nItem + 1
        End If
      End If
    End If
    rs_Tables.MoveNext
  Loop
  
  Set worktables = Nothing
  
  
  cn.Close
  Screen.MousePointer = vbNormal
  
  
  If lstNew.Rows = 1 And lstUnmatched.Rows = 1 Then
    lblStatus.Caption = _
       "Units Conversion table is up to date."
    optUpdate.Enabled = False
    optLeave.Enabled = True
    optLeave.Value = True
  Else
    lblStatus.Caption = _
      "Units Conversion table needs updating."
    optUpdate.Value = True
    optUpdate.Enabled = True
    optLeave.Enabled = True
  End If

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
  
  
End Sub


Private Function ColumnTypeIsNumeric(intType As Integer) As Boolean

    Select Case intType
        Case adBigInt
            ColumnTypeIsNumeric = True
        Case adCurrency
            ColumnTypeIsNumeric = True
        Case adInteger
            ColumnTypeIsNumeric = True
        Case adDecimal
            ColumnTypeIsNumeric = True
        Case adDouble
            ColumnTypeIsNumeric = True
        Case adNumeric
            ColumnTypeIsNumeric = True
        Case adSingle
            ColumnTypeIsNumeric = True
        Case adTinyInt
            ColumnTypeIsNumeric = True
        Case adSmallInt
            ColumnTypeIsNumeric = True
        Case adUnsignedBigInt
            ColumnTypeIsNumeric = True
        Case adUnsignedSmallInt
            ColumnTypeIsNumeric = True
        Case adUnsignedTinyInt
            ColumnTypeIsNumeric = True
        Case adVarNumeric
            ColumnTypeIsNumeric = True
        Case Else
            ColumnTypeIsNumeric = False
    End Select

End Function

Private Function ColumnType(intType As Integer) As String

    Select Case intType
        Case adVarWChar
            ColumnType = "adVarWChar"
        Case adCurrency
            ColumnType = "adCurrency"
        Case adInteger
            ColumnType = "adInteger"
        Case adDate
            ColumnType = "adDate"
        Case adWChar
            ColumnType = "adWChar"
        Case adLongVarWChar
            ColumnType = "adLongVarWChar"
        Case adLongVarBinary
            ColumnType = "adLongVarBinary"
        Case adBoolean
            ColumnType = "adBoolean"
        Case adSmallInt
            ColumnType = "adSmallInt"
        Case Else
            ColumnType = CStr(intType)
    End Select

End Function

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Tables.Close
  Set rs_Tables = Nothing
End Sub
