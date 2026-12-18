VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmDlgTable 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Table Properties"
   ClientHeight    =   6885
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13485
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgTable.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6885
   ScaleWidth      =   13485
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtRWebAlias 
      Height          =   315
      Left            =   2430
      MaxLength       =   50
      TabIndex        =   0
      Top             =   300
      Width           =   2925
   End
   Begin VB.ComboBox cboAliasField 
      Height          =   315
      Left            =   7680
      TabIndex        =   10
      Top             =   990
      Width           =   2925
   End
   Begin VB.ComboBox cboKeyField 
      Height          =   315
      Left            =   2430
      TabIndex        =   9
      Top             =   1020
      Width           =   2925
   End
   Begin VB.ComboBox cboTable 
      Height          =   315
      Left            =   2430
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   660
      Width           =   2925
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   12060
      TabIndex        =   3
      Top             =   6420
      Width           =   1185
   End
   Begin VB.CommandButton cmdGenerate 
      Caption         =   "&OK"
      Height          =   345
      Left            =   10710
      TabIndex        =   2
      Top             =   6420
      Width           =   1185
   End
   Begin TrueOleDBGrid60.TDBGrid tdgColumns 
      Height          =   4635
      Left            =   210
      OleObjectBlob   =   "frmDlgTable.frx":000C
      TabIndex        =   1
      Top             =   1560
      Width           =   13035
   End
   Begin VB.Label Label1 
      Caption         =   "Alias Field:"
      Height          =   255
      Index           =   4
      Left            =   5520
      TabIndex        =   8
      Top             =   1050
      Width           =   2115
   End
   Begin VB.Label Label1 
      Caption         =   "Key Field:"
      Height          =   255
      Index           =   2
      Left            =   270
      TabIndex        =   7
      Top             =   1050
      Width           =   2115
   End
   Begin VB.Label Label1 
      Caption         =   "R-Web Alias:"
      Height          =   255
      Index           =   1
      Left            =   270
      TabIndex        =   5
      Top             =   330
      Width           =   2115
   End
   Begin VB.Label Label1 
      Caption         =   "SQL Table Name:"
      Height          =   255
      Index           =   0
      Left            =   270
      TabIndex        =   4
      Top             =   690
      Width           =   2115
   End
End
Attribute VB_Name = "frmDlgTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String
Private mvarTable As ViewTable
Private objFields As Collection
Private mvarIsCancel As Boolean

Private blnIsUpdate As Boolean

Public Sub Init(ByRef Table As ViewTable)
    
    mvarIsCancel = True
    Set mvarTable = Table
    blnIsUpdate = (mvarTable.TableAlias <> "")
    If blnIsUpdate Then
        Set objFields = mvarTable.GetViewTableFields()
    End If
    
End Sub

Public Property Get IsCancel() As Boolean
    
    IsCancel = mvarIsCancel
    
End Property

Private Sub cboTable_Click()
    
    Dim strTableName As String
    strTableName = cboTable.Text
    If strTableName = mvarTable.SQLTableName Then
        ShowFieldForExistingAlias 'strTableName, mvarTable.TableAlias
        cboKeyField.Text = mvarTable.KeyField
        cboAliasField.Text = mvarTable.AliasField
    Else
        ShowFieldForNewAlias strTableName
    End If
                   
End Sub

Private Sub ShowFieldForExistingAlias()
    
    Dim objArr As XArrayDB
    Set objArr = New XArrayDB
    objArr.ReDim 0, objFields.Count - 1, 0, 5
    
    Dim objField As ViewTableField, i As Integer
    For Each objField In objFields
        With objField
            objArr.Value(i, 0) = .SQLFieldName
            objArr.Value(i, 1) = .FieldAlias
            objArr.Value(i, 2) = .DataType
            objArr.Value(i, 3) = .UnitGroup
            objArr.Value(i, 4) = .IsNoQuery
            objArr.Value(i, 5) = .FieldGroup
            cboKeyField.AddItem .SQLFieldName
            cboAliasField.AddItem .SQLFieldName
            i = i + 1
        End With
    Next objField
    
    tdgColumns.Array = objArr
    tdgColumns.ReBind

End Sub

'Private Sub ShowFieldForExistingAlias(ByVal TableName As String, ByVal TableAlias As String)
'
'    Dim adrFields As ADODB.Recordset, objArr As XArrayDB, i As Integer
'    Set adrFields = GetExistingFieldNames(SQLConnectionQuery, TableAlias)
'    Set objArr = New XArrayDB
'    objArr.ReDim 0, adrFields.RecordCount - 1, 0, 5
'
'    cboKeyField.Clear
'    cboAliasField.Clear
'
'    Do While Not adrFields.EOF
'
'        objArr.Value(i, 0) = CStr(adrFields("FIELD_NAME"))
'        objArr.Value(i, 1) = CStr(adrFields("FIELD_ALIAS"))
'        objArr.Value(i, 2) = GetRWebDataType(adrFields("FIELD_DATA_TYPE"))
'        objArr.Value(i, 3) = GetUnitGroup(SQLConnection, TableName, adrFields("FIELD_NAME"), SQLConnection)
'        objArr.Value(i, 4) = CStr(adrFields("FIELD_NO_QUERY"))
'        objArr.Value(i, 5) = CStr(adrFields("FIELD_GROUP") & "")
'
'        cboKeyField.AddItem CStr(adrFields("FIELD_NAME"))
'        cboAliasField.AddItem CStr(adrFields("FIELD_ALIAS"))
'
'        adrFields.MoveNext
'        i = i + 1
'    Loop
'
'    adrFields.Close
'    Set adrFields = Nothing
'
'    tdgColumns.Array = objArr
'    tdgColumns.ReBind
'
'End Sub

Private Sub ShowFieldForNewAlias(ByVal TableName As String)
            
    Dim FieldNames As Fields
    Set FieldNames = GetFieldNames(SQLConnection, TableName)
    
    Dim objArr As XArrayDB, i As Integer
    Set objArr = New XArrayDB
    objArr.ReDim 0, FieldNames.Count - 1, 0, 5
    
    cboKeyField.Clear
    cboAliasField.Clear
    
    Dim Field As ADODB.Field
    For i = 0 To FieldNames.Count - 1
        
        Set Field = FieldNames(i)
        objArr.Value(i, 0) = Field.Name
        objArr.Value(i, 1) = Replace(Field.Name, "_", " ")
        objArr.Value(i, 2) = GetRWebDataType(Field.Type)
        objArr.Value(i, 3) = GetUnitGroup(SQLConnection, TableName, Field.Name, SQLConnection)
        If Field.Type = adGUID Or Field.Type = adDBTimeStamp Or Field.Type = adBinary Then
            objArr.Value(i, 4) = True
        Else
            objArr.Value(i, 4) = False
        End If
        objArr.Value(i, 5) = ""
        
        cboKeyField.AddItem Field.Name
        cboAliasField.AddItem Field.Name
        
    Next i
    
    tdgColumns.Array = objArr
    tdgColumns.ReBind
    
End Sub

Private Sub cmdClose_Click()
    
    Unload Me
    
End Sub

Private Sub cmdGenerate_Click()
                
    With mvarTable
        .TableAlias = Trim$(txtRWebAlias.Text)
        .SQLTableName = cboTable.Text
        .KeyField = cboKeyField.Text
        .AliasField = cboAliasField.Text
        
    End With
            
    If blnIsUpdate Then
        mvarTable.Init objFields
        UpdateTableAndFieldNames mvarTable
        mvarTable.Init objFields
    Else
        Dim objArr As XArrayDB
        Set objArr = tdgColumns.Array
        GenerateTableAndFieldNames mvarTable, objArr
        Set objArr = Nothing
    End If
    
    mvarIsCancel = False
    Unload Me
    
End Sub

Private Sub Form_Load()
    
    ConstructDataGrid
    PopulateTableNames
    txtRWebAlias.Text = mvarTable.TableAlias
    If blnIsUpdate Then
        ShowFieldForExistingAlias
        Caption = Caption & " - " & mvarTable.TableAlias
    Else
        Caption = Caption & " - New Table"
    End If
    cboTable.ListIndex = GetComboBoxListIndexByValue(cboTable, mvarTable.SQLTableName)
    cboTable.Enabled = (Not blnIsUpdate)
    
End Sub

Private Sub ConstructDataGrid()
    
    With tdgColumns
        .Columns(4).ValueItems.Presentation = dbgCheckBox
        .Columns(4).Alignment = dbgCenter
    End With
    
End Sub

Private Sub PopulateTableNames()
    
    Dim adr As ADODB.Recordset
    Set adr = GetTableNames(SQLConnection)
    RecordsetToComboBox cboTable, adr
    adr.Close
    Set adr = Nothing
        
End Sub

Private Sub tdgColumns_AfterColUpdate(ByVal ColIndex As Integer)
    
    If blnIsUpdate Then
        Select Case ColIndex
            Case 1
                objFields(tdgColumns.Row + 1).FieldAlias = tdgColumns.Text
            Case 4
                objFields(tdgColumns.Row + 1).IsNoQuery = tdgColumns.Text
            Case 5
                objFields(tdgColumns.Row + 1).FieldGroup = tdgColumns.Text
        End Select
    End If
    
End Sub

Private Sub tdgColumns_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    
    If blnIsUpdate Then
                
    End If
    
End Sub

Private Function GetRWebDataType(DataType As ADODB.DataTypeEnum) As DataTypeEnum
    
    Select Case DataType
        Case adWChar, adChar, adVarWChar, adVarChar
            GetRWebDataType = DataTypeString
        Case adBigInt, adInteger, adSmallInt, adUnsignedTinyInt
            GetRWebDataType = DataTypeInteger
        Case adNumeric, adCurrency
            GetRWebDataType = DataTypeDecimal
        Case adDBTime, adDBTimeStamp, adDate, adDBDate, adDBTime
            GetRWebDataType = DataTypeDate
        Case adDouble, adSingle
            GetRWebDataType = DataTypeFloatingPoint
        Case adBoolean
            GetRWebDataType = DataTypeBoolean
        Case adGUID
            GetRWebDataType = DataTypeGUID
        Case adLongVarWChar
            GetRWebDataType = DataTypeLongString
        Case Else
            GetRWebDataType = DataTypeOther
    End Select
    
End Function
