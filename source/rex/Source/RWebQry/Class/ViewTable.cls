VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : ViewTable
'Abstract       : Encapsulate table involved in the template
'Author         : Dany Irawan
'Created        : June 03, 2005
'Dependency     : ViewField
'Modifications  :

Option Explicit

Private Const ERROR_BASE As Long = 2100000

Private mvarTableID As String
Private mvarSequence As Integer
Private mvarSQLTableName As String
Private mvarTableAlias As String
Private mvarIsWellSelector As Boolean
Private mvarKeyField As String
Private mvarAliasField As String

Private mvarViewTableFields As Collection

'Abstract   : Class initialization
Public Sub Init(ByVal ViewTableFields As Collection)

    Const ERROR_SOURCE As String = "ViewTable.Init"
    
    'ViewTableField collection could not be set more than once
    'If Not (mvarViewTableFields Is Nothing) Then
    '    Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Collection of fields is already exist."
    'End If
    
    'check the type of each object in collection
    Dim obj As Object
    For Each obj In ViewTableFields
        If Not (TypeOf obj Is ViewTableField) Then
            Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "Unable to initialize View, expected ViewTableField but " & TypeName(obj) & " is found."
        End If
    Next obj
    
    'assign to our local collection
    Set mvarViewTableFields = ViewTableFields
    
End Sub

Public Function GetViewTableFields() As Collection
    
    'define new collection
    Dim objCol As Collection
    Set objCol = New Collection
    
    'for each field in collection, add it to new collection
    Dim objViewTableField As ViewTableField, strKey As String
    For Each objViewTableField In mvarViewTableFields
        
        strKey = objViewTableField.SQLFieldName
        objCol.Add objViewTableField, strKey
        
    Next objViewTableField
    
    'return new collection to caller
    Set GetViewTableFields = objCol
    
End Function

Public Property Let TableID(ByVal Value As String)
    mvarTableID = Value
End Property

Public Property Get TableID() As String
    TableID = mvarTableID
End Property

Public Property Let AliasField(ByVal Value As String)
    mvarAliasField = Value
End Property

Public Property Get AliasField() As String
    AliasField = mvarAliasField
End Property

Public Property Let KeyField(ByVal Value As String)
    mvarKeyField = Value
End Property

Public Property Get KeyField() As String
    KeyField = mvarKeyField
End Property

Public Property Let IsWellSelector(ByVal Value As Boolean)
    mvarIsWellSelector = Value
End Property

Public Property Get IsWellSelector() As Boolean
    IsWellSelector = mvarIsWellSelector
End Property

Public Property Let TableAlias(ByVal Value As String)
    mvarTableAlias = Value
End Property

Public Property Get TableAlias() As String
    TableAlias = mvarTableAlias
End Property

Public Property Let SQLTableName(ByVal Value As String)
    mvarSQLTableName = Value
End Property

Public Property Get SQLTableName() As String
    SQLTableName = mvarSQLTableName
End Property

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Public Property Let Sequence(ByVal Value As Integer)
    mvarSequence = Value
End Property

Private Sub Class_Initialize()
    Set mvarViewTableFields = New Collection
End Sub

Private Sub Class_Terminate()
    Set mvarViewTableFields = Nothing
End Sub

Public Sub Terminate()
    
    Dim i As Integer
    For i = 1 To mvarViewTableFields.Count
        mvarViewTableFields(i).Terminate
    Next i
    
End Sub
