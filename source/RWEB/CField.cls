VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CField"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarName As String          'RECORDSET FIELD name
Private mvarSequence As Boolean     'RECORDSET FIELD Sequence
Private mvarCaption As String       'The column heading
Private mvarVisible As Boolean      'Visible field or not
Private mvarWidth As Single         'Width of field in grid
Private mvarAllowBlank As Boolean   'Allow Blank?
Private mvarMaxLen As Integer       'Maximum length in characters
Private mvarList As String          'Item list for dropdown or SQL for building dropdown
Private mvarDataType As FieldType   'Type of data (used by maintenance lookup form)
Private mvarDependantField As String 'Field Name of item in collection of dependant column that needs to be rebuilt when this field value changes
Private mvarParentField As String   'Field Name of Item in collection that current field is dependant on
Private mvarWhereVariable As String 'Substitute this variables' value into "(x)" in SQL string
Private mvarProperties As Integer   'Fraser added new properties, etc to handle generic grids
                                    'C_PROPERTY_NONE = 0, C_PROPERTY_UOM = 1
                                    'C_PROPERTY_SQL = 2 , C_PROPERTY_BOOL_LIST = 4
                                    'C_PROPERTY_LONGTEXT = 8
Private mvarMerge As Boolean
Private mvarColIndex As Integer     'corresponding COlumn Index of field in Grid


Public Property Let WhereVariable(ByVal vData As String)
    mvarWhereVariable = vData
End Property

Public Property Get WhereVariable() As String
    WhereVariable = mvarWhereVariable
End Property

Public Property Let Name(ByVal vData As String)
    mvarName = vData
End Property

Public Property Get Name() As String
    Name = mvarName
End Property


Public Property Let Caption(ByVal vData As String)
    mvarCaption = vData
End Property

Public Property Get Caption() As String
    Caption = mvarCaption
End Property

Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property

Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property

Public Property Let Width(ByVal vData As Single)
    mvarWidth = vData
End Property

Public Property Get Width() As Single
    Width = mvarWidth
End Property

Public Property Let AllowBlank(ByVal vData As Boolean)
    mvarAllowBlank = vData
End Property

Public Property Get AllowBlank() As Boolean
    AllowBlank = mvarAllowBlank
End Property

Public Property Let MaxLen(ByVal vData As Integer)
    mvarMaxLen = vData
End Property

Public Property Get MaxLen() As Integer
    MaxLen = mvarMaxLen
End Property

Public Property Let DependantField(ByVal vData As String)
    mvarDependantField = vData
End Property

Public Property Get DependantField() As String
    DependantField = mvarDependantField
End Property

Public Property Let ParentField(ByVal vData As String)
    mvarParentField = vData
End Property

Public Property Get ParentField() As String
    ParentField = mvarParentField
End Property

Public Property Let Sequence(ByVal vData As Integer)
    mvarSequence = vData
End Property

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Public Property Let List(ByVal vData As String)
    mvarList = vData
End Property

Public Property Get List() As String
    List = mvarList
End Property

Public Property Let DispDataType(ByVal vData As FieldType)
    mvarDataType = vData
End Property

Public Property Get DispDataType() As FieldType
    DispDataType = mvarDataType
End Property

Public Property Let Properties(ByVal vData As Integer)
    mvarProperties = vData
End Property

Public Property Get Properties() As Integer
    Properties = mvarProperties
End Property

Public Property Let ColIndex(ByVal vData As Integer)
    mvarColIndex = vData
End Property

Public Property Get ColIndex() As Integer
    ColIndex = mvarColIndex
End Property

Public Property Let Merge(ByVal vData As Boolean)
    mvarMerge = vData
End Property

Public Property Get Merge() As Boolean
    Merge = mvarMerge
End Property

Private Sub Class_Initialize()
    Properties = 0
    MaxLen = -1
    Sequence = False
    List = ""
    DispDataType = ftString
    AllowBlank = True
    mvarDependantField = 0
End Sub
