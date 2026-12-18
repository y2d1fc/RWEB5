VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewTableField"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : ViewTableField
'Abstract       : Encapsulate fields contain in tables
'Author         : Dany Irawan
'Created        : June 03, 2005
'Dependency     : ViewTable
'Modifications  :
'

Option Explicit

Public Enum DataTypeEnum
    DataTypeString = 1
    DataTypeInteger = 2
    DataTypeDecimal = 3
    DataTypeDate = 4
    DataTypeFloatingPoint = 5
    DataTypeBoolean = 6
    DataTypeGUID = 7
    DataTypeLongString = 8
    DataTypeOther = 9
End Enum

Private mvarUnitGroup As Integer
Private mvarDataType As DataTypeEnum
Private mvarFieldAlias As String
Private mvarSQLFieldName As String
Private mvarLookUpTable As String
Private mvarFormatString As String
Private mvarTable As ViewTable
Private mvarDefaultSequence As Integer
Private mvarSequence As Integer
Private mvarDefaultUnit As String
Private mvarFieldGroup As String
Private mvarFieldID As String
Private mvarIsNoQuery As Boolean

Private mvarUnits() As String

Public Sub Init(ByVal Units As Variant)
    mvarUnits = Units
End Sub

Public Function GetViewUnits() As String()
    GetViewUnits = mvarUnits
End Function

Public Property Let FieldID(ByVal Value As String)
    mvarFieldID = Value
End Property

Public Property Get FieldID() As String
    FieldID = mvarFieldID
End Property

Public Property Let UnitGroup(ByVal Value As Integer)
    mvarUnitGroup = Value
End Property

Public Property Get UnitGroup() As Integer
    UnitGroup = mvarUnitGroup
End Property

Public Property Let DataType(ByVal Value As DataTypeEnum)
    mvarDataType = Value
End Property

Public Property Get DataType() As DataTypeEnum
    DataType = mvarDataType
End Property

Public Property Let FieldAlias(ByVal Value As String)
    mvarFieldAlias = Value
End Property

Public Property Get FieldAlias() As String
    FieldAlias = mvarFieldAlias
End Property

Public Property Let SQLFieldName(ByVal Value As String)
    mvarSQLFieldName = Value
End Property

Public Property Get SQLFieldName() As String
    SQLFieldName = mvarSQLFieldName
End Property

Public Property Let FormatString(ByVal Value As String)
    mvarFormatString = Value
End Property

Public Property Get FormatString() As String
    FormatString = mvarFormatString
End Property

Public Property Let Table(ByVal Value As ViewTable)
    Set mvarTable = Value
End Property

Public Property Get Table() As ViewTable
    Set Table = mvarTable
End Property

Public Property Let DefaultSequence(ByVal Value As Integer)
    mvarDefaultSequence = Value
End Property

Public Property Get DefaultSequence() As Integer
    DefaultSequence = mvarDefaultSequence
End Property

Public Property Let Sequence(ByVal Value As Integer)
    mvarSequence = Value
End Property

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Public Property Let DefaultUnit(ByVal Value As String)
    mvarDefaultUnit = Value
End Property

Public Property Get DefaultUnit() As String
    DefaultUnit = mvarDefaultUnit
End Property

Public Property Let IsNoQuery(ByVal Value As Boolean)
    mvarIsNoQuery = Value
End Property

Public Property Get IsNoQuery() As Boolean
    IsNoQuery = mvarIsNoQuery
End Property

Public Property Let FieldGroup(ByVal Value As String)
    mvarFieldGroup = Value
End Property

Public Property Get FieldGroup() As String
    FieldGroup = mvarFieldGroup
End Property

Public Sub Terminate()
    Set mvarTable = Nothing
End Sub
