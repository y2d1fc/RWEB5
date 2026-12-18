VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewField"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"ViewTableField"

'Class          : ViewField
'Abstract       : Encapsulate selected ViewTableField
'Author         : Dany Irawan
'Created        : June 03, 2005
'Dependency     : ViewTableField class
'Modifications  :
'

'EAN, 15 Jan 2016

Option Explicit

Private mvarSequence As Integer
Private mvarFieldAlias As String
Private mvarViewTableField As ViewTableField
Private mvarMaxLength As Integer
Private mvarUnit As Integer
Private mvarUnitName As String
Private mvarFormatString As String
Private mvarStartInNewLine As Boolean
Private mvarViewTable As ViewTable
Private mvarSuppressDuplicate As Boolean
'EAN, 15 Jan 2016
Private mvarShowUnit As Boolean

'EAN, 15 Jan 2016
Public Property Let ShowUnit(ByVal Value As Boolean)
    mvarShowUnit = Value
End Property

Public Property Get ShowUnit() As Boolean
    ShowUnit = mvarShowUnit
End Property

Public Property Let StartInNewLine(ByVal Value As Boolean)
    mvarStartInNewLine = Value
End Property

Public Property Get StartInNewLine() As Boolean
    StartInNewLine = mvarStartInNewLine
End Property

Public Property Let FormatString(ByVal Value As String)
    mvarFormatString = Value
End Property

Public Property Get FormatString() As String
    FormatString = mvarFormatString
End Property

Public Property Let Unit(ByVal Value As Integer)
    mvarUnit = Value
End Property

Public Property Get Unit() As Integer
    Unit = mvarUnit
End Property

Public Property Let UnitName(ByVal Value As String)
    mvarUnitName = Value
End Property

Public Property Get UnitName() As String
    UnitName = Trim$(mvarUnitName)
End Property

Public Property Let MaxLength(ByVal Value As Integer)
    mvarMaxLength = Value
End Property

Public Property Get MaxLength() As Integer
    MaxLength = mvarMaxLength
End Property

Public Property Set ViewTableField(ByVal Value As ViewTableField)
    Set mvarViewTableField = Value
End Property

Public Property Let ViewTableField(ByVal Value As ViewTableField)
    Set mvarViewTableField = Value
    'mvarSuppressDuplicate = mvarViewTableField.Table.IsWellSelector
End Property

Public Property Get ViewTableField() As ViewTableField
    Set ViewTableField = mvarViewTableField
End Property

Public Property Let FieldAlias(ByVal Value As String)
    mvarFieldAlias = Value
End Property

Public Property Get FieldAlias() As String
    FieldAlias = mvarFieldAlias
End Property

Public Property Let Sequence(ByVal Value As Integer)
    mvarSequence = Value
End Property

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Public Property Let ViewTable(ByVal Value As ViewTable)
    Set mvarViewTable = Value
End Property

Public Property Get ViewTable() As ViewTable
    Set ViewTable = mvarViewTable
End Property

Public Property Get SuppressDuplicate() As Boolean
    SuppressDuplicate = mvarSuppressDuplicate
End Property

Public Property Let SuppressDuplicate(ByVal Value As Boolean)
    mvarSuppressDuplicate = Value
End Property

Public Function Clone() As ViewField
    
    Dim objViewField As ViewField
    Set objViewField = New ViewField
    
    With objViewField
        .Sequence = mvarSequence
        .FieldAlias = mvarFieldAlias
        .FormatString = mvarFormatString
        .MaxLength = mvarMaxLength
        .StartInNewLine = mvarStartInNewLine
        .SuppressDuplicate = mvarSuppressDuplicate
        .UnitName = mvarUnitName
        'EAN, 15 Jan 2015
        .ShowUnit = mvarShowUnit
        .ViewTable = mvarViewTable
        .ViewTableField = mvarViewTableField
    End With
    
    Set Clone = objViewField
    
End Function

Private Sub Class_Initialize()
    'initialize as has no unit
    mvarUnit = -1
    mvarMaxLength = 0
    mvarFormatString = STRING_DEFAULT
    
End Sub

Public Sub Terminate()
    mvarViewTableField.Terminate
End Sub

Private Sub Class_Terminate()
    Set mvarViewTableField = Nothing
End Sub
