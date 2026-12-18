VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewFilter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : ViewFilter
'Abstract       : Encapsulate filtering
'Author         : Dany Irawan
'Created        : June 03, 2005
'Dependency     : ViewTableField class
'Modifications  :
'

Option Explicit

Private mvarFilter As ViewTableField
Private mvarOperator As Integer
Private mvarValue As String

Public Property Let Value(ByVal Value As Variant)
    mvarValue = Value
End Property

Public Property Get Value() As Variant
    Value = mvarValue
End Property

Public Property Let Operator(ByVal Value As Integer)
    mvarOperator = Value
End Property

Public Property Get Operator() As Integer
    Operator = mvarOperator
End Property

Public Property Set Filter(ByVal Value As ViewTableField)
    Set mvarFilter = Value
End Property

Public Property Let Filter(ByVal Value As ViewTableField)
    Set mvarFilter = Value
End Property

Public Property Get Filter() As ViewTableField
    Set Filter = mvarFilter
End Property

Public Sub Terminate()
    mvarFilter.Terminate
End Sub

Private Sub Class_Terminate()
    Set mvarFilter = Nothing
End Sub
