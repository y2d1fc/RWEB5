VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewSort"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : ViewSort
'Abstract       : Encapsulate sorting for query/export
'Author         : Dany Irawan
'Created        : June 03, 2005
'Dependency     : ViewTableField class
'Modifications  :
'

Option Explicit

Private mvarSequence As Integer
Private mvarSortField As ViewTableField
Private mvarIsAscending As Boolean

Public Property Let IsAscending(ByVal Value As Boolean)
    mvarIsAscending = Value
End Property

Public Property Get IsAscending() As Boolean
    IsAscending = mvarIsAscending
End Property

Public Property Set SortField(ByVal Value As ViewTableField)
    Set mvarSortField = Value
End Property

Public Property Let SortField(ByVal Value As ViewTableField)
    Set mvarSortField = Value
End Property

Public Property Get SortField() As ViewTableField
    Set SortField = mvarSortField
End Property

Public Property Let Sequence(ByVal Value As Integer)
    mvarSequence = Value
End Property

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Private Sub Class_Initialize()
'
End Sub

Private Sub Class_Terminate()
    Set mvarSortField = Nothing
End Sub

Public Sub Terminate()
    mvarSortField.Terminate
End Sub
