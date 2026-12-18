VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewTableLink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Class          : ViewTableLink
'Abstract       : Store information about link between ViewTable objects
'Author         : Dany Irawan
'Created        : Sept. 22, 2005
'Dependency     : ViewTable
'Modifications  :
'

Option Explicit

Private mvarSequence As Integer
Private mvarLinkID As String
Private mvarPrimaryTable As ViewTable
Private mvarForeignTable As ViewTable
Private mvarPrimaryField As String
Private mvarForeignField As String
Private mvarPrimaryOuter As Boolean
Private mvarForeignOuter As Boolean
Private mvarIsIgnored As Boolean

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Public Property Let Sequence(ByVal Value As Integer)
    mvarSequence = Value
End Property

Public Property Get IsIgnored() As Boolean
    IsIgnored = mvarIsIgnored
End Property

Public Property Let IsIgnored(ByVal Value As Boolean)
    mvarIsIgnored = Value
End Property

Public Property Get LinkID() As String
    LinkID = mvarLinkID
End Property

Public Property Let LinkID(ByVal Value As String)
    mvarLinkID = Value
End Property

Public Property Get PrimaryTable() As ViewTable
    Set PrimaryTable = mvarPrimaryTable
End Property

Public Property Let PrimaryTable(ByVal Value As ViewTable)
    Set mvarPrimaryTable = Value
End Property

Public Property Set PrimaryTable(ByVal Value As ViewTable)
    Set mvarPrimaryTable = Value
End Property

Public Property Get ForeignTable() As ViewTable
    Set ForeignTable = mvarForeignTable
End Property

Public Property Let ForeignTable(ByVal Value As ViewTable)
    Set mvarForeignTable = Value
End Property

Public Property Set ForeignTable(ByVal Value As ViewTable)
    Set mvarForeignTable = Value
End Property

Public Property Get PrimaryField() As String
    PrimaryField = mvarPrimaryField
End Property

Public Property Let PrimaryField(ByVal Value As String)
    mvarPrimaryField = Value
End Property

Public Property Get ForeignField() As String
    ForeignField = mvarForeignField
End Property

Public Property Let ForeignField(ByVal Value As String)
    mvarForeignField = Value
End Property

Public Property Get PrimaryOuter() As Boolean
    PrimaryOuter = mvarPrimaryOuter
End Property

Public Property Let PrimaryOuter(ByVal Value As Boolean)
    mvarPrimaryOuter = Value
End Property

Public Property Get ForeignOuter() As Boolean
    ForeignOuter = mvarForeignOuter
End Property

Public Property Let ForeignOuter(ByVal Value As Boolean)
    mvarForeignOuter = Value
End Property

