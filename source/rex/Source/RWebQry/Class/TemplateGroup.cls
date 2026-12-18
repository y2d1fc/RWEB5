VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TemplateGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : TemplateGroup
'Abstract       : Encapsulate TemplateGroup
'Author         : Dany Irawan
'Created        : June 08, 2005
'Dependency     : -
'Modifications  :
'


Option Explicit

Private Const ERROR_BASE As Long = 1400000

Private mvarGroupID As String
Private mvarGroupName As String
Private mvarSequence As Integer
Private mvarParentGroupID As String
Private mvarParentGroup As TemplateGroup
Private mvarIsInternal As Boolean
Private mvarIsPrivate As Boolean
Private mvarUserID As String

Public Property Let GroupName(ByVal Value As String)
    mvarGroupName = Value
End Property

Public Property Get GroupName() As String
    GroupName = mvarGroupName
End Property

Public Property Let UserID(ByVal Value As String)
    mvarUserID = Value
End Property

Public Property Get UserID() As String
    UserID = mvarUserID
End Property

Public Property Let IsPrivate(ByVal Value As Boolean)
    mvarIsPrivate = Value
End Property

Public Property Get IsPrivate() As Boolean
    IsPrivate = mvarIsPrivate
End Property

Public Property Let IsInternal(ByVal Value As Boolean)
    mvarIsInternal = Value
End Property

Public Property Get IsInternal() As Boolean
    IsInternal = mvarIsInternal
End Property

Public Property Let ParentGroup(ByVal Value As TemplateGroup)
    Set mvarParentGroup = Value
End Property

Public Property Get ParentGroup() As TemplateGroup
    Set ParentGroup = mvarParentGroup
End Property

Public Property Let Sequence(ByVal Value As Integer)
    mvarSequence = Value
End Property

Public Property Get Sequence() As Integer
    Sequence = mvarSequence
End Property

Public Property Let GroupID(ByVal Value As String)
    mvarGroupID = Value
End Property

Public Property Get GroupID() As String
    GroupID = mvarGroupID
End Property

Public Property Let ParentGroupID(ByVal Value As String)
    mvarParentGroupID = Value
End Property

Public Property Get ParentGroupID() As String
    ParentGroupID = mvarParentGroupID
End Property


