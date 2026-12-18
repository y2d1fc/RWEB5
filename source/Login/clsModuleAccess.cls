VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsModuleAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'TODO: Implements IsDirty

Option Explicit

Private mstrID As String
Private mstrWellID As String
Private mobjModule As clsModule
Private mblnReadAccess As Boolean
Private mblnWriteAccess As Boolean
Private mblnIsDirty As Boolean
'

Public Property Get ID() As String
    ID = mstrID
End Property

Public Property Let ID(ByVal Value As String)
    mstrID = Value
End Property

Public Property Get WellID() As String
    WellID = mstrWellID
End Property

Public Property Let WellID(ByVal Value As String)
    mstrWellID = Value
End Property

Public Property Get Module() As clsModule
    Set Module = mobjModule
End Property

Public Property Set Module(ByRef Value As clsModule)
    Set mobjModule = Value
End Property

Public Property Get ReadAccess() As Boolean
    ReadAccess = mblnReadAccess
End Property

Public Property Let ReadAccess(ByVal Value As Boolean)
    
    mblnReadAccess = Value
    If Not mblnReadAccess Then
        mblnWriteAccess = mblnReadAccess
    End If
    
End Property

Public Property Get WriteAccess() As Boolean
    WriteAccess = mblnWriteAccess
End Property

Public Property Let WriteAccess(ByVal Value As Boolean)

    mblnWriteAccess = Value
    If mblnWriteAccess Then
        mblnReadAccess = True
    End If
    
End Property

'TODO:
Public Function IsDirty() As Boolean
    IsDirty = True
End Function
