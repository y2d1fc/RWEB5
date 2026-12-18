VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFieldDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarDataName As String
Private mvarFriendlyName As String
Private mvarMapColumnNo As Long
Private mvarIsDate As Boolean
Private mvarIsText As Boolean
Private mvarMaxTextLen As Long
Private mvarHasUOM As Boolean
Private mvarIsBoolean As Boolean
Private mvarUnitName As String
Private mvarAltUnitName As String
Private mvarHeading As String
Private mvarIsMandatory As Boolean


Public Property Let DataName(ByVal vData As String)
    mvarDataName = vData
End Property
Public Property Get DataName() As String
    DataName = mvarDataName
End Property

Public Property Let FriendlyName(ByVal vData As String)
    mvarFriendlyName = vData
End Property
Public Property Get FriendlyName() As String
    FriendlyName = mvarFriendlyName
End Property

Public Property Let MapColumnNo(ByVal vData As Long)
    mvarMapColumnNo = vData
End Property
Public Property Get MapColumnNo() As Long
    MapColumnNo = mvarMapColumnNo
End Property

Public Property Let IsDate(ByVal vData As Boolean)
    mvarIsDate = vData
End Property
Public Property Get IsDate() As Boolean
    IsDate = mvarIsDate
End Property

Public Property Let IsText(ByVal vData As Boolean)
    mvarIsText = vData
End Property
Public Property Get IsText() As Boolean
    IsText = mvarIsText
End Property

Public Property Let HasUOM(ByVal vData As Boolean)
    mvarHasUOM = vData
End Property
Public Property Get HasUOM() As Boolean
    HasUOM = mvarHasUOM
End Property

Public Property Let MaxTextLen(ByVal vData As Long)
    mvarMaxTextLen = vData
End Property
Public Property Get MaxTextLen() As Long
    MaxTextLen = mvarMaxTextLen
End Property

Public Property Let IsBoolean(ByVal vData As Boolean)
    mvarIsBoolean = vData
End Property
Public Property Get IsBoolean() As Boolean
    IsBoolean = mvarIsBoolean
End Property


Public Property Let UnitName(ByVal vData As String)
    mvarUnitName = vData
End Property
Public Property Get UnitName() As String
    UnitName = mvarUnitName
End Property

Public Property Let AltUnitName(ByVal vData As String)
    mvarAltUnitName = vData
End Property
Public Property Get AltUnitName() As String
    AltUnitName = mvarAltUnitName
End Property

Public Property Let Heading(ByVal vData As String)
   mvarHeading = vData
End Property
Public Property Get Heading() As String
    Heading = mvarHeading
End Property


Public Property Let IsMandatory(ByVal vData As Boolean)
    mvarIsMandatory = vData
End Property
Public Property Get IsMandatory() As Boolean
    IsMandatory = mvarIsMandatory
End Property

Private Sub Class_Initialize()
   mvarIsMandatory = False
End Sub
