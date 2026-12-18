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
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarDataField As String 'local copy
Private mvarDisplayName As String 'local copy
Private mvarIsDepth As Boolean 'local copy
Private mvarIsTran As Boolean


Public Property Let IsDepth(ByVal vData As Boolean)
    mvarIsDepth = vData
End Property
Public Property Get IsDepth() As Boolean
    IsDepth = mvarIsDepth
End Property


Public Property Let DisplayName(ByVal vData As String)
    mvarDisplayName = vData
End Property
Public Property Get DisplayName() As String
    DisplayName = mvarDisplayName
End Property


Public Property Let DataField(ByVal vData As String)
    mvarDataField = vData
End Property
Public Property Get DataField() As String
    DataField = mvarDataField
End Property


Public Property Let IsTran(ByVal vData As Boolean)
    mvarIsTran = vData
End Property
Public Property Get IsTran() As Boolean
    IsTran = mvarIsTran
End Property

