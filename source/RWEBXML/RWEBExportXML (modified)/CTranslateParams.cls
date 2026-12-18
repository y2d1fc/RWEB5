VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CTranslateParams"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mTranslateID As String
Private mObsoleteID As String       ' <-- use this as key?
Private mTranslateName As String    ' Lookup name
Private mKey As String


Public Property Let Key(ByVal vData As String)
    mKey = vData
End Property
Public Property Get Key() As String
    Key = mKey
End Property

Public Property Let ObsoleteID(ByVal vData As String)
    mObsoleteID = vData
End Property
Public Property Get ObsoleteID() As String
    ObsoleteID = mObsoleteID
End Property

Public Property Let TranslateID(ByVal vData As String)
    mTranslateID = vData
End Property
Public Property Get TranslateID() As String
    TranslateID = mTranslateID
End Property

Public Property Let TranslateName(ByVal vData As String)
    mTranslateName = vData
End Property
Public Property Get TranslateName() As String
    TranslateName = mTranslateName
End Property

Private Sub Class_Initialize()
   mTranslateID = ""
   mObsoleteID = ""
   mTranslateName = ""
   mKey = ""
End Sub
