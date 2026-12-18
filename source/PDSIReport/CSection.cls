VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarSectionName As String
Private mvarStartNewPage As Boolean
Private mvarOrientationLandscape As Boolean
Private mvarMarginTop As Single
Private mvarMarginLeft As Single
Private mvarMarginBottom As Single
Private mvarMarginRight As Single
Private mvarUnit As Integer
'0 - Centimeters
'1 - Inches

Public Property Let OrientationLandscape(ByVal vData As Boolean)
    mvarOrientationLandscape = vData
End Property
Public Property Get OrientationLandscape() As Boolean
    OrientationLandscape = mvarOrientationLandscape
End Property


Public Property Let StartNewPage(ByVal vData As Boolean)
    mvarStartNewPage = vData
End Property
Public Property Get StartNewPage() As Boolean
    StartNewPage = mvarStartNewPage
End Property


Public Property Let SectionName(ByVal vData As String)
    mvarSectionName = vData
End Property
Public Property Get SectionName() As String
    SectionName = mvarSectionName
End Property


Public Property Let MarginTop(ByVal vData As Single)
    mvarMarginTop = vData
End Property
Public Property Get MarginTop() As Single
    MarginTop = mvarMarginTop
End Property


Public Property Let MarginLeft(ByVal vData As Single)
    mvarMarginLeft = vData
End Property
Public Property Get MarginLeft() As Single
    MarginLeft = mvarMarginLeft
End Property


Public Property Let MarginBottom(ByVal vData As Single)
    mvarMarginBottom = vData
End Property
Public Property Get MarginBottom() As Single
    MarginBottom = mvarMarginBottom
End Property


Public Property Let MarginRight(ByVal vData As Single)
   mvarMarginRight = vData
End Property
Public Property Get MarginRight() As Single
    MarginRight = mvarMarginRight
End Property


Public Property Let Unit(ByVal vData As Integer)
   mvarUnit = vData
End Property
Public Property Get Unit() As Integer
    Unit = mvarUnit
End Property



