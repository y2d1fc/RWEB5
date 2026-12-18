VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarBold As Boolean 'local copy
Private mvarItalic As Boolean 'local copy
Private mvarFontName As String 'local copy
Private mvarStrikethru As Boolean
Private mvarUnderline As Boolean
Private mvarSize As Single 'local copy
Private mvarColor As Long 'local copy


Public Property Let Color(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Color = 5
    mvarColor = vData
End Property
Public Property Get Color() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Color
    Color = mvarColor
End Property


Public Property Let Size(ByVal vData As Single)
    mvarSize = vData
End Property
Public Property Get Size() As Single
    Size = mvarSize
End Property


Public Property Let FontName(ByVal vData As String)
    mvarFontName = vData
End Property
Public Property Get FontName() As String
    FontName = mvarFontName
End Property


Public Property Let Italic(ByVal vData As Boolean)
    mvarItalic = vData
End Property
Public Property Get Italic() As Boolean
    Italic = mvarItalic
End Property


Public Property Let Bold(ByVal vData As Boolean)
    mvarBold = vData
End Property
Public Property Get Bold() As Boolean
    Bold = mvarBold
End Property


Public Property Let Strikethru(ByVal vData As Boolean)
    mvarStrikethru = vData
End Property
Public Property Get Strikethru() As Boolean
    Strikethru = mvarStrikethru
End Property


Public Property Let Underline(ByVal vData As Boolean)
    mvarUnderline = vData
End Property
Public Property Get Underline() As Boolean
    Underline = mvarUnderline
End Property


Private Sub Class_Initialize()
   mvarBold = False
   mvarItalic = False
   mvarStrikethru = False
   mvarUnderline = False
   mvarColor = vbButtonText
   mvarSize = 8
   mvarFontName = "Arial"
End Sub
