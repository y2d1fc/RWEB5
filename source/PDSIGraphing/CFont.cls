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
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_HelpID = 2002
Attribute VB_Description = "Describes a Font object."
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit
' ##MODULE_SUMMARY Describes a Font object.

Private mvarBold As Boolean
Private mvarItalic As Boolean
Private mvarFontName As String
Private mvarStrikethru As Boolean
Private mvarUnderline As Boolean
Private mvarSize As Single
Private mvarColor As Long


' ##SUMMARY Gets or sets a value that indicates the color for the <STRONG>CFont<STRONG>object.
' ##RETURNS A Long containing the font color.
' ##REMARKS Default value is <STRONG>vbButtonText<STRONG>.
Public Property Get Color() As Long
Attribute Color.VB_Description = "The font color.  "
Attribute Color.VB_HelpID = 2004
    Color = mvarColor
End Property
Public Property Let Color(ByVal vData As Long)
    mvarColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the size of the font for the <STRONG>CFont<STRONG>object.
' ##RETURNS A Single containing the font size.
' ##REMARKS Default value is <STRONG>8<STRONG>.
Public Property Get Size() As Single
Attribute Size.VB_Description = "The font size.  "
Attribute Size.VB_HelpID = 2006
    Size = mvarSize
End Property
Public Property Let Size(ByVal vData As Single)
    mvarSize = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the name of the font for the <STRONG>CFont<STRONG>object.
' ##RETURNS A String containing the font name.
' ##REMARKS Default value is <STRONG>Arial<STRONG>.
Public Property Get FontName() As String
Attribute FontName.VB_Description = "The font name.  "
Attribute FontName.VB_HelpID = 2008
    FontName = mvarFontName
End Property
Public Property Let FontName(ByVal vData As String)
   On Error Resume Next
    mvarFontName = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the italic style of the font for the <STRONG>CFont<STRONG>object.
' ##RETURNS A Boolean indicating the font Italic setting.
' ##REMARKS Default value is <STRONG>False<STRONG>.
Public Property Get Italic() As Boolean
Attribute Italic.VB_Description = "The font italic setting.  "
Attribute Italic.VB_HelpID = 2010
    Italic = mvarItalic
End Property
Public Property Let Italic(ByVal vData As Boolean)
    mvarItalic = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the bold style of the font for the <STRONG>CFont<STRONG>object.
' ##RETURNS A Boolean indicating the font Bold setting.
' ##REMARKS Default value is <STRONG>False<STRONG>.
Public Property Get Bold() As Boolean
Attribute Bold.VB_Description = "The font bold setting.  "
Attribute Bold.VB_HelpID = 2012
    Bold = mvarBold
End Property
Public Property Let Bold(ByVal vData As Boolean)
    mvarBold = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the strikethru style of the font for the <STRONG>CFont<STRONG>object.
' ##RETURNS A Boolean indicating the font strikethru setting.
' ##REMARKS Default value is <STRONG>False<STRONG>.
Public Property Get Strikethru() As Boolean
Attribute Strikethru.VB_Description = "The font strikethru setting.  "
Attribute Strikethru.VB_HelpID = 2014
    Strikethru = mvarStrikethru
End Property
Public Property Let Strikethru(ByVal vData As Boolean)
    mvarStrikethru = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the underline style of the font for the <STRONG>CFont<STRONG>object.
' ##RETURNS A Boolean indicating the font underline setting.
' ##REMARKS Default value is <STRONG>False<STRONG>.
Public Property Get Underline() As Boolean
Attribute Underline.VB_Description = "The font underline setting.  "
Attribute Underline.VB_HelpID = 2016
    Underline = mvarUnderline
End Property
Public Property Let Underline(ByVal vData As Boolean)
    mvarUnderline = vData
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
