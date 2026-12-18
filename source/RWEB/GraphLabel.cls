VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGraphLabel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarVisible As Boolean 'local copy
Private mvarCaption As String 'local copy
Private mvarTop As Single 'local copy
Private mvarHeight As Single 'local copy
Private mvarWide As Single 'local copy
Private mvarLeftx As Single 'local copy
Private mvarFont As CFont 'local copy


Public Property Set Font(ByVal vData As CFont)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Font = Form1
    Set mvarFont = vData
End Property
Public Property Get Font() As CFont
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Font
    Set Font = mvarFont
End Property


Public Property Let Leftx(ByVal vData As Single)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Leftx = 5
    mvarLeftx = vData
End Property
Public Property Get Leftx() As Single
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Leftx
    Leftx = mvarLeftx
End Property


Public Property Let Wide(ByVal vData As Single)
    mvarWide = vData
End Property
Public Property Get Wide() As Single
    Wide = mvarWide
End Property


Public Property Let Height(ByVal vData As Single)
    mvarHeight = vData
End Property
Public Property Get Height() As Single
    Height = mvarHeight
End Property


Public Property Let Top(ByVal vData As Single)
    mvarTop = vData
End Property
Public Property Get Top() As Single
    Top = mvarTop
End Property


Public Property Let Caption(ByVal vData As String)
    mvarCaption = vData
End Property
Public Property Get Caption() As String
    Caption = mvarCaption
End Property


Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property


Private Sub Class_Initialize()
   Set mvarFont = New CFont
   mvarVisible = True
End Sub

Private Sub Class_Terminate()
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub
