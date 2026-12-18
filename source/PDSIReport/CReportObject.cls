VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CReportObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"CLayers"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarHeadingCaption As String 'local copy
Private mvarWidthPct As Single 'local copy
Private mvarShowHeading As Boolean 'local copy
Private mvarCLayers As CLayers
Private mvarKey As String


Public Property Get CLayers() As CLayers
    If mvarCLayers Is Nothing Then
        Set mvarCLayers = New CLayers
    End If

    Set CLayers = mvarCLayers
End Property


Public Property Set CLayers(vData As CLayers)
    Set mvarCLayers = vData
End Property
Private Sub Class_Terminate()
    Set mvarCLayers = Nothing
End Sub


Public Property Let Key(ByVal vData As String)
    mvarKey = vData
End Property
Public Property Get Key() As String
    Key = mvarKey
End Property


Public Property Let WidthPct(ByVal vData As Single)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.WidthPct = 5
    mvarWidthPct = vData
End Property
Public Property Get WidthPct() As Single
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.WidthPct
    WidthPct = mvarWidthPct
End Property



Public Property Let HeadingCaption(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.HeadingCaption = 5
    mvarHeadingCaption = vData
End Property
Public Property Get HeadingCaption() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.HeadingCaption
   HeadingCaption = mvarHeadingCaption
End Property



Public Property Let ShowHeading(ByVal vData As Boolean)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.HeadingCaption = 5
    mvarShowHeading = vData
End Property
Public Property Get ShowHeading() As Boolean
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.HeadingCaption
   ShowHeading = mvarShowHeading
End Property




