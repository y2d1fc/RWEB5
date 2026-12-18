VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLayer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"CComponents"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarLayerName As String 'local copy
Private mvarCComponents As CComponents
'local variable(s) to hold property value(s)
Private mvarDesignHeight As Integer 'local copy


Public Property Get CComponents() As CComponents
    If mvarCComponents Is Nothing Then
        Set mvarCComponents = New CComponents
    End If


    Set CComponents = mvarCComponents
End Property


Public Property Set CComponents(vData As CComponents)
    Set mvarCComponents = vData
End Property
Private Sub Class_Terminate()
    Set mvarCComponents = Nothing
End Sub



Public Property Let LayerName(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.LayerName = 5
    mvarLayerName = vData
End Property


Public Property Get LayerName() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.LayerName
    LayerName = mvarLayerName
End Property


Public Property Let DesignHeight(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DesignHeight = 5
   mvarDesignHeight = vData
   If mvarDesignHeight < 1 Then
      mvarDesignHeight = 1
   End If
End Property
Public Property Get DesignHeight() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DesignHeight
   If mvarDesignHeight < 1 Then
      mvarDesignHeight = 1
   End If
   DesignHeight = mvarDesignHeight
End Property



