VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CComponent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarComponentName As String 'local copy
Private mvarWidthPct As Long 'local copy
Private mvarKey As String

Private mvarKeepWithPrevious As Boolean

Public Property Let WidthPct(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.WidthPct = 5
    mvarWidthPct = vData
End Property
Public Property Get WidthPct() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.WidthPct
    WidthPct = mvarWidthPct
End Property


Public Property Let ComponentName(ByVal vData As String)
    mvarComponentName = vData
End Property
Public Property Get ComponentName() As String
    ComponentName = mvarComponentName
End Property


Public Property Let Key(ByVal vData As String)
    mvarKey = vData
End Property
Public Property Get Key() As String
    Key = mvarKey
End Property

Public Property Let KeepWithPrevious(ByVal vData As Boolean)
    mvarKeepWithPrevious = vData
End Property
Public Property Get KeepWithPrevious() As Boolean
    KeepWithPrevious = mvarKeepWithPrevious
End Property




