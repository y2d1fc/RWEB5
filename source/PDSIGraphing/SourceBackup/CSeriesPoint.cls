VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSeriesPoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarX As Double
Private mvarY As Double
Private mvarKey As Variant
Private mvarIsNew As Boolean
Private mvarDeleted As Boolean
Private mvarRecID As String


Public Property Let Key(ByVal vData As Variant)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Key = 5
    mvarKey = vData
End Property


Public Property Set Key(ByVal vData As Variant)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Key = Form1
    Set mvarKey = vData
End Property
Public Property Get Key() As Variant
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Key
    If IsObject(mvarKey) Then
        Set Key = mvarKey
    Else
        Key = mvarKey
    End If
End Property


Public Property Let Y(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Y = 5
    mvarY = vData
End Property
Public Property Get Y() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Y
    Y = mvarY
End Property


Public Property Let X(ByVal vData As Double)
    mvarX = vData
End Property
Public Property Get X() As Double
    X = mvarX
End Property


Public Property Let IsNew(ByVal vData As Boolean)
    mvarIsNew = vData
End Property
Public Property Get IsNew() As Boolean
    IsNew = mvarIsNew
End Property


Public Property Let Deleted(ByVal vData As Boolean)
    mvarDeleted = vData
End Property
Public Property Get Deleted() As Boolean
    Deleted = mvarDeleted
End Property


Public Property Let RecID(ByVal vData As String)
    mvarRecID = vData
End Property
Public Property Get RecID() As String
    RecID = mvarRecID
End Property


Private Sub Class_Initialize()
   mvarX = 0
   mvarY = 0
   mvarIsNew = True
   mvarDeleted = False
   mvarRecID = ""
End Sub
