VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFormationDepth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarActualMD As Double 'local copy
Private mvarFormationName As String 'local copy
Private mvarFTAuto As String 'local copy
Private mvarHoleID As String 'local copy
Public Property Let HoleID(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.HoleID = 5
    mvarHoleID = vData
End Property


Public Property Get HoleID() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.HoleID
    HoleID = mvarHoleID
End Property



Public Property Let FTAuto(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.FTAuto = 5
    mvarFTAuto = vData
End Property


Public Property Get FTAuto() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.FTAuto
    FTAuto = mvarFTAuto
End Property



Public Property Let FormationName(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.FormationName = 5
    mvarFormationName = vData
End Property


Public Property Get FormationName() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.FormationName
    FormationName = mvarFormationName
End Property



Public Property Let ActualMD(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ActualMD = 5
    mvarActualMD = vData
End Property


Public Property Get ActualMD() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ActualMD
    ActualMD = mvarActualMD
End Property



