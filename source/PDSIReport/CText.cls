VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarTextLabel As String 'local copy
Private mvarReportText As String 'local copy
Public Property Let ReportText(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ReportText = 5
    mvarReportText = vData
End Property


Public Property Get ReportText() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ReportText
    ReportText = mvarReportText
End Property



Public Property Let TextLabel(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TextLabel = 5
    mvarTextLabel = vData
End Property


Public Property Get TextLabel() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TextLabel
    TextLabel = mvarTextLabel
End Property



