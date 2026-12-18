VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormationTopsLogGenerator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private enmDepthType As DepthType
'

Private Property Let ILogGenerator_DepthType(ByVal RHS As DepthType)

End Property

Private Property Get ILogGenerator_DepthType() As DepthType

End Property

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Clear log
    
    'Get data
    
    'Draw log
    
End Sub
