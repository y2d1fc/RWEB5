VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ADOConnection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

'proxy class for adodb.connection

Private adc As ADODB.Connection

Public Property Let ConnectionString(value As String)
    adc.ConnectionString = value
End Property

Public Property Get ConnectionString() As String
    ConnectionString = adc.ConnectionString
End Property

Public Property Get Connection()
    Set Connection = adc
End Property

'Public Property Let State(value As ObjectStateEnum)
'    adc.State = value
'End Property

Public Property Get State() As ObjectStateEnum
    State = adc.State
End Property

'Public Property Set Properties(value As Variant)
'    adc.Properties = value
'End Property

Public Property Get Properties(Index) As Property
    Set Properties = adc.Properties(Index)
End Property

Public Property Let CursorLocation(value As Variant)
    adc.CursorLocation = value
End Property

Public Property Get CursorLocation() As Variant
    CursorLocation = adc.CursorLocation
End Property


Public Sub OpenConnection(Optional ConnectionString As String, _
    Optional UserID As String, Optional Password As String, _
    Optional Options As Long = -1)
    adc.Open ConnectionString, UserID, Password, Options
End Sub
    
Public Sub CloseConnection()
    adc.Close
End Sub


Private Sub Class_Initialize()
    Set adc = New ADODB.Connection
End Sub

Private Sub Class_Terminate()
    Set adc = Nothing
End Sub
