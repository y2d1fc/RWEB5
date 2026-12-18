VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ADORecordset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private adr As ADODB.Recordset
Private conn As ADOConnection

Private Sub Class_Initialize()
    Set adr = New ADODB.Recordset
End Sub

Private Sub Class_Terminate()
    Set adr = Nothing
End Sub

Public Property Set ActiveConnection(value)
    Set conn = value
    Set adr.ActiveConnection = conn.Connection
End Property

Public Property Get ActiveConnection()
    Set ActiveConnection = conn
End Property

Public Property Get RecordCount() As Long
    RecordCount = adr.RecordCount
End Property

Public Property Get BOF() As Boolean
    BOF = adr.BOF
End Property

Public Property Get EOF() As Boolean
    EOF = adr.EOF
End Property

Public Sub Find(Criteria As String, Optional SkipRecords As Long, _
    Optional SearchDirection As SearchDirectionEnum = adSearchForward, Optional Start)
    adr.Find Criteria, SkipRecords, SearchDirection, Start
End Sub


Public Sub OpenRecordset(Optional Source, Optional ActiveConnection As ADOConnection, _
    Optional CursorType As CursorTypeEnum = adOpenUnspecified, _
       Optional LockType As LockTypeEnum = adLockUnspecified, _
       Optional Options As Long = -1)
       
    Dim adc As ADOConnection
    Set adc = ActiveConnection
    
    adr.Open Source, adc.Connection, CursorType, LockType, Options
End Sub

Public Sub MoveFirst()
    adr.MoveFirst
End Sub

Public Sub MoveNext()
    adr.MoveNext
End Sub

Public Sub MovePrevious()
    adr.MovePrevious
End Sub

Public Sub MoveLast()
    adr.MoveLast
End Sub
