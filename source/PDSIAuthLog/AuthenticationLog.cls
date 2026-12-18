VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "AuthenticationLog"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Sub CreateAuthLogRecord(ByVal targetFolder As String, ByVal rwebUsername As String)
    gTargetFolder = targetFolder
    gRWebUserName = rwebUsername
    AgileModule.CreateAuthLogRecord
End Sub

Public Sub CloseAuthLogRecords(ByVal targetFolder As String, ByVal rwebUsername As String)
    gTargetFolder = targetFolder
    gRWebUserName = rwebUsername
    AgileModule.CloseAuthLogRecords
End Sub

