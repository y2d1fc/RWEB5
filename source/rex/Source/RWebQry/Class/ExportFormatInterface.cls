VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportFormatInterface"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Property Get EOF() As Boolean
    
End Property

Public Sub Init(ByVal Reader As ExportReader, ByVal View As View, ByVal IsHeader As Boolean, IsUnit As Boolean)

End Sub

Public Function ReadLine() As String
    
End Function

Public Property Get RecommendedExtension() As String

End Property


