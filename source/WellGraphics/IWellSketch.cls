VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IWellSketch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Property Let GasVisible(value As Boolean)
End Property

Public Property Let MLGasVisible(value As Boolean)
End Property

Public Property Let CurrentWellId(value As String)
End Property

Public Property Let CurrentHoleId(value As String)
End Property

Public Property Let CurrentUserSet(value As String)
End Property

Public Property Let CurrentDataSource(value As String)
End Property

Public Property Let CurrentDisplayUnit(value As String)
End Property

Public Property Let CurrentUserName(value As String)
End Property

Public Sub DrawWell(HoleId As String, ConnectionString As String)
End Sub

Public Sub CopyToClipboard()
End Sub

Public Sub Refresh()
End Sub

Public Property Let Visible(value As Boolean)
End Property

Public Property Get Visible() As Boolean
End Property

Public Property Let Top(value As Single)
End Property

Public Property Get Top() As Single
End Property

Public Property Let Left(value As Single)
End Property

Public Property Get Left() As Single
End Property

Public Property Let Height(value As Single)
End Property

Public Property Get Height() As Single
End Property

Public Property Let Width(value As Single)
End Property

Public Property Get Width() As Single
End Property

