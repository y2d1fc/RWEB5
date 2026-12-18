VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TextBoxHelper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


Private Const GWL_WNDPROC = -4

Public Event VerticalScroll(ByVal ScrollRequest As Long)
Private mvarTextBox As RichTextBox
Private mvarPreviousHandler As Long

Public Sub Init(ByRef TextBox As RichTextBox)
    
    Set objTextBox = Me
    Set mvarTextBox = TextBox
    mvarPreviousHandler = SetWindowLong(mvarTextBox.hwnd, GWL_WNDPROC, AddressOf WndProc)
            
End Sub

Public Property Get PreviousHandler() As Long
    PreviousHandler = mvarPreviousHandler
End Property

Friend Sub RaiseScrollEvent(ByVal ScrollRequest As Long)
    RaiseEvent VerticalScroll(ScrollRequest)
End Sub

Private Sub Class_Terminate()
    SetWindowLong mvarTextBox.hwnd, GWL_WNDPROC, mvarPreviousHandler
End Sub

