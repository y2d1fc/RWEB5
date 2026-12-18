VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DragDrop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Public Event FilesDroped(ByRef FileNames() As String)

Private mvarDragHandler As Long
Private FileNames() As String
Private blnIsWorking As Boolean
Private Declare Sub DragAcceptFiles Lib "shell32.dll" (ByVal Hwnd As Long, ByVal fAccept As Long)
Private mvarPreviousHandler As Long
Private mvarFileCount As Integer
'

Public Sub Init(ByVal Hwnd As Long)
    
    If Not blnIsWorking Then
        mvarDragHandler = Hwnd
        StartDrag
    End If
    
End Sub

Friend Property Get PreviousHandler() As Long
    PreviousHandler = mvarPreviousHandler
End Property

Friend Sub AddInFileNames(Buffer As String)
    
    ReDim Preserve FileNames(0 To mvarFileCount)
    FileNames(mvarFileCount) = Buffer
    mvarFileCount = mvarFileCount + 1
    
End Sub

Friend Sub NowRaiseEvent()

    RaiseEvent FilesDroped(FileNames)
    
End Sub

Friend Sub ClearFileNames()
    
    ReDim FileNames(0)
    mvarFileCount = 0
    
End Sub

Private Function StartDrag() As Long
    
    'This will start monitoring for the message of WM_DROPFILES
    'If already woriking then we wont subclass again
    If Not blnIsWorking Then
        If mvarDragHandler > 0 Then
            DragAcceptFiles mvarDragHandler, True
            mvarPreviousHandler = SetWindowLong(mvarDragHandler, GWL_WNDPROC, AddressOf WndProc)
            StartDrag = 1 'Successfully started
            blnIsWorking = True
        Else
            StartDrag = 0 'Unsuccessful, handle not given
        End If
    Else
        StartDrag = 2
    End If
    
End Function

Public Function StopDrag() As Long
    'Stop subclassing and monitoring of WM_DROPFILES message.
    
    If blnIsWorking Then
        SetWindowLong mvarDragHandler, GWL_WNDPROC, mvarPreviousHandler
        DragAcceptFiles mvarDragHandler, False
        blnIsWorking = False
        StopDrag = 1 'successfully stoped subclassing
    Else
        StopDrag = 0 'It was already not subclassed so no need to unsubclass
    End If
    
End Function

Private Sub Class_Initialize()
    
    mvarDragHandler = 0
    Set objDragDrop = Me
    
End Sub

Private Sub Class_Terminate()

    If blnIsWorking Then
        StopDrag
    End If
    
End Sub


