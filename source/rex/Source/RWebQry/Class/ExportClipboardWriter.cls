VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportClipboardWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Class          : ExportClipboardWriter
'Abstract       : Write to clipboard
'Author         : Dany Irawan
'Created        : September 16, 2005
'Dependency     : ExportWriterInterface
'Modifications  :

Option Explicit

Implements ExportWriterInterface

Private strClipboardText As String

Private Sub ExportWriterInterface_CloseWriter()

    Clipboard.SetText strClipboardText
    
End Sub

Private Property Let ExportWriterInterface_FileName(ByVal RHS As String)
'
End Property

Private Sub ExportWriterInterface_OpenWriter()
    
    Clipboard.Clear
    
End Sub

Private Property Let ExportWriterInterface_Replace(ByVal RHS As Boolean)
'
End Property

Private Sub ExportWriterInterface_WriteString(ByVal ASCII As String)
        
    strClipboardText = strClipboardText & ASCII & vbCrLf

End Sub
