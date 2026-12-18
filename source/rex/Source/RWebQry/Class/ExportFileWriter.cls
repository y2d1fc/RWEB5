VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportFileWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : ExportFileWriter
'Abstract       : Write to file
'Author         : Dany Irawan
'Created        : June 15, 2005
'Dependency     : ExportWriterInterface
'Modifications  :

Option Explicit

Implements ExportWriterInterface

Private Const ERROR_BASE As Long = 300000

Private intFile As Integer
Private mvarFileName As String
Private mvarReplace As Boolean

Private Sub ExportWriterInterface_CloseWriter()
    On Error Resume Next
    Close #intFile
End Sub

Private Property Let ExportWriterInterface_FileName(ByVal RHS As String)
    mvarFileName = RHS
End Property

Private Sub ExportWriterInterface_OpenWriter()
            
    Const ERROR_SOURCE As String = "ExportFileWriter.OpenWriter"
    
    On Error GoTo ErrorHandler
    
    If Trim$(mvarFileName) = "" Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Could not open file, file name is not available."
    End If
    
    intFile = FreeFile
    
    Open mvarFileName For Output As #intFile
            
    Exit Sub
    
ErrorHandler:
    
    
    Err.Raise Err.Number, ERROR_SOURCE, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

Private Property Let ExportWriterInterface_Replace(ByVal RHS As Boolean)
    mvarReplace = RHS
End Property

Private Sub ExportWriterInterface_WriteString(ByVal ASCII As String)

    Const ERROR_SOURCE As String = "ExportFileWriter.WriteString"
    
    On Error GoTo ErrorHandler
    
    Print #intFile, ASCII
        
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, ERROR_SOURCE, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

Public Property Let FileName(ByVal Value As String)
    mvarFileName = Value
End Property

Public Property Let Replace(ByVal Value As Boolean)
    mvarReplace = Value
End Property
