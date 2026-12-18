VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportWriterFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

'Class          : ExportFormatFactory
'Abstract       : Factory for all class that implements ExportFormatInterface
'Author         : Dany Irawan
'Created        : June 17, 2005
'Dependency     : ExportFormatInterface
'Modifications  :
'

Option Explicit

Private Const ERROR_BASE As Long = 500000


'Abstract   : Return all available formats in array of string
Public Function GetAllWriters() As String()
        
    Dim strReturn(2) As String
    
    strReturn(0) = WRITER_FILE
    strReturn(1) = WRITER_CLIPBOARD
    strReturn(2) = WRITER_EXCEL
    'Only supported from Reporting, not yet in REX
    'strReturn(3) = WRITER_WORD
    
    GetAllWriters = strReturn
    
End Function

'Abstract   : Return a concrete formatter class implements ExportFormatInterface
Public Function GetWriterObject(ByVal FormatterType As String) As ExportWriterInterface
        
    Select Case FormatterType
        
        Case WRITER_FILE
            
            Set GetWriterObject = New ExportFileWriter
            
        Case WRITER_CLIPBOARD
            
            Set GetWriterObject = New ExportClipboardWriter
        
        Case WRITER_EXCEL
            
            Set GetWriterObject = New ExportClipboardWriter
            
        'Only supported from Reporting, not yet in REX
'        Case WRITER_WORD
'
'            Set GetWriterObject = New ExportWordWriter
                        
    End Select
    
End Function


