VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportFormatFactory"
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
Public Function GetAllFormats() As String()
        
    Dim strReturn(5) As String
    
    strReturn(0) = FORMAT_CSV
    strReturn(1) = FORMAT_TAB_DELIMITED
    strReturn(2) = FORMAT_SPACE_DELIMITED
    strReturn(3) = FORMAT_HTML
    strReturn(4) = FORMAT_FIXED_LENGTH
    strReturn(5) = FORMAT_XML
    
    GetAllFormats = strReturn
    
End Function

'Abstract   : Return a concrete formatter class implements ExportFormatInterface
Public Function GetFormatterObject(ByVal FormatterType As String) As ExportFormatInterface
                    
    'remark for cvs
    Select Case FormatterType

        Case FORMAT_CSV

            Set GetFormatterObject = New ExportFormatCSV

        Case FORMAT_TAB_DELIMITED

            Set GetFormatterObject = New ExportFormatTabDelimited

        Case FORMAT_SPACE_DELIMITED

            Set GetFormatterObject = New ExportFormatSpaceDelimited

        Case FORMAT_HTML

            Set GetFormatterObject = New ExportFormatHTML

        Case FORMAT_FIXED_LENGTH

            Set GetFormatterObject = New ExportFormatFixedLength

        Case FORMAT_XML

            Set GetFormatterObject = New ExportFormatXML

    End Select
    
End Function

