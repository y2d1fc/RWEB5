VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CRExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Function PEOpenPrintJob Lib "crpe32.dll" (ByVal ReportName As String) As Integer

Public Enum ExportDestination
    File = 0
End Enum

Public Enum ExportFormat
    Excel = 0
End Enum
'

Public Sub Export(ByVal ReportName As String, ByVal Format As ExportFormat, ByVal Destination As ExportDestination)
    
    Dim lngResult As Long
    lngResult = PEOpenPrintJob(ReportName)
    
    
End Sub
