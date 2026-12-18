VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportExcelWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Class          : ExportExcelWriter
'Abstract       : Write to excel
'Author         : Dany Irawan
'Created        : September 16, 2005
'Dependency     : ExportWriterInterface
'Modifications  :

Option Explicit

Implements ExportWriterInterface

Private strClipboardText As String
Private xlApp As Object
Private xlWb As Object
Private xlWs As Object

Private lngRow As Long

Private Sub ExportWriterInterface_CloseWriter()
    
    ' Auto-fit the column widths and row heights
    xlApp.Selection.CurrentRegion.Columns.AutoFit
    xlApp.Selection.CurrentRegion.Rows.AutoFit

    Set xlApp = Nothing
    Set xlWb = Nothing
    Set xlWs = Nothing
    
End Sub

Private Property Let ExportWriterInterface_FileName(ByVal RHS As String)
'
End Property

Private Sub ExportWriterInterface_OpenWriter()
        
    lngRow = 1
    
    ' Create an instance of Excel and add a workbook
    Set xlApp = CreateObject("Excel.Application")
    Set xlWb = xlApp.Workbooks.Add
    Set xlWs = xlWb.Worksheets(1)
  
    ' Display Excel and give user control of Excel's lifetime
    xlApp.Visible = True
    xlApp.UserControl = True
                    
End Sub

Private Property Let ExportWriterInterface_Replace(ByVal RHS As Boolean)
'
End Property

Private Sub ExportWriterInterface_WriteString(ByVal ASCII As String)
        
    'Clipboard.Clear
    'Clipboard.SetText ASCII
    
    'xlWs.Range("A" & CStr(lngRow)).Select
    xlWs.cells(lngRow, 1) = ASCII
    'xlApp.ActiveSheet.Paste
    lngRow = lngRow + 1
    
End Sub
