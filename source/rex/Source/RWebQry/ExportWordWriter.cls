VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportWordWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Class          : ExportWordWriter
'Abstract       : Write to Word
'Author         : Farindra Tamin
'Created        : January 09, 2009
'Dependency     : ExportWriterInterface
'Modifications  :

Option Explicit

Implements ExportWriterInterface

Private strClipboardText As String
Private Const Delimiter As String = "$$$$"

Private vbSectionRange As Object
Private vbTable As Object

Private lngRow As Long
Private iRowCount As Integer
Private iColCount As Integer
Private iHeaderRowCount As Integer

Public Property Let DocumentWriter(ByRef SectionRange As Object)
  Set vbSectionRange = SectionRange
  iRowCount = 0
End Property

Public Property Let HeaderRowCount(ByRef headerCount As Integer)
  iHeaderRowCount = headerCount
End Property

Private Sub ExportWriterInterface_CloseWriter()
  If iRowCount > 0 Then
  
    Dim Data() As String
    Dim DataRow As String
    Dim DataCells() As String
    Dim i, j As Integer
  
    Data = Split(strClipboardText, Delimiter)
    iColCount = UBound(Split(Data(0), vbTab), 1) + 1
    'set iColCount to maximum 63, cannot insert more than 63 column
    If iColCount > 63 Then iColCount = 63
    Set vbTable = vbSectionRange.Tables.Add(vbSectionRange, iRowCount, iColCount) 'Row, col?
    For i = 0 To iRowCount - 1
      DataCells = Split(Data(i), vbTab)
      For j = 0 To iColCount - 1
        vbTable.Cell(i + 1, j + 1).Range.Text = DataCells(j)
        If i < iHeaderRowCount Then
            vbTable.Cell(i + 1, j + 1).Range.Style = "RWEB_DataHeader"
        Else
            vbTable.Cell(i + 1, j + 1).Range.Style = "RWEB_DataValue"
        End If
      Next
    Next
  End If
End Sub

Private Property Let ExportWriterInterface_FileName(ByVal RHS As String)
'
End Property

Private Sub ExportWriterInterface_OpenWriter()
'
End Sub

Private Property Let ExportWriterInterface_Replace(ByVal RHS As Boolean)
'
End Property

Private Sub ExportWriterInterface_WriteString(ByVal ASCII As String)
  If Trim(Replace(Replace(ASCII, vbTab, ""), vbCrLf, "")) <> "" Then
    iRowCount = iRowCount + 1
    strClipboardText = strClipboardText & ASCII & Delimiter
'  vbSectionRange.Text = vbSectionRange.Text & ASCII
'  vbSectionRange.Text = vbSectionRange.Text & vbCrLf
    Else
        iHeaderRowCount = 1
    End If
End Sub

