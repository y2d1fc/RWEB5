VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmPreview 
   Caption         =   "Preview"
   ClientHeight    =   4275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7710
   LinkTopic       =   "Form1"
   ScaleHeight     =   4275
   ScaleWidth      =   7710
   StartUpPosition =   3  'Windows Default
   Begin TrueOleDBGrid60.TDBGrid tdgResult 
      Height          =   3375
      Left            =   0
      OleObjectBlob   =   "frmPreview.frx":0000
      TabIndex        =   0
      Top             =   0
      Width           =   6165
   End
End
Attribute VB_Name = "frmPreview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mvarView As View
Private mvarTop As Integer

Public Sub Init(ByRef View As View, ByVal Top As Integer)
    
    Set mvarView = View
    mvarTop = Top
    
End Sub

Private Sub Form_Load()
        
    Dim objDataLoader As DataLoader
    Set objDataLoader = New DataLoader
    
    'retrieve query result
    Dim adr As ADODB.Recordset, lngRecCount As Long
    Set adr = objDataLoader.GetDataSet(mvarView, mvarTop, lngRecCount)
    
    If mvarTop = 0 Then
        mvarTop = lngRecCount
    Else
        If mvarTop > lngRecCount Then
            mvarTop = lngRecCount
        End If
    End If
        
    'define array db
    Dim objArrDB As XArrayDB
    Set objArrDB = New XArrayDB
    
    'objArrDB.ReDim 0, adr.RecordCount - 1, 0, adr.Fields.Count - 1
    objArrDB.ReDim 0, mvarTop - 1, 0, adr.Fields.Count - 1
    
    'define reader
    Dim objReader As ExportReader
    Set objReader = New ExportReader
    objReader.Init adr, mvarView, True
                
    'while not EOF, get data from reader and assigned it to array db
    Dim i As Integer, j As Integer
    Dim MaxColumns As Integer, varLine() As Variant
    MaxColumns = adr.Fields.Count
    
    Do While Not objReader.EOF
        
        varLine = objReader.GetLine
        
        For j = 0 To MaxColumns - 1
            objArrDB.Value(i, j) = varLine(j)
        Next j
        
        i = i + 1
        
    Loop
                
    Dim varHeader() As Variant
    varHeader = objReader.GetHeaderLine
    
    Dim varUnit() As Variant
    varUnit = objReader.GetUnitLine
                
    'show data to datagrid
    ConstructResultGrid varHeader, varUnit
    tdgResult.Array = objArrDB
    tdgResult.ReBind
    
End Sub

'Abstract   : Construct apex grid for result and set the header's captions
Private Sub ConstructResultGrid(ByRef Header() As Variant, Unit() As Variant)
    
    Dim ColumnCount As Integer
    ColumnCount = UBound(Header) + 1
    
    SetOLEDataGridColumns tdgResult, ColumnCount
    
    'assign caption
    Dim strCaption As String, i As Integer
    
    tdgResult.HeadLines = 2
    For i = 0 To ColumnCount - 1
        
        strCaption = CStr(Header(i))
        
        If Trim$(CStr(Unit(i))) <> "" Then
            strCaption = strCaption & vbCr & "(" & Trim$(Unit(i) & "") & ")"
        End If
        
         tdgResult.Columns(i).Caption = strCaption
    Next i
    
End Sub
