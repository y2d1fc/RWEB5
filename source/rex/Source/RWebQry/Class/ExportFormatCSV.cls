VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportFormatCSV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'Class          : ExportFormatCSV
'Abstract       : Read data line by line and format it as comma separated
'Author         : Dany Irawan
'Created        : June 15, 2005
'Dependency     : ExportFormatInterface, View, ExportReader

'Modifications
'June 20, 2005  : Supports NewLine property of ViewField object


'EAN 19 JAN 2016
'Change method GetLine with GetLineWithUnit

'EAN 19 JAN 2016
'Change method GetHeaderLine with GetHeaderLineWithUnit

'EAN 19 JAN 2016
'Change method GetUnitLine with GetUnitLineWithUnit

Option Explicit

Implements ExportFormatInterface

Private Const ERROR_BASE As Long = 400000

Private mvarReader As ExportReader
Private mvarView As View
Private mvarIsHeader As Boolean
Private mvarIsUnit As Boolean
Private mvarIsPivot As Boolean '20250901 YFC Add Variable Pivot

Private intArrayStart As Integer
Private varLine() As Variant

Private Property Get ExportFormatInterface_EOF() As Boolean

    If intArrayStart = 0 Then
        ExportFormatInterface_EOF = mvarReader.EOF
    Else
        ExportFormatInterface_EOF = False
    End If
    
End Property

Private Sub ExportFormatInterface_Init(ByVal Reader As ExportReader, ByVal View As View, ByVal IsHeader As Boolean, IsUnit As Boolean)
    
    Set mvarReader = Reader
    Set mvarView = View
    mvarIsHeader = IsHeader
    mvarIsUnit = IsUnit
    
    
    intArrayStart = 0
    
End Sub

'Abstract   : Return a line of string values in comma separated
Private Function ExportFormatInterface_ReadLine() As String
                        
    Const ERROR_SOURCE As String = "ExportFormatCSV.ReadLine"
    
    On Error GoTo ErrorHandler
    
    If mvarIsHeader Then
                
        If intArrayStart = 0 Then
            'varLine = mvarReader.GetHeaderLine
            'EAN 19 JAN 2016
            'Change method GetHeaderLine with GetHeaderLineWithUnit
            varLine = mvarReader.GetHeaderLineWithUnit
        End If
                                                   
        'return value
        ExportFormatInterface_ReadLine = VariantArrayToCSVString(varLine)
        
        'reverse flag
        If intArrayStart = 0 Then
            mvarIsHeader = False
        End If
        
    ElseIf mvarIsUnit Then
        
        If intArrayStart = 0 Then
            'varLine = mvarReader.GetUnitLine
            'EAN 19 JAN 2016
            'Change method GetUnitLine with GetUnitLineWithUnit
            varLine = mvarReader.GetUnitLineWithUnit
        End If
               
        'return value
        ExportFormatInterface_ReadLine = VariantArrayToCSVString(varLine)
        
        'reverse flag
        If intArrayStart = 0 Then
            mvarIsUnit = False
        End If
    Else
        
        'get one line from reader
        If intArrayStart = 0 Then
            'varLine = mvarReader.GetLine
            'EAN 19 JAN 2016
            'Change method GetLine with GetLineWithUnit
            varLine = mvarReader.GetLineWithUnit
        End If
        
        ExportFormatInterface_ReadLine = VariantArrayToCSVString(varLine)
        
    End If
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, ERROR_SOURCE, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Construct a comma separated string from a variant array
Private Function VariantArrayToCSVString(ByRef VariantArray() As Variant, Optional ByVal AddQuote As Boolean = False) As String
                
    Const DELIMITED As String = ","
                
    Dim i As Integer, strReturn As String, strItem As String
    Dim objViewField As ViewField, intArraySize As Integer, blnIsQuoted As Boolean
    'EAN 19 JAN 2016
    'Add var utk index
    Dim intIndexField As Integer
    intIndexField = 0
    intArraySize = UBound(VariantArray)
    
    For i = intArrayStart To intArraySize
        
        'get reference to ViewField object
        'Set objViewField = mvarView.GetViewFields(i + 1)
        
        'EAN 19 JAN 2016
        'Change index var
        Set objViewField = mvarView.GetViewFields(intIndexField + 1)
        
        'EAN 19 JAN 2016
        'if field , property show unit no , then increase index
        If Not objViewField.ShowUnit Then
           intIndexField = intIndexField + 1
        End If
        
        If (objViewField.StartInNewLine) And (i <> intArrayStart) Then
            Exit For
        End If
                
        If (i > 0) And (i <> intArrayStart) Then
            strReturn = strReturn & DELIMITED
        End If
        
        strItem = Trim$(CStr(VariantArray(i) & ""))
        blnIsQuoted = (InStr(strItem, DELIMITED) > 0)
                                        
        If blnIsQuoted Then
            strReturn = strReturn & Quote(strItem)
        Else
            strReturn = strReturn & strItem
        End If
                                    
    Next i
    
    'set flag whether all element of array has been processed
    If i > intArraySize Then
        intArrayStart = 0
    Else
        intArrayStart = i
    End If
        
    'return value
    VariantArrayToCSVString = strReturn
    
End Function

'Abstract   : Return a quoted string
Private Function Quote(ByVal Value As String) As String
    
    Const QUOTE_SIGN As String = """"
    Const DOUBLE_QUOTE_SIGN As String = QUOTE_SIGN & QUOTE_SIGN
    
    Quote = QUOTE_SIGN & Replace(Value, QUOTE_SIGN, DOUBLE_QUOTE_SIGN) & QUOTE_SIGN
    
End Function

Public Sub Terminate()

    mvarView.Terminate
    
End Sub

'Abstract   : Release all object reference
Private Sub Class_Terminate()
    
    Set mvarReader = Nothing
    Set mvarView = Nothing
    
End Sub

Private Property Get ExportFormatInterface_RecommendedExtension() As String

    ExportFormatInterface_RecommendedExtension = "*.csv"
    
End Property

Private Property Get ExportFormatInterface_RecommendedExtensionName() As String

    ExportFormatInterface_RecommendedExtensionName = "Comma delimited"
    
End Property
