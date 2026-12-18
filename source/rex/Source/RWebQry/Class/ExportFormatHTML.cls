VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportFormatHTML"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'Class          : ExportFormatHTML
'Abstract       : Read data line by line and format it as a line of HTML document
'Author         : Dany Irawan
'Created        : June 15, 2005
'Dependency     : ExportFormatInterface, View, ExportReader
'Modifications  :
'

'EAN 19 JAN 2016
'Change method GetLine with GetLineWithUnit


Option Explicit

Private Const ERROR_BASE As Long = 700000

Implements ExportFormatInterface

Private mvarReader As ExportReader
Private mvarIsHeader As Boolean
Private mvarIsUnit As Boolean
Private mvarView As View

Private intLineCounter As Integer

Private Property Get ExportFormatInterface_EOF() As Boolean

    If mvarReader.EOF And intLineCounter > 9 Then
        ExportFormatInterface_EOF = True
    Else
        ExportFormatInterface_EOF = False
    End If
    
End Property

Private Sub ExportFormatInterface_Init(ByVal Reader As ExportReader, ByVal View As View, ByVal IsHeader As Boolean, IsUnit As Boolean)
    
    'assign member variables
    Set mvarReader = Reader
    Set mvarView = View
    mvarIsHeader = IsHeader
    mvarIsUnit = IsUnit
    
    'initialize counter by 1, this is used by ReadLine method
    'to decide what kind of string to produce
    intLineCounter = 1
    
End Sub

'Abstract   : Return one line of string of HTML
Private Function ExportFormatInterface_ReadLine() As String
    
    Const ERROR_SOURCE As String = "ExportFormatHTML.ReadLine"
    
    On Error GoTo ErrorHandler
    
    Select Case intLineCounter
    
        Case 1
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "<HTML>"
                        
        Case 2
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "<HEAD>"
                        
        Case 3
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "</HEAD>"
                        
        Case 4
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "<BODY>"
                        
        Case 5
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "<TABLE>"
                        
        Case 6
            Dim varLine() As Variant
            
            If mvarIsHeader Then
                varLine = mvarReader.GetHeaderLine
                mvarIsHeader = False
            ElseIf mvarIsUnit Then
                varLine = mvarReader.GetUnitLine
                mvarIsUnit = False
            Else
                'varLine = mvarReader.GetLine
                'EAN 19 JAN 2016
                'Change method GetLine with GetLineWithUnit
                varLine = mvarReader.GetLineWithUnit
                If mvarReader.EOF Then
                    intLineCounter = intLineCounter + 1
                End If
            End If
            
            ExportFormatInterface_ReadLine = VariantArrayToHTMLString(varLine)
            
        Case 7
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "</TABLE>"
                        
        Case 8
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "</BODY>"
            
        Case 9
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "</HTML>"
            
    End Select
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, ERROR_SOURCE, Err.Description, Err.HelpFile, Err.HelpContext
            
End Function

'Abstract   : Construct one row of HTML table (something like <TR><TD>...</TD></TR>)
Private Function VariantArrayToHTMLString(ByRef VariantArray() As Variant) As String
            
    Dim i As Integer, strReturn As String, strItem As String
    Dim intArraySize As Integer
    
    intArraySize = UBound(VariantArray)
    strReturn = "<TR>"
    
    For i = 0 To intArraySize
                                
        strItem = CStr(VariantArray(i) & "")
        strReturn = strReturn & "<TD>" & HTMLSave(strItem) & "</TD>"
                    
    Next i
    
    strReturn = strReturn & "</TR>"
    
    'return value
    VariantArrayToHTMLString = strReturn
    
End Function

'Abstract   : Replace prohibited characters in HTML
Private Function HTMLSave(ByVal Value As String) As String
    
    HTMLSave = HTMLHelper.SafeString(Value)
    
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

    ExportFormatInterface_RecommendedExtension = "*.htm"
    
End Property

Private Property Get ExportFormatInterface_RecommendedExtensionName() As String

    ExportFormatInterface_RecommendedExtensionName = "Web Page"
    
End Property
