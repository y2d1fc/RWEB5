VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportFormatXML"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'Class          : ExportFormatXML
'Abstract       : Read data line by line and format it as XML document
'Author         : Dany Irawan
'Created        : June 17, 2005
'Dependency     : ExportFormatInterface, View, ExportReader
'Modifications  :
'

'EAN 19 JAN 2016
'Change method GetLine with GetLineWithUnit


Option Explicit

Implements ExportFormatInterface

Private Const ERROR_BASE As Long = 1000000

'xml tags
Private Const XML_TAG_HEADERS As String = "HEADER_ROW"
Private Const XML_TAG_HEADER As String = "HEADER"
Private Const XML_TAG_UNITS As String = "UNIT_ROW"
Private Const XML_TAG_UNIT As String = "UNIT"
Private Const XML_TAG_TABLE_ROWS As String = "TABLE_ROWS"
Private Const XML_TAG_TABLE_ROW As String = "TABLE_ROW"

Private mvarReader As ExportReader
Private mvarView As View
Private mvarIsHeader As Boolean
Private mvarIsUnit As Boolean

Private intLineCounter As Integer
Private intLineContentCounter As Integer

'Abstract   : Release all object reference
Private Sub Class_Terminate()
    
    Set mvarReader = Nothing
    'mvarView.Terminate
    Set mvarView = Nothing
    
End Sub

Private Property Get ExportFormatInterface_EOF() As Boolean

    If mvarReader.EOF And intLineCounter > 3 Then
        ExportFormatInterface_EOF = True
    Else
        ExportFormatInterface_EOF = False
    End If
    
End Property

Private Sub ExportFormatInterface_Init(ByVal Reader As ExportReader, ByVal View As View, ByVal IsHeader As Boolean, IsUnit As Boolean)
    
    Set mvarReader = Reader
    Set mvarView = View
    
    mvarIsHeader = IsHeader
    mvarIsUnit = IsUnit
    
    intLineCounter = 1
    intLineContentCounter = 1
    
End Sub

'Abstract   : Return a line of string values in comma separated
Private Function ExportFormatInterface_ReadLine() As String
    
    Const ERROR_SOURCE As String = "ExportFormatXML.ReadLine"
    
    On Error GoTo ErrorHandler
            
    Dim varLine() As Variant
    
    Select Case intLineCounter
    
        Case 1
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "<ROOT>"
                                                                            
        Case 2
            If mvarIsHeader Then    'construct header
                varLine = mvarReader.GetHeaderLine
                mvarIsHeader = False
                ExportFormatInterface_ReadLine = VariantArrayToXMLString(varLine, XML_TAG_HEADERS, XML_TAG_HEADER)
            ElseIf mvarIsUnit Then  'construct unit
                varLine = mvarReader.GetUnitLine
                mvarIsUnit = False
                ExportFormatInterface_ReadLine = VariantArrayToXMLString(varLine, XML_TAG_UNITS, XML_TAG_UNIT)
            Else    'construct contents
                
                If intLineContentCounter = 1 Then
                    intLineContentCounter = intLineContentCounter + 1
                    ExportFormatInterface_ReadLine = "<" & XML_TAG_TABLE_ROWS & ">"
                ElseIf intLineContentCounter = 2 Then
                    'varLine = mvarReader.GetLine
                    'EAN 19 JAN 2016
                    'Change method GetLine with GetLineWithUnit
                    varLine = mvarReader.GetLineWithUnit
                    
                    If mvarReader.EOF Then
                        intLineContentCounter = intLineContentCounter + 1
                    End If
                    ExportFormatInterface_ReadLine = VariantArrayToXMLString(varLine, XML_TAG_TABLE_ROW)
                ElseIf intLineContentCounter = 3 Then
                    intLineCounter = intLineCounter + 1
                    ExportFormatInterface_ReadLine = "</" & XML_TAG_TABLE_ROWS & ">"
                End If
            End If
                                                            
        Case 3
            intLineCounter = intLineCounter + 1
            ExportFormatInterface_ReadLine = "</ROOT>"
                        
    End Select
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, ERROR_SOURCE, Err.Description, Err.HelpFile, Err.HelpContext
                    
End Function

'Abstract   : Return one row of XML string
Private Function VariantArrayToXMLString(ByRef VariantArray() As Variant, ByVal ParentNodeTag As String, Optional ByVal ChildNodeTag As String = "") As String
            
    Dim i As Integer, strReturn As String, strItem As String
    Dim objViewField As ViewField, strChildNodeTag As String
    
    strReturn = "<" & ParentNodeTag & ">"
    
    For i = 0 To UBound(VariantArray)
        
        Set objViewField = mvarView.GetViewFields(i + 1)
                        
        If ChildNodeTag = "" Then
            strChildNodeTag = Replace(objViewField.ViewTableField.SQLFieldName, " ", "_")
        Else
            strChildNodeTag = ChildNodeTag
        End If
                    
        strItem = Trim$(CStr(VariantArray(i) & ""))
        
        If Trim$(strItem) <> "" Then
            strReturn = strReturn & "<" & HTMLSave(strChildNodeTag) & ">" & HTMLSave(strItem) & "</" & HTMLSave(strChildNodeTag) & ">"
        Else
            strReturn = strReturn & "<" & HTMLSave(strChildNodeTag) & "/>"
        End If
            
    Next i
    
    strReturn = strReturn & "</" & ParentNodeTag & ">"
    
    'return value
    VariantArrayToXMLString = strReturn
    
End Function

'Abstract   : Replace prohibited characters in HTML
Private Function HTMLSave(ByVal Value As String) As String

    HTMLSave = HTMLHelper.SafeString(Value)
            
End Function

Private Property Get ExportFormatInterface_RecommendedExtension() As String

    ExportFormatInterface_RecommendedExtension = "*.xml"
    
End Property

Private Property Get ExportFormatInterface_RecommendedExtensionName() As String

    ExportFormatInterface_RecommendedExtensionName = "XML Data"
    
End Property
