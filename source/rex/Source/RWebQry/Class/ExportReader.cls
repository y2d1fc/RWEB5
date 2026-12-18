VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

'Class          : ExportReader
'Abstract       : Read data line by line and format it
'Author         : Dany Irawan
'Created        : June 14, 2005
'Dependency     : View, Unit
'Modifications  :
'

'EAN , 15 Jan 2015
'Get UnitName , for display Unit

'EAN 18 Jan 2016
'Add number of field with unit column

'EAN 18 JAN 2016
'New function to get line with unit for export

'EAN 18 Jan 2016
'Add number of field with unit column for checked column Show Unit ata Advance tab

'EAN 19 JAN 2016
'Add number of objReturn with unit column for checked column Show Unit ata Advance tab

'EAN 19 JAN 2016
'Remark redim array

'EAN 18 JAN 2016
'New function to get header for export

'EAN 18 JAN 2016
'New function to get unit for export

Option Explicit

Private Const ERROR_BASE As Long = 1100000

Private mvarData As ADODB.Recordset
Private mvarView As View
Private mvarIgnoreSupressDuplicate As Boolean

Private intFieldCount As Integer
Private arrViewFields() As ViewField
Private objPreviousLine As Variant
Private objUnit As Unit


'Abstract   : Assign data and View object to local
Public Sub Init(ByRef Data As ADODB.Recordset, ByVal View As View, Optional ByVal IgnoreSuppressDuplicate As Boolean = False)
    
    'assign arguments to local
    Set mvarData = Data
    Set mvarView = View
    mvarIgnoreSupressDuplicate = IgnoreSuppressDuplicate
    
    'intFieldCount = Data.Fields.Count
    intFieldCount = View.GetViewFields.Count
    
    'assign ViewField collection to a zero based array
    Dim objViewFields As Collection
    Set objViewFields = View.GetViewFields
        
    ReDim arrViewFields(intFieldCount)
    
    Dim i As Integer
    For i = 1 To intFieldCount
        Set arrViewFields(i - 1) = objViewFields(i)
    Next i
    
    Set objViewFields = Nothing
                
    Set objUnit = New Unit
    
End Sub

'Abstract   : Return one line of formatted and/or converted field value in an array of variant
Public Function GetLine() As Variant()
        
    'define zero based array to hold return value
    Dim objReturn() As Variant
    ReDim objReturn(intFieldCount - 1)
    
    'iterate through field in collection of field and format each value
    Dim objField As ADODB.Field, i As Integer, strUnitName As String
    Dim objViewField As ViewField, varValue As Variant, blnShowValue As Boolean
    Dim objPreviousField As ADODB.Field
    
    Dim blnUnitColumn As Boolean
    blnUnitColumn = True
    
    For i = 0 To (intFieldCount - 1)
        
        'get reference to field object in recordset
        Set objField = mvarData.Fields(i)
        
        'get reference to respective ViewField object for this field object
        Set objViewField = arrViewFields(i)
        
        'get value
        varValue = objField.Value
        
        'convert the value if necessary
        If objViewField.ViewTableField.UnitGroup > 0 Then
            If objViewField.UnitName = "" Then
                strUnitName = objViewField.ViewTableField.DefaultUnit
            Else
                strUnitName = objViewField.UnitName
            End If
            varValue = objUnit.ConvertFromSI(objViewField.ViewTable.SQLTableName, objViewField.ViewTableField.SQLFieldName, objField.Value, strUnitName)
        End If
        
        'format the value and assign it to array
        On Error Resume Next
        If Trim$(objViewField.FormatString) <> "" Then
            If Trim$(objViewField.FormatString) <> STRING_DEFAULT Then
                objReturn(i) = Format(varValue, objViewField.FormatString)
            Else
                If objViewField.ViewTableField.DataType = DataTypeDate Then
                    objReturn(i) = Format(varValue, objViewField.ViewTableField.FormatString)
                ElseIf objViewField.ViewTableField.DataType = DataTypeDecimal _
                    Or objViewField.ViewTableField.DataType = DataTypeFloatingPoint Then
                    objReturn(i) = FormatNumber(varValue, -1, vbUseDefault, vbUseDefault, vbUseDefault)  ' objViewField.ViewTableField.FormatString)
                Else
                    objReturn(i) = varValue
                End If
            End If
        Else
            If objViewField.ViewTableField.DataType = DataTypeBoolean Then
                objReturn(i) = IIf(varValue = True, "True", "False")
            Else
                objReturn(i) = varValue
            End If
        End If
        
        On Error GoTo 0
        
        If objViewField.MaxLength > 0 Then
            objReturn(i) = Left$(CStr(objReturn(i) & ""), objViewField.MaxLength)
        End If
        
        If objViewField.SuppressDuplicate And Not mvarIgnoreSupressDuplicate Then
            If IsArray(objPreviousLine) Then
                If CStr(objReturn(i) & "") = CStr(objPreviousLine(i) & "") Then
                    objReturn(i) = ""
                Else
                    objPreviousLine(i) = objReturn(i)
                End If
            End If
        End If
        
    Next i
    
    'to next line
    mvarData.MoveNext
    
    If Not IsArray(objPreviousLine) Then
        objPreviousLine = objReturn
    End If
    
    'return value
    GetLine = objReturn
    
End Function

'EAN 18 JAN 2016
'New function to get line with unit
Public Function GetLineWithUnit() As Variant()
        
    'define zero based array to hold return value
    Dim objReturn() As Variant
    
    'EAN 18 Jan 2016
    'Add number of field with unit column for checked column Show Unit ata Advance tab
    Dim k As Integer, intNumberField As Integer
    intNumberField = intFieldCount
         
    For k = 0 To UBound(arrViewFields) - 1
      If (arrViewFields(k).ViewTableField.UnitGroup > 0) And arrViewFields(k).ShowUnit Then
          intNumberField = intNumberField + 1
      End If
    Next k
    
    ReDim objReturn(intNumberField - 1)
    
    'iterate through field in collection of field and format each value
    Dim objField As ADODB.Field, i As Integer, strUnitName As String
    Dim objViewField As ViewField, varValue As Variant, blnShowValue As Boolean
    Dim objPreviousField As ADODB.Field
    
    intNumberField = 0
    For i = 0 To (intFieldCount - 1)
        
        'get reference to field object in recordset
        Set objField = mvarData.Fields(i)
        
        'get reference to respective ViewField object for this field object
        Set objViewField = arrViewFields(i)
        
        'get value
        varValue = objField.Value
        
        'convert the value if necessary
        If objViewField.ViewTableField.UnitGroup > 0 Then
            If objViewField.UnitName = "" Then
                strUnitName = objViewField.ViewTableField.DefaultUnit
            Else
                strUnitName = objViewField.UnitName
            End If
            varValue = objUnit.ConvertFromSI(objViewField.ViewTable.SQLTableName, objViewField.ViewTableField.SQLFieldName, objField.Value, strUnitName)
        End If
        
        'format the value and assign it to array
        On Error Resume Next
        'EAN 18 Jan 2016
        'Change i -> intNumberField
        If Trim$(objViewField.FormatString) <> "" Then
            If Trim$(objViewField.FormatString) <> STRING_DEFAULT Then
                objReturn(intNumberField) = Format(varValue, objViewField.FormatString)
            Else
                If objViewField.ViewTableField.DataType = DataTypeDate Then
                    objReturn(intNumberField) = Format(varValue, objViewField.ViewTableField.FormatString)
                ElseIf objViewField.ViewTableField.DataType = DataTypeDecimal _
                    Or objViewField.ViewTableField.DataType = DataTypeFloatingPoint Then
                    objReturn(intNumberField) = FormatNumber(varValue, -1, vbUseDefault, vbUseDefault, vbUseDefault)  ' objViewField.ViewTableField.FormatString)
                Else
                    objReturn(intNumberField) = varValue
                End If
            End If
        Else
            If objViewField.ViewTableField.DataType = DataTypeBoolean Then
                objReturn(intNumberField) = IIf(varValue = True, "True", "False")
            Else
                objReturn(intNumberField) = varValue
            End If
        End If
        
        On Error GoTo 0
        
        If objViewField.MaxLength > 0 Then
            objReturn(intNumberField) = Left$(CStr(objReturn(intNumberField) & ""), objViewField.MaxLength)
        End If
        
        If objViewField.SuppressDuplicate And Not mvarIgnoreSupressDuplicate Then
            If IsArray(objPreviousLine) Then
                If CStr(objReturn(intNumberField) & "") = CStr(objPreviousLine(intNumberField) & "") Then
                    objReturn(intNumberField) = ""
                Else
                    objPreviousLine(intNumberField) = objReturn(intNumberField)
                End If
            End If
        End If
        
        'EAN 19 JAN 2016
        'Add number of objReturn with unit column for checked column Show Unit ata Advance tab
        If objViewField.ViewTableField.UnitGroup > 0 And objViewField.ShowUnit Then
            intNumberField = intNumberField + 1
            objReturn(intNumberField) = strUnitName
        End If
        intNumberField = intNumberField + 1
            
    Next i
    
    'to next line
    mvarData.MoveNext
    
    If Not IsArray(objPreviousLine) Then
        objPreviousLine = objReturn
    End If
    
    'return value
    GetLineWithUnit = objReturn
    
End Function

'Abstract   : Return header line
Public Function GetHeaderLine() As Variant()
    
    'define zero based array to hold return value
    Dim objReturn() As Variant
    ReDim objReturn(intFieldCount - 1)
    
    'iterate through field in collection of field and format each value
    Dim i As Integer, objViewField As ViewField
    
    For i = 0 To (intFieldCount - 1)
        
        'get reference to respective ViewField object for this field object
        Set objViewField = arrViewFields(i)
        
        'format the value and assign it to array
        If objViewField.MaxLength = 0 Then
            objReturn(i) = objViewField.FieldAlias
        Else
            objReturn(i) = Left$(objViewField.FieldAlias, objViewField.MaxLength)
        End If
        
    Next i
        
    'return value
    GetHeaderLine = objReturn
    
End Function

'EAN 18 JAN 2016
'New function to get header for export
'Abstract   : Return header line
Public Function GetHeaderLineWithUnit() As Variant()
    
    'define zero based array to hold return value
    Dim objReturn() As Variant
    'EAN 19 JAN 2016
    'Remark redim array
    'ReDim objReturn(intFieldCount - 1)
    
    'EAN 19 JAN 2016
    'Add number of field with unit column for checked column Show Unit ata Advance tab
    Dim k As Integer, intNumberField As Integer
    intNumberField = intFieldCount
         
    For k = 0 To UBound(arrViewFields) - 1
      If (arrViewFields(k).ViewTableField.UnitGroup > 0) And arrViewFields(k).ShowUnit Then
          intNumberField = intNumberField + 1
      End If
    Next k
    
    ReDim objReturn(intNumberField - 1)
    
    'iterate through field in collection of field and format each value
    Dim i As Integer, objViewField As ViewField
    
    intNumberField = 0

    For i = 0 To (intFieldCount - 1)
        
        'get reference to respective ViewField object for this field object
        Set objViewField = arrViewFields(i)
        
        'format the value and assign it to array
        'EAN 18 Jan 2016
        'Change i -> intNumberField
        If objViewField.MaxLength = 0 Then
            objReturn(intNumberField) = objViewField.FieldAlias
        Else
            objReturn(intNumberField) = Left$(objViewField.FieldAlias, objViewField.MaxLength)
        End If
        
        'EAN 19 JAN 2016
        'Add number of objReturn with unit column for checked column Show Unit ata Advance tab
        If objViewField.ViewTableField.UnitGroup > 0 And objViewField.ShowUnit Then
            intNumberField = intNumberField + 1
            objReturn(intNumberField) = objViewField.FieldAlias + " Unit"
        End If
        intNumberField = intNumberField + 1
        
    Next i
        
    'return value
    GetHeaderLineWithUnit = objReturn
    
End Function

'Abstract   : Return unit line
Public Function GetUnitLine() As Variant()
    
    'define zero based array to hold return value
    Dim objReturn() As Variant
    ReDim objReturn(intFieldCount - 1)
    
    'iterate through field in collection of field and format each value
    Dim i As Integer, objViewField As ViewField
    
    For i = 0 To (intFieldCount - 1)
        
        'get reference to respective ViewField object for this field object
        Set objViewField = arrViewFields(i)
        
        'assign unit name to array
        If objViewField.UnitName = "" Then
            If objViewField.MaxLength = 0 Then
                objReturn(i) = objViewField.ViewTableField.DefaultUnit
            Else
                objReturn(i) = Left$(objViewField.ViewTableField.DefaultUnit, objViewField.MaxLength)
            End If
        Else
            If objViewField.MaxLength = 0 Then
                objReturn(i) = objViewField.UnitName
            Else
                objReturn(i) = Left$(objViewField.UnitName, objViewField.MaxLength)
            End If
        End If
        
    Next i
        
    'return value
    GetUnitLine = objReturn
    
End Function

'EAN 18 JAN 2016
'New function to get unit for export
'Abstract   : Return unit line
Public Function GetUnitLineWithUnit() As Variant()
    
    'define zero based array to hold return value
    Dim objReturn() As Variant
    'EAN 19 JAN 2016
    'Remark redim array
    'ReDim objReturn(intFieldCount - 1)
    
    'EAN 19 JAN 2016
    'Add number of field with unit column for checked column Show Unit ata Advance tab
    Dim k As Integer, intNumberField As Integer
    intNumberField = intFieldCount
         
    For k = 0 To UBound(arrViewFields) - 1
      If (arrViewFields(k).ViewTableField.UnitGroup > 0) And arrViewFields(k).ShowUnit Then
          intNumberField = intNumberField + 1
      End If
    Next k
    
    ReDim objReturn(intNumberField - 1)
    
    'iterate through field in collection of field and format each value
    Dim i As Integer, objViewField As ViewField
    
    intNumberField = 0

    For i = 0 To (intFieldCount - 1)
        
        'get reference to respective ViewField object for this field object
        Set objViewField = arrViewFields(i)
        
        'assign unit name to array
        'EAN 18 Jan 2016
        'Change i -> intNumberField
        If objViewField.UnitName = "" Then
            If objViewField.MaxLength = 0 Then
                objReturn(intNumberField) = objViewField.ViewTableField.DefaultUnit
            Else
                objReturn(intNumberField) = Left$(objViewField.ViewTableField.DefaultUnit, objViewField.MaxLength)
            End If
        Else
            If objViewField.MaxLength = 0 Then
                objReturn(intNumberField) = objViewField.UnitName
            Else
                objReturn(intNumberField) = Left$(objViewField.UnitName, objViewField.MaxLength)
            End If
        End If
        
        'EAN 19 JAN 2016
        'Add number of objReturn with unit column for checked column Show Unit ata Advance tab
        If objViewField.ViewTableField.UnitGroup > 0 And objViewField.ShowUnit Then
            intNumberField = intNumberField + 1
            objReturn(intNumberField) = ""
        End If
        intNumberField = intNumberField + 1
        
        
    Next i
        
    'return value
    GetUnitLineWithUnit = objReturn
    
End Function

Public Property Get EOF() As Boolean

    EOF = mvarData.EOF
    
End Property

'Abstract   : Return record count
Public Property Get LineCount() As Long

    LineCount = mvarData.RecordCount
    
End Property

'Abstract   : Clean up reference
Private Sub Class_Terminate()

    Set mvarView = Nothing
    Set objUnit = Nothing
    
End Sub
