VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Unit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

'Class          : TemplateManager
'Abstract       : Manage template object including CRUD operations
'Author         : Dany Irawan
'Created        : June 21, 2005
'Dependency     : PDSIUOM.uomsi
'Modifications  :
'

'EAN, 12 Jan 2016
'declare for Check if calculation column

'EAN, 12 Jan 2016
'Check if calculation column using '-'

Option Explicit


Private Const ERROR_BASE As Long = 1600000

Private objUC As PDSIUOM.uomsi
Private adrUnitConversions As ADODB.Recordset

'Abstract   : Set all unit used by all table in collection
Public Sub SetAllUnit(ByRef Tables As Collection)
    
    'iterate through ViewTable to get ViewTableField
    Dim objTable As ViewTable, intUnitGroups() As Integer
    Dim i As Integer, j As Integer, blnFound As Boolean
    Dim objFields As Collection, objField As ViewTableField
    
    ReDim intUnitGroups(0)
    
    i = -1
    For Each objTable In Tables
    
        Set objFields = objTable.GetViewTableFields
        
        For Each objField In objFields
            blnFound = False
            
            For j = 0 To UBound(intUnitGroups)
                If intUnitGroups(j) = objField.UnitGroup Then
                    blnFound = True
                    Exit For
                End If
            Next j
            
            If Not blnFound Then
                i = i + 1
                If i > 0 Then
                    ReDim Preserve intUnitGroups(i)
                End If
                intUnitGroups(i) = objField.UnitGroup
            End If
        Next objField
        
    Next objTable
    
    'construct query to get all unit groups
    Dim strSQL As String
    
    'remark temporarily until explanation of unit_category_id in tbl_unit_conversions
    strSQL = "Select DISTINCT LU_ID, UNIT_ID, UNIT_CAT_ID, UNIT_NAME From LU_UNITS Where UNIT_CAT_ID In ("
    For i = 0 To UBound(intUnitGroups)
        If i > 0 Then
            strSQL = strSQL & ", "
        End If
        strSQL = strSQL & CStr(intUnitGroups(i))
    Next i

    strSQL = strSQL & ")"
    
    'strSQL = "Select UNIT_ID, UNIT_CAT_ID, UNIT_NAME From LU_UNITS"
    
    Dim adrUnits As ADODB.Recordset
    Set adrUnits = New ADODB.Recordset
    adrUnits.CursorLocation = adUseClient
    
    adrUnits.Open strSQL, SQLConnection, adOpenStatic, adLockReadOnly
    adrUnits.ActiveConnection = Nothing
    
    'assign unit to each field
    Dim strUnit() As String, intUnitCount As Integer
    
    For Each objTable In Tables
        Set objFields = objTable.GetViewTableFields
        For Each objField In objFields
            If objField.UnitGroup > 0 Then
                adrUnits.Filter = "UNIT_CAT_ID = " & CStr(objField.UnitGroup)
                intUnitCount = adrUnits.RecordCount
                If intUnitCount > 0 Then
                    ReDim strUnit(intUnitCount - 1)
                    For i = 0 To UBound(strUnit)
                        strUnit(i) = adrUnits("UNIT_NAME")
                        adrUnits.MoveNext
                    Next i
                    objField.Init strUnit
                End If
                
                'set default unit
                objField.DefaultUnit = GetDefaultUnit(adrUnits, objField.Table.SQLTableName, objField.SQLFieldName)
                
            End If
        Next objField
    Next objTable
    
    'clean up
    Set gadrUnits = New ADODB.Recordset
    Set gadrUnits = adrUnits.Clone
    adrUnits.Close
    Set adrUnits = Nothing
    
End Sub

Public Function ConvertFromSI(ByVal SQLTableName As String, ByVal SQLFieldName As String, ByVal Value, ByVal UnitName As String)
    'EAN, 12 Jan 2016
    'declare for Check if calculation column
    Dim strSplitSQLFieldName() As String
    Dim strSQLFieldName As String
    ConvertFromSI = Value
    
    On Error Resume Next
    strSQLFieldName = SQLFieldName
    'EAN, 12 Jan 2016
    'Check if calculation column using '-'
    If (InStr(1, SQLFieldName, "-") > 0) Then
       strSplitSQLFieldName = Split(SQLFieldName, "-")
       strSQLFieldName = strSplitSQLFieldName(0)
    End If
    'Check if calculation column using '+'
    If (InStr(1, SQLFieldName, "+") > 0) Then
       strSplitSQLFieldName = Split(SQLFieldName, "+")
       strSQLFieldName = strSplitSQLFieldName(0)
    End If
    'Check if calculation column using '*'
    If (InStr(1, SQLFieldName, "*") > 0) Then
       strSplitSQLFieldName = Split(SQLFieldName, "*")
       strSQLFieldName = strSplitSQLFieldName(0)
    End If
    'Check if calculation column using '/'
    If (InStr(1, SQLFieldName, "/") > 0) Then
       strSplitSQLFieldName = Split(SQLFieldName, "/")
       strSQLFieldName = strSplitSQLFieldName(0)
    End If
    
    ConvertFromSI = objUC.CalcFromSI(SQLTableName, strSQLFieldName, Value, UnitName)
    
End Function

Public Function ConvertToSI(ByVal SQLTableName As String, ByVal SQLFieldName As String, ByVal Value, ByVal UnitName As String)
    
    ConvertToSI = Value
    
    On Error Resume Next
    ConvertToSI = objUC.calcsi(SQLTableName, SQLFieldName, Value, UnitName)
    
End Function

'Abstract   : Return the default unit in current unit system for a ViewTableField object
'Private Function GetDefaultUnit(ByRef Units As ADODB.Recordset, ByVal SQLTableName As String, ByVal SQLFieldName As String) As String
Public Function GetDefaultUnit(ByRef Units As ADODB.Recordset, ByVal SQLTableName As String, ByVal SQLFieldName As String) As String
    
    adrUnitConversions.Filter = "SQLTableName = '" & Replace(SQLTableName, "'", "''") & "'"
    
    If adrUnitConversions.RecordCount = 0 Then
        GetConversions Units, SQLTableName
    End If
    
    adrUnitConversions.Filter = "SQLTableName = '" & Replace(SQLTableName, "'", "''") & "' " & _
        "And SQLFieldName = '" & Replace(SQLFieldName, "'", "''") & "'"
    
    If adrUnitConversions.RecordCount > 0 Then
        Select Case genmUnitType
            Case UnitTypeAPI
                GetDefaultUnit = adrUnitConversions("APIUnitName")
            Case UnitTypeCustom
                GetDefaultUnit = adrUnitConversions("CustomUnitName")
            Case UnitTypeImperial
                GetDefaultUnit = adrUnitConversions("ImperialUnitName")
            Case UnitTypeMetric
                GetDefaultUnit = adrUnitConversions("MetricUnitName")
        End Select
    Else
        GetDefaultUnit = ""
    End If
    
End Function

Private Sub GetConversions(ByRef Units As ADODB.Recordset, ByVal SQLTableName As String)
    
    Dim strSQL As String
    strSQL = "Select TableName, FieldName, " & _
        "IsNull(InternalUnits_Id, -1) as InternalUnits_Id, IsNull(MetricUnits_Id, -1) as MetricUnits_Id, " & _
        "IsNull(ImperialUnits_Id, -1) as ImperialUnits_Id, IsNull(API_Units_Id, -1) as API_Units_Id, " & _
        "IsNull(CustomUnits_Id, -1) as CustomUnits_Id, HasNoUnits " & _
        "From tbl_unit_conversions Where TableName = '" & SQLTableName & "'"
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open strSQL, SQLConnection, adOpenForwardOnly, adLockReadOnly
    
    Do While Not adr.EOF
        
        'If Not adr("HasNoUnits") Then
            adrUnitConversions.AddNew
            adrUnitConversions("SQLTableName") = SQLTableName
            adrUnitConversions("SQLFieldName") = adr("FieldName")
            adrUnitConversions("InternalUnitID") = adr("InternalUnits_Id")
            adrUnitConversions("InternalUnitName") = GetUnitName(Units, adr("InternalUnits_Id"))
            adrUnitConversions("MetricUnitID") = adr("MetricUnits_Id")
            adrUnitConversions("MetricUnitName") = GetUnitName(Units, adr("MetricUnits_Id"))
            adrUnitConversions("ImperialUnitID") = adr("ImperialUnits_Id")
            adrUnitConversions("ImperialUnitName") = GetUnitName(Units, adr("ImperialUnits_Id"))
            adrUnitConversions("APIUnitID") = adr("API_Units_Id")
            adrUnitConversions("APIUnitName") = GetUnitName(Units, adr("API_Units_Id"))
            adrUnitConversions("CustomUnitID") = adr("CustomUnits_Id")
            adrUnitConversions("CustomUnitName") = GetUnitName(Units, adr("CustomUnits_Id"))
            adrUnitConversions("HasNoUnits") = IIf(adr("HasNoUnits") = 1, True, False)
            adrUnitConversions.Update
        'End If
        
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
End Sub

Private Sub Class_Initialize()
        
    'to hold collection of default units
    Set adrUnitConversions = New ADODB.Recordset
    
    With adrUnitConversions.Fields
        .Append "SQLTableName", adChar, 50
        .Append "SQLFieldName", adChar, 50
        .Append "InternalUnitID", adInteger
        .Append "InternalUnitName", adChar, 50
        .Append "MetricUnitID", adInteger
        .Append "MetricUnitName", adChar, 50
        .Append "ImperialUnitID", adInteger
        .Append "ImperialUnitName", adChar, 50
        .Append "APIUnitID", adInteger
        .Append "APIUnitName", adChar, 50
        .Append "CustomUnitID", adInteger
        .Append "CustomUnitName", adChar, 50
        .Append "HasNoUnits", adBoolean
    End With
    
    adrUnitConversions.Open
    
    'create unit converter object
    Set objUC = New PDSIUOM.uomsi
    objUC.Load gstrConnectionString
    
End Sub

Private Function GetUnitName(ByRef Units As ADODB.Recordset, ByVal UnitID As Integer) As String
    
    Units.Filter = "LU_ID = " & CStr(UnitID)
    If Units.RecordCount > 0 Then
        GetUnitName = Units("UNIT_NAME")
    End If
    
End Function
    
Private Sub Class_Terminate()
    
    Set adrUnitConversions = Nothing
    Set objUC = Nothing
    
End Sub
