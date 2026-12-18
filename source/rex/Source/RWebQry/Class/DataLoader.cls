VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DataLoader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : DataLoader
'Abstract       : Responsible to get data from SQL database from certain view object
'Author         : Dany Irawan
'Created        : June 06, 2005
'Dependency     : View
'Modifications
'Oct 03, 05:
'1. Well selector always using 3 tables (Well_Projects, Well_Table, and tblSideTrack)
'

'EAN, 14 Jan 2016
'Change SQL Query for using function

'EAN, 15 Jan 2016
'Change SQL Query for using text

'EAN, 15 Jan 2016
'Get column

Option Explicit

Private Const ERROR_BASE As Long = 100000
Private Const SQL_WELL_SELECTOR_SELECT_CLAUSE As String = "Well_Projects.Project_ID, Well_Projects.Project_Name, " & _
    "Well_Table.Seq, Well_Table.Well, tblSideTrack.HoleID, tblSideTrack.WellType"
Private Const SQL_WELL_SELECTOR_FROM_CLAUSE As String = "Well_Projects " & _
    "inner join Well_Table on Well_Projects.Project_ID = Well_Table.Project_ID " & _
    "inner join tblSideTrack on Well_Table.Seq = tblSideTrack.WellID"
Private Const SQL_WELL_SELECTOR_ORDER_CLAUSE As String = "Well_Projects.Project_Name, Well_Table.Well, tblSideTrack.WellType"

Private objUnit As Unit

'for debug purpose only
Private mvarRefreshMethod As Integer

'EAN, 14 Jan 2016
'declare class
Private objFormulaManager As FormulaManager

Public Property Let RefreshMethod(ByVal Value As Integer)
    mvarRefreshMethod = Value
End Property

'Abstract   : Return recordset based on a view object
Public Function GetDataSet(ByRef View As View, Optional ByVal Top As Long = 0, Optional ByRef RecordCount As Long) As ADODB.Recordset
    
    Const ERROR_SOURCE As String = "DataLoader.GetDataSet"
    
    On Error GoTo ErrorHandler
        
    If View Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "View could not be empty."
    End If
                
    'get record count
    Dim strSQL As String
    strSQL = MakeSQLCount(View)
    
    Dim adr As ADODB.Recordset
    Set adr = GetRecordset(strSQL)

    RecordCount = 0
    If Not adr.EOF Then
        If IsNull(adr(0)) Then
            RecordCount = 0
        Else
            RecordCount = CLng(adr(0))
        End If
    End If

    adr.Close
    Set adr = Nothing
    
    'make query from view object
    strSQL = MakeSQL(View, Top)
                
    'return recordset defined by strSQL
    Set GetDataSet = GetRecordset(strSQL)
    
    View.HasProducedData = True
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
        
End Function

'Abstract   : Return recordset for data selector
Public Function GetWellSelection(ByRef View As View) As ADODB.Recordset
    
    Const ERROR_SOURCE As String = "DataLoader.GetWellSelection"
    
    On Error GoTo ErrorHandler
        
'    If View Is Nothing Then
'        Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "View could not be empty."
'    End If
        
    'make query from view object
    Dim strSQL As String
    strSQL = MakeWellSQL(View)

    'return recordset defined by strSQL
    Set GetWellSelection = GetRecordset(strSQL)
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Return a valid SQL from view object for export result
Public Function MakeSQL(ByRef View As View, ByVal Top As Integer) As String
        
    MakeSQL = MakeSQLSelect(View, Top) & " " & MakeSQLFrom(View) & " " & MakeSQLWhere(View) & " " & MakeSQLOrder(View)
        
End Function

'Abstract   : Return a valid SQL from view object for data selector (well tab)
Private Function MakeWellSQL(ByRef View As View) As String
        
    MakeWellSQL = MakeWellSQLSelect(View) & " " & MakeWellSQLFrom(View) & " " & MakeWellSQLWhere(View) & " " & MakeWellSQLOrder(View)
    
End Function

Private Function MakeSQLCount(ByRef View As View) As String
    
    MakeSQLCount = "Select Count(*) " & MakeSQLFrom(View) & " " & MakeSQLWhere(View)
    
End Function

'Abstract   : Return recordset from a valid SQL
Private Function GetRecordset(ByRef SQL As String) As ADODB.Recordset
    
    Const ERROR_SOURCE As String = "DataLoader.GetRecordset"
    
    On Error GoTo ErrorHandler
    
    'define connection
    Dim adcMain As ADODB.Connection
    Set adcMain = New ADODB.Connection
    
    'define recordset
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseServer
    
    'Debug.Print SQL
    
    'open recordset
    adr.Open SQL, SQLConnection, adOpenForwardOnly, adLockReadOnly
        
    'adr.ActiveConnection = Nothing
    Set GetRecordset = adr
    
    Exit Function
    
ErrorHandler:
        
    Err.Raise Err.Number, ERROR_SOURCE, Err.Description, Err.HelpFile, Err.HelpContext
        
End Function

'Abstract   : Return Select Clause for SQL from view object
Public Function MakeSQLSelect(ByRef View As View, ByVal Top As Integer) As String
    
    'EAN, 15 Jan 2016
    'set var
    Set objFormulaManager = New FormulaManager
    Dim strFieldSelect As String
    Const ERROR_SOURCE As String = "DataLoader.GetDataSet"
    
    'get reference to view fields
    Dim objViewFields As Collection
    Set objViewFields = View.GetViewFields
    
    If objViewFields.Count = 0 Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "There is no column selected."
    End If
    
    'iterate through collection and build select string
    Dim strSelect As String, objField As ViewField, blnFirstIteration As Boolean
    blnFirstIteration = True
            
    For Each objField In objViewFields
        
        If Not blnFirstIteration Then
            strSelect = strSelect & ", "
        Else
            blnFirstIteration = False
        End If
        'EAN, 15 Jan 2016
        'Get column
        strFieldSelect = GetSqlColumnString(Trim$(objField.ViewTableField.Table.TableAlias & ""), Trim$(objField.ViewTableField.SQLFieldName & ""))
        strSelect = strSelect & strFieldSelect
'        If objField.ShowUnit Then
'            If objField.UnitName = "" Then
'                strSelect = strSelect & ",'" & Trim$(objField.ViewTableField.DefaultUnit & "") & "'"
'            Else
'                strSelect = strSelect & ",'" & Trim$(objField.UnitName & "") & "'"
'            End If
'        End If
        
        'Remark by EAN , 14 Jan 2016
        'strSelect = strSelect & objField.ViewTableField.Table.TableAlias & "." & objField.ViewTableField.SQLFieldName
    
    Next objField
        
    If Top > 0 Then
        strSelect = "SELECT TOP " & CStr(Top) & " " & strSelect
    Else
        strSelect = "SELECT " & strSelect
    End If
        
    'return value
    MakeSQLSelect = strSelect
        
End Function

'EAN, 14 Jan 2016
'Change SQL Query for using function
'EAN, 15 Jan 2016
'Change SQL Query for using text
'Change SQL Query for using class FormulaManager
Public Function GetSqlColumnString(ByVal TableName As String, ByVal FieldName As String) As String
    Dim strSplit() As String
    Dim strUnitParam As String
    FieldName = Trim$(FieldName & "")
    TableName = Trim$(TableName & "")
    If (Left(FieldName, 8) = "FORMULA_") Then
       GetSqlColumnString = objFormulaManager.GetFormula(FieldName)
    ElseIf (Left(FieldName, 8) = "UNIT_OF(") Then
       strUnitParam = Mid(FieldName, 9, Len(FieldName) - 9)
       strSplit = Split(strUnitParam, ",")
       GetSqlColumnString = "'" + Trim$(objUnit.GetDefaultUnit(gadrUnits, strSplit(0), strSplit(1))) + "'"
    ElseIf (Left(FieldName, 1) = "'" And Right(FieldName, 1) = "'") Then
       GetSqlColumnString = FieldName
    Else
       GetSqlColumnString = TableName & "." & FieldName
    End If
End Function

'Abstract   : Return From Clause for SQL from view object
Public Function MakeSQLFrom(ByRef View As View) As String
    
    Const ERROR_SOURCE As String = "DataLoader.MakeSQLFrom"
    
    MakeSQLFrom = "FROM "
    
    If View.GetViewFields.Count = 0 Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "There is no column selected."
    End If
    
    If mvarRefreshMethod = 0 Then
        Dim blnIsDynamicJoin As Boolean
        blnIsDynamicJoin = (View.TemplateSource.SQLFromClause = "")
        If Not blnIsDynamicJoin Then
            MakeSQLFrom = MakeSQLFrom & View.TemplateSource.SQLFromClause
        Else
            Dim objLinks As Collection
            Set objLinks = View.GetMinimumConnectedLinks()
            If objLinks.Count = 0 Then
                Dim objViewTable As ViewTable
                Set objViewTable = View.GetViewFields(1).ViewTable
                MakeSQLFrom = MakeSQLFrom & objViewTable.SQLTableName
            Else
                MakeSQLFrom = MakeSQLFrom & MakeSQLFromLinks(objLinks)
            End If
        End If
    'for debug purpose only
    Else
        If mvarRefreshMethod = 1 Then
            MakeSQLFrom = MakeSQLFrom & View.TemplateSource.SQLFromClause
        ElseIf mvarRefreshMethod = 2 Then
            Set objLinks = View.GetMinimumConnectedLinks()
            If objLinks.Count = 0 Then
                Set objViewTable = View.GetViewFields(1).ViewTable
                MakeSQLFrom = MakeSQLFrom & objViewTable.SQLTableName
            Else
                MakeSQLFrom = MakeSQLFrom & MakeSQLFromLinks(objLinks)
            End If
        ElseIf mvarRefreshMethod = 3 Then
            Set objLinks = View.GetViewTableLinks
            If objLinks.Count = 0 Then
                Set objViewTable = View.GetViewFields(1).ViewTable
                MakeSQLFrom = MakeSQLFrom & objViewTable.SQLTableName
            Else
                MakeSQLFrom = MakeSQLFrom & MakeSQLFromLinks(objLinks)
            End If
        End If
    End If
    
End Function

'Abstract   : Return a FROM clause for SQL from a collection of ViewTableLink
Private Function MakeSQLFromLinks(ByRef ViewTableLinks As Collection) As String
    
    Dim intLinkCount As Integer
    intLinkCount = ViewTableLinks.Count
    
    Dim objDoneCollection As Collection
    Set objDoneCollection = New Collection
    
    Dim objViewTableLink As ViewTableLink, strReturn As String, strJoin As String
    While objDoneCollection.Count < intLinkCount
        For Each objViewTableLink In ViewTableLinks
            If Not IsViewTableLinkParsed(objViewTableLink, objDoneCollection) Then
                strReturn = strReturn & ConstructJoinStatement(objViewTableLink, objDoneCollection)
            End If
        Next objViewTableLink
    Wend
    
    MakeSQLFromLinks = strReturn
    
End Function

'Abstract   : Check whether a ViewTableLink object has been processed when constructing a FROM clause
Private Function IsViewTableLinkParsed(ByVal ViewTableLink As ViewTableLink, ByRef DoneCollection As Collection) As Boolean

    Dim objViewTable As ViewTable
    Dim intCounter As Integer
    For Each objViewTable In DoneCollection
        If objViewTable.TableAlias = ViewTableLink.PrimaryTable.TableAlias Then
            intCounter = intCounter + 1
        ElseIf objViewTable.TableAlias = ViewTableLink.ForeignTable.TableAlias Then
            intCounter = intCounter + 1
        End If
    Next objViewTable
    
    IsViewTableLinkParsed = (intCounter = 2)
    
End Function

'Abstract   : Dynamically (depends on table selected) construct a join statement
Private Function ConstructJoinStatement(ByVal ViewTableLink As ViewTableLink, ByRef DoneCollection As Collection) As String
    
    Dim strReturn As String
    If DoneCollection.Count = 0 Then
        With ViewTableLink
            strReturn = .PrimaryTable.SQLTableName & ConstructTableAliasStatement(.PrimaryTable)
            DoneCollection.Add .PrimaryTable
        End With
    End If
       
    Dim objJoinTable As ViewTable, blnIsOnlyOnStatement As Boolean
    Dim blnPrimaryDone As Boolean, blnForeignDone As Boolean, blnIsJoinReversed As Boolean
    blnPrimaryDone = IsViewTableParsed(ViewTableLink.PrimaryTable, DoneCollection)
    blnForeignDone = IsViewTableParsed(ViewTableLink.ForeignTable, DoneCollection)
    
    If blnForeignDone And Not blnPrimaryDone Then
        Set objJoinTable = ViewTableLink.PrimaryTable
        'blnIsJoinReversed = True
    ElseIf Not (blnForeignDone Or blnPrimaryDone) Then
        Exit Function
    ElseIf blnForeignDone And blnPrimaryDone Then
        blnIsOnlyOnStatement = True
    ElseIf Not blnForeignDone And blnPrimaryDone Then
        Set objJoinTable = ViewTableLink.ForeignTable
    End If
    
    If Not objJoinTable Is Nothing Then
        DoneCollection.Add objJoinTable
    End If
    
    With ViewTableLink
        Dim strJoin As String
        If Not blnIsOnlyOnStatement Then
            If .ForeignOuter And .PrimaryOuter Then                 'both outer
                strJoin = "Outer Join"
            ElseIf Not .ForeignOuter And Not .PrimaryOuter Then     'neither outer
                strJoin = "Inner Join"
            ElseIf (.ForeignOuter And Not .PrimaryOuter) Then ' Or blnIsJoinReversed Then
                If blnForeignDone Then
                    strJoin = "Left Outer Join"
                Else
                    strJoin = "Right Outer Join"
                End If
            ElseIf .PrimaryOuter And Not .ForeignOuter Then
                If blnForeignDone Then
                    strJoin = "Right Outer Join"
                Else
                    strJoin = "Left Outer Join"
                End If
            End If
            strReturn = strReturn & " " & strJoin & " " & objJoinTable.SQLTableName & " " & ConstructTableAliasStatement(objJoinTable)
        End If
        
        strReturn = strReturn & " " & " ON " & _
            .PrimaryTable.TableAlias & "." & .PrimaryField & " = " & .ForeignTable.TableAlias & "." & .ForeignField
    End With
    
    ConstructJoinStatement = strReturn
            
End Function

'Abstract   : Check whether a ViewTable object has been processed when constructing Join statement
Private Function IsViewTableParsed(ByVal ViewTable As ViewTable, ByRef DoneCollection As Collection) As Boolean
    
    Dim objViewTable As ViewTable, blnFound As Boolean
    For Each objViewTable In DoneCollection
        If objViewTable.TableAlias = ViewTable.TableAlias Then
            blnFound = True
            Exit For
        End If
    Next objViewTable
    IsViewTableParsed = blnFound
    
End Function

'Abstract   : Return table alias if available
Private Function ConstructTableAliasStatement(ByVal ViewTable As ViewTable) As String
    
    If ViewTable.TableAlias <> ViewTable.SQLTableName Then
        ConstructTableAliasStatement = " As " & ViewTable.TableAlias
    End If
    
End Function

'Abstract   : Return Where clause for SQL from view object
Public Function MakeSQLWhere(ByRef View As View) As String
    
    'get filter for well
    Dim strFilterWell As String
    If View.IsByWell Then
        strFilterWell = MakeSQLFilterForWell(View)
        If strFilterWell = "" Then
            strFilterWell = " 1 = 0"
        End If
    Else
        strFilterWell = ""
    End If
    
    'get filter for fields
    Dim strFilterField As String
    strFilterField = MakeSQLFilterForField(View)
    
    'combine the two filters
    Dim strWhere As String
    If strFilterWell <> "" Then
        strWhere = "WHERE (" & strFilterWell & ")"
    End If
    
    If Trim$(strFilterField) <> "" Then
        strWhere = IIf(strWhere = "", "WHERE ", strWhere & " AND ") & "(" & strFilterField & ")"
    End If
       
    'return value
    MakeSQLWhere = strWhere
    
End Function

'Abstract   : Return filter statement for well
Private Function MakeSQLFilterForWell(ByRef View As View) As String
    
    Const ERROR_SOURCE As String = "DataLoader.MakeSQLFilterForWell"
    
    Dim strFilter As String
    
    'get field name for well filter
    Dim objTables As Collection
    Set objTables = View.GetViewTables
    
    'iterate through table collection and get key field for well
    'we get from the last enabled table
    Dim objTable As ViewTable, strWellField As String
    Dim i As Integer
    
    For i = 1 To objTables.Count
        Set objTable = objTables(i)
        If Not objTable.IsWellSelector Then
            Exit For
        End If
    Next i
    
    If i = 1 Then
        Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "Well selector table could not be found."
    End If
    
    Set objTable = objTables(i - 1)
    strWellField = objTable.SQLTableName & "." & objTable.KeyField
    
    'build well filter
    Dim strWellFilters() As String
    strWellFilters = View.GetWellFilters
    
    Dim strWellFilter As Variant, blnFirstIteration As Boolean
    
    blnFirstIteration = True
    For Each strWellFilter In strWellFilters
        
        If Trim$(CStr(strWellFilter)) <> "" Then
        
            If Not blnFirstIteration Then
                strFilter = strFilter & " OR "
            Else
                blnFirstIteration = False
            End If
            
            'assume filter for well have string type
            strFilter = strFilter & strWellField & " = '" & CStr(strWellFilter) & "'"
        End If
        
    Next strWellFilter
    
    'return value
    MakeSQLFilterForWell = strFilter
                
End Function

'Abstract   : Return filter statement for field
Private Function MakeSQLFilterForField(ByRef View As View) As String
    
    Dim strFilter As String
    
    'build field filter (the ones that constructed explicitly by user)
    Dim objFieldFilters As Collection
    Set objFieldFilters = View.GetFieldFilters
    
    If objFieldFilters Is Nothing Then
        Exit Function
    End If
    
    Dim strLogicOpr As String
    strLogicOpr = IIf(View.LogicalFilterOperator = LogicalAnd, " AND ", " OR ")
    
    If objFieldFilters.Count > 0 Then
        
        Dim objFieldFilter As ViewFilter, strField As String
        Dim blnFirstIteration As Boolean
                
        blnFirstIteration = True
        For Each objFieldFilter In objFieldFilters
                
            If Not blnFirstIteration Then
                strFilter = strFilter & strLogicOpr
            Else
                blnFirstIteration = False
            End If
            
            'Set objViewField = objViewFields(objFieldFilter.Filter.Table.SQLTableName & "-" & objFieldFilter.Filter.SQLFieldName)
            
            strFilter = strFilter & GetFilterStatement(objFieldFilter) ', objViewField)
                        
        Next objFieldFilter
        
    End If

    'return value
    MakeSQLFilterForField = strFilter
    
End Function

'Abstract   : Return Order clause for SQL from view object
Public Function MakeSQLOrder(ByRef View As View) As String

    Dim objSortFields As Collection
    Set objSortFields = View.GetSortFields
    
    If objSortFields Is Nothing Then Exit Function
    If objSortFields.Count = 0 Then
        MakeSQLOrder = ""
        Exit Function
    End If
        
    Dim strOrder As String
    strOrder = "ORDER BY "
        
    Dim objSort As ViewSort, blnFirstIteration As Boolean
    blnFirstIteration = True
    For Each objSort In objSortFields
        
        If Not blnFirstIteration Then
            strOrder = strOrder & ", "
        Else
            blnFirstIteration = False
        End If
            
        strOrder = strOrder & objSort.SortField.Table.TableAlias & "." & objSort.SortField.SQLFieldName
        
        If Not objSort.IsAscending Then
            strOrder = strOrder & " DESC"
        End If
                
    Next objSort
    
    'return value
    MakeSQLOrder = strOrder
    
End Function

'Abstract   : Return a SELECT clause for well selector
Private Function MakeWellSQLSelect(ByRef View As View) As String
    
    Dim objViewTables As Collection
'    Set objViewTables = View.GetViewTables
    
    'iterate through table collection and build select clause
    Dim blnFirstIteration As Boolean
    blnFirstIteration = True
    
    Dim objViewTable As ViewTable, strSelect As String
    strSelect = "SELECT DISTINCT " & SQL_WELL_SELECTOR_SELECT_CLAUSE
    
    'Unremark following lines if you want to use dynamic data selector (not only projects, wells, side track)
'    For Each objViewTable In objViewTables
'
'        If objViewTable.IsWellSelector Then
'
'            If Not blnFirstIteration Then
'                strSelect = strSelect & ", "
'            Else
'                blnFirstIteration = False
'            End If
'
'            strSelect = strSelect & objViewTable.SQLTableName & "." & objViewTable.KeyField & ", "
'            strSelect = strSelect & objViewTable.SQLTableName & "." & objViewTable.AliasField
'
'        End If
'
'    Next objViewTable
    
    'return value
    MakeWellSQLSelect = strSelect
        
End Function

'Abstract   : Return From Clause for SQL from view object
Private Function MakeWellSQLFrom(ByRef View As View) As String
                       
    MakeWellSQLFrom = "FROM " & SQL_WELL_SELECTOR_FROM_CLAUSE
    
    'Unremark the following if you want to use static from clause in View object
    'MakeWellSQLFrom = "FROM " & View.TemplateSource.SQLFromClause
    
    'If IsWellTableExist(View) Then
        MakeWellSQLFrom = MakeWellSQLFrom & " Inner Join Well_User_Sec On Well_User_Sec.Well_ID = Well_Table.Seq"
    'End If
            
End Function

Private Function MakeWellSQLWhere(ByRef View As View) As String
    
    'If IsWellTableExist(View) Then
        MakeWellSQLWhere = "Where Well_User_Sec.Sec_User = '" & gstrUserID & "'"
    'End If
            
End Function

'Abstract   : Check whether WELL_TABLE table exist in collection of tables
Private Function IsWellTableExist(ByRef View As View) As Boolean
    
    Dim objTables As Collection
    Set objTables = View.GetViewTables
    
    Dim objTable As ViewTable, blnFound As Boolean
    For Each objTable In objTables
        If UCase$(Trim$(objTable.SQLTableName)) = "WELL_TABLE" Then
            blnFound = True
            Exit For
        End If
    Next objTable
    
    IsWellTableExist = blnFound
    
End Function

'Abstract   : Return an ORDER clause for data selector
Private Function MakeWellSQLOrder(ByRef View As View) As String
    
    Dim objViewTables As Collection
'    Set objViewTables = View.GetViewTables
    
    'iterate through table collection and build select clause
    Dim blnFirstIteration As Boolean
    blnFirstIteration = True
    
    Dim strOrder As String
    strOrder = "ORDER BY " & SQL_WELL_SELECTOR_ORDER_CLAUSE
    
    'Unremark following lines if you want to use dynamic data selector (not only projects, wells, side track)
'    Dim objTable As ViewTable
'
'    For Each objTable In objViewTables
'
'        If objTable.IsWellSelector Then
'
'            If Not blnFirstIteration Then
'                strOrder = strOrder & ", "
'            Else
'                blnFirstIteration = False
'            End If
'
'            strOrder = strOrder & objTable.SQLTableName & "." & objTable.AliasField
'
'        End If
'
'    Next objTable
    
    'return value
    MakeWellSQLOrder = strOrder
        
End Function

'Abstract   : Return filter statement for one field filter (something like field = 'abc')
Private Function GetFilterStatement(ByRef FieldFilter As ViewFilter) As String ', ByRef ViewField As ViewField) As String

    Dim strReturn As String
    
    If FieldFilter.Operator = 7 Or FieldFilter.Operator = 8 Then
        strReturn = "IsNull(" & FieldFilter.Filter.Table.TableAlias & "." & FieldFilter.Filter.SQLFieldName & ", '')"
    Else
        strReturn = FieldFilter.Filter.Table.TableAlias & "." & FieldFilter.Filter.SQLFieldName
    End If
    
    Select Case FieldFilter.Operator
        Case 0
            If FieldFilter.Filter.DataType = DataTypeBoolean Then
                strReturn = strReturn & " = 1 "
            Else
                strReturn = strReturn & " = "
            End If
        Case 1
            If FieldFilter.Filter.DataType = DataTypeBoolean Then
                strReturn = strReturn & " = 0 "
            Else
                strReturn = strReturn & " > "
            End If
        Case 2
            strReturn = strReturn & " >= "
        Case 3
            strReturn = strReturn & " < "
        Case 4
            strReturn = strReturn & " <= "
        Case 5
            strReturn = strReturn & " LIKE '%"
        Case 6
            strReturn = strReturn & " LIKE '"
        Case 7
            strReturn = strReturn & " = "
        Case 8
            strReturn = strReturn & " <> "
    End Select
    
    Dim varValue As Variant
    'If FieldFilter.Filter.UnitGroup > 0 Then
        Dim strUnit As String
        'If Trim$(ViewField.UnitName) = "" Then
            strUnit = Trim$(FieldFilter.Filter.DefaultUnit)
        'Else
        '    strUnit = Trim$(ViewField.UnitName)
        'End If
        
    '    varValue = objUnit.ConvertFromSI(FieldFilter.Filter.Table.SQLTableName, _
                                    FieldFilter.Filter.SQLFieldName, FieldFilter.Value, _
                                   strUnit)
    'Else
        varValue = FieldFilter.Value
    'End If
    
    Select Case FieldFilter.Filter.DataType
        Case DataTypeEnum.DataTypeString
            If FieldFilter.Operator = 5 Or FieldFilter.Operator = 6 Then
                strReturn = strReturn & Replace(CStr(varValue), "'", "''") & "%'"
            Else
                strReturn = strReturn & "'" & Replace(CStr(varValue), "'", "''") & "'"
            End If
        Case DataTypeEnum.DataTypeDecimal, DataTypeEnum.DataTypeInteger, DataTypeFloatingPoint
            strReturn = strReturn & CStr(varValue)
        Case DataTypeEnum.DataTypeDate
            strReturn = strReturn & "'" & Format$(CDate(varValue), "yyyyMMdd hh:mm:ss") & "'"
        Case DataTypeEnum.DataTypeBoolean
            'do nothing
        Case Else
            strReturn = strReturn & "'" & Replace(CStr(varValue), "'", "''") & "'"
    End Select
    
    GetFilterStatement = strReturn
    
End Function

Private Sub Class_Initialize()
    Set objUnit = New Unit
End Sub

Private Sub Class_Terminate()
    Set objUnit = Nothing
End Sub
