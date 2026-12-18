VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "View"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : View
'Abstract       : A representation of template to user
'Author         : Dany Irawan
'Created        : June 03, 2005
'Dependency     : ViewTable, ViewFilter, ViewField, Template
'Modifications  :

#If False Then
   Dim Count
#End If

Option Explicit

Public Enum LogicalOperator
    LogicalAnd
    LogicalOR
End Enum

Public Type SQL
    Select As String
    From As String
    Where As String
    Order As String
End Type

Private Const ERROR_BASE As Long = 1700000
Private Const TABLE_NAME_WELL_PROJECT = "WELL_PROJECTS"
Private Const TABLE_NAME_WELL = "WELL_TABLE"
Private Const TABLE_NAME_WELL_SIDETRACK = "TBLSIDETRACK"

Private mvarVersionMajor As Integer
Private mvarVersionMinor As Integer

Private mvarBaseTemplate As Template
Private mvarWellFilters() As String
Private mvarViewTables As Collection
Private mvarViewFields As Collection
Private mvarFieldFilters As Collection
Private mvarSortFields As Collection
Private mvarExportFileName As String
Private mvarIsDirty As Boolean
Private mvarHasProducedData As Boolean
Private mvarLogicalFilterOperator As LogicalOperator
Private mvarViewTableLinks As Collection
Private mvarAdditionalViewTableLinks As Collection
Private mvarIsHeader As Boolean
Private mvarIsUnit As Boolean
Private mvarDestination As String      '0: Text File; 1: Clipboard; 2: Excel
Private mvarSQL As SQL
Private mvarAxesY As ViewField
Private mvarAxesX As Collection
Private mvarGraphGrouping As ViewField
Private mvarGraphControl As PDSIGraph
Private mvarIsPivot As Boolean 'Add YFC 20250901 Variable Pivot

Public Property Get VersionMajor() As Integer
    VersionMajor = mvarVersionMajor
End Property

Public Property Let VersionMajor(ByVal value As Integer)
    mvarVersionMajor = value
End Property

Public Property Get VersionMinor() As Integer
    VersionMinor = mvarVersionMinor
End Property

Public Property Let VersionMinor(ByVal value As Integer)
    mvarVersionMinor = value
End Property

'Abstract   : The template on which this view based
Public Property Set TemplateSource(ByVal value As Template)
    Set mvarBaseTemplate = value
End Property

Public Property Let TemplateSource(ByVal value As Template)
    Set mvarBaseTemplate = value
End Property

Public Property Get TemplateSource() As Template
    Set TemplateSource = mvarBaseTemplate
End Property

Public Property Let ExportFileName(ByVal value As String)
    mvarExportFileName = value
End Property

Public Property Get ExportFileName() As String
    ExportFileName = mvarExportFileName
End Property

Public Property Let LogicalFilterOperator(ByVal value As LogicalOperator)
    If value <> mvarLogicalFilterOperator Then
        mvarLogicalFilterOperator = value
        mvarIsDirty = True
        mvarHasProducedData = False
    End If
End Property

Public Property Get LogicalFilterOperator() As LogicalOperator
    LogicalFilterOperator = mvarLogicalFilterOperator
End Property

Public Property Get IsDirty() As Boolean
    IsDirty = mvarIsDirty
End Property

Public Property Let IsDirty(ByVal value As Boolean)
    mvarIsDirty = value
    mvarHasProducedData = False
End Property

Public Property Get HasProducedData() As Boolean
    HasProducedData = mvarHasProducedData
End Property

Public Property Let HasProducedData(ByVal value As Boolean)
    mvarHasProducedData = value
End Property

Public Property Get IsHeader() As Boolean
    IsHeader = mvarIsHeader
End Property

Public Property Let IsHeader(ByVal value As Boolean)
    mvarIsDirty = (mvarIsHeader <> value)
    mvarIsHeader = value
End Property

Public Property Get IsUnit() As Boolean
    IsUnit = mvarIsUnit
End Property

Public Property Let IsUnit(ByVal value As Boolean)
    mvarIsDirty = (mvarIsUnit <> value)
    mvarIsUnit = value
End Property

'Add YFC 20250901 Variable Pivot
Public Property Get IsPivot() As Boolean
    IsPivot = mvarIsPivot
End Property

Public Property Let IsPivot(ByVal value As Boolean)
    mvarIsPivot = value
End Property
'Add YFC 20250901 Variable Pivot

Public Property Get Destination() As String
    Destination = mvarDestination
End Property

Public Property Let Destination(ByVal value As String)
    mvarIsDirty = (mvarDestination <> value)
    mvarDestination = value
End Property

Public Property Get SQL() As SQL
    SQL = mvarSQL
End Property

Public Property Let SQL(ByRef value As SQL)
    mvarSQL = value
End Property

Public Property Get AxesY() As ViewField
    Set AxesY = mvarAxesY
End Property

Public Property Let AxesY(ByVal value As ViewField)
    Set mvarAxesY = value
End Property

Public Property Set AxesY(ByVal value As ViewField)
    Set mvarAxesY = value
End Property

Public Property Get GraphGrouping() As ViewField
    Set GraphGrouping = mvarGraphGrouping
End Property

Public Property Let GraphGrouping(ByVal value As ViewField)
    Set mvarGraphGrouping = value
End Property

Public Property Set GraphGrouping(ByVal value As ViewField)
    Set mvarGraphGrouping = value
End Property

Friend Property Get GraphControl() As PDSIGraph
    Set GraphControl = mvarGraphControl
End Property

Friend Property Let GraphControl(ByRef value As PDSIGraph)
    Set mvarGraphControl = value
End Property

Friend Property Set GraphControl(ByRef value As PDSIGraph)
    Set mvarGraphControl = value
End Property

'Abstract   : Class initialization
Public Sub Init(ByVal ViewTables As Collection)
    
    Const ERROR_SOURCE As String = "View.Init"
    
    'ViewTable collection could not be set more than once
    If Not (mvarViewTables Is Nothing) Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Unable to initialize View, ViewTable collection is already exist."
    End If
    
    'check the type of each object in collection
    Dim obj As Object
    For Each obj In ViewTables
        If Not (TypeOf obj Is ViewTable) Then
            Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "Unable to initialize View, expected ViewTable but " & TypeName(obj) & " is found."
        End If
    Next obj
        
    'assign to our local collection
    Set mvarViewTables = ViewTables
    
    ReDim mvarWellFilters(0)
                
End Sub

'Abstract   : Return a copy of ViewTable collection
Public Function GetViewTables() As Collection

    'define a new collection for return value
    Dim objCol As Collection
    Set objCol = New Collection
    
    'iterate through collection of view table and insert into new collection
    Dim objViewTable As ViewTable
    For Each objViewTable In mvarViewTables
        objCol.Add objViewTable, objViewTable.TableAlias
    Next objViewTable
    
    'return collection
    Set GetViewTables = objCol
    
End Function

'Abstract   : Return reference to ViewField collection
Public Function GetViewFields() As Collection
    
    Set GetViewFields = mvarViewFields
    
End Function

'Abstract   : Update reference to ViewField collection
Public Sub SetViewFields(ByVal ViewFields As Collection)

    Const ERROR_SOURCE As String = "View.SetViewFields"
    
    'check the type of each object in collection
    Dim obj As Object
    For Each obj In ViewFields
        If Not (TypeOf obj Is ViewField) Then
            Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Unable update ViewField collection, expected ViewField but " & TypeName(obj) & " is found."
        End If
    Next obj
    
    'mvarIsDirty = IsViewFieldsChanged(ViewFields)
    'If mvarIsDirty Then
    '    mvarHasProducedData = False
    'End If
    Dim i As Integer, intFieldsCount As Integer
    If Not mvarViewFields Is Nothing Then
    If ViewFields.Count < mvarViewFields.Count Then ' a field is removed
        intFieldsCount = ViewFields.Count
        For i = 1 To intFieldsCount
            If ViewFields(i).Sequence <> i Then
                Exit For
            End If
        Next i
        If i <= intFieldsCount Then
            Dim objRemovedField As ViewField
            Set objRemovedField = mvarViewFields(i)
            RemoveViewFieldFromAxes objRemovedField
            RemoveViewFieldFromGraphGrouping objRemovedField
        End If
    End If
    End If
    Set mvarViewFields = ViewFields
    intFieldsCount = mvarViewFields.Count
    For i = 1 To intFieldsCount
        mvarViewFields(i).Sequence = i
    Next i
    
    UpdateViewFilters
    UpdateViewSorts
        
End Sub

Private Sub RemoveViewFieldFromAxes(ByRef RemovedField As ViewField)
    
    'remove from axes-y
    If Not mvarAxesY Is Nothing Then
        If mvarAxesY.Sequence = RemovedField.Sequence Then
            Set mvarAxesY = Nothing
        End If
    End If
    
    'remove from axes-x
    If Not mvarAxesX Is Nothing Then
        Dim objField As ViewField, i As Integer, intFieldsCount As Integer
        intFieldsCount = mvarAxesX.Count
        For i = intFieldsCount To 1 Step -1
            If mvarAxesX(i).Sequence = RemovedField.Sequence Then
                mvarAxesX.Remove i
                Exit For
            End If
        Next i
    End If
    
End Sub

Private Sub RemoveViewFieldFromGraphGrouping(ByRef RemovedField As ViewField)
    
    If Not mvarGraphGrouping Is Nothing Then
        If mvarGraphGrouping.Sequence = RemovedField.Sequence Then
            Set mvarGraphGrouping = Nothing
        End If
    End If
    
End Sub

Public Function GetViewTableLinks() As Collection
    
    Set GetViewTableLinks = mvarViewTableLinks
    
End Function

Public Sub SetViewTableLinks(ByVal ViewTableLinks As Collection)
    
    Set mvarViewTableLinks = ViewTableLinks
    
End Sub

Public Function GetAdditionalViewTableLinks() As Collection
    
    Set GetAdditionalViewTableLinks = mvarAdditionalViewTableLinks
    
End Function

Public Sub SetAdditionalViewTableLinks(ByVal ViewTableLinks As Collection)
    
    Set mvarAdditionalViewTableLinks = ViewTableLinks
    
End Sub

'Abstract   : Check each ViewFilter, if it contains reference to unselected ViewTableField, remove it
Private Sub UpdateViewFilters()
    
    If mvarViewFields Is Nothing Then
        Set mvarFieldFilters = New Collection
        Exit Sub
    End If
    
    Dim intFieldsCount As Integer
    intFieldsCount = mvarViewFields.Count
    
    Dim intFiltersCount As Integer, i As Integer, j As Integer
    Dim objFilter As ViewFilter, objField As ViewField
    
    If Not mvarFieldFilters Is Nothing Then
        intFiltersCount = mvarFieldFilters.Count
        For i = intFiltersCount To 1 Step -1
            Set objFilter = mvarFieldFilters(i)
            For j = 1 To intFieldsCount
                Set objField = mvarViewFields(j)
                If objField.ViewTable.SQLTableName = objFilter.Filter.Table.SQLTableName Then
                    If objField.ViewTableField.SQLFieldName = objFilter.Filter.SQLFieldName Then
                        Exit For
                    End If
                End If
            Next j
            If j > intFieldsCount Then
                mvarFieldFilters.Remove i
            End If
        Next i
    End If
    
End Sub

'Abstract   : Check ViewSort collection, if it contains reference to unselected ViewTableField, remove it
Private Sub UpdateViewSorts()
    
    If mvarViewFields Is Nothing Then
        Set mvarSortFields = New Collection
        Exit Sub
    End If
    
    Dim intFieldsCount As Integer
    intFieldsCount = mvarViewFields.Count
    
    Dim intSortsCount As Integer, i As Integer, j As Integer
    Dim objSort As ViewSort, objField As ViewField
    
    If Not mvarSortFields Is Nothing Then
        intSortsCount = mvarSortFields.Count
        For i = intSortsCount To 1 Step -1
            Set objSort = mvarSortFields(i)
            For j = 1 To intFieldsCount
                Set objField = mvarViewFields(j)
                If objField.ViewTable.SQLTableName = objSort.SortField.Table.SQLTableName Then
                    If objField.ViewTableField.SQLFieldName = objSort.SortField.SQLFieldName Then
                        Exit For
                    End If
                End If
            Next j
            If j > intFieldsCount Then
                mvarSortFields.Remove i
            End If
        Next i
    End If
    
End Sub

Private Function IsViewFieldsChanged(ByRef ViewFields As Collection) As Boolean
        
    IsViewFieldsChanged = False
    
    If mvarViewFields Is Nothing Then
        If Not ViewFields Is Nothing Then
            IsViewFieldsChanged = True
            Exit Function
        End If
    Else
    
        If ViewFields Is Nothing Then
            IsViewFieldsChanged = True
            Exit Function
        Else
            
            Dim intMaxPrev As Integer, intMaxCurrent As Integer
            intMaxPrev = mvarViewFields.Count
            intMaxCurrent = ViewFields.Count
            If intMaxPrev <> intMaxCurrent Then
                IsViewFieldsChanged = True
                Exit Function
            End If
            
            Dim i As Integer, objOldViewField As ViewField, objCurrentViewField As ViewField
            For i = 1 To intMaxCurrent
                Set objOldViewField = mvarViewFields(i)
                Set objCurrentViewField = ViewFields(i)
                
                If objOldViewField.ViewTable.SQLTableName <> objCurrentViewField.ViewTable.SQLTableName Then
                    Exit For
                ElseIf objOldViewField.ViewTableField.SQLFieldName <> objCurrentViewField.ViewTableField.SQLFieldName Then
                    Exit For
                ElseIf objOldViewField.FieldAlias <> objCurrentViewField.FieldAlias Then
                    Exit For
                ElseIf objOldViewField.FormatString <> objCurrentViewField.FormatString Then
                    Exit For
                ElseIf objOldViewField.MaxLength <> objCurrentViewField.MaxLength Then
                    Exit For
                ElseIf objOldViewField.StartInNewLine <> objCurrentViewField.StartInNewLine Then
                    Exit For
                ElseIf objOldViewField.SuppressDuplicate <> objOldViewField.SuppressDuplicate Then
                    Exit For
                ElseIf objOldViewField.UnitName <> objOldViewField.UnitName Then
                    Exit For
                'EAN, 15 Jan 2015
                ElseIf objOldViewField.ShowUnit <> objCurrentViewField.ShowUnit Then
                    Exit For
                End If
            Next i
            
            If i <= intMaxCurrent Then
                IsViewFieldsChanged = True
            End If
            
        End If
    End If
    
End Function

'Abstract   : Return array of string represent well filters
Public Function GetWellFilters() As String()
    
    GetWellFilters = mvarWellFilters
    
End Function

'Abstract   : Update well filters
Public Sub SetWellFilters(ByVal value As Variant)
    
    mvarWellFilters = value
    'mvarIsDirty = True
    mvarHasProducedData = False
    
End Sub

'Abstract   : Move an object in ViewField collection to new position (the position is zero based)
Public Sub SetFieldSequence(ByVal field As ViewField, ByVal Position As Integer)

    Const ERROR_SOURCE As String = "View.SetFieldSequence"
        
    'if new position greater than amount of item in collection, throw an exception
    If Position > mvarViewFields.Count Then
        Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "Position exceeding collection members."
    End If
    
    'define a collection for return value
    Dim objCol As Collection
    Set objCol = New Collection
    
    Dim i As Integer, objViewField As ViewField
    i = 1
    
    Dim intOldPosition As Integer, strKey As String
    'intOldPosition = GetViewFieldPosition(Field)
    intOldPosition = field.Sequence
    
    If intOldPosition = Position Then
        Exit Sub
    End If
        
    Dim intFactor As Integer, intTemp As Integer
    intFactor = IIf(intOldPosition < Position, 1, -1)
    
    strKey = field.ViewTable.SQLTableName & "-" & field.ViewTableField.SQLFieldName
    
    For i = intOldPosition To (Position - intFactor) Step intFactor
        
        'swap objects
        mvarViewFields.Remove i
        
        If intFactor > 0 Then
            mvarViewFields.Add field, , , i
        Else
            mvarViewFields.Add field, , i + intFactor
        End If
                        
        'swap sequence
'        intTemp = mvarViewFields(i + intFactor).ViewTableField.Sequence
'        mvarViewFields(i + intFactor).ViewTableField.Sequence = mvarViewFields(i).ViewTableField.Sequence
'        mvarViewFields(i).ViewTableField.Sequence = intTemp

        intTemp = mvarViewFields(i + intFactor).Sequence
        mvarViewFields(i + intFactor).Sequence = mvarViewFields(i).Sequence
        mvarViewFields(i).Sequence = intTemp
                    
        Set field = mvarViewFields(i + intFactor)
        
    Next i
    
    mvarIsDirty = True
    mvarHasProducedData = False
    
End Sub

Private Function IsViewFieldObjectEqual(ByRef Field1 As ViewField, ByRef Field2 As ViewField) As Boolean
    
    IsViewFieldObjectEqual = False
    
    If Field1.ViewTable.SQLTableName = Field2.ViewTable.SQLTableName _
        And Field1.ViewTableField.SQLFieldName = Field2.ViewTableField.SQLFieldName Then
        
        IsViewFieldObjectEqual = True
    End If
        
End Function

Private Function GetViewFieldPosition(ByRef field As ViewField) As Integer
    
    Dim i As Integer, intMax As Integer
    intMax = mvarViewFields.Count
    
    For i = 1 To intMax
        If IsViewFieldObjectEqual(mvarViewFields(i), field) Then
            Exit For
        End If
    Next i
        
    GetViewFieldPosition = IIf(i <= intMax, i, -1)
    
End Function

Public Function GetFieldFilters() As Collection

    Dim objFilters As Collection
    Set objFilters = New Collection
    
    If Not mvarFieldFilters Is Nothing Then
        
        Dim intMax As Integer
        intMax = mvarFieldFilters.Count
        
        Dim i As Integer, obj As ViewFilter
        For i = 1 To intMax
            Set obj = mvarFieldFilters(i)
            objFilters.Add obj
        Next i
        
    End If
    
    Set GetFieldFilters = objFilters
    
End Function

Public Function SetFieldFilters(ByVal value As Collection)
    
    Const ERROR_SOURCE As String = "View.SetFieldFilters"
    
    'validate sort fields
    If Not value Is Nothing Then

        Dim i As Integer, obj As ViewFilter
        Dim intMax As Integer

        intMax = value.Count
        
        For i = 1 To intMax

            Set obj = value.Item(i)
            
            If obj.Filter.DataType = DataTypeLongString Then
                Err.Raise vbObjectError + ERROR_BASE + 500, _
                    ERROR_SOURCE, _
                    "Column " & obj.Filter.FieldAlias & " could not be used as a filter."
            End If
                        
        Next i
        
    End If
    
    mvarIsDirty = IsFilterChanged(value)
    If mvarIsDirty Then
        mvarHasProducedData = False
    End If
    Set mvarFieldFilters = value
    
End Function

Private Function IsFilterChanged(ByRef Filters As Collection) As Boolean
    
    IsFilterChanged = False
    
    If mvarFieldFilters Is Nothing Then
        If Not Filters Is Nothing Then
            IsFilterChanged = True
            Exit Function
        End If
    Else
    
        If Filters Is Nothing Then
            IsFilterChanged = True
            Exit Function
        Else
            
            Dim intMaxPrev As Integer, intMaxCurrent As Integer
            intMaxPrev = mvarFieldFilters.Count
            intMaxCurrent = Filters.Count
            If intMaxPrev <> intMaxCurrent Then
                IsFilterChanged = True
                Exit Function
            End If
            
            Dim i As Integer, objOldFilter As ViewFilter, objCurrentFilter As ViewFilter
            For i = 1 To intMaxCurrent
                Set objOldFilter = mvarFieldFilters(i)
                Set objCurrentFilter = Filters(i)
                
                If objOldFilter.Filter.SQLFieldName <> objCurrentFilter.Filter.SQLFieldName Then
                    Exit For
                ElseIf objOldFilter.Operator <> objCurrentFilter.Operator Then
                    Exit For
                ElseIf objOldFilter.value <> objCurrentFilter.value Then
                    Exit For
                End If
            
            Next i
            
            If i <= intMaxCurrent Then
                IsFilterChanged = True
            End If
            
        End If
        
    End If
    
End Function

Public Function GetSortFields() As Collection

    Set GetSortFields = mvarSortFields
    
End Function

Public Function SetSortFields(ByVal value As Collection)
    
    Const ERROR_SOURCE As String = "View.SetSortFields"
            
    'validate sort fields
    If Not value Is Nothing Then
        
        If value.Count > 0 Then
        
            Dim i As Integer, obj1 As ViewSort, obj2 As ViewSort
            Dim j As Integer
            Dim intMax As Integer
    
            intMax = value.Count
            
            For i = 1 To intMax
    
                Set obj1 = value.Item(i)
                
                If obj1.SortField.DataType = DataTypeLongString Then
                    Err.Raise vbObjectError + ERROR_BASE + 500, _
                        ERROR_SOURCE, _
                        "Column " & obj1.SortField.FieldAlias & " could not be used  as sort field."
                End If
                
                If intMax > 1 Then
                    For j = (i + 1) To intMax
                        Set obj2 = value.Item(j)
                        If obj1.SortField.SQLFieldName = obj2.SortField.SQLFieldName Then
                            Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "Column could not be used twice for sort."
                        End If
                    Next j
                End If
                
            Next i
            
        End If
        
    End If
    
    mvarIsDirty = IsSortChanged(value)
    If mvarIsDirty Then
        mvarHasProducedData = False
    End If
    Set mvarSortFields = value
    
End Function

Private Function IsSortChanged(ByRef SortFields As Collection) As Boolean
    
    IsSortChanged = False
    
    If mvarSortFields Is Nothing Then
        If Not SortFields Is Nothing Then
            IsSortChanged = True
            Exit Function
        End If
    Else
    
        If SortFields Is Nothing Then
            IsSortChanged = True
            Exit Function
        Else
            
            Dim intMaxPrev As Integer, intMaxCurrent As Integer
            intMaxPrev = mvarSortFields.Count
            intMaxCurrent = SortFields.Count
            If intMaxPrev <> intMaxCurrent Then
                IsSortChanged = True
                Exit Function
            End If
            
            Dim i As Integer, objOldSort As ViewSort, objCurrentSort As ViewSort
            For i = 1 To intMaxCurrent
                Set objOldSort = mvarSortFields(i)
                Set objCurrentSort = SortFields(i)
                If objOldSort.SortField.SQLFieldName <> objCurrentSort.SortField.SQLFieldName Then
                    Exit For
                ElseIf objOldSort.IsAscending <> objCurrentSort.IsAscending Then
                    Exit For
                End If
            Next i
            
            If i <= intMaxCurrent Then
                IsSortChanged = True
                Exit Function
            End If
            
        End If
    
    End If
    
End Function

Public Function GetAxesX() As Collection
    
    Set GetAxesX = mvarAxesX
    
End Function

Public Sub SetAxesX(ByVal AxesX As Collection)
    
    Set mvarAxesX = AxesX
    
End Sub

Public Function IsByWell() As Boolean
            
    IsByWell = False
    
    If mvarViewTables.Count < 3 Then
        Exit Function
    End If
    
    Dim objTable As ViewTable
    Set objTable = mvarViewTables(1)
    If Trim$(UCase$(objTable.SQLTableName)) <> TABLE_NAME_WELL_PROJECT Then
        Exit Function
    End If
    
    Set objTable = mvarViewTables(2)
    If Trim$(UCase$(objTable.SQLTableName)) <> TABLE_NAME_WELL Then
        Exit Function
    End If
    
    Set objTable = mvarViewTables(3)
    If Trim$(UCase$(objTable.SQLTableName)) <> TABLE_NAME_WELL_SIDETRACK Then
        Exit Function
    End If
                
    IsByWell = True
    
End Function

Public Sub CreateDuplicateField(ByVal ViewField As ViewField)
        
    Dim objViewField As ViewField
    Set objViewField = ViewField.Clone
    
    objViewField.Sequence = mvarViewFields.Count + 1
    mvarViewFields.Add objViewField, "Key:" & CStr(objViewField.Sequence)
    
    mvarIsDirty = True
    mvarHasProducedData = False
    
End Sub

Public Function IsViewFieldDuplicated(ByVal ViewField As ViewField) As Boolean
    
    Dim intMax As Integer
    intMax = mvarViewFields.Count
    
    Dim objViewField As ViewField, i As Integer
    For i = 1 To intMax
        Set objViewField = mvarViewFields(i)
        If i <> ViewField.Sequence Then
            If objViewField.ViewTable.SQLTableName = ViewField.ViewTable.SQLTableName Then
                If objViewField.ViewTableField.SQLFieldName = ViewField.ViewTableField.SQLFieldName Then
                    Exit For
                End If
            End If
        End If
    Next i
    
    IsViewFieldDuplicated = (i <= intMax)
                
End Function

'Abstract   : Get a minimum connected graph for a collection of connected links
Public Function GetMinimumConnectedLinks() As Collection
            
    Dim intArraySize As Integer
    intArraySize = mvarViewTables.Count
            
    'transform our collection of ViewTableLink into a two dimensional array
    Dim ArrayForGraph() As ViewTableLink
    ReDim ArrayForGraph(1 To intArraySize, 1 To intArraySize)
    Dim objViewTableLink As ViewTableLink
    For Each objViewTableLink In mvarViewTableLinks
        Set ArrayForGraph(objViewTableLink.PrimaryTable.Sequence, objViewTableLink.ForeignTable.Sequence) = objViewTableLink
    Next objViewTableLink
    
    'Clipboard.Clear
    'DrawGraph ArrayForGraph
    'parsing array of ViewTableLink and build a collection of minimum link
    Dim objRequiredTables As Collection
    Set objRequiredTables = GetRequiredViewTables()
                                
    Dim i As Integer, j As Integer, intLinkCounter As Integer
    Dim intLastRow As Integer, intLastCol As Integer, blnSkip As Boolean
    Dim blnKeepGoing As Boolean
    blnKeepGoing = True
    
    While blnKeepGoing
        blnKeepGoing = False
        For i = 1 To intArraySize
            blnSkip = IsViewTableRequired(mvarViewTables(i), objRequiredTables)
            If Not blnSkip Then
                intLinkCounter = 0
                For j = 1 To intArraySize
                    If Not ArrayForGraph(i, j) Is Nothing Then
                        intLinkCounter = intLinkCounter + 1
                        intLastRow = i
                        intLastCol = j
                    End If
                    If Not ArrayForGraph(j, i) Is Nothing Then
                        intLinkCounter = intLinkCounter + 1
                        intLastRow = j
                        intLastCol = i
                    End If
                Next j
                If intLinkCounter = 1 Then
                    If Not blnSkip Then
                        Set ArrayForGraph(intLastRow, intLastCol) = Nothing
                        blnKeepGoing = True
                    End If
                End If
            End If
        Next i
    Wend
    'DrawGraph ArrayForGraph
    'construct return value from the array
    Dim objLinkCollection As Collection
    Set objLinkCollection = New Collection
    For i = 1 To intArraySize
        For j = 1 To intArraySize
            If Not ArrayForGraph(i, j) Is Nothing Then
                objLinkCollection.Add ArrayForGraph(i, j)
            End If
        Next
    Next i
    
    Set objRequiredTables = Nothing
    Set GetMinimumConnectedLinks = objLinkCollection
    
End Function

Private Function DrawGraph(ArrayOfGraph As Variant)
    
    Dim i As Integer, strRow As String, j As Integer
    For i = 1 To UBound(ArrayOfGraph, 1)
        If i > 1 Then
            strRow = strRow & vbCrLf
        End If
        strRow = strRow & mvarViewTables(i).SQLTableName
        For j = 1 To UBound(ArrayOfGraph, 1)
            strRow = strRow & vbTab
            If ArrayOfGraph(i, j) Is Nothing Then
                strRow = strRow & "0"
            Else
                strRow = strRow & "1"
            End If
        Next j
        Debug.Print mvarViewTables(i).SQLTableName & ": " & strRow
    Next i
    
    Clipboard.SetText strRow
    
End Function

'Abstract   : Return collection of required table (that is, the table whose field selected in the query)
Private Function GetRequiredViewTables() As Collection
    
    Dim objViewTables As Collection
    Set objViewTables = New Collection
    
    Dim objViewField As ViewField, objViewTable As ViewTable, blnExist As Boolean
    For Each objViewField In mvarViewFields
        AddViewTableToCollection objViewTables, objViewField.ViewTable
    Next objViewField
    
    If IsByWell Then
                
        Set objViewTable = mvarViewTables(TABLE_NAME_WELL_SIDETRACK)
        AddViewTableToCollection objViewTables, objViewTable
        
    End If
    
    Set GetRequiredViewTables = objViewTables
    
End Function

'Abstract   : Add a ViewTable object to collection only if it has not already exist
Private Sub AddViewTableToCollection(ByRef ViewTables As Collection, ByVal ViewTable As ViewTable)
        
    Dim blnExist As Boolean, objViewTable As ViewTable
    blnExist = False
    For Each objViewTable In ViewTables
        If objViewTable.TableAlias = ViewTable.TableAlias Then
            blnExist = True
            Exit For
        End If
    Next objViewTable
    If Not blnExist Then
        ViewTables.Add ViewTable
    End If
    
End Sub

'Abstract   : Check whether a ViewTable has one or more of it's field selected
Private Function IsViewTableRequired(ByVal ViewTable As ViewTable, ByRef RequiredTables As Collection) As Boolean
        
    Dim objViewTable As ViewTable, blnFound As Boolean
    blnFound = False
    For Each objViewTable In RequiredTables
        If objViewTable.TableAlias = ViewTable.TableAlias Then
            blnFound = True
            Exit For
        End If
    Next objViewTable
    IsViewTableRequired = blnFound
    
End Function

Private Sub Class_Initialize()
    
    mvarLogicalFilterOperator = LogicalAnd
    Set mvarAdditionalViewTableLinks = New Collection
    
End Sub

'Abstract   : Release references from memory
Private Sub Class_Terminate()
    
    Set mvarViewTables = Nothing
    Set mvarViewFields = Nothing
    Set mvarFieldFilters = Nothing
    Set mvarSortFields = Nothing
    
End Sub

Public Function GetConnectedTables(ByVal Table As ViewTable) As Collection
    
End Function

Public Function GetLookUpTables() As Collection
    
    Dim objPrimaryTables As Collection
    Set objPrimaryTables = GetPrimaryTables()
    
    Dim objTables As Collection
    Set objTables = New Collection
    
    Dim objTable As ViewTable
    For Each objTable In mvarViewTables
        If Not CollectionLib.IsKeyExist(objPrimaryTables, objTable.TableAlias) Then
            objTables.Add objTable, objTable.TableAlias
        End If
    Next objTable
    
    Set GetLookUpTables = objTables
    
End Function

Public Function GetPrimaryTables() As Collection
    
    Dim objTables As Collection
    Set objTables = New Collection
    
    Dim objTable As ViewTable
    Set objTable = mvarViewTables(1)
    While Not objTable Is Nothing
        objTables.Add objTable, objTable.TableAlias
        Set objTable = GetNextPrimaryTable(objTable)
    Wend
    
    Set GetPrimaryTables = objTables
    
End Function

Private Function GetNextPrimaryTable(ByRef Table As ViewTable) As ViewTable
    
    Dim objViewTableLink As ViewTableLink
    For Each objViewTableLink In mvarViewTableLinks
        If objViewTableLink.PrimaryTable.TableAlias = Table.TableAlias Then
            Set GetNextPrimaryTable = objViewTableLink.ForeignTable
            Exit Function
        End If
    Next objViewTableLink
    
    Set GetNextPrimaryTable = Nothing
    
End Function

Public Sub Terminate()
    
    Dim i As Integer
    
    If Not mvarViewTables Is Nothing Then
        For i = 1 To mvarViewTables.Count
            mvarViewTables(i).Terminate
        Next i
    End If
    
    If Not mvarViewFields Is Nothing Then
        For i = 1 To mvarViewFields.Count
            mvarViewFields(i).Terminate
        Next i
    End If
    
    If Not mvarFieldFilters Is Nothing Then
        For i = 1 To mvarFieldFilters.Count
            mvarFieldFilters(i).Terminate
        Next i
    End If
    
    If Not mvarSortFields Is Nothing Then
        For i = 1 To mvarSortFields.Count
            mvarSortFields(i).Terminate
        Next i
    End If
    
End Sub

