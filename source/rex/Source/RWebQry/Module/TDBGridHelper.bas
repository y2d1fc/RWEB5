Attribute VB_Name = "TDBGridHelper"

'Module         : TDBGridHelper
'Abstract       : Various routine for TDBGrid
'Author         : Dany Irawan
'Created        : June 24, 2005
'Dependency     : TrueOleDBGrid60, TrueDBGrid60, XArrayDB
'Modifications  :

Option Explicit

Public Sub SetOLEDataGridColumns(ByRef DataGrid As TrueOleDBGrid60.TDBGrid, ByVal ColumnCount As Integer)
        
    Dim col As TrueOleDBGrid60.Column
    
    'add columns to grid
    DataGrid.ClearFields
    
    With DataGrid.Columns
        While .Count > 1    'some funny bug in truedggrid if we remove till 0 :(
            .Remove 1
        Wend
        If .Count > 0 Then
            .Remove 0
        End If
        While .Count < ColumnCount
            Set col = .Add(0)
            col.Visible = True
        Wend
    End With
    
End Sub

Public Function GetValueItem(ByVal Value As Variant, DisplayValue As Variant) As ValueItem
    
    Dim objItem As ValueItem
    Set objItem = New ValueItem
    
    With objItem
        .Value = Value
        .DisplayValue = DisplayValue
    End With
    
    Set GetValueItem = objItem
    
End Function

'Abstract   : Return index of selected columns as an array
Public Function GetSelectedColumns(ByRef Grid As Object) As Integer()
    
    Dim intColumn() As Integer
    ReDim intColumn(Grid.SelEndCol - Grid.SelStartCol)
    
    Dim i As Integer, j As Integer
    For i = Grid.SelStartCol To Grid.SelEndCol
        
        intColumn(j) = i
        j = j + 1
        
    Next i
            
    GetSelectedColumns = intColumn
    
End Function

'Abstract   : Move a column of TrueDBGrid to another position
Public Sub MoveGridColumn( _
    ByRef Grid As TrueOleDBGrid60.TDBGrid, _
    ByVal CurrentPosition As Integer, _
    ByVal NewPosition As Integer, _
    ByRef ResultColumns As Collection, _
    Optional ByVal SplitIndex As Integer = -1 _
    )
                
    Dim obj As Object
    If SplitIndex > 0 Then
        Set obj = Grid.Splits(SplitIndex)
        Grid.Split = SplitIndex
    Else
        Set obj = Grid
    End If
        
    If Not IsColumsPositionInOrder(ResultColumns) Then
        ResetColumnsPosition Grid, ResultColumns
    End If
    
    Dim objArr As XArrayDB
    
    With obj
        
        Dim col As TrueOleDBGrid60.Column, intLeft As Integer
        
        intLeft = .LeftCol
        Set objArr = Grid.Array
        
        If CurrentPosition > NewPosition Then
            
            objArr.InsertColumns NewPosition
            SwapArrayDBColumns objArr, CurrentPosition + 1, NewPosition
            objArr.DeleteColumns CurrentPosition + 1
            
            Set col = .Columns.Add(NewPosition)
            col.Visible = True
            col.Width = .Columns(CurrentPosition + 1).Width
            col.Caption = obj.Columns(CurrentPosition + 1).Caption
            .Columns.Remove CurrentPosition + 1
            
        Else
            
            objArr.InsertColumns NewPosition + 1
            SwapArrayDBColumns objArr, CurrentPosition, NewPosition + 1
            objArr.DeleteColumns CurrentPosition
            
            Set col = .Columns.Add(NewPosition + 1)
            col.Visible = True
            col.Width = obj.Columns(CurrentPosition).Width
            col.Caption = obj.Columns(CurrentPosition).Caption
            .Columns.Remove CurrentPosition
            
        End If
                                
        Grid.Array = objArr
        Grid.ReBind
                        
    End With
            
    Set objArr = Nothing
    
End Sub

'Abstract   : Rebuild all grid columns to get original sequence number for all column
Public Sub ResetColumnsPosition(ByRef Grid As TrueOleDBGrid60.TDBGrid, ByRef ResultColumns As Collection)
    
    Dim objArr As XArrayDB
    Set objArr = Grid.Array
    
    Dim intColumnCount As Integer
    intColumnCount = Grid.Columns.Count
    
    Dim strCaptions() As String, lngWidth() As Long
    ReDim strCaptions(intColumnCount - 1)
    ReDim lngWidth(intColumnCount - 1)
    
    Dim i As Integer
    For i = 0 To intColumnCount - 1
        strCaptions(i) = Grid.Columns(GetColumnIndexByPosition(ResultColumns, i)).Caption
        lngWidth(i) = Grid.Columns(GetColumnIndexByPosition(ResultColumns, i)).Width
    Next i
    
    SetOLEDataGridColumns Grid, intColumnCount
    Set ResultColumns = New Collection
    For i = 0 To intColumnCount - 1
        Grid.Columns(i).Caption = strCaptions(i)
        Grid.Columns(i).Width = lngWidth(i)
        ResultColumns.Add i
    Next i
                        
    Grid.Array = objArr
    Grid.ReBind
    
End Sub

Public Function IsColumsPositionInOrder(ByRef ResultColumns As Collection) As Boolean
    
    Dim i As Integer, intMax As Integer
    intMax = ResultColumns.Count
    
    IsColumsPositionInOrder = True
    
    For i = 1 To intMax
        If CInt(ResultColumns(i)) <> i - 1 Then
            IsColumsPositionInOrder = False
            Exit For
        End If
    Next i
    
End Function

Public Function GetPositionByColumnIndex(ByRef ResultColumns As Collection, ByVal Position As Integer) As Integer
    
    Dim i As Integer, intMaxIndex As Integer
    intMaxIndex = ResultColumns.Count
    
    For i = 1 To intMaxIndex
        If ResultColumns(i) = Position Then
            Exit For
        End If
    Next i
    
    GetPositionByColumnIndex = i - 1
    
End Function

Public Function GetColumnIndexByPosition(ByRef ResultColumns As Collection, ByVal Position As Integer) As Integer
    
    GetColumnIndexByPosition = CInt(ResultColumns(Position + 1))
    
End Function

Public Sub UpdateColumnPositionCollectionByInsert(ByRef ResultColumns As Collection, ByVal InsertPosition As Integer)
    
    Dim objNewCollection As Collection
    Set objNewCollection = New Collection
    
    Dim i As Integer, j As Integer, intMax As Integer, intNewColPos As Integer
    intMax = ResultColumns.Count
    intMax = intMax + 1
    
    i = 1
    j = 0
    While j < intMax
        
        If j = InsertPosition Then
            objNewCollection.Add GetColumnIndexByPosition(ResultColumns, InsertPosition)
            j = j + 1
        Else
            If CInt(ResultColumns(i)) >= GetColumnIndexByPosition(ResultColumns, InsertPosition) Then
                intNewColPos = CInt(ResultColumns(i)) + 1
            Else
                intNewColPos = CInt(ResultColumns(i))
            End If
            objNewCollection.Add intNewColPos
            j = j + 1
            i = i + 1
        End If
        
    Wend
    
    Set ResultColumns = objNewCollection
    
End Sub

Public Sub UpdateColumnPositionCollectionByDelete(ByRef ResultColumns As Collection, ByVal DeletePosition As Integer)
    
    Dim objNewCollection As Collection
    Set objNewCollection = New Collection
    
    ResultColumns.Remove DeletePosition + 1
    Dim j As Integer, intNewColPos As Integer
    
    For j = 1 To ResultColumns.Count
        If CInt(ResultColumns(j)) > DeletePosition Then
            intNewColPos = CInt(ResultColumns(j)) - 1
            objNewCollection.Add intNewColPos
        Else
            objNewCollection.Add ResultColumns(j)
        End If
    Next j
    
    Set ResultColumns = objNewCollection
        
End Sub

Public Sub SwapColumnPositionCollection(ByRef ResultColumns As Collection, ByVal FromPosition As Integer, ByVal ToPosition As Integer)
    
    Dim intTemp As Integer
    intTemp = CInt(ResultColumns(FromPosition + 1))
    
End Sub

'Abstract   : Move XArrayDB data from one column to another
Public Sub MoveGridData(ByRef Grid As TrueOleDBGrid60.TDBGrid, ByVal CurrentPosition As Integer, ByVal NewPosition As Integer)
    
    Dim objArr As XArrayDB
    Set objArr = Grid.Array
        
    If CurrentPosition > NewPosition Then
        
        objArr.InsertColumns NewPosition
        SwapArrayDBColumns objArr, CurrentPosition + 1, NewPosition
        objArr.DeleteColumns CurrentPosition + 1
        
    Else
        
        objArr.InsertColumns NewPosition + 1
        SwapArrayDBColumns objArr, CurrentPosition, NewPosition + 1
        objArr.DeleteColumns CurrentPosition
            
    End If
    
End Sub

Public Sub ScrollGridByColumnMovement(ByRef Grid As TrueOleDBGrid60.TDBGrid, ByVal FromColumn As Integer, ByVal ToColumn As Integer, Optional ByVal SplitIndex As Integer = -1)
    
    Dim obj As Object
        
    If SplitIndex > 0 Then
        Set obj = Grid.Splits(SplitIndex)
        Grid.Split = SplitIndex
    Else
        Set obj = Grid
    End If
    
    Dim intLeftCol As Integer, intRightCol As Integer
        
    With obj
        
        intLeftCol = .LeftCol
        intRightCol = intLeftCol + Grid.VisibleCols - 1
                    
        If FromColumn <= ToColumn Then  'move right
            
            If ToColumn > intRightCol Then
                
                While ToColumn > intRightCol
                    .LeftCol = .LeftCol + 1
                    intRightCol = .LeftCol + Grid.VisibleCols - 1
                Wend
                '.LeftCol = .LeftCol + (ToColumn - intRightCol)
            End If
            
        Else    'move left
            
            If ToColumn < intLeftCol Then
                .LeftCol = ToColumn
            End If
            
        End If
        
    End With
    
End Sub

Public Sub SwapArrayDBColumns(ByRef ArrayDB As XArrayDB, ByVal ColumnIndex1 As Integer, ByVal ColumnIndex2 As Integer)
    
    Dim i As Long, lngMin As Long, lngMax As Long, varTemp As Variant
    lngMin = ArrayDB.LowerBound(1)
    lngMax = ArrayDB.UpperBound(1)
    
    'swap column objArrs and refresh grid
    For i = lngMin To lngMax
    
        varTemp = ArrayDB.Value(i, ColumnIndex2)
        ArrayDB.Value(i, ColumnIndex2) = ArrayDB.Value(i, ColumnIndex1)
        ArrayDB.Value(i, ColumnIndex1) = varTemp
        
    Next i
    
End Sub

Public Sub RemoveAllTDBGridRow(ByRef Grid As TDBGrid)
    
    On Error GoTo ErrorHandler
    
    Dim objArr As XArrayDB
    Set objArr = Grid.Array
    
    If Not objArr Is Nothing Then
        
        Dim lngFrom As Long, lngTo As Long
        lngFrom = objArr.LowerBound(1)
        lngTo = objArr.UpperBound(1)
        
        Dim i As Long
        For i = lngFrom To lngTo
            Grid.Delete
        Next i
        
    End If
    
    Exit Sub
    
ErrorHandler:

End Sub
