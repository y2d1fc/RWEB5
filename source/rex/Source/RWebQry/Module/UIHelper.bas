Attribute VB_Name = "UIHelper"

'Abstract   : Misc. helper for UI
'Dependency : MSComctlLib

Option Explicit

Public Enum MoveDirection
    MoveFirstColumn
    MovePreviousColumn
    MoveNextColumn
    MoveLastColumn
End Enum

'Abstract   : Expand current node of a treeview and it's parents until reach node
Public Sub ExpandNodeUntilRoot(ByRef Node As MSComctlLib.Node)
    
    Do While Not Node.Parent Is Nothing
        Node.Parent.Expanded = True
        Set Node = Node.Parent
    Loop
    
End Sub

Public Sub DisableToolbarButton(ByRef Toolbar As Toolbar)
    
    Dim i As Integer
    For i = 1 To Toolbar.Buttons.Count
        If TypeOf Toolbar.Buttons.Item(i) Is Button Then
            Toolbar.Buttons.Item(i).Enabled = False
        End If
    Next i
    
End Sub

Public Sub EnableToolbarButton(ByRef Toolbar As Toolbar)
    
    Dim i As Integer
    For i = 1 To Toolbar.Buttons.Count
        If TypeOf Toolbar.Buttons.Item(i) Is Button Then
            Toolbar.Buttons.Item(i).Enabled = True
        End If
    Next i
    
End Sub

'Abstract   : Set enabled/disabled of toolbar buttons by passing a string like "10001"
Public Sub SetToolbarButtonStatus(ByRef Toolbar As Toolbar, ByVal Status As String)
    
    Dim i As Integer, intMaxLength As Integer
    intMaxLength = Toolbar.Buttons.Count
    
    For i = 1 To intMaxLength
        If i <= Toolbar.Buttons.Count Then
            Toolbar.Buttons(i).Enabled = (Mid$(Status, i, 1) = "1")
        End If
    Next i
    
End Sub

'Abstract   : Return toolbar's buttons status as a string (1: enabled, 0: disabled, ex: "1001")
Public Function GetToolbarButtonStatus(ByRef Toolbar As Toolbar) As String
    
    Dim intMax As Integer
    intMax = Toolbar.Buttons.Count
    
    Dim strReturn As String, i As Integer
    For i = 1 To intMax
        strReturn = strReturn & IIf(Toolbar.Buttons(i).Enabled, "1", "0")
    Next i
    
    GetToolbarButtonStatus = strReturn
    
End Function

Public Function GetListViewItemByKey(ByRef ListView As ListView, ByVal Key As String) As ListItem
    
    Dim lngCount As Long
    lngCount = ListView.ListItems.Count
    
    Dim i As Long
    For i = 1 To lngCount
        If ListView.ListItems.Item(i).Key = Key Then
            Exit For
        End If
    Next i
    
    If i <= lngCount Then
        Set GetListViewItemByKey = ListView.ListItems.Item(i)
    End If
    
End Function

Public Function GetListViewItemByText(ByRef ListView As ListView, ByVal Text As String) As ListItem
    
    Dim lngCount As Long
    lngCount = ListView.ListItems.Count
    
    Dim i As Long
    For i = 1 To lngCount
        If ListView.ListItems.Item(i).Text = Text Then
            Exit For
        End If
    Next i
    
    If i <= lngCount Then
        Set GetListViewItemByText = ListView.ListItems.Item(i)
    End If
    
End Function

Public Sub RemoveListViewItems(ByRef ListView As ListView, ByVal ListViewItems As Collection)
    
    If ListViewItems Is Nothing Then
        Exit Sub
    End If
    
    If ListViewItems.Count = 0 Then
        Exit Sub
    End If
    
    Dim lngCount As Long
    lngCount = ListView.ListItems.Count
    
    Dim i As Long
    For i = 1 To lngCount
        ListView.ListItems.Remove CStr(ListViewItems(i))
    Next i
            
End Sub

Public Sub ArrayOfStringToComboBox(ByRef StringArray() As String, ByRef ComboBox As ComboBox)
    
    ComboBox.Clear
    
    Dim i As Integer
    For i = 0 To UBound(StringArray)
        ComboBox.AddItem StringArray(i)
    Next i
    
End Sub

Public Function GetTreeViewNodeByKey(ByRef TreeView As TreeView, ByVal Key As String) As MSComctlLib.Node
    
    Set GetTreeViewNodeByKey = Nothing
    
    Dim i As Integer
    For i = 1 To TreeView.Nodes.Count
        If Trim$(TreeView.Nodes(i).Key) = Key Then
            Set GetTreeViewNodeByKey = TreeView.Nodes(i)
            Exit For
        End If
    Next i
        
End Function

'Abstract   : Add a string to an array of string only if the string not exists
Public Sub AddStringToArray(ByRef StringArray() As String, ByVal Value As String)
        
    Dim i As Integer, intMax As Integer
    intMax = UBound(StringArray)
    
    For i = 0 To intMax
        If StringArray(i) = Value Then
            Exit For
        End If
    Next i
    
    If i > intMax Then
        
        ReDim Preserve StringArray(intMax + 1)
        StringArray(intMax + 1) = Value
    
    End If
    
End Sub

'Abstract   : Remove a string from an array of string
Public Sub RemoveStringFromArray(ByRef StringArray() As String, ByVal Value As String)

    Dim i As Integer, intMax As Integer
    intMax = UBound(StringArray)
    
    For i = 0 To intMax
        If StringArray(i) = Value Then
            Exit For
        End If
    Next i
    
    If i <= intMax Then  'found
        
        Dim strArray() As String
        If i > 0 Then
            
            Dim j As Integer
            ReDim strArray(intMax - 1)
            
            If i > 0 Then
                For j = 0 To i - 1
                    strArray(j) = StringArray(j)
                Next j
            End If
            
            If i < intMax Then
                For j = i To intMax - 1
                    strArray(j) = StringArray(j + 1)
                Next j
            End If
        End If
        
        StringArray = strArray
        
    End If

End Sub

Public Function IsStringArrayContentEmpty(ByRef StringArray() As String) As Boolean
    
    IsStringArrayContentEmpty = True
    
    Dim lngLowerBound As Long, lngUpperBound As Long
    
    lngLowerBound = LBound(StringArray)
    lngUpperBound = UBound(StringArray)
    
    Dim i As Long
    For i = lngLowerBound To lngUpperBound
        If Trim$(StringArray(i)) <> "" Then
            Exit For
        End If
    Next i
    
    If i <= lngUpperBound Then
        IsStringArrayContentEmpty = False
    End If
    
End Function

Public Function GetComboBoxListIndexByValue(ByRef ComboBox As ComboBox, ByVal Value As String) As Long
    
    Dim i As Long
    For i = 0 To ComboBox.ListCount - 1
        If Trim$(ComboBox.List(i)) = Value Then
            Exit For
        End If
    Next i
        
    GetComboBoxListIndexByValue = IIf(i <= ComboBox.ListCount - 1, i, -1)
    
End Function

Public Function GetTableObject(SQLTableName As String, KeyField As String, AliasField As String, TableAlias As String, IsWellSelector As Boolean) As ViewTable
    
    Dim objTable As ViewTable
    Set objTable = New ViewTable
    
    With objTable
        .SQLTableName = SQLTableName
        .KeyField = KeyField
        .TableAlias = TableAlias
        .IsWellSelector = IsWellSelector
        .AliasField = AliasField
    End With
    
    Set GetTableObject = objTable
    
End Function

Public Sub HilightTextBox(ByRef TextBox As TextBox)
    
    TextBox.SelStart = 0
    TextBox.SelLength = Len(TextBox.Text)
    
End Sub

Public Function GetDataTypeName(ByVal DataType As DataTypeEnum) As String
    
    Select Case DataType
        Case DataTypeString, DataTypeLongString
            GetDataTypeName = "String"
        Case DataTypeBoolean
            GetDataTypeName = "Boolean"
        Case DataTypeDate
            GetDataTypeName = "Date"
        Case DataTypeDecimal, DataTypeFloatingPoint, DataTypeInteger
            GetDataTypeName = "Numeric"
    End Select
    
End Function

Public Function GetMinimumValueOfCollection(ByRef Collection As Collection) As Variant
        
    Dim obj As Variant, objReturn As Variant
    For Each obj In Collection
        If Val(obj) < Val(objReturn) Then
            objReturn = obj
        End If
    Next obj
    
    GetMinimumValueOfCollection = objReturn
    
End Function

Public Function GetOperatorName(ByVal Operator As Integer, ByVal DataType As DataTypeEnum) As String
                
    Select Case Operator
        
        Case 0
            
            If DataType = DataTypeBoolean Then
                GetOperatorName = "is true"
            ElseIf DataType = DataTypeDate Then
                GetOperatorName = "on"
            Else
                GetOperatorName = "equals"
            End If
            
        Case 1
            If DataType = DataTypeBoolean Then
                GetOperatorName = "is false"
            ElseIf DataType = DataTypeDate Then
                GetOperatorName = "after"
            Else
                GetOperatorName = "greater than"
            End If
        
        Case 2
            If DataType = DataTypeDate Then
                GetOperatorName = "on or after"
            Else
                GetOperatorName = "greater than or equal to"
            End If
        
        Case 3
            If DataType = DataTypeDate Then
                GetOperatorName = "before"
            Else
                GetOperatorName = "smaller than"
            End If
            
        Case 4
            If DataType = DataTypeDate Then
                GetOperatorName = "on or before"
            Else
                GetOperatorName = "smaller than or equal to"
            End If
        
        Case 5
            GetOperatorName = "contains"
        
        Case 6
            GetOperatorName = "begins with"
            
        Case 7
            GetOperatorName = "is empty"
        
        Case 8
            GetOperatorName = "is not empty"
    
    End Select
        
End Function

Public Sub EmptyTrueDBGrid(ByRef TrueDBGrid As Object, ByVal ColumnCount As Integer)
    
    Dim objArr As XArrayDB
    Set objArr = TrueDBGrid.Array
    
    If Not objArr Is Nothing Then
        objArr.ReDim 0, 0, 0, ColumnCount - 1
        If objArr.UpperBound(1) > -1 Then
            
            objArr.DeleteRows 0, objArr.UpperBound(1) + 1
                                                
        End If
        
        TrueDBGrid.Array = objArr
        TrueDBGrid.ReBind
        
    End If
    
    Set objArr = Nothing
    
End Sub

Public Sub SetTextBoxReadOnly(ByRef TextBox As TextBox)
    
    With TextBox
        .Locked = True
        .BorderStyle = 0
        .BackColor = vbButtonFace
    End With
            
End Sub

Public Sub SetTextBoxReadWrite(ByRef TextBox As TextBox)

    With TextBox
        .Locked = False
        .BorderStyle = 1
        .BackColor = vbWindowBackground
    End With
    
End Sub

Public Sub MoveListViewRow(ByRef ListView As ListView, ByVal Direction As MoveDirection)
    
    If ListView.SelectedItem Is Nothing Then
        Exit Sub
    End If
    
    'get index
    Dim Index As Integer
    Index = ListView.SelectedItem.Index
    
    'calculate offset
    Dim Offset As Integer
    If Direction = MoveFirstColumn Then
        Offset = -Index + 1
    ElseIf Direction = MovePreviousColumn Then
        Offset = -1
    ElseIf Direction = MoveNextColumn Then
        Offset = 1
    ElseIf Direction = MoveLastColumn Then
        Offset = ListView.ListItems.Count - Index
    Else
        Exit Sub
    End If
    
    'validate
    If Index + Offset < 1 Or Index + Offset > ListView.ListItems.Count Then
        Exit Sub
    End If
    
    'do moving row
    Dim objItem As ListItem
    Set objItem = ListView.ListItems(Index)
    ListView.ListItems.Remove Index
    
    Dim NewIndex As Integer, objNewItem As ListItem
    NewIndex = Index + Offset
    Set objNewItem = ListView.ListItems.Add(NewIndex, objItem.Key, objItem.Text, objItem.Icon, objItem.SmallIcon)
    
    Dim objSubItem As ListSubItem
    For Each objSubItem In objItem.ListSubItems
        objNewItem.ListSubItems.Add objSubItem.Index, objSubItem.Key, objSubItem.Text, objSubItem.ReportIcon, objSubItem.ToolTipText
    Next objSubItem
        
    objNewItem.EnsureVisible
    objNewItem.Selected = True
    
End Sub

Public Function GetIndexOfListViewSelectedItem(ByRef ListView As ListView) As Integer
    
    If ListView.SelectedItem Is Nothing Then
        GetIndexOfListViewSelectedItem = -1
    Else
        GetIndexOfListViewSelectedItem = ListView.SelectedItem.Index
    End If
    
End Function

'Abstract   : This function calls ClientToScreen to convert the passed client point to
'             a screen point and returns the x or y point depending on the value of bReturnX
Public Function GetScreenPoint(Hwnd As Long, x As Long, y As Long, bReturnX As Boolean)
    
    Dim pt As POINTAPI
  
    ' plug the point into the point struct
    pt.x = x
    pt.y = y
    
    ' call for the conversion
    Call ClientToScreen(Hwnd, pt)
  
    ' return the desired value
    If bReturnX Then
        GetScreenPoint = pt.x
    Else
        GetScreenPoint = pt.y
    End If
  
End Function
