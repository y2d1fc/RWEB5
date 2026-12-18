Attribute VB_Name = "UIHelper"
Option Explicit

'Abstract   : Populate apex grid columns
Public Sub SetOLEDataGridColumns(ByRef DataGrid As TrueOleDBGrid60.TDBGrid, ByVal ColumnCount As Integer)
        
    Dim col As TrueOleDBGrid60.Column
    
    'add columns to grid
    DataGrid.ClearFields

    With DataGrid.Columns
        While .Count > 0
            .Remove 0
        Wend
        While .Count < ColumnCount
            Set col = .Add(0)
            col.Visible = True
        Wend
    End With
    
End Sub

Public Sub RecordsetToComboBox(ByRef ComboBox As ComboBox, ByRef Data As Recordset)
    
    Do While Not Data.EOF
        ComboBox.AddItem Data(0)
        Data.MoveNext
    Loop
    
End Sub

Public Sub RecordsetToListBox(ByRef ListBox As ListBox, ByRef Data As Recordset)
    
    Do While Not Data.EOF
        ListBox.AddItem Data(0)
        Data.MoveNext
    Loop
    
End Sub

Public Sub CollectionOfTemplateToComboBox(ByRef Templates As Collection, ByRef ComboBox As ComboBox)
    
    Dim i As Integer, intMax As Integer
    intMax = Templates.Count
    For i = 1 To intMax
        ComboBox.AddItem Templates(i).CustomName
    Next i
    
End Sub

Public Sub ClearDataGrid(ByRef DataGrid As TDBGrid)
    
    Dim objArray As XArrayDB
    Set objArray = DataGrid.Array
    
    If Not objArray Is Nothing Then
        Set objArray = New XArrayDB
        DataGrid.Array = objArray
        DataGrid.ReBind
    End If
    
End Sub

Public Sub CollectionOfTableToListBox(ByRef Tables As Collection, ByRef ListBox As ListBox)
    
    Dim i As Integer, intMax As Integer
    intMax = Tables.Count
    For i = 1 To intMax
        ListBox.AddItem Tables(i).TableAlias
    Next i
    
End Sub

Public Sub CollectionOfTableToComboBox(ByRef Tables As Collection, ByRef ComboBox As ComboBox)
    
    ComboBox.Clear
    
    Dim objTable As ViewTable
    For Each objTable In Tables
        ComboBox.AddItem objTable.TableAlias
    Next objTable
    
End Sub

Public Sub CollectionOfLinkToListBox(ByRef Links As Collection, ByRef ListBox As ListBox)
    
    Dim i As Integer, intMax As Integer, objLink As ViewTableLink
    intMax = Links.Count
    For i = 1 To intMax
        Set objLink = Links(i)
        With objLink
            ListBox.AddItem .PrimaryTable.TableAlias & "." & .PrimaryField & IIf(.PrimaryOuter, "Outer", "Inner") & _
                " - " & .ForeignTable.TableAlias & "." & .ForeignField & IIf(.ForeignOuter, "Outer", "Inner")
        End With
    Next i
    
End Sub

Public Sub CollectionOfTableToDataGrid(ByRef Tables As Collection, ByRef DataGrid As TDBGrid)
    
    Dim objArr As XArrayDB, i As Integer
    Set objArr = New XArrayDB
    objArr.ReDim 0, Tables.Count - 1, 0, 3
    
    Dim objTable As ViewTable
    For Each objTable In Tables
        objArr.Value(i, 0) = objTable.TableAlias
        objArr.Value(i, 1) = objTable.SQLTableName
        objArr.Value(i, 2) = objTable.KeyField
        objArr.Value(i, 3) = objTable.AliasField
        i = i + 1
    Next objTable
    
    DataGrid.Array = objArr
    DataGrid.ReBind
    
End Sub

Public Sub CollectionOfLinkToDataGrid(ByRef Links As Collection, ByRef DataGrid As TDBGrid)
    
    If Links Is Nothing Then
        Exit Sub
    End If
    
    Dim objArr As XArrayDB, i As Integer
    Set objArr = New XArrayDB
    objArr.ReDim 0, Links.Count - 1, 0, 5
    
    Dim objLink As ViewTableLink
    For Each objLink In Links
        objArr.Value(i, 0) = objLink.PrimaryTable.TableAlias
        objArr.Value(i, 1) = objLink.PrimaryField
        objArr.Value(i, 2) = objLink.PrimaryOuter
        objArr.Value(i, 3) = objLink.ForeignTable.TableAlias
        objArr.Value(i, 4) = objLink.ForeignField
        objArr.Value(i, 5) = objLink.ForeignOuter
        i = i + 1
    Next objLink

    DataGrid.Array = objArr
    DataGrid.ReBind
    
End Sub

Public Sub CollectionOfFieldToComboBox(ByRef Fields As Collection, ByRef ComboBox As ComboBox)
    
    ComboBox.Clear
    
    Dim objField As ViewTableField
    For Each objField In Fields
        ComboBox.AddItem objField.SQLFieldName
    Next objField
    
End Sub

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

Public Function GetComboBoxListIndexByValue(ByRef ComboBox As ComboBox, ByVal Value As String) As Long
    
    Dim i As Long
    For i = 0 To ComboBox.ListCount - 1
        If Trim$(ComboBox.List(i)) = Value Then
            Exit For
        End If
    Next i
        
    GetComboBoxListIndexByValue = IIf(i <= ComboBox.ListCount - 1, i, -1)
    
End Function

Public Function GetListViewColumnWidth(ByRef ListView As ListView) As Double()
    
    Dim intColumnCount As Integer
    intColumnCount = ListView.ColumnHeaders.Count
    
    Dim ColumnWidth() As Double
    ReDim ColumnWidth(intColumnCount)
    
    Dim i As Integer
    For i = 1 To intColumnCount
        ColumnWidth(i) = ListView.ColumnHeaders(i).Width
    Next i
    
    GetListViewColumnWidth = ColumnWidth

End Function

Public Sub SetListViewColumnWidth(ByRef ListView As ListView, ByRef ColumnWidth() As Double)
            
    Dim intColumnCount As Integer
    intColumnCount = ListView.ColumnHeaders.Count
    
    Dim i As Integer
    For i = 1 To intColumnCount
        ListView.ColumnHeaders(i).Width = ColumnWidth(i)
    Next i
    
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

Public Sub ArrayOfStringToComboBox(ByRef StringArray() As String, ByRef ComboBox As ComboBox)
    
    ComboBox.Clear
    
    Dim i As Integer
    For i = 0 To UBound(StringArray)
        ComboBox.AddItem StringArray(i)
    Next i
    
End Sub
