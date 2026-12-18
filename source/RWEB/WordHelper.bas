Attribute VB_Name = "WordHelper"
Option Explicit
'Test remark from virtual pc
Public Sub CreateBookmark(ByRef WordApp As Object, Bookmark As String)
    
    If Not IsBookmarkExist(WordApp, Bookmark) Then
        WordApp.ActiveDocument.Bookmarks.Add Bookmark
    End If
    
End Sub

Public Sub AddTextToBookmark(ByRef WordApp As Object, Bookmark As String, Text As String)
    
    On Error Resume Next 'Ignore Bookmark error
    With WordApp
        Err.Clear
        .ActiveDocument.Bookmarks(Bookmark).Select
        If Err.Number = 0 Then
            .Selection.TypeText Text
        End If
    End With
    
End Sub

Public Sub SelectBookmark(ByRef WordApp As Object, ByVal Bookmark As String)
    
    If IsBookmarkExist(WordApp, Bookmark) Then
        WordApp.ActiveDocument.Bookmarks(Bookmark).Select
    End If
    
End Sub

Public Function GetTextFromBookMark(ByRef WordApp As Object, Bookmark As String) As String
    
    On Error Resume Next 'Ignore Bookmark error
    With WordApp
        Err.Clear
        .ActiveDocument.Bookmarks(Bookmark).Select
        .Selection.EndOf unit:=4, Extend:=1
        If Err.Number = 0 Then
            GetTextFromBookMark = Trim$(Replace(.Selection.Text, vbCr, ""))
        End If
    End With
    
End Function

Public Function IsBookmarkExist(ByRef WordApp As Object, Bookmark As String) As Boolean
    
    On Error GoTo ErrorHandler
    
    WordApp.ActiveDocument.Bookmarks(Bookmark).Select
    IsBookmarkExist = True
    
    Exit Function
    
ErrorHandler:
    
    IsBookmarkExist = False
    
End Function

Public Sub CreateTable(ByRef WordApp As Object, ByVal Columns As Integer, ByVal Rows As Integer)
    
    WordApp.ActiveDocument.Tables.Add Range:=WordApp.Selection.Range, NumRows:=Rows, NumColumns:=Columns, DefaultTableBehavior:=1, AutoFitBehavior:=2
    With WordApp.Selection.Tables(WordApp.Selection.Tables.Count)
        If .Style <> "Table Grid" Then
            .Style = "Table Grid"
        End If
        .ApplyStyleHeadingRows = True
        .ApplyStyleLastRow = True
        .ApplyStyleFirstColumn = True
        .ApplyStyleLastColumn = True
    End With
    
End Sub

Public Sub MoveRight(ByRef WordApp As Object, Optional ByVal MoveCount As Integer = 1)
    
    WordApp.Selection.MoveRight unit:=1, Count:=MoveCount
    
End Sub

Public Sub AddNewTableRow(ByRef WordApp As Object, Optional ByVal RowCount As Integer = 1)

    WordApp.Selection.InsertRowsBelow RowCount

End Sub
