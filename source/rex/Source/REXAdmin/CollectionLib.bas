Attribute VB_Name = "CollectionLib"
Option Explicit

Public Function Union(ByRef Collection1 As Collection, ByRef Collection2 As Collection) As Collection
    
    Dim obj As Object
    For Each obj In Collection2
        Collection1.Add obj
    Next obj
    Set Union = Collection1
    
End Function

Public Function IsKeyExist(ByRef Collection As Collection, ByVal Key As String) As Boolean
    
    On Error GoTo ErrorHandler
    
    If Collection Is Nothing Then
        Exit Function
    End If
    
    Dim obj As Object
    Set obj = Collection.Item(Key)
    
    IsKeyExist = Not (obj Is Nothing)
    
    Exit Function
    
ErrorHandler:
        
    IsKeyExist = False
    
End Function



