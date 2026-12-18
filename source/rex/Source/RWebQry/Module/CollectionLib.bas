Attribute VB_Name = "CollectionLib"
'Module         : CollectionLib
'Abstract       : Collection related sub routines
'Author         : Dany Irawan
'Created        : September 16, 2005
'Dependency     : -
'Modifications  :

Option Explicit

Public Function Union(ByRef Collection1 As Collection, ByRef Collection2 As Collection) As Collection
    
    Dim objNewCollection As Collection
    Set objNewCollection = New Collection
    
    Dim obj As Object
    For Each obj In Collection1
        objNewCollection.Add obj
    Next obj
    For Each obj In Collection2
        objNewCollection.Add obj
    Next obj
    Set Union = objNewCollection
    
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



