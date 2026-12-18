Attribute VB_Name = "Module1"
Public Sub ReleaseObject(obj)
    If Not (obj Is Nothing) Then
        Set obj = Nothing
    End If
End Sub

