Attribute VB_Name = "TreeViewHelper"
Option Explicit

Public Function GetNodeByKey(ByRef TreeView As TreeView, ByVal Key As String) As Node
    
    Dim objNode As Node
    For Each objNode In TreeView.Nodes
        If objNode.Key = Key Then
            GetNodeByKey = objNode
            Exit Function
        End If
    Next objNode
    
End Function
