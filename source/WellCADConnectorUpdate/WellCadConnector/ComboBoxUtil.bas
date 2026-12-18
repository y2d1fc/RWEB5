Attribute VB_Name = "ComboBoxUtil"
Option Explicit

Public Sub SelectItem(ByVal ComboBox As ComboBox, ByVal Text As String)
    
    Dim i As Integer
    For i = 0 To ComboBox.ListCount - 1
        If ComboBox.List(i) = Text Then
            ComboBox.ListIndex = i
            Exit For
        End If
    Next i
    
End Sub
