Attribute VB_Name = "modViewExpImp"
Option Explicit

Public Sub CheckDLL()
On Error Resume Next

    'this function will register PE.Exporter.Component automatically
    'when error occur while trying to create the instance of the object

    Dim obj As Object
    Dim strExec As String
    
    Set obj = New PE_Exporter_Component.COM_ViewExporter
    
    If Err.Number <> 0 Then
        strExec = GetRegasmString("PE.Exporter.Component")
        Shell strExec, vbHide
    End If
    
    Set obj = Nothing
End Sub

Private Function GetRegasmString(filename As String) As String
    GetRegasmString = App.Path & "\regasm " & filename & ".dll /tlb:" & filename & ".tlb /codebase /silent"
End Function
