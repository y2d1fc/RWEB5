Attribute VB_Name = "UnitUtil"
Option Explicit

Private objUnitConverter As Object
'

Public Sub Init(ByVal ConnectionString As String, Optional ByVal UnitSystem As String = "")
    
    If UnitSystem = "" Then
        UnitSystem = "MetricUnits_Id"
    End If
    
    Set objUnitConverter = CreateObject("PDSIUOM.UOM")
    objUnitConverter.ConnectionString = ConnectionString
    objUnitConverter.Load ConnectionString, UnitSystem
    
End Sub

Public Function ToCurrentUnitSystem(ByVal TableName As String, ByVal Field As ADODB.Field, Optional ByVal FieldName As String = "") As Double
        
    If IsNull(Field.Value) Then
        Exit Function
    End If
    
    If FieldName = "" Then
        FieldName = Field.Name
    End If
    
    ToCurrentUnitSystem = CDbl(objUnitConverter.getX(TableName, FieldName, Field.Value))
    
End Function

Public Function getX(ByVal TableName As String, ByVal FieldName As String, ByVal Value As Variant) As Variant
    getX = objUnitConverter.getX(TableName, FieldName, Value)
End Function

Public Function ToSI(ByVal TableName As String, ByVal FieldName As String, ByVal Value As Double) As Double
    
    ToSI = CDbl(objUnitConverter.storeY(TableName, FieldName, Value))
    
End Function

Public Function GetCurrentUnit(ByVal TableName As String, ByVal FieldName As String) As String
    GetCurrentUnit = objUnitConverter.Label(TableName, FieldName)
End Function

Public Function CalculateMD(ByVal TVD As Double) As Double
    CalculateMD = TVD
End Function

Public Function CalculateTVD(ByVal MD As Double) As Double
    CalculateTVD = MD
End Function
