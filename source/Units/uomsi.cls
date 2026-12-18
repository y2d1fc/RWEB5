VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "uomsi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mConnectionString As String
Private mCategory As String
Private mUnits() As Variant
Private mLabel
Private cnn As ADODB.Connection
Private rs_Units As ADODB.Recordset
Private rs_Tables As ADODB.Recordset
Private StoreFactors(1 To 4, 1 To 2) As Double
Private GetFactors(1 To 4, 1 To 2) As Double

Private cur_Table As String
Private cur_Field As String
Private cur_Unit As String

Private mFromSILabel As String
Private mFromSICategory As String

Public Property Get ConnectionString() As String
  ConnectionString = mConnectionString
End Property
Public Property Let ConnectionString(ByVal vNewValue As String)
  mConnectionString = vNewValue
End Property


Public Property Get Category() As String
  Category = mCategory
End Property


Public Property Get label() As String
  label = mLabel
End Property

Public Property Get FromSICategory() As String
  FromSICategory = mFromSICategory
End Property
Public Property Get FromSILabel() As String
  FromSILabel = mFromSILabel
End Property

Public Function units(sTable As String, sField As String) As Variant
  
  Dim bRefUnit As Boolean
  Dim X As Double
  Dim Y As Double
  Dim iX As Long
  Dim iY As Long
  Dim InputUnit As Long
  Dim OutputUnit As Long
  Dim i As Long
  
  
  
  If Len(sTable) = 0 Then
    Err.Raise _
      Number:=(650 + vbObjectError), _
      Description:="Table Name input argument is empty."
  End If
        
  If Len(sField) = 0 Then
    Err.Raise _
      Number:=(660 + vbObjectError), _
      Description:="Field Name input argument is empty."
  End If
   
  
  
  rs_Tables.Filter = "[TableName]='" & sTable & "' " _
    & "AND [FieldName]='" & sField & "'"

    
  If rs_Tables.RecordCount = 0 Then
    Err.Raise _
      Number:=(680 + vbObjectError), _
      Description:="Table and field names not found."
  End If
  
  If IsNull(rs_Tables!InternalUnits_Id) Then
    Err.Raise _
      Number:=(690 + vbObjectError), _
      Description:="Internal storage unit is undefined."
  End If
  
  rs_Units.Filter = "[Unit_Cat_Id]=" & rs_Tables!Unit_Cat_Id
  mCategory = rs_Units!Unit_Cat_Name
  
  If rs_Units.RecordCount > 0 Then
    rs_Units.MoveFirst
    For i = 1 To rs_Units.RecordCount
      ReDim Preserve mUnits(i - 1)
      mUnits(i - 1) = rs_Units!Unit_Name
      rs_Units.MoveNext
    Next
    units = mUnits
  End If
  
  
End Function


Public Function calcsi(sTable As String, sField As String, Xvalue As Variant, sUnit As String) As Variant
   
Dim bRefUnit As Boolean
Dim X As Double
Dim Y As Double
Static iX As Long
Static iY As Long
Static InputUnit As Long
Static OutputUnit As Long
  
Static sLastTable As String
Static sLastField As String
Static sLastUnit As String

   If IsNull(Xvalue) Or Len(Xvalue) = 0 Then
      calcsi = Null
      Exit Function
   End If
  
   If Len(sTable) = 0 Then
      Err.Raise Number:=(650 + vbObjectError), Description:="Table Name input argument is empty."
   End If
  
   If Len(sField) = 0 Then
      Err.Raise Number:=(660 + vbObjectError), Description:="Field Name input argument is empty."
   End If
  
  If Not IsNumeric(Xvalue) Then
    Err.Raise Number:=(670 + vbObjectError), Description:="Field Value argument is not numeric."
  End If
  
  
   If (Not ((sTable = sLastTable) And (sField = sLastField) And (sUnit = sLastUnit))) Then
      rs_Tables.Filter = "[TableName]='" & sTable & "' " & "AND [FieldName]='" & sField & "'"
    
      If rs_Tables.RecordCount = 0 Then
         Err.Raise Number:=(680 + vbObjectError), Description:="Table and field names not found."
      End If
  
      If IsNull(rs_Tables!InternalUnits_Id) Then
         Err.Raise Number:=(690 + vbObjectError), Description:="Internal storage unit is undefined."
      End If
  
  
      'lookup input unit - from same category as input argument field name
      rs_Units.Filter = "[Unit_Name]='" & sUnit & "' And [Unit_Cat_Id]=" & rs_Tables![Unit_Cat_Id]
  
      If rs_Units.RecordCount = 0 Then
         calcsi = Null
         Err.Raise Number:=(691 + vbObjectError), Description:="Unknown unit: " & sUnit
      End If
  
      StoreFactors(1, 1) = rs_Units.Fields("Factor_a").Value
      StoreFactors(2, 1) = rs_Units.Fields("Factor_b").Value
      StoreFactors(3, 1) = rs_Units.Fields("Factor_c").Value
      StoreFactors(4, 1) = rs_Units.Fields("Factor_d").Value

      iX = rs_Units!Unit_Id
      bRefUnit = rs_Units!SI_Flag
        
      OutputUnit = rs_Tables!InternalUnits_Id
      rs_Units.Filter = "[LU_Id]=" & OutputUnit
        
      StoreFactors(1, 2) = rs_Units.Fields("Factor_a").Value
      StoreFactors(2, 2) = rs_Units.Fields("Factor_b").Value
      StoreFactors(3, 2) = rs_Units.Fields("Factor_c").Value
      StoreFactors(4, 2) = rs_Units.Fields("Factor_d").Value
  
      iY = rs_Units!Unit_Id
      mLabel = rs_Units!Unit_Name
      mCategory = rs_Units!Unit_Cat_Name
      
      sLastTable = sTable
      sLastField = sField
      sLastUnit = sUnit
  End If
  
  If iX = 0 Then bRefUnit = True
  X = Val(Xvalue)
  Y = ConvertUnit(X, bRefUnit, iX, iY)
  calcsi = Y
  
End Function

'Similar to GetX
Public Function CalcFromSI(sTable As String, sField As String, Xvalue As Variant, sUnit As String) As Variant
Attribute CalcFromSI.VB_Description = "Calculate a value from SI to required Unit using Matrix to define unit category from input Table/Field combination"
   
Dim bRefUnit As Boolean
Dim X As Double
Dim Y As Double
Static iX As Long
Static iY As Long
Static InputUnit As Long
Static OutputUnit As Long
  
'Static sLastTable As String
'Static sLastField As String

   If IsNull(Xvalue) Or Len(Xvalue) = 0 Then
      CalcFromSI = Null
      Exit Function
   End If
  
   If Len(sTable) = 0 Then
      Err.Raise Number:=(650 + vbObjectError), Description:="Table Name input argument is empty."
   End If
  
   If Len(sField) = 0 Then
      Err.Raise Number:=(660 + vbObjectError), Description:="Field Name input argument is empty."
   End If
  
   If Not IsNumeric(Xvalue) Then
      Err.Raise Number:=(670 + vbObjectError), Description:="Field Value argument is not numeric."
   End If

  
   If (Not ((sTable = cur_Table) And (sField = cur_Field) And (sUnit = cur_Unit))) Then
      rs_Tables.Filter = "[TableName]='" & sTable & "' " & "AND [FieldName]='" & sField & "'"
    
      If rs_Tables.RecordCount = 0 Then
         Err.Raise Number:=(680 + vbObjectError), Description:="Table and field names not found."
      End If
  
      If IsNull(rs_Tables!InternalUnits_Id) Then
         Err.Raise Number:=(690 + vbObjectError), Description:="Internal storage unit is undefined."
      End If
  
  
      InputUnit = rs_Tables.Fields("InternalUnits_Id").Value
      rs_Units.Filter = "LU_Id=" & InputUnit
      
  
      If rs_Units.RecordCount = 0 Then
         CalcFromSI = Null
         Err.Raise Number:=(691 + vbObjectError), Description:="Unknown unit: " & sUnit
      End If
  
      GetFactors(1, 1) = rs_Units.Fields("Factor_a").Value
      GetFactors(2, 1) = rs_Units.Fields("Factor_b").Value
      GetFactors(3, 1) = rs_Units.Fields("Factor_c").Value
      GetFactors(4, 1) = rs_Units.Fields("Factor_d").Value

      iX = rs_Units!Unit_Id
      bRefUnit = rs_Units!SI_Flag
        
      'lookup output unit - from same category as input argument field name
      rs_Units.Filter = "[Unit_Name]='" & sUnit & "' And [Unit_Cat_Id]=" & rs_Tables![Unit_Cat_Id]
      
      'OutputUnit = rs_Tables!InternalUnits_Id
      'rs_Units.Filter = "[LU_Id]=" & OutputUnit
        
      GetFactors(1, 2) = rs_Units.Fields("Factor_a").Value
      GetFactors(2, 2) = rs_Units.Fields("Factor_b").Value
      GetFactors(3, 2) = rs_Units.Fields("Factor_c").Value
      GetFactors(4, 2) = rs_Units.Fields("Factor_d").Value
  
      iY = rs_Units!Unit_Id
      'mLabel = rs_Units!Unit_Name
      'mCategory = rs_Units!Unit_Cat_Name
      mFromSILabel = rs_Units!Unit_Name
      mFromSICategory = rs_Units!Unit_Cat_Name
      
      cur_Table = sTable
      cur_Field = sField
      cur_Unit = sUnit
  End If
  
  If iX = 0 Then bRefUnit = True
  X = Val(Xvalue)
  Y = ConvertUnitGet(X, bRefUnit, iX, iY)
  CalcFromSI = Y
  
End Function


Private Sub Class_Initialize()
  mLabel = ""
  mConnectionString = ""
  mCategory = ""
  
 
  Set cnn = New ADODB.Connection
  Set rs_Units = New ADODB.Recordset
  Set rs_Tables = New ADODB.Recordset
  rs_Units.CursorLocation = adUseClient
  rs_Tables.CursorLocation = adUseClient
  
End Sub


Public Sub Load(Optional sConnection As String)

  Dim ssql As String
  

  On Error GoTo 0 'calling application will handle errors

  If Len(sConnection) > 0 Then
    mConnectionString = sConnection
  ElseIf Len(mConnectionString) = 0 Then

'   Get database connection string.
    App.Title = "R-Web SQL"
    OpenSettingsRS
    mConnectionString = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
    CloseSettingsRS
  End If
  
  
' check something is in connection string
  If Len(mConnectionString) = 0 Then
    Err.Raise _
      Number:=(600 + vbObjectError), _
      Description:="Empty Connection String"
  End If
  
  
  cnn.ConnectionString = mConnectionString
  cnn.Open
  
' load tables and fields  recordset
  ssql = "SELECT     TableName, FieldName, InternalUnits_Id, " _
    & "              MetricUnits_Id, ImperialUnits_Id, API_Units_Id, " _
    & "              CustomUnits_Id, Unit_Cat_Id " _
    & "   From       tbl_Unit_Conversions " _
    & "   ORDER BY   TableName, FieldName"
    
  rs_Tables.Open ssql, cnn, _
  adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Tables.ActiveConnection = Nothing
  
  If rs_Tables.RecordCount = 0 Then
    Err.Raise _
      Number:=(601 + vbObjectError), _
      Description:="Reference table tbl_Unit_Conversions is empty."
  End If
  
  
  
' Get combined units and posc recordset
  ssql = "SELECT     LU_Units.LU_Id, LU_Units.Unit_Id, " _
    & "              LU_Units.Unit_Cat_Id, LU_Units.Unit_Name, " _
    & "              LU_Units.Unit_LongName, LU_Units.SI_Flag, " _
    & "              LU_Unit_Categories.Unit_Cat_Name, " _
    & "              Posc_Conv.factor_a, Posc_Conv.factor_b, " _
    & "              Posc_Conv.factor_c, Posc_Conv.factor_d " _
    & "  FROM        LU_Units, LU_Unit_Categories,Posc_Conv " _
    & "  WHERE       LU_Units.Unit_Cat_Id = LU_Unit_Categories.Unit_Cat_Id " _
    & "  AND         LU_Units.Unit_Id = Posc_Conv.Unit_Id " _
    & " ORDER BY     LU_Id "
    
  rs_Units.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Units.ActiveConnection = Nothing

  If rs_Units.RecordCount = 0 Then
    Err.Raise _
      Number:=(620 + vbObjectError), _
      Description:="Table tbl_Unit_Conversions or Posc_Conv is empty."
  End If
 
End Sub


Private Sub Class_Terminate()

  On Error Resume Next
  
  Set cnn = Nothing
  
  rs_Units.Close
  rs_Tables.Close
  
  Set rs_Units = Nothing
  Set rs_Tables = Nothing
  
End Sub

Private Function ConvertUnitGet(X As Double, IsRefUnit As Boolean, LU_Input As Long, LU_Output As Long) As Double
Dim a As Double
Dim b As Double
Dim c As Double
Dim d As Double
Dim Y As Double
  
   If IsRefUnit Then
      Y = X
   Else
      a = GetFactors(1, 1)
      b = GetFactors(2, 1)
      c = GetFactors(3, 1)
      d = GetFactors(4, 1)
      If X = 0 Then
         Y = a / c
      Else
         Y = (a + b * X) / (c + d * X)
      End If
   End If
  
   If LU_Output = 0 Then
      ConvertUnitGet = Y
   Else
      a = GetFactors(1, 2)
      b = GetFactors(2, 2)
      c = GetFactors(3, 2)
      d = GetFactors(4, 2)
      If Y = 0 Then
         ConvertUnitGet = a / -b
      Else
         ConvertUnitGet = (a - c * Y) / (d * Y - b)
      End If
   End If
End Function

Private Function ConvertUnit(X As Double, IsRefUnit As Boolean, LU_Input As Long, _
  LU_Output As Long) As Double
  
  Dim a As Double
  Dim b As Double
  Dim c As Double
  Dim d As Double
  Dim Y As Double
  
  If IsRefUnit Then
    Y = X
  Else
  ' rs_Posc.Filter = "[Unit_Id]=" & LU_Input
  ' If rs_Posc.RecordCount = 0 Then
  '   MsgBox "No match found for " & LU_Input
  '   Exit Function
  ' Else
      a = StoreFactors(1, 1)
      b = StoreFactors(2, 1)
      c = StoreFactors(3, 1)
      d = StoreFactors(4, 1)
      If X = 0 Then
        Y = a / c
      Else
        Y = (a + b * X) / (c + d * X)
      End If
  ' End If
  End If
  
  If LU_Output = 0 Then
    ConvertUnit = Y
  Else
  
'   rs_Posc.Filter = "[Unit_Id]=" & LU_Output
'   If rs_Posc.RecordCount = 0 Then
'     Err.Raise _
'     Number:=(630 + vbObjectError), _
'     Description:="Reference table Posc_Conv is empty."
'   Else
      a = StoreFactors(1, 2)
      b = StoreFactors(2, 2)
      c = StoreFactors(3, 2)
      d = StoreFactors(4, 2)
      If Y = 0 Then
        ConvertUnit = a / -b
      Else
        ConvertUnit = (a - c * Y) / (d * Y - b)
      End If
  '  End If
  End If
       
End Function

