VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "uom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mConnectionString As String
Private mLabel As String
Private mDisplayField As String

'Private cmdTable As ADODB.Command
'Private cmdUnits As ADODB.Command
'Private par As ADODB.Parameter
Private cnn As ADODB.Connection
Private rs_Units As ADODB.Recordset
'Private rs_Posc As ADODB.Recordset
Private rs_Tables As ADODB.Recordset
Private GetXFactors(1 To 4, 1 To 2) As Double
Private StoreYFactors(1 To 4, 1 To 2) As Double

Private cur_Table As String
Private cur_Field As String
Private bHaveConversions As Boolean


Public Property Get ConnectionString() As String
  ConnectionString = mConnectionString
End Property
Public Property Let ConnectionString(ByVal vNewValue As String)
  mConnectionString = vNewValue
End Property


Public Property Get DisplayField() As String
  DisplayField = mDisplayField
End Property
Public Property Let DisplayField(ByVal vNewValue As String)
  mDisplayField = vNewValue
End Property


Public Function getX(sTable As String, sField As String, Xvalue As Variant) As Variant
   
Static bRefUnit As Boolean
Dim X As Double
Dim Y As Double
Static iX As Long
Static iY As Long
Static InputUnit As Long
Static OutputUnit As Long
Static sLastLabel As String
  
  If Len(sTable) = 0 Then
    Err.Raise Number:=(650 + vbObjectError), Description:="Table Name input argument is empty."
  End If
  If Len(sField) = 0 Then
    Err.Raise Number:=(660 + vbObjectError), Description:="Field Name input argument is empty."
  End If
  If Not IsNumeric(Xvalue) And Not IsNull(Xvalue) And Len(Xvalue) > 0 Then
    Err.Raise Number:=(670 + vbObjectError), Description:="Field Value argument is not numeric."
  End If
  
  If (Not ((sTable = cur_Table) And (sField = cur_Field))) Or (bHaveConversions = False) Then
   
      rs_Tables.Filter = "[TableName]='" & sTable & "' AND [fieldName]='" & sField & "'"

      If rs_Tables.RecordCount = 0 Then
        Err.Raise Number:=(680 + vbObjectError), Description:="Table and field names not found."
      End If
  
      If IsNull(rs_Tables!InternalUnits_Id) Then
        Err.Raise Number:=(690 + vbObjectError), Description:="Internal storage unit is undefined."
      End If
  
      If IsNull(rs_Tables.Fields(mDisplayField)) Then
        Err.Raise Number:=(700 + vbObjectError), Description:="Output display unit is undefined."
      End If
    
      InputUnit = rs_Tables!InternalUnits_Id
  
      rs_Units.Filter = "[LU_Id]=" & InputUnit
  
      iX = rs_Units!Unit_Id
      bRefUnit = rs_Units!SI_Flag
      GetXFactors(1, 1) = rs_Units![Factor_a]
      GetXFactors(2, 1) = rs_Units![Factor_b]
      GetXFactors(3, 1) = rs_Units![Factor_c]
      GetXFactors(4, 1) = rs_Units![Factor_d]
  
      OutputUnit = rs_Tables.Fields(mDisplayField)
  
      rs_Units.Filter = "[LU_Id]=" & OutputUnit

      GetXFactors(1, 2) = rs_Units![Factor_a]
      GetXFactors(2, 2) = rs_Units![Factor_b]
      GetXFactors(3, 2) = rs_Units![Factor_c]
      GetXFactors(4, 2) = rs_Units![Factor_d]

      iY = rs_Units!Unit_Id
      mLabel = rs_Units!Unit_Name
      sLastLabel = mLabel
      
      cur_Table = sTable
      cur_Field = sField
      bHaveConversions = True
   Else
      mLabel = sLastLabel
   End If
   
   If IsNull(Xvalue) Or Len(Xvalue) = 0 Then
      getX = Null
   Else
      If iX = 0 Then bRefUnit = True
      
      'original code
      'X = Val(Xvalue)
      
      'modified code 'AS-20131021
      If IsNumeric(Xvalue) Then
         X = CDbl(Xvalue)
      Else
         'to avoid error in case Xvalue is not a numeric
         X = Val(Xvalue)
      End If
      
      Y = ConvertUnit(X, bRefUnit, iX, iY, True)
      getX = Y
   End If
End Function


Public Function label(Optional sTable As String, Optional sField As String) As String
  
  Dim bRefUnit As Boolean
  Dim X As Double
  Dim Y As Double
  Dim iX As Long
  Dim iY As Long
  Dim InputUnit As Long
  Dim OutputUnit As Long
  
   If Not ((sTable = cur_Table) And (sField = cur_Field)) Then
      If Len(sTable) = 0 And Len(sField) = 0 Then
         label = mLabel
         Exit Function
      End If
  
      If Len(sTable) = 0 Then
         Err.Raise Number:=(650 + vbObjectError), Description:="Table Name input argument is empty."
      End If
       
      If Len(sField) = 0 Then
         Err.Raise Number:=(660 + vbObjectError), Description:="Field Name input argument is empty."
      End If
      
      rs_Tables.Filter = "[TableName]='" & sTable & "' " & "AND [FieldName]='" & sField & "'"
      
      If rs_Tables.RecordCount = 0 Then
         Err.Raise Number:=(680 + vbObjectError), Description:="Table and field names not found."
      End If
      
      If IsNull(rs_Tables!InternalUnits_Id) Then
         Err.Raise Number:=(690 + vbObjectError), Description:="Internal storage unit is undefined."
      End If
      
      If IsNull(rs_Tables.Fields(mDisplayField)) Then
         Err.Raise Number:=(700 + vbObjectError), Description:="Output display unit is undefined."
      End If
      
      OutputUnit = rs_Tables.Fields(mDisplayField)
      
      rs_Units.Filter = "[LU_Id]=" & OutputUnit
      
      mLabel = rs_Units!Unit_Name
   
      cur_Table = sTable
      cur_Field = sField
      bHaveConversions = False
   End If
  
   label = mLabel
  
End Function


Public Function storeY(sTable As String, sField As String, Xvalue As Variant) As Variant
   
  Static bRefUnit As Boolean
  Dim X As Double
  Dim Y As Double
  Static iX As Long
  Static iY As Long
  Static InputUnit As Long
  Static OutputUnit As Long
  
  Static sLastTable As String
  Static sLastField As String
  
   If IsNull(Xvalue) Or Len(Xvalue) = 0 Then
      storeY = Null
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
  
   If (Not ((sTable = sLastTable) And (sField = sLastField))) Then
   
      rs_Tables.Filter = "[TableName]='" & sTable & "' " & "AND [FieldName]='" & sField & "'"
       
      If rs_Tables.RecordCount = 0 Then
         Err.Raise Number:=(680 + vbObjectError), Description:="Table and field names not found."
      End If
     
      If IsNull(rs_Tables!InternalUnits_Id) Then
         Err.Raise Number:=(690 + vbObjectError), Description:="Internal storage unit is undefined."
      End If
     
      If IsNull(rs_Tables.Fields(mDisplayField)) Then
         Err.Raise Number:=(700 + vbObjectError), Description:="Output display unit is undefined."
      End If
       
      InputUnit = rs_Tables.Fields(mDisplayField) 'rs_tables!InternalUnits_Id
     
      rs_Units.Filter = "[LU_Id]=" & InputUnit
   
      StoreYFactors(1, 1) = rs_Units![Factor_a]
      StoreYFactors(2, 1) = rs_Units![Factor_b]
      StoreYFactors(3, 1) = rs_Units![Factor_c]
      StoreYFactors(4, 1) = rs_Units![Factor_d]
   
      iX = rs_Units!Unit_Id
      bRefUnit = rs_Units!SI_Flag
      OutputUnit = rs_Tables!InternalUnits_Id
     
      rs_Units.Filter = "[LU_Id]=" & OutputUnit
   
      StoreYFactors(1, 2) = rs_Units![Factor_a]
      StoreYFactors(2, 2) = rs_Units![Factor_b]
      StoreYFactors(3, 2) = rs_Units![Factor_c]
      StoreYFactors(4, 2) = rs_Units![Factor_d]
      
      iY = rs_Units!Unit_Id
      mLabel = rs_Units!Unit_Name
   
      sLastTable = sTable
      sLastField = sField
   '   bHaveConversions = True
   End If
   
   If iX = 0 Then bRefUnit = True
   
   'original code
   'X = Val(Xvalue)
   
   'modified code:   'AS-20131021
   If IsNumeric(Xvalue) Then
      X = CDbl(Xvalue)
   Else
      'to avoid error in case Xvalue is not a numeric
      X = Val(Xvalue)
   End If
   
   Y = ConvertUnit(X, bRefUnit, iX, iY, False)
   storeY = Y
  
End Function


'Public Function StoreAsSI(ByVal sTable As String, ByVal sField As String, Xvalue As Variant, ByVal lSourceUnit As Long) As Variant
'
'  Static bRefUnit As Boolean
'  Dim X As Double
'  Dim Y As Double
'  Static iX As Long
'  Static iY As Long
'  Static InputUnit As Long
'  Static OutputUnit As Long
'
'  Static sLastTable As String
'  Static sLastField As String
'
'   If IsNull(Xvalue) Or Len(Xvalue) = 0 Then
'      StoreAsSI = Null
'      Exit Function
'   End If
'
'   If Len(sTable) = 0 Then
'      Err.Raise Number:=(650 + vbObjectError), Description:="Table Name input argument is empty."
'   End If
'
'   If Len(sField) = 0 Then
'      Err.Raise Number:=(660 + vbObjectError), Description:="Field Name input argument is empty."
'   End If
'
'   If Not IsNumeric(Xvalue) Then
'      Err.Raise Number:=(670 + vbObjectError), Description:="Field Value argument is not numeric."
'   End If
'
'   If (Not ((sTable = sLastTable) And (sField = sLastField))) Then
'
'      rs_Tables.Filter = "[TableName]='" & sTable & "' " & "AND [FieldName]='" & sField & "'"
'
'      If rs_Tables.RecordCount = 0 Then
'         Err.Raise Number:=(680 + vbObjectError), Description:="Table and field names not found."
'      End If
'
'      If IsNull(rs_Tables!InternalUnits_Id) Then
'         Err.Raise Number:=(690 + vbObjectError), Description:="Internal storage unit is undefined."
'      End If
'
'      If IsNull(rs_Tables.Fields(mDisplayField)) Then
'         Err.Raise Number:=(700 + vbObjectError), Description:="Output display unit is undefined."
'      End If
'
'      InputUnit = rs_Tables.Fields(mDisplayField) 'rs_tables!InternalUnits_Id
'
'      rs_Units.Filter = "[LU_Id]=" & InputUnit
'
'      StoreYFactors(1, 1) = rs_Units![Factor_a]
'      StoreYFactors(2, 1) = rs_Units![Factor_b]
'      StoreYFactors(3, 1) = rs_Units![Factor_c]
'      StoreYFactors(4, 1) = rs_Units![Factor_d]
'
'      iX = rs_Units!Unit_Id
'      bRefUnit = rs_Units!SI_Flag
'      OutputUnit = rs_Tables!InternalUnits_Id
'
'      rs_Units.Filter = "[LU_Id]=" & OutputUnit
'
'      StoreYFactors(1, 2) = rs_Units![Factor_a]
'      StoreYFactors(2, 2) = rs_Units![Factor_b]
'      StoreYFactors(3, 2) = rs_Units![Factor_c]
'      StoreYFactors(4, 2) = rs_Units![Factor_d]
'
'      iY = rs_Units!Unit_Id
'      mLabel = rs_Units!Unit_Name
'
'      sLastTable = sTable
'      sLastField = sField
'   '   bHaveConversions = True
'   End If
'
'   If iX = 0 Then bRefUnit = True
'   X = Val(Xvalue)
'   Y = ConvertUnit(X, bRefUnit, iX, iY, False)
'   StoreAsSI = Y
'
'End Function


Private Sub Class_Initialize()
  mDisplayField = ""
  mLabel = ""
  mConnectionString = ""
  
'  Set cmdTable = New ADODB.Command
'  Set cmdUnits = New ADODB.Command
  Set cnn = New ADODB.Connection
  Set rs_Units = New ADODB.Recordset
' Set rs_Posc = New ADODB.Recordset
  Set rs_Tables = New ADODB.Recordset
  rs_Units.CursorLocation = adUseClient
' rs_Posc.CursorLocation = adUseClient
  rs_Tables.CursorLocation = adUseClient
  
   bHaveConversions = False
  
End Sub


Public Sub Load(Optional sConnection As String, Optional sDisplayField As String)

  Dim ssql As String
  Dim strConn  As String
  Dim strAppTitle As String
  
  On Error GoTo 0 'calling application will handle errors

  'sConnection = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=BEAST;User ID=RWEB_Login;Password=power;Initial Catalog=RWEBDefault;Data Provider=SQLOLEDB"

  If Len(sConnection) > 0 Then
    mConnectionString = sConnection
  ElseIf Len(mConnectionString) = 0 Then

'   Get database connection string.
    App.Title = "R-Web SQL"
    strAppTitle = "R-Web SQL"
    OpenSettingsRS
    mConnectionString = GetSettingFromRS(strAppTitle, "Settings", "Connection String", "")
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
  
  
  If Len(sDisplayField) > 0 Then
    mDisplayField = sDisplayField
  ElseIf Len(mDisplayField) = 0 Then
'   Get uom display field
    App.Title = "R-Web SQL"
    OpenSettingsRS
    mDisplayField = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
    If mDisplayField = "" Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
      SaveSettingsRS
    End If
    CloseSettingsRS
  End If
        
        
  ssql = "SELECT     TableName, FieldName, InternalUnits_Id, " _
    & "              MetricUnits_Id, ImperialUnits_Id, API_Units_Id, " _
    & "              CustomUnits_Id, Unit_Cat_Id " _
    & "   From       tbl_Unit_Conversions " _
    & "   ORDER BY   TableName, FieldName"



  rs_Tables.Open ssql, cnn, _
    adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Tables.ActiveConnection = Nothing
  
  
' Get combined units and posc recordset
  ssql = "SELECT     LU_Units.LU_Id, LU_Units.Unit_Id, " _
    & "              LU_Units.Unit_Cat_Id, LU_Units.Unit_Name, " _
    & "              LU_Units.Unit_LongName, LU_Units.SI_Flag, " _
    & "              Posc_Conv.factor_a, Posc_Conv.factor_b, " _
    & "              Posc_Conv.factor_c, Posc_Conv.factor_d " _
    & "   FROM       LU_Units,Posc_Conv " _
    & "   WHERE      LU_Units.Unit_Id = Posc_Conv.Unit_Id "
    
   ssql = ssql & " ORDER BY     LU_Id "
    
'  cmdUnits.CommandText = ssql
'  cmdUnits.Prepared = True
  
'  Set par = cmdUnits.CreateParameter("ThisLU_Id", adInteger, _
'                adParamInput, 4, -99)
'  cmdUnits.Parameters.Append par
'  cmdUnits.ActiveConnection = cnn
'  rs_Units.LockType = adLockReadOnly
'  rs_Units.CursorType = adOpenStatic

' Execute once
' Set rs_Units = cmdTable.Execute

  rs_Units.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Units.ActiveConnection = Nothing

  If rs_Units.RecordCount = 0 Then
    Err.Raise _
      Number:=(620 + vbObjectError), _
      Description:="Reference table LU_Units is empty."
  End If
 
End Sub


Private Sub Class_Terminate()

  On Error Resume Next
  
  Set cnn = Nothing
  
  rs_Units.Close
' rs_Posc.Close
  rs_Tables.Close
  
  Set rs_Units = Nothing
' Set rs_Posc = Nothing
  Set rs_Tables = Nothing
  
End Sub


Private Function ConvertUnit(X As Double, IsRefUnit As Boolean, LU_Input As Long, _
  LU_Output As Long, ByVal bGetX As Boolean) As Double
  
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
      If bGetX Then
         a = GetXFactors(1, 1)
         b = GetXFactors(2, 1)
         c = GetXFactors(3, 1)
         d = GetXFactors(4, 1)
      Else
         a = StoreYFactors(1, 1)
         b = StoreYFactors(2, 1)
         c = StoreYFactors(3, 1)
         d = StoreYFactors(4, 1)
      End If
      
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
      If bGetX Then
         a = GetXFactors(1, 2)
         b = GetXFactors(2, 2)
         c = GetXFactors(3, 2)
         d = GetXFactors(4, 2)
      Else
         a = StoreYFactors(1, 2)
         b = StoreYFactors(2, 2)
         c = StoreYFactors(3, 2)
         d = StoreYFactors(4, 2)
      End If
      
      If Y = 0 Then
        ConvertUnit = a / -b
      Else
        ConvertUnit = (a - c * Y) / (d * Y - b)
      End If
  '  End If
  End If

End Function

