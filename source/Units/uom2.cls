VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 1  'Persistable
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

Public UFErrorText As String

Private mConnectionString As String
Private mLabel As String
Private mDisplayField As String

Private cnn As ADODB.Connection
Private rs_units As ADODB.Recordset
'Private rs_Posc As ADODB.Recordset
Private rs_tables As ADODB.Recordset
Private Factors(1 To 4, 1 To 2) As Double

Public Function UFInitialize() As Long

  Dim ssql As String
  Dim strConn  As String
  
  On Error GoTo err_handler
  
  
  mDisplayField = ""
  mLabel = ""
  
  Set cnn = New ADODB.Connection
  Set rs_units = New ADODB.Recordset
 ' Set rs_Posc = New ADODB.Recordset
  Set rs_tables = New ADODB.Recordset
  rs_units.CursorLocation = adUseClient
 'rs_Posc.CursorLocation = adUseClient
  rs_tables.CursorLocation = adUseClient
  
  
  
' Get database connection string.
  App.Title = "R-Web SQL"
'App.LogEvent "UFInitialize [OpenSettingsRS]"
  OpenSettingsRS
'App.LogEvent "UFInitialize [GetSettingFromRS]"
  strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
  
' check something is in connection string
  If Len(strConn) = 0 Then
      CloseSettingsRS
    Err.Raise _
       Number:=(600 + vbObjectError), _
       Description:="Empty Connection String"
   'App.LogEvent "UFInitialize" & vbCrLf & "Empty Connection String"
   End If
'
'
' Get current output units display setting
  mDisplayField = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
  If mDisplayField = "" Then
    UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
    SaveSettingsRS
  End If
'
  CloseSettingsRS

  
  
  cnn.ConnectionString = strConn
  cnn.Open
  
'App.LogEvent "UFInitialize [cnn.Open]"
  
' get units of measure recordset
'  ssql = "SELECT LU_Units.LU_Id, " _
'     & "LU_Units.Unit_Id, " _
'     & "LU_Units.Unit_Cat_Id, " _
'     & "LU_Units.Unit_Name, " _
'     & "LU_Units.Unit_LongName, " _
'     & "LU_Units.SI_Flag " _
'     & "From LU_Units order by LU_Id "

' Get combined units and posc recordset
  ssql = "SELECT     LU_Units.LU_Id, LU_Units.Unit_Id, " _
    & "              LU_Units.Unit_Cat_Id, LU_Units.Unit_Name, " _
    & "              LU_Units.Unit_LongName, LU_Units.SI_Flag, " _
    & "              Posc_Conv.factor_a, Posc_Conv.factor_b, " _
    & "              Posc_Conv.factor_c, Posc_Conv.factor_d " _
    & "   FROM       LU_Units " _
    & " INNER JOIN   Posc_Conv " _
    & "    ON        LU_Units.Unit_Id = Posc_Conv.Unit_Id " _
    & " ORDER BY     LU_Id "


  rs_units.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_units.ActiveConnection = Nothing
  
  If rs_units.RecordCount = 0 Then
    Err.Raise _
      Number:=(620 + vbObjectError), _
      Description:="Reference table LU_Units is empty."
  End If
  
  
' get POSC conversion table
' ssql = "SELECT Posc_Conv.[ref_customary_unit_of_measure], " _
'    & "Posc_Conv.[ref_si_unit_of_measure], Posc_Conv.[factor_a], " _
'    & "Posc_Conv.[factor_b], Posc_Conv.[factor_c], Posc_Conv.[factor_d], " _
'    & "Posc_Conv.Unit_Id From Posc_Conv ORDER BY " _
'    & "Posc_Conv.[Unit_Id]"
'
'  rs_Posc.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
'  Set rs_Posc.ActiveConnection = Nothing
'
'  If rs_Posc.RecordCount = 0 Then
'    Err.Raise _
'      Number:=(630 + vbObjectError), _
'      Description:="Reference table Posc_Conv is empty."
'  End If
      
      
' get table of database fields for conversion
  ssql = "SELECT " _
    & "tbl_Unit_Conversions.TableName, " _
    & "tbl_Unit_Conversions.FieldName, " _
    & "tbl_Unit_Conversions.InternalUnits_Id, " _
    & "tbl_Unit_Conversions.MetricUnits_Id, " _
    & "tbl_Unit_Conversions.ImperialUnits_Id, " _
    & "tbl_Unit_Conversions.API_Units_Id, " _
    & "tbl_Unit_Conversions.CustomUnits_Id, " _
    & "tbl_Unit_Conversions.Unit_Cat_Id, " _
    & "tbl_Unit_Conversions.HasNoUnits " _
    & "FROM tbl_Unit_Conversions " _
    & "ORDER BY TableName, FieldName"
  
  rs_tables.Open ssql, cnn, _
    adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_tables.ActiveConnection = Nothing
      
  If rs_tables.RecordCount = 0 Then
    Err.Raise _
      Number:=(630 + vbObjectError), _
      Description:="Table tbl_Unit_Conversions is empty."
  End If
      
  mLabel = ""
  UFInitialize = 0
  
  
exit_function:
  Exit Function
  
err_handler:
  UFInitialize = Err.Number
  UFErrorText = Err.Description
  Resume exit_function
  
End Function

Public Function GetUnit(stable As String, sField As String, Xvalue As Double) As Double
   
  Dim bRefUnit As Boolean
  Dim X As Double
  Dim Y As Double
  Dim iX As Long
  Dim iY As Long
  Dim InputUnit As Long
  Dim OutputUnit As Long
  
  
  On Error GoTo err_handler
  
'#######################################################
' test case - to see how fast this can run
'  GetUnit = Xvalue   'comment out when done testing!!!
'  Exit Function      'comment out when done testing!!!
'#######################################################
  
  
  
  If Len(stable) = 0 Then
    Err.Raise _
      Number:=(650 + vbObjectError), _
      Description:="Table Name input argument is empty."
  End If
  If Len(sField) = 0 Then
    Err.Raise _
      Number:=(660 + vbObjectError), _
      Description:="Field Name input argument is empty."
  End If
  If Not IsNumeric(Xvalue) Then
    Err.Raise _
      Number:=(670 + vbObjectError), _
      Description:="Field Value argument is not numeric."
  End If
  
  rs_tables.Filter = "[TableName]='" & stable & "' " _
    & "AND [FieldName]='" & sField & "'"
  If rs_tables.RecordCount = 0 Then
    Err.Raise _
      Number:=(680 + vbObjectError), _
      Description:="Table and field names not found."
  End If
  
  If IsNull(rs_tables!InternalUnits_Id) Then
    Err.Raise _
      Number:=(690 + vbObjectError), _
      Description:="Internal storage unit is undefined."
  End If
  
  If IsNull(rs_tables.Fields(mDisplayField)) Then
    Err.Raise _
      Number:=(700 + vbObjectError), _
      Description:="Output display unit is undefined."
  End If
    
  InputUnit = rs_tables!InternalUnits_Id
  rs_units.Filter = "[LU_Id]=" & InputUnit
  iX = rs_units!Unit_Id
  bRefUnit = rs_units!SI_Flag
  OutputUnit = rs_tables.Fields(mDisplayField)
  Factors(1, 1) = rs_units![Factor_a]
  Factors(2, 1) = rs_units![Factor_b]
  Factors(3, 1) = rs_units![Factor_c]
  Factors(4, 1) = rs_units![Factor_d]
  rs_units.Filter = "[LU_Id]=" & OutputUnit
  iY = rs_units!Unit_Id
  mLabel = rs_units!Unit_Name
  Factors(1, 2) = rs_units![Factor_a]
  Factors(2, 2) = rs_units![Factor_b]
  Factors(3, 2) = rs_units![Factor_c]
  Factors(4, 2) = rs_units![Factor_d]
  If iX = 0 Then bRefUnit = True
  X = Val(Xvalue)
  Y = ConvertUnit(X, bRefUnit, iX, iY)
  GetUnit = Y
  
    
  
exit_function:
  Exit Function
  
err_handler:
  UFErrorText = Err.Description
  Resume exit_function
  
End Function

Public Function label(Optional stable As String, Optional sField As String) As String
  
  
  Dim OutputUnit As Long
  
  '#######################
  ' test case for speed trial  - remember to delete when done
  '  label = "m"
  '  Exit Function
  '###########################
  
'App.LogEvent "label"
  
  If Len(stable) = 0 And Len(sField) = 0 Then
    label = mLabel
    Exit Function
  End If
  
  
  If Len(stable) = 0 Then
    Err.Raise _
      Number:=(650 + vbObjectError), _
      Description:="Table Name input argument is empty."
  End If
        
  If Len(sField) = 0 Then
    Err.Raise _
      Number:=(660 + vbObjectError), _
      Description:="Field Name input argument is empty."
  End If
   
  
  
  rs_tables.Filter = "[TableName]='" & stable & "' " _
    & "AND [FieldName]='" & sField & "'"
  If rs_tables.RecordCount = 0 Then
    Err.Raise _
      Number:=(680 + vbObjectError), _
      Description:="Table and field names not found."
  End If
  
  If IsNull(rs_tables!InternalUnits_Id) Then
    Err.Raise _
      Number:=(690 + vbObjectError), _
      Description:="Internal storage unit is undefined."
  End If
  
  If IsNull(rs_tables.Fields(mDisplayField)) Then
    Err.Raise _
      Number:=(700 + vbObjectError), _
      Description:="Output display unit is undefined."
  End If
    

  OutputUnit = rs_tables.Fields(mDisplayField)
  rs_units.Filter = "[LU_Id]=" & OutputUnit
  mLabel = rs_units!Unit_Name
  label = mLabel
  
End Function
Private Function ConvertUnit(X As Double, IsRefUnit As Boolean, LU_Input As Long, _
  LU_Output As Long) As Double
  
  Dim a As Double
  Dim b As Double
  Dim c As Double
  Dim d As Double
  Dim Y As Double
  
  On Error GoTo err_handler
  
  
  If IsRefUnit Then
    Y = X
  Else
    a = Factors(1, 1)
    b = Factors(2, 1)
    c = Factors(3, 1)
    d = Factors(4, 1)
    If X = 0 Then
      Y = a / c
    Else
      Y = (a + b * X) / (c + d * X)
    End If
  End If
  
  If LU_Output = 0 Then
    ConvertUnit = Y
  Else
    a = Factors(1, 2)
    b = Factors(2, 2)
    c = Factors(3, 2)
    d = Factors(4, 2)
    If Y = 0 Then
      ConvertUnit = a / -b
    Else
      ConvertUnit = (a - c * Y) / (d * Y - b)
    End If
  End If
       
exit_function:
  Exit Function
  
err_handler:
  UFErrorText = Err.Description
  Resume exit_function

End Function
Public Function UFTerminate() As Long

  On Error GoTo err_handler
  
  Set cnn = Nothing
  
  rs_units.Close
' rs_Posc.Close
  rs_tables.Close
  
  Set rs_units = Nothing
' Set rs_Posc = Nothing
  Set rs_tables = Nothing
  
  UFTerminate = 0
  
exit_function:
  Exit Function
  
err_handler:
  UFTerminate = Err.Number
  UFErrorText = Err.Description
  Resume exit_function
  
End Function


