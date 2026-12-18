Attribute VB_Name = "Persistence"
#If False Then
   Dim Fields
   Dim Value
#End If

Option Explicit

'Format date for SQL
Private Const DateFormat As String = "yyyyMMdd hh:mm:ss"

'Database column names
Public Const Date_On_Location As String = "Date_On_Location"
Public Const IsBatchDrilling As String = "IsBatchDrilling"
Public Const Start_Section_Date As String = "Start_Section_Date"
Public Const End_Section_Date As String = "End_Section_Date"
Public Const Spud_Date As String = "Spud_Date"
Public Const Daily_Cost = "Daily_Cost"
Public Const Total_Cost = "Total_Cost"
Public Const Daily_Total_Cost = "Daily_Total_Cost"
'

'YFC 20250506 Perhitungan Days on location untuk batch drilling dan non batch drilling
Public Function GetTotalDaysOnLocationRev(ByVal ReportDate As Date, ByVal WellData As ADODB.Recordset) As Variant
   ReportDate = EnsureMorningReportDate(ReportDate)
   
   Dim intTotalHours As Double
   Dim sDateOnLocation As String
   
   If Not IsNull(WellData.Fields(IsBatchDrilling)) And WellData.Fields(IsBatchDrilling) = True Then
      sDateOnLocation = GetDateTimeOnLocation() ' Format(CDate(GetDateTimeOnLocation()), "yyyy-MM-dd hh:mm:ss")
      
      If sDateOnLocation = "" Then
         intTotalHours = 0
      Else
         intTotalHours = GetTimeDifferenceInHours(CDate(sDateOnLocation), ReportDate)
      End If
   Else
      
      If IsNull(WellData.Fields(Date_On_Location).Value) Then
         intTotalHours = 0
      Else
         sDateOnLocation = WellData.Fields(Date_On_Location).Value ' Format(CDate(WellData.Fields(Date_On_Location).value), "yyyy-MM-dd hh:mm:ss")
         intTotalHours = GetTimeDifferenceInHours(CDate(sDateOnLocation), ReportDate)
      End If
   End If
   
   GetTotalDaysOnLocationRev = ConvertHoursToDays(intTotalHours)
End Function

'YFC 20250506 Perhitungan Days on location untuk batch drilling dan non batch drilling
Public Function GetTotalDaysOnSpudRev(ByVal ReportDate As Date, ByVal WellData As ADODB.Recordset) As Variant
   ReportDate = EnsureMorningReportDate(ReportDate)
   'MsgBox (CStr(ReportDate))
   
   
   Dim intTotalHours As Double
   Dim sDateOnSpud As String
 
   If Not IsNull(WellData.Fields(IsBatchDrilling)) And WellData.Fields(IsBatchDrilling) = True Then
      sDateOnSpud = GetDateTimeSpud()
      'MsgBox (sDateOnSpud)
      
      If sDateOnSpud = "" Then
         intTotalHours = 0
      Else
         intTotalHours = GetTimeDifferenceInHours(CDate(sDateOnSpud), ReportDate)
      End If
   Else
      'MsgBox (CStr(WellData.Fields(Spud_Date).Value))
      If IsNull(WellData.Fields(Spud_Date).Value) Then
         intTotalHours = 0
      Else
         sDateOnSpud = WellData.Fields(Spud_Date).Value
         intTotalHours = GetTimeDifferenceInHours(CDate(sDateOnSpud), ReportDate)
      End If
   End If
   
   GetTotalDaysOnSpudRev = ConvertHoursToDays(intTotalHours)
End Function

Public Function GetTotalDaysOnLocation(ByVal ReportDate As Date, ByVal WellData As ADODB.Recordset) As Variant
   ReportDate = EnsureMorningReportDate(ReportDate)
   
   Dim intTotalHours As Integer
   If UseBatchDrilling(WellData.Fields(IsBatchDrilling)) Then
      intTotalHours = GetTotalHoursOnLocationForBatchDrilling(ReportDate)
   Else
      intTotalHours = GetTotalHoursOnLocationForNonBatchDrilling(ReportDate, WellData)
   End If
   
   GetTotalDaysOnLocation = ConvertHoursToDays(intTotalHours)
End Function

Public Function GetTotalDaysSinceSpudDate(ByVal ReportDate As Date, ByVal WellData As ADODB.Recordset) As Variant
   If IsNull(WellData.Fields(Spud_Date)) Then
      GetTotalDaysSinceSpudDate = CDec(0)
      Exit Function
   End If
   
   Dim intTotalHours As Integer
   intTotalHours = GetTimeDifferenceInHours(WellData.Fields(Spud_Date).Value, EnsureMorningReportDate(ReportDate))
   
   GetTotalDaysSinceSpudDate = ConvertHoursToDays(intTotalHours)
End Function

'Abstract : Get total cost one day before a given date
Public Function GetPreviousTotalDailyCost(ByVal ReportDate As Date) As Currency
   'Ensure date contains proper time
   ReportDate = EnsureMorningReportDate(ReportDate)
   
   Dim dtPrevDate As Date
   dtPrevDate = DateAdd("d", -1, ReportDate)
   
   'Get total cost of previous date
   Dim strSql As String
   strSql = "select Top 1 [Daily_Total_Cost] from Morning_Report_Table " & _
      "where HoleId = " & SqlChar(Current.Well.HoleID) & " and Report_Date < '" & FormatDate(dtPrevDate) & "' order by Report_Date desc"
   Dim adrMorningReport As ADODB.Recordset
   Set adrMorningReport = AdoHelper.GetDisconnectedRecordset(strSql)
   
   'Get total cost if available
   If adrMorningReport.RecordCount > 0 And Not IsNull(adrMorningReport.Fields(Daily_Total_Cost)) Then
      GetPreviousTotalDailyCost = CCur(adrMorningReport.Fields(Daily_Total_Cost).Value)
   Else
      GetPreviousTotalDailyCost = 0
   End If
End Function

'Abstract   : Get total cost one day after a given date
Public Function TryGetNextTotalDailyCost(ByVal ReportDate As Date, ByRef TotalCost As Currency) As Boolean
   'Default value
   TotalCost = 0
   
   'Ensure date contains proper time
   ReportDate = EnsureMorningReportDate(ReportDate)
   
   'Get total cost of previous date
   Dim strSql As String
   strSql = "select Top 1 [Daily_Total_Cost] from Morning_Report_Table " & _
      "where HoleId = " & SqlChar(Current.Well.HoleID) & " and Report_Date > '" & FormatDate(ReportDate) & "' order by Report_Date asc"
   Dim adrMorningReport As ADODB.Recordset
   Set adrMorningReport = AdoHelper.GetDisconnectedRecordset(strSql)
   
   If adrMorningReport.RecordCount = 0 Then
      TryGetNextTotalDailyCost = False
      Exit Function
   End If
   
   If Not IsNull(adrMorningReport.Fields(Daily_Total_Cost).Value) Then
      TotalCost = CCur(adrMorningReport.Fields(Daily_Total_Cost).Value)
  End If
   TryGetNextTotalDailyCost = True
End Function

'Abstract: Get daily cost on given date from morning report (in morning report, user enters cumulative cost instead of daily cost)
Public Function GetDailyCost(ByVal ReportDate As Date, ByVal TotalCost As Currency) As Currency
   GetDailyCost = TotalCost - GetPreviousTotalDailyCost(ReportDate)
End Function

'Abstract   : Adjust total cost of morning report after given report date
'Parameters :
'  ReportDate  - Midnight report date
'  TotalCost   - Total cost for given date
Public Sub AdjustTotalCost(ByVal ReportDate As Date, ByVal TotalCost As Currency)
   If TotalCost = 0 Then
      Exit Sub
   End If
   
   'Get morning report date
   ReportDate = EnsureMorningReportDate(ReportDate)
   
   Dim strSql As String
   strSql = "select MRAuto, Daily_Total_Cost from Morning_Report_Table where HoleID = " & SqlChar(Current.Well.HoleID) & " and  Report_Date > '" & FormatDate(ReportDate) & "' Order By Report_Date asc"
   Dim adrMorningReport As ADODB.Recordset
   Set adrMorningReport = AdoHelper.GetDisconnectedRecordset(strSql)
   
   Dim curTotalCost As Currency, curDailyCost As Currency, curPrevTotalCost As Currency
   curPrevTotalCost = TotalCost
   Do While Not adrMorningReport.EOF
      If IsNull(adrMorningReport.Fields(Daily_Total_Cost).Value) Then 'Don't continue if we found NULL value
         Exit Do
      End If
      
      curTotalCost = CCur(adrMorningReport.Fields(Daily_Total_Cost).Value)
      If curTotalCost = 0 Then 'Don't continue if we found zero value
         Exit Do
      End If
      
      If curTotalCost < curPrevTotalCost Then 'Invalid data, don't update
         Exit Do
      End If
      
      curDailyCost = curTotalCost - curPrevTotalCost
      strSql = "update Morning_Report_Table set Daily_Cost = " & curDailyCost & " where MRAuto = " & modMain.SqlGUID(CStr(adrMorningReport.Fields("MRAuto").Value)) & ""
      AdoHelper.Execute strSql
      
      curPrevTotalCost = curTotalCost
      adrMorningReport.MoveNext
   Loop
   
   'Clean up
   adrMorningReport.Close
   Set adrMorningReport = Nothing
End Sub

'Abstract   : Get current hole's drilling phase
'Parameters :
'  ReportDate  - Morning report's date
'Return     : Recordset contains drilling phase before ReportDate.
Public Function GetDrillingPhase(ByVal ReportDate As Date) As ADODB.Recordset
   Dim strSql As String
   strSql = "select * from Drilling_Phase " & _
      "where HoleId = " & SqlChar(Current.Well.HoleID) & " and End_Section_Date <= '" & FormatDate(ReportDate) & "' " & _
      "order by Phase, Start_Section_Date"
   Set GetDrillingPhase = AdoHelper.GetDisconnectedRecordset(strSql)
End Function

'Abstract: Get total hours for "batch drilling".
Private Function GetTotalHoursOnLocationForBatchDrilling(ByVal ReportDate As Date) As Integer
   Dim adrDrillingPhase As ADODB.Recordset
   Set adrDrillingPhase = GetDrillingPhase(ReportDate)
   
   If adrDrillingPhase.RecordCount = 0 Then
      GetTotalHoursOnLocationForBatchDrilling = 0
      Exit Function
   End If
   
   Dim intTotalHours As Integer
   intTotalHours = 0
   Do While Not adrDrillingPhase.EOF
      If Not (IsNull(adrDrillingPhase.Fields(Start_Section_Date)) Or IsNull(adrDrillingPhase.Fields(End_Section_Date))) Then
         intTotalHours = intTotalHours + GetTimeDifferenceInHours(adrDrillingPhase.Fields(Start_Section_Date).Value, IIf(adrDrillingPhase.Fields(End_Section_Date).Value < ReportDate, adrDrillingPhase.Fields(End_Section_Date).Value, ReportDate))
         
         If ReportDate >= adrDrillingPhase.Fields(Start_Section_Date).Value And ReportDate <= adrDrillingPhase.Fields(End_Section_Date).Value Then
            Exit Do
         End If
      End If
      
      adrDrillingPhase.MoveNext
   Loop
   
   GetTotalHoursOnLocationForBatchDrilling = intTotalHours
End Function

'Abstract: Get total days for "non batch drilling".
Private Function GetTotalHoursOnLocationForNonBatchDrilling(ByVal ReportDate As Date, ByVal WellData As ADODB.Recordset) As Integer
   Dim intTotalHours As Integer
   If Not IsNull(WellData.Fields(Date_On_Location).Value) Then
      intTotalHours = GetTimeDifferenceInHours(WellData.Fields("Date_On_Location").Value, ReportDate)
   Else
      intTotalHours = 0
   End If
   
   GetTotalHoursOnLocationForNonBatchDrilling = intTotalHours
End Function

'Abstract: Ensure report's date contains correct time part - if 6AM the time part is 05:59:59 otherwise 23:59:59.
Public Function EnsureMorningReportDate(ByVal ReportDate As Date) As Date
   EnsureMorningReportDate = Int(ReportDate) + TimeValue(IIf(modMain.b6AM, "05:59:59", "23:59:59"))
End Function

Public Function UseBatchDrilling(ByVal IsBatchDrilling As ADODB.Field) As Boolean
   If IsNull(IsBatchDrilling) Then
      UseBatchDrilling = False
   Else
      UseBatchDrilling = (IsBatchDrilling.Value = 1)
   End If
End Function

Public Function GetTimeDifferenceInHours(ByVal FromDate As Date, ByVal ToDate As Date) As Double
   GetTimeDifferenceInHours = CDbl(DateDiff("s", FromDate, ToDate) / 3600)
End Function

Public Function ConvertHoursToDays(ByVal Hours As Double) As Variant
'   MsgBox ("Jam :" & CStr(Hours))
'   MsgBox ("Hari :" & CStr(CDec(Hours) / CDec(24)))
   
   ConvertHoursToDays = CDec(Hours) / CDec(24)
End Function

'Abstract : Format date value for SQL query.
Public Function FormatDate(ByVal DateValue As Date) As String
   FormatDate = Format$(DateValue, DateFormat)
End Function


'Add Function to Get Date for batch drilling
Public Function GetDateTimeOnContract() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As Date
   
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 Date_Time_On_Contract from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_On_Contract is null Order By Phase DESC,  Date_Time_On_Contract DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0) Then
       GetDateTimeOnContract = rs_Recordset.Fields("Date_Time_On_Contract").Value
   End If
End Function

Public Function GetDateTimeOnLocation() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As String
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 Date_Time_On_Location from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_On_Location is null Order By Phase DESC,  Date_Time_On_Location DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0) Then
       GetDateTimeOnLocation = rs_Recordset.Fields("Date_Time_On_Location").Value  'Format(CDate(rs_Recordset.fields("Date_Time_On_Location").value), "yyyy-MM-dd hh:mm:ss")
   End If
End Function

Public Function GetDateTimeRigReleased() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As String
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 Date_Time_Rig_Released from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_Rig_Released is null Order By Phase DESC,  Date_Time_Rig_Released DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

If (rs_Recordset.RecordCount > 0) Then
       GetDateTimeRigReleased = rs_Recordset.Fields("Date_Time_Rig_Released").Value 'Format(CDate(rs_Recordset.fields("Date_Time_Rig_Released").value), "yyyy-MM-dd hh:mm:ss")
   End If
End Function

Public Function GetDateTimeOffContract() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As String
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 Date_Time_Off_Contract from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_Off_Contract is null Order By Phase DESC,  Date_Time_Off_Contract DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   If (rs_Recordset.RecordCount > 0) Then
      GetDateTimeOffContract = rs_Recordset.Fields("Date_Time_Off_Contract").Value 'Format(CDate(rs_Recordset.fields("Date_Time_Off_Contract").value), "yyyy-MM-dd hh:mm:ss")
   End If
End Function

Public Function GetDateTimeSpud() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As String
   
   Set rs_Recordset = Nothing
   sSql = "select Top 1 Start_Section_Date from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud = 1 Order By Start_Section_Date DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   If (rs_Recordset.RecordCount > 0) Then
       GetDateTimeSpud = rs_Recordset.Fields("Start_Section_Date").Value 'Format(CDate(rs_Recordset.fields("Start_Section_Date").value), "yyyy-MM-dd hh:mm:ss")
   End If
End Function

Public Function GetDateTimeOffLocation() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As String
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 Date_Time_Off_Location from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_Off_Contract is null Order By Phase DESC,  Date_Time_Off_Contract DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0) Then
      GetDateTimeOffLocation = rs_Recordset.Fields("Date_Time_Off_Location").Value 'Format(CDate(rs_Recordset.fields("Date_Time_Off_Location").value), "yyyy-MM-dd hh:mm:ss")
   End If
End Function

Public Function GetDateTimeTDReached() As String
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim dateResult As String
   
   Set rs_Recordset = Nothing
   sSql = "select Top 1 Start_Section_Date from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsTdReached = 1 Order By Start_Section_Date DESC"
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0) Then
      GetDateTimeTDReached = rs_Recordset.Fields("Start_Section_Date").Value ' Format(CDate(rs_Recordset.fields("Start_Section_Date").value), "yyyy-MM-dd hh:mm:ss")
   End If
End Function

