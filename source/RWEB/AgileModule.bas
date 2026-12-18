Attribute VB_Name = "AgileModule"
Option Explicit

'Private Type AuthLogRecord
'    WindowsUsername As String * 40
'    Space1 As String * 1
'    RWEBUsername As String * 20
'    Space2 As String * 1
'    PCName As String * 20
'    Space3 As String * 1
'    LoginTime As String * 20  'dd mmm yyyy HH:mm:ss
'    Space4 As String * 1
'    LogoutTime As String * 20 'dd mmm yyyy HH:mm:ss
'    EndOfRecord As String * 2
'End Type
'
'Private currentUserRecord As AuthLogRecord
'
'Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpBuffer As String, nSize As Long) As Long
'
'Private Const openTimeout As Integer = 5
'Private Const maxRecordCount As Integer = 200
'
'Public Function StripNulls(str As String) As String
'    Dim firstNullPosition As Integer
'    firstNullPosition = InStr(str, vbNullChar)
'    If firstNullPosition > 0 Then
'        StripNulls = Left(str, firstNullPosition - 1)
'    Else
'        StripNulls = str
'    End If
'End Function
'
'Public Function StripNullsAndSpaces(str As String) As String
'    StripNullsAndSpaces = RTrim(StripNulls(str))
'End Function
'
'Public Function CurrentUser() As String
'    Dim buffer As String * 255
'
'    CurrentUser = ""
'    If GetUserName(buffer, Len(buffer) - 1) Then
'        CurrentUser = StripNulls(buffer)
'    End If
'End Function
'
'Private Function RecordMatches(record As AuthLogRecord, wun As String, run As String, pcn As String) As Boolean
'    RecordMatches = _
'        StripNullsAndSpaces(record.WindowsUsername) = wun And _
'        StripNullsAndSpaces(record.RWEBUsername) = run And _
'        StripNullsAndSpaces(record.PCName) = pcn
'End Function
'
'Private Function RecordsEqual(rec1 As AuthLogRecord, rec2 As AuthLogRecord) As Boolean
'    RecordsEqual = _
'        rec1.LoginTime = rec2.LoginTime And _
'        rec1.LogoutTime = rec2.LogoutTime And _
'        rec1.PCName = rec2.PCName And _
'        rec1.RWEBUsername = rec2.RWEBUsername And _
'        rec1.WindowsUsername = rec2.WindowsUsername
'End Function
'
'Private Sub ShiftRecordsDown(fileNumber As Integer, recordToDelete As Integer)
'    Dim i As Integer
'    Dim rec As AuthLogRecord
'    For i = recordToDelete - 1 To 1 Step -1
'        Get #fileNumber, i, rec
'        Put #fileNumber, i + 1, rec
'    Next i
'End Sub
'
'Private Function RecordCount(fileNumber As Integer) As Integer
'    Dim record As AuthLogRecord
'    RecordCount = LOF(fileNumber) \ Len(record)
'End Function
'
'' Returns 0 if there are no finalised records
'Private Function LastFinalisedRecord(fileNumber As Integer) As Integer
'    Dim currentRecord As Integer
'    currentRecord = RecordCount(fileNumber)
'    If currentRecord <> 0 Then
'        Do
'            If RecordIsFinalised(fileNumber, currentRecord) Then Exit Do
'            currentRecord = currentRecord - 1
'            If currentRecord = 0 Then Exit Do
'        Loop
'    End If
'    LastFinalisedRecord = currentRecord
'End Function
'
'Private Function RecordIsFinalised(fileNumber As Integer, recordIndex As Integer) As Boolean
'    Dim record As AuthLogRecord
'    Get #fileNumber, recordIndex, record
'    RecordIsFinalised = StripNullsAndSpaces(record.LogoutTime) <> ""
'End Function
'
'Private Function OpenAuthLogFile() As Integer
'    If g_LicenseServer = "" Then
'        OpenSettingsRS
'        g_LicenseServer = GetSettingFromRS(App.Title, "Settings", "LicenseServer", "")
'        CloseSettingsRS
'    End If
'
'    Dim fileNumber As Integer
'    fileNumber = FreeFile
'
'    Dim startTime As Date
'    startTime = Now
'
'before_open:
'        On Error GoTo handler
'        Open g_LicenseServer & "\Auth log.txt" For Random Access Read Write Lock Read Write As fileNumber Len = Len(currentUserRecord)
'
'handler:
'        If Err.Number <> 0 Then
'            Err.Clear
'            If Now < DateAdd("s", openTimeout, startTime) Then
'                DoEvents
'                Resume before_open
'            Else
'                OpenAuthLogFile = 0
'                Exit Function
'            End If
'        End If
'        OpenAuthLogFile = fileNumber
'End Function
'
'Public Sub CreateAuthLogRecord()
'    Dim newRecord As AuthLogRecord
'
'    newRecord.WindowsUsername = Left(AgileModule.CurrentUser, 40)
'    newRecord.RWEBUsername = gUserName
'    newRecord.PCName = Environ("COMPUTERNAME")
'    newRecord.LoginTime = Format(Now, "dd mmm yyyy HH:mm:ss")
'    newRecord.EndOfRecord = vbCrLf
'
'    Dim fileNumber As Integer
'    Dim currCount As Integer
'
'    fileNumber = OpenAuthLogFile
'
'    If fileNumber <> 0 Then
'
'        'Shifting all the current records down in
'        'the current log file.
'        'If we are already at the maximum size then we need to find the last
'        'finalised record as this one can be deleted (everything moves down over it)
'        Dim MaxMovePtr As Integer
'        currCount = RecordCount(fileNumber)
'        If currCount < maxRecordCount Then
'            MaxMovePtr = currCount + 1
'        Else
'            MaxMovePtr = LastFinalisedRecord(fileNumber)
'            If MaxMovePtr = 0 Then
'                MaxMovePtr = currCount
'            End If
'        End If
'        ShiftRecordsDown fileNumber, MaxMovePtr
'
'        Put #fileNumber, 1, newRecord
'
'        Close #fileNumber
'    End If
'End Sub
'
'Public Sub CloseAuthLogRecords()
'    Dim fileNumber As Integer
'    fileNumber = OpenAuthLogFile
'
'    If fileNumber <> 0 Then
'        Dim i As Integer
'        Dim currentRecord As AuthLogRecord
'        For i = 1 To RecordCount(fileNumber)
'            Get #fileNumber, i, currentRecord
'            If RecordMatches(currentRecord, Left(AgileModule.CurrentUser, 40), gUserName, Environ("COMPUTERNAME")) And StripNullsAndSpaces(currentRecord.LogoutTime) = "" Then
'                currentRecord.LogoutTime = Format(Now, "dd mmm yyyy HH:mm:ss")
'                Put #fileNumber, i, currentRecord
'            End If
'        Next i
'
'        Close #fileNumber
'    End If
'End Sub
'
'Public Sub SetUseCrypKey()
'    bUseCrypKey = True
'End Sub




Public Function Nz(val As Variant, default As String) As String
    Nz = IIf(IsNull(val), default, val)
End Function

Public Function min(val1 As Integer, val2 As Integer) As Integer
    min = IIf(val1 < val2, val1, val2)
End Function

Public Function GetPEPath() As String
    Dim filePath As String
    filePath = Mid(App.Path, 1, Len(App.Path) - 6)
    GetPEPath = filePath & "\" & "R-WEB\Pressure Explorer\RWebStart.exe"
End Function

Public Function GetReporterPath() As String
    GetReporterPath = App.Path & "\" & "RWebReporting\RWebReporting.exe"
End Function

Public Function GetWellCadPath() As String
    GetWellCadPath = App.Path & "\" & "wellcad-connector\start-wellcad-connector.exe"
End Function

Public Function GetTvsDPath() As String
'ARS-20130504
    GetTvsDPath = App.Path & "\" & "TvsD\TimeVsDepth.dll"
End Function



Public Function GetOverlayKeyByDepth(pAdr As ADODB.Recordset, pDepth As Double) As String
   Dim dblRange As Double
   Dim sCOAuto As String
   Dim adrClone As ADODB.Recordset
   
   Set adrClone = pAdr.Clone
   adrClone.Filter = "TopDepth <= " & pDepth & " and BottomDepth >=" & pDepth
   If Not adrClone.EOF Then
   
      If adrClone.RecordCount > 1 Then
         'find the smallest range
         adrClone.Sort = "TopDepth"
         adrClone.MoveFirst
         
         dblRange = adrClone("BottomDepth") - adrClone("TopDepth")
         sCOAuto = adrClone("COAuto")
         
         Do While Not adrClone.EOF
            If dblRange > adrClone("BottomDepth") - adrClone("TopDepth") Then
               dblRange = adrClone("BottomDepth") - adrClone("TopDepth")
               sCOAuto = adrClone("COAuto")
            End If
            adrClone.MoveNext
         Loop
      
      Else
      
         sCOAuto = adrClone("COAuto")
      
      End If
            
   End If
   
   GetOverlayKeyByDepth = sCOAuto
End Function


Public Function GetDecimalSeparator() As String
   GetDecimalSeparator = Mid(Format(1234.567), 5, 1)
End Function

Public Function GetThousandSeparator() As String
   Dim strDecimal As String
   strDecimal = GetDecimalSeparator()
   
   If strDecimal = "." Then
      GetThousandSeparator = ","
   Else
      GetThousandSeparator = "."
   End If
End Function
