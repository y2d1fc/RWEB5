VERSION 4.00
Begin VB.Form frmMorningWait 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1395
   ClientLeft      =   4905
   ClientTop       =   3120
   ClientWidth     =   3390
   ControlBox      =   0   'False
   Height          =   1800
   Left            =   4845
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1395
   ScaleWidth      =   3390
   ShowInTaskbar   =   0   'False
   Top             =   2775
   Width           =   3510
End
Attribute VB_Name = "frmMorningWait"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit

Public dDate As Date
Public txtDayLocation As String
Public txtDaySpud As String

Public Sub PrintFormationTops(bPreview As Boolean)



    Dim i  As Integer
    Dim sMsg As String
    Dim sCrysFile As String
    Dim iJobNo As Integer
    Dim bError As Boolean
    Dim hWndCrystal As Integer
    

    If bPEOpen Then
        crTops.LastErrorNumber = 0
        If bPreview Then
            crTops.Destination = 0
        Else
            crTops.Destination = 1
        End If
        
        sCrysFile = sCurrPath & "tops.rpt"
        If FileExist(sCrysFile) Then
            crTops.ReportFileName = sCrysFile
            sMsg = "({Well Table.Sequence}= " & Str$(WellID) & ")"
            'sMsg = "({Well Table.Sequence}='" & Trim(sWellName) & "')"
            crTops.SelectionFormula = sMsg
            crTops.WindowTitle = "Formation Tops Report Preview"
            crTops.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
            crTops.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
            crTops.WindowLeft = 25
            crTops.WindowTop = 25
            
            'Send Current Print Date to Crystal - It always prints the wrong Date!!
            'This requires a new fix from Crystal  -  Investigate further..
            crTops.Formulas(0) = "Date= Date (" & Str$(Year(Date)) & "," & Str$(Month(Date)) & "," & Str$(Day(Date)) & ")"

            
            
            ' Change the database locations
            ' Change this line if further tables are added!
            For i = 0 To 11
                crTops.DataFiles(i) = sDBPathName
            Next i
            
            ' Start the Preview
            i = crTops.PrintReport
            If (i <> 0) Then
                i = MsgBox("Print Engine Error : " & crMorning.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
            End If
            
            If crMorning.LastErrorNumber <> 0 Then
                crMorning.LastErrorNumber = 0
                i = MsgBox("Print Engine Error  : " & crMorning.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
                Screen.MousePointer = vbDefault
            Else
                ShowStatus ("")
                ' Wait here for the user to close the window
                If bPreview Then
                    hWndCrystal = GetActiveWindow()
                    While (IsWindow(hWndCrystal))
                        DoEvents
                    Wend
                    crTops.ReportFileName = ""
                End If
            End If
        End If
    Else
        sMsg = "Can't find file 'TOPS.RPT' - should be in " & sShortName & " directory"
        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "Formation Tops Report")
    End If
    
    frmMorningWait.Hide
    

End Sub

Public Sub PrintMorningReport(bPreview As Boolean)

    Dim rcSet As Recordset
    Dim i  As Integer
    Dim sMsg, sMsg1 As String
    Dim sCrysFile As String
    Dim iJobNo As Integer
    Dim bError As Boolean
    Dim rsGas As Recordset
    Dim sInt As String, sTotal As String, sC1 As String
    Dim sC2 As String, sC3 As String, siC4 As String
    Dim snC4 As String, sC5 As String, sBreakdown As String
    Dim hWndCrystal As Integer


    If bPEOpen Then
        crMorning.LastErrorNumber = 0
        If bPreview Then
            crMorning.Destination = 0
        Else
            crMorning.Destination = 1
        End If
        
        sCrysFile = sCurrPath & "morning.rpt"
        If FileExist(sCrysFile) Then
            crMorning.ReportFileName = sCrysFile
            ' Edit Selection Formula
'                sMsg = "({Morning Report Table.Well Sequence}=2)"
'                sMsg = "({Well Table.Well}='" & Trim(sWellName) & "')"
'                sMsg = "({Morning Report Table.Date} = Date (" _
                 & Str$(Year(dDate)) & "," _
                 & Str$(Month(dDate)) & "," _
                 & Str$(Day(dDate)) & ")) and ({Morning Report Table.Well Sequence} = " & Trim(Str$(WellID)) & ")"
           sMsg = "({Morning Report Table.Date} = Date (" _
                 & Str$(Year(dDate)) & "," _
                 & Str$(Month(dDate)) & "," _
                 & Str$(Day(dDate)) & ")) and ({Morning Report Table.Well Sequence} = " & Str$(WellID) & ")"
            crMorning.SelectionFormula = sMsg
            crMorning.WindowTitle = "Daily Geological Report Preview"
            crMorning.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
            crMorning.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
            crMorning.WindowLeft = 25
            crMorning.WindowTop = 25
            
            ' Change a few fields
            ' First the Header fields
'                sMsg = "'" & left$(dsMorning.Recordset.Fields("Current Operation").Value, 252) & "'"
'                crMorning.Formulas(0) = "CurrentOperations= " & sMsg
'                sMsg = "'" & left$(dsMorning.Recordset.Fields("24 Hour Summary").Value, 252) & "'"
'                crMorning.Formulas(1) = "24HoursSummary= " & sMsg
'                sMsg = "'" & left$(dsMorning.Recordset.Fields("Remarks").Value, 252) & "'"
'                crMorning.Formulas(2) = "Remarks= " & sMsg
            
            ' Get yesterday's 6am depth
            On Error Resume Next
                Set rcSet = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset("SELECT * FROM [Morning Report Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & ")  ORDER BY [Date]")
                rcSet.FindFirst "Date = #" & Format(dDate, "m/d/yy") & "#"
                rcSet.MovePrevious
                If rcSet.BOF Then
                    sMsg = "0"
                    sMsg1 = "0"
                Else
                    sMsg = Str(rcSet.Fields("6am Depth").Value)
                    sMsg1 = Str(rcSet.Fields("Current TVD").Value)
                End If
                rcSet.Close
                crMorning.Formulas(0) = "Yesterdays6amDepth= " & sMsg
                crMorning.Formulas(1) = "Date= Date (" & Str$(Year(dDate)) & "," & Str$(Month(dDate)) & "," & Str$(Day(dDate)) & ")"
                crMorning.Formulas(2) = "Yesterdays6amTVD= " & sMsg1
            On Error GoTo 0
            
                
            ' Change the database locations
            ' There are only 12 tables in the morning report!
            ' Change this line if further tables are added!
            For i = 0 To 11
                crMorning.DataFiles(i) = sDBPathName
            Next i
            
            ' Start the Print/Preview
            i = crMorning.PrintReport
            If (i <> 0) Then
               i = MsgBox("Print Engine Error : " & crMorning.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
                Screen.MousePointer = vbDefault
            Else
                ShowStatus ("")
                If bPreview Then
                    'Wait here for the user to close the window
                    hWndCrystal = GetActiveWindow()
                    While (IsWindow(hWndCrystal))
                        DoEvents
                    Wend
                    'Close the Report
                    crMorning.ReportFileName = ""
                End If
            End If
        End If
    End If
    frmMorningWait.Hide

End Sub

Public Sub PrintSummaryReport(bPreview As Boolean)


    Dim rcSet As Recordset
    Dim dbDummy As Database
    Dim i, X  As Integer
    Dim sMsg, sMsg1, sMsg2 As String
    Dim sCrysFile As String
    Dim iJobNo As Integer
    Dim bError As Boolean
    Dim hWndCrystal As Integer

    If bPEOpen Then
        crSummary.LastErrorNumber = 0
        If bPreview Then
            crSummary.Destination = 0
        Else
            crSummary.Destination = 1
        End If
        
        sCrysFile = sCurrPath & "Summary.rpt"
        If FileExist(sCrysFile) Then
            crSummary.ReportFileName = sCrysFile
            ' Edit Selection Formula
            sMsg = "({Morning Report Table.Date} = Date (" _
                 & Str$(Year(dDate)) & "," _
                 & Str$(Month(dDate)) & "," _
                 & Str$(Day(dDate)) & ")) and ({Morning Report Table.Well Sequence} = " & Str$(WellID) & ")"
            crSummary.SelectionFormula = sMsg
            ' Set Window settings
            crSummary.WindowTitle = "Geological Summary Report Preview"
            crSummary.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
            crSummary.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
            crSummary.WindowLeft = 25
            crSummary.WindowTop = 25

            
            ' Get yesterday's 6am depth
            On Error Resume Next
                Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
                Set rcSet = dbDummy.OpenRecordset("SELECT * FROM [Morning Report Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & ")  ORDER BY [Date]")
                rcSet.FindFirst "Date = #" & Format(dDate, "m/d/yy") & "#"
                rcSet.MovePrevious
                If rcSet.BOF Then
                    sMsg = "0"
                    sMsg1 = "0"
                Else
                    sMsg = Str(rcSet.Fields("6am Depth").Value)
                    sMsg1 = Str(rcSet.Fields("Current TVD").Value)
                End If
                rcSet.Close
                dbDummy.Close
                crSummary.Formulas(0) = "Yesterdays6amDepth= " & sMsg
                crSummary.Formulas(1) = "Yesterdays6amTVD= " & sMsg1
            On Error GoTo 0
            
            'Get Casing details
            On Error Resume Next
                Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
                Set rcSet = dbDummy.OpenRecordset("SELECT * FROM [Well Casing Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & ")  ORDER BY [Sequence]")
                rcSet.MoveLast
                If rcSet.BOF Then
                    sMsg = "0"
                    sMsg1 = "0"
                    sMsg2 = "0"
                Else
                    sMsg = Str(rcSet.Fields("Shoe").Value)
                    sMsg1 = Str(rcSet.Fields("Shoe Depth TVDRT").Value)
                    sMsg2 = Str(rcSet.Fields("Casing OD").Value)
                End If
                rcSet.Close
                dbDummy.Close
                crSummary.Formulas(2) = "ShoeDepth= " & sMsg
                crSummary.Formulas(3) = "ShoeDepthTVD= " & sMsg1
                crSummary.Formulas(4) = "CasingSize= " & sMsg2
            On Error GoTo 0
            
            
            
            'Sum Daily Well Cost.
            On Error Resume Next
                Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
                Set rcSet = dbDummy.OpenRecordset("SELECT SUM ([Daily Cost]) AS [Total Well Cost] From [Morning Report Table] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) _
                            & ")")
                If rcSet.BOF Then
                    sMsg = "0"
                Else
                    sMsg = Str(rcSet.Fields("Total Well Cost").Value)
                End If
                rcSet.Close
                dbDummy.Close
                crSummary.Formulas(5) = "TotalWellCost= " & sMsg
            On Error GoTo 0
            
            
            'Get Geologists for report
            On Error Resume Next
                Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
                Set rcSet = dbDummy.OpenRecordset("SELECT * FROM [People] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) & " AND ([Date Off]Is Null)" _
                            & ")  ORDER BY [Date On]")
                If Not rcSet.EOF Then
                    'rcSet.FindFirst "Date = #" & Format(ddate, "m/d/yy") & "#"
                    rcSet.MoveLast
                    i = rcSet.RecordCount
                    Debug.Print i
                    rcSet.MoveFirst
                    Debug.Print rcSet.Fields("Name").Value
                    sMsg = ""
                    Do While Not rcSet.EOF
                        sMsg = sMsg & rcSet.Fields("Name").Value & "   "
                        rcSet.MoveNext
                    Debug.Print sMsg
                    Loop
                    sMsg = Str(sMsg)
                Else
                    sMsg = ""
                End If
                rcSet.Close
                dbDummy.Close
                crSummary.Formulas(6) = "Geologists= " & "'" & sMsg & "'"
            On Error GoTo 0
            
            
            ' Add the days on location/from spud
            crSummary.Formulas(7) = "DaysOnLocation= " & txtDayLocation
            crSummary.Formulas(8) = "DaysFromSpud= " & txtDaySpud
            crSummary.Formulas(9) = "Date= Date (" & Str$(Year(dDate)) & "," & Str$(Month(dDate)) & "," & Str$(Day(dDate)) & ")"
            
            
            
            ' * BUGFIX * Crystal won't print more than one memo field on a report
            ' Add the "Current Operations" and "Remarks" line by line (!).  Trying
            ' to print them as memo fields causes a run-time error!
'                sMsg = ""
            ' Add Current Operations [=txtMorning(7)]
'                sMsg = "CurrentOperations =" & Chr$(34)
'                sMsg = sMsg & RemoveCRLF(left$(txtMorning(7).Text, 240)) & Chr$(34)
'                crSummary.Formulas(3) = sMsg
            ' Add Remarks [=txtMorning(10)]
'                sMsg = "REM =" & Chr$(34)
'                sMsg = sMsg & RemoveCRLF(left$(txtMorning(10).Text, 240)) & Chr$(34)
'                crSummary.Formulas(4) = sMsg
            ' Add 24 Hour Operation Summary [=txtMorning(9)]
'                sMsg = "OS =" & Chr$(34)
'                sMsg = sMsg & RemoveCRLF(left$(txtMorning(9).Text, 250)) & Chr$(34)
'                crSummary.Formulas(5) = sMsg
            ' * END BUGFIX *
            
                
            ' Change the database locations
            ' There are only 12 tables in the Summary report!
            ' Change this line if further tables are added!
            For i = 0 To 11
                crSummary.DataFiles(i) = sDBPathName
            Next i
            
            ' Start the Print/Preview
            i = crSummary.PrintReport
            If (i <> 0) Then
                i = MsgBox("Print Engine Error : " & crMorning.LastErrorString, _
                        vbOKOnly + vbExclamation, "Print Engine Error")
                Screen.MousePointer = vbDefault
            End If
            
            If crSummary.LastErrorNumber <> 0 Then
                crSummary.LastErrorNumber = 0
            '    i = MsgBox("Print Engine Error : " & crSummary.LastErrorString, _
             '           vbOKOnly + vbExclamation, "Print Engine Error")
                Screen.MousePointer = vbDefault
            Else
                ShowStatus ("")
                ' Wait here for the user to close the window
                If bPreview Then
                    hWndCrystal = GetActiveWindow()
                    While (IsWindow(hWndCrystal))
                        DoEvents
                    Wend
                    'Close the report
                    crSummary.ReportFileName = ""
                End If
            End If
        End If
    End If
    
    frmMorningWait.Hide

End Sub

Private Sub Form_Load()

End Sub


