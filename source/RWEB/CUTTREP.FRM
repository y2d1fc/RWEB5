VERSION 5.00
Begin VB.Form frmCuttRep 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cuttings Description Report"
   ClientHeight    =   2145
   ClientLeft      =   585
   ClientTop       =   2085
   ClientWidth     =   6765
   HelpContextID   =   23
   Icon            =   "CUTTREP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2145
   ScaleWidth      =   6765
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Select Units"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   5040
      TabIndex        =   11
      Top             =   120
      Width           =   1335
      Begin VB.OptionButton optUnits 
         Caption         =   "Custom"
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   15
         Tag             =   "Select to preview report in Metric units."
         Top             =   1380
         Width           =   1095
      End
      Begin VB.OptionButton optUnits 
         Caption         =   "API"
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   14
         Tag             =   "Select to preview report in Metric units."
         Top             =   1020
         Width           =   1095
      End
      Begin VB.OptionButton optUnits 
         Caption         =   "Imperial"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   13
         Tag             =   "Select to preview report in Imperial units"
         Top             =   660
         Width           =   1095
      End
      Begin VB.OptionButton optUnits 
         Caption         =   "Metric"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   12
         Tag             =   "Select to preview report in Metric units."
         Top             =   300
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Printing"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   5040
      TabIndex        =   9
      Top             =   120
      Width           =   1575
      Begin VB.CommandButton btnPreview 
         Caption         =   "Print Pre&view"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Tag             =   "Click to print preview the cuttings report."
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   5100
      TabIndex        =   8
      Tag             =   "Click to close this form."
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Cuttings"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1500
      Left            =   240
      TabIndex        =   2
      Top             =   105
      Width           =   4695
      Begin VB.OptionButton optAllHoleIds 
         Caption         =   "Print all cuttings for this well and all parent holes"
         Height          =   375
         Left            =   240
         TabIndex        =   16
         Tag             =   "Select this option to preview all cuttings for selected well and each sidetrack."
         Top             =   600
         Value           =   -1  'True
         Width           =   4335
      End
      Begin VB.TextBox txtBottom 
         Height          =   375
         Left            =   3120
         TabIndex        =   5
         Tag             =   "Enter bottom depth."
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox txtTop 
         Height          =   375
         Left            =   975
         TabIndex        =   4
         Tag             =   "Enter top depth."
         Top             =   960
         Width           =   1095
      End
      Begin VB.OptionButton optSome 
         Caption         =   "Print all cuttings for selected Well between the interval :"
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Tag             =   "Select this option to view cuttings over a specfic interval for the selected Well only"
         Top             =   600
         Width           =   4335
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Print cuttings for this well"
         Height          =   375
         Left            =   240
         TabIndex        =   0
         Tag             =   "Select this option to print a continuous well section from surface to total depth of the currently selected well."
         Top             =   240
         Width           =   4335
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Bottom"
         Height          =   255
         Left            =   2400
         TabIndex        =   7
         Top             =   1000
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Top"
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   1000
         Width           =   495
      End
   End
   Begin VB.Label lbl4 
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   255
      TabIndex        =   17
      Top             =   1725
      Width           =   7935
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   135
      Left            =   1320
      TabIndex        =   1
      Top             =   840
      Width           =   15
   End
End
Attribute VB_Name = "frmCuttRep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private dTop As Double
Private dBottom As Double
Public sGeos As String
Public Retval As Integer

Dim cu As PDSIUOM.UOM


Public Sub Initialise()
Dim sMsg As String
Dim sSql As String
Dim i As Integer
Dim rsCuttings As ADODB.Recordset
Dim rcSet As ADODB.Recordset

Dim sParentFilter
'x Dim db As DAO.Database
    
    On Error GoTo err_handler
    
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
  
  ' Default = all cuttings
    optAll.value = True
    txtTop.Enabled = False
    txtBottom.Enabled = False
    
    ' Setup cuttings data source
    'Set db = OpenDatabase(sdbpathname)
    RWEB_Open
    sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
        & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
        
    'build parent hole filter to make top-hole data visible (& read only!)
'    sParentFilter = ""
'    If UBound(ParentHoles, 2) > 0 Then
'        For i = 1 To UBound(ParentHoles, 2)
'            sParentFilter = sParentFilter _
'                & " OR (HoleID = " & SqlChar(ParentHoles(1, i)) _
'                & " AND Interval_Bottom_Depth <= " & IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i)) & ") "
'        Next
'    End If
     sSql = sSql & " ORDER BY Interval_Top_Depth ASC,Interval_Bottom_Depth ASC"

    Set rsCuttings = New ADODB.Recordset
    rsCuttings.open sSql, cnRweb, adOpenKeyset, adLockReadOnly, adCmdText
    Set rsCuttings.ActiveConnection = Nothing
    
    RWEB_Close
    
    On Error Resume Next
    rsCuttings.MoveLast
    On Error GoTo err_handler
    If rsCuttings.EOF Then
        ' No cuttings to print
        sMsg = "     There are no cuttings for this Well." & vbCr _
             & "Use Edit | Descriptions | Cuttings to add cuttings"
    
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, "Cuttings Report")
        Retval = Cancel
    Else
        ' There's at least one cutting!
        rsCuttings.MoveFirst
        dTop = rsCuttings.fields("Interval_Top_Depth").value
        rsCuttings.MoveLast
        dBottom = rsCuttings.fields("Interval_Bottom_Depth").value
        
        txtTop.Text = Format$(cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", dTop), "0.00")
        txtBottom.Text = Format$(cu.getX("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", dBottom), "0.00")
        Retval = ok
    End If
    
    'Get all geologists for the report.
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      sSql = "SELECT DISTINCT SUBSTRING(People.FName, 1, 1) + SUBSTRING(' ', 1, 1) + People.SName AS Geologist, Seq" _
         & " FROM People INNER JOIN LU_Positions ON People.PositionID = LU_Positions.PositionID" _
         & " WHERE LU_Positions.PositionType = " & SqlChar("Geologist") & " AND WellID = " & SqlChar(Current.Well.ID)
      sSql = sSql & " ORDER BY Seq"
   Else
      sSql = "SELECT DISTINCT LEFT(People.FName, 1) + ' ' + People.SName AS Geologist, Seq"
      sSql = sSql & " FROM (People INNER JOIN LU_Positions ON People.PositionID = LU_Positions.PositionID) "
      sSql = sSql & " WHERE LU_Positions.PositionType = " & SqlChar("Geologist") & " AND WellID = " & SqlChar(Current.Well.ID)
      sSql = sSql & " ORDER BY Seq"
   End If
    RWEB_Open
    Set rcSet = New ADODB.Recordset
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close

    If Not rcSet.EOF Then
        'rcSet.FindFirst "Date = #" & Format(ddate, "mm/dd/yyyy") & "#"
        'rcSet.MoveLast
        i = rcSet.RecordCount
        rcSet.MoveFirst
        sGeos = ""
        Do While Not rcSet.EOF
            sGeos = sGeos & rcSet.fields("Geologist").value & "   "
            rcSet.MoveNext
        Loop
        sGeos = sGeos
    Else
        sGeos = ""
    End If

    If Not (rcSet Is Nothing) Then
        Set rcSet = Nothing
    End If
    
exit_sub:
    If Not (rsCuttings Is Nothing) Then
        Set rsCuttings = Nothing
    End If
    If Not (rcSet Is Nothing) Then
        Set rcSet = Nothing
    End If
    RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Initialise"
    Resume exit_sub
      
End Sub


Private Function ValidateInterval() As String

    On Error GoTo err_handler

    ValidateInterval = ""
    If Len(txtTop) = 0 Then
        ValidateInterval = "Top" & VMANDATORY
        MsgBox ValidateInterval
        frmCuttRep.Enabled = True
        Call MoveToTextBox(txtTop)
    End If
    If Len(txtBottom) = 0 Then
        ValidateInterval = "Bottom" & VMANDATORY
        MsgBox ValidateInterval
        frmCuttRep.Enabled = True
        Call MoveToTextBox(txtBottom)
    End If
    'Check Double Fields
    If Not (IsValidDouble(txtTop)) Then
        ValidateInterval = "Top " & VNOTDOUBLE
        MsgBox ValidateInterval
        frmCuttRep.Enabled = True
        Call MoveToTextBox(txtTop)
    End If
    If Not (IsValidDouble(txtBottom)) Then
        ValidateInterval = "Bottom " & VNOTDOUBLE
        MsgBox ValidateInterval
        frmCuttRep.Enabled = True
        Call MoveToTextBox(txtBottom)
    End If
    If IsNumeric(txtTop) Then
        If CDbl(txtTop) < Format(cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", dTop), "0.00") Then
            ValidateInterval = "Top depth outside valid range."
            MsgBox ValidateInterval
            frmCuttRep.Enabled = True
            Call MoveToTextBox(txtTop)
        End If
    End If
    If IsNumeric(txtBottom) Then
        If CDbl(txtBottom) > Format(cu.getX("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", dBottom), "0.00") Then
            ValidateInterval = "Bottom depth outside valid range."
            MsgBox ValidateInterval
            frmCuttRep.Enabled = True
            Call MoveToTextBox(txtBottom)
        End If
    End If
exit_sub:
    Exit Function

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".ValidateInterval"
    Resume exit_sub
          
End Function


Private Sub btnCancel_Click()
    Hide
    Unload Me
End Sub


Private Sub btnCancel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = btnCancel.Tag
End Sub

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub btnPreview_Click()

'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Cuttings_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Cuttings LastUomFromRWeb5=ImperialUnits_Id IntervalFrom=411.47 IntervalTo=1066.554"  'HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 CoreID=b1909bb7-dea2-407b-8aeb-5a1da6d192b8 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id" '"DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=5c989f99-cc55-424a-a903-f0b3f9d122a3 WellID=aa5cdaef-72df-4a4e-aea1-49913981593f CoreID=3dfcd372-9f16-46e6-9e4b-68266d501a13 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id"

On Error GoTo err_handler
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   
   If optAll.value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DefaultReport=Default_Cuttings_Description_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=Cuttings"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optSome.value = True Then
      Dim resultTop As Double
      Dim resultBottom As Double
      Set cu = New PDSIUOM.UOM
      cu.Load cnRweb.connectionString, Cur_DisplayUnit
      resultTop = cu.storeY("Cuttings_Description_Header_Table", "Interval_Top_Depth", txtTop.Text)
      resultBottom = cu.storeY("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", txtBottom.Text)
     
      
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DefaultReport=Default_Cuttings_Description_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=Cuttings"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ ""IntervalFrom=" & resultTop & """ ""IntervalTo=" & resultBottom & """ "
   End If
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   'MsgBox rwebReportingPath
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
'            Do Until Now > DateAdd("s", 5, startTime)
'            Loop
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   If (strWaitMessage <> "") Then
'               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
   End If
   
   Screen.MousePointer = vbDefault

'Dim i As Integer
'Dim sMsg As String
'Dim sSql As String
'Dim sParentFilter As String
'Dim sDepthFilter As String
'
'   ShowStatus ("Loading Cuttings Description Report...")
'   Screen.MousePointer = vbHourglass
'
'    sSql = ""
'    sParentFilter = ""
'    sSql = "({Cuttings_Description_Header_Table.HoleID} = " & SqlReportChar(Current.Well.HoleID)
'
'    'build parent hole filter to make top-hole data visible (& read only!)
'    frmCuttRep.Enabled = False
'    If optAll.value = True Then
'        If UBound(ParentHoles, 2) > 0 Then
'            For i = 1 To UBound(ParentHoles, 2)
'                sParentFilter = sParentFilter _
'                    & " OR {Cuttings_Description_Header_Table.HoleID} = " & SqlReportChar(ParentHoles(1, i)) _
'                    & " AND {Cuttings_Description_Header_Table.Interval_Bottom_Depth} <= " & IIf(IsNull(ParentHoles(2, i)), 0, cu.storeY("tblSidetrack", "KO_Depth", ParentHoles(2, i))) & " "
'            Next
'        End If
'        sSql = sSql & sParentFilter & ")"
'        frmCRViewer.ReportName = "Cuttings.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
'        Load frmCRViewer
'        frmCRViewer.Caption = "Crystal Reports - Cuttings Description Report"
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'    ElseIf optSome.value = True Then
''        If UBound(ParentHoles, 2) > 0 Then
''            For i = 1 To UBound(ParentHoles, 2)
''                sParentFilter = sParentFilter _
''                    & " OR {Cuttings_Description_Header_Table.HoleID} = " & SqlChar(ParentHoles(1, i)) _
''                    & " AND {Cuttings_Description_Header_Table.Interval_Bottom_Depth} <= " & IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i)) & " "
''            Next
''        End If
'        If Len(ValidateInterval) = 0 Then
'            'sDepthFilter = ") AND {Cuttings_Description_Header_Table.Interval_Top_Depth} >= " & txtTop.Text _
'                           & " AND {Cuttings_Description_Header_Table.Interval_Bottom_Depth} <= " & txtBottom.Text
'
'            'MM 8-Aug-05 Added next 2 lines for depth based reporting
'            dTop = cu.storeY("Cuttings_Description_Header_Table", "Interval_Top_Depth", txtTop.Text) - 0.01
'            dBottom = cu.storeY("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", txtBottom.Text) + 0.01
'
'            sDepthFilter = ") AND ({Cuttings_Description_Header_Table.Interval_Top_Depth} >= " & dTop _
'                           & " AND {Cuttings_Description_Header_Table.Interval_Bottom_Depth} <= " & dBottom & ") "
'            sSql = sSql & sDepthFilter
'            frmCRViewer.ReportName = "Cuttings.rpt"
'            frmCRViewer.RecordSelectionFormula = sSql
'            Load frmCRViewer
'            frmCRViewer.Caption = "Crystal Reports - Cuttings Description Report"
'        Else
'            ShowStatus ("Ready")
'            Screen.MousePointer = vbDefault
'            GoTo exit_sub
'        End If
'    ElseIf optAllHoleIds.value = True Then
'        If UBound(ParentHoles, 2) > 0 Then
'            For i = 1 To UBound(ParentHoles, 2)
'                sParentFilter = sParentFilter _
'                    & " OR {Cuttings_Description_Header_Table.HoleID} = " & SqlReportChar(ParentHoles(1, i))
'            Next
'        End If
'        sSql = sSql & sParentFilter & ")"
'        frmCRViewer.ReportName = "Cuttings.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
'        Load frmCRViewer
'        frmCRViewer.Caption = "Crystal Reports - Cuttings Description Report"
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'    End If
'    If frmCRViewer.Retval = ok Then
'        frmCRViewer.Show vbModal
'    End If
'    Unload frmCRViewer

exit_sub:
   ReleaseObject frmCRViewer
   frmCuttRep.Enabled = True
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPreview.Click"
   Resume exit_sub
End Sub


Private Sub btnPreview_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = btnPreview.Tag
End Sub

'Private Sub btnPrint_Click()
'Dim i As Integer
'Dim sMsg As String
'
'    On Error Resume Next
'
'    If (optAll.Value) Or (optSome.Value And Len(ValidateInterval) = 0) Then
'        frmCuttRep.Enabled = False
'        PrintCuttingsReport (False)
'        frmCuttRep.Enabled = True
'    Else
'        MsgBox ValidateInterval
'    End If
'
'End Sub


Private Sub Form_Load()
   FontFormControls Me
   
   optUnits(0).value = (Cur_DisplayUnit = "MetricUnits_Id")
   optUnits(1).value = (Cur_DisplayUnit = "ImperialUnits_Id")
   optUnits(2).value = (Cur_DisplayUnit = "API_Units_Id")
   optUnits(3).value = (Cur_DisplayUnit = "CustomUnits_Id")
   
   Frame3.Visible = False
   optAllHoleIds.Visible = False
End Sub


Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo err_handler
   
   OpenSettingsRS sLocalPath
   UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", Cur_DisplayUnit
   SaveSettingsRS
   CloseSettingsRS

exit_sub:
    Exit Sub
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Unload"
    Resume exit_sub

End Sub

Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = ""
End Sub

Private Sub Frame2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = ""
End Sub

Private Sub Frame3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = ""
End Sub

Private Sub optAll_Click()
    txtTop.Enabled = False
    txtBottom.Enabled = False
End Sub


Private Sub optAll_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = optAll.Tag
End Sub

Private Sub optAllHoleIds_Click()
    txtTop.Enabled = False
    txtBottom.Enabled = False
End Sub

Private Sub optAllHoleIds_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = optAllHoleIds.Tag
End Sub

Private Sub optSome_Click()
    txtTop.Enabled = True
    txtBottom.Enabled = True
End Sub


Private Sub optSome_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = optSome.Tag
End Sub

Private Sub optUnits_Click(index As Integer)
   On Error GoTo err_handler
   
   If Me.Visible = False Then
      Exit Sub
   End If
   
   OpenSettingsRS sLocalPath
   
   If index = 0 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
   ElseIf index = 1 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "ImperialUnits_Id"
   ElseIf index = 2 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "API_Units_Id"
   ElseIf index = 3 Then
      UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "CustomUnits_Id"
   End If
   
   SaveSettingsRS
   CloseSettingsRS
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".optUnits_Click"
   Resume exit_sub

End Sub

Private Sub optUnits_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = optUnits(index).Tag
End Sub

Private Sub txtBottom_GotFocus()
    optSome.value = True
End Sub


Private Sub txtBottom_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = txtBottom.Tag
End Sub

Private Sub txtTop_GotFocus()
    optSome.value = True
End Sub


Private Sub txtTop_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lbl4.Caption = txtTop.Tag
End Sub
