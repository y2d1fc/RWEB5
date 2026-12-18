VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmSelectExportType 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export Pressure Data"
   ClientHeight    =   2355
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2355
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   3600
      Top             =   1770
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   3360
      TabIndex        =   5
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Export"
      Height          =   375
      Left            =   3360
      TabIndex        =   4
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Export Type"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3135
      Begin VB.OptionButton optExportType 
         Caption         =   "Export To CSV Format"
         Height          =   615
         Index           =   2
         Left            =   240
         TabIndex        =   3
         Top             =   1320
         Width           =   2775
      End
      Begin VB.OptionButton optExportType 
         Caption         =   "Export To HTML Grid"
         Height          =   495
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   840
         Width           =   2175
      End
      Begin VB.OptionButton optExportType 
         Caption         =   "Export To Excel"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   2175
      End
   End
End
Attribute VB_Name = "frmSelectExportType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim xlsChart As Excel.Chart
Dim xlsSheet As Excel.Worksheet
Dim xlWorkBk As Excel.Workbook
Dim rsLogos As ADODB.Recordset
Dim rsGOHOW As ADODB.Recordset
Dim fld As ADODB.field
Dim sLogoPath As String
Dim Shape As Excel.Shape
Dim sShapeName As String
Dim ReportName As String


Private Sub btnCancel_Click()
    Hide
End Sub


Private Sub btnOK_Click()
'x Dim dbTemp As DAO.Database
Dim rsPressures As ADODB.Recordset 'DAO.Recordset
Dim rsPressureHeader As ADODB.Recordset
Dim nPressureCount As Long
Dim sSQL As String, sSQL1 As String, sSQL2 As String, sSQL3 As String
Dim lCurrentLoggingRun As String
Dim iRow As Integer
Dim iColumn As Integer
'x Dim icount As Integer
'x Dim xlChart As Excel.Chart
'Dim xlApp As Excel.Application
'Dim xlSheet As Excel.Worksheet
Dim objField As ADODB.field
Dim rsWell As ADODB.Recordset
Dim sCurrentSuite As String, sCurrentRun As String, sExportFileName As String
Dim sMsg As String
Dim sSaveFileName As Variant
Dim cu As UOM
Dim stbl As String
Dim X As Variant
Dim xLabel As String

    stbl = "Wireline_Pressure_Data_Table"

    On Error GoTo ExportError

    'Exports Table to HTML Table which can then be imported into Excel
    'lCurrentLoggingRun = frmWLPressureHeader.dsLoggingRun.Recordset.Fields("WRAuto").Value
    lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
    sCurrentSuite = frmWLPressureHeader.SuiteNo
    sCurrentRun = frmWLPressureHeader.RunNo
    sExportFileName = Trim(sWellName) & "_Suite-" & sCurrentSuite & "_Run-" & sCurrentRun & "_Pressure_Data"

    If optExportType(1).Value = True Then
        CommonDialog1.Filter = "HTML (*.html)|*.html"
        CommonDialog1.FilterIndex = 1
        CommonDialog1.FileName = sExportFileName & ".html"
        CommonDialog1.CancelError = True
        CommonDialog1.Flags = cdlOFNOverwritePrompt
        On Error GoTo exit_sub
        CommonDialog1.ShowSave 'MsgBox "Data will be exported to " & vbCr & vbLf & App.Path & "\" & sExportFileName & ".html"
        Screen.MousePointer = vbHourglass
        On Error GoTo ExportError
        ShowStatus ("Exporting to HTML File ")
        frmWLPressureData.dbgPressures.ExportToFile CommonDialog1.FileName, False
        Screen.MousePointer = vbNormal
        ShowStatus "Ready"
    ElseIf optExportType(2).Value = True Then
        CommonDialog1.Filter = "Text (*.csv)|*.csv|Text (*.txt)|*.txt"
        CommonDialog1.FilterIndex = 2
        CommonDialog1.FileName = sExportFileName & ".txt"
        CommonDialog1.CancelError = True
        CommonDialog1.Flags = cdlOFNOverwritePrompt
        On Error GoTo exit_sub
        CommonDialog1.ShowSave 'MsgBox "Data will be exported to " & vbCr & vbLf & App.Path & "\" & sExportFileName & ".html"
        On Error GoTo ExportError
        'MsgBox "Data will be exported to " & vbCr & vbLf & App.Path & "\" & sExportFileName & ".txt"
        ShowStatus ("Exporting to TXT File ")
        Screen.MousePointer = vbHourglass
        frmWLPressureData.dbgPressures.ExportToDelimitedFile CommonDialog1.FileName, 0, "" & vbTab & ""
        Screen.MousePointer = vbNormal
        ShowStatus "Ready"
    ElseIf optExportType(0).Value = True Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Setting up export to Excel...")
        Set xlWorkBk = GetObject(sDBPath & "WLPressures.xls")
        xlWorkBk.Sheets("Pressure_Data").Activate
        Set cu = frmWLPressureHeader.cu
        'Open database connection
        '=========================
        RWEB_Open
    
        'Create the Pressure Data Recordset
        sSQL1 = "SELECT Pretest_Number, PreTest_Depth_MD, PreTest_Depth_TVDSS, Hydrostatic_before_psia," _
            & "     IFP_psia, FSIP_psia, Hydrostatic_After_psia, Gauge_Temperature,Mobility, Comments" _
            & " FROM Wireline_Pressure_Data_Table" _
            & " WHERE WRAuto = " & SqlChar(lCurrentLoggingRun) _
            & " ORDER BY PreTest_Depth_MD"
        
        'sSQL1 = "SELECT Wireline_Pressure_Data_Table.*" _
        '        & " FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
        '        & " Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)" _
        '        & " INNER JOIN Wireline_Pressure_Data_Table ON Wireline_Run_Table.WRAuto = " _
        '        & " Wireline_Pressure_Data_Table.WRAuto" _
        '        & " Where (((Wireline_Pressure_Data_Table.WRAuto) = " & lCurrentLoggingRun & "))" _
        '        & " ORDER BY Wireline_Pressure_Data_Table.[PreTest_Depth_TVDSS] "
        
        Set rsPressures = New ADODB.Recordset
        rsPressures.Open sSQL1, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsPressures.ActiveConnection = Nothing
        
'x        Set rsPressures = dbTemp.OpenRecordset(sSQL1)
        If rsPressures.State <> adStateClosed Then
            rsPressures.MoveLast
            nPressureCount = rsPressures.RecordCount
            rsPressures.MoveFirst
        End If
    
    
        'Create the Pressure Header Recordset
        sSQL2 = "SELECT Wireline_Pressure_Header_Table.*" _
                & " FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON" _
                & " Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN" _
                & " Wireline_Pressure_Header_Table ON Wireline_Run_Table.WRAuto = " _
                & " Wireline_Pressure_Header_Table.WRAuto" _
                & " WHERE Wireline_Pressure_Header_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
        
        Set rsPressureHeader = New ADODB.Recordset
        rsPressureHeader.Open sSQL2, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsPressureHeader.ActiveConnection = Nothing
        
        If rsPressureHeader.EOF Then
            MsgBox "Enter Tool Header Data First.", vbInformation + vbOKOnly
            GoTo exit_sub
        End If
    
        'Create the Well Data Recordset
        sSQL3 = "SELECT * FROM Well_Table WHERE Well_Table.Seq = " & SqlChar(WellID)
        Set rsWell = New ADODB.Recordset
        rsWell.Open sSQL3, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsWell.ActiveConnection = Nothing
        
        ShowStatus ("Preparing Excel sheet to receive data...")
        'Before Filling Cells with data, Clear the named ranges
        'xlWorkBook.Sheets("Pressure_Data").Range("A1:BZ500").ClearContents
    
        'Create the Chart Data recordset.
        sSQL = "SELECT Wireline_Pressure_Data_Table.FSIP_psia,PreTest_Depth_TVDSS, " _
            & " Hydrostatic_before_psia, Water_Point, Gas_point, Oil_Point, Outlier_point " _
            & " FROM Wireline_Pressure_Data_Table " _
            & " Where (Wireline_Pressure_Data_Table.WRAuto = " & SqlChar(lCurrentLoggingRun) & ")" _
            & " ORDER BY Wireline_Pressure_Data_Table.PreTest_Depth_TVDSS "
        Set rsGOHOW = New ADODB.Recordset
        rsGOHOW.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsGOHOW.ActiveConnection = Nothing

        RWEB_Close

        With xlWorkBk.Sheets("chart_Data")
            .Activate
            'Before Filling Cells with data, Clear the named ranges
            .Range("Oil").ClearContents
            .Range("Gas").ClearContents
            .Range("Water").ClearContents
            .Range("Outlier").ClearContents
            .Range("Hydrostatic").ClearContents
            '.Range("WaterGradient").ClearContents
        End With
        'Populate the ChartData Sheet
        ' Set the cursor to the first cell
        iRow = 3
        iColumn = 3
        ' Fill Column C with Pressure Data (X Series)
        ' Fill Column D with the TVDSS depths (Y Series)
        ShowStatus ("Populating Excel spreadsheet with data...")
        With xlWorkBk.Sheets("Chart_Data")
            rsGOHOW.Filter = "Water_Point <> 0" '= 1"
            Do While Not rsGOHOW.EOF  'rsWater.EOF
              .Cells(iRow, 2).Value = "Water Series"
              
              Set fld = rsGOHOW.Fields("FSIP_psia")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn).Value = X 'rsGOHOW.Fields("FSIP_psia").Value
              
              Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn + 1).Value = X 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
              
              iRow = iRow + 1
              rsGOHOW.MoveNext        'rsWater.MoveNext
              
            Loop
        
            iRow = 3
            iColumn = 7
            rsGOHOW.Filter = "Gas_Point <> 0" '= 1"
            Do While Not rsGOHOW.EOF
            '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("FSIP_psia").Value
            '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
              Set fld = rsGOHOW.Fields("FSIP_psia")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn).Value = X 'rsGOHOW.Fields("FSIP_psia").Value
              
              Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn + 1).Value = X 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
              iRow = iRow + 1
              rsGOHOW.MoveNext
            Loop
        
            iRow = 3
            iColumn = 11
            rsGOHOW.Filter = "Oil_Point <> 0" '= 1"
            Do While Not rsGOHOW.EOF
            '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("FSIP_psia").Value
            '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
              
              Set fld = rsGOHOW.Fields("FSIP_psia")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn).Value = X 'rsGOHOW.Fields("FSIP_psia").Value
              
              Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn + 1).Value = X 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
              iRow = iRow + 1
              rsGOHOW.MoveNext
            Loop
        
            iRow = 3
            iColumn = 15
            rsGOHOW.Filter = "Outlier_Point <> 0" '= 1"
            Do While Not rsGOHOW.EOF
            '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("FSIP_psia").Value
            '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
              Set fld = rsGOHOW.Fields("FSIP_psia")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn).Value = X 'rsGOHOW.Fields("FSIP_psia").Value
              
              Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
              X = cu.getX(stbl, fld.Name, fld.Value)
              .Cells(iRow, iColumn + 1).Value = X 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
            
              iRow = iRow + 1
              rsGOHOW.MoveNext
            Loop
        End With
        
        iRow = 3
        iColumn = 19
        ' Fill Column C with Pressure Data (X Series)
        ' Fill Column D with the TVDSS depths (Y Series)
        With xlWorkBk.Sheets("Chart_Data")
          rsGOHOW.Filter = ""
          Do While Not rsGOHOW.EOF
          '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("Hydrostatic_before_psia").Value
          '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value '+ lRigRT
            Set fld = rsGOHOW.Fields("Hydrostatic_before_psia")
            X = cu.getX(stbl, fld.Name, fld.Value)
            .Cells(iRow, iColumn).Value = X 'rsGOHOW.Fields("FSIP_psia").Value
            
            Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
            X = cu.getX(stbl, fld.Name, fld.Value)
            .Cells(iRow, iColumn + 1).Value = X 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
            iRow = iRow + 1
            rsGOHOW.MoveNext
          Loop
        End With
          
        ' xlsWorkBook.Names.Add Name:="Water", RefersTo:="=Chart_Data!$C$3:$D$" & iRow & " & Chr(34) & "
        ' xlsWorkBook.Sheets("Chart").Activate
        ' xlsWorkBook.Sheets("Chart").SeriesCollection.Add Source:=xlsWorkBook.Sheets("Chart_Data").Range("Water")
        
        rsGOHOW.Close
        
        
        'Put Header Details at the top of the Sheet
        With xlWorkBk.Sheets("Pressure_Data")
            .Range("PressureData").ClearContents
            .Cells(2, 3).Value = rsWell.Fields("Well").Value
            .Cells(3, 3).Value = Date
            .Cells(4, 3).Value = sCurrentSuite
            .Cells(2, 7).Value = "RUN # : " & sCurrentRun 'sLoggingRun
            .Cells(3, 7).Value = "Tool_Type : " & rsPressureHeader.Fields("Tool_Type").Value
            .Cells(4, 7).Value = "TOOL CONFIG : " & rsPressureHeader.Fields("Tool_Configuration").Value
        End With
        
        ShowStatus ("Exporting data to Excel file WLPressures.xls ...")
        iRow = 5
        iColumn = 2
        'Put the Column Headers as rows
        'With rsPressures
        '    For Each fldLoop In .Fields
                'If fldLoop.OrdinalPosition > 6 Then
        '            xlWorkBook.Sheets(1).Cells(iRow, iColumn).Value = fldLoop.Name
        '            iColumn = iColumn + 1
                'End If
        '    Next
        'End With
    
        iRow = 5
        iColumn = 3
        rsPressures.MoveLast
        rsPressures.MoveFirst
        Dim HeaderArray As Variant
        HeaderArray = Array("PreTest_Depth_MD", "PreTest_Depth_TVDSS", "Hydrostatic_before_psia", _
                    "IFP_psia", "FSIP_psia", "Hydrostatic_After_psia", "Gauge_Temperature", "Mobility")
        With xlWorkBk.Sheets("Pressure_Data")
            .Range("HeaderLabels").ClearContents
            .Cells(5, 3).Value = "Pre-Test Depth" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(0))) & " MDRT)"
            .Cells(5, 4).Value = "Pre-Test Depth" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(1))) & " TVDSS)"
            .Cells(5, 5).Value = "Hydro. Before" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(2))) & "a)"
            .Cells(5, 6).Value = "IFP" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(3))) & "a)"
            .Cells(5, 7).Value = "FSIP" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(4))) & "a)"
            .Cells(5, 8).Value = "Hydro. After" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(5))) & "a)"
            .Cells(5, 9).Value = "Guage Temp." & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(6))) & ")"
            .Cells(5, 10).Value = "Mobility" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(7))) & ")"
        End With
        iRow = 6
        iColumn = 2
        With xlWorkBk.Sheets("Pressure_Data")
            Do While Not rsPressures.EOF
            'sMsg = "Exporting is " & Format(rsPressures.PercentPosition, "##0") & "% Complete."
            sMsg = "Exporting is " & Format((rsPressures.AbsolutePosition / nPressureCount) * 100, "##0") & "% Complete."
            ShowStatus (sMsg)
            For Each objField In rsPressures.Fields
                'Debug.Print fldLoop.Name
                'If fldLoop.OrdinalPosition > 6 Then
                If objField.Name <> "Pretest_Number" And objField.Name <> "Comments" Then
                    X = cu.getX(stbl, objField.Name, objField.Value)
                    .Cells(iRow, iColumn).Value = Format(X, "0.0")
                    iColumn = iColumn + 1
                Else
                    .Cells(iRow, iColumn).Value = objField.Value
                    iColumn = iColumn + 1
                End If
            Next
            iColumn = 2
            iRow = iRow + 1
            rsPressures.MoveNext
            Loop
        End With
        
        Load_Logos
        sLogoPath = ""
        Call BlobToFile(rsLogos!logoObject, sLogoPath)
        Dim objSheet As Excel.Worksheet
        'Dim objObject As Excel.OLEObject
        'Dim objWorkBook As Excel.Workbook
        'Dim objShape As Excel.Shape
        'Dim txtText As String
        'Dim txtText1 As String
        Dim pos As Long
        Dim Left As Integer, Top As Integer, Width As Integer, Height As Integer
        xlWorkBk.Sheets("Pressure_Data").Activate
        Set xlsChart = xlWorkBk.Sheets("Chart")
        Set objSheet = xlWorkBk.Sheets("Pressure_Data")
        Left = rsLogos.Fields("LogoObject2Left")
        Top = rsLogos.Fields("LogoObject2Top")
        Width = rsLogos.Fields("LogoWidth") * (rsLogos.Fields("LogoObject2_X_Aspect_Ratio") / 100)
        Height = rsLogos.Fields("LogoHeight") * (rsLogos.Fields("LogoObject2_Y_Aspect_Ratio") / 100)
        xlWorkBk.Application.Visible = True
        xlWorkBk.Windows(1).Visible = True
        xlWorkBk.Application.WindowState = xlMinimized
        With objSheet
            .Activate
            .Visible = xlSheetVisible
            .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left, Top, Width, Height
        End With
        With xlsChart
            .Activate
            .Visible = True
            .HasTitle = True
            .ChartTitle.Text = Trim(sWellName) & " -  WIRELINE PRESSURE PLOT"
            .Axes(xlCategory).AxisTitle.Caption = "Pressure (" & cu.Label(stbl, CStr(HeaderArray(4))) & "a)"
            .Axes(xlValue).AxisTitle.Caption = "Depth (" & cu.Label(stbl, CStr(HeaderArray(1))) & " TVDSS)"
            .Axes(xlCategory).MinimumScaleIsAuto = True
            .Axes(xlCategory).MaximumScaleIsAuto = True
            .Axes(xlValue).MinimumScaleIsAuto = True
            .Axes(xlValue).MaximumScaleIsAuto = True
            'OLE1.DoVerb (0)
            .Select
            .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left, Top, Width, Height
            For Each Shape In xlsChart.Shapes
                If Shape.Type = msoPicture Then
                    sShapeName = Shape.Name
                    .Shapes(sShapeName).Line.Style = msoLineSingle
                    .Shapes(sShapeName).Line.Visible = msoTrue
                End If
            Next
            'OLE1.Update
            .Application.WindowState = xlMinimized
            '.Shapes("AutoShape 3").TextFrame.Characters.Text = txtText
        End With
        
        Set xlsChart = Nothing
        
        
        ShowStatus ("Ready")
        
        Screen.MousePointer = vbDefault
        'sSaveFileNAme = xlApp.Application.GetSaveAsFilename( _
        'InitialFileName:=sExportFileName & ".xls")
        'sSaveFileName = xlWorkBk.Application.GetSaveAsFilename( _
        'InitialFileName:=sExportFileName & ".xls")
        sSaveFileName = xlWorkBk.Application.GetSaveAsFilename( _
            InitialFileName:=sExportFileName & ".xls", _
            fileFilter:="Excel Files (*.xls), *.xls")
        xlWorkBk.Application.ActiveWindow.Activate
        pos = InStr(sSaveFileName, "WLPressures.xls")
        If sSaveFileName <> False And pos = 0 Then
            xlWorkBk.SaveAs sSaveFileName
            'xlWorkBk.[Close] True, sSaveFileName
            'Set xlWorkBk = GetObject(sSaveFileName)
            'Set xlSheet = xlWorkBk.Worksheets(3)
            xlWorkBk.Saved = True
            xlWorkBk.Sheets("Pressure_Data").Activate
            xlWorkBk.Application.Visible = True
            xlWorkBk.Windows(1).Visible = True
            xlWorkBk.Application.WindowState = xlMaximized
        Else
            On Error GoTo ExportError
            If Not (xlWorkBk Is Nothing) Then
                xlWorkBk.[Close] False
                Set xlWorkBk = Nothing
            End If
            If pos > 0 Then
                MsgBox "Do Not use a filename of 'WLPressures.xls' ", vbOKOnly + vbInformation
            Else
                MsgBox "File Not Saved", vbOKOnly + vbInformation
            End If
        End If
    End If

exit_sub:
    'Release memory
            
    If Not (rsPressureHeader Is Nothing) Then
        Set rsPressureHeader = Nothing
    End If
    If Not (rsPressures Is Nothing) Then
        Set rsPressures = Nothing
    End If
            
   RWEB_Close
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub

ExportError:
    LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
    Resume exit_sub
End Sub


Private Sub Form_Load()
    optExportType(0).Value = True
End Sub


Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    
    If Not (xlWorkBk Is Nothing) Then
        xlWorkBk.[Close] False
        Set xlWorkBk = Nothing
    End If
    
    ' Set xlSheet = Nothing
End Sub
Private Sub Load_Logos()
Dim sSQL As String
    
   ReportName = "WLPressures.xls"
   sSQL = "SELECT LogoPath, LogoObject, LogoObjectComments, LogoWidth, LogoHeight, ReportName," _
      & "   LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " _
      & "   LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio " _
      & " FROM Logos, LU_Reports WHERE Logos.LogoID = LU_Reports.LogoID " _
      & " AND ReportName = " & SqlChar(ReportName)
   Set rsLogos = New ADODB.Recordset
   rsLogos.CursorLocation = adUseClient
   
   RWEB_Open
   rsLogos.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rsLogos.ActiveConnection = Nothing
   RWEB_Close

End Sub


