VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LASImporter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private objConnection As ADODB.Connection
Private oRSSurvey As ADODB.Recordset
Private g_InterpolateError As String
Private HoleId As String

Public Type LASData
    Depth As Double
    Value As Double
End Type

Public Sub Init(ByVal Connection As ADODB.Connection, ByVal sHoleId As String)
    Set objConnection = Connection
    HoleId = sHoleId
End Sub

Private Function GetTitle(ByVal strSourceTitle As String, ByVal strAliasPath As String) As String
    Dim objReader As New IniReader
    Dim arl() As String
    Dim arlHeader() As String
    Dim strHasilHeader As String
    Dim arlValue() As String
    Dim strHasil As String
    Dim s As Variant
    Dim v As Variant
    Dim blnExit As Boolean
    
    blnExit = False
    
    objReader.Init strAliasPath
    arl = objReader.Read()
    
    For Each s In arl
        strHasil = s
        arlHeader = Split(strHasil, "=")
        strHasilHeader = arlHeader(0)
        arlValue = Split(arlHeader(1), ",")
        
        
        For Each v In arlValue
            If strSourceTitle = v Then
                blnExit = True
                Exit For
            End If
        Next
        
        If blnExit = True Then
            Exit For
        End If
    Next
    
    If blnExit = True Then
        GetTitle = strHasilHeader
    Else
        GetTitle = ""
    End If
    
    
    
End Function

Public Sub Import(ByVal sLASFile As String, ByVal BoreHole As Object, ByVal AliasFile As String)
    
    Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean

Dim sTxt As String
Dim sTxtExt As String
Dim sDepth As Double
Dim sGammaRay As Double
Dim sCurveVal As String

Dim iOfs As Integer
Dim iStart As Integer

'Dim oSeries As PDSIGraphing.CSeries
'Dim oPresSeries As PDSIGraphing.CSeries
'Dim oPoint As PDSIGraphing.CSeriesPoint

Dim iPlotValue() As Integer
Dim sDepthUnit As String
Dim dRTElevation As Double
Dim iLoop As Long
Dim bNoPlotData As Boolean
Dim frmLASSelect As frmLASLogSelect
'Dim sLASFile As String
Dim dConvFactor As Double
Dim sPlotItemName() As String
Dim lVar As Long

Dim sDelim As String

Dim bConvertToTVD As Boolean
Dim oPointAbove As cSurveyPoint
Dim oPointBelow As cSurveyPoint
Dim oSvyPoint As cSurveyPoint
Dim sSurveyID As String
Dim dblMinX As Double
Dim dblMaxX As Double
Dim bGotMin As Boolean
Dim bStartSetupGammaDisplay As Boolean
'Dim cu As PDSIUOM.UOM
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim X As Variant
Dim sCurveVals() As String
Dim bStepDirection As Boolean

Dim sngLASVersion As Single
Dim sLASDelim As String
Dim bLASWrap As Boolean
Dim nlCurveCount As Long

    Set frmLASSelect = New frmLASLogSelect
    frmLASSelect.Connection = objConnection
    frmLASSelect.LASFile = sLASFile  'App.Path & "\test.las"
    frmLASSelect.SelectedHoleId = HoleId
'    Load frmLASSelect

    frmLASSelect.Show vbModal ', Me
    
   If frmLASSelect.AllOK Then
      iPlotValue = frmLASSelect.PlotItems
      sDepthUnit = frmLASSelect.DepthUnit
      dRTElevation = frmLASSelect.RTElevation
      sPlotItemName = frmLASSelect.PlotItemNames
   
      sngLASVersion = frmLASSelect.LASVersion
      sLASDelim = frmLASSelect.LASDelim
      bLASWrap = frmLASSelect.LASWrap
      If bLASWrap And (sngLASVersion >= 3) Then
         bLASWrap = False
      End If
      If frmLASSelect.LASStepDir > 0 Then
         bStepDirection = True ' Direction of LAS data Increases with Depth
      Else
         bStepDirection = False ' Direction of LAS data is negative deepest to shallowest in the las file
      End If
      bConvertToTVD = frmLASSelect.ConvertToTVD
      nlCurveCount = frmLASSelect.CurveCount
   Else
      Set frmLASSelect = Nothing
      Exit Sub
   End If

   Set frmLASSelect = Nothing
   
   
   If bConvertToTVD Then
      sSurveyID = GetSurveyHeader
   End If
   
   
   If UCase(sLASDelim) = "COMMA" Then
      sDelim = ","
   ElseIf UCase(sLASDelim) = "TAB" Then
      sDelim = vbTab
   ElseIf UCase(sLASDelim) = "SPACE" Then
      sDelim = " "
   Else
      sDelim = " "
   End If
   
Screen.MousePointer = vbHourglass
DoEvents

   '1m = 3.28083989501312 ft

    dConvFactor = 1
    
   'Metre -> Feet
   'If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "F" Then
   If UCase(Left$(UnitUtil.GetCurrentUnit("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "F" Then
      If UCase(Left$(sDepthUnit, 1)) = "M" Then
         dConvFactor = CDbl(3.28083989501312)
      End If
   End If
   
   'Feet -> Metre
   'If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "M" Then
   If UCase(Left$(UnitUtil.GetCurrentUnit("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "M" Then
      If UCase(Left$(sDepthUnit, 1)) = "F" Then
         dConvFactor = 1 / CDbl(3.28083989501312)
      End If
   End If
   
   Set oFS = New Scripting.FileSystemObject
   'Set oTS = oFS.OpenTextFile(App.Path & "\test.las", ForReading)
   Set oTS = oFS.OpenTextFile(sLASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   Dim strDepthWithoutTVD As String
   
   'Collection of WellCAD logs
   Dim objLogCollection As Collection
   Set objLogCollection = New Collection
   
   
   
   Dim objLogDataCollectionCollection As Collection
   Set objLogDataCollectionCollection = New Collection
   
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      
      If Left(sTxt, 4) = "  74" Then
        'MsgBox Left(sTxt, 4)
      End If
        'MsgBox Left(sTxt, 5)
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then 'ASCII log
            bInAsciiLog = True
            bInVersion = False
            bInParameter = False
            bInCurve = False
            
            
'            If graGamma.Series.Count > 0 Then
'               Set oSeries = graGamma.Series(1)
'               oSeries.SeriesLabel = sPlotItemName
'               Do While oSeries.SeriesPoints.Count > 0
'                  oSeries.SeriesPoints.Remove 1
'               Loop
'            Else
'               Set oSeries = graGamma.Series.Add(sPlotItemName, "") '"CGR", "")
'               'oSeries.SeriesShape = stLine
'               'oSeries.SeriesShapeSize = 1
'               'oSeries.SeriesShapeColor = vbBlue
'            End If
            
            'Remarked by DI - we don't need to release anything here
'            If graGamma.Series.Count > 0 Then
'               Do While graGamma.Series.Count > 0
'                  graGamma.Series.Remove 1
'               Loop
'            End If
            
            'Iterate through selected plot in LAS file
            Dim objLog As Object
            Dim strItemName As String
            Dim objLogDataCollection As Collection
            
            For lVar = 0 To UBound(sPlotItemName)
                'YFC 20120606
                If AliasFile = "" Then
                    strItemName = ""
                    strItemName = sPlotItemName(lVar)
                Else
                    strItemName = ""
                    strItemName = GetTitle(sPlotItemName(lVar), AliasFile)
                    If strItemName = "" Then
                        strItemName = sPlotItemName(lVar)
                    End If
                End If
                
                'Set objLog = LogUtil.GetLogByTitle(BoreHole, sPlotItemName(lVar))
                Set objLog = LogUtil.GetLogByTitle(BoreHole, strItemName)
                'objLogCollection.Add objLog
                
                If Not objLog Is Nothing Then
                    objLogCollection.Add objLog
                
                    Set objLogDataCollection = New Collection
                    objLogDataCollectionCollection.Add objLogDataCollection
                Else
                    Set objLog = BoreHole.InsertNewLog(1)
                    objLog.Name = strItemName
                    objLog.PenColor = vbMagenta
                    objLog.PenWidth = 8
                    objLog.SetPosition 0, 0.05
                
                    objLogCollection.Add objLog
                
                    Set objLogDataCollection = New Collection
                    objLogDataCollectionCollection.Add objLogDataCollection
                    
                    'objLogDataCollectionCollection.Add Nothing
                End If
                
'               Set oSeries = graGamma.Series.Add(sPlotItemName(lVar), "") '"CGR", "")
'
'               oSeries.ShowLine = True
'               Select Case lVar
'                  Case 0: oSeries.LineColor = vbBlue
'                  Case 1: oSeries.LineColor = vbGreen
'                  Case 2: oSeries.LineColor = vbMagenta
'                  Case 3: oSeries.LineColor = vbYellow
'                  Case 4: oSeries.LineColor = vbRed
'               End Select
'               oSeries.LineStyle = vbSolid
'               oSeries.LineSize = 1
'
'               oSeries.ShowMarkers = False
'               'oSeries.SeriesShape = stLine
'               'oSeries.SeriesShapeSize = 1
'               'oSeries.SeriesShapeColor = vbBlue
'
'               oSeries.ScaleMinX = 0
'               oSeries.ScaleMaxX = 200
            Next
            
         ElseIf Left$(sTxt, 2) = "~V" Then 'Version info
            bInVersion = True
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~P" Then 'Parameter info
            bInParameter = True
            bInVersion = False
            bInAsciiLog = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~C" Then  'Curve
            bInCurve = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         Else
            bInCurve = False
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If 'If bInCommand Then
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
'            Debug.Print sTxt
         End If
         
         If bInParameter Then
'            Debug.Print sTxt
         End If
         
         If bInCurve Then
'            Debug.Print sTxt
         End If
         
         'If bInAsciiLog Then
         If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
            'Stop
            'find first field - DEPTH
            If bLASWrap Then
               'Try to build single line from multiple lines
               Do While InStr(1, sTxt, sDelim & sDelim) > 0
                  sTxt = Replace(sTxt, sDelim & sDelim, sDelim)
               Loop
               
               sCurveVals = Split(sTxt, sDelim)
               
               Do While (UBound(sCurveVals) + 1) < nlCurveCount
                  'Read next line and append
                  If oTS.AtEndOfStream Then
                     Exit Do
                  End If
                  sTxtExt = ""
                  sTxtExt = oTS.ReadLine
                  sTxt = sTxt & sDelim & sTxtExt
               
                  Do While InStr(1, sTxt, sDelim & sDelim) > 0
                     sTxt = Replace(sTxt, sDelim & sDelim, sDelim)
                  Loop
                  
                  sCurveVals = Split(sTxt, sDelim)
               Loop
               
            End If
            
            iStart = 1
            iOfs = InStr(iStart, sTxt, sDelim)
            Do While iOfs = iStart
               iStart = iStart + 1
               iOfs = InStr(iStart, sTxt, sDelim)
            Loop
            If iOfs > 0 Then  'Check if actually have a depth field (otherwise ignore this data line)
               sDepth = Val(Left$(sTxt, iOfs - 1))
               
'   If sDepth = 2002.6 Then
'      Stop
'   End If
               sTxt = Mid$(sTxt, iOfs)
               
               sDepth = (sDepth * dConvFactor)
               If Not bConvertToTVD Then
                  sDepth = sDepth - dRTElevation
               End If
               
               If bConvertToTVD Then '// And bStepDirection Then
   '               ReleaseObject oPointAbove
   '               ReleaseObject oPointBelow
   '               ReleaseObject oSvyPoint
   
                  If (oPointAbove Is Nothing) Then
                     Set oPointAbove = GetSurveyPointAboveMD(sDepth, sSurveyID, Not bStepDirection)
                  End If
                  If (oPointBelow Is Nothing) Then
                     Set oPointBelow = GetSurveyPointBelowMD(sDepth, sSurveyID, Not bStepDirection)
                  End If
                  
                  If Not (oPointAbove Is Nothing) And Not (oPointBelow Is Nothing) Then
                     'Since we never reset these variables, check whether both points are still valid
                     If oPointBelow.MeasuredDepth <= sDepth Or oPointAbove.MeasuredDepth >= sDepth Then
                        Set oPointAbove = GetSurveyPointAboveMD(sDepth, sSurveyID, Not bStepDirection)
                        Set oPointBelow = GetSurveyPointBelowMD(sDepth, sSurveyID, Not bStepDirection)
                     End If
                  End If
                  
                  'If point above and below available, calculate TVD
                  If Not (oPointAbove Is Nothing) And Not (oPointBelow Is Nothing) Then
                     Set oSvyPoint = New PDSISCALC.cSurveyPoint
                     If Interpolate(sDepth, 0, oPointAbove, oPointBelow, oSvyPoint) <> 0 Then
                        Set oSvyPoint = Nothing
                        g_InterpolateError = "Not able to calculate TVD from entered MD"
                        'If Not bBypassMessages Then
                            'MsgBox g_InterpolateError 'Remarked by DI, get all "uncalculated depth" and show message later (instead of one by one)
                        'End If
                        'Set InterpolatePointZZ = Nothing
                        If strDepthWithoutTVD <> "" Then
                           strDepthWithoutTVD = strDepthWithoutTVD & ", "
                        End If
                        strDepthWithoutTVD = strDepthWithoutTVD & sDepth
                     Else
                        'oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
                        'Set InterpolatePointZZ = oNewPoint
                     End If
                  Else
                     Set oSvyPoint = Nothing
                  End If
                  
                  'Set oSvyPoint = InterpolatePoint(sDepth)
                  
                  If Not (oSvyPoint Is Nothing) Then
                     sDepth = oSvyPoint.TrueVerticalDepth
                     sDepth = sDepth - dRTElevation
      '               If sDepth > 8550 Then
      '                  Stop
      '               End If
                  End If
                  
                  DoEvents
              ' ElseIf bConvertToTVD And Not bStepDirection Then
               '   MsgBox "Cannot convert to TVD as LAS file Depth Direction is reversed", vbInformation, "LAS Import"
                '  GoTo exit_sub
               End If
               'find second field - CGR
               
               
   '            'Skip to plot data
   '            For iLoop = 2 To (iPlotValue(0) - 1)
   '               'If iPlotValue = 2 Then
   '                  iStart = 1
   '                  iOfs = InStr(iStart, sTxt, sDelim)
   '                  Do While iOfs = iStart And iOfs <> 0
   '                     iStart = iStart + 1
   '                     iOfs = InStr(iStart, sTxt, sDelim)
   '                  Loop
   '                  'sGammaRay = Val(Left$(sTxt, iOfs - 1))
   '                  If iOfs <> 0 Then
   '                     sTxt = Mid$(sTxt, iOfs)
   '                  Else
   '                     bNoPlotData = True
   '                     Exit For
   '                  End If
   '               'End If
   '            Next
   '
   '            'Should now be at plot data
   '            'If Not bNoPlotData Then
   '            If Not bNoPlotData Or (iLoop = iPlotValue(0)) Then
   '               iStart = 1
   '               iOfs = InStr(iStart, sTxt, sDelim)
   '               Do While iOfs = iStart And iOfs <> 0
   '                  iStart = iStart + 1
   '                  iOfs = InStr(iStart, sTxt, sDelim)
   '               Loop
   '               If iOfs <> 0 Then
   '                  On Error Resume Next
   '                  sGammaRay = Val(Left$(sTxt, iOfs - 1))
   '                  sTxt = Mid$(sTxt, iOfs)
   '                  On Error GoTo 0
   '               Else
   '                  On Error Resume Next
   '                  sGammaRay = Val(sTxt)
   '                  On Error GoTo 0
   '               End If
   '
   '               oSeries.SeriesPoints.Add sGammaRay, sDepth
   '            End If
               
               If bConvertToTVD And (oSvyPoint Is Nothing) Then
                  'Do nothing
                  'exit loop
               Else
                  For lVar = 0 To UBound(iPlotValue)
                     'If sDepth = 4094 Then Stop
                     sCurveVal = GetCurveValue(iPlotValue(lVar) + 1, sTxt, sDelim)
                     If sCurveVal <> "" Then
                        On Error Resume Next
                        sGammaRay = Val(sCurveVal)
                        'On Error GoTo 0
                        On Error GoTo err_handler
                        'TODO: convert to log generation
                        Set objLog = objLogCollection(lVar + 1)     'TODO: check index
                        If Not objLog Is Nothing Then
                            'TODO: how to generate array and later assign it?
                            'OR can we just add it one by one??
                            'objLog.InsertDataAtDepth sDepth, sGammaRay
                            
                            'Check whether this log data in depth range
                            Dim blnDepthInRange As Boolean
                            blnDepthInRange = True
                            If Not Config.AllDepths Then
                                blnDepthInRange = sDepth >= Config.StartDepth And sDepth <= Config.EndDepth
                            End If
                            
                            If blnDepthInRange Then
                                Set objLogDataCollection = objLogDataCollectionCollection(lVar + 1)
                                Dim objData As LASData
                                objData.Depth = sDepth
                                objData.Value = sGammaRay
                                objLogDataCollection.Add objData
                            End If
'                        Else
'                            GenerateNewLog BoreHole, "Gemma"
                            
                            'Generate log otomatis
                            'Dim objBoreHole As WellCAD.BoreHole
                            'objLog = objBoreHole.Log(1)
                            
                            
                            
                        End If
                        'graGamma.Series(lVar + 1).SeriesPoints.Add sGammaRay, sDepth
                     End If
                  Next
              
               End If
            End If   'If iOfs > 0 Then
         
         End If   'If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
      
      End If
   
   Loop
   
    'Assign data to log
    'TODO: Append log
    Dim i As Integer
    For i = 1 To objLogCollection.Count
        Set objLog = objLogCollection(i)
        If Not objLog Is Nothing Then 'Only populate log when presence in the document
            Set objLogDataCollection = objLogDataCollectionCollection(i)
            Dim objArr()
            Dim intRow As Integer
            objArr = MakeArray(objLog, objLogDataCollection.Count, intRow)

'            ReDim objArr(0 To objLogDataCollection.Count, 0 To 1)
'            objArr(0, 0) = "Depth"
'            objArr(0, 1) = objLog.Name

            Dim j As Integer
            For j = 1 To objLogDataCollection.Count
                objData = objLogDataCollection(j)
                objArr(intRow + j - 1, 0) = objData.Depth
                objArr(intRow + j - 1, 1) = objData.Value
            Next j

            objLog.DataTable = objArr

            'Adjust scaling
            objLog.ScaleLow = 0 'objLog.DataMin
            objLog.ScaleHigh = objLog.DataMax
        End If
    Next i
   'LoadGammaPressureChecks
   
   'Clean up
   Set objLogCollection = Nothing
   Set objLogDataCollection = Nothing
   Set objLogDataCollectionCollection = Nothing
   
   
StartSetupGammaDisplay:
'   bStartSetupGammaDisplay = True
'
'   With graGamma
'      .AllowConfiguration = False
'      .AllowConfigurationSeries = True
'
'      .NoRightMargin = True
'      .MultiScale = True
'
'      .Series(1).ScaleMinX = 0
'      .Series(1).ScaleMaxX = 200
'
'      With .XAxis
'         .Min = 0
'         .Max = 200
'         .ShowGridlines = graPressure.XAxis.ShowGridlines 'True
'         .ShowMinorGridlines = graPressure.XAxis.ShowMinorGridlines 'True 'False
'         .Unit = .Max
'         .MinorUnit = 100
'         .MinorAxisColor = graPressure.XAxis.MinorAxisColor
'         .MinorAxisLineStyle = graPressure.XAxis.MinorAxisLineStyle
'         .MinorAxisTickMark = graPressure.XAxis.MinorAxisTickMark
'
'         .AxisColor = graPressure.XAxis.AxisColor
'         .AxisLineStyle = graPressure.XAxis.AxisLineStyle
'         .AxisTickMark = graPressure.XAxis.AxisTickMark
'
'         With .Font
'            .Bold = graPressure.XAxis.Font.Bold
'            .Color = graPressure.XAxis.Font.Color
'            .FontName = graPressure.XAxis.Font.FontName
'            .Italic = graPressure.XAxis.Font.Italic
'            .Size = graPressure.XAxis.Font.Size
'            .Strikethru = graPressure.XAxis.Font.Strikethru
'            .Underline = graPressure.XAxis.Font.Underline
'         End With
'      End With
'
'      With .YAxis
'         .Min = graPressure.YAxis.Min
'         .Max = graPressure.YAxis.Max
'         .ShowGridlines = graPressure.YAxis.ShowGridlines
'         .ShowMinorGridlines = graPressure.YAxis.ShowMinorGridlines
'         .Unit = graPressure.YAxis.Unit
'         .MinorUnit = graPressure.YAxis.MinorUnit
'         .AxisColor = graPressure.YAxis.AxisColor
'         .AxisLineStyle = graPressure.YAxis.AxisLineStyle
'         .AxisTickMark = graPressure.YAxis.AxisTickMark
'         .MinorAxisColor = graPressure.YAxis.MinorAxisColor
'         .MinorAxisLineStyle = graPressure.YAxis.MinorAxisLineStyle
'         .MinorAxisTickMark = graPressure.YAxis.MinorAxisTickMark
'         .Reverse = graPressure.YAxis.Reverse
'         With .Font
'            .Bold = graPressure.YAxis.Font.Bold
'            .Color = graPressure.YAxis.Font.Color
'            .FontName = graPressure.YAxis.Font.FontName
'            .Italic = graPressure.YAxis.Font.Italic
'            .Size = graPressure.YAxis.Font.Size
'            .Strikethru = graPressure.YAxis.Font.Strikethru
'            .Underline = graPressure.YAxis.Font.Underline
'         End With
'      End With
'
'      With .YAxisLabel
'         .Caption = graPressure.YAxisLabel.Caption
'         .Visible = graPressure.YAxisLabel.Visible
'         With .Font
'            .Bold = graPressure.YAxisLabel.Font.Bold
'            .Color = graPressure.YAxisLabel.Font.Color
'            .FontName = graPressure.YAxisLabel.Font.FontName
'            .Italic = graPressure.YAxisLabel.Font.Italic
'            .Size = graPressure.YAxisLabel.Font.Size
'            .Strikethru = graPressure.YAxisLabel.Font.Strikethru
'            .Underline = graPressure.YAxisLabel.Font.Underline
'         End With
'      End With
'
'      With .XAxisLabel
'         .Caption = "" 'sPlotItemName(0) ' "CGR"
'         .Visible = True
'         With .Font
'            .Bold = graPressure.XAxisLabel.Font.Bold
'            .Color = graPressure.XAxisLabel.Font.Color
'            .FontName = graPressure.XAxisLabel.Font.FontName
'            .Italic = graPressure.XAxisLabel.Font.Italic
'            .Size = graPressure.XAxisLabel.Font.Size
'            .Strikethru = graPressure.XAxisLabel.Font.Strikethru
'            .Underline = graPressure.XAxisLabel.Font.Underline
'         End With
'      End With
'
'      With .ChartLabel
'         .Visible = graPressure.ChartLabel.Visible  'False
'         With .Font
'            .FontName = graPressure.ChartLabel.Font.FontName
'            .Color = graPressure.ChartLabel.Font.Color
'            .Bold = graPressure.ChartLabel.Font.Bold
'            .Italic = graPressure.ChartLabel.Font.Italic
'            .Size = graPressure.ChartLabel.Font.Size
'            .Strikethru = graPressure.ChartLabel.Font.Strikethru
'            .Underline = graPressure.ChartLabel.Font.Underline
'         End With
'      End With
'   End With
'
'   With graPressure
'      With .YAxis
'         '.ShowGridlines = False
'         '.ShowMinorGridlines = False
'         .AxisTickMark = tmNone
'         .MinorAxisTickMark = tmNone
'         .ShowScale = False
'      End With
'
'      .YAxisLabel.Visible = False
'   End With
'
'   'graGamma.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), graGamma.Width, Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
'   'graGamma.Visible = True
'   'graPressure.Move graGamma.Left + graGamma.Width, (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - graGamma.Width - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
'
'   With picGraph
'      'graGamma.Visible = True
'      imgGraphSplitter.Visible = True
'      imgGraphSplitter.ZOrder 0
'      imgGraphSplitter.Left = graGamma.Width
'
'      'If Not graGamma.Visible Then
'      '   'graPressure.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
'      '   graPressure.Move .ScaleLeft, .ScaleTop, .ScaleWidth - (Screen.TwipsPerPixelX * 0), .ScaleHeight - (Screen.TwipsPerPixelY * 0)
'      'Else
'         'graGamma.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), graGamma.Width, Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
'         'graPressure.Move graGamma.Left + graGamma.Width, (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - graGamma.Width - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
'         graGamma.Move .ScaleLeft, .ScaleTop, graGamma.Width, .ScaleHeight
'         'graGamma.Visible = True
'
'         imgGraphSplitter.ZOrder 0
'         imgGraphSplitter.Visible = True
'         imgGraphSplitter.Height = picGraph.Height
'         imgGraphSplitter.Width = (Screen.TwipsPerPixelX * 4)
'         'picGraph.Line (imgGraphSplitter.Left, imgGraphSplitter.Top)-(imgGraphSplitter.Left + imgGraphSplitter.Width, imgGraphSplitter.Height)
'         'picGraph.Line (imgGraphSplitter.Left - 100, imgGraphSplitter.Top)-(imgGraphSplitter.Left + imgGraphSplitter.Width, imgGraphSplitter.Height), vbBlack
'         'graPressure.Move graGamma.Left + graGamma.Width, .ScaleTop, .ScaleWidth - graGamma.Width, .ScaleHeight
'         graPressure.Move imgGraphSplitter.Left + imgGraphSplitter.Width, .ScaleTop, .ScaleWidth - imgGraphSplitter.Width - imgGraphSplitter.Left, .ScaleHeight
'      'End If
'   End With
'
'   graPressure.AllowSync = True
'   Set graPressure.SyncGraph = graGamma.MeReference
'
'   For Each oSeries In graGamma.Series
'      If Not oSeries.SpecialSeries Then
'         If oSeries.SeriesPoints.Count > 0 Then
'         '   dblMinX = oSeries.SeriesPoints(1).X
'         '   dblMaxX = dblMinX
'            dblMinX = 9999999
'            dblMaxX = -9999999
'         Else
'            dblMinX = 0
'            dblMaxX = 0
'         End If
'
'         For Each oPoint In oSeries.SeriesPoints
'            If oPoint.X <> -999.25 Then
'               If oPoint.X < dblMinX Then
'                  dblMinX = oPoint.X
'               End If
'               If oPoint.X > dblMaxX Then
'                  dblMaxX = oPoint.X
'               End If
'            End If
'         Next
'
'         If dblMinX = 9999999 Then
'            dblMinX = 0
'            dblMaxX = 0
'         End If
'
'         oSeries.ScaleMinX = dblMinX
'         oSeries.ScaleMaxX = dblMaxX
'      End If
'   Next
   
   If strDepthWithoutTVD <> "" Then
      MsgBox "Cannot calculate TVD for these depth: " & vbCrLf & strDepthWithoutTVD, vbExclamation
   End If
   
exit_sub:
'   ReleaseObject cSurveyPoint
'   ReleaseObject cSurveyPoint
'   ReleaseObject cSurveyPoint
'   ReleaseObject rs
'   ReleaseObject cu
'   If bStartSetupGammaDisplay Then
'      graGamma.Refresh
'      graGamma.Visible = True
'   End If
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, "LoadGammaRayData"
   
'   If Not bStartSetupGammaDisplay Then
'      Resume StartSetupGammaDisplay
'   End If
   
   Resume exit_sub
Resume

End Sub



Private Function MakeArray(ByVal Log As Object, ByVal RecordCount As Long, ByRef StartRow As Integer) As Variant()
    
    On Error GoTo ErrorHandler
    
    If Config.NewDocument Then
        MakeArray = MakeNewArray(RecordCount, Log.Name)
        StartRow = 1
        Exit Function
    End If
    
    Dim objExistingData()
    objExistingData = Log.DataTable
    
    If Not IsArray(objExistingData) Then
        MakeArray = MakeNewArray(RecordCount, Log.Name)
        StartRow = 1
        Exit Function
    End If
    
    Dim objArr()
    ReDim objArr(0 To (UBound(objExistingData, 1) + RecordCount), 0 To 1)
    CopyArray objExistingData, objArr
    StartRow = UBound(objExistingData, 1) + 1
    MakeArray = objArr
    
    Exit Function
    
ErrorHandler:
    
    MakeArray = MakeNewArray(RecordCount, Log.Name)
    StartRow = 1
    
End Function

Private Function MakeNewArray(ByVal RecordCount As Long, ByVal LogName As String) As Variant()
    
    Dim objArray()
    ReDim objArray(0 To RecordCount, 0 To 1)
    objArray(0, 0) = "Depth"
    objArray(0, 1) = LogName

    MakeNewArray = objArray
    
End Function

Private Function GetSurveyHeader(Optional ByVal szSurveyID As String = "") As String
Dim ors As ADODB.Recordset
Dim sSQL As String
'Dim oUOM As PDSIUOM.UOM
Dim dblVertSectionAzimuth As Double
Dim dblDogLegDistance As Double

   On Error GoTo err_handler

'   Set oUOM = New PDSIUOM.UOM
'   oUOM.ConnectionString = cnRweb.ConnectionString
'   oUOM.Load oUOM.ConnectionString, Cur_DisplayUnit

   sSQL = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date,Definitive_Survey,CL_for_DogLeg,Vert_Sect_Plane"
   sSQL = sSQL & " FROM Dir_Survey_Hdr "
   'sSQL = sSQL & " WHERE Well_ID = " & SqlChar(WellID)
   sSQL = sSQL & " WHERE Hole_ID = " & SqlChar(HoleId)
   If szSurveyID <> "" Then
      sSQL = sSQL & " AND Dir_Survey_ID=" & SqlChar(szSurveyID)
   Else
      sSQL = sSQL & " AND Definitive_Survey <> 0"
      sSQL = sSQL & " AND Definitive_Survey IS NOT NULL"
   End If
   
   
   Set ors = SqlUtil.GetRecordset(objConnection, sSQL)
   
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close

   If ors.State <> adStateOpen Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      'Set InterpolatePoint = Nothing
      GoTo exit_function
   End If

   If ors.EOF And ors.BOF Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      'Set InterpolatePoint = Nothing
      GoTo exit_function
   End If

   GetSurveyHeader = ors.Fields("Dir_Survey_ID").Value
   
   If Not IsNull(ors.Fields("Vert_Sect_Plane").Value) Then
      'dblVertSectionAzimuth = oUOM.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", ors.Fields("Vert_Sect_Plane").Value)
      dblVertSectionAzimuth = UnitUtil.ToCurrentUnitSystem("Dir_Survey_Hdr", ors.Fields("Vert_Sect_Plane"), "Vert_Sect_Plane")
   End If
   If Not IsNull(ors.Fields("CL_for_DogLeg").Value) Then
      'dblDogLegDistance = oUOM.getX("Dir_Survey_Hdr", "CL_for_DogLeg", ors.Fields("CL_for_DogLeg").Value)
      dblDogLegDistance = UnitUtil.ToCurrentUnitSystem("Dir_Survey_Hdr", ors.Fields("CL_for_DogLeg"), "CL_for_DogLeg")
   End If

   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals

   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      .VerticalSectionAzimuth = dblVertSectionAzimuth
      '.DogLegDistance = 0 '30
      .DogLegDistance = dblDogLegDistance
      
      .DogLegUnit = 0   'm
      If UnitUtil.GetCurrentUnit("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
         .DogLegDistance = 100
      Else
         .DogLegDistance = 30
      End If
   End With

exit_function:
   SqlUtil.DestroyRecordset ors
'   ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
'   LogError Err.Number, Err.Description, "GetSurveyHeader"
   Resume exit_function
Resume


End Function

Private Function GetCurveValue(ByVal lCurveItem As Long, ByVal sTxt As String, ByVal sDelim As String) As String
Dim lStart As Long
Dim lOfs As Long
Dim lLoop As Long
Dim bNoPlotData As Boolean

   'Skip to plot data
   For lLoop = 2 To lCurveItem - 1
      lStart = 1
      lOfs = InStr(lStart, sTxt, sDelim)
      Do While lOfs = lStart And lOfs <> 0
         lStart = lStart + 1
         lOfs = InStr(lStart, sTxt, sDelim)
      Loop
      
      If lOfs <> 0 Then
         sTxt = Mid$(sTxt, lOfs)
      Else
         bNoPlotData = True
         Exit For
      End If
   Next

   'Should now be at plot data
   'If Not bNoPlotData Then
   If Not bNoPlotData Or (lLoop = lCurveItem) Then
      lStart = 1
      lOfs = InStr(lStart, sTxt, sDelim)
      Do While lOfs = lStart And lOfs <> 0
         lStart = lStart + 1
         lOfs = InStr(lStart, sTxt, sDelim)
      Loop
      If lOfs <> 0 Then
         On Error Resume Next
         'sGammaRay = Val(Left$(sTxt, lOfs - 1))
         GetCurveValue = Left$(sTxt, lOfs - 1)
         'sTxt = Mid$(sTxt, lOfs)
         On Error GoTo 0
      Else
         'sGammaRay = Val(sTxt)
         GetCurveValue = sTxt
      End If
         
      'oSeries.SeriesPoints.Add sGammaRay, sDepth
   End If

End Function

Private Function GetSurveyPointBelowMD(ByVal dblDepth As Double, Optional ByVal szSurveyID As String = "", Optional ByVal IsReversed As Boolean = False) As cSurveyPoint
Dim dblDepth_baseUOM As Double
Dim sSQL As String

Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim sDefinitiveID As String
Dim sngNorthingFactor As Double

   On Error GoTo err_handler

'   If oUOMSurvey Is Nothing Then
'      Set oUOMSurvey = New PDSIUOM.UOM
'      oUOMSurvey.ConnectionString = cnRweb.ConnectionString
'      oUOMSurvey.Load oUOMSurvey.ConnectionString, Cur_DisplayUnit
'   End If
   
   dblDepth_baseUOM = UnitUtil.ToSI("Dir_Survey_Station", "Survey_Depth", dblDepth) ' oUOMSurvey.storeY("Dir_Survey_Station", "Survey_Depth", dblDepth)

   sDefinitiveID = szSurveyID

   If oRSSurvey Is Nothing Then
      sSQL = "SELECT * FROM Dir_Survey_Station "
      sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar(sDefinitiveID)
      sSQL = sSQL & " AND (Survey_Point_Type_ID <> " & SqlChar("Int")
      sSQL = sSQL & " OR Survey_Point_Type_ID IS NULL)"
      sSQL = sSQL & " ORDER BY Survey_Depth"
'      Set oRSSurvey = New ADODB.Recordset
'      RWEB_Open
'      oRSSurvey.Open sSQL, cnRweb
'      Set oRSSurvey.ActiveConnection = Nothing
    Set oRSSurvey = SqlUtil.GetRecordset(objConnection, sSQL)
   End If
   
'   RWEB_Close
   
   If IsReversed Then
      oRSSurvey.MoveFirst
   End If
   oRSSurvey.Find "Survey_Depth>" & Format(dblDepth_baseUOM, "0.000"), , adSearchForward
   
   If (Not oRSSurvey.BOF) And (Not oRSSurvey.EOF) Then
      
      If dblDepth_baseUOM = oRSSurvey.Fields("Survey_Depth").Value Then '//??? Why would you need this??
         oRSSurvey.MoveNext
         If oRSSurvey.EOF Then
            oRSSurvey.MovePrevious
         End If
      End If
      
      Set oPointBelow = New PDSISCALC.cSurveyPoint
      
      oPointBelow.MeasuredDepth = UnitUtil.getX("Dir_Survey_Station", "Survey_Depth", oRSSurvey.Fields("Survey_Depth").Value)
      oPointBelow.Inclination = UnitUtil.getX("Dir_Survey_Station", "Inclination", oRSSurvey.Fields("Inclination").Value)
      oPointBelow.Azimuth = UnitUtil.getX("Dir_Survey_Station", "Azimuth", oRSSurvey.Fields("Azimuth").Value)
      If Not IsNull(oRSSurvey.Fields("TVDRT").Value) Then
         oPointBelow.TrueVerticalDepth = UnitUtil.getX("Dir_Survey_Station", "TVDRT", oRSSurvey.Fields("TVDRT").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Vert_Section").Value) Then
         oPointBelow.VerticalSection = UnitUtil.getX("Dir_Survey_Station", "Vert_Section", oRSSurvey.Fields("Vert_Section").Value)
      End If
      
      If Not IsNull(oRSSurvey.Fields("Local_Y").Value) Then
         oPointBelow.NorthSouth = UnitUtil.getX("Dir_Survey_Station", "Local_Y", oRSSurvey.Fields("Local_Y").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Local_X").Value) Then
         oPointBelow.EastWest = UnitUtil.getX("Dir_Survey_Station", "Local_X", oRSSurvey.Fields("Local_X").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Walk_Rate").Value) Then
         oPointBelow.TurnRate = UnitUtil.getX("Dir_Survey_Station", "Walk_Rate", oRSSurvey.Fields("Walk_Rate").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Build_Rate").Value) Then
         oPointBelow.BuildRate = UnitUtil.getX("Dir_Survey_Station", "Build_Rate", oRSSurvey.Fields("Build_Rate").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("DLS").Value) Then
         oPointBelow.DogLegSeverity = UnitUtil.getX("Dir_Survey_Station", "DLS", oRSSurvey.Fields("DLS").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_Y").Value) Then
         oPointBelow.Northing = oRSSurvey.Fields("UTM_Y").Value
         If oPointBelow.Northing < 0 Then
            oPointBelow.Northing = Abs(oPointBelow.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_X").Value) Then
         oPointBelow.Easting = oRSSurvey.Fields("UTM_X").Value
      End If
   End If
   
   'Point Above
'   oRS.Find "Survey_Depth<" & dblDepth_baseUOM, , adSearchBackward
'   If (Not oRS.BOF) And (Not oRS.EOF) Then
'   End If

exit_function:
   Set GetSurveyPointBelowMD = oPointBelow
   'ReleaseObject oRS
   'ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
'   LogError Err.Number, Err.Description, "GetSurveyPointBelowMD"
   Resume exit_function
Resume
  
End Function


Private Function GetSurveyPointAboveMD(ByVal dblDepth As Double, Optional ByVal szSurveyID As String = "", Optional ByVal IsReversed As Boolean = False) As cSurveyPoint
Dim dblDepth_baseUOM As Double
Dim sSQL As String

Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim sDefinitiveID As String
Dim sngNorthingFactor As Double

   On Error GoTo err_handler
   
'   If oUOMSurvey Is Nothing Then
'      Set oUOMSurvey = New PDSIUOM.UOM
'      oUOMSurvey.ConnectionString = cnRweb.ConnectionString
'      oUOMSurvey.Load oUOMSurvey.ConnectionString, Cur_DisplayUnit
'   End If
   
   dblDepth_baseUOM = UnitUtil.ToSI("Dir_Survey_Station", "Survey_Depth", dblDepth)

   sDefinitiveID = szSurveyID
   
   If oRSSurvey Is Nothing Then
      sSQL = "SELECT * FROM Dir_Survey_Station "
      sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar(sDefinitiveID)
      sSQL = sSQL & " AND (Survey_Point_Type_ID <> " & SqlChar("Int")
      sSQL = sSQL & " OR Survey_Point_Type_ID IS NULL)"
      sSQL = sSQL & " ORDER BY Survey_Depth"
'      Set oRSSurvey = New ADODB.Recordset
'      RWEB_Open
'      oRSSurvey.Open sSQL, cnRweb
'      Set oRSSurvey.ActiveConnection = Nothing
    Set oRSSurvey = SqlUtil.GetRecordset(objConnection, sSQL)
   End If
   
'   RWEB_Close

   'Point Below
   oRSSurvey.Find "Survey_Depth>" & Format(dblDepth_baseUOM, "0.000"), , adSearchForward
   
   If (Not oRSSurvey.BOF) And (Not oRSSurvey.EOF) Then
      If dblDepth_baseUOM = oRSSurvey.Fields("Survey_Depth").Value Then
         oRSSurvey.MoveNext
         If oRSSurvey.EOF Then
            oRSSurvey.MovePrevious
         End If
      End If
   End If
   
   'Point Above
   oRSSurvey.Find "Survey_Depth<=" & Format(dblDepth_baseUOM, "0.000"), , adSearchBackward

   If (Not oRSSurvey.BOF) And (Not oRSSurvey.EOF) Then
   
      Set oPointAbove = New PDSISCALC.cSurveyPoint

      oPointAbove.MeasuredDepth = UnitUtil.getX("Dir_Survey_Station", "Survey_Depth", oRSSurvey.Fields("Survey_Depth").Value)
      
      oPointAbove.Inclination = UnitUtil.getX("Dir_Survey_Station", "Inclination", oRSSurvey.Fields("Inclination").Value)
      oPointAbove.Azimuth = UnitUtil.getX("Dir_Survey_Station", "Azimuth", oRSSurvey.Fields("Azimuth").Value)
      If Not IsNull(oRSSurvey.Fields("TVDRT").Value) Then
         oPointAbove.TrueVerticalDepth = UnitUtil.getX("Dir_Survey_Station", "TVDRT", oRSSurvey.Fields("TVDRT").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Vert_Section").Value) Then
         oPointAbove.VerticalSection = UnitUtil.getX("Dir_Survey_Station", "Vert_Section", oRSSurvey.Fields("Vert_Section").Value)
      End If
      
      If Not IsNull(oRSSurvey.Fields("Local_Y").Value) Then
         oPointAbove.NorthSouth = UnitUtil.getX("Dir_Survey_Station", "Local_Y", oRSSurvey.Fields("Local_Y").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Local_X").Value) Then
         oPointAbove.EastWest = UnitUtil.getX("Dir_Survey_Station", "Local_X", oRSSurvey.Fields("Local_X").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Walk_Rate").Value) Then
         oPointAbove.TurnRate = UnitUtil.getX("Dir_Survey_Station", "Walk_Rate", oRSSurvey.Fields("Walk_Rate").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("Build_Rate").Value) Then
         oPointAbove.BuildRate = UnitUtil.getX("Dir_Survey_Station", "Build_Rate", oRSSurvey.Fields("Build_Rate").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("DLS").Value) Then
         oPointAbove.DogLegSeverity = UnitUtil.getX("Dir_Survey_Station", "DLS", oRSSurvey.Fields("DLS").Value)
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_Y").Value) Then
         oPointAbove.Northing = oRSSurvey.Fields("UTM_Y").Value
         If oPointAbove.Northing < 0 Then
            oPointAbove.Northing = Abs(oPointAbove.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_X").Value) Then
         oPointAbove.Easting = oRSSurvey.Fields("UTM_X").Value
      End If
   End If
   
exit_function:
   Set GetSurveyPointAboveMD = oPointAbove
   'ReleaseObject oRS
   'ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
'   LogError Err.Number, Err.Description, "GetSurveyPointAboveMD"
   Resume exit_function
Resume
   
End Function
