VERSION 5.00
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGraphing.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmTimeDepthChart 
   Caption         =   "Time vs Depth Chart"
   ClientHeight    =   10245
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8880
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTimeDepthChart.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10245
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkMidnight 
      Caption         =   "Show &Midnight Series"
      Height          =   285
      Left            =   2400
      TabIndex        =   3
      Top             =   780
      Value           =   1  'Checked
      Width           =   1875
   End
   Begin VB.CheckBox chkShowLessons 
      Caption         =   "Show &Lessons Series"
      Height          =   285
      Left            =   4410
      TabIndex        =   2
      Top             =   780
      Value           =   1  'Checked
      Width           =   1845
   End
   Begin VB.CheckBox chkDGR 
      Caption         =   "Show 6 AM Series"
      Height          =   285
      Left            =   450
      TabIndex        =   1
      Top             =   780
      Value           =   1  'Checked
      Width           =   1755
   End
   Begin PDSIGraphing.PDSIGraph chart 
      Height          =   7425
      Left            =   0
      TabIndex        =   0
      Top             =   1200
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   13097
      Appearance      =   0
      BorderStyle     =   0
   End
   Begin MSComctlLib.ImageList imgTool 
      Left            =   0
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   30
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0442
            Key             =   "imgZoomIn"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0554
            Key             =   "imgPrint"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0666
            Key             =   "imgCurve"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0778
            Key             =   "imgGradient"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":088A
            Key             =   "imgZoomOut"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":099C
            Key             =   "imgOpsDiary"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0AAE
            Key             =   "imgNew"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0BC0
            Key             =   "imgOpen"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0CD2
            Key             =   "imgProperties"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0DE4
            Key             =   "imgSave"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":0EF6
            Key             =   "imgRegression"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1008
            Key             =   "imgSelect"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":135A
            Key             =   "imgGroup"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":146C
            Key             =   "imgClearGroup"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":157E
            Key             =   "imgSelectSeries"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1690
            Key             =   "imgSample"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":17A2
            Key             =   "imgGrid"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":18B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":19C6
            Key             =   "imgText"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1AD8
            Key             =   "imgHorizontal"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1BEA
            Key             =   "imgQuest"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1CFC
            Key             =   "imgDelete"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1E0E
            Key             =   "imgDelete2"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":1F20
            Key             =   "imgDiscuss"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":2032
            Key             =   "imgOpenBook"
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":2144
            Key             =   "imgLaptop"
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":2256
            Key             =   "imgPaste"
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":2368
            Key             =   "imgEdit"
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":247A
            Key             =   "imgBrowse"
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimeDepthChart.frx":258C
            Key             =   "imgCopy"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'Align Top
      Height          =   630
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1111
      ButtonWidth     =   1482
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Properties"
            Key             =   "Properties"
            Description     =   "Properties"
            Object.ToolTipText     =   "Save"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Save"
            Key             =   "Save"
            Description     =   "Save"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Save As"
            Key             =   "SaveAs"
            Description     =   "Save As"
            Object.ToolTipText     =   "Save As"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Load"
            Key             =   "Load"
            Description     =   "Load"
            Object.ToolTipText     =   "Load"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Delete"
            Key             =   "Delete"
            Object.ToolTipText     =   "Delete"
         EndProperty
      EndProperty
   End
   Begin VB.CheckBox chkShowLabels 
      Caption         =   "Show All Labels"
      Height          =   285
      Left            =   6420
      TabIndex        =   4
      Top             =   780
      Value           =   1  'Checked
      Width           =   1785
   End
End
Attribute VB_Name = "frmTimeDepthChart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const SERIES_LESSONS_LEARNT As String = "LessonsLearnt"
Private Const SERIES_6AM_DEPTH As String = "6AMDepth"
Private Const SERIES_MIDNIGHT_DEPTH As String = "MidnightDepth"
Private Const LABEL_LENGTH_DISPLAYED As Integer = 47
'
Private m_CurViewID As String
Private m_DataHasChanged As Boolean
Private m_UserIDCreated As String
Private m_DateCreated As String
Private m_DateModified As String
Private m_UserCreated As String
Private objUnit As PDSIUOM.UOM
Private m_IsFormClosing As Boolean
Private m_GotProperties As Boolean
Private m_Description As String
Private m_GroupSeries As Integer
Private sStatusFilter As String
Private m_Definitive As Boolean
Private designMode As Boolean



Private Sub chkDGR_Click()
  If (designMode = False) Then
    Dim objSeries As CSeries
    Set objSeries = chart.Series(SERIES_6AM_DEPTH)
    If (Not objSeries Is Nothing) Then
      objSeries.Visible = (chkDGR.value = vbChecked)
      SetTrendLineVisibility SERIES_6AM_DEPTH, (chkDGR.value = vbChecked)
      If (chkDGR.value = 1) Then
        SetTrendLineLabelVisibility SERIES_6AM_DEPTH, (chkShowLabels.value = vbChecked)
      End If
      chart.Refresh
    End If
    
  End If
End Sub

Private Sub SetDgrVisibility(ByVal Visible As Boolean)
    
    Dim objText As CTextObj
    For Each objText In chart.TextObjects
        If Left$(objText.Caption, 3) = "DGR" Then
            objText.Visible = Visible
        End If
    Next objText
    chart.Refresh
    
End Sub

Private Sub SetLessonVisibility(ByVal Visible As Boolean)
    
    Dim objText As CTextObj
    For Each objText In chart.TextObjects
        If Left$(objText.Caption, 6) = "LESSON" Then
            objText.Visible = Visible
        End If
    Next objText
    chart.Refresh
    
End Sub

Private Sub SetTextVisibility(ByRef KeyPrefix As String, ByVal Visible As Boolean)
        
    Dim objText As CTextObj, lngPrefLength As Long
    lngPrefLength = Len(KeyPrefix)
    For Each objText In chart.TextObjects
        'Assume only lesson learnt use text object!
        'If Left$(objText.Key, lngPrefLength) = KeyPrefix Then
            objText.Visible = Visible
        'End If
    Next objText
    
End Sub

Private Sub SetTrendLineVisibility(ByRef KeyPrefix As String, ByVal Visible As Boolean)
        
    Dim objTrendLine As CTrend, lngPrefLength As Long
    lngPrefLength = Len(KeyPrefix)
    For Each objTrendLine In chart.Trends
        If Left$(objTrendLine.Caption, lngPrefLength) = KeyPrefix Then
            objTrendLine.Visible = Visible
        End If
    Next objTrendLine
    
End Sub

Private Sub SetTrendLineLabelVisibility(ByRef KeyPrefix As String, ByVal Visible As Boolean)
        
    Dim objTrendLine As CTrend, lngPrefLength As Long
    lngPrefLength = Len(KeyPrefix)
    For Each objTrendLine In chart.Trends
        If Left$(objTrendLine.Caption, lngPrefLength) = KeyPrefix Then
            If Not Visible Or objTrendLine.TrendLabel <> "" Then
                objTrendLine.showLabel = Visible
                If Not Visible Then
                    objTrendLine.ShowEquation = False
                    objTrendLine.ShowGradient = False
                    objTrendLine.ShowRSquared = False
                End If
            End If
        End If
    Next objTrendLine
    
End Sub

Private Sub chkMidnight_Click()
  If (designMode = False) Then
    Dim objSeries As CSeries
    Set objSeries = chart.Series(SERIES_MIDNIGHT_DEPTH)
    If (Not objSeries Is Nothing) Then
      objSeries.Visible = (chkMidnight.value = vbChecked)
      SetTrendLineVisibility SERIES_MIDNIGHT_DEPTH, (chkMidnight.value = vbChecked)
      If (chkMidnight.value = 1) Then
        SetTrendLineLabelVisibility SERIES_6AM_DEPTH, (chkShowLabels.value = vbChecked)
      End If
      chart.Refresh
    End If
  End If
End Sub

Private Sub chkShowLabels_Click()
  If (designMode = False) Then
    If chkShowLessons.value = vbChecked Then
        SetTextVisibility SERIES_LESSONS_LEARNT, (chkShowLabels.value = vbChecked)
    End If
    
    If chkDGR.value = vbChecked Then
        SetTrendLineLabelVisibility SERIES_6AM_DEPTH, (chkShowLabels.value = vbChecked)
    End If
    If chkMidnight.value = vbChecked Then
        SetTrendLineLabelVisibility SERIES_MIDNIGHT_DEPTH, (chkShowLabels.value = vbChecked)
    End If
    chart.Refresh
  End If
End Sub

Private Sub chkShowLessons_Click()
  If (designMode = False) Then
    Dim objSeries As CSeries
    Set objSeries = chart.Series(SERIES_LESSONS_LEARNT)
    If Not (objSeries Is Nothing) Then
      objSeries.Visible = (chkShowLessons.value = vbChecked)
      '//SetTrendLineVisibility SERIES_LESSONS_LEARNT, (chkShowLessons.Value = vbChecked)
      If (chkShowLabels) Then
        SetTextVisibility SERIES_LESSONS_LEARNT, (chkShowLessons.value = vbChecked)
      Else
        SetTextVisibility SERIES_LESSONS_LEARNT, False
      End If
      chart.Refresh
    End If
  End If
End Sub

Private Sub Form_Load()
    tlbMenu.ImageList = imgTool
    tlbMenu.Buttons("Load").Image = "imgOpen"
    tlbMenu.Buttons("Save").Image = "imgSave"
    tlbMenu.Buttons("SaveAs").Image = "imgCopy"
    tlbMenu.Buttons("Delete").Image = "imgDelete"
    tlbMenu.Buttons("Properties").Image = "imgProperties"
    RefreshChart
End Sub
Private Sub RefreshChart()
    ClearChart
    
    'assume always load "default" first!
    'm_CurViewID = ""
    
    chart.YAxis.Reverse = True
    chart.AllowConfiguration = True
    chart.GraphLegend.Visible = True
    chart.ShowInterceptDepth = False
    chart.ShowInterceptPoint = False
    
    '//frmWellSketch.DrawSketch frmTimeDepthChart.picWellSketch
    PlotChart
    chart.Refresh
End Sub
Public Sub CopyChartToClipboard()
    RefreshChart
    Clipboard.Clear
    Clipboard.SetData chart.GraphPicture
End Sub
Public Sub AddTimeDepthChartToPropertyBag()
    RefreshChart
    Clipboard.Clear
    Clipboard.SetData chart.GraphPicture
    objBag.WriteProperty "TimeDepthImage", Clipboard.GetData
End Sub


Public Sub SaveGraphToFile(FileName As String)
    RefreshChart
    
    SavePicture chart.GraphPicture, FileName
End Sub



Private Sub Form_Resize()
    
    On Error GoTo ErrorHandler
    
    If WindowState = vbMinimized Then
        Exit Sub
    End If
    
    chart.Width = ScaleWidth - 200
    chart.Height = ScaleHeight - 1200
    
    Exit Sub
    
ErrorHandler:
    
End Sub

Private Sub PlotChart(Optional LoadFromView As Boolean = False)
    
    'Create unit converter
    Set objUnit = New PDSIUOM.UOM
    objUnit.connectionString = cnRweb.connectionString
    objUnit.Load
    
    'Get depth against time from morning report table
    Dim strSQL As String, adrDepth As ADODB.Recordset, adrLessons As ADODB.Recordset
    Set adrDepth = GetTimeVsDepthData()
    Set adrLessons = GetLessonsLearnt()
    
    'Do nothing if there is no data
    If adrDepth.BOF And adrDepth.EOF Then
        Exit Sub
    End If
    
    'Set Chart label
    If (LoadFromView) Then
      chart.ChartLabel.Caption = m_Description
    Else
      chart.ChartLabel.Caption = "Time vs Depth (" + Current.Well.Name + " - " + Current.Well.Type + ")"
      m_Description = ""
    End If
    
    chart.ChartLabel.Visible = True
    chart.ChartLabel.Font.Bold = True
    
    'Create series
    Dim obj6AMSeries As CSeries, objMidnightSeries As CSeries

    
    If (LoadFromView) Then
      Set obj6AMSeries = chart.Series(SERIES_6AM_DEPTH)
      Set objMidnightSeries = chart.Series(SERIES_MIDNIGHT_DEPTH)
    Else
      Set obj6AMSeries = CreateSeries(SERIES_6AM_DEPTH, "6 AM Depth", stBox, vbBlue)
      Set objMidnightSeries = CreateSeries(SERIES_MIDNIGHT_DEPTH, "Midnight Depth", stDiamond, vbBlack)
    End If
    
    'Get first available date
    Dim dtmFirstDate As Date
    While IsNull(adrDepth("Report_Date"))
        adrDepth.MoveNext
    Wend
    dtmFirstDate = adrDepth("Report_Date")
    
    'Plot chart
    Dim X As Double, Y As Double, MaxY As Double, MaxX As Double, dtmLastDate As Date
    Dim objText As CTextObj, strDgrSummary As String ', objTextLesson As CTextObj, strLesson As String
    Dim lastX As Double, lastY As Double, objLine As CLineObj, point1 As CSeriesPoint, point2 As CSeriesPoint
    Dim lastPoint1 As CSeriesPoint, currentPoint1 As CSeriesPoint
    Dim lastPoint2 As CSeriesPoint, currentPoint2 As CSeriesPoint
    Dim blnShowLabel As Boolean
    
    If (Not obj6AMSeries Is Nothing) Then
      Set lastPoint1 = obj6AMSeries.SeriesPoints.Add(0, 0)
    End If
    If (Not objMidnightSeries Is Nothing) Then
      Set lastPoint2 = objMidnightSeries.SeriesPoints.Add(0, 0)
    End If
    
    Do While Not adrDepth.EOF
    
        If Not IsNull(adrDepth("Report_Date")) Then
            X = CalculateDateDiff(dtmFirstDate, adrDepth("Report_Date"))
            If Not IsNull(adrDepth("Six_am_depth")) And Not obj6AMSeries Is Nothing Then
                Y = objUnit.getX("Morning_Report_Table", "Six_am_depth", adrDepth("Six_am_depth"))
                Set currentPoint1 = obj6AMSeries.SeriesPoints.Add(X, Y)
                GetMaximumValue MaxX, MaxY, X, Y
            End If
            
            If Not IsNull(adrDepth("Midnight_Depth")) And Not objMidnightSeries Is Nothing Then
                Y = objUnit.getX("Morning_Report_Table", "Midnight_Depth", adrDepth("Midnight_Depth"))
                Set currentPoint2 = objMidnightSeries.SeriesPoints.Add(X, Y)
                GetMaximumValue MaxX, MaxY, X, Y
            End If
            
            'Create DGR Summary label
            If (LoadFromView = True) Then
              strDgrSummary = ""
            ElseIf Trim$(adrDepth("H24_Summary") & "") <> "" Then
                strDgrSummary = Left$(adrDepth("H24_Summary"), LABEL_LENGTH_DISPLAYED) & "..."
                blnShowLabel = True
            Else
                strDgrSummary = ""
                blnShowLabel = False
            End If
                        
            If Not (currentPoint1 Is Nothing) And Not obj6AMSeries Is Nothing Then
                If lastPoint1 Is Nothing Then
                    Set lastPoint1 = obj6AMSeries.SeriesPoints.Add(0, 0)
                End If
                CreateTrendLine SERIES_6AM_DEPTH & CStr(X), lastPoint1, currentPoint1, blnShowLabel, strDgrSummary, LoadFromView
            End If
            
            If Not (currentPoint2 Is Nothing) And Not objMidnightSeries Is Nothing Then
                If lastPoint2 Is Nothing Then
                    Set lastPoint2 = objMidnightSeries.SeriesPoints.Add(0, 0)
                End If
               CreateTrendLine SERIES_MIDNIGHT_DEPTH & CStr(X), lastPoint2, currentPoint2, False, "", LoadFromView
            End If
            
            dtmLastDate = adrDepth("Report_Date")
            Set lastPoint1 = currentPoint1
            Set lastPoint2 = currentPoint2
        End If
        adrDepth.MoveNext
    Loop

    SetChartAxes 0, MaxX + 1, 0, MaxY, objUnit, LoadFromView
    'Set ChartLabel
    PlotLessonsLearntChart adrLessons, dtmFirstDate, objUnit, LoadFromView

    If (Not LoadFromView) Then
      'chart.XAxis.Max = chart.XAxis.Max + 1
      Dim dblRoundedMaxY As Double
      dblRoundedMaxY = (MaxY \ chart.YAxis.unit + 1) * chart.YAxis.unit
      chart.YAxis.Max = dblRoundedMaxY
      chart.GraphText.Title = "Well : " + Current.Well.Name + " " + Current.Well.Type
      chart.GraphText.SubTitle = "From : " + FormatDateTime(dtmFirstDate, vbLongDate)
      chart.GraphText.Text = "To : " + FormatDateTime(dtmLastDate, vbLongDate)
      chart.GraphText.Visible = True
      chart.GraphLegend.VAlign = vAlignBottom
      chart.GraphText.HAlign = hAlignRight
      chart.GraphText.OffsetX = 0
      chart.GraphText.OffsetY = 0
      chart.GraphLegend.OffsetX = 0
      chart.GraphLegend.OffsetY = 0
    End If
    
    'Clean up
    adrDepth.Close
    Set adrDepth = Nothing
        If (LoadFromView) Then
      chkShowLessons_Click
      chkDGR_Click
      chkMidnight_Click
      chkShowLabels_Click
    End If
    
    m_GotProperties = LoadFromView
End Sub

Private Sub PlotLessonsLearntChart(ByRef LessonsData As ADODB.Recordset, ByVal FirstDate As Date, ByRef UnitConverter As PDSIUOM.UOM, LoadFromView As Boolean)
     
  'Do nothing if there is no data
  If LessonsData.BOF And LessonsData.EOF Then
      Exit Sub
  End If
  
  'Plot series from Lessons learnt data
  Dim objLesson As CSeries, lastPoint As CSeriesPoint, currentPoint As CSeriesPoint
  
  Set objLesson = CreateSeries(SERIES_LESSONS_LEARNT, "Lessons Learnt", stCircle, vbRed, 5)

  
  Dim X As Double, Y As Double, objTrend As CTrend, objText As CTextObj, dblMaxX As Double
  
  If (Not objLesson Is Nothing) Then
    Do While Not LessonsData.EOF
      If Not IsNull(LessonsData("LLDate")) Then
          X = CalculateDateDiff(FirstDate, LessonsData("LLDate"))
          Y = UnitConverter.getX("Lessons_Learnt", "LLDepth", LessonsData("LLDepth"))
          Set currentPoint = objLesson.SeriesPoints.Add(X, Y)
  '            Set objTrend = CreateTrendLine(SERIES_LESSONS_LEARNT & CStr(X), lastPoint, currentPoint, True, Trim$(LessonsData("LLProblemTitle") & ""))
  '            objTrend.Font.Color = vbRed
  '            Set lastPoint = currentPoint
          If (LoadFromView = False) Then
            Set objText = chart.TextObjects.Add(Trim$(LessonsData("LLProblemTitle") & ""), SERIES_LESSONS_LEARNT & CStr(X))
            objText.Font.Bold = True
            objText.X = X
            objText.Y = Y
            objText.Font.Color = vbRed
          End If
          If X > dblMaxX Then
              dblMaxX = X
          End If
      End If
      LessonsData.MoveNext
   Loop
 End If
  
 If Me.chart.XAxis.Max <= dblMaxX Then
      '//Me.chart.XAxis.Max = dblMaxX + 1
  End If
  
    
End Sub

Private Function CalculateDateDiff(ByVal FirstDate As Date, ByVal ReportDate As Date) As Integer
    CalculateDateDiff = DateDiff("d", FirstDate, ReportDate) + 1
End Function

Private Function CreateTrendLine(ByRef Key As String, ByRef PointA As CSeriesPoint, ByRef PointB As CSeriesPoint, ByVal showLabel As Boolean, ByRef Label As String, LoadFromView As Boolean) As CTrend
  If (LoadFromView = False) Then
    Dim objTrendLine As CTrend
    Set objTrendLine = chart.Trends.Add(PointA, PointB, True, "", "")
    objTrendLine.Caption = Key
    objTrendLine.KeepWithData = True
    objTrendLine.Points.Add PointA.X, PointA.Y
    objTrendLine.Points.Add PointB.X, PointB.Y
    objTrendLine.LinearRegressionLine = True
    objTrendLine.showLabel = showLabel
  
    objTrendLine.TrendLabel = Label
    
    objTrendLine.Moved = False
    Set CreateTrendLine = objTrendLine
  End If
    
End Function

Private Function GetLesson(ByRef Lessons As ADODB.Recordset, ByVal LessonDate As Date) As String
    
    Lessons.Filter = "LLDate = '" & Format$(LessonDate, "yyMMdd") & "'"
    If Lessons.RecordCount > 0 Then
        GetLesson = Trim$(Lessons("LLProblemTitle") & "")
    End If
        
End Function

Private Sub GetMaximumValue(ByRef MaxX As Double, ByRef MaxY As Double, ByVal X As Double, ByVal Y As Double)
    
    'assign max x and y
    If X > MaxX Then MaxX = X
    If Y > MaxY Then MaxY = Y
            
End Sub

Private Function CreateSeries(ByRef Key As String, ByRef Label As String, ByVal Shape As ShapeTypeConstants, ByVal Color As ColorConstants, Optional ByVal ShapeSize) As CSeries

    Dim objSeries As CSeries
    Set objSeries = chart.Series.Add(Label, "", Key)
    objSeries.ShowLine = False
    objSeries.Visible = True
    objSeries.SeriesShape = Shape
    objSeries.SeriesShapeSize = IIf(IsMissing(ShapeSize), 4, CInt(ShapeSize))
    objSeries.SeriesShapeColor = Color
    Set CreateSeries = objSeries
    
End Function

Private Sub SetChartAxes(ByVal minX As Double, ByVal MaxX As Double, ByVal minY As Double, ByVal MaxY As Double, ByRef objUnit As PDSIUOM.UOM, LoadFromView As Boolean)
  If (LoadFromView = False) Then
     'Set axes
    chart.XAxis.min = minX
    chart.XAxis.Max = MaxX
    chart.XAxis.unit = 1
    chart.XAxisLabel.Font.Bold = True
    
    ' added 22nd dec 2008 to adjust XAxis
    ChartHelper.SetChartAxisScale chart.XAxis, minX, MaxX
       
    chart.YAxis.MinorAxisColor = &HFFC0C0
    chart.YAxis.MinorAxisLineStyle = vbSolid
    chart.YAxis.ShowMinorGridlines = True
    chart.YAxisLabel.Font.Bold = True
    ChartHelper.SetChartAxisScale chart.YAxis, 0, MaxY

  End If

  chart.XAxisLabel.Caption = "Day"
  chart.YAxisLabel.Caption = "Depth (" + objUnit.Label("Morning_Report_Table", "Six_am_depth") + ")"
    
End Sub

Private Function GetTimeVsDepthData() As ADODB.Recordset
    
    Dim strSQL As String
    strSQL = "select Report_Date, Six_am_depth, Midnight_Depth, H24_Summary " + _
        "from Morning_Report_Table " + _
        "Where HoleID = '" + Current.Well.HoleID + "'" + _
        "Order by Report_Date"
    Set GetTimeVsDepthData = AdoHelper.GetDisconnectedRecordset(strSQL)
    
    '' In (Select HoleID From tblSidetrack Where WellId = '" + WellID + "') " + _

End Function

Private Function GetLessonsLearnt() As ADODB.Recordset
    
    Dim strSQL As String
    'strSQL = "Select Convert(char(6), LLDate, 12) As LLDate, LLProblemTitle From Lessons_Learnt Where LLHoleID = '" + HoleID + "'"
    strSQL = "Select LLDate, LLDepth, LLProblemTitle From Lessons_Learnt Where LLHoleID = '" + Current.Well.HoleID + "'"
    Set GetLessonsLearnt = AdoHelper.GetDisconnectedRecordset(strSQL)
    
End Function

Private Sub Form_Unload(Cancel As Integer)
  m_IsFormClosing = True
End Sub

Private Sub SetupCheckBoxes()
  designMode = True
    Dim objTrendLine As CTrend, lngPrefLength As Long, objText As CTextObj
    lngPrefLength = Len(SERIES_6AM_DEPTH)
    
    chkDGR.value = IIf(chart.Series(SERIES_6AM_DEPTH).Visible, 1, 0)
    chkMidnight.value = IIf(chart.Series(SERIES_MIDNIGHT_DEPTH).Visible, 1, 0)
    chkShowLessons.value = IIf(chart.Series(SERIES_LESSONS_LEARNT).Visible, 1, 0)
    
    chkShowLabels.value = 0
    For Each objTrendLine In chart.Trends
      If Left$(objTrendLine.Caption, lngPrefLength) = SERIES_6AM_DEPTH Then
        If (objTrendLine.showLabel) Then
          chkShowLabels.value = 1
          Exit For
        End If
      End If
    Next objTrendLine
   
    If (chkShowLabels.value = 0) Then
      For Each objTrendLine In chart.Trends
        If Left$(objTrendLine.Caption, lngPrefLength) = SERIES_MIDNIGHT_DEPTH Then
          If (objTrendLine.showLabel) Then
            chkShowLabels.value = 1
            Exit For
          End If
        End If
      Next objTrendLine
    End If
    
    If (chkShowLabels.value = 0) Then
      For Each objText In chart.TextObjects
        If (objText.Visible) Then
          chkShowLabels.value = 1
          Exit For
        End If
      Next
    End If
   
    Set objText = Nothing
    Set objTrendLine = Nothing
  designMode = False
  chkDGR_Click
  chkMidnight_Click
  chkShowLessons_Click
  chkShowLabels_Click
End Sub

Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

  Select Case Button.Key
    Case "Save"
      If m_CurViewID <> "" And (gUserID <> m_UserIDCreated) Then
        m_CurViewID = ""
        m_GotProperties = False
        m_Definitive = False
        m_DateCreated = ""
        m_UserCreated = ""
        m_DateModified = ""
      End If
      SaveView
      
    Case "Load"
      LoadView
    
    Case "SaveAs"
         m_CurViewID = ""
         m_GotProperties = False
         m_Definitive = False
         m_DateCreated = ""
         m_UserCreated = ""
         m_DateModified = ""
         SaveView
         
    Case "Delete"
      Dim ofrmSelect As frmWLPressureViewSelect
      Set ofrmSelect = New frmWLPressureViewSelect
      ofrmSelect.RunID = Current.Well.HoleID
      ofrmSelect.IsWirelinePressure = False
      ofrmSelect.DeleteMode = True
      ofrmSelect.Title = "Time Vs. Depth Chart Delete"
      ofrmSelect.CurrentView = m_CurViewID
      ofrmSelect.Show vbModal, Me
         
      
      If ofrmSelect.CurrentViewDeleted Then
        m_CurViewID = ""
        ClearChart
        chart.Refresh
        PlotChart
        chkDGR.value = 1
        chkMidnight.value = 1
        chkShowLabels.value = 1
        chkShowLessons.value = 1
   
        chkDGR_Click
        chkMidnight_Click
        chkShowLabels_Click
        chkShowLessons_Click
      End If
      ReleaseObject ofrmSelect
      
    Case "Properties"
      ViewProperties
  End Select
  
exit_sub:
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
   
  
End Sub

Private Sub ViewProperties()
  Dim objChartHelper As New CChartHelper
  objChartHelper.IsWirelinePressure = False
  objChartHelper.AllowDefinitiveDefinition = False
  objChartHelper.CustomCaption = "Time vs. Depth Properties"
  m_Description = chart.ChartLabel.Caption
  objChartHelper.ViewProperties Me, m_Description, False, m_DateCreated, m_UserCreated, m_DateModified, m_GotProperties, False
  chart.ChartLabel.Caption = m_Description
  chart.Refresh
  
  Set objChartHelper = Nothing
End Sub

Private Sub SaveView(Optional bPreProcess As Boolean = False)
  Dim objChartHelper As New CChartHelper
  objChartHelper.IsWirelinePressure = False
  objChartHelper.AllowDefinitiveDefinition = False
  objChartHelper.CustomCaption = "Time vs. Depth Properties"
  
  If (m_Description = "") Then
    m_Description = chart.ChartLabel.Caption
  End If
  
  Dim arrX() As String
  ReDim arrX(0) 'must dim and redim to make sure the array is scalable
  objChartHelper.SaveView Me, Current.Well.HoleID, m_CurViewID, Me.Name, m_DataHasChanged, m_UserIDCreated, m_GotProperties, m_Description, _
    m_Definitive, m_GroupSeries, sStatusFilter, chart, objUnit, m_DateCreated, m_UserCreated, m_DateModified, m_IsFormClosing, _
    False, Nothing, "", True, False, "", "", arrX, False, bPreProcess
  
  SetupCheckBoxes
  PlotChart (True)

  Set objChartHelper = Nothing

End Sub

Private Sub ClearChart()
   chart.UnselectAll
   
   Do While chart.Trends.Count > 0
      chart.Trends.Remove 1
   Loop

   Do While chart.Series.Count > 0
      chart.Series.Remove 1
   Loop

   Do While chart.TextObjects.Count > 0
      chart.TextObjects.Remove 1
   Loop

   Do While chart.Lines.Count > 0
      chart.Lines.Remove 1
   Loop

   Do While chart.LineObjects.Count > 0
      chart.LineObjects.Remove 1
   Loop

End Sub

Private Sub LoadView()
  
  Dim objChartHelper As New CChartHelper
  objChartHelper.IsWirelinePressure = False
  objChartHelper.CustomCaption = "Load Time vs. Depth chart"
   Dim arrX() As String
  ReDim arrX(0) 'must dim and redim to make sure the array is scalable
  
  Dim Loading As Boolean
  
  objChartHelper.LoadView Current.Well.HoleID, chart, m_CurViewID, m_GroupSeries, m_GotProperties, m_Description, m_Definitive, _
    m_DateCreated, m_UserCreated, Nothing, m_DateModified, False, objUnit, Me, sStatusFilter, m_UserIDCreated, "", _
    True, False, "", "", arrX, Loading
 
  If (Loading) Then
    SetupCheckBoxes
    PlotChart True
    chart.ChartLabel.Caption = m_Description
  End If
 
  Set objChartHelper = Nothing
End Sub

