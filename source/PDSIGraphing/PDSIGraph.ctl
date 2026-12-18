VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.UserControl PDSIGraph 
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4650
   LockControls    =   -1  'True
   ScaleHeight     =   3600
   ScaleWidth      =   4650
   ToolboxBitmap   =   "PDSIGraph.ctx":0000
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   3210
      Top             =   2880
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox picPrint 
      Enabled         =   0   'False
      Height          =   435
      Left            =   750
      ScaleHeight     =   375
      ScaleWidth      =   1245
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2700
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.PictureBox picGraph 
      AutoRedraw      =   -1  'True
      Height          =   2085
      Left            =   630
      ScaleHeight     =   2025
      ScaleWidth      =   2145
      TabIndex        =   0
      Top             =   240
      Width           =   2205
      Begin VB.Label lblTrend 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trend"
         Height          =   195
         Index           =   0
         Left            =   300
         TabIndex        =   1
         Top             =   300
         Visible         =   0   'False
         Width           =   420
      End
   End
   Begin VB.Menu mnuMenu 
      Caption         =   "Menu"
      Visible         =   0   'False
      Begin VB.Menu mnuMenuAddPointToLine 
         Caption         =   "Add Point to Line"
      End
      Begin VB.Menu mnuMenuRemovePointFromLine 
         Caption         =   "Remove Point From Line"
      End
      Begin VB.Menu mnuMenuLineProperties 
         Caption         =   "Line Properties..."
      End
      Begin VB.Menu mnuMenuLineLock 
         Caption         =   "Lock"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuMenuLineDelete 
         Caption         =   "Delete Line"
      End
      Begin VB.Menu mnuMenuSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMenuTextProperties 
         Caption         =   "Text Properties..."
      End
      Begin VB.Menu mnuMenuTextDelete 
         Caption         =   "Delete Text"
      End
      Begin VB.Menu mnuMenuSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMenuActualSeriesProperties 
         Caption         =   "Series Properties..."
      End
      Begin VB.Menu mnuMenuChartProperties 
         Caption         =   "Chart Properties..."
      End
      Begin VB.Menu mnuMenuSeriesPropertiesX 
         Caption         =   "XSeries Properties..."
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuMenuSep3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMenuAddPeak 
         Caption         =   "AddPeak"
      End
      Begin VB.Menu mnuMenuSep4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMenuCopyToClipboard 
         Caption         =   "Copy to Clipboard"
      End
      Begin VB.Menu mnuMenuSaveToFile 
         Caption         =   "Save to File..."
      End
   End
   Begin VB.Menu mnuChart 
      Caption         =   "Chart"
      Visible         =   0   'False
      Begin VB.Menu mnuChartChartLabelProperties 
         Caption         =   "Chart Label Properties..."
      End
      Begin VB.Menu mnuChartLegendProperties 
         Caption         =   "Legend Properties..."
      End
      Begin VB.Menu mnuChartActualSeriesProperties 
         Caption         =   "Series Properties..."
      End
      Begin VB.Menu mnuChartProperties 
         Caption         =   "Chart Properties..."
      End
      Begin VB.Menu mnuChartSeriesPropertiesX 
         Caption         =   "XSeries Properties..."
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuChartSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuChartAddPeak 
         Caption         =   "Add Peak"
      End
      Begin VB.Menu mnuChartSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuChartCopyToClipboard 
         Caption         =   "Copy to Clipboard"
      End
      Begin VB.Menu mnuChartSaveToFile 
         Caption         =   "Save to File..."
      End
   End
End
Attribute VB_Name = "PDSIGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_HelpID = 2527
Attribute VB_Description = "PDSIGraphing.PDSIGraph"
Option Explicit

' ##PROJECT_INTRODUCTION Project Intro
' ##PROJECT_SUMMARY Project Summary
' ##PROJECT_REMARKS Project Remarks
' ##PROJECT_GETTINGSTARTED <P>For a <B><I>comprehensive insight</I></B> on how to programatically drive this control, _
   refer to the <B><I>Sample Application</I></B> that contains code to sample most of the functionality.


'MODIFICATION NOTES:
'Tag = AS-20140421   :  recalculate gradient value


'Public WithEvents GraphSystem As CGraphSystem
'Private GraphSystem As CGraphSystem

'========================
'                       '
'  PROPERTIES           '
'                       '
'========================

'Specific for Wireline
Private m_szWellPath As String
Private m_szSuite As String
Private m_szViewTitle As String
Private m_szAuthor As String
Private m_szCreated As String
Private m_szModified As String

Private m_CU As PDSIUOM.uom


'General
Private m_DesignTime As Boolean

'local variable(s) to hold property value(s)
Private mvarChartLabel As CGraphLabel 'local copy
Private mvarXAxisLabel As CGraphLabel 'local copy
Private mvarYAxisLabel As CGraphLabel 'local copy

Private mvarBackColor As OLE_COLOR
Private mvarChartBackColor As OLE_COLOR
Private mvarChartBorderColor As OLE_COLOR
 

'local variable(s) to hold property value(s)
Private mvarXAxis As CGraphAxis 'local copy
Private mvarYAxis As CGraphAxis 'local copy

Private mvarMultiScale As Boolean 'local copy

Private mvarZoomXAxis As CGraphAxis
Private mvarZoomYAxis As CGraphAxis

'local variable(s) to hold property value(s)
Private mvarSeries As CSeriesCol 'local copy

Private mvarTrackPoint As CSeriesPoint
Private mvarTrackSeries As CSeries

Private mvarTrends As CTrendCol 'local copy
Private mvarLines As CLineCol
Private mvarTextObjects As CTextObjCol
Private mvarLineObjects As CLineObjCol  'local copy
Private mvarDefaultTrend As CTrend
'local variable(s) to hold property value(s)
Private mvarGraphText As CText 'local copy
Private mvarGraphLegend As CLegend 'local copy

Private mvarAllowDragLines As Boolean  'local copy

Private mvarAppearance As Integer
Private mvarBorderStyle As Integer

Private mvarNoRightMargin As Boolean

Private mvarTrendLabelContents As TrendLabelConstants
Private mvarTrendLabelUnits As String
Private mvarInterceptFont As CFont
Private mvarInterceptUnits As String
Private mvarShowInterceptPoint As Boolean
Private mvarShowInterceptDepth As Boolean

'Private mvarGraphPicture As StdPicture
'Private mvarGraphHWnd As Long

Private mvarGraphTop As Double
Private mvarGraphBottom As Double
Private mvarGraphLeft As Double
Private mvarGraphRight As Double

Private mvarEnableTracking As Boolean
Private mvarEnableTrackScanning As Boolean

Private mvarAllowConfiguration As Boolean
Private mvarAllowConfigurationSeries As Boolean
Private mvarIsSyncPartner As Boolean

Private mvarAllowSync As Boolean
Private mvarAllowDynamicSelection As Boolean

Public SyncGraph As Object 'PDSIGraphing.PDSIGraph
Attribute SyncGraph.VB_VarHelpID = 2537

'Private mvarTipXLabel As String
'Private mvarTipYLabel As String
'Private mvarTipOrderXY As Boolean
'Private mvarTipXUOM As String
'Private mvarTipYUOM As String
'Private mvarTipXDecimals As Long
'Private mvarTipYDecimals As Long
'Private mvarTipXFormat As String
'Private mvarTipYFormat As String

Private TTip As CTooltip
'=======================================================================================

Dim bFirstPointInLine As Boolean

Dim lastX As Double
Dim lastY As Double
Dim bLastPointNotDrawn As Boolean

Dim bInLegend As Boolean
Dim sng_XDiff As Double, sng_YDiff As Double
Dim bPickLine As Boolean
Dim bPickMoving As Boolean
Dim bPickMovingPointA As Boolean
Dim bPickMovingPointB As Boolean
Dim bMovingGraphText As Boolean
Dim bMovingGraphLegend As Boolean

Dim oMoveObject As Object
Dim bMovingObject As Boolean

'Dim iPickSeries As Integer
Dim iPickTrend As Integer
Dim iPickLineObj As Integer
Dim sMoveStartX As Double, sMoveStartY As Double
Dim sMoveOldX As Double, sMoveOldY As Double

Dim sXFormat As String
Dim sYFormat As String

Dim sScaleXMin As Double
Dim sScaleYMin As Double
Dim sScaleXMax As Double
Dim sScaleYMax As Double

Dim sZoomX As Double
Dim sZoomY As Double

Dim bTrackingLineShown As Boolean
Dim sTrackingXCor As Double
Dim sTrackingYCor As Double
Dim lTrackPoint As Long

Dim bZooming As Boolean

Dim bZoomTool As Boolean
Dim bGradientTool As Boolean
Dim bDrawingGradient As Boolean
Dim bSelectionTool As Boolean
Dim bSeriesSelectionTool As Boolean
Dim bGroupSelectionTool As Boolean
Dim bManSelectionTool As Boolean
Dim bExtendLineTool As Boolean
Dim bTextTool As Boolean
Dim bLineTool_Hz As Boolean
Dim bDrawingLine As Boolean

Dim sGradientX1 As Double, sGradientY1 As Double
Dim sGradientX2 As Double, sGradientY2 As Double

Dim sFactorX As Double
Dim sFactorY As Double

Dim sOffsetX As Double
Dim sOffsetY As Double
Dim sMarginRight As Double
Dim sMarginBottom As Double


Dim bPlotAvailable As Boolean

Dim objGraph As Object
Dim sTwipsPerPixelX As Double, sTwipsPerPixelY As Double

Private m_bOverPoint As Boolean
Private m_bPointCanMove As Boolean
Private m_oGotPoint As CSeriesPoint
Private m_oGotPointShiftDepth As Double
Private m_oGotPointShiftPressure As Double
Private m_GotPointSeriesNo As Long

Private m_MovingPoint As Boolean
Private m_PtScreenX As Double
Private m_PtScreenY As Double

Private mvarSelectedPointsSeries As CSeries

Private m_ViewXMin As Double
Private m_ViewXMax As Double
Private m_ViewYMin As Double
Private m_ViewYMax As Double

Private m_MultiScaleXReverse As Boolean
Private m_CurrentTrend As Integer
Private m_CurrentTextObj As Integer
Private m_CurrentLineObj As Integer
Private m_EnableAddPeakMenu As Boolean

'========================
'                       '
'   EVENT  PROCEDURES   '
'                       '
'========================

'To fire this event, use RaiseEvent with the following syntax:
'RaiseEvent Redraw[(arg1, arg2, ... , argn)]
Public Event Redraw()
Attribute Redraw.VB_HelpID = 2528
' ##SUMMARY Occurs when the X or Y Axis scale has changed
Public Event ScaleChanged()
Attribute ScaleChanged.VB_HelpID = 2529
' ##SUMMARY Occurs when a Zoom has taken place
Public Event ZoomScaleChanged()
Attribute ZoomScaleChanged.VB_HelpID = 2530
' ##SUMMARY Occurs when a Zoom is in progress and is cancelled by right-click
Public Event ZoomCancelled()
Attribute ZoomCancelled.VB_HelpID = 2531
Public Event GroupSelectionCancelled()
Attribute GroupSelectionCancelled.VB_HelpID = 2532

' ##SUMMARY Occurs when the <STRONG>EnableTracking</STRONG> property is set.
Public Event Tracking(ByVal xCor As Double, ByVal yCor As Double)
Attribute Tracking.VB_HelpID = 2533
Public Event RightClick()
Attribute RightClick.VB_HelpID = 2534

' ##SUMMARY Occurs when the <STRONG>Configuration</STRONG> has changed (accessed from chart properties menu option)
Public Event ConfigurationChanged()
Attribute ConfigurationChanged.VB_HelpID = 2535

' ##SUMMARY Occurs when the <STRONG>Add Peak</STRONG> menu option is selected
Public Event AddPeak()
Attribute AddPeak.VB_HelpID = 2536

'Add YFC 20140206
'Add Event Selected Point in Chart
Public Event SelectedPointChanged(ByVal bManual As Boolean, ByVal Shift As Integer)



'========================
'                       '
'  PROPERTY PROCEDURES  '
'                       '
'========================

' ##SUMMARY The topmost position of the graph portion of the graph canvas
Public Property Get GraphTop() As Single
Attribute GraphTop.VB_HelpID = 2538
    GraphTop = mvarGraphTop
End Property
' ##SUMMARY The bottommost position of the graph portion of the graph canvas
Public Property Get GraphBottom() As Single
Attribute GraphBottom.VB_HelpID = 2539
    GraphBottom = mvarGraphBottom
End Property

' ##SUMMARY The leftmost position of the graph portion of the graph canvas
Public Property Get GraphLeft() As Single
Attribute GraphLeft.VB_HelpID = 2540
    GraphLeft = mvarGraphLeft
End Property
' ##SUMMARY The rightmost position of the graph portion of the graph canvas
Public Property Get GraphRight() As Single
Attribute GraphRight.VB_HelpID = 2541
    GraphRight = mvarGraphRight
End Property

' ##SUMMARY Gets or sets a value indicating whether the <STRONG>Add Peak</STRONG> popup menu option can be displayed
Public Property Get EnableAddPeakMenu() As Boolean
Attribute EnableAddPeakMenu.VB_HelpID = 2542
   EnableAddPeakMenu = m_EnableAddPeakMenu
End Property
Public Property Let EnableAddPeakMenu(ByVal vData As Boolean)
   m_EnableAddPeakMenu = vData
End Property

' ##SUMMARY Gets or sets a value indicating whether tracking events should be generated
Public Property Get EnableTracking() As Boolean
Attribute EnableTracking.VB_HelpID = 2543
   EnableTracking = mvarEnableTracking
End Property
Public Property Let EnableTracking(ByVal vData As Boolean)
   mvarEnableTracking = vData
End Property

' ##SUMMARY Gets or sets a value indicating whether user can configure properties of the graph
Public Property Get AllowConfiguration() As Boolean
Attribute AllowConfiguration.VB_HelpID = 2544
   AllowConfiguration = mvarAllowConfiguration
End Property
Public Property Let AllowConfiguration(ByVal vData As Boolean)
   mvarAllowConfiguration = vData
End Property

' ##SUMMARY Gets or sets a value indicating whether user can configure series properties of the graph
Public Property Let AllowConfigurationSeries(ByVal vData As Boolean)
Attribute AllowConfigurationSeries.VB_HelpID = 2545
   mvarAllowConfigurationSeries = vData
End Property
Public Property Get AllowConfigurationSeries() As Boolean
   AllowConfigurationSeries = mvarAllowConfigurationSeries
End Property


' ##SUMMARY Obsolete
Public Property Get IsSyncPartner() As Boolean
Attribute IsSyncPartner.VB_HelpID = 2546
   IsSyncPartner = mvarIsSyncPartner
End Property
Public Property Let IsSyncPartner(ByVal vData As Boolean)
   mvarIsSyncPartner = vData
End Property

'Public Property Let TipXLabel(ByVal vData As String)
'   mvarTipXLabel = vData
'End Property
'Public Property Get TipXLabel() As String
'   TipXLabel = mvarTipXLabel
'End Property
'
'Public Property Let TipYLabel(ByVal vData As String)
'   mvarTipYLabel = vData
'End Property
'Public Property Get TipYLabel() As String
'   TipYLabel = mvarTipYLabel
'End Property

' ##SUMMARY Gets or sets a value indicating whether user can select individual series points
Public Property Get AllowDynamicSelection() As Boolean
Attribute AllowDynamicSelection.VB_HelpID = 2547
   AllowDynamicSelection = mvarAllowDynamicSelection
End Property
Public Property Let AllowDynamicSelection(ByVal vData As Boolean)
   mvarAllowDynamicSelection = vData
End Property

'Public Property Let ConfigChanged(ByVal vData As Boolean)
''MsgBox "In ConfigChanged"
'   Call RaiseConfigChangeEvent
'End Property

Public Sub RaiseConfigChangeEvent()
Attribute RaiseConfigChangeEvent.VB_HelpID = 2548
   RaiseEvent ConfigurationChanged
End Sub

' ##SUMMARY Gets or sets a value indicating whether track scanning is used
' ##REMARKS Track scanning is only available to the first series in the series collection. _
   The idea is a point will be selected when moving the mouse close to it in the vertical plane. _
   For this to work properly the points should be ordered vertically in the series.
Public Property Get EnableTrackScanning() As Boolean
Attribute EnableTrackScanning.VB_HelpID = 2549
   EnableTrackScanning = mvarEnableTrackScanning
End Property
Public Property Let EnableTrackScanning(ByVal vData As Boolean)
   mvarEnableTrackScanning = vData
End Property

' ##SUMMARY Returns an Image representing the displayed graph
Public Property Get GraphPicture() As StdPicture
Attribute GraphPicture.VB_HelpID = 2550
   picGraph.Picture = picGraph.Image
   Set GraphPicture = picGraph.Picture 'mvarGraphPicture
End Property

' ##SUMMARY Clears the internal Picture snapshot of the graph
Public Sub ClearGraphPicture()
Attribute ClearGraphPicture.VB_HelpID = 2551
   picGraph.Picture = LoadPicture("")
End Sub

' ##SUMMARY Returns the hWnd property value of the underlying Picture control that renders the graph
Public Property Get GraphGraphHWnd() As Long
Attribute GraphGraphHWnd.VB_HelpID = 2552
   'mvarGraphHWnd = picGraph.hWnd
   GraphGraphHWnd = picGraph.hwnd 'mvarGraphHWnd
End Property


Public Property Get GraphText() As CText
    Set GraphText = mvarGraphText
End Property
Public Property Set GraphText(ByVal vData As CText)
Attribute GraphText.VB_HelpID = 2553
    Set mvarGraphText = vData
End Property


Public Property Get InterceptFont() As CFont
Attribute InterceptFont.VB_HelpID = 2554
    Set InterceptFont = mvarInterceptFont
End Property
Public Property Set InterceptFont(ByVal vData As CFont)
    Set mvarInterceptFont = vData
End Property


Public Property Let NoRightMargin(ByVal vData As Boolean)
Attribute NoRightMargin.VB_HelpID = 2555
   mvarNoRightMargin = vData
   'PropertyChanged "NoRightMargin"
End Property
Public Property Get NoRightMargin() As Boolean
    NoRightMargin = mvarNoRightMargin
End Property


Public Property Let Appearance(ByVal vData As Integer)
Attribute Appearance.VB_HelpID = 2556
   If vData = 1 Then
      mvarAppearance = vData
   Else
      mvarAppearance = 0
   End If
   picGraph.Appearance = mvarAppearance
   'PropertyChanged "Appearance"
End Property
Public Property Get Appearance() As Integer
    Appearance = mvarAppearance
End Property


Public Property Let BorderStyle(ByVal vData As Integer)
Attribute BorderStyle.VB_HelpID = 2557
   mvarBorderStyle = vData
   picGraph.BorderStyle = mvarBorderStyle
   'PropertyChanged "BorderStyle"
End Property
Public Property Get BorderStyle() As Integer
   BorderStyle = mvarBorderStyle
End Property


Public Property Let AllowDragLines(ByVal vData As Boolean)
Attribute AllowDragLines.VB_HelpID = 2558
    mvarAllowDragLines = vData
End Property
Public Property Get AllowDragLines() As Boolean
    AllowDragLines = mvarAllowDragLines
End Property


Public Property Set GraphLegend(ByVal vData As CLegend)
Attribute GraphLegend.VB_HelpID = 2559
    Set mvarGraphLegend = vData
End Property
Public Property Get GraphLegend() As CLegend
    Set GraphLegend = mvarGraphLegend
End Property


Public Property Set Trends(ByVal vData As CTrendCol)
Attribute Trends.VB_HelpID = 2560
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Trends = Form1
    Set mvarTrends = vData
End Property
Public Property Get Trends() As CTrendCol
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Trends
    Set Trends = mvarTrends
End Property


Public Property Set TextObjects(ByVal vData As CTextObjCol)
Attribute TextObjects.VB_HelpID = 2561
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Trends = Form1
    Set mvarTextObjects = vData
End Property
Public Property Get TextObjects() As CTextObjCol
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Trends
    Set TextObjects = mvarTextObjects
End Property


Public Property Set Lines(ByVal vData As CLineCol)
Attribute Lines.VB_HelpID = 2562
    Set mvarLines = vData
End Property
Public Property Get Lines() As CLineCol
    Set Lines = mvarLines
End Property


Public Property Set LineObjects(ByVal vData As CLineObjCol)
Attribute LineObjects.VB_HelpID = 2563
    Set mvarLineObjects = vData
End Property
Public Property Get LineObjects() As CLineObjCol
    Set LineObjects = mvarLineObjects
End Property


Public Property Set DefaultTrend(ByVal vData As CTrend)
Attribute DefaultTrend.VB_HelpID = 2564
    Set mvarDefaultTrend = vData
End Property
Public Property Get DefaultTrend() As CTrend
    Set DefaultTrend = mvarDefaultTrend
End Property


Public Property Set TrackSeries(ByVal vData As CSeries)
Attribute TrackSeries.VB_HelpID = 2565
    Set mvarTrackSeries = vData
End Property
Public Property Get TrackSeries() As CSeries
    Set TrackSeries = mvarTrackSeries
End Property


Public Property Set TrackPoint(ByVal vData As CSeriesPoint)
Attribute TrackPoint.VB_HelpID = 2566
    Set mvarTrackPoint = vData
End Property
Public Property Get TrackPoint() As CSeriesPoint
    Set TrackPoint = mvarTrackPoint
End Property


Public Property Set Series(ByVal vData As CSeriesCol)
Attribute Series.VB_HelpID = 2567
    Set mvarSeries = vData
End Property
Public Property Get Series() As CSeriesCol
    Set Series = mvarSeries
End Property

Public Property Set SelectedPointsSeries(ByVal vData As CSeries)
Attribute SelectedPointsSeries.VB_HelpID = 2568
    Set mvarSelectedPointsSeries = vData
End Property
Public Property Get SelectedPointsSeries() As CSeries
    Set SelectedPointsSeries = mvarSelectedPointsSeries
End Property

Public Property Set YAxis(ByVal vData As CGraphAxis)
Attribute YAxis.VB_HelpID = 2569
    Set mvarYAxis = vData
End Property
Public Property Get YAxis() As CGraphAxis
    Set YAxis = mvarYAxis
End Property


Public Property Set XAxis(ByVal vData As CGraphAxis)
Attribute XAxis.VB_HelpID = 2570
    Set mvarXAxis = vData
End Property
Public Property Get XAxis() As CGraphAxis
    Set XAxis = mvarXAxis
End Property


Public Property Set ZoomYAxis(ByVal vData As CGraphAxis)
Attribute ZoomYAxis.VB_HelpID = 2571
    Set mvarZoomYAxis = vData
End Property
Public Property Get ZoomYAxis() As CGraphAxis
    Set ZoomYAxis = mvarZoomYAxis
End Property


Public Property Set ZoomXAxis(ByVal vData As CGraphAxis)
Attribute ZoomXAxis.VB_HelpID = 2572
    Set mvarZoomXAxis = vData
End Property
Public Property Get ZoomXAxis() As CGraphAxis
    Set ZoomXAxis = mvarZoomXAxis
End Property


Public Property Set YAxisLabel(ByVal vData As CGraphLabel)
Attribute YAxisLabel.VB_HelpID = 2573
    Set mvarYAxisLabel = vData
End Property
Public Property Get YAxisLabel() As CGraphLabel
    Set YAxisLabel = mvarYAxisLabel
End Property


Public Property Set XAxisLabel(ByVal vData As CGraphLabel)
Attribute XAxisLabel.VB_HelpID = 2574
    Set mvarXAxisLabel = vData
End Property
Public Property Get XAxisLabel() As CGraphLabel
    Set XAxisLabel = mvarXAxisLabel
End Property


Public Property Set ChartLabel(ByVal vData As CGraphLabel)
Attribute ChartLabel.VB_HelpID = 2575
    Set mvarChartLabel = vData
End Property
Public Property Get ChartLabel() As CGraphLabel
    Set ChartLabel = mvarChartLabel
End Property


Public Property Let BackColor(ByVal vData As OLE_COLOR)
Attribute BackColor.VB_HelpID = 2576
    mvarBackColor = vData
End Property
Public Property Get BackColor() As OLE_COLOR
    BackColor = mvarBackColor
End Property


Public Property Let ChartBackColor(ByVal vData As OLE_COLOR)
Attribute ChartBackColor.VB_HelpID = 2577
    mvarChartBackColor = vData
End Property
Public Property Get ChartBackColor() As OLE_COLOR
    ChartBackColor = mvarChartBackColor
End Property


Public Property Let ChartBorderColor(ByVal vData As OLE_COLOR)
Attribute ChartBorderColor.VB_HelpID = 2578
    mvarChartBorderColor = vData
End Property
Public Property Get ChartBorderColor() As OLE_COLOR
    ChartBorderColor = mvarChartBorderColor
End Property


Public Property Let TrendLabelContents(ByVal vData As TrendLabelConstants)
Attribute TrendLabelContents.VB_HelpID = 2579
   mvarTrendLabelContents = vData
End Property
Public Property Get TrendLabelContents() As TrendLabelConstants
   TrendLabelContents = mvarTrendLabelContents
End Property


Public Property Let TrendLabelUnits(ByVal vData As String)
Attribute TrendLabelUnits.VB_HelpID = 2580
   mvarTrendLabelUnits = vData
End Property
Public Property Get TrendLabelUnits() As String
   TrendLabelUnits = mvarTrendLabelUnits
End Property


Public Property Let InterceptUnits(ByVal vData As String)
Attribute InterceptUnits.VB_HelpID = 2581
   mvarInterceptUnits = vData
End Property
Public Property Get InterceptUnits() As String
   InterceptUnits = mvarInterceptUnits
End Property


Public Property Let MultiScale(ByVal vData As Boolean)
Attribute MultiScale.VB_HelpID = 2582
    mvarMultiScale = vData
End Property
Public Property Get MultiScale() As Boolean
    MultiScale = mvarMultiScale
End Property

Public Property Let AllowSync(ByVal vData As Boolean)
Attribute AllowSync.VB_HelpID = 2583
    mvarAllowSync = vData
End Property
Public Property Get AllowSync() As Boolean
    AllowSync = mvarAllowSync
End Property


Public Property Let ShowInterceptPoint(ByVal vData As Boolean)
Attribute ShowInterceptPoint.VB_HelpID = 2584
    mvarShowInterceptPoint = vData
End Property
Public Property Get ShowInterceptPoint() As Boolean
    ShowInterceptPoint = mvarShowInterceptPoint
End Property

Public Property Let ShowInterceptDepth(ByVal vData As Boolean)
Attribute ShowInterceptDepth.VB_HelpID = 2585
    mvarShowInterceptDepth = vData
End Property
Public Property Get ShowInterceptDepth() As Boolean
    ShowInterceptDepth = mvarShowInterceptDepth
End Property

'Public Property Set SyncGraph(ByVal vData As PDSIGraphing.PDSIGraph)
'    Set mvarSyncGraph = vData
'End Property
'Public Property Get SyncGraph() As PDSIGraphing.PDSIGraph
'   If mvarSyncGraph Is Nothing Then
'      Set mvarSyncGraph = CreateObject("PDSIGraphing.PDSIGraph")
'   End If
'    Set SyncGraph = mvarSyncGraph
'End Property

Public Function MeReference() As Object 'PDSIGraphing.PDSIGraph
Attribute MeReference.VB_HelpID = 2586
   Set MeReference = Me
End Function


Public Property Let Text_WellPath(ByVal vData As String)
Attribute Text_WellPath.VB_HelpID = 2587
    m_szWellPath = vData
End Property
Public Property Get Text_WellPath() As String
    Text_WellPath = m_szWellPath
End Property

Public Property Let Text_Suite(ByVal vData As String)
Attribute Text_Suite.VB_HelpID = 2588
    m_szSuite = vData
End Property
Public Property Get Text_Suite() As String
    Text_Suite = m_szSuite
End Property

Public Property Let Text_ViewTitle(ByVal vData As String)
Attribute Text_ViewTitle.VB_HelpID = 2589
    m_szViewTitle = vData
End Property
Public Property Get Text_ViewTitle() As String
    Text_ViewTitle = m_szViewTitle
End Property

Public Property Let Text_Author(ByVal vData As String)
Attribute Text_Author.VB_HelpID = 2590
    m_szAuthor = vData
End Property
Public Property Get Text_Author() As String
    Text_Author = m_szAuthor
End Property

Public Property Let Text_Created(ByVal vData As String)
Attribute Text_Created.VB_HelpID = 2591
    m_szCreated = vData
End Property
Public Property Get Text_Created() As String
    Text_Created = m_szCreated
End Property

Public Property Let Text_Modified(ByVal vData As String)
Attribute Text_Modified.VB_HelpID = 2592
    m_szModified = vData
End Property
Public Property Get Text_Modified() As String
    Text_Modified = m_szModified
End Property


'===================================================================
' Tools
'===================================================================

Public Sub SelectZoomTool()
Attribute SelectZoomTool.VB_HelpID = 2593
   ClearTools
   
   bZoomTool = True
   picGraph.MousePointer = vbCrosshair
End Sub

Public Sub SelectLineTool_Horizontal()
Attribute SelectLineTool_Horizontal.VB_HelpID = 2594
   ClearTools
   
   bLineTool_Hz = True
   picGraph.MousePointer = vbCrosshair
End Sub

Public Sub SelectGradientTool()
Attribute SelectGradientTool.VB_HelpID = 2595
   ClearTools
   
   bGradientTool = True
   picGraph.MousePointer = vbCrosshair
End Sub

Public Sub SelectTextTool()
Attribute SelectTextTool.VB_HelpID = 2596
   ClearTools
   
   bTextTool = True
   picGraph.MousePointer = vbUpArrow
End Sub

Public Sub SelectSelectionTool()
Attribute SelectSelectionTool.VB_HelpID = 2597
   ClearTools
   
   mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
   mvarSelectedPointsSeries.SeriesShape = stBox
   mvarSelectedPointsSeries.SeriesShapeSize = 2
   
   bSelectionTool = True
   picGraph.MousePointer = vbUpArrow
End Sub

Public Sub SelectGroupSelectionTool()
Attribute SelectGroupSelectionTool.VB_HelpID = 2598
   ClearTools
   
   mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
   mvarSelectedPointsSeries.SeriesShape = stBox
   mvarSelectedPointsSeries.SeriesShapeSize = 2
   
   bGroupSelectionTool = True
   picGraph.MousePointer = vbCrosshair
End Sub


Public Sub SelectSeriesSelectionTool()
Attribute SelectSeriesSelectionTool.VB_HelpID = 2599
   ClearTools
   
   mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
   mvarSelectedPointsSeries.SeriesShape = stBox
   mvarSelectedPointsSeries.SeriesShapeSize = 2
   
   bSeriesSelectionTool = True
   picGraph.MousePointer = vbUpArrow
End Sub

Public Sub SelectExtendLineTool()
Attribute SelectExtendLineTool.VB_HelpID = 2600
   ClearTools
   
   bExtendLineTool = True
   picGraph.MousePointer = vbUpArrow
End Sub


Public Sub Refresh()
Attribute Refresh.VB_HelpID = 2601
   ReDrawIt picGraph
End Sub


Public Sub ShowOptions()
Attribute ShowOptions.VB_HelpID = 2602
Dim ofrmOptions As frmOptions

   On Error GoTo err_handler

   Set ofrmOptions = New frmOptions
   Set ofrmOptions.oCtrl = Me

   Load ofrmOptions
'   ofrmOptions.Show vbModal

   ofrmOptions.ShowOptions
   
   'RaiseEvent ConfigurationChanged

exit_sub:
   Set ofrmOptions = Nothing
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Public Sub ShowSeriesOptions()
Attribute ShowSeriesOptions.VB_HelpID = 2603
'Dim ofrmOptions As frmSeriesOptions
'
'   On Error GoTo err_handler
'
'   Set ofrmOptions = New frmSeriesOptions
'   Set ofrmOptions.oCtrl = Me
'
'   Load ofrmOptions
'   ofrmOptions.Show vbModal
'
'
'exit_sub:
'   Set ofrmOptions = Nothing
'   Exit Sub
'
'err_handler:
'   Resume exit_sub
End Sub

Public Sub UnselectAll()
Attribute UnselectAll.VB_HelpID = 2604
   Set mvarSelectedPointsSeries = New CSeries 'Nothing
   
   mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
   mvarSelectedPointsSeries.SeriesShape = stBox
   mvarSelectedPointsSeries.SeriesShapeSize = 2

End Sub


Public Sub InitGraph()
Attribute InitGraph.VB_HelpID = 2605
On Error Resume Next
   Set mvarChartLabel = New CGraphLabel
   Set mvarXAxisLabel = New CGraphLabel
   Set mvarYAxisLabel = New CGraphLabel
   
   Set mvarXAxis = New CGraphAxis
   Set mvarYAxis = New CGraphAxis
   
   Set mvarZoomXAxis = New CGraphAxis
   Set mvarZoomYAxis = New CGraphAxis
   
   Set mvarTrends = New CTrendCol
   Set mvarSeries = New CSeriesCol
   Set mvarLines = New CLineCol
   Set mvarTextObjects = New CTextObjCol
   Set mvarLineObjects = New CLineObjCol
   
   Set mvarTrackSeries = Nothing
   Set mvarTrackPoint = Nothing
   
   Set mvarDefaultTrend = New CTrend
   
   Set mvarGraphText = New CText
   Set mvarGraphLegend = New CLegend
   
   mvarBackColor = vbButtonFace
   mvarChartBackColor = vbWhite
   mvarChartBorderColor = vbBlack
   
   mvarAllowDragLines = False
   mvarNoRightMargin = False
   
   Set mvarInterceptFont = New CFont
   
   mvarEnableTrackScanning = False
   Set mvarSelectedPointsSeries = New CSeries 'Nothing
   mvarTrendLabelContents = tlUser

   mvarMultiScale = False
   
   mvarShowInterceptDepth = True
   mvarShowInterceptPoint = True
   
   m_EnableAddPeakMenu = False
   
   InitTools
End Sub


Private Sub Class_Initialize()
   InitGraph
End Sub


Private Sub Class_Terminate()
On Error Resume Next
   If Not (mvarChartLabel Is Nothing) Then
      Set mvarChartLabel = Nothing
   End If
   If Not (mvarXAxisLabel Is Nothing) Then
      Set mvarXAxisLabel = Nothing
   End If
   If Not (mvarYAxisLabel Is Nothing) Then
      Set mvarYAxisLabel = Nothing
   End If
   If Not (mvarXAxis Is Nothing) Then
      Set mvarXAxis = Nothing
   End If
   If Not (mvarYAxis Is Nothing) Then
      Set mvarYAxis = Nothing
   End If
   If Not (mvarDefaultTrend Is Nothing) Then
      Set mvarDefaultTrend = Nothing
   End If
   If Not (mvarGraphText Is Nothing) Then
      Set mvarGraphText = Nothing
   End If

   If Not (mvarGraphLegend Is Nothing) Then
      Set mvarGraphLegend = Nothing
   End If

   
   If Not (mvarSelectedPointsSeries Is Nothing) Then
      Set mvarSelectedPointsSeries = Nothing
   End If
   
   If Not (mvarTrackSeries Is Nothing) Then
      Set mvarTrackSeries = Nothing
   End If
   
   If Not (mvarLines Is Nothing) Then
      'Do While mvarLines.Count > 0
      '   mvarLines.Remove 0
      'Loop
      Set mvarLines = Nothing
   End If
   
   If Not (mvarTrends Is Nothing) Then
      'Do While mvarTrends.Count > 0
      '   mvarTrends.Remove 0
      'Loop
      Set mvarTrends = Nothing
   End If
   If Not (mvarSeries Is Nothing) Then
      'Do While mvarSeries.Count > 0
      '   mvarSeries.Remove 0
      'Loop
      Set mvarSeries = Nothing
   End If
End Sub




Private Sub mnuChartActualSeriesProperties_Click()
Dim ofrmOptions As frmOptions
Dim sKey As String

   On Error GoTo err_handler

   Set ofrmOptions = New frmOptions
   Set ofrmOptions.oCtrl = Me

   Load ofrmOptions
'   ofrmOptions.Show vbModal

   On Error GoTo FinishCheck
   If Not IsEmpty(mvarSeries(m_GotPointSeriesNo).Key) Then
      sKey = mvarSeries(m_GotPointSeriesNo).Key
   End If
   
FinishCheck:
   ofrmOptions.ShowSeriesOptions (sKey)
   
   'RaiseEvent ConfigurationChanged

exit_sub:
   Set ofrmOptions = Nothing
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Private Sub mnuChartAddPeak_Click()
   RaiseEvent AddPeak
   Refresh
End Sub

Private Sub mnuChartChartLabelProperties_Click()
Dim ofrmOptions As frmOptions

   On Error GoTo err_handler

   Set ofrmOptions = New frmOptions
   Set ofrmOptions.oCtrl = Me

   Load ofrmOptions
'   ofrmOptions.Show vbModal

   ofrmOptions.ShowChartLabelOptions
   
   'RaiseEvent ConfigurationChanged

exit_sub:
   Set ofrmOptions = Nothing
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Private Sub mnuChartCopyToClipboard_Click()
   Call mnuMenuCopyToClipboard_Click
End Sub


Private Sub mnuChartLegendProperties_Click()
Dim ofrmOptions As frmOptions

   On Error GoTo err_handler

   Set ofrmOptions = New frmOptions
   Set ofrmOptions.oCtrl = Me

   Load ofrmOptions
'   ofrmOptions.Show vbModal

   ofrmOptions.ShowLegendOptions
   
   'RaiseEvent ConfigurationChanged

exit_sub:
   Set ofrmOptions = Nothing
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Private Sub mnuChartProperties_Click()
   ShowOptions
   
   RaiseEvent ConfigurationChanged
   Refresh
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub mnuChartSaveToFile_Click()
    mnuMenuSaveToFile_Click
End Sub

'Private Sub mnuChartSeriesPropertiesX_Click()
'   ShowSeriesOptions
'
'exit_sub:
'   Exit Sub
'
'err_handler:
'   Resume exit_sub
'End Sub


Private Sub mnuMenuActualSeriesProperties_Click()
   mnuChartActualSeriesProperties_Click
End Sub

Private Sub mnuMenuAddPeak_Click()
   RaiseEvent AddPeak
   Refresh
End Sub

Private Sub mnuMenuAddPointToLine_Click()
Dim oTrend As CTrend
Dim oPointA As CSeriesPoint
Dim oPointB As CSeriesPoint
Dim xArr() As Double, yArr() As Double
Dim dblSlope As Double, dblYSection As Double, dblRSquared As Double
Dim sSlope As String
Dim sMoveOffX As Double
Dim sMoveOffY As Double
Dim sScaleXTemp As Double
Dim sScaleYTemp As Double
Dim iOldDrawMode As Integer
Dim iOldDrawStyle As Integer
Dim oSeries As CSeries

Dim iUnit As Integer
Dim sDiff As Double
Dim sMoveOffX_PointValue As Double
Dim sMoveOffY_PointValue As Double
Dim lVar As Long
Dim dblMinX As Double
Dim dblMaxX As Double
Dim dblY1 As Double
Dim dblY2 As Double
Dim dblVar As Double
Dim dblMinY As Double
Dim dblMaxY As Double

   On Error GoTo err_handler
   
   mvarSelectedPointsSeries.SeriesPoints.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
   
   If mvarSelectedPointsSeries.SeriesPoints.Count <= 1 Then
      Exit Sub
   End If
   
   ReDim xArr(mvarSelectedPointsSeries.SeriesPoints.Count - 1)
   ReDim yArr(mvarSelectedPointsSeries.SeriesPoints.Count - 1)
   
   lVar = 0
   For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
      
      dblVar = oPointA.X
      xArr(lVar) = dblVar
      yArr(lVar) = oPointA.Y
      
      If lVar = 0 Then
         dblMinX = dblVar
         dblMaxX = dblMinX
         
         dblMinY = oPointA.Y
         dblMaxY = oPointA.Y
      Else
         If dblVar < dblMinX Then
            dblMinX = dblVar
            dblMinY = oPointA.Y
         End If
         If dblVar > dblMaxX Then
            dblMaxX = dblVar
            dblMaxY = oPointA.Y
         End If
         If dblVar = dblMaxX Then
            If dblMinY > oPointA.Y Then
               dblMinY = oPointA.Y
            End If
            If dblMaxY < oPointA.Y Then
               dblMaxY = oPointA.Y
            End If
         End If
      End If
      
      lVar = lVar + 1
   Next
         
   LinRegsngArr_RSQR xArr, yArr, dblSlope, dblYSection, dblRSquared
               
   If dblSlope <> 0 Then
      'sSlope = Format((1 / sngSlope), "0.000")
      sSlope = 1 / dblSlope
   'Else
   '   sSlope = Format(0, "0.000")
   End If
         
         
   Set oPointA = New CSeriesPoint
   oPointA.X = dblMinX
   If dblSlope <> 0 Then
      oPointA.Y = dblMinX * dblSlope + dblYSection 'sGradient
   Else
      oPointA.Y = dblMinY + dblYSection  'sGradient
   End If
         
   If oPointA.Y > dblMinY Then
      oPointA.Y = dblMinY
      oPointA.X = dblMinY - dblYSection
      If dblSlope <> 0 Then
         oPointA.X = oPointA.X / dblSlope
      End If
   End If
         
   Set oPointB = New CSeriesPoint
   oPointB.X = dblMaxX
   If dblSlope <> 0 Then
      oPointB.Y = dblMaxX * dblSlope + dblYSection 'sGradient
   Else
      oPointB.Y = dblMaxY + dblYSection  'sGradient
   End If
         
'If oPointB.Y < dblMaxY Then
'   oPointB.Y = dblMaxY
'   oPointB.X = dblMaxY - dblYSection
'   If dblSlope <> 0 Then
'      oPointB.X = oPointB.X / dblSlope
'   End If
'End If
         
   'Set oTrend = mvarTrends.Add(oPointA, oPointB, True, CStr(dblSlope), "")
   Set oTrend = mvarTrends(iPickTrend)
   With oTrend
      .PointA.X = oPointA.X
      .PointA.Y = oPointA.Y
      .PointB.X = oPointB.X
      .PointB.Y = oPointB.Y
      
   '   oTrend.ShowGradient = True
      If mvarTrendLabelContents = tlGradient Then
         .Caption = Trim$(Format$(sSlope, "0.000") & " " & mvarTrendLabelUnits)
      End If
            
   '   oTrend.ShowEquation = False 'True
   '   oTrend.ShowRSquared = False 'True
      
      .Slope = dblSlope
      .YSection = dblYSection
      .Rsquared = dblRSquared
      .LinearRegressionLine = True
      
      .Gradient = CDbl(Val(sSlope))
   '   oTrend.Color = mvarDefaultTrend.Color 'vbMagenta
   '   oTrend.Size = mvarDefaultTrend.Size
   '   Set oTrend.Font = mvarDefaultTrend.Font
            
      'For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
         .Points.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
      'Next
   End With
   
   With mvarTrends("xxGradxx")
      .PointA.X = oPointA.X
      .PointA.Y = oPointA.Y
      .PointB.X = oPointB.X
      .PointB.Y = oPointB.Y
      
      .Slope = dblSlope
      .YSection = dblYSection
      .Rsquared = dblRSquared
      .Gradient = CDbl(Val(sSlope))
   End With
   'picGraph.MousePointer = vbDefault
   
   ReDrawIt picGraph

exit_sub:
   'Set SelectedPointRegression = oTrend
'   picGraph.MousePointer = vbDefault
   
'   ReDrawIt picGraph
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".mnuMenuAddPointToLine()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub

Resume Next
End Sub

Private Sub mnuMenuChartProperties_Click()
   mnuChartProperties_Click
   'Refresh
End Sub

Private Sub mnuMenuCopyToClipboard_Click()

   On Error GoTo ErrorHandler
   
   Set picPrint.Picture = LoadPicture("")
   Set picPrint.Picture = GraphPicture 'Picture1.Image 'CaptureWindowByHandle(graHorner.GraphGraphHWnd)
   ClearGraphPicture
   Refresh
   Clipboard.Clear
   Clipboard.SetData picPrint.Picture, vbCFBitmap
   Set picPrint.Picture = LoadPicture("")
   
   Exit Sub
   
ErrorHandler:
   
   MsgBox Err.Description, vbExclamation
   
End Sub


Private Sub mnuMenuLineDelete_Click()
On Error GoTo err_handler

'   If KeyCode = vbKeyDelete Then
      If bPickLine Then
'         If MsgBox("Delete this line", vbYesNo) = vbYes Then
            On Error Resume Next
            If iPickTrend <> 0 Then
               mvarTrends(iPickTrend).Visible = False '.Remove iPickTrend
               mvarTrends(iPickTrend).Deleted = True  '.Remove iPickTrend
            End If
            mvarTrends.Remove "xxGradxx"
            
            If iPickLineObj <> 0 Then
               mvarLineObjects(iPickLineObj).Visible = False   '.Remove iPickTrend
               mvarLineObjects(iPickLineObj).Deleted = True   '.Remove iPickTrend
            End If
            mvarLineObjects.Remove "xxGradxx"
            
            bPickLine = False
'            ReDrawIt picGraph
'         End If
      Else
         'mvarTrends.Remove m_CurrentTrend
         If m_CurrentTrend <> -1 Then
            mvarTrends(m_CurrentTrend).Visible = False
            mvarTrends(m_CurrentTrend).Deleted = True
         ElseIf m_CurrentLineObj <> -1 Then
            mvarLineObjects(m_CurrentLineObj).Visible = False
            mvarLineObjects(m_CurrentLineObj).Deleted = True
         End If
      End If
'   End If
'
   ReDrawIt picGraph

exit_sub:
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Private Sub mnuMenuLineLock_Click()

       On Error GoTo err_handler
       
       If m_CurrentTrend > 0 And mvarTrends(m_CurrentTrend).LinearRegressionLine = False Then
          mnuMenuLineLock.Checked = Not mnuMenuLineLock.Checked
          mvarTrends(m_CurrentTrend).KeepWithData = mnuMenuLineLock.Checked

          With mvarTrends(m_CurrentTrend)
                If mvarTrends(m_CurrentTrend).KeepWithData = True Then
                    DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, 2, vbBlack, stCircle
                    DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, 2, vbBlack, stCircle
                Else
                    DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, 2, vbRed, stCircle
                    DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, 2, vbRed, stCircle
                End If
          End With
       End If
       
    
exit_sub:
       Exit Sub
       
err_handler:
       MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".mnuMenuLineLock()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
       Resume exit_sub

End Sub

Private Sub mnuMenuLineProperties_Click()
Dim oLineProp As frmLineProperties
Dim oLineObjProp As frmLineObjProperties

   On Error GoTo err_handler
   
   If m_CurrentTrend <> -1 Then
      Set oLineProp = New frmLineProperties
      Set oLineProp.oTrendLine = mvarTrends(m_CurrentTrend)
      Set oLineProp.oCtrl = Me
      oLineProp.InitForm
      oLineProp.Show vbModal, Me
   
      If mvarTrends(m_CurrentTrend).LinearRegressionLine Then
         RaiseEvent ConfigurationChanged
      End If
      
   ElseIf m_CurrentLineObj <> -1 Then
      Set oLineObjProp = New frmLineObjProperties
      Set oLineObjProp.oLineObj = mvarLineObjects(m_CurrentLineObj)
      Set oLineObjProp.oCtrl = Me
      oLineObjProp.InitForm
      oLineObjProp.Show vbModal, Me
   End If
   
   ReDrawIt picGraph

exit_sub:
   Set oLineProp = Nothing
   Set oLineObjProp = Nothing
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub mnuMenuRemovePointFromLine_Click()
Dim oTrend As CTrend
Dim oPointA As CSeriesPoint
Dim oPointB As CSeriesPoint
Dim xArr() As Double, yArr() As Double
Dim dblSlope As Double, dblYSection As Double, dblRSquared As Double
Dim sSlope As String
Dim sMoveOffX As Double
Dim sMoveOffY As Double
Dim sScaleXTemp As Double
Dim sScaleYTemp As Double
Dim iOldDrawMode As Integer
Dim iOldDrawStyle As Integer
Dim oSeries As CSeries

Dim iUnit As Integer
Dim sDiff As Double
Dim sMoveOffX_PointValue As Double
Dim sMoveOffY_PointValue As Double
Dim lVar As Long
Dim dblMinX As Double
Dim dblMaxX As Double
Dim dblY1 As Double
Dim dblY2 As Double
Dim dblVar As Double
Dim dblMinY As Double
Dim dblMaxY As Double

   On Error GoTo err_handler
   
   If mvarSelectedPointsSeries.SeriesPoints.Count <= 2 Then
      If MsgBox("At least 2 points are needed for a regression line." & vbCr & "Removing this point will also remove the line." & vbCr & vbCr & "Do you want to remove the line?", vbQuestion + vbYesNo, "Remove Point from line") = vbNo Then
         GoTo exit_sub
      Else
         UnselectAll
         Set oTrend = mvarTrends(iPickTrend)
         oTrend.Deleted = True
         
         Call mnuMenuLineDelete_Click
                  ReDrawIt picGraph
         GoTo exit_sub
      End If
   End If
   
   'mvarSelectedPointsSeries.SeriesPoints.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
   mvarSelectedPointsSeries.SeriesPoints.Remove m_oGotPoint.Key
   
   'If mvarSelectedPointsSeries.SeriesPoints.Count <= 1 Then
   '   Exit Sub
   'End If
   
   ReDim xArr(mvarSelectedPointsSeries.SeriesPoints.Count - 1)
   ReDim yArr(mvarSelectedPointsSeries.SeriesPoints.Count - 1)
   
   lVar = 0
   For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
      
      dblVar = oPointA.X
      xArr(lVar) = dblVar
      yArr(lVar) = oPointA.Y
      
      If lVar = 0 Then
         dblMinX = dblVar
         dblMaxX = dblMinX
         
         dblMinY = oPointA.Y
         dblMaxY = oPointA.Y
      Else
         If dblVar < dblMinX Then
            dblMinX = dblVar
            dblMinY = oPointA.Y
         End If
         If dblVar > dblMaxX Then
            dblMaxX = dblVar
            dblMaxY = oPointA.Y
         End If
         If dblVar = dblMaxX Then
            If dblMinY > oPointA.Y Then
               dblMinY = oPointA.Y
            End If
            If dblMaxY < oPointA.Y Then
               dblMaxY = oPointA.Y
            End If
         End If
      End If
      
      lVar = lVar + 1
   Next
         
   LinRegsngArr_RSQR xArr, yArr, dblSlope, dblYSection, dblRSquared
               
   If dblSlope <> 0 Then
      'sSlope = Format((1 / sngSlope), "0.000")
      sSlope = 1 / dblSlope
   'Else
   '   sSlope = Format(0, "0.000")
   End If
         
         
   Set oPointA = New CSeriesPoint
   oPointA.X = dblMinX
   If dblSlope <> 0 Then
      oPointA.Y = dblMinX * dblSlope + dblYSection 'sGradient
   Else
      oPointA.Y = dblMinY + dblYSection  'sGradient
   End If
         
   If oPointA.Y > dblMinY Then
      oPointA.Y = dblMinY
      oPointA.X = dblMinY - dblYSection
      If dblSlope <> 0 Then
         oPointA.X = oPointA.X / dblSlope
      End If
   End If
         
   Set oPointB = New CSeriesPoint
   oPointB.X = dblMaxX
   If dblSlope <> 0 Then
      oPointB.Y = dblMaxX * dblSlope + dblYSection 'sGradient
   Else
      oPointB.Y = dblMaxY + dblYSection  'sGradient
   End If
         
'If oPointB.Y < dblMaxY Then
'   oPointB.Y = dblMaxY
'   oPointB.X = dblMaxY - dblYSection
'   If dblSlope <> 0 Then
'      oPointB.X = oPointB.X / dblSlope
'   End If
'End If
         
   'Set oTrend = mvarTrends.Add(oPointA, oPointB, True, CStr(dblSlope), "")
   Set oTrend = mvarTrends(iPickTrend)
   With oTrend
      .PointA.X = oPointA.X
      .PointA.Y = oPointA.Y
      .PointB.X = oPointB.X
      .PointB.Y = oPointB.Y
      
   '   oTrend.ShowGradient = True
      If mvarTrendLabelContents = tlGradient Then
         .Caption = Trim$(Format$(sSlope, "0.000") & " " & mvarTrendLabelUnits)
      End If
            
   '   oTrend.ShowEquation = False 'True
   '   oTrend.ShowRSquared = False 'True
      
      .Slope = dblSlope
      .YSection = dblYSection
      .Rsquared = dblRSquared
      .LinearRegressionLine = True
      
      .Gradient = CDbl(Val(sSlope))
   '   oTrend.Color = mvarDefaultTrend.Color 'vbMagenta
   '   oTrend.Size = mvarDefaultTrend.Size
   '   Set oTrend.Font = mvarDefaultTrend.Font
            
      'For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
         'oTrend.Points.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
         .Points(m_oGotPoint.Key).Deleted = True  '.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
      'Next
   End With
   
   With mvarTrends("xxGradxx")
      .PointA.X = oPointA.X
      .PointA.Y = oPointA.Y
      .PointB.X = oPointB.X
      .PointB.Y = oPointB.Y
   
      .Slope = dblSlope
      .YSection = dblYSection
      .Rsquared = dblRSquared
      .Gradient = CDbl(Val(sSlope))
   End With
   'picGraph.MousePointer = vbDefault

   ReDrawIt picGraph

exit_sub:
   'Set SelectedPointRegression = oTrend
'   picGraph.MousePointer = vbDefault
   
'   ReDrawIt picGraph
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".mnuMenuRemovePointFromLine()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
Resume Next
End Sub

Private Sub mnuMenuSaveToFile_Click()
    
    On Error GoTo ErrorHandler
    
    Dim strFileName As String
    With CommonDialog1
        .Filter = "Bitmap (*.bmp)|*.bmp"
        .ShowSave
        If Not .CancelError And Trim$(.FileName) <> "" Then
            SavePicture picGraph.Image, .FileName
        End If
    End With
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

'Private Sub mnuMenuSeriesPropertiesX_Click()
'
'End Sub

'Private Sub mnuMenuSeriesPropertiesX_Click()
'   Call mnuChartSeriesProperties_Click
'End Sub

Private Sub mnuMenuTextDelete_Click()
On Error GoTo err_handler

   mvarTextObjects(m_CurrentTextObj).Visible = False
   mvarTextObjects(m_CurrentTextObj).Deleted = True
   ReDrawIt picGraph

exit_sub:
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Private Sub mnuMenuTextProperties_Click()
Dim oTextProp As frmTextObjectProperties

   On Error GoTo err_handler
   
   Set oTextProp = New frmTextObjectProperties
   Set oTextProp.oTextObj = mvarTextObjects(m_CurrentTextObj)
   Set oTextProp.oCtrl = Me
   oTextProp.InitForm
   oTextProp.Show vbModal, Me
   ReDrawIt picGraph

exit_sub:
   Set oTextProp = Nothing
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub picGraph_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo err_handler
'
'   If KeyCode = vbKeyDelete Then
'      If bPickLine Then
'         If MsgBox("Delete this line", vbYesNo) = vbYes Then
'            mvarTrends(iPickTrend).Visible = False '.Remove iPickTrend
'            mvarTrends.Remove "xxGradxx"
'            bPickLine = False
'            ReDrawIt picGraph
'         End If
'      End If
'   End If
'
'exit_sub:
'   Exit Sub
'
'err_handler:
'   Resume exit_sub
End Sub


Private Sub picGraph_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim iFoundSeries As Integer
Dim iFoundTrend As Integer
Dim iFoundLineObj As Integer
Dim xCor As Double, yCor As Double
Dim X1 As Double, X2 As Double, X3 As Double, Y1 As Double, Y2 As Double, Y3 As Double
Dim intersectX As Double, intersectY As Double

Dim sng_Dist As Double

Dim iVar As Integer
Dim bFound As Boolean
Dim iSeries As Integer
Dim iTrend As Integer, iText As Integer
Dim iLineObj As Integer
Dim sXArr(1) As Double, sYArr(1) As Double, sSlope As Double, sYSection As Double
Dim sng_Len As Single
Dim rVal As Long
Dim bval As Boolean

Dim lbBrush As LOGBRUSH
Dim hbrush As Long, hbrushOld As Long
Dim hPen As Long, hPenOld As Long
Dim hROP As Long
Dim oLine As CLine
Dim oTextObj As CTextObj
Dim oTrend As CTrend
Dim oLineObj As CLineObj
Dim bShowMenu As Boolean

Dim dblScreenX As Double
Dim dblScreenY As Double
Dim dblScreenXCor As Double
Dim dblScreenYCor As Double
Dim XCorMin As Double, XCorMax As Double
Dim YCorMin As Double, YCorMax As Double
Dim sPointFactor As Double
Dim bIsPointOnLine As Boolean
Dim oTstPoint As CSeriesPoint
Dim oGradxx As CTrend
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint


   On Error GoTo err_handler
   
   bShowMenu = False
   
   If bZoomTool Or bGroupSelectionTool Then
      'Label1.DragMode = 1
      sScaleXMin = X
      sScaleYMin = Y
      bZooming = True
      sZoomX = -99999   'Initialise
      
   ElseIf bGradientTool Then
      sGradientX1 = X
      sGradientX2 = X
      sGradientY1 = Y
      sGradientY2 = Y
      bDrawingGradient = True
   ElseIf bLineTool_Hz Then
      sGradientX1 = X
      sGradientX2 = X
      sGradientY1 = Y
      sGradientY2 = Y
      bDrawingLine = True
   Else
      If bPickLine Then
         
         bPickMovingPointA = False
         bPickMovingPointB = False
'x         StatusBar1.Panels("pnlMovePoint").Text = ""
         
         'xCor = Format((X - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
         'yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
         xCor = (X - sOffsetX) / sFactorX - sng_XDiff
         yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
      
         If iPickTrend <> 0 Then
            sPointFactor = 3 'mvarTrends(iPickTrend).Size   'PointSize
            
            X1 = mvarTrends(iPickTrend).PointA.X
            Y1 = mvarTrends(iPickTrend).PointA.Y
            
            If Not mvarXAxis.LogScale Then
               'If Not oSeries.ScaleXReverse Then
                  XCorMin = (X1 + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                  XCorMax = (X1 + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
               'Else
               '   XCorMin = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX - (sPointFactor * sTwipsPerPixelX)
               '   XCorMax = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX + (sPointFactor * sTwipsPerPixelX)
               'End If
            Else
               If X1 > 0 Then
                  XCorMin = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
               Else
                  XCorMin = sOffsetX - (sPointFactor * sTwipsPerPixelX)
               End If
               
               If X1 > 0 Then
                  XCorMax = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
               Else
                  XCorMax = sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
               End If
            End If
            
            If Not mvarYAxis.Reverse Then
               YCorMin = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY - (sPointFactor * sTwipsPerPixelY)
               YCorMax = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY + (sPointFactor * sTwipsPerPixelY)
               
            Else
               'yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
               YCorMin = (Y1 + sng_YDiff) * sFactorY + sOffsetY - (sPointFactor * sTwipsPerPixelY)
               YCorMax = (Y1 + sng_YDiff) * sFactorY + sOffsetY + (sPointFactor * sTwipsPerPixelY)
            End If
            
            If (X >= XCorMin) And (X <= XCorMax) Then
               If (Y >= YCorMin) And (Y <= YCorMax) Then
                  bPickMovingPointA = True
                  sMoveStartX = (X - sOffsetX) / sFactorX
                  sMoveStartY = (Y - sOffsetY) / sFactorY
               End If
            End If
            
            If Not bPickMovingPointA Then
               X1 = mvarTrends(iPickTrend).PointB.X
               Y1 = mvarTrends(iPickTrend).PointB.Y
               
               If Not mvarXAxis.LogScale Then
                  'If Not oSeries.ScaleXReverse Then
                     XCorMin = (X1 + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                     XCorMax = (X1 + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
                  'Else
                  '   XCorMin = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX - (sPointFactor * sTwipsPerPixelX)
                  '   XCorMax = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX + (sPointFactor * sTwipsPerPixelX)
                  'End If
               Else
                  If X1 > 0 Then
                     XCorMin = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                  Else
                     XCorMin = sOffsetX - (sPointFactor * sTwipsPerPixelX)
                  End If
                  
                  If X1 > 0 Then
                     XCorMax = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
                  Else
                     XCorMax = sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
                  End If
               End If
               
               If Not mvarYAxis.Reverse Then
                  YCorMin = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY - (sPointFactor * sTwipsPerPixelY)
                  YCorMax = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY + (sPointFactor * sTwipsPerPixelY)
                  
               Else
                  'yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
                  YCorMin = (Y1 + sng_YDiff) * sFactorY + sOffsetY - (sPointFactor * sTwipsPerPixelY)
                  YCorMax = (Y1 + sng_YDiff) * sFactorY + sOffsetY + (sPointFactor * sTwipsPerPixelY)
               End If
               
               If (X >= XCorMin) And (X <= XCorMax) Then
                  If (Y >= YCorMin) And (Y <= YCorMax) Then
                     bPickMovingPointB = True
                     sMoveStartX = (X - sOffsetX) / sFactorX
                     sMoveStartY = (Y - sOffsetY) / sFactorY
                  End If
               End If
            End If
            
''            'Old Line Point Move selection code
''            sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
''            'Debug.Print sng_Len
''            If sng_Len < 5 Then
''               bPickMovingPointA = True
''
''               'sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
''               'sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
''               sMoveStartX = (X - sOffsetX) / sFactorX
''               sMoveStartY = (Y - sOffsetY) / sFactorY
''   'x            StatusBar1.Panels("pnlMovePoint").Text = "MovePoint A"
''            Else 'If sng_Len < 5 Then
''               X1 = mvarTrends(iPickTrend).PointB.X
''               Y1 = mvarTrends(iPickTrend).PointB.Y
''
''               sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
''               'Debug.Print sng_Len
''               If sng_Len < 5 Then
''                  bPickMovingPointB = True
''
''                  'sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
''                  'sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
''                  sMoveStartX = (X - sOffsetX) / sFactorX
''                  sMoveStartY = (Y - sOffsetY) / sFactorY
''   'x               StatusBar1.Panels("pnlMovePoint").Text = "MovePoint B"
''               End If 'If sng_Len < 5 Then
''            End If 'If sng_Len < 5 Then
         Else
            'Horizontal Line
            If iPickLineObj <> 0 Then
               sPointFactor = 3
               X1 = mvarLineObjects(iPickLineObj).PointA.X
               Y1 = mvarLineObjects(iPickLineObj).PointA.Y
               
               If Not mvarXAxis.LogScale Then
                  'If Not oSeries.ScaleXReverse Then
                     XCorMin = (X1 + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                     XCorMax = (X1 + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
                  'Else
                  '   XCorMin = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX - (sPointFactor * sTwipsPerPixelX)
                  '   XCorMax = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX + (sPointFactor * sTwipsPerPixelX)
                  'End If
               Else
                  If X1 > 0 Then
                     XCorMin = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                  Else
                     XCorMin = sOffsetX - (sPointFactor * sTwipsPerPixelX)
                  End If
                  
                  If X1 > 0 Then
                     XCorMax = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
                  Else
                     XCorMax = sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
                  End If
               End If
               
               If Not mvarYAxis.Reverse Then
                  YCorMin = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY - (sPointFactor * sTwipsPerPixelY)
                  YCorMax = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY + (sPointFactor * sTwipsPerPixelY)
                  
               Else
                  'yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
                  YCorMin = (Y1 + sng_YDiff) * sFactorY + sOffsetY - (sPointFactor * sTwipsPerPixelY)
                  YCorMax = (Y1 + sng_YDiff) * sFactorY + sOffsetY + (sPointFactor * sTwipsPerPixelY)
               End If
               
               If (X >= XCorMin) And (X <= XCorMax) Then
                  If (Y >= YCorMin) And (Y <= YCorMax) Then
                     bPickMovingPointA = True
                     sMoveStartX = (X - sOffsetX) / sFactorX
                     sMoveStartY = (Y - sOffsetY) / sFactorY
                  End If
               End If
               
               If Not bPickMovingPointA Then
                  X1 = mvarLineObjects(iPickLineObj).PointB.X
                  Y1 = mvarLineObjects(iPickLineObj).PointB.Y
                  
                  If Not mvarXAxis.LogScale Then
                     'If Not oSeries.ScaleXReverse Then
                        XCorMin = (X1 + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                        XCorMax = (X1 + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
                     'Else
                     '   XCorMin = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX - (sPointFactor * sTwipsPerPixelX)
                     '   XCorMax = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX + (sPointFactor * sTwipsPerPixelX)
                     'End If
                  Else
                     If X1 > 0 Then
                        XCorMin = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
                     Else
                        XCorMin = sOffsetX - (sPointFactor * sTwipsPerPixelX)
                     End If
                     
                     If X1 > 0 Then
                        XCorMax = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
                     Else
                        XCorMax = sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
                     End If
                  End If
                  
                  If Not mvarYAxis.Reverse Then
                     YCorMin = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY - (sPointFactor * sTwipsPerPixelY)
                     YCorMax = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY + (sPointFactor * sTwipsPerPixelY)
                     
                  Else
                     'yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
                     YCorMin = (Y1 + sng_YDiff) * sFactorY + sOffsetY - (sPointFactor * sTwipsPerPixelY)
                     YCorMax = (Y1 + sng_YDiff) * sFactorY + sOffsetY + (sPointFactor * sTwipsPerPixelY)
                  End If
                  
                  If (X >= XCorMin) And (X <= XCorMax) Then
                     If (Y >= YCorMin) And (Y <= YCorMax) Then
                        bPickMovingPointB = True
                        sMoveStartX = (X - sOffsetX) / sFactorX
                        sMoveStartY = (Y - sOffsetY) / sFactorY
                     End If
                  End If
               End If
               
               'Old line Point Move selection code
''               sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
''               'Debug.Print sng_Len
''               If sng_Len < 5 Then
''                  bPickMovingPointA = True
''
''                  'sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
''                  'sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
''                  sMoveStartX = (X - sOffsetX) / sFactorX
''                  sMoveStartY = (Y - sOffsetY) / sFactorY
''      'x            StatusBar1.Panels("pnlMovePoint").Text = "MovePoint A"
''               Else 'If sng_Len < 5 Then
''                  X1 = mvarLineObjects(iPickLineObj).PointB.X
''                  Y1 = mvarLineObjects(iPickLineObj).PointB.Y
''
''                  sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
''                  'Debug.Print sng_Len
''                  If sng_Len < 5 Then
''                     bPickMovingPointB = True
''
''                     'sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
''                     'sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
''                     sMoveStartX = (X - sOffsetX) / sFactorX
''                     sMoveStartY = (Y - sOffsetY) / sFactorY
''      'x               StatusBar1.Panels("pnlMovePoint").Text = "MovePoint B"
''                  End If 'If sng_Len < 5 Then
''               End If 'If sng_Len < 5 Then
            End If
         End If
         
         If Button = vbRightButton Then
            If m_bOverPoint Then
               If mvarTrends(iPickTrend).LinearRegressionLine Then
               
                  bIsPointOnLine = False
                  
                  On Error Resume Next
                  Set oTstPoint = Nothing
                  Set oTstPoint = mvarTrends(iPickTrend).Points(m_oGotPoint.Key)
                  On Error GoTo err_handler
                  
                  If Not (oTstPoint Is Nothing) Then
                     If Not oTstPoint.Deleted Then
                        bIsPointOnLine = True
                     End If
                  End If
                  
                  'Set a visible menu item first
                  Dim bOutlierSelected As Boolean
                  bOutlierSelected = False
                  If bIsPointOnLine Then
                     mnuMenuRemovePointFromLine.Visible = True
                     mnuMenuRemovePointFromLine.Enabled = True
                     
                     mnuMenuAddPointToLine.Enabled = False
                     mnuMenuAddPointToLine.Visible = False
                  Else
                    If Left(m_oGotPoint.Key, 1) = "O" Then
                        bOutlierSelected = True
                        mnuMenuAddPointToLine.Enabled = False
                        mnuMenuAddPointToLine.Visible = False
                    Else
                        mnuMenuAddPointToLine.Enabled = True
                        mnuMenuAddPointToLine.Visible = True
                    End If
                     
                     
                     mnuMenuRemovePointFromLine.Visible = False
                     mnuMenuRemovePointFromLine.Enabled = False
                  End If
                  
                  mnuMenuChartProperties.Enabled = False 'mvarAllowConfiguration
                  mnuMenuChartProperties.Visible = mnuMenuChartProperties.Enabled 'mvarAllowConfiguration
                  
                  'mnuMenuSeriesProperties.Enabled = False 'mvarAllowConfigurationSeries
                  'mnuMenuSeriesProperties.Visible = mnuMenuSeriesProperties.Enabled 'mvarAllowConfigurationSeries
                  
                  mnuMenuActualSeriesProperties.Enabled = False
                  If mvarAllowConfiguration Then
                     If Not (m_oGotPoint Is Nothing) Then
                        'm_GotPointSeriesNo
                        mnuMenuActualSeriesProperties.Enabled = True
                     End If
                  End If
                  mnuMenuActualSeriesProperties.Visible = mnuMenuActualSeriesProperties.Enabled
                  
                  'mnuMenuSep2.Enabled = False '(mvarAllowConfiguration Or mvarAllowConfigurationSeries)
                  'mnuMenuSep2.Enabled = (mnuMenuChartProperties.Enabled Or mnuMenuSeriesProperties.Enabled Or mnuMenuActualSeriesProperties.Enabled)
                  If bOutlierSelected Then
                    mnuMenuSep2.Enabled = False
                    mnuMenuSep2.Visible = False
                  Else
                    mnuMenuSep2.Enabled = (mnuMenuChartProperties.Enabled Or mnuMenuActualSeriesProperties.Enabled Or mnuMenuAddPointToLine.Enabled)
                    mnuMenuSep2.Visible = mnuMenuSep2.Enabled
                  End If
                  
                  mnuMenuLineProperties.Enabled = False
                  mnuMenuLineProperties.Visible = mnuMenuLineProperties.Enabled
                  
                  mnuMenuLineLock.Enabled = False
                  mnuMenuLineLock.Visible = mnuMenuLineLock.Enabled
                                    
                  mnuMenuLineDelete.Enabled = False
                  mnuMenuLineDelete.Visible = mnuMenuLineDelete.Enabled
                  
                  
                  mnuMenuTextProperties.Enabled = False
                  mnuMenuTextProperties.Visible = mnuMenuTextProperties.Enabled
                  
                  mnuMenuTextDelete.Enabled = False
                  mnuMenuTextDelete.Visible = mnuMenuTextDelete.Enabled
                  
                  mnuMenuSep1.Enabled = False
                  mnuMenuSep1.Visible = False
                  
               'Only allow over point
               mnuMenuSep4.Enabled = False 'm_EnableAddPeakMenu
               mnuMenuSep4.Visible = False 'mnuMenuSep4.Enabled
               mnuMenuAddPeak.Enabled = False 'm_EnableAddPeakMenu
               mnuMenuAddPeak.Visible = False 'mnuMenuAddPeak.Enabled
                  
                  bShowMenu = True
                  
                  PopupMenu mnuMenu, vbPopupMenuRightButton  ', DefaultMenu:=mnuLineProperties
                  GoTo exit_sub
               End If
            End If
         End If
      End If 'If bPickLine Then
      
'Check for GraphLegend
'======================
If Button = vbLeftButton And (Not bMovingObject) Then
   With mvarGraphLegend
      If .Visible Then 'GraphSystem
         If (X >= (.X + .OffsetX)) And (X <= (.X + .Width + .OffsetX)) And (Y >= (.Y + .OffsetY)) And (Y <= (.Y + .Height + .OffsetY)) Then 'GraphSystem
            bMovingObject = True
            Set oMoveObject = Me.GraphLegend
         End If
      End If
   End With
End If

'Check for GraphText
'====================
If Button = vbLeftButton And (Not bMovingObject) Then
   With mvarGraphText
      If .Visible Then
         'If (X >= mvarGraphText.X) And (X <= mvarGraphText.X + mvarGraphText.Width) And (Y >= mvarGraphText.Y) And (Y <= mvarGraphText.Y + mvarGraphText.Height) Then
         If (X >= (.X + .OffsetX)) And (X <= (.X + .OffsetX + .Width)) And (Y >= (.Y + .OffsetY)) And (Y <= (.Y + .OffsetY + .Height)) Then
            bMovingObject = True
            Set oMoveObject = mvarGraphText
         End If
      End If
   End With
End If

'Check for Line Label
'=====================
If Button = vbLeftButton And (Not bMovingObject) Then
   'If mvarGraphText.Visible Then
      If mvarLines.Count > 0 Then
         For Each oLine In mvarLines
            If (X >= oLine.Label.Leftx) And (X <= oLine.Label.Leftx + oLine.Label.Wide) And (Y >= oLine.Label.Top) And (Y <= oLine.Label.Top + oLine.Label.Height) Then
               bMovingObject = True
               Set oMoveObject = oLine.Label  'GraphLabel
               Exit For
            End If
         Next
      End If
   'End If
End If

'Check for TextObject
'=====================
If (Not bMovingObject) Then
   If mvarTextObjects.Count > 0 Then
      iText = 0
      'For Each oTextObj In mvarTextObjects
      For iText = mvarTextObjects.Count To 1 Step -1
         'iText = iText + 1
         Set oTextObj = mvarTextObjects(iText)
         If oTextObj.Visible Then
            If (X >= oTextObj.Leftx) And (X <= oTextObj.Leftx + oTextObj.Wide) And (Y >= oTextObj.Top) And (Y <= oTextObj.Top + oTextObj.Height) Then
               If Button = vbLeftButton Then
                  bMovingObject = True
                  Set oMoveObject = oTextObj
                  Exit For
               ElseIf Button = vbRightButton Then
                  m_CurrentTextObj = iText
                  bShowMenu = True
                  
                  'Set a visible menu item first
                  mnuMenuTextProperties.Enabled = True 'False
                  mnuMenuTextProperties.Visible = mnuMenuTextProperties.Enabled
                  
                  mnuMenuTextDelete.Enabled = True 'False
                  mnuMenuTextDelete.Visible = mnuMenuTextDelete.Enabled

                  mnuMenuAddPointToLine.Enabled = False
                  mnuMenuAddPointToLine.Visible = mnuMenuAddPointToLine.Enabled
                  
                  mnuMenuRemovePointFromLine.Enabled = False
                  mnuMenuRemovePointFromLine.Visible = mnuMenuRemovePointFromLine.Enabled
                     
                  mnuMenuChartProperties.Enabled = mvarAllowConfiguration
                  mnuMenuChartProperties.Visible = mvarAllowConfiguration
                  
'                  mnuMenuSeriesProperties.Enabled = mvarAllowConfigurationSeries
'                  mnuMenuSeriesProperties.Visible = mvarAllowConfigurationSeries
                  
                  mnuMenuActualSeriesProperties.Enabled = False
                  mnuMenuActualSeriesProperties.Visible = mnuChartActualSeriesProperties.Enabled
                  
                  mnuMenuSep2.Enabled = (mvarAllowConfiguration) 'Or mvarAllowConfigurationSeries)
                  mnuMenuSep2.Visible = (mvarAllowConfiguration) 'Or mvarAllowConfigurationSeries)
                  
                  mnuMenuLineProperties.Enabled = False
                  mnuMenuLineProperties.Visible = mnuMenuLineProperties.Enabled
                                    
                  mnuMenuLineLock.Enabled = False
                  mnuMenuLineLock.Visible = mnuMenuLineLock.Enabled
                  
                  mnuMenuLineDelete.Enabled = False
                  mnuMenuLineDelete.Visible = mnuMenuLineDelete.Enabled
                  
                  'Only allow over point
                  mnuMenuSep4.Enabled = False
                  mnuMenuSep4.Visible = False
                  mnuMenuAddPeak.Enabled = False
                  mnuMenuAddPeak.Visible = False
                  
                  mnuMenuSep1.Enabled = False
                  mnuMenuSep1.Visible = False
                  
                  PopupMenu mnuMenu, vbPopupMenuRightButton  ', DefaultMenu:=mnuLineProperties
                  GoTo exit_sub
               End If
            End If
         End If
      Next
   End If
End If

'Check for CSeriesPoint
If Button = vbLeftButton And (Not bMovingObject) Then
   If m_bOverPoint And m_bPointCanMove And Not (bSelectionTool Or bSeriesSelectionTool) Then
      If Not (m_oGotPoint Is Nothing) Then
         m_MovingPoint = True
         bMovingObject = True
         Set oMoveObject = m_oGotPoint
         
      End If
   End If
End If


'Check for TrendLine Label
'==========================
If (Not bMovingObject) Then

   'If mvarGraphText.Visible Then
   If mvarTrends.Count > 0 Then
      iTrend = 0
      'For Each oTrend In mvarTrends
      '   iTrend = iTrend + 1
      For iTrend = mvarTrends.Count To 1 Step -1
         Set oTrend = mvarTrends(iTrend)
         If oTrend.Visible And (Not oTrend.Deleted) Then
            If (X >= oTrend.CaptionX + oTrend.CaptionOffsetX) And (X <= oTrend.CaptionX + oTrend.CaptionOffsetX + oTrend.CaptionWidth) And (Y >= oTrend.CaptionY + oTrend.CaptionOffsetY) And (Y <= oTrend.CaptionY + oTrend.CaptionOffsetY + oTrend.CaptionHeight) Then
               If Button = vbLeftButton Then
               

                  Set oPtA = New CSeriesPoint
                  Set oPtB = New CSeriesPoint
                  oPtA.X = oTrend.PointA.X
                  oPtA.Y = oTrend.PointA.Y
                  oPtB.X = oTrend.PointB.X
                  oPtB.Y = oTrend.PointB.Y
                  Set oGradxx = mvarTrends.Add(oPtA, oPtB, True, "", "xxGradxx")
                  With oGradxx
                     .Size = 2
                     .Color = vbRed
                     .Slope = oTrend.Slope
                     .YSection = oTrend.YSection
                     .LinearRegressionLine = oTrend.LinearRegressionLine
                     bPickLine = True
                     iPickTrend = iTrend 'FoundTrend
                     iPickLineObj = 0
                  End With
                  UnselectAll
                  
                     mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
                     mvarSelectedPointsSeries.SeriesShape = stBox
                     mvarSelectedPointsSeries.SeriesShapeSize = 2

                     For Each oPtA In oTrend.Points
                        If Not oPtA.Deleted Then
                           mvarSelectedPointsSeries.SeriesPoints.Add oPtA.X, oPtA.Y, oPtA.Key
                        End If
                     Next
                     
                     'Add Event Selected Point in Grid WLPressure
                     'YFC 201400206
                     RaiseEvent SelectedPointChanged(False, Shift)
                  
                  bMovingObject = True
                  Set oMoveObject = oTrend '.Label  'GraphLabel
                  Exit For
               ElseIf Button = vbRightButton Then
                  m_CurrentTrend = iTrend
                  m_CurrentLineObj = -1
                  bShowMenu = True
                  
                  'Set a visible menu item first
                  mnuMenuLineProperties.Enabled = True
                  mnuMenuLineProperties.Visible = mnuMenuLineProperties.Enabled
                                    
                  ' SET HERE, too
                    mnuMenuLineLock.Enabled = False
                    mnuMenuLineLock.Visible = mnuMenuLineLock.Enabled
                  
                    If m_CurrentLineObj = -1 Then
                        If mvarTrends(m_CurrentTrend).LinearRegressionLine = False Then
                            mnuMenuLineLock.Enabled = True
                            mnuMenuLineLock.Visible = mnuMenuLineLock.Enabled
                            mnuMenuLineLock.Checked = mvarTrends(m_CurrentTrend).KeepWithData
                        End If
                    End If
                    
                  mnuMenuLineDelete.Enabled = True
                  mnuMenuLineDelete.Visible = mnuMenuLineDelete.Enabled
                  
                  mnuMenuAddPointToLine.Enabled = False
                  mnuMenuAddPointToLine.Visible = mnuMenuAddPointToLine.Enabled
                  
                  mnuMenuRemovePointFromLine.Enabled = False
                  mnuMenuRemovePointFromLine.Visible = mnuMenuRemovePointFromLine.Enabled
                     
                  mnuMenuChartProperties.Enabled = mvarAllowConfiguration
                  mnuMenuChartProperties.Visible = mvarAllowConfiguration
                  
'                  mnuMenuSeriesProperties.Enabled = mvarAllowConfigurationSeries
'                  mnuMenuSeriesProperties.Visible = mvarAllowConfigurationSeries
                  
                  mnuMenuSep1.Enabled = (mvarAllowConfiguration) ' Or mvarAllowConfigurationSeries)
                  mnuMenuSep1.Visible = (mvarAllowConfiguration) ' Or mvarAllowConfigurationSeries)
                  
                  mnuMenuActualSeriesProperties.Enabled = False
                  mnuMenuActualSeriesProperties.Visible = mnuMenuActualSeriesProperties.Enabled
                  
                  
                  mnuMenuTextProperties.Enabled = False
                  mnuMenuTextProperties.Visible = mnuMenuTextProperties.Enabled
                  
                  mnuMenuTextDelete.Enabled = False
                  mnuMenuTextDelete.Visible = mnuMenuTextDelete.Enabled
                  
                  mnuMenuSep2.Enabled = False
                  mnuMenuSep2.Visible = False
                  
                  'Only allow over point
                  mnuMenuSep4.Enabled = False
                  mnuMenuSep4.Visible = False
                  mnuMenuAddPeak.Enabled = False
                  mnuMenuAddPeak.Visible = False
                  
                  PopupMenu mnuMenu, vbPopupMenuRightButton  ', DefaultMenu:=mnuLineProperties
                  GoTo exit_sub
               End If
            End If
         End If
      Next
   End If
   'End If

End If


'Check for LineObj Label
'==========================
If (Not bMovingObject) Then

   'If mvarGraphText.Visible Then
   If mvarLineObjects.Count > 0 Then
      iLineObj = 0
      For Each oLineObj In mvarLineObjects
         iLineObj = iLineObj + 1
         If oLineObj.Visible And (Not oLineObj.Deleted) Then
            If (X >= oLineObj.CaptionX + oLineObj.CaptionOffsetX) And (X <= oLineObj.CaptionX + oLineObj.CaptionOffsetX + oLineObj.CaptionWidth) And (Y >= oLineObj.CaptionY + oLineObj.CaptionOffsetY) And (Y <= oLineObj.CaptionY + oLineObj.CaptionOffsetY + oLineObj.CaptionHeight) Then
               If Button = vbLeftButton Then
               
                  bMovingObject = True
                  Set oMoveObject = oLineObj  '.Label  'GraphLabel
                  Exit For
               ElseIf Button = vbRightButton Then
                  m_CurrentTrend = -1
                  m_CurrentLineObj = iLineObj
                  bShowMenu = True
                  
                  'Set a visible menu item first
                  mnuMenuLineProperties.Enabled = True
                  mnuMenuLineProperties.Visible = mnuMenuLineProperties.Enabled
                  
                  mnuMenuLineDelete.Enabled = True
                  mnuMenuLineDelete.Visible = mnuMenuLineDelete.Enabled
                  
                  mnuMenuAddPointToLine.Enabled = False
                  mnuMenuAddPointToLine.Visible = mnuMenuAddPointToLine.Enabled
                  
                  mnuMenuRemovePointFromLine.Enabled = False
                  mnuMenuRemovePointFromLine.Visible = mnuMenuRemovePointFromLine.Enabled
                     
                  mnuMenuChartProperties.Enabled = mvarAllowConfiguration
                  mnuMenuChartProperties.Visible = mvarAllowConfiguration
                  
'                  mnuMenuSeriesProperties.Enabled = mvarAllowConfigurationSeries
'                  mnuMenuSeriesProperties.Visible = mvarAllowConfigurationSeries
                  
                  mnuMenuActualSeriesProperties.Enabled = False
                  mnuMenuActualSeriesProperties.Visible = mnuMenuActualSeriesProperties.Enabled

                  mnuMenuSep1.Enabled = (mvarAllowConfiguration) ' Or mvarAllowConfigurationSeries)
                  mnuMenuSep1.Visible = (mvarAllowConfiguration) ' Or mvarAllowConfigurationSeries)
                  
'
                  mnuMenuTextProperties.Enabled = False
                  mnuMenuTextProperties.Visible = mnuMenuTextProperties.Enabled
                  
                  mnuMenuTextDelete.Enabled = False
                  mnuMenuTextDelete.Visible = mnuMenuTextDelete.Enabled
                  
                  mnuMenuSep2.Enabled = False
                  mnuMenuSep2.Visible = False
                  
                  'Only allow over point
                  mnuMenuSep4.Enabled = False
                  mnuMenuSep4.Visible = False
                  mnuMenuAddPeak.Enabled = False
                  mnuMenuAddPeak.Visible = False
                  
                  PopupMenu mnuMenu, vbPopupMenuRightButton  ', DefaultMenu:=mnuLineProperties
                  GoTo exit_sub
               End If
            End If
         End If
      Next
   End If
   'End If

End If


'Set up object for moving
'=========================
If bMovingObject = True Then
   sMoveStartX = X
   sMoveStartY = Y
   sMoveOldX = 0
   sMoveOldY = 0
   
   hROP = SetROP2(objGraph.hdc, R2_NOTXORPEN)
   
   If TypeName(oMoveObject) = "CSeriesPoint" Then
      hPen = CreatePen(PS_SOLID, 1, vbBlack)
   Else
      hPen = CreatePen(PS_DOT, 1, vbBlack)
   End If
   
   lbBrush.lbStyle = BS_HOLLOW
   hbrush = CreateBrushIndirect(lbBrush)
   
   hPenOld = SelectObject(objGraph.hdc, hPen)
   hbrushOld = SelectObject(objGraph.hdc, hbrush)
   If (TypeName(oMoveObject) = "CText") Or (TypeName(oMoveObject) = "CLegend") Then
      'bval = RoundRect(objGraph.hdc, oMoveObject.X / sTwipsPerPixelX, oMoveObject.Y / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.Width) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.Height) / sTwipsPerPixelY, 10, 10)
      bval = RoundRect(objGraph.hdc, (oMoveObject.X + oMoveObject.OffsetX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.OffsetY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.OffsetX + oMoveObject.Width) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.OffsetY + oMoveObject.Height) / sTwipsPerPixelY, 10, 10)
   ElseIf (TypeName(oMoveObject) = "CGraphLabel") Then
      'bval = RoundRect(objGraph.hdc, oMoveObject.Leftx / sTwipsPerPixelX, oMoveObject.Top / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height) / sTwipsPerPixelY, 10, 10)
      bval = RoundRect(objGraph.hdc, oMoveObject.Leftx / sTwipsPerPixelX, oMoveObject.Top / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height) / sTwipsPerPixelY, 0, 0)
   ElseIf (TypeName(oMoveObject) = "CTextObj") Then
      m_PtScreenX = oMoveObject.X + sng_XDiff
      m_PtScreenY = oMoveObject.Y + sng_YDiff
      m_PtScreenX = (m_PtScreenX) * sFactorX + sOffsetX
      
      If Not mvarYAxis.Reverse Then
         m_PtScreenY = objGraph.ScaleHeight - sMarginBottom - (m_PtScreenY * sFactorY) '+ sOffsetY
      Else
         m_PtScreenY = m_PtScreenY * sFactorY + sOffsetY
      End If

      bval = RoundRect(objGraph.hdc, m_PtScreenX / sTwipsPerPixelX, m_PtScreenY / sTwipsPerPixelY, (m_PtScreenX + oMoveObject.Wide) / sTwipsPerPixelX, (m_PtScreenY + oMoveObject.Height) / sTwipsPerPixelY, 0, 0)
   ElseIf (TypeName(oMoveObject) = "CSeriesPoint") Then
      m_PtScreenX = m_oGotPoint.X + sng_XDiff
      m_PtScreenY = m_oGotPoint.Y + sng_YDiff
      m_PtScreenX = (m_PtScreenX) * sFactorX + sOffsetX
      
      If Not mvarYAxis.Reverse Then
         m_PtScreenY = objGraph.ScaleHeight - sMarginBottom - (m_PtScreenY * sFactorY) '+ sOffsetY
      Else
         m_PtScreenY = m_PtScreenY * sFactorY + sOffsetY
      End If

      m_PtScreenX = m_PtScreenX - (3 * sTwipsPerPixelX)
      m_PtScreenY = m_PtScreenY - (3 * sTwipsPerPixelY)
      'bval = RoundRect(objGraph.hdc, oMoveObject.Leftx / sTwipsPerPixelX, oMoveObject.Top / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height) / sTwipsPerPixelY, 0, 0)
      bval = RoundRect(objGraph.hdc, m_PtScreenX / sTwipsPerPixelX, m_PtScreenY / sTwipsPerPixelY, (m_PtScreenX + 7 * sTwipsPerPixelX) / sTwipsPerPixelX, (m_PtScreenY + 7 * sTwipsPerPixelY) / sTwipsPerPixelY, 0, 0)
   End If
   
   'Clean up
   SelectObject objGraph.hdc, hPenOld
   SelectObject objGraph.hdc, hbrushOld
   DeleteObject hPen
   DeleteObject hbrush
   
   hROP = SetROP2(objGraph.hdc, hROP)
   
   objGraph.Refresh
End If

   'Set up object for Trend lines / Line Objects
   '=============================================
  If Not bMovingObject Then
   If mvarAllowDragLines = True Then

      If (bPickMovingPointA = False) And (bPickMovingPointB = False) Then
         iFoundTrend = -1
         iFoundLineObj = -1
         
         bFound = False
         If sFactorX <> 0 Then
            'xCor = Format((X - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
            xCor = (X - sOffsetX) / sFactorX - sng_XDiff
         Else
            'xCor = Format((X - sOffsetX) - sng_XDiff, sXFormat)
            xCor = (X - sOffsetX) - sng_XDiff
         End If
         If sFactorY <> 0 Then
            'yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
            yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
         Else
            'yCor = Format((Y - sOffsetY) - sng_YDiff, sYFormat)
            yCor = (Y - sOffsetY) - sng_YDiff
         End If
      
'x      StatusBar1.Panels("pnlGradient").Text = ""
      
         For iTrend = 1 To mvarTrends.Count
            With mvarTrends(iTrend)
               If .Visible And .Enabled Then
               'For iVar = 1 To .TrendPoints.Count - 1
                  X1 = .PointA.X
                  X2 = .PointB.X
                  X3 = xCor
                  Y1 = .PointA.Y 'Format(.PointA.Y, sYFormat) '- sng_YDiff, sYFormat)
                  Y2 = .PointB.Y 'Format(.PointB.Y, sYFormat) ' - sng_YDiff, sYFormat)
                  Y3 = yCor
                  
                  'sng_Dist = X1 * (Y3 - Y2) + X2 * (Y1 - Y3) + X3 * (Y2 - Y1)
                  
                  sng_Dist = 0
                  If DistanceToLine(X1, Y1, X2, Y2, X3, Y3, sng_Dist, intersectX, intersectY) <> 0 Then
                  
                     dblScreenX = (intersectX + sng_XDiff) * sFactorX + sOffsetX
                     dblScreenY = (intersectY + sng_YDiff) * sFactorY + sOffsetY
                     
                     dblScreenX = dblScreenX / Screen.TwipsPerPixelX
                     dblScreenY = dblScreenY / Screen.TwipsPerPixelY
                     
                     dblScreenXCor = X / Screen.TwipsPerPixelX
                     dblScreenYCor = Y / Screen.TwipsPerPixelY
                     
                     If (Abs((dblScreenXCor - dblScreenX)) < 4) And (Abs((dblScreenYCor - dblScreenY)) < 4) Then
                        bFound = True
                        iFoundTrend = iTrend
                        sXArr(0) = .PointA.X
                        sXArr(1) = .PointB.X
                        sYArr(0) = .PointA.Y
                        sYArr(1) = .PointB.Y
                        Exit For
                        
                     End If
                  End If
                  
'                  sng_Dist = PntOnLine(X1, Y1, X2, Y2, X3, Y3)
'                  If sng_Dist = 2 Then
'                     bFound = True
'                     iFoundTrend = iTrend
'                     sXArr(0) = .PointA.X
'                     sXArr(1) = .PointB.X
'                     sYArr(0) = .PointA.Y
'                     sYArr(1) = .PointB.Y
'                     Exit For
'                  End If
               'Next iVar
               End If   '.Visible
            End With
         Next iTrend
      
         If Not bFound Then
            For iLineObj = 1 To mvarLineObjects.Count
               With mvarLineObjects(iLineObj)
                  If .Visible And .Enabled Then
                  'For iVar = 1 To .TrendPoints.Count - 1
                     X1 = .PointA.X
                     X2 = .PointB.X
                     X3 = xCor
                     Y1 = .PointA.Y 'Format(.PointA.Y, sYFormat) '- sng_YDiff, sYFormat)
                     Y2 = .PointB.Y 'Format(.PointB.Y, sYFormat) ' - sng_YDiff, sYFormat)
                     Y3 = yCor
                     
                     'sng_Dist = X1 * (Y3 - Y2) + X2 * (Y1 - Y3) + X3 * (Y2 - Y1)
                     
                     sng_Dist = 0
                     If DistanceToLine(X1, Y1, X2, Y2, X3, Y3, sng_Dist, intersectX, intersectY) <> 0 Then
                     
                        dblScreenX = (intersectX + sng_XDiff) * sFactorX + sOffsetX
                        dblScreenY = (intersectY + sng_YDiff) * sFactorY + sOffsetY
                        
                        dblScreenX = dblScreenX / Screen.TwipsPerPixelX
                        dblScreenY = dblScreenY / Screen.TwipsPerPixelY
                        
                        dblScreenXCor = X / Screen.TwipsPerPixelX
                        dblScreenYCor = Y / Screen.TwipsPerPixelY
                        
                        If (Abs((dblScreenXCor - dblScreenX)) < 4) And (Abs((dblScreenYCor - dblScreenY)) < 4) Then
                           bFound = True
                           iFoundLineObj = iLineObj
                           'sXArr(0) = .PointA.X
                           'sXArr(1) = .PointB.X
                           'sYArr(0) = .PointA.Y
                           'sYArr(1) = .PointB.Y
                           Exit For
                           
                        End If
                     End If
                     
   '                  sng_Dist = PntOnLine(X1, Y1, X2, Y2, X3, Y3)
   '                  If sng_Dist = 2 Then
   '                     bFound = True
   '                     iFoundTrend = iTrend
   '                     sXArr(0) = .PointA.X
   '                     sXArr(1) = .PointB.X
   '                     sYArr(0) = .PointA.Y
   '                     sYArr(1) = .PointB.Y
   '                     Exit For
   '                  End If
                  'Next iVar
                  End If   '.Visible
               End With
            Next iLineObj
         End If
         
         If bFound Then
            
            If iFoundTrend = -1 Then
               mvarTrends.Remove "xxGradxx"
            End If
            If iFoundLineObj = -1 Then
               mvarLineObjects.Remove "xxGradxx"
            End If
            
            
            ' SET HERE
            If Button = vbRightButton Then
               m_CurrentTrend = iFoundTrend
               m_CurrentLineObj = iFoundLineObj
               bShowMenu = True
               
               'Set a visible menu item first
               mnuMenuLineProperties.Enabled = True
               mnuMenuLineProperties.Visible = mnuMenuLineProperties.Enabled
               
               mnuMenuLineLock.Enabled = False
               mnuMenuLineLock.Visible = mnuMenuLineLock.Enabled
                   
               If m_CurrentLineObj = -1 Then
                   If mvarTrends(m_CurrentTrend).LinearRegressionLine = False Then
                       mnuMenuLineLock.Enabled = True
                       mnuMenuLineLock.Visible = mnuMenuLineLock.Enabled
                       mnuMenuLineLock.Checked = mvarTrends(m_CurrentTrend).KeepWithData
                   End If
               End If
         
               mnuMenuLineDelete.Enabled = True
               mnuMenuLineDelete.Visible = mnuMenuLineDelete.Enabled
               
               mnuMenuChartProperties.Enabled = mvarAllowConfiguration
               mnuMenuChartProperties.Visible = mvarAllowConfiguration
               
               'mnuMenuSeriesProperties.Enabled = mvarAllowConfigurationSeries
               'mnuMenuSeriesProperties.Visible = mvarAllowConfigurationSeries
               
               mnuMenuActualSeriesProperties.Enabled = False
               mnuMenuActualSeriesProperties.Visible = mnuMenuActualSeriesProperties.Enabled
               
               mnuMenuSep1.Enabled = (mvarAllowConfiguration) ' Or mvarAllowConfigurationSeries)
               mnuMenuSep1.Visible = (mvarAllowConfiguration) ' Or mvarAllowConfigurationSeries)
               
               
               mnuMenuTextProperties.Enabled = False
               mnuMenuTextProperties.Visible = mnuMenuTextProperties.Enabled
               
               mnuMenuTextDelete.Enabled = False
               mnuMenuTextDelete.Visible = mnuMenuTextDelete.Enabled
               
               mnuMenuSep2.Enabled = False
               mnuMenuSep2.Visible = False
               
               mnuMenuAddPointToLine.Enabled = False
               mnuMenuAddPointToLine.Visible = mnuMenuAddPointToLine.Enabled
               
               mnuMenuRemovePointFromLine.Enabled = False
               mnuMenuRemovePointFromLine.Visible = mnuMenuRemovePointFromLine.Enabled
               
               'Only allow over point
               mnuMenuSep4.Enabled = False
               mnuMenuSep4.Visible = False
               mnuMenuAddPeak.Enabled = False
               mnuMenuAddPeak.Visible = False
               
               PopupMenu mnuMenu, vbPopupMenuRightButton ', DefaultMenu:=mnuLineProperties
               GoTo exit_sub
            Else

            'Select Case sng_Dist
            '   Case 1
            '      StatusBar1.Panels("pnlGradient").Text = "Found above"
            '   Case 2
                  LinRegsngArr sXArr, sYArr, sSlope, sYSection
   'x               StatusBar1.Panels("pnlGradient").Text = "Found: " & (1 / sSlope)
                  
               Dim oPointA As CSeriesPoint
               Dim oPointB As CSeriesPoint
                  
                  Set oPointA = New CSeriesPoint
                  Set oPointB = New CSeriesPoint
                  
                  If iFoundTrend <> -1 Then
                     oPointA.X = mvarTrends(iFoundTrend).PointA.X
                     oPointA.Y = mvarTrends(iFoundTrend).PointA.Y '- sng_YDiff
                     oPointB.X = mvarTrends(iFoundTrend).PointB.X
                     oPointB.Y = mvarTrends(iFoundTrend).PointB.Y '- sng_YDiff
                     
                     Set oTrend = mvarTrends.Add(oPointA, oPointB, True, "", "xxGradxx")
                     
                     oTrend.Size = 2
                     oTrend.Color = vbRed
                     oTrend.Slope = mvarTrends(iFoundTrend).Slope
                     oTrend.YSection = mvarTrends(iFoundTrend).YSection
                     oTrend.LinearRegressionLine = mvarTrends(iFoundTrend).LinearRegressionLine
                                    
                     bPickLine = True
                     iPickTrend = iFoundTrend
                     iPickLineObj = 0 '-1
                     
                     UnselectAll
                     
                     mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
                     mvarSelectedPointsSeries.SeriesShape = stBox
                     mvarSelectedPointsSeries.SeriesShapeSize = 2

                     For Each oPointA In mvarTrends(iFoundTrend).Points
                        If Not oPointA.Deleted Then
                           mvarSelectedPointsSeries.SeriesPoints.Add oPointA.X, oPointA.Y, oPointA.Key
                        End If
                     Next
                     
                     'Add Event Selected Point in Grid WLPressure
                     'YFC 201400206
                     RaiseEvent SelectedPointChanged(False, Shift)
                  Else
                     oPointA.X = mvarLineObjects(iFoundLineObj).PointA.X
                     oPointA.Y = mvarLineObjects(iFoundLineObj).PointA.Y '- sng_YDiff
                     oPointB.X = mvarLineObjects(iFoundLineObj).PointB.X
                     oPointB.Y = mvarLineObjects(iFoundLineObj).PointB.Y '- sng_YDiff
                     
                     Set oLineObj = mvarLineObjects.Add(oPointA, oPointB, True, "", "xxGradxx")
                     
                     oLineObj.Size = 2
                     oLineObj.Color = vbRed
                     oLineObj.LineType = mvarLineObjects(iFoundLineObj).LineType
                     
                     bPickLine = True
                     iPickLineObj = iFoundLineObj
                     iPickTrend = 0 '-1
                  End If
                  'sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
                  'sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
                  sMoveStartX = (X - sOffsetX) / sFactorX
                  sMoveStartY = (Y - sOffsetY) / sFactorY
                  
                  ReDrawIt picGraph
            End If

   
            '   Case 3
            '      StatusBar1.Panels("pnlGradient").Text = "Found below"
            '   Case Else
            '      StatusBar1.Panels("pnlGradient").Text = "Found " & sng_Dist
            'End Select
         'Else
         '   StatusBar1.Panels("pnlGradient").Text = ""
         Else
            If bPickLine Then
               If Not bShowMenu Then
                  bPickLine = False
                  bPickMoving = False
                  bPickMovingPointA = False
                  bPickMovingPointB = False
                  iPickTrend = 0
                  iPickLineObj = 0
                  On Error Resume Next
                  mvarTrends.Remove "xxGradxx"
                  mvarLineObjects.Remove "xxGradxx"
                  On Error GoTo err_handler
               End If
               ReDrawIt picGraph
            End If
         
         End If   'If bFound Then
      End If 'If (bPickMovingPointA = False) And (bPickMovingPointB = False) Then
   End If 'If mvarAllowDragLines = True Then
  End If 'If Not bMovingObject Then

 End If 'If bZoomTool or bGroupSelectionTool Then

   If Button = vbRightButton Then
   
      If Not bShowMenu Then
      
         mnuChartCopyToClipboard.Enabled = True
         mnuChartCopyToClipboard.Visible = True
         
         mnuChartSep1.Enabled = mvarAllowConfiguration 'Or mvarAllowConfigurationSeries
         mnuChartSep1.Visible = mnuChartSep1.Enabled
         
         'If mvarAllowConfiguration Or mvarAllowConfigurationSeries Then
            mnuChartProperties.Enabled = mvarAllowConfiguration Or mvarAllowConfigurationSeries
            mnuChartProperties.Visible = mnuChartProperties.Enabled
            
'            mnuChartSeriesProperties.Enabled = False 'mvarAllowConfigurationSeries
'            mnuChartSeriesProperties.Visible = False 'mvarAllowConfigurationSeries
         'End If
      
         mnuChartSep2.Enabled = m_EnableAddPeakMenu
         mnuChartSep2.Visible = mnuChartSep2.Enabled
         mnuChartAddPeak.Enabled = m_EnableAddPeakMenu
         mnuChartAddPeak.Visible = mnuChartAddPeak.Enabled
         
         'Check if over Chart Label
         mnuChartChartLabelProperties.Enabled = False
         If mvarAllowConfiguration Then
            With mvarGraphText
               If .Visible Then 'GraphSystem
                  If (X >= (.X + .OffsetX)) And (X <= (.X + .Width + .OffsetX)) And (Y >= (.Y + .OffsetY)) And (Y <= (.Y + .Height + .OffsetY)) Then 'GraphSystem
                     mnuChartChartLabelProperties.Enabled = True
                  End If
               End If
            End With
         End If
         mnuChartChartLabelProperties.Visible = mnuChartChartLabelProperties.Enabled
         
         'Check if over legend
         mnuChartLegendProperties.Enabled = False
         If mvarAllowConfiguration Then
            With mvarGraphLegend
               If .Visible Then 'GraphSystem
                  If (X >= (.X + .OffsetX)) And (X <= (.X + .Width + .OffsetX)) And (Y >= (.Y + .OffsetY)) And (Y <= (.Y + .Height + .OffsetY)) Then 'GraphSystem
                     mnuChartLegendProperties.Enabled = True
                  End If
               End If
            End With
         End If
         mnuChartLegendProperties.Visible = mnuChartLegendProperties.Enabled
         
         'Over point
         mnuChartActualSeriesProperties.Enabled = False
         If mvarAllowConfiguration Then
            If Not (m_oGotPoint Is Nothing) Then
               'm_GotPointSeriesNo
               If Not mvarSeries(m_GotPointSeriesNo).SpecialSeries Then
                  mnuChartActualSeriesProperties.Enabled = True
               End If
            End If
         End If
         mnuChartActualSeriesProperties.Visible = mnuChartActualSeriesProperties.Enabled
         
FinishCheck:
         On Error GoTo err_handler
         
         bShowMenu = True
         PopupMenu mnuChart, vbPopupMenuRightButton ', DefaultMenu:=mnuChartProperties
      End If
   End If
   
   If mvarAllowDynamicSelection Then
      If Button = vbLeftButton Then
         If Not bMovingObject Then
            If (Not bGroupSelectionTool) And (Not bGradientTool) And (Not bZooming) And (Not bPickLine) And (Not bLineTool_Hz) And (Not bTextTool) Then
               If Not m_bOverPoint Then
                  bManSelectionTool = True
                  sScaleXMin = X
                  sScaleYMin = Y
                  bZooming = True
                  sZoomX = -99999   'Initialise
                  picGraph.MousePointer = vbCrosshair
   
               End If
            End If
            
         End If
      End If
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".picGraph_MouseDown()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub picGraph_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim iOldDrawMode As Integer
Dim iOldDrawStyle As Integer
Dim sMouseX As Double
Dim sMouseY As Double
Dim oTrend As CTrend
Dim oLineObj As CLineObj
Dim sMoveOffX As Double
Dim sMoveOffY As Double

Dim lbBrush As LOGBRUSH
Dim hbrush As Long, hbrushOld As Long
Dim hPen As Long, hPenOld As Long
Dim hROP As Long

Dim sng_MidX As Double, sng_MidY As Double
Dim xArr() As Double, yArr() As Double
Dim xArrSI() As Double, yArrSI() As Double
Dim sSlope As Double, sYSection As Double
Dim sSlopeSI As Double, sYSectionSI As Double

ReDim xArr(1)
ReDim yArr(1)
ReDim xArrSI(1)
ReDim yArrSI(1)

Dim bMouseInTrackingRange As Boolean
Dim sToolTip As String
Dim sToolTipX As String
Dim sToolTipY As String
Dim oSeries As CSeries
Dim xCor As Double, yCor As Double
Dim XCorMin As Double, XCorMax As Double
Dim YCorMin As Double, YCorMax As Double
Dim X1 As Double, Y1 As Double
Dim sng_Len As Double
Dim oPoint As CSeriesPoint
Dim sPointFactor As Double
Dim dblVar As Double
Dim dblDist As Double
Dim dblIntersectX As Double
Dim dblIntersectY As Double
Dim dblTempX As Double
Dim dblTempY As Double

   On Error GoTo err_handler
'x   StatusBar1.Panels("pnlX").Text = "X=" & Format((X - sOffsetX) / sFactorX, sXFormat)
'x   StatusBar1.Panels("pnlY").Text = "Y=" & Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
   
   If Not mvarXAxis.LogScale Then
      If sFactorX <> 0 Then
         'xCor = Format((X - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
         xCor = (X - sOffsetX) / sFactorX - sng_XDiff
      Else
         'xCor = Format((X - sOffsetX) - sng_XDiff, sXFormat)
         xCor = (X - sOffsetX) - sng_XDiff
      End If
   Else
      xCor = X
      If X > 0 Then
         xCor = Log(xCor * 10) / Log(xCor)
      Else
         xCor = 0
      End If
      If sFactorX <> 0 Then
         'xCor = Format((xCor - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
         xCor = (xCor - sOffsetX) / sFactorX - sng_XDiff
      Else
         'xCor = Format((xCor - sOffsetX) - sng_XDiff, sXFormat)
         xCor = (xCor - sOffsetX) - sng_XDiff
      End If
      
   End If
   
   If Not mvarYAxis.Reverse Then
      If sFactorY <> 0 Then
         'yCor = Format((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff, sYFormat)
         yCor = (objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff
      Else
         'yCor = Format((picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff, sYFormat)
         yCor = (picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff
      End If
   Else
      If sFactorY <> 0 Then
         'yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
         yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
      Else
         'yCor = Format((Y - sOffsetY) - sng_YDiff, sYFormat)
         yCor = (Y - sOffsetY) - sng_YDiff
      End If
   End If
   
   
   If bZooming Then
'TT      picGraph.ToolTipText = ""
      If Not (TTip Is Nothing) Then
         TTip.Destroy
         Set TTip = Nothing
      End If
      
      iOldDrawMode = picGraph.DrawMode
      iOldDrawStyle = picGraph.DrawStyle
      
      picGraph.DrawMode = vbNotXorPen
      picGraph.DrawStyle = vbDot
      
      'Clear old box
      If sZoomX <> -99999 Then
         picGraph.Line (sScaleXMin, sScaleYMin)-(sZoomX, sZoomY), vbRed, B
      End If
      
      'Draw new box
      sZoomX = X
      sZoomY = Y
      
      picGraph.Line (sScaleXMin, sScaleYMin)-(sZoomX, sZoomY), vbRed, B
      
      picGraph.DrawMode = iOldDrawMode
      picGraph.DrawStyle = iOldDrawStyle
   End If

   If bMovingObject Then
      hROP = SetROP2(objGraph.hdc, R2_NOTXORPEN)
      
      If TypeName(oMoveObject) = "CSeriesPoint" Then
         hPen = CreatePen(PS_SOLID, 1, vbBlack)
      Else
         hPen = CreatePen(PS_DOT, 1, vbBlack)
      End If
      lbBrush.lbStyle = BS_HOLLOW
      hbrush = CreateBrushIndirect(lbBrush)
      
      hPenOld = SelectObject(objGraph.hdc, hPen)
      hbrushOld = SelectObject(objGraph.hdc, hbrush)
      
      'Erase old object
      If (TypeName(oMoveObject) = "CText") Or (TypeName(oMoveObject) = "CLegend") Then
         'RoundRect objGraph.hdc, (oMoveObject.X + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Y + sMoveOldY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.Width + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.Height + sMoveOldY) / sTwipsPerPixelY, 10, 10
         RoundRect objGraph.hdc, (oMoveObject.X + oMoveObject.OffsetX + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.OffsetY + sMoveOldY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.OffsetX + oMoveObject.Width + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.OffsetY + oMoveObject.Height + sMoveOldY) / sTwipsPerPixelY, 10, 10
      ElseIf (TypeName(oMoveObject) = "CGraphLabel") Then
         RoundRect objGraph.hdc, (oMoveObject.Leftx + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Top + sMoveOldY) / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height + sMoveOldY) / sTwipsPerPixelY, 0, 0
      ElseIf (TypeName(oMoveObject) = "CTextObj") Then
         RoundRect objGraph.hdc, (oMoveObject.Leftx + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Top + sMoveOldY) / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height + sMoveOldY) / sTwipsPerPixelY, 0, 0
      ElseIf (TypeName(oMoveObject) = "CSeriesPoint") Then
         RoundRect objGraph.hdc, (m_PtScreenX + sMoveOldX) / sTwipsPerPixelX, (m_PtScreenY + sMoveOldY) / sTwipsPerPixelY, (m_PtScreenX + 7 * sTwipsPerPixelX + sMoveOldX) / sTwipsPerPixelX, (m_PtScreenY + 7 * sTwipsPerPixelY + sMoveOldY) / sTwipsPerPixelY, 0, 0
      ElseIf (TypeName(oMoveObject) = "CTrend") Or (TypeName(oMoveObject) = "CLineObj") Then  'TrendCaption/LineLabel
         RoundRect objGraph.hdc, (oMoveObject.CaptionX + oMoveObject.CaptionOffsetX + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.CaptionY + oMoveObject.CaptionOffsetY + sMoveOldY) / sTwipsPerPixelY, (oMoveObject.CaptionX + oMoveObject.CaptionOffsetX + oMoveObject.CaptionWidth + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.CaptionY + oMoveObject.CaptionOffsetY + oMoveObject.CaptionHeight + sMoveOldY) / sTwipsPerPixelY, 0, 0
      End If
      'Draw new object
      sMoveOffY = Y - sMoveStartY
      If ((TypeName(oMoveObject) <> "CGraphLabel")) Then 'Or (TypeName(oMoveObject) <> "CTrend")) Then
         sMoveOffX = X - sMoveStartX
      Else
         If (oMoveObject.Parent.LabelHorizontalPos = hPositionNone) Or (oMoveObject.Parent.LabelHorizontalPos = hPositionOffsetLeft) Then
            sMoveOffX = X - sMoveStartX
         End If
      End If
      sMoveOldX = sMoveOffX
      sMoveOldY = sMoveOffY
      
      If (TypeName(oMoveObject) = "CText") Or (TypeName(oMoveObject) = "CLegend") Then
         'RoundRect objGraph.hdc, (oMoveObject.X + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Y + sMoveOffY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.Width + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.Height + sMoveOffY) / sTwipsPerPixelY, 10, 10
         RoundRect objGraph.hdc, (oMoveObject.X + oMoveObject.OffsetX + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.OffsetY + sMoveOffY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.OffsetX + oMoveObject.Width + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.OffsetY + oMoveObject.Height + sMoveOffY) / sTwipsPerPixelY, 10, 10
      ElseIf (TypeName(oMoveObject) = "CGraphLabel") Then
         RoundRect objGraph.hdc, (oMoveObject.Leftx + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Top + sMoveOffY) / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height + sMoveOffY) / sTwipsPerPixelY, 0, 0
      ElseIf (TypeName(oMoveObject) = "CTextObj") Then
         RoundRect objGraph.hdc, (oMoveObject.Leftx + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Top + sMoveOffY) / sTwipsPerPixelY, (oMoveObject.Leftx + oMoveObject.Wide + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Top + oMoveObject.Height + sMoveOffY) / sTwipsPerPixelY, 0, 0
      ElseIf (TypeName(oMoveObject) = "CSeriesPoint") Then
         RoundRect objGraph.hdc, (m_PtScreenX + sMoveOffX) / sTwipsPerPixelX, (m_PtScreenY + sMoveOffY) / sTwipsPerPixelY, (m_PtScreenX + 7 * sTwipsPerPixelX + sMoveOffX) / sTwipsPerPixelX, (m_PtScreenY + 7 * sTwipsPerPixelY + sMoveOffY) / sTwipsPerPixelY, 0, 0
      ElseIf (TypeName(oMoveObject) = "CTrend") Or (TypeName(oMoveObject) = "CLineObj") Then  'TrendCaption
         RoundRect objGraph.hdc, (oMoveObject.CaptionX + oMoveObject.CaptionOffsetX + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.CaptionY + oMoveObject.CaptionOffsetY + sMoveOffY) / sTwipsPerPixelY, (oMoveObject.CaptionX + oMoveObject.CaptionOffsetX + oMoveObject.CaptionWidth + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.CaptionY + oMoveObject.CaptionOffsetY + oMoveObject.CaptionHeight + sMoveOffY) / sTwipsPerPixelY, 0, 0
      End If
      
      'Clean up
      SelectObject objGraph.hdc, hPenOld
      SelectObject objGraph.hdc, hbrushOld
      DeleteObject hPen
      DeleteObject hbrush
      
      hROP = SetROP2(objGraph.hdc, hROP)
      
      objGraph.Refresh
      
      Exit Sub
   End If
   
   
   If bPickLine Then
'TT      picGraph.ToolTipText = ""
      
      If Button <> 0 Then
         If Not (TTip Is Nothing) Then
            TTip.Destroy
            Set TTip = Nothing
         End If
      End If
      
      If Button = vbLeftButton Then
        'If bPickMovingPoint Then
        'Else
         bPickMoving = True
         
         iOldDrawMode = picGraph.DrawMode
         iOldDrawStyle = picGraph.DrawStyle
         
         If iPickTrend <> 0 Then
            Set oTrend = mvarTrends(iPickTrend)
            With oTrend
                DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size
            End With
         Else
            If iPickLineObj <> 0 Then
               Set oLineObj = mvarLineObjects(iPickLineObj)
               With oLineObj
                  DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size
               End With
            End If
         End If
         picGraph.DrawMode = vbNotXorPen
         'picGraph.DrawStyle = vbDot
                                             
         'picGraph.
         'Erase old line
         Set oTrend = Nothing
         Set oLineObj = Nothing
         
         On Error Resume Next
         Set oTrend = mvarTrends("xxGradxx")
         Set oLineObj = mvarLineObjects("xxGradxx")

         If mvarTrends(iPickTrend).KeepWithData = True And mvarTrends(iPickTrend).LinearRegressionLine = False Then
             oTrend.KeepWithData = True
         End If

         On Error GoTo err_handler
         
         If Not (oTrend Is Nothing) Then
            With oTrend
             
               DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size
               DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
               DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            
               'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
               'If mvarXAxis.LogScale = True Then
               '   'sng_MidY = Log(sng_MidX) * 8.493068 + 125.9045
               '   sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (picGraph.TextHeight(.Caption) / 2)
               'Else
               '   'sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
               '   sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (picGraph.TextHeight(.Caption) / 2)
               'End If
               'sng_MidX = sng_MidX * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)'
   
               'picGraph.CurrentX = sng_MidX
               'picGraph.CurrentY = sng_MidY
               'picGraph.ForeColor = .Color
               'picGraph.Print .Caption
            End With
         Else
            With oLineObj
               DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size
               DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
               DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            End With
         End If
'sMouseX = Format((X - sOffsetX) / sFactorX, sXFormat)
'sMouseY = Format((Y - sOffsetY) / sFactorY, sYFormat) '- sng_YDiff, sYFormat)
sMouseX = (X - sOffsetX) / sFactorX
sMouseY = (Y - sOffsetY) / sFactorY
         
     '    ASeries.SeriesPoints(1).x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.SeriesPoints(1).X = ASeries.SeriesPoints(1).X + sMouseX - sMoveStartX
'         ASeries.SeriesPoints(1).Y = ASeries.SeriesPoints(1).Y + sMouseY - sMoveStartY 'Format((y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
'     '    ASeries.SeriesPoints(2).x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.SeriesPoints(2).X = ASeries.SeriesPoints(2).X + sMouseX - sMoveStartX
'         ASeries.SeriesPoints(2).Y = ASeries.SeriesPoints(2).Y + sMouseY - sMoveStartY 'Format((y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
     
'         ASeries.TrendA.x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.TrendA.y = Format((y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'         ASeries.TrendB.x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.TrendB.y = Format((y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)

'Debug.Print "TrendA.x:" & ASeries.TrendA.x & " X:" & sMouseX & " StartX:" & sMoveStartX & " TrendA.X:" & ASeries.TrendA.x
             
         If Not (oTrend Is Nothing) Then
            If oTrend.KeepWithData = False Then
            With oTrend
                              
   '            dblVar = DistanceToLine(.PointA.X, .PointA.Y, .PointB.X, .PointB.Y, xCor, yCor, dblDist, dblIntersectX, dblIntersectY)
   '            If dblVar <> 0 Then
   '               Debug.Print dblDist, dblIntersectX, dblIntersectY
   '            End If
               
               If bPickMovingPointA Then
                  If Not oTrend.LinearRegressionLine Then
                     .PointA.X = .PointA.X + sMouseX - sMoveStartX
                     .PointA.Y = .PointA.Y + sMouseY - sMoveStartY
                  Else
                     dblTempX = .PointA.X + sMouseX - sMoveStartX
                     dblTempY = .PointA.Y + sMouseY - sMoveStartY
                     
                     dblTempY = dblTempX * .Slope + .YSection
                     
                     .PointA.X = dblTempX '.PointA.X + sMouseX - sMoveStartX
                     .PointA.Y = dblTempY '.PointA.Y + sMouseY - sMoveStartY
                     
                  End If
               ElseIf bPickMovingPointB Then
                  If Not oTrend.LinearRegressionLine Then
                     .PointB.X = .PointB.X + sMouseX - sMoveStartX
                     .PointB.Y = .PointB.Y + sMouseY - sMoveStartY
                  Else
   '                  Dim dblTempX As Double
   '                  Dim dblTempY As Double
                     
                     dblTempX = .PointB.X + sMouseX - sMoveStartX
                     dblTempY = .PointB.Y + sMouseY - sMoveStartY
                     
                     dblTempY = dblTempX * .Slope + .YSection
                     
                     .PointB.X = dblTempX '.PointA.X + sMouseX - sMoveStartX
                     .PointB.Y = dblTempY '.PointA.Y + sMouseY - sMoveStartY
                     
                  End If
               Else
                  If Not oTrend.LinearRegressionLine Then
                     .PointA.X = .PointA.X + sMouseX - sMoveStartX
                     .PointA.Y = .PointA.Y + sMouseY - sMoveStartY
                     .PointB.X = .PointB.X + sMouseX - sMoveStartX
                     .PointB.Y = .PointB.Y + sMouseY - sMoveStartY
                  End If
               End If
            
'            End If
            End With
            End If
            
         Else
            With oLineObj
               
   '            dblVar = DistanceToLine(.PointA.X, .PointA.Y, .PointB.X, .PointB.Y, xCor, yCor, dblDist, dblIntersectX, dblIntersectY)
   '            If dblVar <> 0 Then
   '               Debug.Print dblDist, dblIntersectX, dblIntersectY
   '            End If
               
               If bPickMovingPointA Then
                  'If Not oTrend.LinearRegressionLine Then
                     .PointA.X = .PointA.X + sMouseX - sMoveStartX
                     '.PointA.Y = .PointA.Y + sMouseY - sMoveStartY
                  'Else
                  '
                  '   dblTempX = .PointA.X + sMouseX - sMoveStartX
                  '   dblTempY = .PointA.Y + sMouseY - sMoveStartY
                  '
                  '   dblTempY = dblTempX * .Slope + .YSection
                  '
                  '   .PointA.X = dblTempX '.PointA.X + sMouseX - sMoveStartX
                  '   .PointA.Y = dblTempY '.PointA.Y + sMouseY - sMoveStartY
                  '
                  'End If
                  
               ElseIf bPickMovingPointB Then
                  'If Not oTrend.LinearRegressionLine Then
                     .PointB.X = .PointB.X + sMouseX - sMoveStartX
                  '   .PointB.Y = .PointB.Y + sMouseY - sMoveStartY
                  'Else
   '              '    Dim dblTempX As Double
   '              '    Dim dblTempY As Double
                  '
                  '   dblTempX = .PointB.X + sMouseX - sMoveStartX
                  '   dblTempY = .PointB.Y + sMouseY - sMoveStartY
                  '
                  '   dblTempY = dblTempX * .Slope + .YSection
                  '
                  '   .PointB.X = dblTempX '.PointA.X + sMouseX - sMoveStartX
                  '   .PointB.Y = dblTempY '.PointA.Y + sMouseY - sMoveStartY
                  '
                  'End If
               Else
                  'If Not oTrend.LinearRegressionLine Then
                     .PointA.X = .PointA.X + sMouseX - sMoveStartX
                     .PointA.Y = .PointA.Y + sMouseY - sMoveStartY
                     .PointB.X = .PointB.X + sMouseX - sMoveStartX
                     .PointB.Y = .PointB.Y + sMouseY - sMoveStartY
                  'End If
               End If
            End With
         End If
                                    
         If Not (oTrend Is Nothing) Then
            If mvarTrendLabelContents = tlGradient Then
               xArr(0) = oTrend.PointA.X '(sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
               yArr(0) = oTrend.PointA.Y '(sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
               xArr(1) = oTrend.PointB.X '(sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
               yArr(1) = oTrend.PointB.Y '(sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
         
               xArrSI(0) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", oTrend.PointA.X) '(sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
               xArrSI(1) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", oTrend.PointB.X) '(sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
               yArrSI(0) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oTrend.PointA.Y) '(sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
               yArrSI(1) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oTrend.PointB.Y) '(sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
         
               LinRegsngArr xArr, yArr, sSlope, sYSection
               LinRegsngArr xArrSI, yArrSI, sSlopeSI, sYSectionSI
               
               If sSlope <> 0 Then
                  'sSlope = Format((1 / sSlope), "0.000")
                  sSlope = 1 / sSlope
               'Else
                  'sSlope = Format(0, "0.000")
               End If
               
               If sSlopeSI <> 0 Then
                  sSlopeSI = 1 / sSlopeSI
               End If
               
               sSlopeSI = m_CU.getX("Wireline_Pressure_Gradient_Table", "Gradient", sSlopeSI)
               oTrend.Gradient = sSlopeSI
               oTrend.Caption = Trim$(Format(sSlopeSI, "0.000") & " " & mvarTrendLabelUnits)
            End If
         End If
         'ASeries.TrendA.y = ASeries.TrendA.y + Format((y - sOffsetY) / sFactorY, sYFormat) - Format((sMoveStartY - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'         ASeries.TrendB.x = ASeries.TrendB.x + Format((x - sMoveStartX) / sFactorX, sXFormat)
         'ASeries.TrendB.y = ASeries.TrendB.y + Format((y - sOffsetY) / sFactorY, sYFormat) - Format((sMoveStartY - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
         'ReDrawIt
         'DrawLine ASeries.TrendA.x, ASeries.TrendA.y, ASeries.TrendB.x, ASeries.TrendB.y, ASeries.TrendlineColor, ASeries.TrendlineSize
         
         'Draw new line
         If Not (oTrend Is Nothing) Then
            If oTrend.KeepWithData = False Then
            With oTrend
               DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size
               DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
               DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            
   ''''''''''''''
   '            DrawLine srcX + sng_XDiff, srcY + sng_YDiff, dstX + sng_XDiff, dstY + sng_YDiff, .Color, .Size, .LineStyle
               
   '               dstDevice.FontName = .Font.FontName
   '               dstDevice.ForeColor = .Font.Color
   '               dstDevice.FontBold = .Font.Bold
   '               dstDevice.FontItalic = .Font.Italic
   '               dstDevice.FontStrikethru = .Font.Strikethru
   '               dstDevice.FontUnderline = .Font.Underline
   '               dstDevice.FontSize = .Font.Size
                  
                  'sng_MidX = ((.PointA.X + 0.5 * (.PointB.X - .PointA.X))) + sng_XDiff * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
                  'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
                  sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
                  If mvarXAxis.LogScale = True Then
                     'sng_MidY = Log(sng_MidX) * 8.493068 + 125.9045
                     sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (picGraph.TextHeight(.Caption) / 2)
                  Else
                     'sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
                     sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (picGraph.TextHeight(.Caption) / 2)
                  End If
                  sng_MidX = sng_MidX * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
   
                  picGraph.CurrentX = sng_MidX
                  picGraph.CurrentY = sng_MidY
                  picGraph.ForeColor = .Color
                  If Not oTrend.LinearRegressionLine Then
                     lblTrend(0).Caption = .Caption
                     lblTrend(0).Move sng_MidX, sng_MidY
                     lblTrend(0).Visible = True
                     lblTrend(0).ForeColor = .Font.Color
                     lblTrend(0).FontName = .Font.FontName
                     lblTrend(0).FontSize = .Font.Size
                     lblTrend(0).FontBold = .Font.Bold
                     lblTrend(0).FontItalic = .Font.Italic
                     lblTrend(0).FontStrikethru = .Font.Strikethru
                     lblTrend(0).FontUnderline = .Font.Underline
                  End If
                  'picGraph.Print .Caption
   ''''''''''''''
            End With
            End If
         Else
            With oLineObj
               DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size
               DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
               DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            
   ''''''''''''''
   '            DrawLine srcX + sng_XDiff, srcY + sng_YDiff, dstX + sng_XDiff, dstY + sng_YDiff, .Color, .Size, .LineStyle
               
   '               dstDevice.FontName = .Font.FontName
   '               dstDevice.ForeColor = .Font.Color
   '               dstDevice.FontBold = .Font.Bold
   '               dstDevice.FontItalic = .Font.Italic
   '               dstDevice.FontStrikethru = .Font.Strikethru
   '               dstDevice.FontUnderline = .Font.Underline
   '               dstDevice.FontSize = .Font.Size
                  
                  'sng_MidX = ((.PointA.X + 0.5 * (.PointB.X - .PointA.X))) + sng_XDiff * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
                  'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
''                  sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
''                  If mvarXAxis.LogScale = True Then
''                     'sng_MidY = Log(sng_MidX) * 8.493068 + 125.9045
''                     sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (picGraph.TextHeight(.Caption) / 2)
''                  Else
''                     'sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
''                     sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (picGraph.TextHeight(.Caption) / 2)
''                  End If
''                  sng_MidX = sng_MidX * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
''
''                  picGraph.CurrentX = sng_MidX
''                  picGraph.CurrentY = sng_MidY
''                  picGraph.ForeColor = .Color
''                  lblTrend(0).Caption = .Caption
''                  lblTrend(0).Move sng_MidX, sng_MidY
''                  lblTrend(0).Visible = True
''                  lblTrend(0).ForeColor = .Font.Color
''                  lblTrend(0).FontName = .Font.FontName
''                  lblTrend(0).FontSize = .Font.Size
''                  lblTrend(0).FontBold = .Font.Bold
''                  lblTrend(0).FontItalic = .Font.Italic
''                  lblTrend(0).FontStrikethru = .Font.Strikethru
''                  lblTrend(0).FontUnderline = .Font.Underline
                  'picGraph.Print .Caption
   ''''''''''''''
            End With
         End If
         
         sMoveStartX = sMouseX
         sMoveStartY = sMouseY

         'Restore drawing mode/style
         picGraph.DrawMode = iOldDrawMode
         picGraph.DrawStyle = iOldDrawStyle

     '    Picture1.CurrentX = (oTrend.PointA.X + 0.5 * (oTrend.PointB.X - oTrend.PointA.X)) * sFactorX + sOffsetX + (Screen.TwipsPerPixelX * 10)
     '    Picture1.CurrentY = (oTrend.PointA.Y + 0.5 * (oTrend.PointB.Y - oTrend.PointA.Y)) * sFactorY + sOffsetY - (lblTrend(0).Height / 2)
     '    lblTrend(0).Move Picture1.CurrentX, Picture1.CurrentY
         'lblTrend(0).Caption = "MidPoint"
        'End If
      End If
   End If

   If bDrawingGradient Or bDrawingLine Then
'TT      picGraph.ToolTipText = ""
      If Not (TTip Is Nothing) Then
         TTip.Destroy
         Set TTip = Nothing
      End If
      
      iOldDrawMode = picGraph.DrawMode
      iOldDrawStyle = picGraph.DrawStyle
      
      picGraph.DrawMode = vbNotXorPen
      picGraph.DrawStyle = vbDot
      
      'Clear old box
      'If sZoomX <> -99999 Then
         If bLineTool_Hz Then
            picGraph.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY1), vbRed
            picGraph.DrawStyle = vbSolid
            picGraph.Line (sGradientX2 - (sTwipsPerPixelX * 3), sGradientY1)-(sGradientX2 + (sTwipsPerPixelX * 3), sGradientY1), vbRed
            picGraph.Line (sGradientX2, sGradientY1 - (sTwipsPerPixelY * 3))-(sGradientX2, sGradientY1 + (sTwipsPerPixelY * 3)), vbRed
            picGraph.DrawStyle = vbDot
         Else
            picGraph.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY2), vbRed
         End If
      'End If
      
      'Draw new box
      sGradientX2 = X
      sGradientY2 = Y
      
      If bLineTool_Hz Then
         picGraph.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY1), vbRed
         picGraph.DrawStyle = vbSolid
         picGraph.Line (sGradientX2 - (sTwipsPerPixelX * 3), sGradientY1)-(sGradientX2 + (sTwipsPerPixelX * 3), sGradientY1), vbRed
         picGraph.Line (sGradientX2, sGradientY1 - (sTwipsPerPixelY * 3))-(sGradientX2, sGradientY1 + (sTwipsPerPixelY * 3)), vbRed
         picGraph.DrawStyle = vbDot
      Else
         picGraph.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY2), vbRed
      End If
'x   StatusBar1.Panels("pnlX").Text = "X=" & Format((X - sOffsetX) / sFactorX, sXFormat)
'x   StatusBar1.Panels("pnlY").Text = "Y=" & Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
      

'      If bDrawingGradient Then
'         xArr(0) = (sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
'         yArr(0) = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
'         xArr(1) = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
'         yArr(1) = (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
'
'         LinRegsngArr xArr, yArr, sSlope, sYSection
'      End If
      
'x      StatusBar1.Panels("pnlGradient").Text = "Slope=" & (1 / sSlope)
      
      picGraph.DrawMode = iOldDrawMode
      picGraph.DrawStyle = iOldDrawStyle
   End If

   'Just moving Around
   '===================
         

   m_bOverPoint = False
   
   
   bMouseInTrackingRange = False
   
   
   'Track Scanning
   '===============
   If X >= mvarGraphLeft And X <= mvarGraphRight Then
      If Y >= mvarGraphTop And Y <= mvarGraphBottom Then
'         If mvarEnableTracking Then
'            picGraph.MousePointer = vbCrosshair
'         End If
         bMouseInTrackingRange = True
         RaiseEvent Tracking(xCor, yCor)

         If mvarEnableTrackScanning Then
         
            iOldDrawMode = picGraph.DrawMode
            iOldDrawStyle = picGraph.DrawStyle
            
            picGraph.DrawMode = vbNotXorPen
            picGraph.DrawStyle = vbDot
                     
            'Erase old lines
            If bTrackingLineShown Then
               DrawLine sTrackingXCor + sng_XDiff, mvarYAxis.Min + sng_YDiff, sTrackingXCor + sng_XDiff, mvarYAxis.Max + sng_YDiff, &H808080, 1, vbDot
               DrawLine mvarXAxis.Min + sng_XDiff, sTrackingYCor + sng_YDiff, mvarXAxis.Max + sng_XDiff, sTrackingYCor + sng_YDiff, &H808080, 1, vbDot
            End If
            
            picGraph.DrawMode = iOldDrawMode
            picGraph.DrawStyle = iOldDrawStyle
            
'            'Draw new lines
'            DrawLine xCor, mvarYAxis.Min, xCor, mvarYAxis.Max, &H808080, 1, vbDot
'            DrawLine mvarXAxis.Min, yCor, mvarXAxis.Max, yCor, &H808080, 1, vbDot
'            bTrackingLineShown = True
            
Dim oTrackPoint As CSeriesPoint
Dim lPointNo As Long
Dim bFoundPoint As Boolean

'If Not bZooming Then

            If mvarSeries.Count > 0 Then
               
'               lPointNo = 0
'               For Each oTrackPoint In mvarSeries(1).SeriesPoints
'                  lPointNo = lPointNo + 1
'                  If oTrackPoint.Y > yCor Then
'                     bFoundPoint = True
'                     Exit For
'                  End If
'               Next
               
Dim lLowBound As Long
Dim lHiBound As Long
Dim lMiddle As Long
Dim lHits As Long
Dim lnPoints As Long

               lHits = 0
               With mvarSeries(1)
                  lnPoints = .SeriesPoints.Count
                  If lnPoints > 0 Then 'mvarSeries(1).SeriesPoints.Count > 0 Then
                     lLowBound = 1
                     lHiBound = lnPoints 'mvarSeries(1).SeriesPoints.Count
                     Do While lLowBound <= lHiBound
                        lHits = lHits + 1
                        lMiddle = (lLowBound + lHiBound) / 2
                        
                        If yCor = .SeriesPoints(lMiddle).Y Then
                           lPointNo = lMiddle
                           bFoundPoint = True
                           Exit Do
                        End If
                        
                        If yCor < .SeriesPoints(lMiddle).Y Then
                           lHiBound = lMiddle - 1
                        Else
                           lLowBound = lMiddle + 1
                        End If
                     Loop
                     
                     If Not bFoundPoint Then
                        lPointNo = lMiddle
                        bFoundPoint = True
                     End If
                  End If
               End With
               
               If bFoundPoint Then
                  If lPointNo > 1 Then
                     If (yCor - mvarSeries(1).SeriesPoints(lPointNo - 1).Y) < (mvarSeries(1).SeriesPoints(lPointNo).Y - yCor) Then
                        lPointNo = lPointNo - 1
                     End If
                  End If
                  
                     If mvarTrackSeries Is Nothing Then
                        Set mvarTrackSeries = mvarSeries.Add("Tracking", "Tracking", "Tracking")
                        mvarTrackSeries.ShowInLegend = False
                        mvarTrackSeries.SeriesShape = stCircle
                        mvarTrackSeries.SeriesShapeSize = 2
                        mvarTrackSeries.SeriesShapeColor = vbGreen
                        With mvarSeries(1).SeriesPoints(lPointNo)
                           Set mvarTrackPoint = mvarTrackSeries.SeriesPoints.Add(.X, .Y, .Key)
                        End With
                     Else
                        If lTrackPoint <> lPointNo Then
                           With mvarSeries(1).SeriesPoints(lPointNo)
                              With mvarTrackPoint
                              
'                  iOldDrawMode = picGraph.DrawMode
'                  iOldDrawStyle = picGraph.DrawStyle
'                  picGraph.DrawMode = vbNotXorPen
'                  picGraph.DrawStyle = vbDot
'                                 DrawPoint .X, .Y, 2, vbGreen, stCircle
'                                  DrawPoint .X, .Y, 2, mvarChartBackColor, stCircle
'                  picGraph.DrawMode = iOldDrawMode
'                  picGraph.DrawStyle = iOldDrawStyle
                              End With
                              mvarTrackPoint.X = .X
                              mvarTrackPoint.Y = .Y
                              mvarTrackPoint.Key = .Key
                           End With
                        End If
                     End If
                  'End If
               End If
            
            End If
'End If
            sTrackingXCor = xCor
            sTrackingYCor = yCor
            
         
            If bFoundPoint Then
                  'objGraph.Refresh
                  'picGraph.Refresh
               'If lTrackPoint <> lPointNo Then
                  lTrackPoint = lPointNo
                  
'                  picGraph.DrawMode = iOldDrawMode
'                  picGraph.DrawStyle = iOldDrawStyle
'If Not bZooming Then
' If Not (bZoomTool Or bZooming Or bDrawingGradient Or bPickLine Or bMovingObject Or m_MovingPoint Or bGroupSelectionTool Or bDrawingLine) Then
 If Not (bZooming Or bDrawingGradient Or bPickLine Or bMovingObject Or m_MovingPoint Or bGroupSelectionTool Or bDrawingLine) Then
'                  With mvarTrackPoint
                   
'                  picGraph.DrawMode = vbCopyPen 'notXorPen
'                  picGraph.DrawStyle = vbDot
'                     DrawPoint .X, .Y, 2, vbGreen, stCircle
'                  picGraph.DrawMode = iOldDrawMode
'                  picGraph.DrawStyle = iOldDrawStyle
'                  End With
                  Refresh
End If
'                  picGraph.DrawMode = vbNotXorPen
'                  picGraph.DrawStyle = vbDot
               
               'End If
            End If
         
            
            iOldDrawMode = picGraph.DrawMode
            iOldDrawStyle = picGraph.DrawStyle
            
            picGraph.DrawMode = vbNotXorPen
            picGraph.DrawStyle = vbDot
         
            'Draw new lines
            DrawLine xCor + sng_XDiff, mvarYAxis.Min + sng_YDiff, xCor + sng_XDiff, mvarYAxis.Max + sng_YDiff, &H808080, 1, vbDot
            DrawLine mvarXAxis.Min + sng_XDiff, yCor + sng_YDiff, mvarXAxis.Max + sng_XDiff, yCor + sng_YDiff, &H808080, 1, vbDot
            
            '- (sPointFactor * Screen.TwipsPerPixelY)
            'DrawLine xCor, mvarYAxis.Min - (sPointFactor * Screen.TwipsPerPixelY), xCor, mvarYAxis.Max + (sPointFactor * Screen.TwipsPerPixelY), &H808080, 1, vbDot
            'DrawLine mvarXAxis.Min, yCor, mvarXAxis.Max, yCor, &H808080, 1, vbDot
            bTrackingLineShown = True
            
            picGraph.DrawMode = iOldDrawMode
            picGraph.DrawStyle = iOldDrawStyle
            
            'DrawPoint xCor, yCor, 1, vbRed, stCircle
         End If
'      Else
'         If mvarEnableTracking Then
'            picGraph.MousePointer = vbDefault
'         End If
      End If
'   Else
'      If mvarEnableTracking Then
'         picGraph.MousePointer = vbDefault
'      End If
   End If
   
   
'   If mvarEnableTracking And bMouseInTrackingRange Then
'      picGraph.MousePointer = vbCrosshair
'   Else
'      picGraph.MousePointer = vbDefault
'   End If
   
               'If Not mvarXAxis.LogScale Then
               '   dstDevice.CurrentX = APoint.X * sFactorX + sOffsetX + (sTwipsPerPixelX * 7)
               'Else
               '   sng_Temp = APoint.X
               '   If sng_Temp > 0 Then
               '      sng_Temp = Log(sng_Temp * 10) / Log(10)
               '   Else
               '      sng_Temp = 0
               '   End If
               '   dstDevice.CurrentX = sng_Temp * sFactorX + sOffsetX + (sTwipsPerPixelX * 7)
               'End If
      
               'sng_Temp = APoint.Y + sng_YDiff
               'If Not mvarYAxis.Reverse Then
               '   sng_Temp = objGraph.ScaleHeight - sMarginBottom - (sng_Temp * sFactorY) '+ sOffsetY
               'Else
               '   sng_Temp = sng_Temp * sFactorY + sOffsetY
               'End If
   
'Debug.Print "-----"
'Debug.Print xCor & "," & yCor
   
 'If Not (bZoomTool Or bZooming Or bDrawingGradient Or bPickLine Or bMovingObject Or m_MovingPoint Or bGroupSelectionTool Or bDrawingLine) Then
 If Not (bZoomTool Or bZooming Or bDrawingGradient Or bPickMoving Or bMovingObject Or m_MovingPoint Or bGroupSelectionTool Or bDrawingLine) Then
   m_GotPointSeriesNo = 0
   For Each oSeries In mvarSeries
      m_GotPointSeriesNo = m_GotPointSeriesNo + 1
    If oSeries.Visible And (Not oSeries.Deleted) Then
      'Reset scale for this series
      If mvarMultiScale And oSeries.ScaleMaxX <> 0 Then
         'sFactorX = (dstDevice.ScaleWidth - sOffsetX - sMarginRight) / (mvarXAxis.Max - XAxis.Min)
         sFactorX = 1
         On Error Resume Next
         If (oSeries.ScaleMaxX - oSeries.ScaleMinX) <> 0 Then
            sFactorX = (picGraph.ScaleWidth - sOffsetX - sMarginRight) / (oSeries.ScaleMaxX - oSeries.ScaleMinX)
         Else
            sFactorX = 1
         End If
         On Error GoTo err_handler
         'sng_XDiff = 0 - mvarXAxis.Min
         sng_XDiff = 0 - oSeries.ScaleMinX
      End If
      
      sPointFactor = oSeries.SeriesShapeSize ' / 2
      For Each oPoint In oSeries.SeriesPoints

         X1 = oPoint.X + oSeries.ShiftPressure
         Y1 = oPoint.Y + oSeries.ShiftDepth

         'xCor = (X - sOffsetX) / sFactorX - sng_XDiff
         'X1 = (xCorMin - sOffsetX) / sFactorX - sng_XDiff
         'X1 + sng_XDiff = (xCorMin - sOffsetX) / sFactorX
         '(X1 + sng_XDiff) * sFactorX = xCorMin - sOffsetX
         '(X1 + sng_XDiff) * sFactorX + soffsetx = xCorMin
         
         If Not mvarXAxis.LogScale Then
            If Not oSeries.ScaleXReverse Then
               XCorMin = (X1 + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
               XCorMax = (X1 + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
            Else
               XCorMin = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX - (sPointFactor * sTwipsPerPixelX)
               XCorMax = objGraph.ScaleWidth - sMarginRight - (X1 + sng_XDiff) * sFactorX + (sPointFactor * sTwipsPerPixelX)
            End If
         Else
            'xCor = X
            'DataPointX = MousePointX
            'X1 = xCorMin
            
            'If X > 0 Then
            '   xCor = Log(xCor * 10) / Log(xCor)
            'Else
            '   xCor = 0
            'End If
            'If sFactorX <> 0 Then
            '   'xCor = Format((xCor - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
            '   xCor = (xCor - sOffsetX) / sFactorX - sng_XDiff
            'Else
            '   'xCor = Format((xCor - sOffsetX) - sng_XDiff, sXFormat)
            '   xCor = (xCor - sOffsetX) - sng_XDiff
            'End If
         
            'xCor = (xCor - sOffsetX) / sFactorX - sng_XDiff
            'X1 = (X1 - sOffsetX) / sFactorX - sng_XDiff
            'X1 = (X1 + sng_XDiff) * sFactorX + sOffsetX
            'X1 = Log(X1 * 10) / Log(10)
            'X1 = Exp(X1 * Log(10) - log(10))
            
            
            'X1 = ((Exp(X1 * Log(10 -Log(10)) ) + sng_XDiff) * sFactorX + sOffsetX
            'If X1 <> 0 Then
               'xCorMin = (Exp(X1 * Log(10) - Log(10)) + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * Screen.TwipsPerPixelX)
               'xCorMax = (Exp(X1 * Log(10) - Log(10)) + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
               
               'xCorMin = (X1 + sng_XDiff) * sFactorX + sOffsetX - (sPointFactor * Screen.TwipsPerPixelX)
               'On Error Resume Next
               'Err.Clear
               'xCorMin = Exp(xCorMin * Log(10) - Log(10))
               'If Err.Number <> 0 Then
               '   xCorMin = 0
               'End If
               
               'xCorMin = (X1 - sOffsetX) / sFactorX - (sPointFactor * Screen.TwipsPerPixelX)
               'On Error Resume Next
               'Err.Clear
               'xCorMin = Exp(xCorMin * Log(10) - Log(10))
               'If Err.Number <> 0 Then
               '   xCorMin = 0
               'End If
               If X1 > 0 Then
                  XCorMin = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX - (sPointFactor * sTwipsPerPixelX)
               Else
                  XCorMin = sOffsetX - (sPointFactor * sTwipsPerPixelX)
               End If
               
               'xCorMax = (X1 + sng_XDiff) * sFactorX + sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
               'Err.Clear
               'xCorMax = Exp(xCorMax * Log(10) - Log(10))
               'If Err.Number <> 0 Then
               '   xCorMax = 0
               'End If
               
               If X1 > 0 Then
                  XCorMax = (Log(X1 * 10) / Log(10)) * sFactorX + sOffsetX + (sPointFactor * sTwipsPerPixelX)
               Else
                  XCorMax = sOffsetX + (sPointFactor * sTwipsPerPixelX)
               End If
               
               On Error GoTo err_handler
            'Else
            '   xCorMin = sng_XDiff * sFactorX + sOffsetX - (sPointFactor * Screen.TwipsPerPixelX)
            '   xCorMax = sng_XDiff * sFactorX + sOffsetX + (sPointFactor * Screen.TwipsPerPixelX)
            'End If
         End If

         'yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
         'yCor = (Y1 - sOffsetY) / sFactorY - sng_YDiff
         If Not mvarYAxis.Reverse Then
            'yCor = (objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff
            'Y1 = (objGraph.ScaleHeight - sMarginBottom - yCorMin) / sFactorY - sng_YDiff
            'Y1 + sng_YDiff = (objGraph.ScaleHeight - sMarginBottom - yCorMin) / sFactorY
            '(Y1 + sng_YDiff) * sFactorY = objGraph.ScaleHeight - sMarginBottom - yCorMin
            '-(Y1 + sng_YDiff) * sFactorY = -objGraph.ScaleHeight + sMarginBottom + yCorMin
            'objGraph.ScaleHeight -sMarginBottom -(Y1 + sng_YDiff) * sFactorY =  yCorMin
            'yCorMin=objGraph.ScaleHeight -sMarginBottom -(Y1 + sng_YDiff) * sFactorY
            
            'yCorMin = (((Y1 + sng_YDiff) * sFactorY) - objGraph.ScaleHeight + sMarginBottom) * -1 - (sPointFactor * Screen.TwipsPerPixelY)
            'yCorMax = (((Y1 + sng_YDiff) * sFactorY) - objGraph.ScaleHeight + sMarginBottom) * -1 + (sPointFactor * Screen.TwipsPerPixelY)
            YCorMin = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY - (sPointFactor * sTwipsPerPixelY)
            YCorMax = objGraph.ScaleHeight - sMarginBottom - (Y1 + sng_YDiff) * sFactorY + (sPointFactor * sTwipsPerPixelY)
            
         Else
            'yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
            YCorMin = (Y1 + sng_YDiff) * sFactorY + sOffsetY - (sPointFactor * sTwipsPerPixelY)
            YCorMax = (Y1 + sng_YDiff) * sFactorY + sOffsetY + (sPointFactor * sTwipsPerPixelY)
         End If
         
         If (X >= XCorMin) And (X <= XCorMax) Then
            If (Y >= YCorMin) And (Y <= YCorMax) Then
               m_bOverPoint = True
               
               'If oPoint.Key <> "" Then
                  Set m_oGotPoint = oPoint
                  m_oGotPointShiftDepth = oSeries.ShiftDepth
                  m_oGotPointShiftPressure = oSeries.ShiftPressure
                  If Not oSeries.Locked Then
                     m_bPointCanMove = True
                  Else
                     m_bPointCanMove = False
                  End If
               'End If
               
               'picGraph.ToolTipText = "X=" & Format(X1, sXFormat) & ",Y=" & Format(Y1, sYFormat)
               'picGraph.ToolTipText = "Found Point"
               'DoEvents
'tt               picGraph.ToolTipText ="X=" & X1 & ",Y=" & Y1
               'sToolTip = "X=" & Format$(X1, "0.000") & ",Y=" & Format$(Y1, "0.000") '& ", ID=" & oPoint.Key
               sToolTip = "" & oSeries.SeriesLabel & ": "
               sToolTipX = ""
               sToolTipY = ""
               
               If oSeries.XLabel <> "" Then
                  sToolTipX = oSeries.XLabel & "="
               End If
               sToolTipX = sToolTipX & Format$(X1, oSeries.XFormat)
               If oSeries.XUOM <> "" Then
                  sToolTipX = sToolTipX & " " & oSeries.XUOM
               End If
               
               If oSeries.YLabel <> "" Then
                  sToolTipY = sToolTipY & oSeries.YLabel & "="
               End If
               sToolTipY = sToolTipY & Format$(Y1, oSeries.YFormat)
               If oSeries.YUOM <> "" Then
                  sToolTipY = sToolTipY & " " & oSeries.YUOM
               End If
               
               If oSeries.TipOrderXY Then
                  sToolTip = sToolTip & sToolTipX & ", " & sToolTipY
               Else
                  sToolTip = sToolTip & sToolTipY & ", " & sToolTipX
               End If
               
'''               If Not (TTip Is Nothing) Then
'''                  If TTip.TipText <> sToolTip Then
'''                     TTip.Destroy
'''                     Set TTip = Nothing
'''                  End If
'''               End If
'''
'''               If TTip Is Nothing Then
'''                  Set TTip = New CTooltip
'''                  TTip.TipText = sToolTip
'''                  TTip.Create picGraph.hwnd
'''               End If
               'DoEvents
               Exit For
            End If
         End If

         'sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
         'If sng_Len < 10 Then
         '   bOverPoint = True
         '   picGraph.ToolTipText = "X=" & X1 & ",Y=" & Y1
         '   Exit For
         'End If
            
         'Exit For
            
      Next  'For Each oPoint In oSeries.SeriesPoints
      
      'Reset scale back to normal
      If mvarMultiScale And oSeries.ScaleMaxX <> 0 Then
         If (mvarXAxis.Max - XAxis.Min) <> 0 Then
            sFactorX = (picGraph.ScaleWidth - sOffsetX - sMarginRight) / (mvarXAxis.Max - XAxis.Min)
         Else
            sFactorX = 1
         End If
         sng_XDiff = 0 - mvarXAxis.Min
      End If
      
      'Exit For
      
      If m_bOverPoint Then Exit For
'            bPickMovingPointA = True
'
'            sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
'            sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'            StatusBar1.Panels("pnlMovePoint").Text = "MovePoint A"
'         Else
'            X1 = Trends(iPickTrend).PointB.X
'            Y1 = Trends(iPickTrend).PointB.Y
'
'            sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
'            'Debug.Print sng_Len
'            If sng_Len < 5 Then
'               sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
'               sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'            End If
'         End If
'      End If
    End If
   Next  'For Each oSeries In Series
 Else
   If Not (TTip Is Nothing) Then
      TTip.Destroy
      Set TTip = Nothing
   End If
 
 End If  'If Not (bZooming Or bDrawingGradient Or bPickLine Or bMovingObject) Then
 
'Debug.Print "======"

   If Not m_bOverPoint Then
      'picGraph.ToolTipText = "X=" & X1 & ",Y=" & Y1 & " (xCor,yCor):(" & xCor & "," & yCor & ")"
      'picGraph.ToolTipText = "(xCor,yCor):(" & xCor & "," & yCor & ")" & " (xCorMin,yCorMin):(" & xCorMin & "," & yCorMin & ")" & " (xCorMax,yCorMax):(" & xCorMax & "," & yCorMax & ")"
      'picGraph.ToolTipText = "(X,Y):(" & X & "," & Y & ")" & " (xCorMin,yCorMin):(" & xCorMin & "," & yCorMin & ")" & " (xCorMax,yCorMax):(" & xCorMax & "," & yCorMax & ")"
      Set m_oGotPoint = Nothing
      m_GotPointSeriesNo = -1
      
      If picGraph.MousePointer = vbCustom Then
         picGraph.MousePointer = vbDefault
'TT         If picGraph.ToolTipText <> "" Then
'TT            picGraph.ToolTipText = ""
'TT         End If
         If Not (TTip Is Nothing) Then
            TTip.Destroy
            Set TTip = Nothing
         End If
      End If
   Else
      'If picGraph.MousePointer <> vbCustom And picGraph.MousePointer = vbDefault Then
      If picGraph.MousePointer = vbDefault Then
         picGraph.MousePointer = vbCustom
         'picGraph.MouseIcon = LoadPicture(App.Path & "\H_POINT.CUR", , vbLPColor)
         picGraph.MouseIcon = LoadResPicture(101, vbResCursor)
'Debug.Print "Mouse"
'         sToolTip = picGraph.ToolTipText
'         picGraph.ToolTipText = ""
'         DoEvents
'         picGraph.ToolTipText = sToolTip
'         DoEvents
      End If
   
      DoEvents
      
      If Not (TTip Is Nothing) Then
         If TTip.TipText <> sToolTip Then
            TTip.Destroy
            Set TTip = Nothing
            'TTip.Hide
            'TTip.TipText = sToolTip
'Debug.Print "Destroy ToolTip"
         End If
         'TTip.Show
      End If
      
      If TTip Is Nothing Then
         Set TTip = New CTooltip
         TTip.TipText = sToolTip
         TTip.Create picGraph.hwnd  ' picGraph.hwnd
         TTip.Show
'Debug.Print "Create ToolTip"
      End If
   
   End If

exit_sub:
   Exit Sub

err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".picGraph_MouseMove()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   If bMovingObject Then
      bMovingObject = False
   End If
   Resume exit_sub
Resume
End Sub

Public Sub InitTools()
Attribute InitTools.VB_HelpID = 2606
   ClearTools
   iPickTrend = 0
   iPickLineObj = 0
   If Not (m_oGotPoint Is Nothing) Then
      Set m_oGotPoint = Nothing
   End If
   m_bOverPoint = False
   
   On Error Resume Next
   mvarTrends.Remove "xxGradxx"
End Sub

Private Function selectedPointCount() As Integer
    Dim intI As Integer
    Dim oPointA As CSeriesPoint
    intI = 0
    For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
        If Left(oPointA.Key, 1) = "P" Then
            intI = intI + 1
        End If
    Next
    
    selectedPointCount = intI
End Function

Public Sub SelectedPointRegression()
Attribute SelectedPointRegression.VB_HelpID = 2607
Dim oTrend As CTrend
Dim oPointA As CSeriesPoint
Dim oPointB As CSeriesPoint
Dim xArr() As Double, yArr() As Double
Dim dblSlope As Double, dblYSection As Double, dblRSquared As Double
Dim xArrSI() As Double, yArrSI() As Double
Dim dblSlopeSI As Double, dblYSectionSI As Double, dblRSquaredSI As Double

Dim sSlope As String
Dim sMoveOffX As Double
Dim sMoveOffY As Double
Dim sScaleXTemp As Double
Dim sScaleYTemp As Double
Dim iOldDrawMode As Integer
Dim iOldDrawStyle As Integer
Dim oSeries As CSeries

Dim iUnit As Integer
Dim sDiff As Double
Dim sMoveOffX_PointValue As Double
Dim sMoveOffY_PointValue As Double
Dim lVar As Long
Dim dblMinX As Double
Dim dblMaxX As Double
Dim dblY1 As Double
Dim dblY2 As Double
Dim dblVar As Double
Dim dblMinY As Double
Dim dblMaxY As Double
Dim lnSeriesPoints As Long

   On Error GoTo err_handler
   
   lnSeriesPoints = selectedPointCount() 'mvarSelectedPointsSeries.SeriesPoints.Count
   
   If lnSeriesPoints <= 1 Then
      Exit Sub
   End If
   
   lnSeriesPoints = lnSeriesPoints - 1
   ReDim xArr(lnSeriesPoints)
   ReDim yArr(lnSeriesPoints)
   ReDim xArrSI(lnSeriesPoints)
   ReDim yArrSI(lnSeriesPoints)
   
   lVar = 0
   For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
      If Left(oPointA.Key, 1) = "P" Then
      
      
          dblVar = oPointA.X
          xArr(lVar) = dblVar
          yArr(lVar) = oPointA.Y
          
          xArrSI(lVar) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", xArr(lVar))
          yArrSI(lVar) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", yArr(lVar))
        
          
          If lVar = 0 Then
             dblMinX = dblVar
             dblMaxX = dblMinX
             
             dblMinY = oPointA.Y
             dblMaxY = oPointA.Y
          Else
             If dblVar < dblMinX Then
                dblMinX = dblVar
                dblMinY = oPointA.Y
             End If
             If dblVar > dblMaxX Then
                dblMaxX = dblVar
                dblMaxY = oPointA.Y
             End If
             If dblVar = dblMaxX Then
                If dblMinY > oPointA.Y Then
                   dblMinY = oPointA.Y
                End If
                If dblMaxY < oPointA.Y Then
                   dblMaxY = oPointA.Y
                End If
             End If
          End If
          
          lVar = lVar + 1
      End If
   Next
         
   LinRegsngArr_RSQR xArr, yArr, dblSlope, dblYSection, dblRSquared
   LinRegsngArr_RSQR xArrSI, yArrSI, dblSlopeSI, dblYSectionSI, dblRSquaredSI
               
   If dblSlope <> 0 Then
      'sSlope = Format((1 / sngSlope), "0.000")
      sSlope = 1 / dblSlope
   'Else
   '   sSlope = Format(0, "0.000")
   End If
         
   If dblSlopeSI <> 0 Then
      dblSlopeSI = 1 / dblSlopeSI
   End If
   dblSlopeSI = m_CU.getX("Wireline_Pressure_Gradient_Table", "Gradient", dblSlopeSI)
         
   Set oPointA = New CSeriesPoint
   'If Left(oPointA.Key, 1) = "P" Then
        oPointA.X = dblMinX
        If dblSlope <> 0 Then
           oPointA.Y = dblMinX * dblSlope + dblYSection 'sGradient
        Else
           oPointA.Y = dblMinY + dblYSection  'sGradient
        End If
              
        If oPointA.Y > dblMinY Then
           oPointA.Y = dblMinY
           oPointA.X = dblMinY - dblYSection
           If dblSlope <> 0 Then
              oPointA.X = oPointA.X / dblSlope
           End If
        End If
   'End If
         
   Set oPointB = New CSeriesPoint
   'If Left(oPointB.Key, 1) = "P" Then
        oPointB.X = dblMaxX
        If dblSlope <> 0 Then
           oPointB.Y = dblMaxX * dblSlope + dblYSection 'sGradient
        Else
           oPointB.Y = dblMaxY + dblYSection  'sGradient
        End If
   'End If
   
         
'If oPointB.Y < dblMaxY Then
'   oPointB.Y = dblMaxY
'   oPointB.X = dblMaxY - dblYSection
'   If dblSlope <> 0 Then
'      oPointB.X = oPointB.X / dblSlope
'   End If
'End If
         
   'Set oTrend = mvarTrends.Add(oPointA, oPointB, True, CStr(dblSlope), "")
   Set oTrend = mvarTrends.Add(oPointA, oPointB, True, CStr(dblSlopeSI), "")
   
   'AS-20140421   - auto recalculate gradient value
   oTrend.KeepWithData = True
   
   With oTrend
      .ShowGradient = True
      If mvarTrendLabelContents = tlGradient Then
         '.Caption = Trim$(Format$(sSlope, "0.000") & " " & mvarTrendLabelUnits)
         .Caption = Trim$(Format$(dblSlopeSI, "0.000") & " " & mvarTrendLabelUnits)
      End If
            
      .ShowEquation = False 'True
      .ShowRSquared = False 'True
      
      .Slope = dblSlope
      .YSection = dblYSection
      .Rsquared = dblRSquared
      .LinearRegressionLine = True
      
      .Gradient = CDbl(Val(Format$(dblSlopeSI, "0.000")))
      .Color = mvarDefaultTrend.Color 'vbMagenta
      .Size = mvarDefaultTrend.Size
      'Set oTrend.Font = mvarDefaultTrend.Font
      
      With .Font
         .FontName = mvarDefaultTrend.Font.FontName
         .Color = mvarDefaultTrend.Font.Color
         .Size = mvarDefaultTrend.Font.Size
         .Bold = mvarDefaultTrend.Font.Bold
         .Italic = mvarDefaultTrend.Font.Italic
         .Strikethru = mvarDefaultTrend.Font.Strikethru
         .Underline = mvarDefaultTrend.Font.Underline
      End With
      
      For Each oPointA In mvarSelectedPointsSeries.SeriesPoints
        If Left(oPointA.Key, 1) = "P" Then
            .Points.Add oPointA.X, oPointA.Y, oPointA.Key
        End If
      Next
   End With
   
   picGraph.MousePointer = vbDefault

   ReDrawIt picGraph
   
   m_CurrentTrend = mvarTrends.Count
   m_CurrentLineObj = -1

   Call mnuMenuLineProperties_Click

exit_sub:
   'Set SelectedPointRegression = oTrend
   picGraph.MousePointer = vbDefault
   
   'ReDrawIt picGraph
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".SelectedPointRegression()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub

Resume Next
End Sub

Private Sub picGraph_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim oTrend As CTrend
Dim oLine As CLineObj
Dim oPointA As CSeriesPoint
Dim oPointB As CSeriesPoint
Dim xArr() As Double, yArr() As Double
Dim sngSlope As Double, sngYSection As Double
Dim xArrSI() As Double, yArrSI() As Double
Dim sngSlopeSI As Double, sngYSectionSI As Double

Dim sSlope As String
Dim sMoveOffX As Double
Dim sMoveOffY As Double
Dim sScaleXTemp As Double
Dim sScaleYTemp As Double
Dim iOldDrawMode As Integer
Dim iOldDrawStyle As Integer
Dim oSeries As CSeries

Dim iUnit As Integer
Dim sDiff As Double
Dim sMoveOffX_PointValue As Double
Dim sMoveOffY_PointValue As Double
Dim oPoint As CSeriesPoint
Dim oTextObj As CTextObj
Dim xCor As Double
Dim yCor As Double

'YFC 20140205
Dim bSelectedPoint As Boolean

   On Error GoTo err_handler
   
   'YFC 20140205
   bSelectedPoint = False
   
   If bTextTool Then
      bTextTool = False
   
      If Not mvarXAxis.LogScale Then
         If sFactorX <> 0 Then
            xCor = (X - sOffsetX) / sFactorX - sng_XDiff
         Else
            xCor = (X - sOffsetX) - sng_XDiff
         End If
      Else
         xCor = X
         If X > 0 Then
            xCor = Log(xCor * 10) / Log(xCor)
         Else
            xCor = 0
         End If
         If sFactorX <> 0 Then
            xCor = (xCor - sOffsetX) / sFactorX - sng_XDiff
         Else
            xCor = (xCor - sOffsetX) - sng_XDiff
         End If
      End If
      
      If Not mvarYAxis.Reverse Then
         If sFactorY <> 0 Then
            yCor = (objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff
         Else
            yCor = (picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff
         End If
      Else
         If sFactorY <> 0 Then
            yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
         Else
            yCor = (Y - sOffsetY) - sng_YDiff
         End If
      End If
   
      Set oTextObj = mvarTextObjects.Add("Text")
      oTextObj.X = xCor
      oTextObj.Y = yCor
      m_CurrentTextObj = mvarTextObjects.Count
   
      ReDrawIt picGraph
      
      Call mnuMenuTextProperties_Click
   End If
   
   If (bSelectionTool Or bSeriesSelectionTool) And Not (m_oGotPoint Is Nothing) Then
      If bSelectionTool Then
         On Error Resume Next
         Set oPointA = Nothing
         Set oPointA = mvarSelectedPointsSeries.SeriesPoints(m_oGotPoint.Key)
         On Error GoTo err_handler
               
         If oPointA Is Nothing Then 'Add to selected collection
            mvarSelectedPointsSeries.SeriesPoints.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
         Else  'Remove selected point
            mvarSelectedPointsSeries.SeriesPoints.Remove m_oGotPoint.Key
         End If
         
         Set oPointA = Nothing
         
      Else
         If m_GotPointSeriesNo <> -1 Then
            For Each oPoint In mvarSeries(m_GotPointSeriesNo).SeriesPoints
               'check if in view
               If (oPoint.X + mvarSeries(m_GotPointSeriesNo).ShiftPressure) >= mvarXAxis.Min And (oPoint.X + mvarSeries(m_GotPointSeriesNo).ShiftPressure) <= mvarXAxis.Max Then
                  If (oPoint.Y + mvarSeries(m_GotPointSeriesNo).ShiftDepth) >= mvarYAxis.Min And (oPoint.Y + mvarSeries(m_GotPointSeriesNo).ShiftDepth) <= mvarYAxis.Max Then
                     
                     On Error Resume Next
                     Set oPointA = Nothing
                     Set oPointA = mvarSelectedPointsSeries.SeriesPoints(oPoint.Key)
                     On Error GoTo err_handler
                     If oPointA Is Nothing Then
                        If Not ((Shift And vbAltMask) = vbAltMask) Then
                           'Add the point
                           mvarSelectedPointsSeries.SeriesPoints.Add oPoint.X + mvarSeries(m_GotPointSeriesNo).ShiftPressure, oPoint.Y + mvarSeries(m_GotPointSeriesNo).ShiftDepth, oPoint.Key
                        End If
                     Else  'Remove selected point
                        If (Shift And vbAltMask) = vbAltMask Then
                           mvarSelectedPointsSeries.SeriesPoints.Remove oPoint.Key
                        End If
                     End If
                  
                  End If
               End If
            
            Next
         End If
      End If
   End If
   'App.StartLogging "", vbLogOff
   
   'App.StartLogging
   If bMovingObject = True Then
      If (TypeName(oMoveObject) = "CText") Or (TypeName(oMoveObject) = "CLegend") Then
         'oMoveObject.HAlign = hAlignNone
         'oMoveObject.VAlign = vAlignNone
      ElseIf (TypeName(oMoveObject) = "CGraphLabel") Then
         If TypeName(oMoveObject.Parent) = "CLine" Then
         'omoveobject.parent.
'            If oMoveObject.Parent.LabelHorizontalPos <> hPositionOffsetLeft Then
'               oMoveObject.Parent.LabelHorizontalPos = hPositionNone
'            End If
'            If oMoveObject.Parent.LabelVerticalPos <> vPositionOffsetAbove Then
'               oMoveObject.Parent.LabelVerticalPos = vPositionNone
'            End If
         End If
      End If
      
      sMoveOffX = X - sMoveStartX
      sMoveOffY = Y - sMoveStartY
      
      If (TypeName(oMoveObject) = "CText") Or (TypeName(oMoveObject) = "CLegend") Then
         'oMoveObject.X = oMoveObject.X + sMoveOffX
         'oMoveObject.Y = oMoveObject.Y + sMoveOffY
         oMoveObject.OffsetX = oMoveObject.OffsetX + sMoveOffX
         oMoveObject.OffsetY = oMoveObject.OffsetY + sMoveOffY
      ElseIf (TypeName(oMoveObject) = "CGraphLabel") Then
         oMoveObject.Leftx = oMoveObject.Leftx + sMoveOffX
         oMoveObject.Top = oMoveObject.Top + sMoveOffY
         If oMoveObject.Parent.LabelVerticalPos = vPositionOffsetAbove Then
            oMoveObject.OffsetY = oMoveObject.OffsetY + sMoveOffY
         End If
      ElseIf (TypeName(oMoveObject) = "CTextObj") Then
         sMoveOffX_PointValue = ((X - sOffsetX) / sFactorX - sng_XDiff) - ((sMoveStartX - sOffsetX) / sFactorX - sng_XDiff)
         If mvarYAxis.Reverse Then
            If sFactorY <> 0 Then
               sMoveOffY_PointValue = ((Y - sOffsetY) / sFactorY - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((sMoveStartY - sOffsetY) / sFactorY - sng_YDiff)
            Else
               sMoveOffY_PointValue = ((Y - sOffsetY) - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((sMoveStartY - sOffsetY) - sng_YDiff)
            End If
         Else
            If sFactorY <> 0 Then
               sMoveOffY_PointValue = ((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((objGraph.ScaleHeight - sMarginBottom - sMoveStartY) / sFactorY - sng_YDiff)
            Else
               sMoveOffY_PointValue = ((objGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((objGraph.ScaleHeight - sMarginBottom - sMoveStartY) - sng_YDiff)
            End If
'''''''''''''''''''''''
'   If Not mvarYAxis.Reverse Then
'      If sFactorY <> 0 Then
'         'yCor = Format((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff, sYFormat)
'         yCor = (objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff
'      Else
'         'yCor = Format((picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff, sYFormat)
'         yCor = (picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff
'      End If
'   Else
'      If sFactorY <> 0 Then
'         'yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
'         yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
'      Else
'         'yCor = Format((Y - sOffsetY) - sng_YDiff, sYFormat)
'         yCor = (Y - sOffsetY) - sng_YDiff
'      End If
'   End If
'''''''''''''''''''''''
         End If
         oMoveObject.X = oMoveObject.X + sMoveOffX_PointValue
         oMoveObject.Y = oMoveObject.Y + sMoveOffY_PointValue
'         oMoveObject.X = oMoveObject.X + sMoveOffX
'         oMoveObject.Y = oMoveObject.Y + sMoveOffY
         'oMoveObject.Leftx = oMoveObject.Leftx + sMoveOffX
         'oMoveObject.Top = oMoveObject.Top + sMoveOffY
         'If oMoveObject.Parent.LabelVerticalPos = vPositionOffsetAbove Then
         '   oMoveObject.OffsetY = oMoveObject.OffsetY + sMoveOffY
         'End If
      ElseIf (TypeName(oMoveObject) = "CSeriesPoint") Then
         sMoveOffX_PointValue = ((X - sOffsetX) / sFactorX - sng_XDiff) - ((sMoveStartX - sOffsetX) / sFactorX - sng_XDiff)
         If mvarYAxis.Reverse Then
            If sFactorY <> 0 Then
               sMoveOffY_PointValue = ((Y - sOffsetY) / sFactorY - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((sMoveStartY - sOffsetY) / sFactorY - sng_YDiff)
            Else
               sMoveOffY_PointValue = ((Y - sOffsetY) - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((sMoveStartY - sOffsetY) - sng_YDiff)
            End If
         Else
            If sFactorY <> 0 Then
               sMoveOffY_PointValue = ((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((objGraph.ScaleHeight - sMarginBottom - sMoveStartY) / sFactorY - sng_YDiff)
            Else
               sMoveOffY_PointValue = ((objGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff)
               sMoveOffY_PointValue = sMoveOffY_PointValue - ((objGraph.ScaleHeight - sMarginBottom - sMoveStartY) - sng_YDiff)
            End If
'''''''''''''''''''''''
'   If Not mvarYAxis.Reverse Then
'      If sFactorY <> 0 Then
'         'yCor = Format((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff, sYFormat)
'         yCor = (objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff
'      Else
'         'yCor = Format((picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff, sYFormat)
'         yCor = (picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff
'      End If
'   Else
'      If sFactorY <> 0 Then
'         'yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
'         yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
'      Else
'         'yCor = Format((Y - sOffsetY) - sng_YDiff, sYFormat)
'         yCor = (Y - sOffsetY) - sng_YDiff
'      End If
'   End If
'''''''''''''''''''''''
         End If
         oMoveObject.X = oMoveObject.X + sMoveOffX_PointValue
         oMoveObject.Y = oMoveObject.Y + sMoveOffY_PointValue
      ElseIf (TypeName(oMoveObject) = "CTrend") Or (TypeName(oMoveObject) = "CLineObj") Then
         oMoveObject.CaptionOffsetX = oMoveObject.CaptionOffsetX + sMoveOffX
         oMoveObject.CaptionOffsetY = oMoveObject.CaptionOffsetY + sMoveOffY
         'If oMoveObject.Parent.LabelVerticalPos = vPositionOffsetAbove Then
         '   oMoveObject.OffsetY = oMoveObject.OffsetY + sMoveOffY
         'End If
      End If
      
      bMovingObject = False
      m_MovingPoint = False
     
      If Not (oMoveObject Is Nothing) Then
         Set oMoveObject = Nothing
      End If
   End If

   If bPickMoving = True Then
      bPickLine = False
      bPickMoving = False
      bPickMovingPointA = False
      bPickMovingPointB = False
      On Error Resume Next
      Set oTrend = mvarTrends("xxGradxx")
      On Error GoTo err_handler
      
      If Not (oTrend Is Nothing) Then
         mvarTrends(iPickTrend).PointA.X = oTrend.PointA.X
         mvarTrends(iPickTrend).PointA.Y = oTrend.PointA.Y
         mvarTrends(iPickTrend).PointB.X = oTrend.PointB.X
         mvarTrends(iPickTrend).PointB.Y = oTrend.PointB.Y
         mvarTrends(iPickTrend).Caption = oTrend.Caption
         mvarTrends(iPickTrend).Gradient = oTrend.Gradient
         
         mvarTrends(iPickTrend).Moved = True
         
         mvarTrends.Remove ("xxGradxx")
      Else
         On Error Resume Next
         Set oLine = mvarLineObjects("xxGradxx")
         On Error GoTo err_handler
         If Not (oLine Is Nothing) Then
            mvarLineObjects(iPickLineObj).PointA.X = oLine.PointA.X
            mvarLineObjects(iPickLineObj).PointA.Y = oLine.PointA.Y
            mvarLineObjects(iPickLineObj).PointB.X = oLine.PointB.X
            mvarLineObjects(iPickLineObj).PointB.Y = oLine.PointB.Y
            mvarLineObjects(iPickLineObj).Moved = True
            
            mvarLineObjects.Remove ("xxGradxx")
         End If
      End If
   End If

   sScaleXMax = X
   sScaleYMax = Y
'   On Error Resume Next
'   Picture1.Scale (sScaleXMin, sScaleYMin)-(sScaleXMax, sScaleYMax)
   
   If (bZoomTool = True) Or (bGroupSelectionTool = True) Or (bManSelectionTool = True) Then
      
      'Clear old box
      iOldDrawMode = picGraph.DrawMode
      iOldDrawStyle = picGraph.DrawStyle
      
      picGraph.DrawMode = vbNotXorPen
      picGraph.DrawStyle = vbDot
      
      If sZoomX <> -99999 Then
         picGraph.Line (sScaleXMin, sScaleYMin)-(sZoomX, sZoomY), vbRed, B
      End If
      
      picGraph.DrawMode = iOldDrawMode
      picGraph.DrawStyle = iOldDrawStyle
      
      
      If Button = vbLeftButton Then
         If sScaleXMin > sScaleXMax Then
            sScaleXTemp = sScaleXMax
            sScaleXMax = sScaleXMin
            sScaleXMin = sScaleXTemp
         End If
         If sScaleYMin > sScaleYMax Then
            sScaleYTemp = sScaleYMax
            sScaleYMax = sScaleYMin
            sScaleYMin = sScaleYTemp
         End If
         
         If bZoomTool Then
            
   '         mvarXAxis.Min = (sScaleXMin - sOffsetX) / sFactorX - sng_XDiff
   '         mvarXAxis.Max = (sScaleXMax - sOffsetX) / sFactorX - sng_XDiff
   '         mvarYAxis.Min = (sScaleYMin - sOffsetY) / sFactorY - sng_YDiff
   '         mvarYAxis.Max = (sScaleYMax - sOffsetY) / sFactorY - sng_YDiff
   '
   '         mvarXAxis.Min = Int(mvarXAxis.Min)
   '         mvarXAxis.Max = Round(mvarXAxis.Max + 0.5)
   '         mvarYAxis.Min = Int(mvarYAxis.Min)
   '         mvarYAxis.Max = Round(mvarYAxis.Max + 0.5)
   '
   '         If mvarXAxis.Max - mvarXAxis.Min < 10 Then
   '            mvarXAxis.Max = mvarXAxis.Min + 10
   '         End If
   '         If mvarYAxis.Max - mvarYAxis.Min < 10 Then
   '            mvarYAxis.Max = mvarYAxis.Min + 10
   '         End If
   '
   '         mvarXAxis.Unit = (mvarXAxis.Max - mvarXAxis.Min) / 10
   '         mvarXAxis.MinorUnit = (mvarXAxis.Unit / 5)
   '         mvarYAxis.Unit = (mvarYAxis.Max - mvarYAxis.Min) / 10
   '         mvarYAxis.MinorUnit = (mvarYAxis.Unit / 5)
            
            With mvarZoomXAxis
               .Min = (sScaleXMin - sOffsetX) / sFactorX - sng_XDiff
               .Min = Int(.Min)
               .Max = (sScaleXMax - sOffsetX) / sFactorX - sng_XDiff
               .Max = Round(.Max + 0.5)
            
   '            If .Max - .Min < 10 Then
   '               .Max = .Min + 10
   '            End If
               
               sDiff = .Max - .Min
               If (sDiff \ 1) < 8 Then
                  iUnit = (sDiff \ 1)
                  .Unit = 1
               ElseIf (sDiff \ 2) < 8 Then
                  iUnit = (sDiff \ 2)
                  .Unit = 2
               ElseIf (sDiff \ 5) < 8 Then
                  iUnit = (sDiff \ 5)
                  .Unit = 5
               ElseIf (sDiff \ 10) < 8 Then
                  iUnit = (sDiff \ 10)
                  .Unit = 10
               ElseIf (sDiff \ 20) < 8 Then
                  iUnit = (sDiff \ 20)
                  .Unit = 20
               ElseIf (sDiff \ 50) < 8 Then
                  iUnit = (sDiff \ 50)
                  .Unit = 50
               ElseIf (sDiff \ 100) < 8 Then
                  iUnit = (sDiff \ 100)
                  .Unit = 100
               ElseIf (sDiff \ 200) < 8 Then
                  iUnit = (sDiff \ 200)
                  .Unit = 200
               ElseIf (sDiff \ 500) < 8 Then
                  iUnit = (sDiff \ 500)
                  .Unit = 500
               ElseIf (sDiff \ 1000) < 10 Then
                  iUnit = (sDiff \ 1000)
                  .Unit = 1000
               ElseIf (sDiff \ 2000) < 10 Then
                  iUnit = (sDiff \ 2000)
                  .Unit = 2000
               ElseIf (sDiff \ 5000) < 10 Then
                  iUnit = (sDiff \ 5000)
                  .Unit = 5000
               ElseIf (sDiff \ 10000) < 10 Then
                  iUnit = (sDiff \ 10000)
                  .Unit = 10000
               ElseIf (sDiff \ 20000) < 10 Then
                  iUnit = (sDiff \ 20000)
                  .Unit = 20000
               ElseIf (sDiff \ 50000) < 10 Then
                  iUnit = (sDiff \ 50000)
                  .Unit = 50000
               ElseIf (sDiff \ 100000) < 10 Then
                  iUnit = (sDiff \ 100000)
                  .Unit = 100000
               ElseIf (sDiff \ 200000) < 10 Then
                  iUnit = (sDiff \ 200000)
                  .Unit = 200000
               ElseIf (sDiff \ 500000) < 10 Then
                  iUnit = (sDiff \ 500000)
                  .Unit = 500000
               End If
               If iUnit <= 0 Then
                  iUnit = 1
                  .Unit = (.Max - .Min) \ iUnit   '200
               End If
               
   '            .Unit = (.Max - .Min) / 10
               .MinorUnit = (.Unit / 5)
            End With
            
   '      mvarGraphTop = objGraph.ScaleHeight - sMarginBottom - ((mvarYAxis.Min + sng_YDiff) * sFactorY)
   '      mvarGraphBottom = objGraph.ScaleHeight - sMarginBottom - ((mvarYAxis.Max + sng_YDiff) * sFactorY)
   '   Else
   '      mvarGraphTop = (mvarYAxis.Min + sng_YDiff) * sFactorY + sOffsetY
   '      mvarGraphBottom = (mvarYAxis.Max + sng_YDiff) * sFactorY + sOffsetY
      
   '   If Not mvarYAxis.Reverse Then
   '      If sFactorY <> 0 Then
   '         'yCor = Format((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff, sYFormat)
   '         yCor = (objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff
   '      Else
   '         'yCor = Format((picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff, sYFormat)
   '         yCor = (picGraph.ScaleHeight - sMarginBottom - Y) - sng_YDiff
   '      End If
   '   Else
   '      If sFactorY <> 0 Then
   '         'yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
   '         yCor = (Y - sOffsetY) / sFactorY - sng_YDiff
   '      Else
   '         'yCor = Format((Y - sOffsetY) - sng_YDiff, sYFormat)
   '         yCor = (Y - sOffsetY) - sng_YDiff
   '      End If
   '   End If
            
            With mvarZoomYAxis
               If mvarYAxis.Reverse Then
                  .Min = (sScaleYMin - sOffsetY) / sFactorY - sng_YDiff
                  .Max = (sScaleYMax - sOffsetY) / sFactorY - sng_YDiff
               Else
                  .Max = (objGraph.ScaleHeight - sMarginBottom - sScaleYMin) / sFactorY - sng_YDiff
                  .Min = (objGraph.ScaleHeight - sMarginBottom - sScaleYMax) / sFactorY - sng_YDiff
               End If
               
               .Min = Int(.Min)
               .Max = Round(.Max + 0.5)
               
   '            If .Max - .Min < 10 Then
   '               .Max = .Min + 10
   '            End If
               
               sDiff = .Max - .Min
               If (sDiff \ 1) < 8 Then
                  iUnit = (sDiff \ 1)
                  .Unit = 1
               ElseIf (sDiff \ 2) < 8 Then
                  iUnit = (sDiff \ 2)
                  .Unit = 2
               ElseIf (sDiff \ 5) < 8 Then
                  iUnit = (sDiff \ 5)
                  .Unit = 5
               ElseIf (sDiff \ 10) < 8 Then
                  iUnit = (sDiff \ 10)
                  .Unit = 10
               ElseIf (sDiff \ 20) < 8 Then
                  iUnit = (sDiff \ 20)
                  .Unit = 20
               ElseIf (sDiff \ 50) < 8 Then
                  iUnit = (sDiff \ 50)
                  .Unit = 50
               ElseIf (sDiff \ 100) < 8 Then
                  iUnit = (sDiff \ 100)
                  .Unit = 100
               ElseIf (sDiff \ 200) < 8 Then
                  iUnit = (sDiff \ 200)
                  .Unit = 200
               ElseIf (sDiff \ 500) < 8 Then
                  iUnit = (sDiff \ 500)
                  .Unit = 500
               ElseIf (sDiff \ 1000) < 10 Then
                  iUnit = (sDiff \ 1000)
                  .Unit = 1000
               ElseIf (sDiff \ 2000) < 10 Then
                  iUnit = (sDiff \ 2000)
                  .Unit = 2000
               ElseIf (sDiff \ 5000) < 10 Then
                  iUnit = (sDiff \ 5000)
                  .Unit = 5000
               ElseIf (sDiff \ 10000) < 10 Then
                  iUnit = (sDiff \ 10000)
                  .Unit = 10000
               ElseIf (sDiff \ 20000) < 10 Then
                  iUnit = (sDiff \ 20000)
                  .Unit = 20000
               ElseIf (sDiff \ 50000) < 10 Then
                  iUnit = (sDiff \ 50000)
                  .Unit = 50000
               ElseIf (sDiff \ 100000) < 10 Then
                  iUnit = (sDiff \ 100000)
                  .Unit = 100000
               ElseIf (sDiff \ 200000) < 10 Then
                  iUnit = (sDiff \ 200000)
                  .Unit = 200000
               ElseIf (sDiff \ 500000) < 10 Then
                  iUnit = (sDiff \ 500000)
                  .Unit = 500000
               End If
               If iUnit <= 0 Then
                  iUnit = 1
                  .Unit = (.Max - .Min) \ iUnit   '200
               End If
   '            .Unit = (.Max - .Min) / 10
               .MinorUnit = (.Unit / 5)
            End With
            
            'Finish with tool
            bZoomTool = False
            bZooming = False
            
            RaiseEvent ZoomScaleChanged
         
         ElseIf bGroupSelectionTool Or bManSelectionTool Then
            If (Shift And vbCtrlMask) = vbCtrlMask Then
               'don't clear points
            Else
               Do While mvarSelectedPointsSeries.SeriesPoints.Count > 0
                  mvarSelectedPointsSeries.SeriesPoints.Remove 1
               Loop
            End If
            'mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
            'mvarSelectedPointsSeries.SeriesShape = stBox
            'mvarSelectedPointsSeries.SeriesShapeSize = 3
            
            sScaleXMin = (sScaleXMin - sOffsetX) / sFactorX - sng_XDiff
            sScaleXMax = (sScaleXMax - sOffsetX) / sFactorX - sng_XDiff
         
            If mvarYAxis.Reverse Then
               sScaleYMin = (sScaleYMin - sOffsetY) / sFactorY - sng_YDiff
               sScaleYMax = (sScaleYMax - sOffsetY) / sFactorY - sng_YDiff
            Else
               sScaleYMax = (objGraph.ScaleHeight - sMarginBottom - sScaleYMin) / sFactorY - sng_YDiff
               sScaleYMin = (objGraph.ScaleHeight - sMarginBottom - sScaleYMax) / sFactorY - sng_YDiff
            End If
            
            For Each oSeries In mvarSeries
               
               mvarSelectedPointsSeries.SeriesShapeColor = vbGreen
               mvarSelectedPointsSeries.SeriesShape = stBox
               mvarSelectedPointsSeries.SeriesShapeSize = 2
               
               If oSeries.Visible Then
                  For Each oPointA In oSeries.SeriesPoints
                     If (oPointA.X + oSeries.ShiftPressure) >= sScaleXMin And (oPointA.X + oSeries.ShiftPressure) <= sScaleXMax Then
                        If (oPointA.Y + oSeries.ShiftDepth) >= sScaleYMin And (oPointA.Y + oSeries.ShiftDepth) <= sScaleYMax Then
                           On Error Resume Next
                           If (Shift And vbCtrlMask) = vbCtrlMask Then
                              'see if exist
                              Set oPointB = Nothing
                              Set oPointB = mvarSelectedPointsSeries.SeriesPoints(oPointA.Key)
                              If Not (oPointB Is Nothing) Then 'exist then remove
                                 mvarSelectedPointsSeries.SeriesPoints.Remove oPointA.Key
                              Else
                                 mvarSelectedPointsSeries.SeriesPoints.Add oPointA.X + oSeries.ShiftPressure, oPointA.Y + oSeries.ShiftDepth, oPointA.Key
                              End If
                           Else
                              mvarSelectedPointsSeries.SeriesPoints.Add oPointA.X + oSeries.ShiftPressure, oPointA.Y + oSeries.ShiftDepth, oPointA.Key
                           End If
'                           mvarSelectedPointsSeries.SeriesPoints.Add oPointA.X + oSeries.ShiftPressure, oPointA.Y + oSeries.ShiftDepth, oPointA.Key
'                           If Err.Number <> 0 Then
'                              If (Shift And vbCtrlMask) = vbCtrlMask Then
'                                 'Remove a selected point
'                                 mvarSelectedPointsSeries.SeriesPoints.Remove oPointA.Key
'                              End If
'                           End If
                           On Error GoTo err_handler
                        End If
                     End If
      
                     'mvarSelectedPointsSeries.SeriesPoints.Add oPointA.X, oPointA.Y, oPointA.Key
                  Next
               End If
            Next
            
            'YFC 20140205
            bSelectedPoint = True
            
            
            'Finish with tool
            'bGroupSelectionTool = False
            
         End If
   
         'ReDrawIt picGraph
         If bManSelectionTool Then
            bManSelectionTool = False
         End If
         
         'Add Event Selected Point in Grid WLPressure
         'YFC 201400206
         If bSelectedPoint Then
            RaiseEvent SelectedPointChanged(False, Shift)
         End If
         
         GoTo exit_sub
      Else
         'Finish with tool
         If bZoomTool Then
            bZoomTool = False
            bZooming = False
         ElseIf bGroupSelectionTool Then
            'bGroupSelectionTool = False
         ElseIf bManSelectionTool Then
            bManSelectionTool = False
         End If
            
         If bZoomTool Then
            RaiseEvent ZoomCancelled
         ElseIf bGroupSelectionTool Then
            RaiseEvent GroupSelectionCancelled
         End If
      End If
   
      'Finish with tool
      If bZoomTool Then
         bZoomTool = False
         bZooming = False
      ElseIf bGroupSelectionTool Then
         'bGroupSelectionTool = False
      ElseIf bManSelectionTool Then
         bManSelectionTool = False
      End If
   
   End If
   
   If bGradientTool = True Then
      
      bGradientTool = False
      bDrawingGradient = False
      
      If Button = vbLeftButton Then
         ReDim xArr(1)
         ReDim yArr(1)
         ReDim xArrSI(1)
         ReDim yArrSI(1)
      
         xArr(0) = (sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
         yArr(0) = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
         xArr(1) = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
         yArr(1) = (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
      
         xArrSI(0) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", xArr(0))
         xArrSI(1) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", xArr(1))
         yArrSI(0) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", yArr(0))
         yArrSI(1) = m_CU.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", yArr(1))
      
         LinRegsngArr xArr, yArr, sngSlope, sngYSection
         LinRegsngArr xArrSI, yArrSI, sngSlopeSI, sngYSectionSI
               
         If sngSlope <> 0 Then
            'sSlope = Format((1 / sngSlope), "0.000")
            sSlope = 1 / sngSlope
         'Else
         '   sSlope = Format(0, "0.000")
         End If
         
         If sngSlopeSI <> 0 Then
            sngSlopeSI = 1 / sngSlopeSI
         End If
         sngSlopeSI = m_CU.getX("Wireline_Pressure_Gradient_Table", "Gradient", sngSlopeSI)
         
         Set oPointA = New CSeriesPoint
         oPointA.X = (sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
         oPointA.Y = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
         
         Set oPointB = New CSeriesPoint
         oPointB.X = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
         oPointB.Y = (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
         
         Set oTrend = mvarTrends.Add(oPointA, oPointB, True, sSlope, "")
         
         With oTrend
            .ShowGradient = True
            If mvarTrendLabelContents = tlGradient Then
               '.Caption = Trim$(Format$(sSlope, "0.000") & " " & mvarTrendLabelUnits)
               .Caption = Trim$(Format$(sngSlopeSI, "0.000") & " " & mvarTrendLabelUnits)
            End If
            
            .Gradient = CSng(Val(sngSlopeSI))
            .Color = mvarDefaultTrend.Color 'vbMagenta
            .Size = mvarDefaultTrend.Size
            
            With .Font
               .FontName = mvarDefaultTrend.Font.FontName
               .Color = mvarDefaultTrend.Font.Color
               .Size = mvarDefaultTrend.Font.Size
               .Bold = mvarDefaultTrend.Font.Bold
               .Italic = mvarDefaultTrend.Font.Italic
               .Strikethru = mvarDefaultTrend.Font.Strikethru
               .Underline = mvarDefaultTrend.Font.Underline
            End With
         End With
         
         picGraph.MousePointer = vbDefault
      
         ReDrawIt picGraph
         
         m_CurrentTrend = mvarTrends.Count
         m_CurrentLineObj = -1
      
         Call mnuMenuLineProperties_Click
      End If
   End If
   
   If bLineTool_Hz = True Then
      
      bLineTool_Hz = False
      bDrawingLine = False
      
      If Button = vbLeftButton Then
         
         Set oPointA = New CSeriesPoint
         
         oPointA.X = (sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
         oPointA.Y = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
         
         Set oPointB = New CSeriesPoint
         oPointB.X = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
         oPointB.Y = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff 'sGradientY2
         
         'Only for Horizontal line
         If oPointB.X < oPointA.X Then
            oPointB.X = oPointA.X
            oPointA.X = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
         End If
         Set oLine = mvarLineObjects.Add(oPointA, oPointB, True, "")  'Trends.Add( oPointA, oPointB, True, sSlope, "")
         oLine.LineStyle = vbSolid
         'oLine.TrendLabel = "" '"TrendLabel"
         oLine.LineType = ltHorizontal
         'oLine.Caption
         
         'oLine.LabelHorizontalPos = hPositionRight  'hPositionAlignLeft
         'oLine.LabelVerticalPos = vPositionCenter
         'oTrend.ShowGradient = True
         'If mvarTrendLabelContents = tlGradient Then
         '   oTrend.Caption = Trim$(Format$(sSlope, "0.000") & " " & mvarTrendLabelUnits)
         'End If
         '
         'oTrend.Gradient = CSng(Val(sSlope))
         'oTrend.Color = mvarDefaultTrend.Color 'vbMagenta
         'oTrend.Size = mvarDefaultTrend.Size
         'Set oTrend.Font = mvarDefaultTrend.Font
         
         'Set ASeries = Series.Add("", "")
         'DrawLine oTrend.PointA.X, oTrend.PointA.Y, oTrend.PointB.X, oTrend.PointB.Y, oTrend.Color, oTrend.Size
         
         'Load lblTrend(mvarTrends.Count)
         'lblTrend(mvarTrends.Count).Caption = sSlope
         'ASeries.SeriesPoints.Add (sGradientX1 - sOffsetX) / sFactorX, (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
         'ASeries.SeriesPoints.Add (sGradientX2 - sOffsetX) / sFactorX, (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
         'ASeries.ShowTrendline = True
         'ASeries.SeriesShapeSize = 1
         'ASeries.TrendlineColor = vbMagenta
         'Picture1.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY2), vbRed
         picGraph.MousePointer = vbDefault
      
   
         ReDrawIt picGraph
         
         m_CurrentTrend = -1
         m_CurrentLineObj = mvarLineObjects.Count
      
         Call mnuMenuLineProperties_Click
            
      End If
   End If
   
   If Button = vbLeftButton Then
      If mvarAllowDynamicSelection Then
         If m_bOverPoint Then
            If Not bMovingObject And (Not bZooming) Then
               If (Not (bSelectionTool Or bSeriesSelectionTool)) And (Not bManSelectionTool) And (Not bGroupSelectionTool) And (Not bGradientTool) And (Not bPickLine) And (Not bLineTool_Hz) And (Not bTextTool) Then
                  On Error Resume Next
                  Set oPointA = Nothing
                  Set oPointA = mvarSelectedPointsSeries.SeriesPoints(m_oGotPoint.Key)
                  On Error GoTo err_handler
                        
                  If oPointA Is Nothing Then 'Add to selected collection
                     If Not ((Shift And vbCtrlMask) = vbCtrlMask) Then
                        UnselectAll
                     End If
                     mvarSelectedPointsSeries.SeriesPoints.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
                  Else  'Point exists
                     If Not ((Shift And vbCtrlMask) = vbCtrlMask) Then
                        UnselectAll
                        mvarSelectedPointsSeries.SeriesPoints.Add m_oGotPoint.X + m_oGotPointShiftPressure, m_oGotPoint.Y + m_oGotPointShiftDepth, m_oGotPoint.Key
                     Else  'Remove point if Ctrl pressed
                        mvarSelectedPointsSeries.SeriesPoints.Remove m_oGotPoint.Key
                     End If
                  End If
                  
                  'YFC 20140205
                  bSelectedPoint = True
                  
                  Set oPointA = Nothing
               End If
            End If
         End If
      End If
   End If
   
   'If Button = vbRightButton Then
   '   RaiseEvent RightClick
   'End If
   
   'Add Event Selected Point in Grid WLPressure
   'YFC 201400206
   If bSelectedPoint Then
        RaiseEvent SelectedPointChanged(True, Shift)
   End If
   
exit_sub:
   If Not (bSelectionTool Or bSeriesSelectionTool) Then
      If Not bGroupSelectionTool Then
         picGraph.MousePointer = vbDefault
      End If
   Else
      picGraph.MousePointer = vbUpArrow
   End If
   
   ReDrawIt picGraph
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".picGraph_MouseUp()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub

Resume Next
End Sub

Public Sub SelectionPointDraw(ByVal X As Double, ByVal Y As Double, ByVal Key As String, Optional ByVal XH As Double = 0)
    UnselectAll
    mvarSelectedPointsSeries.SeriesPoints.Add X + m_oGotPointShiftPressure, Y + m_oGotPointShiftDepth, Key
    'ReDrawIt picGraph
    
    If XH > 0 Then
     '   UnselectAll
        Key = Mid(Key, 2, Len(Key))
        mvarSelectedPointsSeries.SeriesPoints.Add XH + m_oGotPointShiftPressure, Y + m_oGotPointShiftDepth, "H" & Key
     '   ReDrawIt picGraph
    End If
    
    ReDrawIt picGraph
End Sub



Private Sub UserControl_Initialize()
   
   Set m_CU = CreateObject("PDSIUOM.uom")
   
   m_CU.Load
   'Debug.Print m_CU.ConnectionString
   'Debug.Print m_CU.DisplayField
   
   InitGraph

   'If Ambient.UserMode = False Then
      'mvarXAxis.MinorUnit = 0
      'mvarYAxis.MinorUnit = 0
   'End If

   'Set GraphSystem = New CGraphSystem

   Set mvarChartLabel = New CGraphLabel
   'mvarChartLabel.Caption = "PDSI Graph"

   Set mvarXAxisLabel = New CGraphLabel
   'mvarXAxisLabel.Caption = "X Values"

   Set mvarYAxisLabel = New CGraphLabel
   'mvarYAxisLabel.Caption = "Y Values"

   Set mvarXAxis = New CGraphAxis
   Set mvarYAxis = New CGraphAxis

   Set mvarZoomXAxis = New CGraphAxis
   Set mvarZoomYAxis = New CGraphAxis

   Set mvarTrends = New CTrendCol
   Set mvarSeries = New CSeriesCol
   Set mvarLines = New CLineCol
   Set mvarTextObjects = New CTextObjCol
   Set mvarLineObjects = New CLineObjCol

   Set mvarDefaultTrend = New CTrend

   Set mvarGraphText = New CText
   Set mvarGraphLegend = New CLegend

   mvarBackColor = vbButtonFace
   mvarChartBackColor = vbWhite
   mvarChartBorderColor = vbBlack

   mvarTrendLabelContents = tlUser

   Set mvarInterceptFont = New CFont

   mvarAllowDragLines = True
   Set mvarSelectedPointsSeries = New CSeries

   mvarMultiScale = False
   mvarAllowConfiguration = False
   mvarAllowConfigurationSeries = False
   
   mvarAllowSync = False
   'Set SyncGraph = Nothing

   mvarAllowDynamicSelection = False
   
   m_EnableAddPeakMenu = False

'   mvarTipXLabel = "X"
'   mvarTipYLabel = "Y"
End Sub

'Private Property Set xGraphSystem(ByVal vData As CGraphSystem)
'   Set GraphSystem = vData
'End Property'
'
'Private Property Get xGraphSystem() As CGraphSystem
'   Set xGraphSystem = GraphSystem
'End Property

'Public Property Get www() As CGraphSystem
'   Set www = GraphSystem
'End Property
'
'Public Property Set www(ByVal vNewValue As CGraphSystem)
'   Set GraphSystem = vNewValue
'End Property

'=========================================================================================



Public Sub ReDrawIt(ByVal dstDevice As Object)
Attribute ReDrawIt.VB_HelpID = 2608
Dim Font As LOGFONT
Dim prevFont As Long, hFont As Long, ret As Long
Dim hPrintDC As Long

Dim hbrush As Long, hbrushOld As Long
Dim hPen As Long, hPenOld As Long

Dim oFontSize As Single
Dim oFontBold As Boolean, oFontItalic As Boolean, oFontStrikethru As Boolean, oFontUnderline As Boolean
Dim oFontName As String
Dim iVar As Double
Dim jVar As Long

Dim iOldDrawWidth As Integer
Dim iOldFillColor As Integer
Dim iOldFillStyle As Integer
Dim iOldDrawStyle As Integer

Dim ASeries As CSeries
Dim APoint As CSeriesPoint
Dim oTrend As CTrend

Dim xArr() As Double
Dim yArr() As Double
Dim sSlope As Double, sYSection As Double
Dim dblRSquared As Double

Dim sDataLabel As String

Dim sng_MinX As Double, sng_MaxX As Double
Dim sng_MidX As Double, sng_MidY As Double
Dim sTemp As Double
Dim sngStepVar As Double
Dim sng_Temp As Double

Dim l_LineStyle As DrawStyleConstants
Dim l_Color As Long
Dim l_Size As Long
Dim l_Shape As ShapeTypeConstants
Dim l_MarkerBdr As Boolean
Dim l_MarkerDbrColor As Long

Dim lSeriesLoop As Long
Dim lSeriesShown As Long
Dim sngCurrentX As Double, sngCurrentY As Double
Dim sngTextWidth As Double, sngTextHeight As Double
Dim sTxt As String

Dim iOldDrawWidthMultiScale As Integer
Dim iOldDrawStyleMultiScale As Integer

Dim oPrevLineForeColor As Long
Dim oPrevLineDrawWidth As Integer
Dim oPrevLineDrawStyle As Integer

Dim dblShiftDepth As Double
Dim dblShiftPressure As Double

Static bRedrawing As Boolean
   
   On Error GoTo err_handler

   If bRedrawing Then
      Exit Sub
   End If
   
   bRedrawing = True
   
   If m_DesignTime Then
      mvarXAxis.MinorUnit = 0 '5
      mvarYAxis.MinorUnit = 0 '5
      mvarXAxis.Unit = (mvarXAxis.Max - mvarXAxis.Min) / 2
      mvarYAxis.Unit = (mvarYAxis.Max - mvarYAxis.Min) / 2
   End If

   Set TTip = Nothing
   

   lblTrend(0).Visible = False
   
   bZooming = False
   sZoomX = -99999
   sZoomY = -99999
   bTrackingLineShown = False
   

   Set objGraph = dstDevice
   
   If TypeName(dstDevice) = "Printer" Then 'Picture
      sTwipsPerPixelX = Printer.TwipsPerPixelX
      sTwipsPerPixelY = Printer.TwipsPerPixelY
   Else
      sTwipsPerPixelX = Screen.TwipsPerPixelX
      sTwipsPerPixelY = Screen.TwipsPerPixelY
   End If

   If TypeName(dstDevice) = "Printer" Then 'Picture
      'dstDevice.NewPage
      Printer.Orientation = vbPRORLandscape
      'Printer.PaperSize = 1
   Else
      On Error Resume Next
      dstDevice.Cls
      
      dstDevice.BackColor = mvarBackColor
      On Error GoTo err_handler
   End If
   
   'Call BoxGradient(Picture1, 128, 64, 0, 2, 1, 1, True)
   'Call BoxGradient(Picture1, 128, 64, 128, 0, 1, 1, True)
'Exit Sub
   'Picture2.Cls
   'Picture3.Cls
   
   'Picture2.ScaleLeft = Picture1.ScaleLeft
   'Picture2.ScaleWidth = Picture1.ScaleWidth
   'Picture3.ScaleTop = Picture1.ScaleTop
   'Picture3.ScaleHeight = Picture1.ScaleHeight

If Not m_DesignTime Then
   oFontSize = dstDevice.FontSize
   oFontBold = dstDevice.FontBold
   oFontName = dstDevice.FontName
   oFontItalic = dstDevice.FontItalic
   oFontStrikethru = dstDevice.FontStrikethru
   oFontUnderline = dstDevice.FontUnderline
   
   If mvarXAxis.Decimals <= 0 Then
      sXFormat = "0"
   Else
      sXFormat = "0." & String(mvarXAxis.Decimals, "0")
   End If
   
   If mvarYAxis.Decimals <= 0 Then
      sYFormat = "0"
   Else
      sYFormat = "0." & String(mvarYAxis.Decimals, "0")
   End If
   
   'X - Axis
   With mvarXAxisLabel
      dstDevice.FontSize = .Font.Size
      dstDevice.FontBold = .Font.Bold
   
      On Error Resume Next
      dstDevice.FontName = .Font.FontName
      On Error GoTo err_handler

      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      
      .Height = dstDevice.TextHeight("Gg") '.Caption)
      .Wide = dstDevice.TextWidth(.Caption)
      .Leftx = (dstDevice.ScaleWidth - .Wide) / 2
      .Top = dstDevice.ScaleHeight - .Height - sTwipsPerPixelY * 5
   End With

   With mvarYAxisLabel
      dstDevice.FontSize = .Font.Size
      
      On Error Resume Next
      dstDevice.FontBold = .Font.Bold
      On Error GoTo err_handler
      
      dstDevice.FontName = .Font.FontName
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      
      .Height = dstDevice.TextWidth(.Caption) 'Picture1.TextHeight(.Label)
      .Wide = dstDevice.TextHeight(.Caption) 'Picture1.TextWidth(.Label)
      .Leftx = sTwipsPerPixelX * 5 '(Picture1.ScaleWidth - .Width) / 2
      '.Top = Picture1.ScaleHeight - .Height - sTwipsPerPixelY * 5
      If TypeName(dstDevice) = "Printer" Then
         .Top = ((dstDevice.ScaleHeight / 2) + (.Height / 2)) ' / 3
         '.Top = .Top / sTwipsPerPixelY
      Else
         .Top = (dstDevice.ScaleHeight / 2) + (.Height / 2)
      End If
   End With



   With mvarChartLabel
      dstDevice.FontSize = .Font.Size
      dstDevice.FontBold = .Font.Bold
      
      On Error Resume Next
      dstDevice.FontName = .Font.FontName
      On Error GoTo err_handler
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      
      .Height = dstDevice.TextHeight(.Caption)
      .Wide = dstDevice.TextWidth(.Caption)
      .Leftx = (dstDevice.ScaleWidth - .Wide) / 2
      .Top = sTwipsPerPixelY * 5
   End With

   dstDevice.FontSize = oFontSize
   dstDevice.FontBold = oFontBold
   
   On Error Resume Next
   dstDevice.FontName = oFontName
   On Error GoTo err_handler
   
   dstDevice.FontItalic = oFontItalic
   dstDevice.FontStrikethru = oFontStrikethru
   dstDevice.FontUnderline = oFontUnderline
End If

   If mvarYAxisLabel.Visible Then
      sOffsetX = mvarYAxisLabel.Leftx + mvarYAxisLabel.Wide + (sTwipsPerPixelX * 5)
   Else
      sOffsetX = (sTwipsPerPixelX * 5) '10
   End If
   
   If mvarChartLabel.Visible Then
      sOffsetY = mvarChartLabel.Top + mvarChartLabel.Height + (sTwipsPerPixelY * 5)
   Else
      sOffsetY = (sTwipsPerPixelX * 5)
   End If
   
   If Not NoRightMargin Then
      sMarginRight = (sTwipsPerPixelX * 10) + (sTwipsPerPixelX * 10) + (sTwipsPerPixelX * 5)
   Else
      sMarginRight = 0
   End If
   
   'sMarginBottom = sTwipsPerPixelX * 10
   If mvarXAxisLabel.Visible Then
      sMarginBottom = mvarXAxisLabel.Height + dstDevice.TextHeight("1") + (sTwipsPerPixelY * 2) + (sTwipsPerPixelY * 5)
   Else
      sMarginBottom = dstDevice.TextHeight("1") + sTwipsPerPixelY * 2 + (sTwipsPerPixelY * 5)
   End If
   
   sOffsetX = sOffsetX + dstDevice.TextWidth(Format$(mvarYAxis.Max, sYFormat)) + sTwipsPerPixelX * 2
      
   If (Not mvarYAxisLabel.Visible) And (Not mvarYAxis.ShowScale) Then
      sOffsetX = 0
   End If
   
   m_ViewXMin = mvarXAxis.Min
   m_ViewXMax = mvarXAxis.Max
   m_ViewYMin = mvarYAxis.Min
   m_ViewYMax = mvarYAxis.Max

   If (mvarXAxis.Max - XAxis.Min) <> 0 Then
      sFactorX = (dstDevice.ScaleWidth - sOffsetX - sMarginRight) / (mvarXAxis.Max - XAxis.Min)
   Else
      sFactorX = 1
   End If
   
   'sFactorX = 1
   'sFactorX = (Picture1.ScaleWidth - sOffsetX - sMarginRight) / (XAxis.Min)
   If (mvarYAxis.Max - mvarYAxis.Min) <> 0 Then
      sFactorY = (dstDevice.ScaleHeight - sOffsetY - sMarginBottom) / (mvarYAxis.Max - mvarYAxis.Min)
   Else
      sFactorY = 1 '(dstDevice.ScaleHeight - sOffsetY - sMarginBottom)
   End If
   sng_YDiff = 0 - mvarYAxis.Min
   sng_XDiff = 0 - mvarXAxis.Min
   
   DrawBox mvarXAxis.Min + sng_XDiff, mvarYAxis.Min + sng_YDiff, mvarXAxis.Max + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarChartBorderColor, mvarChartBackColor '&HCAFFFF
   
   
If Not m_DesignTime Then
   
   With mvarXAxisLabel
      If .Visible Then
         If Not mvarMultiScale Then
            dstDevice.FontSize = .Font.Size
            dstDevice.FontBold = .Font.Bold
            dstDevice.FontItalic = .Font.Italic
            dstDevice.FontStrikethru = .Font.Strikethru
            dstDevice.FontUnderline = .Font.Underline
            
            On Error Resume Next
            dstDevice.FontName = .Font.FontName
            On Error GoTo err_handler
            
            dstDevice.ForeColor = .Font.Color
            dstDevice.CurrentX = .Leftx
            dstDevice.CurrentY = .Top
            dstDevice.Print .Caption
         Else
            'Show Multi Scale
            
            
         End If
         
      End If
      
   End With
   
   With mvarYAxisLabel
      If .Visible Then
      
         dstDevice.ForeColor = .Font.Color
         
         'If TypeName(dstDevice) = "Printer" Then
            hPrintDC = dstDevice.hdc
         'Else
         '   hPrintDC = Picture1.hDC
         'End If
         
         Font.lfEscapement = 900    '90-degree rotation
         Font.lfFaceName = mvarYAxisLabel.Font.FontName & Chr$(0)  'Null character at end
         ' Windows expects the font size to be in pixels and to
         ' be negative if you are specifying the character height
         ' you want.
         Font.lfHeight = (mvarYAxisLabel.Font.Size * -20) / sTwipsPerPixelX
         'font.lfWidth = (FONTSIZE * -20) / sTwipsPerPixelX
         Font.lfWeight = IIf(mvarYAxisLabel.Font.Bold, 800, 400)   '800-Bold,400-Normal
         Font.lfItalic = IIf(mvarYAxisLabel.Font.Italic, 1, 0)
         Font.lfStrikeOut = IIf(mvarYAxisLabel.Font.Strikethru, 1, 0)
         Font.lfUnderline = IIf(mvarYAxisLabel.Font.Underline, 1, 0)
         
         hFont = CreateFontIndirect(Font)
         prevFont = SelectObject(hPrintDC, hFont)
         
         If TypeName(dstDevice) = "Printer" Then
         '   OutString = .Caption
            ret = TextOut(hPrintDC, (.Leftx / sTwipsPerPixelX), (.Top / sTwipsPerPixelY), .Caption, Len(.Caption))
         Else
            dstDevice.CurrentX = .Leftx
            dstDevice.CurrentY = .Top
            dstDevice.Print .Caption
         End If
         
         ' Clean up by restoring original font.
         ret = SelectObject(hPrintDC, prevFont)
         ret = DeleteObject(hFont)
      End If
   End With
   
   With mvarChartLabel
      If .Visible Then
         dstDevice.FontSize = .Font.Size
         dstDevice.FontBold = .Font.Bold
         dstDevice.FontItalic = .Font.Italic
         dstDevice.FontStrikethru = .Font.Strikethru
         dstDevice.FontUnderline = .Font.Underline
         
         On Error Resume Next
         dstDevice.FontName = .Font.FontName
         On Error GoTo err_handler
         
         dstDevice.ForeColor = .Font.Color
         dstDevice.CurrentX = .Leftx
         dstDevice.CurrentY = .Top
         dstDevice.Print .Caption
      End If
   End With
    
   dstDevice.FontSize = oFontSize
   dstDevice.FontBold = oFontBold
   
   On Error Resume Next
   dstDevice.FontName = oFontName
   On Error GoTo err_handler
   
   dstDevice.FontItalic = oFontItalic
   dstDevice.FontStrikethru = oFontStrikethru
   dstDevice.FontUnderline = oFontUnderline
End If

Dim ilogVar As Double
   
   iOldDrawStyle = dstDevice.DrawStyle
  
   'X - Axis
   'dstDevice.DrawStyle = vbDot
   
   'If mvarXAxis.ShowMinorGridlines Then
      If mvarXAxis.MinorUnit > 0 And (mvarXAxis.ShowMinorGridlines Or mvarXAxis.MinorAxisTickMark <> tmNone) Then
           
         
         'For iVar = mvarXAxis.Min To mvarXAxis.Max + 1 Step mvarXAxis.MinorUnit
         For iVar = mvarXAxis.Min To mvarXAxis.Max Step mvarXAxis.MinorUnit
            On Error Resume Next
            If Not mvarXAxis.LogScale Then
               ilogVar = iVar
            Else
               ilogVar = Log(iVar * 10) / Log(10)
            End If
            On Error GoTo err_handler
               
            dstDevice.DrawStyle = vbSolid
            DrawCheckMark ilogVar + sng_XDiff, mvarYAxis.Min + sng_YDiff, True, mvarXAxis.MinorAxisTickMark, False, mvarXAxis.MinorAxisColor
            
            If mvarXAxis.ShowMinorGridlines Then
               'dstDevice.DrawStyle = mvarXAxis.MinorAxisLineStyle
               DrawLine ilogVar + sng_XDiff, mvarYAxis.Min + sng_YDiff, ilogVar + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarXAxis.MinorAxisColor, 1, mvarXAxis.MinorAxisLineStyle
               
            End If
         Next
      End If
   'End If
   
   'Y - Axis
   'If mvarXAxis.ShowMinorGridlines Then
      If mvarYAxis.MinorUnit > 0 And (mvarYAxis.ShowMinorGridlines Or mvarYAxis.MinorAxisTickMark <> tmNone) Then
         
         'For iVar = mvarYAxis.Min To mvarYAxis.Max + 1 Step mvarYAxis.MinorUnit
         For iVar = mvarYAxis.Min To mvarYAxis.Max Step mvarYAxis.MinorUnit
            
            dstDevice.DrawStyle = vbSolid
            DrawCheckMark mvarXAxis.Min + sng_XDiff, iVar + sng_YDiff, False, mvarYAxis.MinorAxisTickMark, False, mvarYAxis.MinorAxisColor
            
            If mvarYAxis.ShowMinorGridlines Then
               'dstDevice.DrawStyle = mvarYAxis.MinorAxisLineStyle
               DrawLine mvarXAxis.Min + sng_XDiff, iVar + sng_YDiff, mvarXAxis.Max + sng_XDiff, iVar + sng_YDiff, mvarYAxis.MinorAxisColor, 1, mvarYAxis.MinorAxisLineStyle
            End If
         Next
      End If
   'End If
   
   dstDevice.DrawStyle = iOldDrawStyle
   
   'X - Axis
   '=========
   
   mvarGraphRight = (mvarXAxis.Max + sng_XDiff) * sFactorX + sOffsetX
   mvarGraphLeft = (mvarXAxis.Min + sng_XDiff) * sFactorX + sOffsetX
   
   If mvarGraphLeft > mvarGraphRight Then
      sTemp = mvarGraphLeft
      mvarGraphRight = mvarGraphLeft
      mvarGraphLeft = sTemp
   End If
   
   With mvarXAxis
      dstDevice.ForeColor = .Font.Color
      dstDevice.FontBold = .Font.Bold
   
      On Error Resume Next
      dstDevice.FontName = .Font.FontName
      On Error GoTo err_handler
      
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      dstDevice.FontSize = .Font.Size
      dstDevice.DrawStyle = .AxisLineStyle
   End With
   
   
   sngStepVar = mvarXAxis.Unit
   If sngStepVar = 0 Then
      sngStepVar = 1
   End If
   
   'For iVar = mvarXAxis.Min To mvarXAxis.Max + 1 Step mvarXAxis.Unit
   'For iVar = mvarXAxis.Min To mvarXAxis.Max + (mvarXAxis.Unit / 10) Step sngStepVar
   For iVar = mvarXAxis.Min To mvarXAxis.Max + 0.001 Step sngStepVar
      On Error Resume Next
      If Not mvarXAxis.LogScale Then
         ilogVar = iVar
      Else
         ilogVar = Log(iVar * 10) / Log(10)
      End If
      On Error GoTo err_handler
      
      dstDevice.DrawStyle = vbSolid
      DrawCheckMark ilogVar + sng_XDiff, mvarYAxis.Min + sng_YDiff, True, mvarXAxis.AxisTickMark, True, mvarXAxis.AxisColor
      
      If mvarXAxis.ShowGridlines Then
         'dstDevice.DrawStyle = mvarXAxis.AxisLineStyle
         DrawLine ilogVar + sng_XDiff, mvarYAxis.Min + sng_YDiff, ilogVar + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarXAxis.AxisColor, 1, mvarXAxis.AxisLineStyle
      End If
      
      
      'dstDevice.CurrentX = (ilogVar + sng_XDiff) * sFactorX - (dstDevice.TextWidth(Format$(iVar, sXFormat)) / 2) + sOffsetX '/ sFactorX
      dstDevice.CurrentX = (ilogVar + sng_XDiff) * sFactorX
      If (sOffsetX = 0) And (iVar = mvarXAxis.Min) Then
         dstDevice.CurrentX = dstDevice.CurrentX + (sTwipsPerPixelX * 2) '- (dstDevice.TextWidth(Format$(iVar, sXFormat)) / 2) + sOffsetX
      ElseIf (iVar = mvarXAxis.Max) And (mvarNoRightMargin = True) Then
         dstDevice.CurrentX = dstDevice.CurrentX - dstDevice.TextWidth(Format$(iVar, sXFormat)) + sOffsetX - (sTwipsPerPixelX * 1)
      Else
         dstDevice.CurrentX = dstDevice.CurrentX - (dstDevice.TextWidth(Format$(iVar, sXFormat)) / 2) + sOffsetX
      End If
      
      If mvarXAxis.ShowScale And (Not mvarMultiScale) Then
         dstDevice.CurrentY = dstDevice.ScaleHeight - sMarginBottom - dstDevice.TextHeight("1")
         If mvarXAxisLabel.Visible Then
            dstDevice.CurrentY = dstDevice.ScaleHeight - mvarXAxisLabel.Height - dstDevice.TextHeight("1") - (sTwipsPerPixelY * 5)
         Else
            dstDevice.CurrentY = dstDevice.ScaleHeight - dstDevice.TextHeight("1") - (sTwipsPerPixelY * 5)
         End If
         If Not (iVar = 0 And mvarXAxis.LogScale) Then
            dstDevice.Print Format$(iVar, sXFormat)
         End If
      End If
   Next
   
   'Show Multi Scale
   If mvarXAxis.ShowScale And mvarMultiScale Then
      lSeriesShown = 0
      For lSeriesLoop = 1 To mvarSeries.Count
         'If (mvarSeries(lSeriesLoop).ScaleMaxX <> 0) And (mvarSeries(lSeriesLoop).ShowLine) Then
         If (mvarSeries(lSeriesLoop).ScaleMaxX <> mvarSeries(lSeriesLoop).ScaleMinX) And (mvarSeries(lSeriesLoop).ShowLine Or mvarSeries(lSeriesLoop).ShowMarkers) And mvarSeries(lSeriesLoop).Visible And (Not mvarSeries(lSeriesLoop).Deleted) Then
            lSeriesShown = lSeriesShown + 1
            dstDevice.ForeColor = mvarSeries(lSeriesLoop).LineColor
            
            If mvarXAxisLabel.Visible Then
               dstDevice.CurrentY = dstDevice.ScaleHeight - mvarXAxisLabel.Height - dstDevice.TextHeight("1") - (sTwipsPerPixelY * 7)
            Else
               dstDevice.CurrentY = dstDevice.ScaleHeight - dstDevice.TextHeight("1") - (sTwipsPerPixelY * 5)
            End If
            
            dstDevice.CurrentY = dstDevice.CurrentY + (lSeriesShown - 1) * (dstDevice.TextHeight("1")) - ((sTwipsPerPixelY * 2) * (lSeriesShown - 1))
            
            sngCurrentY = dstDevice.CurrentY
            
            iOldDrawWidthMultiScale = dstDevice.DrawWidth
            iOldDrawStyleMultiScale = dstDevice.DrawStyle
            
            dstDevice.DrawWidth = mvarSeries(lSeriesLoop).LineSize
            dstDevice.DrawStyle = mvarSeries(lSeriesLoop).LineStyle
            
            sngTextHeight = dstDevice.TextHeight("1")
            
            'dstDevice.Line (mvarGraphLeft, sngCurrentY + sngTextHeight / 2)-(mvarGraphRight, sngCurrentY + sngTextHeight / 2), mvarSeries(lSeriesLoop).LineColor
            LineAPI dstDevice, mvarGraphLeft, sngCurrentY + (sngTextHeight / 2), mvarGraphRight, sngCurrentY + (sngTextHeight / 2), mvarSeries(lSeriesLoop).LineSize, mvarSeries(lSeriesLoop).LineColor, mvarSeries(lSeriesLoop).LineStyle
            
            dstDevice.DrawWidth = iOldDrawWidthMultiScale
            dstDevice.DrawStyle = iOldDrawStyleMultiScale
            
            'sngCurrentY = dstDevice.CurrentY
            'Left Scale
            If Not mvarSeries(lSeriesLoop).ScaleXReverse Then
               sTxt = Format(mvarSeries(lSeriesLoop).ScaleMinX) ', "0")
            Else
               sTxt = Format(mvarSeries(lSeriesLoop).ScaleMaxX) ', "0")
            End If
            sngTextWidth = dstDevice.TextWidth(sTxt)
            
            dstDevice.Line (mvarGraphLeft, sngCurrentY + (sTwipsPerPixelY))-(GraphLeft + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + sngTextHeight - sTwipsPerPixelY), mvarBackColor, BF
            'dstDevice.Line (mvarGraphLeft, sngCurrentY + (sngTextHeight / 2))-(GraphLeft + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2)), mvarBackColor, BF
            'LineAPI dstDevice, mvarGraphLeft, sngCurrentY + (sngTextHeight / 2), GraphLeft + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), mvarSeries(lSeriesLoop).LineSize, mvarBackColor, vbSolid
            
            dstDevice.CurrentY = sngCurrentY
            dstDevice.CurrentX = mvarGraphLeft
            dstDevice.Print sTxt
            
'Clear space for text
            'Axis Label
            sTxt = mvarSeries(lSeriesLoop).SeriesLabel
            sngTextWidth = dstDevice.TextWidth(sTxt)
            sngCurrentX = mvarGraphLeft + (mvarGraphRight - mvarGraphLeft - sngTextWidth) / 2
            dstDevice.Line (sngCurrentX - (sTwipsPerPixelX * 2), sngCurrentY + (sTwipsPerPixelY))-(sngCurrentX + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + sngTextHeight - sTwipsPerPixelY), mvarBackColor, BF
            'LineAPI dstDevice, sngCurrentX - (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), sngCurrentX + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), mvarSeries(lSeriesLoop).LineSize, vbBlue, vbSolid 'mvarBackColor, vbSolid
            'LineAPI dstDevice, sngCurrentX - (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), sngCurrentX + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), mvarSeries(lSeriesLoop).LineSize, lTempColor, vbSolid 'mvarBackColor, vbSolid
            
            dstDevice.CurrentY = sngCurrentY
            dstDevice.CurrentX = sngCurrentX
            dstDevice.Print sTxt
         
            'Right Scale
            If Not mvarSeries(lSeriesLoop).ScaleXReverse Then
               sTxt = Format(mvarSeries(lSeriesLoop).ScaleMaxX) ', "0")
            Else
               sTxt = Format(mvarSeries(lSeriesLoop).ScaleMinX) ', "0")
            End If
            sngTextWidth = dstDevice.TextWidth(sTxt)
            sngCurrentX = mvarGraphRight - dstDevice.TextWidth(sTxt)
            dstDevice.Line (sngCurrentX - (sTwipsPerPixelX * 2), sngCurrentY + (sTwipsPerPixelY))-(mvarGraphRight, sngCurrentY + sngTextHeight - sTwipsPerPixelY), mvarBackColor, BF
            'LineAPI dstDevice, sngCurrentX - (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), mvarGraphRight, sngCurrentY + (sngTextHeight / 2), mvarSeries(lSeriesLoop).LineSize, mvarBackColor, vbSolid
            'LineAPI dstDevice, sngCurrentX - (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), sngCurrentX + sngTextWidth + (sTwipsPerPixelX * 2), sngCurrentY + (sngTextHeight / 2), mvarSeries(lSeriesLoop).LineSize, mvarBackColor, vbSolid
            
            dstDevice.CurrentY = sngCurrentY
            dstDevice.CurrentX = sngCurrentX
            dstDevice.Print sTxt
                     
         End If
      Next
   End If
   
   'Y - Axis
   '=========
   
   If Not mvarYAxis.Reverse Then
      mvarGraphTop = objGraph.ScaleHeight - sMarginBottom - ((mvarYAxis.Min + sng_YDiff) * sFactorY)
      mvarGraphBottom = objGraph.ScaleHeight - sMarginBottom - ((mvarYAxis.Max + sng_YDiff) * sFactorY)
   Else
      mvarGraphTop = (mvarYAxis.Min + sng_YDiff) * sFactorY + sOffsetY
      mvarGraphBottom = (mvarYAxis.Max + sng_YDiff) * sFactorY + sOffsetY
   End If
   
   If mvarGraphTop > mvarGraphBottom Then
      sTemp = mvarGraphTop
      mvarGraphTop = mvarGraphBottom
      mvarGraphBottom = sTemp
   End If
   
   With mvarYAxis
      dstDevice.ForeColor = .Font.Color
      dstDevice.FontBold = .Font.Bold
   
      On Error Resume Next
      dstDevice.FontName = .Font.FontName
      On Error GoTo err_handler
      
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      dstDevice.FontSize = .Font.Size
      dstDevice.DrawStyle = .AxisLineStyle
   End With
   
   'For iVar = mvarYAxis.Min To mvarYAxis.Max + 1 Step mvarYAxis.Unit
   
   sngStepVar = mvarYAxis.Unit
   If sngStepVar = 0 Then
      sngStepVar = 1
   End If
   'For iVar = mvarYAxis.Min To mvarYAxis.Max + (mvarYAxis.Unit / 10) Step sngStepVar
   For iVar = mvarYAxis.Min To mvarYAxis.Max + 0.001 Step sngStepVar
      
      dstDevice.DrawStyle = vbSolid
      DrawCheckMark mvarXAxis.Min + sng_XDiff, iVar + sng_YDiff, False, mvarYAxis.AxisTickMark, True, mvarYAxis.AxisColor
      
      If mvarYAxis.ShowGridlines Then
         'dstDevice.DrawStyle = mvarYAxis.AxisLineStyle
         DrawLine mvarXAxis.Min + sng_XDiff, iVar + sng_YDiff, mvarXAxis.Max + sng_XDiff, iVar + sng_YDiff, mvarYAxis.AxisColor, 1, mvarYAxis.AxisLineStyle
      End If
      
      If mvarYAxis.ShowScale Then
         If Not mvarYAxis.Reverse Then
            dstDevice.CurrentY = dstDevice.ScaleHeight - sMarginBottom - (iVar + sng_YDiff) * sFactorY - (dstDevice.TextHeight(Format$(iVar)) / 2)
         Else
            dstDevice.CurrentY = (iVar + sng_YDiff) * sFactorY - (dstDevice.TextHeight(Format$(iVar)) / 2) + sOffsetY
         End If
         dstDevice.CurrentX = sOffsetX - dstDevice.TextWidth(Format$(iVar, sYFormat)) - (sTwipsPerPixelX * 2)
         dstDevice.Print Format$(iVar, sYFormat)
      End If
   Next

   
   'DrawBox mvarXAxis.Min + sng_XDiff, mvarYAxis.Min + sng_YDiff, mvarXAxis.Max + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarChartBorderColor, mvarChartBackColor  '&HCAFFFF

   DrawLine mvarXAxis.Min + sng_XDiff, mvarYAxis.Min + sng_YDiff, mvarXAxis.Max + sng_XDiff, mvarYAxis.Min + sng_YDiff, mvarChartBorderColor, 1    ',  mvarYAxis.AxisLineStyle
   DrawLine mvarXAxis.Min + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarXAxis.Max + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarChartBorderColor, 1    ',  mvarYAxis.AxisLineStyle

   DrawLine mvarXAxis.Min + sng_XDiff, mvarYAxis.Min + sng_YDiff, mvarXAxis.Min + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarChartBorderColor, 1    ',  mvarYAxis.AxisLineStyle
   DrawLine mvarXAxis.Max + sng_XDiff, mvarYAxis.Min + sng_YDiff, mvarXAxis.Max + sng_XDiff, mvarYAxis.Max + sng_YDiff, mvarChartBorderColor, 1     ',  mvarYAxis.AxisLineStyle


If m_DesignTime Then
   GoTo exit_sub
End If

   iOldFillColor = dstDevice.FillColor
   iOldFillStyle = dstDevice.FillStyle
   
   'Picture1.FillColor = vbRed
   'Picture1.FillStyle = vbFSSolid


   'Draw the series points
   For Each ASeries In mvarSeries
    If ASeries.Visible And (Not ASeries.Deleted) Then
      iVar = 0
   
      If ASeries.CanShift Then
         dblShiftDepth = ASeries.ShiftDepth
         dblShiftPressure = ASeries.ShiftPressure
      Else
         dblShiftDepth = 0
         dblShiftPressure = 0
      End If
      
      ReDim xArr(0)
      ReDim yArr(0)
      'Scatter
      
      bFirstPointInLine = True
lastX = 0
lastY = 0
bLastPointNotDrawn = False
      
      'Reset scale for drawing this series
      If mvarMultiScale And ASeries.ScaleMaxX <> 0 Then
         m_ViewXMin = ASeries.ScaleMinX
         m_ViewXMax = ASeries.ScaleMaxX
         
         sFactorX = 1
         On Error Resume Next
         If (ASeries.ScaleMaxX - ASeries.ScaleMinX) <> 0 Then
            sFactorX = (dstDevice.ScaleWidth - sOffsetX - sMarginRight) / (ASeries.ScaleMaxX - ASeries.ScaleMinX)
         End If
         On Error GoTo err_handler
         sng_XDiff = 0 - ASeries.ScaleMinX
      End If
            
      
      If mvarMultiScale And ASeries.ScaleXReverse Then
         m_MultiScaleXReverse = True
      Else
         m_MultiScaleXReverse = False
      End If
      
      If ASeries.ShowLine Then
         
         l_LineStyle = ASeries.LineStyle
         l_Color = ASeries.LineColor
         l_Size = ASeries.LineSize
         
         oPrevLineForeColor = objGraph.ForeColor
         oPrevLineDrawWidth = objGraph.DrawWidth
         oPrevLineDrawStyle = objGraph.DrawStyle
         
         objGraph.ForeColor = l_Color
         objGraph.DrawWidth = l_Size
         objGraph.DrawStyle = l_LineStyle
         
         For Each APoint In ASeries.SeriesPoints
            If Not mvarXAxis.LogScale Then
               sng_Temp = (APoint.X + dblShiftPressure) + sng_XDiff
            Else
               sng_Temp = (APoint.X + dblShiftPressure)
               If sng_Temp > 0 Then
                  sng_Temp = Log(sng_Temp * 10) / Log(10)
               Else
                  sng_Temp = 0
               End If
            End If
         
            DrawPointLine sng_Temp, (APoint.Y + dblShiftDepth) + sng_YDiff  ', l_Color, l_Size, l_LineStyle
         Next
         
         objGraph.ForeColor = oPrevLineForeColor
         objGraph.DrawWidth = oPrevLineDrawWidth
         objGraph.DrawStyle = oPrevLineDrawStyle

      End If
      
      m_MultiScaleXReverse = False
      
      If ASeries.ShowMarkers Then
         l_Size = ASeries.SeriesShapeSize
         l_Color = ASeries.SeriesShapeColor
         l_Shape = ASeries.SeriesShape
         l_MarkerBdr = ASeries.MarkerBorder
         l_MarkerDbrColor = ASeries.MarkerBorderColor
      End If
      
      bFirstPointInLine = True
      
      If ASeries.ShowMarkers Or ASeries.ShowDataLabel Or ASeries.ShowTrendline Then
         If mvarMultiScale And ASeries.ScaleXReverse Then
            m_MultiScaleXReverse = True
         Else
            m_MultiScaleXReverse = False
         End If
         
         For Each APoint In ASeries.SeriesPoints
         
            If Not mvarXAxis.LogScale Then
               sng_Temp = (APoint.X + dblShiftPressure) + sng_XDiff
            Else
               sng_Temp = (APoint.X + dblShiftPressure)
               If sng_Temp > 0 Then
                  sng_Temp = Log(sng_Temp * 10) / Log(10)
               Else
                  sng_Temp = 0
               End If
            End If
            
            If ASeries.ShowMarkers Then
               DrawPoint sng_Temp, (APoint.Y + dblShiftDepth) + sng_YDiff, l_Size, l_Color, l_Shape, l_MarkerBdr, l_MarkerDbrColor
            End If
      
            If ASeries.ShowDataLabel Then
               sDataLabel = ""
               If ASeries.DataLabelContents And dlSeriesLabel Then
                  sDataLabel = ASeries.SeriesLabel
               End If
               If ASeries.DataLabelContents And dlXValue Then
                  If sDataLabel <> "" Then
                     sDataLabel = sDataLabel & "," & Format(APoint.X + dblShiftPressure, "0.0")
                  Else
                     sDataLabel = Format(APoint.X + dblShiftPressure, "0.0")
                  End If
               End If
               If ASeries.DataLabelContents And dlYValue Then
                  If sDataLabel <> "" Then
                     sDataLabel = sDataLabel & "," & Format(APoint.Y + dblShiftDepth, "0.0")
                  Else
                     sDataLabel = Format(APoint.Y + dblShiftDepth, "0.0")
                  End If
               End If
               
               If sDataLabel <> "" Then
                  'Set font characteristics first
   On Error Resume Next
                  dstDevice.FontName = ASeries.DataLabelFont.FontName
   On Error GoTo err_handler
                  
                  dstDevice.ForeColor = ASeries.DataLabelFont.Color
                  dstDevice.FontBold = ASeries.DataLabelFont.Bold
                  dstDevice.FontItalic = ASeries.DataLabelFont.Italic
                  dstDevice.FontStrikethru = ASeries.DataLabelFont.Strikethru
                  dstDevice.FontUnderline = ASeries.DataLabelFont.Underline
                  dstDevice.FontSize = ASeries.DataLabelFont.Size
                  
                  If Not mvarXAxis.LogScale Then
                     dstDevice.CurrentX = ((APoint.X + dblShiftPressure) + sng_XDiff) * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
                  Else
                     sng_Temp = (APoint.X + dblShiftPressure) + sng_XDiff
                     If sng_Temp > 0 Then
                        sng_Temp = Log(sng_Temp * 10) / Log(10)
                     Else
                        sng_Temp = 0
                     End If
                     dstDevice.CurrentX = sng_Temp * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
                  End If
                  
                  Select Case ASeries.DataLabelHorizontalPos
                     Case hPositionRight  'To right of point
                        dstDevice.CurrentX = dstDevice.CurrentX + (sTwipsPerPixelX * 5)
                     Case hPositionLeft   'To left of point
                        dstDevice.CurrentX = dstDevice.CurrentX - (dstDevice.TextWidth(sDataLabel)) - (sTwipsPerPixelX * 5)
                  End Select
                  
                  sng_Temp = (APoint.Y + dblShiftDepth) + sng_YDiff
                  If Not mvarYAxis.Reverse Then
                     'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
                     sng_Temp = dstDevice.ScaleHeight - sMarginBottom - (sng_Temp * sFactorY) '+ sOffsetY
                  Else
                     sng_Temp = sng_Temp * sFactorY + sOffsetY
                  End If
                  sng_Temp = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2)
                  'dstDevice.CurrentY = (APoint.Y + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(sDataLabel) / 2) + (sTwipsPerPixelY * 7)
                  
                  Select Case ASeries.DataLabelVerticalPos
                     Case vPositionBelow   'Below point
                        dstDevice.CurrentY = sng_Temp + (sTwipsPerPixelY * 7)
                     Case vPositionAbove   'Above point
                        dstDevice.CurrentY = sng_Temp - (sTwipsPerPixelY * 7)
                  End Select
                  
                  'Below Point
                  'dstDevice.CurrentY = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2) + (sTwipsPerPixelY * 7)
                  'Above Point
                  'dstDevice.CurrentY = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2) - (sTwipsPerPixelY * 7)
                  
                  dstDevice.Print sDataLabel
               End If
            End If
         
            ReDim Preserve xArr(iVar)
            ReDim Preserve yArr(iVar)
         
            xArr(iVar) = APoint.X: yArr(iVar) = APoint.Y
         
            iVar = iVar + 1
         Next
      End If
      
      'Trend line
      If ASeries.ShowTrendline Then
'         DrawLine ASeries.SeriesPoints(1).X, ASeries.SeriesPoints(1).Y, ASeries.SeriesPoints(2).X, ASeries.SeriesPoints(2).Y, ASeries.TrendlineColor, ASeries.TrendlineSize
         LinRegsngArr xArr, yArr, sSlope, sYSection
         'LinRegsngArr yArr, xArr, sSlope, sYSection
         
         For iVar = 1 To ASeries.SeriesPoints.Count
            If iVar <> 1 Then
               If ASeries.SeriesPoints(iVar).X > sng_MaxX Then
                  sng_MaxX = ASeries.SeriesPoints(iVar).X
               End If
               If ASeries.SeriesPoints(iVar).X < sng_MinX Then
                  sng_MinX = ASeries.SeriesPoints(iVar).X
               End If
            Else
               sng_MinX = ASeries.SeriesPoints(iVar).X
               sng_MaxX = ASeries.SeriesPoints(iVar).X
            End If
         Next
         
         If Not mvarXAxis.LogScale Then
            ASeries.TrendA.X = (sng_MinX + dblShiftPressure) - ASeries.TrendForecastBackward
            ASeries.TrendA.Y = (sng_MinX + dblShiftPressure) * sSlope + sYSection + sng_YDiff
            ASeries.TrendB.X = (sng_MaxX + dblShiftPressure) + ASeries.TrendForecastBackward
            ASeries.TrendB.Y = (sng_MaxX + dblShiftPressure) * sSlope + sYSection + sng_YDiff
         Else
            If sng_MinX <> 0 Then
               ASeries.TrendA.X = Log((sng_MinX + dblShiftPressure) * 10) / Log(10)
            Else
               ASeries.TrendA.X = 0
            End If
            ASeries.TrendA.Y = (sng_MinX + dblShiftPressure) * sSlope + sYSection + sng_YDiff
            If sng_MaxX <> 0 Then
               ASeries.TrendB.X = Log((sng_MaxX + dblShiftPressure) * 10) / Log(10)
            Else
               ASeries.TrendB.X = 0
            End If
            ASeries.TrendB.Y = (sng_MaxX + dblShiftPressure) * sSlope + sYSection + sng_YDiff
         End If
         
'         Dim sKey As String
'         sKey = ""
'         On Error Resume Next
'         sKey = ASeries.Key
'         On Error GoTo 0
'         If sKey <> "xxGradxx" Then

            DrawLine ASeries.TrendA.X + sng_XDiff, ASeries.TrendA.Y, ASeries.TrendB.X + sng_XDiff, ASeries.TrendB.Y, ASeries.TrendlineColor, ASeries.TrendlineSize, ASeries.TrendLineStyle
            'DrawLine srcX + sng_XDiff, srcY, srcX + sng_XDiff, srcY, ASeries.TrendlineColor, ASeries.TrendlineSize, ASeries.TrendLineStyle

'         Else
'            Dim tmpDrawMode As Integer
'            Dim tmpDrawStyle As Integer
'            tmpDrawMode = Picture1.DrawMode
'            tmpDrawStyle = Picture1.DrawStyle
'            Picture1.DrawMode = vbNotXorPen
'            Picture1.DrawStyle = vbDot'
'
'            DrawLine ASeries.TrendA.x, ASeries.TrendA.y, ASeries.TrendB.x, ASeries.TrendB.y, ASeries.TrendlineColor, ASeries.TrendlineSize
'            Picture1.DrawMode = tmpDrawMode
'            Picture1.DrawStyle = tmpDrawStyle
'         End If
         
      End If
    
      m_MultiScaleXReverse = False
    
      'Reset scale back to normal
      If mvarMultiScale And ASeries.ScaleMaxX <> 0 Then
         m_ViewXMin = mvarXAxis.Min
         m_ViewXMax = mvarXAxis.Max
         
         sFactorX = (dstDevice.ScaleWidth - sOffsetX - sMarginRight) / (mvarXAxis.Max - mvarXAxis.Min)
         sng_XDiff = 0 - mvarXAxis.Min
      End If
    
    End If  'if ASeries.Visible then
   Next
   
   If Not (mvarSelectedPointsSeries Is Nothing) Then
      If mvarSelectedPointsSeries.SeriesPoints.Count > 0 Then
         
         If mvarSelectedPointsSeries.ShowMarkers Then
            l_Size = mvarSelectedPointsSeries.SeriesShapeSize
            l_Color = mvarSelectedPointsSeries.SeriesShapeColor
            l_Shape = mvarSelectedPointsSeries.SeriesShape
            l_MarkerBdr = mvarSelectedPointsSeries.MarkerBorder
            l_MarkerDbrColor = mvarSelectedPointsSeries.MarkerBorderColor
         
            bFirstPointInLine = True
         
            For Each APoint In mvarSelectedPointsSeries.SeriesPoints
            
               If Not mvarXAxis.LogScale Then
                  sng_Temp = APoint.X + sng_XDiff
               Else
                  sng_Temp = APoint.X
                  If sng_Temp > 0 Then
                     sng_Temp = Log(sng_Temp * 10) / Log(10)
                  Else
                     sng_Temp = 0
                  End If
               End If
               
               'If ASeries.ShowMarkers Then
                  DrawPoint sng_Temp, APoint.Y + sng_YDiff, l_Size, l_Color, l_Shape, l_MarkerBdr, l_MarkerDbrColor
               'End If
         
'               If ASeries.ShowDataLabel Then
'                  sDataLabel = ""
'                  If ASeries.DataLabelContents And dlSeriesLabel Then
'                     sDataLabel = ASeries.SeriesLabel
'                  End If
'                  If ASeries.DataLabelContents And dlXValue Then
'                     If sDataLabel <> "" Then
'                        sDataLabel = sDataLabel & "," & Format(APoint.X, "0.0")
'                     Else
'                        sDataLabel = Format(APoint.X, "0.0")
'                     End If
'                  End If
'                  If ASeries.DataLabelContents And dlYValue Then
'                     If sDataLabel <> "" Then
'                        sDataLabel = sDataLabel & "," & Format(APoint.Y, "0.0")
'                     Else
'                        sDataLabel = Format(APoint.Y, "0.0")
'                     End If
'                  End If
'
'                  If sDataLabel <> "" Then
'                     'Set font characteristics first
'                     dstDevice.FontName = ASeries.DataLabelFont.FontName
'                     dstDevice.ForeColor = ASeries.DataLabelFont.Color
'                     dstDevice.FontBold = ASeries.DataLabelFont.Bold
'                     dstDevice.FontItalic = ASeries.DataLabelFont.Italic
'                     dstDevice.FontStrikethru = ASeries.DataLabelFont.Strikethru
'                     dstDevice.FontUnderline = ASeries.DataLabelFont.Underline
'                     dstDevice.FontSize = ASeries.DataLabelFont.Size
'
'                     If Not mvarXAxis.LogScale Then
'                        dstDevice.CurrentX = (APoint.X + sng_XDiff) * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
'                     Else
'                        sng_Temp = APoint.X + sng_XDiff
'                        If sng_Temp > 0 Then
'                           sng_Temp = Log(sng_Temp * 10) / Log(10)
'                        Else
'                           sng_Temp = 0
'                        End If
'                        dstDevice.CurrentX = sng_Temp * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
'                     End If
'
'                     Select Case ASeries.DataLabelHorizontalPos
'                        Case hPositionRight  'To right of point
'                           dstDevice.CurrentX = dstDevice.CurrentX + (sTwipsPerPixelX * 5)
'                        Case hPositionLeft   'To left of point
'                           dstDevice.CurrentX = dstDevice.CurrentX - (dstDevice.TextWidth(sDataLabel)) - (sTwipsPerPixelX * 5)
'                     End Select
'
'                     sng_Temp = APoint.Y + sng_YDiff
'                     If Not mvarYAxis.Reverse Then
'                        'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
'                        sng_Temp = dstDevice.ScaleHeight - sMarginBottom - (sng_Temp * sFactorY) '+ sOffsetY
'                     Else
'                        sng_Temp = sng_Temp * sFactorY + sOffsetY
'                     End If
'                     sng_Temp = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2)
'                     'dstDevice.CurrentY = (APoint.Y + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(sDataLabel) / 2) + (sTwipsPerPixelY * 7)
'
'                     Select Case ASeries.DataLabelVerticalPos
'                        Case vPositionBelow   'Below point
'                           dstDevice.CurrentY = sng_Temp + (sTwipsPerPixelY * 7)
'                        Case vPositionAbove   'Above point
'                           dstDevice.CurrentY = sng_Temp - (sTwipsPerPixelY * 7)
'                     End Select
'
'                     'Below Point
'                     'dstDevice.CurrentY = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2) + (sTwipsPerPixelY * 7)
'                     'Above Point
'                     'dstDevice.CurrentY = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2) - (sTwipsPerPixelY * 7)
'
'                     dstDevice.Print sDataLabel
'                  End If
'               End If
            
'               ReDim Preserve xArr(iVar)
'               ReDim Preserve yArr(iVar)
'
'               xArr(iVar) = APoint.X: yArr(iVar) = APoint.Y
'
'               iVar = iVar + 1
            Next
         End If
         
         
      End If
   End If
   
Dim oLine As CLine

Dim srcX As Double, dstX As Double
Dim srcY As Double, dstY As Double

   'Line Objects
   For iVar = 1 To mvarLines.Count
      Set oLine = mvarLines(iVar)
      With oLine
         srcX = .PtA.X: srcY = .PtA.Y
         dstX = .PtB.X: dstY = .PtB.Y
      
         If srcX < mvarXAxis.Min Or srcX > mvarXAxis.Max Then 'Or (srcX - sng_XDiff) > mvarXAxis.Max Then
            'srcX = srcX - sng_XDiff
            If srcX < mvarXAxis.Min Then
               srcX = mvarXAxis.Min
            Else
               srcX = mvarXAxis.Max
            End If
            'srcY = (srcX * sSlope) + sYSection
            
            'Normalize
            'srcX = srcX + sng_XDiff
            'srcY = srcY + sng_YDiff
         End If
         
         If srcY < mvarYAxis.Min Or srcY > mvarYAxis.Max Then
            If srcY < mvarYAxis.Min Then
               srcY = mvarYAxis.Min
            Else
               srcY = mvarYAxis.Max
            End If
            'srcX = (srcY - sYSection) / sSlope
         End If
         If dstX < mvarXAxis.Min Or dstX > mvarXAxis.Max Then
            If dstX < mvarXAxis.Min Then
               dstX = mvarXAxis.Min
            Else
               dstX = mvarXAxis.Max
            End If
            'dstY = (dstX * sSlope) + sYSection
         End If
         If dstY < mvarYAxis.Min Or dstY > mvarYAxis.Max Then
            If dstY < mvarYAxis.Min Then
               dstY = mvarYAxis.Min
            Else
               dstY = mvarYAxis.Max
            End If
            'dstX = (dstY - sYSection) / sSlope
         End If
      
          If (srcX = mvarXAxis.Min And dstX = mvarXAxis.Min) Or (srcX = mvarXAxis.Max And dstX = mvarXAxis.Max) Or (srcY = mvarYAxis.Min And dstY = mvarYAxis.Min) Or (srcY = mvarYAxis.Max And dstY = mvarYAxis.Max) Then
            'Line on boundary
          Else
            'DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size, .LineStyle
            DrawLine srcX + sng_XDiff, srcY + sng_YDiff, dstX + sng_XDiff, dstY + sng_YDiff, .Color, .Size, .LineStyle
            
            '.X = (srcX + sng_XDiff) * sFactorX + sOffsetX
            
            If Not mvarXAxis.LogScale Then
               .X = (srcX + sng_XDiff) * sFactorX + sOffsetX  '+ (sTwipsPerPixelX * 7)
               .Width = ((dstX + sng_XDiff) * sFactorX + sOffsetX) - .X
            Else
               sng_Temp = srcX + sng_XDiff
               If sng_Temp > 0 Then
                  sng_Temp = Log(sng_Temp * 10) / Log(10)
               Else
                  sng_Temp = 0
               End If
               .X = sng_Temp * sFactorX + sOffsetX  '+ (sTwipsPerPixelX * 7)
            
               sng_Temp = dstX + sng_XDiff
               If sng_Temp > 0 Then
                  sng_Temp = Log(sng_Temp * 10) / Log(10)
               Else
                  sng_Temp = 0
               End If
               .Width = ((sng_Temp) * sFactorX + sOffsetX) - .X
            End If
            
            If Not mvarYAxis.Reverse Then
               .Y = objGraph.ScaleHeight - sMarginBottom - ((srcY + sng_YDiff) * sFactorY)
               .Height = (objGraph.ScaleHeight - sMarginBottom - ((dstY + sng_YDiff) * sFactorY)) - .Y
               If srcY = dstY Then
                  .Height = 1
               End If
            Else
               .Y = (srcY + sng_YDiff) * sFactorY + sOffsetY
               .Height = ((dstY + sng_YDiff) * sFactorY + sOffsetY) - .Y
               If srcY = dstY Then
                  .Height = 1
               End If
            End If
            
            
            
            
            'If oTrend.Key <> "xxGradxx" Then
            If .Label.Caption <> "" Then
   On Error Resume Next
               dstDevice.FontName = .Label.Font.FontName
   On Error GoTo err_handler
               dstDevice.ForeColor = .Label.Font.Color
               dstDevice.FontBold = .Label.Font.Bold
               dstDevice.FontItalic = .Label.Font.Italic
               dstDevice.FontStrikethru = .Label.Font.Strikethru
               dstDevice.FontUnderline = .Label.Font.Underline
               dstDevice.FontSize = .Label.Font.Size
               
               'sng_MidX = ((.PointA.X + 0.5 * (.PointB.X - .PointA.X))) + sng_XDiff * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
               'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
               sng_MidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
               If mvarXAxis.LogScale = True Then
                  sng_MidY = Log(sng_MidX) * 8.493068 + 125.9045
                  sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oLine.Caption) / 2)
                  sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oLine.Label.Caption) / 2)
               Else
                  'sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
                  If dstY >= srcY Then
                     sng_MidY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oLine.Label.Caption) / 2)
                  Else
                     sng_MidY = (dstY + 0.5 * (srcY - dstY) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oLine.Label.Caption) / 2)
                  End If
               End If
               sng_MidX = sng_MidX * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)

               If Not mvarXAxis.LogScale Then
                  sng_MidX = (srcX + sng_XDiff) * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
               
                  Select Case .LabelHorizontalPos
                     Case hPositionRight  'To right of point
                        sng_MidX = (dstX + sng_XDiff) * sFactorX + sOffsetX  '+ (sTwipsPerPixelX * 7)
                        sng_MidX = sng_MidX + (sTwipsPerPixelX) + (sTwipsPerPixelX)
                     Case hPositionLeft   'To left of point
                        sng_MidX = (srcX + sng_XDiff) * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
                        sng_MidX = sng_MidX - (dstDevice.TextWidth(oLine.Label.Caption)) - (sTwipsPerPixelX) ' * 5)
                     Case hPositionAlignLeft   'Left align
                        sng_MidX = (srcX + sng_XDiff) * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
                        sng_MidX = sng_MidX
                     Case hPositionAlignRight
                        sng_MidX = (dstX + sng_XDiff) * sFactorX + sOffsetX
                        sng_MidX = sng_MidX - (dstDevice.TextWidth(oLine.Label.Caption)) - (sTwipsPerPixelX)
                     Case hPositionCenter
                        sng_MidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
                        sng_MidX = sng_MidX * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 5)
                        
                        sng_MidX = sng_MidX - (dstDevice.TextWidth(oLine.Label.Caption)) * 0.5
                        
                     Case Else
                        sng_MidX = sng_MidX
                  End Select
               Else
                  sng_Temp = srcX + sng_XDiff
                  If sng_Temp > 0 Then
                     sng_Temp = Log(sng_Temp * 10) / Log(10)
                  Else
                     sng_Temp = 0
                  End If
                  sng_MidX = sng_Temp * sFactorX + sOffsetX '+ (sTwipsPerPixelX * 7)
               End If
               
               If (.LabelVerticalPos <> vPositionNone) Or .Label.Top = 0 Then
                  sng_Temp = srcY + sng_YDiff
                  If Not mvarYAxis.Reverse Then
                     'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
                     sng_Temp = dstDevice.ScaleHeight - sMarginBottom - (sng_Temp * sFactorY) '+ sOffsetY
                  Else
                     sng_Temp = sng_Temp * sFactorY + sOffsetY
                  End If
                  sng_Temp = sng_Temp - (dstDevice.TextHeight(oLine.Label.Caption) / 2)
                  
                  Select Case .LabelVerticalPos
                     Case vPositionBelow   'Below point
                        sng_Temp = sng_Temp + (sTwipsPerPixelY * 7)
                     Case vPositionAbove   'Above point
                        sng_Temp = sng_Temp - (sTwipsPerPixelY * 7)
                  End Select
                  sng_MidY = sng_Temp
               'ElseIf (.LabelVerticalPos = vPositionOffsetAbove) Then
               '   sng_MidY = .Label.Top
               Else
                  sng_MidY = .Label.Top
               End If
               
               'If TypeName(dstDevice) = "Printer" Then
               '   dstDevice.CurrentX = sng_MidX
               '   dstDevice.CurrentY = sng_MidY
               '   dstDevice.Print oTrend.Caption
               'Else
                  'dstDevice.CurrentX = sng_MidX
                  .Label.Leftx = sng_MidX
                  If .LabelVerticalPos = vPositionOffsetAbove Then
                     'dstDevice.CurrentY = sng_MidY '.Y + .Label.OffsetY
                     sng_MidY = .Y + .Label.OffsetY
                     .Label.Top = .Y + .Label.OffsetY
                  Else
                     'dstDevice.CurrentY = sng_MidY
                     .Label.Top = sng_MidY
                  End If
                  
                  'Tag line
                  '---------
                  'DrawLine srcX + sng_XDiff, srcY + sng_YDiff, dstX + sng_XDiff, dstY + sng_YDiff, vbBack, .Size, vbDot
                  If .TagLineVisible Then
                     If Not mvarYAxis.Reverse Then
                        DrawLine dstX + sng_XDiff, dstY + sng_YDiff, (.Label.Leftx - sOffsetX) / sFactorX, ((.Label.Top - objGraph.ScaleHeight + sMarginBottom) / sFactorY) * -1, .TagLineColor, .TagLineSize, .TagLineStyle
                     Else
                        DrawLine dstX + sng_XDiff, dstY + sng_YDiff, (.Label.Leftx - sOffsetX) / sFactorX, (.Label.Top - sOffsetY) / sFactorY, .TagLineColor, .TagLineSize, .TagLineStyle
                     End If
                  End If
                  
                  .Label.Wide = dstDevice.TextWidth(oLine.Label.Caption)
                  .Label.Height = dstDevice.TextHeight(oLine.Label.Caption)
                  If .Label.BackColor <> -1 Then
                     If .Label.BorderColor <> -1 Then
                        DrawAbsoluteBox .Label.Leftx, .Label.Top + Screen.TwipsPerPixelY, .Label.Leftx + .Label.Wide, .Label.Top + .Label.Height - Screen.TwipsPerPixelY, .Label.BorderColor, .Label.BackColor
                     Else
                        DrawAbsoluteBox .Label.Leftx, .Label.Top + Screen.TwipsPerPixelY, .Label.Leftx + .Label.Wide, .Label.Top + .Label.Height - Screen.TwipsPerPixelY, .Label.BackColor, .Label.BackColor
                     End If
                     'DrawBox .PtA.X, .PtA.Y, .PtA.X + .Label.Wide, .PtA.Y + .Label.Height, .Label.BackColor, .Label.BackColor
                  Else
                     If .Label.BorderColor <> -1 Then
                        DrawAbsoluteBorder .Label.Leftx, .Label.Top + Screen.TwipsPerPixelY, .Label.Leftx + .Label.Wide, .Label.Top + .Label.Height - Screen.TwipsPerPixelY, .Label.BorderColor
                     End If
                  End If
                  dstDevice.CurrentY = sng_MidY '.Y + .Label.OffsetY
                  dstDevice.CurrentX = sng_MidX
                  dstDevice.ForeColor = .Label.Font.Color

                  dstDevice.Print oLine.Label.Caption
                  
               'End If
            'Else
            '   DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
            '   DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            End If
          End If  'Line on boundary
      
      End With
   Next
   
   Call DrawTrendLines(dstDevice)
   Call FindIntersections
   
   Call DrawLineObjects(dstDevice)
   
   Call DrawTextObjects(dstDevice)
   
   dstDevice.FillColor = iOldFillColor
   dstDevice.FillStyle = iOldFillStyle


   DrawGraphText

   DrawGraphLegend
   
   If TypeName(dstDevice) = "Printer" Then 'Picture
      If MsgBox("Print Document", vbQuestion Or vbYesNo) = vbNo Then
         dstDevice.KillDoc
      Else
         dstDevice.EndDoc
      End If
   End If

exit_sub:
   bRedrawing = False
   
   Exit Sub

err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".ReDrawIt" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
   Resume
End Sub



Private Sub DrawGraphLegend()
Dim hPen As Long, hPenOld As Long
Dim hbrush As Long, hbrushOld As Long

Dim sLineY As Double
Dim sPlotY As Double
Dim sLegendWidth As Double
Dim sng_Width As Double
Dim sng_Height As Double
Dim nLines As Long

Dim oFontName As String
Dim oFontSize As Long
Dim oFontBold As Boolean
Dim oFontItalic As Boolean
Dim oForeColor As Long
Dim oFontStrikethru As Boolean
Dim oFontUnderline As Boolean

Dim objSeries As CSeries
Dim objTrend As CTrend
Dim sTxt As String

Dim dblX As Double
Dim dblY As Double

Dim dblLeftX As Double
Dim dblTopY As Double
Dim dblLineSpacing As Double

On Error Resume Next

   'Legend
   '=======

   If Not mvarGraphLegend.Visible Then
      Exit Sub
   End If
   
   'Save current settings
   oFontName = objGraph.FontName
   oFontSize = objGraph.FontSize
   oFontBold = objGraph.FontBold
   oFontItalic = objGraph.FontItalic
   oForeColor = objGraph.ForeColor
   oFontStrikethru = objGraph.FontStrikethru
   oFontUnderline = objGraph.FontUnderline
   
On Error GoTo err_handler
   
   objGraph.FontName = mvarGraphLegend.Font.FontName
   objGraph.FontBold = mvarGraphLegend.Font.Bold
   objGraph.FontItalic = mvarGraphLegend.Font.Italic
   objGraph.FontStrikethru = mvarGraphLegend.Font.Strikethru
   objGraph.FontUnderline = mvarGraphLegend.Font.Underline
   objGraph.FontSize = mvarGraphLegend.Font.Size
   objGraph.ForeColor = mvarGraphLegend.Font.Color
   
   'Calculate Legend space
   '=======================
   
   'dblLineSpacing = (sTwipsPerPixelY * 0)
   dblLineSpacing = (sTwipsPerPixelY * -1)
   sng_Height = 0
   sng_Width = 0
   nLines = 0
   
   For Each objSeries In mvarSeries
      If objSeries.ShowInLegend And objSeries.Visible And (Not objSeries.Deleted) And (Not objSeries.SpecialSeries) Then
         nLines = nLines + 1
         sTxt = objSeries.SeriesLabel
         If sTxt = "" Then
            sTxt = "NoName"
         End If
         sng_Height = sng_Height + objGraph.TextHeight(sTxt)
         If sng_Width < objGraph.TextWidth(sTxt) Then
            sng_Width = objGraph.TextWidth(sTxt)
         End If
      End If
   Next
   
   For Each objTrend In mvarTrends
      If objTrend.ShowInLegend And objTrend.Visible Then
         nLines = nLines + 1
         sTxt = objTrend.TrendLabel
         If sTxt = "" Then
            sTxt = "NoName"
         End If

         sng_Height = sng_Height + objGraph.TextHeight(sTxt)
         If sng_Width < objGraph.TextWidth(sTxt) Then
            sng_Width = objGraph.TextWidth(sTxt)
         End If
      End If
   Next
   
'   For Each objSeries In mvarSeries
'      If objSeries.ShowTrendline Then
'         nLines = nLines + 1
'         sng_Height = sng_Height + objGraph.TextHeight(objSeries.TrendlineLabel)
'         If sng_Width < objGraph.TextWidth(objSeries.TrendlineLabel) Then
'            sng_Width = objGraph.TextWidth(objSeries.TrendlineLabel)
'         End If
'      End If
'   Next
      
   If nLines = 0 Then
      GoTo exit_sub
   End If
   
   'sng_Height = sng_Height + (nLines - 1) * (objGraph.TextHeight("TextHeight") / 8) 'Spacing
   sng_Height = sng_Height + (nLines - 1) * dblLineSpacing  'Spacing
   
   'sng_Height = sng_Height + objGraph.TextHeight("TextHeight") 'add extra line
   
   sng_Width = sng_Width + (sTwipsPerPixelX * 30) + (sTwipsPerPixelX * 20)
   sng_Height = sng_Height + (sTwipsPerPixelY * 10) '+ (sTwipsPerPixelY * 5)
   
   mvarGraphLegend.Width = sng_Width
   mvarGraphLegend.Height = sng_Height
   
   With mvarGraphLegend
      Select Case .HAlign
         Case hAlignNone
            .X = .X
         Case hAlignLeft
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
         Case hAlignCenter
            .X = sOffsetX + ((objGraph.ScaleWidth - sMarginRight - sOffsetX) - sng_Width) / 2
         Case hAlignRight
            .X = objGraph.ScaleWidth - sMarginRight - sng_Width - (sTwipsPerPixelX * 5) '15)
         Case Else
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
      End Select
      
      Select Case .VAlign
         Case vAlignNone
            .Y = .Y
         Case vAlignTop
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
         Case vAlignCenter
            .Y = sOffsetY + ((objGraph.ScaleHeight - sMarginBottom - sOffsetY) - sng_Height) / 2
         Case vAlignBottom
            .Y = objGraph.ScaleHeight - sMarginBottom - sng_Height - (sTwipsPerPixelY * 5) '15)
            If TypeName(objGraph) <> "Printer" Then
'x               .Y = .Y - StatusBar1.Height
            End If
         Case Else
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
      End Select
      
   End With
   
   'Draw Legend Frame
   '==================
   With mvarGraphLegend
   
      dblLeftX = .X + .OffsetX
      dblTopY = .Y + .OffsetY
   
      hPen = CreatePen(PS_SOLID, 1, mvarGraphLegend.BorderColor)
      hbrush = CreateSolidBrush(mvarGraphLegend.BackColor)
      hPenOld = SelectObject(objGraph.hdc, hPen)
      hbrushOld = SelectObject(objGraph.hdc, hbrush)
      
      If TypeName(objGraph) <> "Printer" Then
         'RoundRect objGraph.hdc, (.X + .OffsetX) / sTwipsPerPixelX, (.Y + .OffsetY) / sTwipsPerPixelY, (.X / sTwipsPerPixelX) + (sng_Width / sTwipsPerPixelX) + .OffsetX, (.Y / sTwipsPerPixelY) + (sng_Height / sTwipsPerPixelY) + .OffsetY, 10, 10
         RoundRect objGraph.hdc, dblLeftX / sTwipsPerPixelX, dblTopY / sTwipsPerPixelY, (dblLeftX + sng_Width) / sTwipsPerPixelX, (dblTopY + sng_Height) / sTwipsPerPixelY, 10, 10
      Else
         RoundRect objGraph.hdc, dblLeftX / sTwipsPerPixelX, dblTopY / sTwipsPerPixelY, (dblLeftX + sng_Width) / sTwipsPerPixelX, (dblTopY + sng_Height) / sTwipsPerPixelY, 20, 20
      End If
      
      'Clean up
      SelectObject objGraph.hdc, hPenOld
      SelectObject objGraph.hdc, hbrushOld
      DeleteObject hPen
      DeleteObject hbrush
   End With
   
   
   'Draw the legend
   '================
   With objGraph
      objGraph.CurrentY = dblTopY + (sTwipsPerPixelY * 5) 'mvarGraphLegend.Y + (sTwipsPerPixelX * 5)
      
      For Each objSeries In mvarSeries
         If objSeries.ShowInLegend And objSeries.Visible And (Not objSeries.Deleted) And (Not objSeries.SpecialSeries) Then
            
            sTxt = objSeries.SeriesLabel
            If sTxt = "" Then
               sTxt = "NoName"
            End If
               
            objGraph.CurrentX = dblLeftX + (sTwipsPerPixelX * 15) 'mvarGraphLegend.X + (sTwipsPerPixelX * 15)
            
            sLineY = (objGraph.CurrentY \ 15) * 15
            
            bInLegend = True
            sPlotY = sLineY + (((.TextHeight(objSeries.SeriesLabel) / 2) \ sTwipsPerPixelY) + 0) * sTwipsPerPixelY
            
            If objSeries.ShowLine Then
               'DrawLine .CurrentX - (sTwipsPerPixelX * 5), sPlotY, .CurrentX + (sTwipsPerPixelX * 5), sPlotY, objSeries.LineColor, objSeries.LineSize, objSeries.LineStyle
               DrawLine .CurrentX - (sTwipsPerPixelX * 7), sPlotY, .CurrentX + (sTwipsPerPixelX * 8), sPlotY, objSeries.LineColor, objSeries.LineSize, objSeries.LineStyle
            End If
            
            If objSeries.ShowMarkers Then
               objGraph.CurrentX = dblLeftX + (sTwipsPerPixelX * 15) 'mvarGraphLegend.X + (sTwipsPerPixelX * 15)
               If objSeries.SeriesShape <> stLine Then
                  DrawPoint .CurrentX, sPlotY, objSeries.SeriesShapeSize, objSeries.SeriesShapeColor, objSeries.SeriesShape, objSeries.MarkerBorder, objSeries.MarkerBorderColor
               Else
                  'DrawLine .CurrentX - (sTwipsPerPixelX * 5), sPlotY, .CurrentX + (sTwipsPerPixelX * 5), sPlotY, objSeries.SeriesShapeColor, objSeries.SeriesShapeSize ', objSeries.TrendLineStyle
                  DrawLine .CurrentX - (sTwipsPerPixelX * 7), sPlotY, .CurrentX + (sTwipsPerPixelX * 8), sPlotY, objSeries.SeriesShapeColor, objSeries.SeriesShapeSize ', objSeries.TrendLineStyle
               End If
            End If
            
            If objSeries.ShowTrendline Then
               '.CurrentX = mvarGraphLegend.x + (sTwipsPerPixelX * 5)
               .CurrentX = dblLeftX + (sTwipsPerPixelX * 3) 'mvarGraphLegend.X + (sTwipsPerPixelX * 3)
               'sPlotY = sLineY + (((.TextHeight(objSeries.SeriesLabel) / 2) \ sTwipsPerPixelY) + 0) * sTwipsPerPixelY
               'DrawLine .CurrentX, sPlotY, .CurrentX + (sTwipsPerPixelX * 20), sPlotY, objSeries.TrendlineColor, objSeries.TrendlineSize, objSeries.TrendLineStyle
               DrawLine .CurrentX, sPlotY, .CurrentX + (sTwipsPerPixelX * 30), sPlotY, objSeries.TrendlineColor, objSeries.TrendlineSize, objSeries.TrendLineStyle
            End If
            
            If objSeries.ShiftDepth <> 0 Or objSeries.ShiftPressure <> 0 Then
               'Draw Shift symbol
               
'               .CurrentX = ((mvarGraphLegend.X \ 15) * 15) + (sTwipsPerPixelX * 25)
'               '.CurrentY = (sLineY \ 15) * 15
'
'               sPlotY = sPlotY - (sTwipsPerPixelY * 1)
'               DrawLine .CurrentX, sPlotY, .CurrentX + (sTwipsPerPixelX * 3), sPlotY
'               .CurrentX = ((mvarGraphLegend.X \ 15) * 15) + (sTwipsPerPixelX * 26)
'               DrawLine .CurrentX, sPlotY - (sTwipsPerPixelY * 1), .CurrentX, sPlotY + (sTwipsPerPixelY * 2)
'
'               sPlotY = sPlotY + (sTwipsPerPixelY * 3)
'               .CurrentX = ((mvarGraphLegend.X \ 15) * 15) + (sTwipsPerPixelX * 25)
'               DrawLine .CurrentX, sPlotY, .CurrentX + (sTwipsPerPixelX * 3), sPlotY
            
               'dblX = ((mvarGraphLegend.X \ 15) * 15) + (sTwipsPerPixelX * 25)
               dblX = ((dblLeftX \ 15) * 15) + (sTwipsPerPixelX * 25)
               dblY = sLineY + (sTwipsPerPixelY * 3)
               objGraph.PSet (dblX + sTwipsPerPixelX, dblY), vbRed
               objGraph.PSet (dblX + (sTwipsPerPixelX * 2), dblY), vbRed
               objGraph.PSet (dblX + (sTwipsPerPixelX * 3), dblY), vbRed
               objGraph.PSet (dblX + (sTwipsPerPixelX * 4), dblY), vbRed

               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX + (sTwipsPerPixelX * 3), dblY), vbRed
               objGraph.PSet (dblX + (sTwipsPerPixelX * 4), dblY), vbRed

               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX + (sTwipsPerPixelX * 2), dblY), vbRed
               objGraph.PSet (dblX + (sTwipsPerPixelX * 4), dblY), vbRed

               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX + (sTwipsPerPixelX * 1), dblY), vbRed
               objGraph.PSet (dblX + (sTwipsPerPixelX * 4), dblY), vbRed
               
               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX, dblY), vbRed
               
               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX, dblY), vbRed
               
               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX, dblY), vbRed
               
               dblY = dblY + sTwipsPerPixelY
               objGraph.PSet (dblX, dblY), vbRed
               
            End If
            
            bInLegend = False
            
            .CurrentX = dblLeftX + (sTwipsPerPixelX * 33) 'mvarGraphLegend.X + (sTwipsPerPixelX * 33)
            .CurrentY = sLineY
            
            objGraph.Print sTxt
            
            'Spacing
            '.CurrentY = .CurrentY + (.TextHeight(sTxt) / 8)
            .CurrentY = .CurrentY + dblLineSpacing
         End If
      Next
      
      
      For Each objTrend In mvarTrends
         If objTrend.ShowInLegend And objTrend.Visible Then
            
            sTxt = objTrend.TrendLabel
            If sTxt = "" Then
               sTxt = "NoName"
            End If
            
            objGraph.CurrentX = dblLeftX + (sTwipsPerPixelX * 15) 'mvarGraphLegend.X + (sTwipsPerPixelX * 15)
            
            sLineY = objGraph.CurrentY
            
            bInLegend = True
            sPlotY = sLineY + (((.TextHeight(objTrend.TrendLabel) / 2) \ sTwipsPerPixelY) + 0) * sTwipsPerPixelY
            
            'DrawLine .CurrentX - (sTwipsPerPixelX * 5), sPlotY, .CurrentX + (sTwipsPerPixelX * 5), sPlotY, objTrend.Color, objTrend.Size, objTrend.LineStyle
            DrawLine .CurrentX - (sTwipsPerPixelX * 7), sPlotY, .CurrentX + (sTwipsPerPixelX * 8), sPlotY, objTrend.Color, objTrend.Size, objTrend.LineStyle
            
            bInLegend = False
            
            .CurrentX = dblLeftX + (sTwipsPerPixelX * 30) 'mvarGraphLegend.X + (sTwipsPerPixelX * 30)
            .CurrentY = sLineY
            
            objGraph.Print sTxt
            
            'Spacing
            '.CurrentY = .CurrentY + (.TextHeight(sTxt) / 8)
            .CurrentY = .CurrentY + dblLineSpacing
         End If
      Next
      
'      For Each objSeries In mvarSeries
'         If objSeries.ShowTrendline Then
'            sLineY = .CurrentY
'
'            .CurrentX = mvarGraphLegend.X + (sTwipsPerPixelX * 5)
'
'            bInLegend = True
'            sPlotY = sLineY + (((objGraph.TextHeight(objSeries.SeriesLabel) / 2) \ sTwipsPerPixelY) + 0) * sTwipsPerPixelY
'            DrawLine .CurrentX, sPlotY, .CurrentX + (sTwipsPerPixelX * 20), sPlotY, objSeries.TrendlineColor, objSeries.TrendlineSize
'            bInLegend = False
'
'            .CurrentX = mvarGraphLegend.X + (sTwipsPerPixelX * 30)
'            .CurrentY = sLineY
'
'            objGraph.Print objSeries.TrendlineLabel
'
'            'Spacing
'            .CurrentY = .CurrentY + (.TextHeight(objSeries.TrendlineLabel) / 8)
'         End If
'      Next
   End With
   
exit_sub:
   objGraph.FontName = oFontName
   objGraph.FontSize = oFontSize
   objGraph.FontBold = oFontBold
   objGraph.FontItalic = oFontItalic
   objGraph.ForeColor = oForeColor
   objGraph.FontStrikethru = oFontStrikethru
   objGraph.FontUnderline = oFontUnderline
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawGraphLegend()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
   
End Sub


Private Sub DrawGraphText()
Dim txtTitles() As String
Dim txtSubTitles() As String

Dim lWidth As Double
Dim lHeight As Double
Dim nLines As Integer
   
Dim oFontName As String
Dim oFontSize As Long
Dim oFontBold As Boolean
Dim oFontItalic As Boolean
Dim oForeColor As Long
Dim oFontStrikethru As Boolean
Dim oFontUnderline As Boolean
Dim iVar As Long
Dim jVar As Long

Dim hPen As Long, hPenOld As Long
Dim hbrush As Long, hbrushOld As Long

Dim lBorderGapX As Long
Dim lBorderGapY As Long
Dim oSize As Size
Dim sWrk As String

Dim dblLeftX As Double
Dim dblTopY As Double

   On Error Resume Next
   
   'Graph Text
   '===========
   
   If Not mvarGraphText.Visible Then
      Exit Sub
   End If
   
   lBorderGapX = 4
   lBorderGapY = 4
   
   oFontName = objGraph.FontName
   oFontSize = objGraph.FontSize
   oFontBold = objGraph.FontBold
   oFontItalic = objGraph.FontItalic
   oForeColor = objGraph.ForeColor
   oFontStrikethru = objGraph.FontStrikethru
   oFontUnderline = objGraph.FontUnderline
      
   On Error GoTo err_handler
      
   With mvarGraphText
      
'         Label1.Alignment = vbCenter
'         Label1.FontSize = .Font.Size
'         Label1.FontItalic = .Font.Italic
'         Label1.FontName = .Font.FontName
'         Label1.FontBold = .Font.Bold
'         Label1.FontStrikethru = .Font.Strikethru
'         Label1.FontUnderline = .Font.Underline
'         Label1.ForeColor = .Font.Color
'         Label1.Caption = mvarGraphText.Caption
'
'         Label1.Width = Label1.Width + (sTwipsPerPixelX * 20)
'
'         Select Case .HAlign
'            Case Left
'               .X = sOffsetX + (sTwipsPerPixelX * 15)
'            Case Center
'               '.X =  (sTwipsPerPixelX * 5)
'               .X = sOffsetX + ((dstDevice.ScaleWidth - sMarginRight - sOffsetX) - Label1.Width) / 2 '(sTwipsPerPixelX * 5) - Label1.Width
'            Case Right
'               .X = dstDevice.ScaleWidth - sMarginRight - (sTwipsPerPixelX * 15) - Label1.Width
'            Case Else
'               .X = sOffsetX + (sTwipsPerPixelX * 15)
'         End Select
'
'         Select Case .VAlign
'            Case Top
'               .Y = sOffsetY + (sTwipsPerPixelY * 15)
'            Case Bottom
'               .Y = dstDevice.ScaleHeight - sMarginBottom - Label1.Height - (sTwipsPerPixelY * 15)
'               If TypeName(dstDevice) <> "Printer" Then
'                  .Y = .Y - StatusBar1.Height
'               End If'
'
'            Case Else
'               .Y = sOffsetY + (sTwipsPerPixelY * 15)
'         End Select
'
'         Label1.Move .X, .Y
'         Shape1.Move Label1.Left, Label1.Top, Label1.Width, Label1.Height
'         Shape1.BackColor = .BackColor
      
      objGraph.CurrentX = .X
      objGraph.CurrentY = .Y
      
      lWidth = 0
      lHeight = 0
      
      objGraph.FontName = mvarGraphText.TitleFont.FontName
      objGraph.FontSize = mvarGraphText.TitleFont.Size
      objGraph.FontBold = mvarGraphText.TitleFont.Bold
      objGraph.FontItalic = mvarGraphText.TitleFont.Italic
      objGraph.ForeColor = mvarGraphText.TitleFont.Color
      objGraph.FontStrikethru = mvarGraphText.TitleFont.Strikethru
      objGraph.FontUnderline = mvarGraphText.TitleFont.Underline
      
      nLines = 0
      If (mvarGraphText.TitleMask And tmUser) = tmUser Then
         txtTitles = Split(mvarGraphText.Title, vbLf)
      Else
         sWrk = ""
         If (mvarGraphText.TitleMask And tmWellName) = tmWellName Then
            sWrk = sWrk & vbCr & m_szWellPath
         End If
         If (mvarGraphText.TitleMask And tmSuite) = tmSuite Then
            sWrk = sWrk & vbCr & m_szSuite
         End If
         If (mvarGraphText.TitleMask And tmView) = tmView Then
            sWrk = sWrk & vbCr & m_szViewTitle
         End If
         If (mvarGraphText.TitleMask And tmAuthor) = tmAuthor Then
            sWrk = sWrk & vbCr & m_szAuthor
         End If
         If (mvarGraphText.TitleMask And tmCreated) = tmCreated Then
            sWrk = sWrk & vbCr & m_szCreated
         End If
         If (mvarGraphText.TitleMask And tmModified) = tmModified Then
            sWrk = sWrk & vbCr & m_szModified
         End If
         sWrk = Mid$(sWrk, 2)
         txtTitles = Split(sWrk, vbLf)
      End If
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            If lWidth < objGraph.TextWidth(txtSubTitles(jVar)) Then
               lWidth = objGraph.TextWidth(txtSubTitles(jVar))
            End If
            nLines = nLines + 1
         Next
      Next
      lHeight = lHeight + (nLines * objGraph.TextHeight("TextHeight"))
      
      objGraph.FontName = mvarGraphText.SubTitleFont.FontName
      objGraph.FontSize = mvarGraphText.SubTitleFont.Size
      objGraph.FontBold = mvarGraphText.SubTitleFont.Bold
      objGraph.FontItalic = mvarGraphText.SubTitleFont.Italic
      objGraph.ForeColor = mvarGraphText.SubTitleFont.Color
      objGraph.FontStrikethru = mvarGraphText.SubTitleFont.Strikethru
      objGraph.FontUnderline = mvarGraphText.SubTitleFont.Underline
      
      nLines = 0
      'txtTitles = Split(mvarGraphText.SubTitle, vbLf)
      If (mvarGraphText.SubTitleMask And tmUser) = tmUser Then
         txtTitles = Split(mvarGraphText.SubTitle, vbLf)
      Else
         sWrk = ""
         If (mvarGraphText.SubTitleMask And tmWellName) = tmWellName Then
            sWrk = sWrk & vbCr & m_szWellPath
         End If
         If (mvarGraphText.SubTitleMask And tmSuite) = tmSuite Then
            sWrk = sWrk & vbCr & m_szSuite
         End If
         If (mvarGraphText.SubTitleMask And tmView) = tmView Then
            sWrk = sWrk & vbCr & m_szViewTitle
         End If
         If (mvarGraphText.SubTitleMask And tmAuthor) = tmAuthor Then
            sWrk = sWrk & vbCr & m_szAuthor
         End If
         If (mvarGraphText.SubTitleMask And tmCreated) = tmCreated Then
            sWrk = sWrk & vbCr & m_szCreated
         End If
         If (mvarGraphText.SubTitleMask And tmModified) = tmModified Then
            sWrk = sWrk & vbCr & m_szModified
         End If
         sWrk = Mid$(sWrk, 2)
         txtTitles = Split(sWrk, vbLf)
      End If
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            If lWidth < objGraph.TextWidth(txtSubTitles(jVar)) Then
               lWidth = objGraph.TextWidth(txtSubTitles(jVar))
            End If
            nLines = nLines + 1
         Next
      Next
      lHeight = lHeight + (nLines * objGraph.TextHeight("TextHeight"))
      
      objGraph.FontName = mvarGraphText.TextFont.FontName
      objGraph.FontSize = mvarGraphText.TextFont.Size
      objGraph.FontBold = mvarGraphText.TextFont.Bold
      objGraph.FontItalic = mvarGraphText.TextFont.Italic
      objGraph.ForeColor = mvarGraphText.TextFont.Color
      objGraph.FontStrikethru = mvarGraphText.TextFont.Strikethru
      objGraph.FontUnderline = mvarGraphText.TextFont.Underline
      
      nLines = 0
      'txtTitles = Split(mvarGraphText.Text, vbLf)
      If (mvarGraphText.TextMask And tmUser) = tmUser Then
         txtTitles = Split(mvarGraphText.Text, vbLf)
      Else
         sWrk = ""
         If (mvarGraphText.TextMask And tmWellName) = tmWellName Then
            sWrk = sWrk & vbCr & m_szWellPath
         End If
         If (mvarGraphText.TextMask And tmSuite) = tmSuite Then
            sWrk = sWrk & vbCr & m_szSuite
         End If
         If (mvarGraphText.TextMask And tmView) = tmView Then
            sWrk = sWrk & vbCr & m_szViewTitle
         End If
         If (mvarGraphText.TextMask And tmAuthor) = tmAuthor Then
            sWrk = sWrk & vbCr & m_szAuthor
         End If
         If (mvarGraphText.TextMask And tmCreated) = tmCreated Then
            sWrk = sWrk & vbCr & m_szCreated
         End If
         If (mvarGraphText.TextMask And tmModified) = tmModified Then
            sWrk = sWrk & vbCr & m_szModified
         End If
         sWrk = Mid$(sWrk, 2)
         txtTitles = Split(sWrk, vbLf)
      End If
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            'If GetTextExtentPoint32(objGraph.hdc, txtSubTitles(jVar), Len(txtSubTitles(jVar)), oSize) <> 0 Then
            '   oSize.cx = oSize.cx * sTwipsPerPixelX
            '   oSize.cy = oSize.cy * sTwipsPerPixelY
            '   If lWidth < oSize.cx Then
            '      lWidth = oSize.cx
            '   End If
            'End If
            If lWidth < objGraph.TextWidth(txtSubTitles(jVar)) Then
               lWidth = objGraph.TextWidth(txtSubTitles(jVar))
            End If
            nLines = nLines + 1
         Next
      Next
      
      lHeight = lHeight + (nLines * objGraph.TextHeight("TextHeight"))
      
      'lHeight = lHeight + (sTwipsPerPixelY * 20)
      'lWidth = lWidth + (sTwipsPerPixelX * 20)
      lHeight = lHeight + (sTwipsPerPixelY * (lBorderGapY * 2))
      lWidth = lWidth + (sTwipsPerPixelX * (lBorderGapX * 2))
      
      mvarGraphText.Width = lWidth
      mvarGraphText.Height = lHeight
   
      
      Select Case .HAlign
         Case hAlignNone
            .X = .X
         Case hAlignLeft
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
         Case hAlignCenter
            '.X =  (sTwipsPerPixelX * 5)
            .X = sOffsetX + ((objGraph.ScaleWidth - sMarginRight - sOffsetX) - lWidth) / 2
         Case hAlignRight
            .X = objGraph.ScaleWidth - sMarginRight - lWidth - (sTwipsPerPixelX * 5) '15)
         Case Else
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
      End Select
      
      Select Case .VAlign
         Case vAlignNone
            .Y = .Y
         Case vAlignTop
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
         Case vAlignCenter
            .Y = sOffsetY + ((objGraph.ScaleHeight - sMarginBottom - sOffsetY) - lHeight) / 2
         Case vAlignBottom
            .Y = objGraph.ScaleHeight - sMarginBottom - lHeight - (sTwipsPerPixelY * 5) '15)
            If TypeName(objGraph) <> "Printer" Then
'x               .Y = .Y - StatusBar1.Height
            End If
         Case Else
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
      End Select
            
      dblLeftX = .X + .OffsetX
      dblTopY = .Y + .OffsetY
      
      'Draw Text Frame
      hPen = CreatePen(PS_SOLID, 1, .BorderColor)
      hbrush = CreateSolidBrush(.BackColor)
      hPenOld = SelectObject(objGraph.hdc, hPen)
      hbrushOld = SelectObject(objGraph.hdc, hbrush)
      
      If TypeName(objGraph) <> "Printer" Then
         RoundRect objGraph.hdc, dblLeftX / sTwipsPerPixelX, dblTopY / sTwipsPerPixelY, (dblLeftX + lWidth) / sTwipsPerPixelX, (dblTopY + lHeight) / sTwipsPerPixelY, 10, 10
      Else
         'RoundRect objGraph.hdc, dblLeftX / sTwipsPerPixelX, dblTopY / sTwipsPerPixelY, (.X / sTwipsPerPixelX) + (lWidth / sTwipsPerPixelX), (.Y / sTwipsPerPixelY) + (lHeight / sTwipsPerPixelY), 20, 20
         RoundRect objGraph.hdc, dblLeftX / sTwipsPerPixelX, dblTopY / sTwipsPerPixelY, (dblLeftX + lWidth) / sTwipsPerPixelX, (dblTopY + lHeight) / sTwipsPerPixelY, 20, 20
      End If
      
      'Clean up
      SelectObject objGraph.hdc, hPenOld
      SelectObject objGraph.hdc, hbrushOld
      DeleteObject hPen
      DeleteObject hbrush
      
'DrawAbsoluteBox .X + (sTwipsPerPixelX * lBorderGapX), .Y + (sTwipsPerPixelY * lBorderGapY), .X + (sTwipsPerPixelX * lBorderGapX) + lWidth - (sTwipsPerPixelX * (lBorderGapX * 2)), .Y + (sTwipsPerPixelY * lBorderGapY) + lHeight - (sTwipsPerPixelY * (lBorderGapY * 2)), &HC0C0C0, &HC0C0C0

      'objGraph.CurrentY = .Y + (sTwipsPerPixelY * lBorderGapY) '10)
      objGraph.CurrentY = dblTopY + (sTwipsPerPixelY * lBorderGapY) '10)
      
      objGraph.FontName = mvarGraphText.TitleFont.FontName
      objGraph.FontSize = mvarGraphText.TitleFont.Size
      objGraph.FontBold = mvarGraphText.TitleFont.Bold
      objGraph.FontItalic = mvarGraphText.TitleFont.Italic
      objGraph.ForeColor = mvarGraphText.TitleFont.Color
      objGraph.FontStrikethru = mvarGraphText.TitleFont.Strikethru
      objGraph.FontUnderline = mvarGraphText.TitleFont.Underline
      
      'txtTitles = Split(mvarGraphText.Title, vbLf)
      If (mvarGraphText.TitleMask And tmUser) = tmUser Then
         txtTitles = Split(mvarGraphText.Title, vbLf)
      Else
         sWrk = ""
         If (mvarGraphText.TitleMask And tmWellName) = tmWellName Then
            sWrk = sWrk & vbCr & m_szWellPath
         End If
         If (mvarGraphText.TitleMask And tmSuite) = tmSuite Then
            sWrk = sWrk & vbCr & m_szSuite
         End If
         If (mvarGraphText.TitleMask And tmView) = tmView Then
            sWrk = sWrk & vbCr & m_szViewTitle
         End If
         If (mvarGraphText.TitleMask And tmAuthor) = tmAuthor Then
            sWrk = sWrk & vbCr & m_szAuthor
         End If
         If (mvarGraphText.TitleMask And tmCreated) = tmCreated Then
            sWrk = sWrk & vbCr & m_szCreated
         End If
         If (mvarGraphText.TitleMask And tmModified) = tmModified Then
            sWrk = sWrk & vbCr & m_szModified
         End If
         sWrk = Mid$(sWrk, 2)
         txtTitles = Split(sWrk, vbLf)
      End If
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            'objGraph.CurrentX = .X + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.CurrentX = dblLeftX + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.Print txtSubTitles(jVar)
         Next
      Next
      
      objGraph.FontName = mvarGraphText.SubTitleFont.FontName
      objGraph.FontSize = mvarGraphText.SubTitleFont.Size
      objGraph.FontBold = mvarGraphText.SubTitleFont.Bold
      objGraph.FontItalic = mvarGraphText.SubTitleFont.Italic
      objGraph.ForeColor = mvarGraphText.SubTitleFont.Color
      objGraph.FontStrikethru = mvarGraphText.SubTitleFont.Strikethru
      objGraph.FontUnderline = mvarGraphText.SubTitleFont.Underline
      
      'txtTitles = Split(mvarGraphText.SubTitle, vbLf)
      If (mvarGraphText.SubTitleMask And tmUser) = tmUser Then
         txtTitles = Split(mvarGraphText.SubTitle, vbLf)
      Else
         sWrk = ""
         If (mvarGraphText.SubTitleMask And tmWellName) = tmWellName Then
            sWrk = sWrk & vbCr & m_szWellPath
         End If
         If (mvarGraphText.SubTitleMask And tmSuite) = tmSuite Then
            sWrk = sWrk & vbCr & m_szSuite
         End If
         If (mvarGraphText.SubTitleMask And tmView) = tmView Then
            sWrk = sWrk & vbCr & m_szViewTitle
         End If
         If (mvarGraphText.SubTitleMask And tmAuthor) = tmAuthor Then
            sWrk = sWrk & vbCr & m_szAuthor
         End If
         If (mvarGraphText.SubTitleMask And tmCreated) = tmCreated Then
            sWrk = sWrk & vbCr & m_szCreated
         End If
         If (mvarGraphText.SubTitleMask And tmModified) = tmModified Then
            sWrk = sWrk & vbCr & m_szModified
         End If
         sWrk = Mid$(sWrk, 2)
         txtTitles = Split(sWrk, vbLf)
      End If
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            'objGraph.CurrentX = .X + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.CurrentX = dblLeftX + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.Print txtSubTitles(jVar)
         Next
      Next
      
      objGraph.FontName = mvarGraphText.TextFont.FontName
      objGraph.FontSize = mvarGraphText.TextFont.Size
      objGraph.FontBold = mvarGraphText.TextFont.Bold
      objGraph.FontItalic = mvarGraphText.TextFont.Italic
      objGraph.ForeColor = mvarGraphText.TextFont.Color
      objGraph.FontStrikethru = mvarGraphText.TextFont.Strikethru
      objGraph.FontUnderline = mvarGraphText.TextFont.Underline
      
      'txtTitles = Split(mvarGraphText.Text, vbLf)
      If (mvarGraphText.TextMask And tmUser) = tmUser Then
         txtTitles = Split(mvarGraphText.Text, vbLf)
      Else
         sWrk = ""
         If (mvarGraphText.TextMask And tmWellName) = tmWellName Then
            sWrk = sWrk & vbCr & m_szWellPath
         End If
         If (mvarGraphText.TextMask And tmSuite) = tmSuite Then
            sWrk = sWrk & vbCr & m_szSuite
         End If
         If (mvarGraphText.TextMask And tmView) = tmView Then
            sWrk = sWrk & vbCr & m_szViewTitle
         End If
         If (mvarGraphText.TextMask And tmAuthor) = tmAuthor Then
            sWrk = sWrk & vbCr & m_szAuthor
         End If
         If (mvarGraphText.TextMask And tmCreated) = tmCreated Then
            sWrk = sWrk & vbCr & m_szCreated
         End If
         If (mvarGraphText.TextMask And tmModified) = tmModified Then
            sWrk = sWrk & vbCr & m_szModified
         End If
         sWrk = Mid$(sWrk, 2)
         txtTitles = Split(sWrk, vbLf)
      End If
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            'objGraph.CurrentX = .X + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.CurrentX = dblLeftX + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.Print txtSubTitles(jVar)
         Next
      Next
      
   
   End With

exit_sub:
   'Restore previous settings
   objGraph.FontName = oFontName
   objGraph.FontSize = oFontSize
   objGraph.FontBold = oFontBold
   objGraph.FontItalic = oFontItalic
   objGraph.ForeColor = oForeColor
   objGraph.FontStrikethru = oFontStrikethru
   objGraph.FontUnderline = oFontUnderline
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawGraphText()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub

End Sub


Private Sub DrawCheckMark(ByVal srcX As Single, ByVal srcY As Single, ByVal bXAxis As Boolean, ByVal TickMark As TickMarkConstants, Optional ByVal bMajor As Boolean = False, Optional ByVal colr = vbBlack, Optional ByVal LineWidth = 1)
Dim iOldDrawWidth As Integer
Dim oOldGrapObj As Object
Dim dstX As Single
Dim dstY As Single

On Error Resume Next

   If LineWidth < 1 Then LineWidth = 1
   If LineWidth > 10 Then LineWidth = 10
   
'   If bInLegend Then
'      Set oOldGrapObj = objGraph
'      Set objGraph = picLegend
'   End If
   
   iOldDrawWidth = objGraph.DrawWidth
   objGraph.DrawWidth = LineWidth
   
On Error GoTo err_handler

   If Not bInLegend Then
      srcX = srcX * sFactorX + sOffsetX
      dstX = srcX
      
      If bXAxis Then
         srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
         dstY = srcY
      Else
         If Not mvarYAxis.Reverse Then
            srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
            dstY = srcY
         Else
            srcY = srcY * sFactorY + sOffsetY
            dstY = srcY
         End If
      End If
      
      If Not bXAxis Then
         If TickMark = tmOutside Or TickMark = tmCross Then
            srcX = srcX - (sTwipsPerPixelX * 3)
            If bMajor Then
               srcX = srcX - (sTwipsPerPixelX * 2)
            End If
         End If
         If TickMark = tmInside Or TickMark = tmCross Then
            dstX = dstX + (sTwipsPerPixelX * 3)
            If bMajor Then
               dstX = dstX + (sTwipsPerPixelX * 2)
            End If
         End If
      Else
         If TickMark = tmOutside Or TickMark = tmCross Then
            srcY = srcY + (sTwipsPerPixelY * 3)
            If bMajor Then
               srcY = srcY + (sTwipsPerPixelY * 2)
            End If
         End If
         If TickMark = tmInside Or TickMark = tmCross Then
            dstY = dstY - (sTwipsPerPixelY * 3)
            If bMajor Then
               dstY = dstY - (sTwipsPerPixelY * 2)
            End If
         End If
      End If
   
   End If
   
   objGraph.Line (srcX, srcY)-(dstX, dstY), colr
   
exit_sub:
   objGraph.DrawWidth = iOldDrawWidth
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawCheckMark()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
End Sub


Sub DrawLine(ByVal srcX As Single, ByVal srcY As Single, ByVal dstX As Single, ByVal dstY, Optional ByVal colr = vbBlack, Optional ByVal LineWidth = 1, Optional ByVal LineStyle As DrawStyleConstants = vbSolid)
Attribute DrawLine.VB_HelpID = 2609
Dim iOldDrawWidth As Integer
Dim oOldGrapObj As Object
Dim iOldDrawStyle As DrawStyleConstants

On Error Resume Next
   If LineWidth < 1 Then LineWidth = 1
   If LineWidth > 10 Then LineWidth = 10
   
'   If bInLegend Then
'      Set oOldGrapObj = objGraph
'      Set objGraph = picLegend
'   End If
   
   iOldDrawWidth = objGraph.DrawWidth
   iOldDrawStyle = objGraph.DrawStyle
   objGraph.DrawWidth = LineWidth
   objGraph.DrawStyle = LineStyle
   
On Error GoTo err_handler
   If Not bInLegend Then
      
      srcX = srcX * sFactorX + sOffsetX
      dstX = dstX * sFactorX + sOffsetX
      
      If Not mvarYAxis.Reverse Then
         srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
         dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
      Else
         srcY = srcY * sFactorY + sOffsetY
         dstY = dstY * sFactorY + sOffsetY
      End If
   End If
   
'On Error Resume Next
   'objGraph.Line (CDbl(srcX), CDbl(srcY))-(CDbl(dstX), CDbl(dstY)), colr
   If srcX = dstX And srcY = dstY Then
      picGraph.PSet (dstX, dstY), colr
   Else
      If LineStyle = vbSolid And LineWidth = 1 Then
         'LineAPI objGraph, srcX, srcY, dstX, dstY, LineWidth, colr, LineStyle
         objGraph.Line (CDbl(srcX), CDbl(srcY))-(CDbl(dstX), CDbl(dstY)), colr
      Else
         LineAPI objGraph, srcX, srcY, dstX, dstY, LineWidth, colr, LineStyle
      End If
   End If
   
   objGraph.CurrentX = dstX
   objGraph.CurrentY = dstY
   
exit_sub:
   objGraph.DrawWidth = iOldDrawWidth
   objGraph.DrawStyle = iOldDrawStyle
'   If bInLegend Then
'      Set objGraph = picLegend
'   End If
   Exit Sub

err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawLine()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub

End Sub


Private Sub DrawPoint(ByVal X As Double, ByVal Y As Double, ByVal lRad As Long, ByVal lColr As Long, ByVal iShape As ShapeTypeConstants, Optional ByVal bBorder As Boolean = False, Optional lBorderColr As Long = vbBlack)
Dim x1Cor As Double, y1Cor As Double, x2Cor As Double, y2Cor As Double, x3Cor As Double, y3Cor As Double
Dim oFillColr As Long
Dim oFillStyle As Integer
Dim oDrawWidth As Integer
Dim oOldGraphObj As Object
Dim iVar
Dim bDontDrawPoint As Boolean
Dim bGotPriorSettings As Boolean
Dim bRemapXY As Boolean

Dim sStartX As Double
Dim sStartY As Double

Static thisX As Double
Static thisY As Double

Dim xArr() As Double
Dim yArr() As Double
Dim sSlope As Double, sYSection As Double
Dim sPixXbyRad As Double
Dim sPixYbyRad As Double

On Error Resume Next
   'If iShape >= 50 Then
   '   Stop
   'End If
   
   sPixXbyRad = sTwipsPerPixelX * lRad
   sPixYbyRad = sTwipsPerPixelY * lRad
   
   thisX = X - sng_XDiff
   thisY = Y - sng_YDiff
   
   On Error GoTo err_handler
   
   If Not bInLegend Then
      
      If iShape <> stTickYAxis Then
         'If (X - sng_XDiff) < mvarXAxis.Min Or (X - sng_XDiff) > mvarXAxis.Max Then
         If ((X - sng_XDiff) < m_ViewXMin) Or ((X - sng_XDiff) > m_ViewXMax) Then
            If iShape = stLine Then
               bDontDrawPoint = True
            Else
               GoTo exit_sub
            End If
         End If
      End If
         
      If iShape <> stTickXAxis Then
         'If ((Y - sng_YDiff) < mvarYAxis.Min) Or ((Y - sng_YDiff) > mvarYAxis.Max) Then
         If ((Y - sng_YDiff) < m_ViewYMin) Or ((Y - sng_YDiff) > m_ViewYMax) Then
            If iShape = stLine Then
               bDontDrawPoint = True
            Else
               GoTo exit_sub
            End If
         End If
      End If
      
      If Not m_MultiScaleXReverse Then
         X = X * sFactorX + sOffsetX
      Else
         X = objGraph.ScaleWidth - sMarginRight - (X * sFactorX)
      End If
      
      If Not mvarYAxis.Reverse Then
         'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
         Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY) '+ sOffsetY
      Else
         Y = Y * sFactorY + sOffsetY
      End If
   End If
   
'   If bInLegend Then
'      Set oOldGraphObj = objGraph
'      Set objGraph = picLegend
'   End If
   
   If lRad <= 0 Then
      picGraph.PSet (X, Y), lColr
      GoTo exit_sub
   End If
   
   oFillColr = objGraph.FillColor
   oFillStyle = objGraph.FillStyle
   oDrawWidth = objGraph.DrawWidth
   
   bGotPriorSettings = True
   '
   
      
   If bBorder Then
      x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
      y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
      x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
      y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
      If iShape = stBox Then
         x1Cor = x1Cor - sTwipsPerPixelX
         y1Cor = y1Cor - sTwipsPerPixelY
         x2Cor = x2Cor + sTwipsPerPixelX
         y2Cor = y2Cor + sTwipsPerPixelY
      End If
      
      objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lBorderColr, BF
      
      If iShape = stBox Then
         x1Cor = x1Cor + sTwipsPerPixelX
         y1Cor = y1Cor + sTwipsPerPixelY
         x2Cor = x2Cor - sTwipsPerPixelX
         y2Cor = y2Cor - sTwipsPerPixelY
      End If
   End If
   
   Select Case iShape
   
      Case stCircle    'Circle
         objGraph.FillColor = lColr
         objGraph.FillStyle = vbFSSolid
         objGraph.Circle (X, Y), sPixXbyRad, lColr ' (sTwipsPerPixelX * lRad), lColr
   
      Case stTube       'Tube
         objGraph.FillColor = lColr
         objGraph.FillStyle = vbFSTransparent
         objGraph.Circle (X, Y), sPixXbyRad, lColr '(sTwipsPerPixelX * lRad), lColr
      
      Case stBox    'Box
   
         x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr, BF
   
      Case stDiamond    'Diamond
         For iVar = 1 To lRad
            x1Cor = X - (sTwipsPerPixelX * iVar)
            y1Cor = Y - (sTwipsPerPixelY * iVar)
            x2Cor = X + (sTwipsPerPixelX * iVar)
            y2Cor = Y + (sTwipsPerPixelY * iVar)
            
            objGraph.Line (X, y1Cor)-(x1Cor, Y), lColr
            objGraph.Line (x1Cor, Y)-(X, y2Cor), lColr
            objGraph.Line (X, y2Cor)-(x2Cor, Y), lColr
            objGraph.Line (x2Cor, Y)-(X, y1Cor), lColr
         Next
         objGraph.Circle (X, Y), 1, lColr
   
      Case stCross    'Cross (Aster)
         x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         'oDrawWidth = Picture1.DrawWidth
         'Picture1.DrawWidth = 2
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         objGraph.Line (x2Cor, y2Cor)-(x1Cor, y1Cor), lColr 'Reverse each line (to get proper length)
         objGraph.Line (x2Cor, y1Cor)-(x1Cor, y2Cor), lColr
         objGraph.Line (x1Cor, y2Cor)-(x2Cor, y1Cor), lColr
         objGraph.Line (X, y1Cor)-(X, y2Cor), lColr
         objGraph.Line (X, y2Cor)-(X, y1Cor), lColr
         objGraph.Line (x1Cor, Y)-(x2Cor, Y), lColr
         objGraph.Line (x2Cor, Y)-(x1Cor, Y), lColr
         'Picture1.DrawWidth = oDrawWidth
   
      Case stTriangle    'Triangle
         For iVar = 1 To lRad
            x1Cor = X
            y1Cor = Y - (sTwipsPerPixelY * iVar)
            
            x2Cor = X + (sTwipsPerPixelX * iVar)
            y2Cor = Y + (sTwipsPerPixelY * iVar)
            
            x3Cor = X - (sTwipsPerPixelX * iVar)
            y3Cor = y2Cor 'Y + (sTwipsPerPixelY * iVar)
            
            objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
            objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
            objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
         Next
      
      Case stTriangleDn     'Triangle Down (Filled)
         For iVar = 1 To lRad
            x1Cor = X
            y1Cor = Y + (sTwipsPerPixelY * iVar)
            
            x2Cor = X + (sTwipsPerPixelX * iVar)
            y2Cor = Y - (sTwipsPerPixelY * iVar)
            
            x3Cor = X - (sTwipsPerPixelX * iVar)
            y3Cor = y2Cor 'Y - (sTwipsPerPixelY * iVar)
            
            objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
            objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
            objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
         Next
      
      Case stTriangleLeft  'Triangle Left (Filled)
         For iVar = 1 To lRad
            x1Cor = X - (sTwipsPerPixelY * iVar)   'LeftPoint
            y1Cor = Y
            
            x2Cor = X + (sTwipsPerPixelX * iVar)   'RightTop
            y2Cor = Y - (sTwipsPerPixelY * iVar)
            
            x3Cor = x2Cor 'X + (sTwipsPerPixelX * iVar)   'RightBot
            y3Cor = Y + (sTwipsPerPixelY * iVar)
            
            objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
            objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr 'RightFlat
            objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
         Next
      
      Case stTriangleRight   'Triangle Right (Filled)
         For iVar = 1 To lRad
            x1Cor = X + (sTwipsPerPixelY * iVar)   'RightPoint
            y1Cor = Y
            
            x2Cor = X - (sTwipsPerPixelX * iVar)   'LeftTop
            y2Cor = Y - (sTwipsPerPixelY * iVar)
            
            x3Cor = x2Cor 'X - (sTwipsPerPixelX * iVar)   'LeftBot
            y3Cor = Y + (sTwipsPerPixelY * iVar)
            
            objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
            objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
            objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
         Next
      
      Case stBoxOpen
         x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr, B 'F
      
      Case stDiamondOpen
         x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (X, y1Cor)-(x1Cor, Y), lColr
         objGraph.Line (x1Cor, Y)-(X, y2Cor), lColr
         objGraph.Line (X, y2Cor)-(x2Cor, Y), lColr
         objGraph.Line (x2Cor, Y)-(X, y1Cor), lColr
      
      Case stTriangleOpen
         x1Cor = X
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         x3Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y3Cor = y2Cor
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
         objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
      
      Case stTriangleDnOpen
         x1Cor = X
         y1Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         x3Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y3Cor = y2Cor
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
         objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
      
      Case stTriangleLeftOpen
         x1Cor = X - sPixYbyRad '(sTwipsPerPixelY * lRad)   'LeftPoint
         y1Cor = Y
         
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)   'RightTop
         y2Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         x3Cor = x2Cor                          'RightBot
         y3Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr 'RightFlat
         objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
      
      Case stTriangleRightOpen
         x1Cor = X + sPixYbyRad '(sTwipsPerPixelY * lRad)   'RightPoint
         y1Cor = Y
         
         x2Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)   'LeftTop
         y2Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         x3Cor = x2Cor 'X - (sTwipsPerPixelX * iVar)   'LeftBot
         y3Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
         objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
      
      Case stPlus
         x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (X, y1Cor)-(X, y2Cor), lColr   'Horiz
         objGraph.Line (X, y2Cor)-(X, y1Cor), lColr   'Draw again (reverse)
         objGraph.Line (x1Cor, Y)-(x2Cor, Y), lColr   'Vert
         objGraph.Line (x2Cor, Y)-(x1Cor, Y), lColr   'Draw again (reverse)

      Case stCrossX  'X
         x1Cor = X - sPixXbyRad '(sTwipsPerPixelX * lRad)
         y1Cor = Y - sPixYbyRad '(sTwipsPerPixelY * lRad)
         x2Cor = X + sPixXbyRad '(sTwipsPerPixelX * lRad)
         y2Cor = Y + sPixYbyRad '(sTwipsPerPixelY * lRad)
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr '\
         objGraph.Line (x2Cor, y2Cor)-(x1Cor, y1Cor), lColr 'Draw again (reverse)
         objGraph.Line (x2Cor, y1Cor)-(x1Cor, y2Cor), lColr '/
         objGraph.Line (x1Cor, y2Cor)-(x2Cor, y1Cor), lColr 'Draw again (reverse)
      
      
      Case stTickXAxis
         x1Cor = X
         x2Cor = X
         
         y1Cor = (sng_YDiff * sFactorY) + sOffsetY + (sTwipsPerPixelY * 1)
         y2Cor = y1Cor + (sTwipsPerPixelY * 4)
         
         objGraph.DrawWidth = lRad
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
      
      Case stTickYAxis
         x1Cor = (sng_XDiff * sFactorX) + sOffsetX + (sTwipsPerPixelX * 1)
         x2Cor = x1Cor + (sTwipsPerPixelX * 4)
         
         y1Cor = Y
         y2Cor = Y
         
         'oDrawWidth = objGraph.DrawWidth
         objGraph.DrawWidth = lRad
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         'objGraph.DrawWidth = oDrawWidth
      
      Case stLine
         If Not bInLegend Then
'            If bLastPointNotDrawn And bDontDrawPoint Then
'               GoTo exit_sub
'            End If
            
            If bLastPointNotDrawn Or bDontDrawPoint Then
               If bFirstPointInLine Then
                  bFirstPointInLine = False
                  GoTo exit_sub
               End If
               
               ReDim xArr(1)
               ReDim yArr(1)
               
               xArr(0) = lastX
               xArr(1) = thisX
               yArr(0) = lastY
               yArr(1) = thisY
               
               LinRegsngArr xArr, yArr, sSlope, sYSection
               
               bRemapXY = False
               If bLastPointNotDrawn Then
                  
                  If lastX < m_ViewXMin Then 'mvarXAxis.Min Then
                     sStartX = m_ViewXMin 'mvarXAxis.Min
                     sStartY = sStartX * sSlope + sYSection '+ sng_YDiff
                     bRemapXY = True
                     
                     If sStartY < m_ViewYMin Then 'mvarYAxis.Min Then
                        sStartY = m_ViewYMin 'mvarYAxis.Min
                        sStartX = (sStartY - sYSection)
                        If sSlope <> 0 Then
                           sStartX = sStartX / sSlope
                        Else
                           sStartX = 0
                        End If
                     ElseIf sStartY > m_ViewYMax Then 'mvarYAxis.Max Then
                        sStartY = m_ViewYMax 'mvarYAxis.Max
                        sStartX = (sStartY - sYSection)
                        If sSlope <> 0 Then
                           sStartX = sStartX / sSlope
                        Else
                           sStartX = 0
                        End If
                     
                     End If
                     
                  ElseIf lastX > m_ViewXMax Then 'mvarXAxis.Max Then
                     sStartX = m_ViewXMax 'mvarXAxis.Max
                     sStartY = sStartX * sSlope + sYSection '+ sng_YDiff
                     bRemapXY = True
                     
                     If sStartY < m_ViewYMin Then 'mvarYAxis.Min Then
                        sStartY = m_ViewYMin 'mvarYAxis.Min
                        sStartX = (sStartY - sYSection)
                        If sSlope <> 0 Then
                           sStartX = sStartX / sSlope
                        Else
                           sStartX = 0
                        End If
                     ElseIf sStartY > m_ViewYMax Then 'mvarYAxis.Max Then
                        sStartY = m_ViewYMax 'mvarYAxis.Max
                        sStartX = (sStartY - sYSection)
                        If sSlope <> 0 Then
                           sStartX = sStartX / sSlope
                        Else
                           sStartX = 0
                        End If
                     
                     End If
                     
                  ElseIf lastY < m_ViewYMin Then 'mvarYAxis.Min Then
                     sStartY = m_ViewYMin 'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                     bRemapXY = True
                  ElseIf lastY > m_ViewYMax Then 'mvarYAxis.Max Then
                     sStartY = m_ViewYMax 'mvarYAxis.Max
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                     bRemapXY = True
                  End If
               
                  If bRemapXY Then
                     sStartX = sStartX + sng_XDiff
                     sStartX = sStartX * sFactorX + sOffsetX
                     
                     sStartY = sStartY + sng_YDiff
                     If mvarYAxis.Reverse Then
                        sStartY = sStartY * sFactorY + sOffsetY
                     Else
                        sStartY = objGraph.ScaleHeight - sMarginBottom - (sStartY * sFactorY)
                     End If
                     objGraph.CurrentX = sStartX
                     objGraph.CurrentY = sStartY
                  End If
               End If
            
               bRemapXY = False
               If bDontDrawPoint Then
                  
                  If thisX < m_ViewXMin Then 'mvarXAxis.Min Then
                     X = m_ViewXMin 'mvarXAxis.Min
                     Y = X * sSlope + sYSection '+ sng_YDiff
                     bRemapXY = True
                     
                     If Y < m_ViewYMin Then 'mvarYAxis.Min Then
                        Y = m_ViewYMin 'mvarYAxis.Min
                        X = (Y - sYSection)
                        If sSlope <> 0 Then
                           X = X / sSlope
                        Else
                           X = 0
                        End If
                     ElseIf Y > m_ViewYMax Then 'mvarYAxis.Max Then
                        Y = m_ViewYMax 'mvarYAxis.Max
                        X = (Y - sYSection)
                        If sSlope <> 0 Then
                           X = X / sSlope
                        Else
                           X = 0
                        End If
                     End If
                     
                  ElseIf thisX > m_ViewXMax Then 'mvarXAxis.Max Then
                     X = m_ViewXMax 'mvarXAxis.Max
                     Y = X * sSlope + sYSection '+ sng_YDiff
                     bRemapXY = True
                  
                     If Y < m_ViewYMin Then 'mvarYAxis.Min Then
                        Y = m_ViewYMin 'mvarYAxis.Min
                        X = (Y - sYSection)
                        If sSlope <> 0 Then
                           X = X / sSlope
                        Else
                           X = 0
                        End If
                     ElseIf Y > m_ViewYMax Then 'mvarYAxis.Max Then
                        Y = m_ViewYMax 'mvarYAxis.Max
                        X = (Y - sYSection)
                        If sSlope <> 0 Then
                           X = X / sSlope
                        Else
                           X = 0
                        End If
                     End If
                     
                  ElseIf thisY < m_ViewYMin Then 'mvarYAxis.Min Then
                     Y = m_ViewYMin 'mvarYAxis.Min
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                     End If
                     bRemapXY = True
                  ElseIf thisY > m_ViewYMax Then 'mvarYAxis.Max Then
                     Y = m_ViewYMax 'mvarYAxis.Max
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                     End If
                     bRemapXY = True
                  End If
               
                  If bRemapXY Then
                     X = X + sng_XDiff
                     X = X * sFactorX + sOffsetX
                     
                     Y = Y + sng_YDiff
                     If mvarYAxis.Reverse Then
                        Y = Y * sFactorY + sOffsetY
                     Else
                        Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY)
                     End If
                     'objGraph.CurrentX = sStartX
                     'objGraph.CurrentY = sStartY
                  End If
               End If
            
            End If
            
'            If ((objGraph.CurrentX - sOffsetX) / sFactorX - sng_XDiff) < m_ViewXMin 'mvarXAxis.Min Or ((objGraph.CurrentX - sOffsetX) / sFactorX - sng_XDiff) > m_ViewXMax 'mvarXAxis.Max Then
'               'objGraph.CurrentX = X
'            End If
'
'            If ((objGraph.CurrentY - sOffsetY) / sFactorY - sng_YDiff) < m_ViewYMin 'mvarYAxis.Min Or ((objGraph.CurrentY - sOffsetY) / sFactorY - sng_YDiff) > m_ViewYMax 'mvarYAxis.Max Then
'               'objGraph.CurrentY = Y
'            End If
         Else
         End If
         'oDrawWidth = objGraph.DrawWidth
         objGraph.DrawWidth = lRad
         
         If Not bInLegend Then
            If Not bFirstPointInLine Then
               objGraph.Line -(X, Y), lColr
            Else
               objGraph.Line (X, Y)-(X, Y), lColr
               bFirstPointInLine = False
            End If
         Else
            objGraph.Line (X, Y)-(X + (Screen.TwipsPerPixelX * 5), Y), lColr
         End If
         
         'objGraph.DrawWidth = oDrawWidth
      Case Else
         picGraph.PSet (X, Y), lColr

   End Select
   
   
'   If bInLegend Then
'      Set objGraph = oOldGraphObj
'   End If
exit_sub:
   If bGotPriorSettings Then
      objGraph.DrawWidth = oDrawWidth
      objGraph.FillColor = oFillColr
      objGraph.FillStyle = oFillStyle
   End If
   
   If iShape = stLine Then
      lastX = thisX
      lastY = thisY
      bLastPointNotDrawn = bDontDrawPoint
   End If
   Exit Sub

err_handler:
   Resume exit_sub
End Sub


'The DrawPointLine method requires the following to be set prior to invoking
'   objGraph.ForeColor = Color of line
'   objGraph.DrawWidth = Width of line
'   objGraph.DrawStyle = Line Style
'
Private Sub DrawPointLine(ByVal X As Double, ByVal Y As Double) ', ByVal lColr As Long, ByVal lRad As Long, ByVal iStyle As DrawStyleConstants)
'Dim x1Cor As Double, y1Cor As Double, x2Cor As Double, y2Cor As Double, x3Cor As Double, y3Cor As Double
'Dim oFillColr As Long
'Dim oFillStyle As Integer
'Dim oDrawWidth As Integer
'Dim oDrawStyle As Integer
'Dim oOldGraphObj As Object
'Dim iVar
Dim bDontDrawPoint As Boolean
'Dim bGotPriorSettings As Boolean
Dim bRemapXY As Boolean

Dim sStartX As Double
Dim sStartY As Double

Static thisX As Double
Static thisY As Double

Dim xArr() As Double
Dim yArr() As Double
Dim sSlope As Double, sYSection As Double

   thisX = X - sng_XDiff
   thisY = Y - sng_YDiff
   
   On Error GoTo err_handler
   
   If Not bInLegend Then
      
      'If (X - sng_XDiff) < mvarXAxis.Min Or (X - sng_XDiff) > mvarXAxis.Max Then
      'If ((X - sng_XDiff) < m_ViewXMin) Or ((X - sng_XDiff) > m_ViewXMax) Then
      If (thisX < m_ViewXMin) Or (thisX > m_ViewXMax) Then
         'If iShape = stLine Then
            bDontDrawPoint = True
         'Else
         '   GoTo exit_sub
         'End If
      End If
      
      'If (Y - sng_YDiff) < mvarYAxis.Min Or (Y - sng_YDiff) > mvarYAxis.Max Then
      'If ((Y - sng_YDiff) < m_ViewXMin) Or ((Y - sng_YDiff) > m_ViewYMax) Then
      If (thisY < m_ViewYMin) Or (thisY > m_ViewYMax) Then
         'If iShape = stLine Then
            bDontDrawPoint = True
         'Else
         '   GoTo exit_sub
         'End If
      End If
      
      'X = X * sFactorX + sOffsetX
      If Not m_MultiScaleXReverse Then
         X = X * sFactorX + sOffsetX
      Else
         X = objGraph.ScaleWidth - sMarginRight - (X * sFactorX)
      End If
      
      If Not mvarYAxis.Reverse Then
         'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
         Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY) '+ sOffsetY
      Else
         Y = Y * sFactorY + sOffsetY
      End If
   End If
   
   
'   If lRad <= 0 Then
'      picGraph.PSet (X, Y) ', lColr
'      GoTo exit_sub
'   End If
   
'   oFillColr = objGraph.FillColor
'   oFillStyle = objGraph.FillStyle
'   oDrawWidth = objGraph.DrawWidth
   
'   bGotPriorSettings = True
   '
   
      If Not bInLegend Then
'            If bLastPointNotDrawn And bDontDrawPoint Then
'               GoTo exit_sub
'            End If
         
         If bLastPointNotDrawn Or bDontDrawPoint Then
            If bFirstPointInLine Then
               bFirstPointInLine = False
               GoTo exit_sub
            End If
            
            If (thisX < m_ViewXMin) And (lastX < m_ViewXMin) Then
               GoTo exit_sub
            End If
            If (thisX > m_ViewXMax) And (lastX > m_ViewXMax) Then
               GoTo exit_sub
            End If
            If (thisY < m_ViewYMin) And (lastY < m_ViewYMin) Then
               GoTo exit_sub
            End If
            If (thisY > m_ViewYMax) And (lastY > m_ViewYMax) Then
               GoTo exit_sub
            End If
            
            ReDim xArr(1)
            ReDim yArr(1)
            
            xArr(0) = lastX
            xArr(1) = thisX
            yArr(0) = lastY
            yArr(1) = thisY
            
            LinRegsngArr xArr, yArr, sSlope, sYSection
            If sSlope = 0 Then
               If sYSection = 0 Then   'Vertical
                  'If lastX = thisX Then
                     If lastX < m_ViewXMin Then 'mvarXAxis.Min Then
                        GoTo exit_sub
                     ElseIf lastX > m_ViewXMax Then 'mvarXAxis.Max Then
                        GoTo exit_sub
                     'ElseIf thisX < m_ViewXMin Then  'mvarXAxis.Max Then
                     '   GoTo exit_sub
                     End If
                  'End If
                  
               'Horizontal
               ElseIf lastY = thisY Then
                  If lastY < m_ViewYMin Then 'mvarYAxis.Min Then
                     GoTo exit_sub
                  ElseIf lastY > m_ViewYMax Then 'mvarYAxis.Max Then
                     GoTo exit_sub
                  End If
               End If
               
               
            End If
            
            
            bRemapXY = False
            If bLastPointNotDrawn Then
               
               If lastX < m_ViewXMin Then 'mvarXAxis.Min Then
                  sStartX = m_ViewXMin 'mvarXAxis.Min
                  sStartY = sStartX * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
                  
                  If sStartY < m_ViewYMin Then 'mvarYAxis.Min Then
                     sStartY = m_ViewYMin 'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                        sStartX = lastX
                     End If
                     
                     
                  ElseIf sStartY > m_ViewYMax Then 'mvarYAxis.Max Then
                     sStartY = m_ViewYMax  'mvarYAxis.Max
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                  
                  End If
                  
               ElseIf lastX > m_ViewXMax Then 'mvarXAxis.Max Then
                  sStartX = m_ViewXMax  'mvarXAxis.Max
                  sStartY = sStartX * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
                  
                  If sStartY < m_ViewYMin Then 'mvarYAxis.Min Then
                     sStartY = m_ViewYMin  'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                  ElseIf sStartY > m_ViewYMax Then 'mvarYAxis.Max Then
                     sStartY = m_ViewYMax 'mvarYAxis.Max
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                  
                  End If
                  
               ElseIf lastY < m_ViewYMin Then 'mvarYAxis.Min Then
                  'If sSlope = 0 And sYSection = 0 Then
                  '   sStartX = lastX
                  '   sStartY = mvarYAxis.Min
                  'Else
                     sStartY = m_ViewYMin 'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                        'If lastX < mvarXAxis.Min Then
                           sStartX = lastX
                        'End If
                     End If
                  'End If
                  bRemapXY = True
               ElseIf lastY > m_ViewYMax Then 'mvarYAxis.Max Then
                  sStartY = m_ViewYMax  'mvarYAxis.Max
                  sStartX = (sStartY - sYSection)
                  If sSlope <> 0 Then
                     sStartX = sStartX / sSlope
                  Else
                     sStartX = 0
                     sStartX = lastX
                  End If
                  bRemapXY = True
               End If
            
               If sStartX < m_ViewXMin Or sStartX > m_ViewXMax Then
                  GoTo exit_sub
               End If
            
               If sStartY < m_ViewYMin Or sStartY > m_ViewYMax Then
                  GoTo exit_sub
               End If
            
               If bRemapXY Then
                  sStartX = sStartX + sng_XDiff
                  'sStartX = sStartX * sFactorX + sOffsetX
                  If Not m_MultiScaleXReverse Then
                     'X = X * sFactorX + sOffsetX
                     sStartX = sStartX * sFactorX + sOffsetX
                  Else
                     sStartX = objGraph.ScaleWidth - sMarginRight - (sStartX * sFactorX)
                  End If
                  
                  sStartY = sStartY + sng_YDiff
                  If mvarYAxis.Reverse Then
                     sStartY = sStartY * sFactorY + sOffsetY
                  Else
                     sStartY = objGraph.ScaleHeight - sMarginBottom - (sStartY * sFactorY)
                  End If
                  objGraph.CurrentX = sStartX
                  objGraph.CurrentY = sStartY
               End If
            End If
         
            bRemapXY = False
            If bDontDrawPoint Then
               
               If thisX < m_ViewXMin Then 'mvarXAxis.Min Then
                  X = m_ViewXMin  'mvarXAxis.Min
                  Y = X * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
                  
                  If Y < m_ViewYMin Then 'mvarYAxis.Min Then
                     Y = m_ViewYMin  'mvarYAxis.Min
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                        X = thisX
                     End If
                  ElseIf Y > m_ViewYMax Then  'mvarYAxis.Max Then
                     Y = m_ViewYMax  'mvarYAxis.Max
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                        X = thisX
                     End If
                  End If
                  
               ElseIf thisX > m_ViewXMax Then 'mvarXAxis.Max Then
                  X = m_ViewXMax  'mvarXAxis.Max
                  Y = X * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
               
                  If Y < m_ViewYMin Then 'mvarYAxis.Min Then
                     Y = m_ViewYMin  'mvarYAxis.Min
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                     End If
                  ElseIf Y > m_ViewYMax Then  'mvarYAxis.Max Then
                     Y = m_ViewYMax  'mvarYAxis.Max
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                     End If
                  End If
                  
               ElseIf thisY < m_ViewYMin Then ' mvarYAxis.Min Then
                  Y = m_ViewYMin  'mvarYAxis.Min
                  X = (Y - sYSection)
                  If sSlope <> 0 Then
                     X = X / sSlope
                  Else
                     X = 0
                     X = thisX
                  End If
                  bRemapXY = True
               ElseIf thisY > m_ViewYMax Then 'mvarYAxis.Max Then
                  Y = m_ViewYMax  'mvarYAxis.Max
                  X = (Y - sYSection)
                  If sSlope <> 0 Then
                     X = X / sSlope
                  Else
                     X = 0
                     X = thisX
                  End If
                  bRemapXY = True
               End If
            
               If X < m_ViewXMin Or X > m_ViewXMax Then
                  GoTo exit_sub
               End If
            
               If Y < m_ViewYMin Or Y > m_ViewYMax Then
                  GoTo exit_sub
               End If
            
               If bRemapXY Then
                  X = X + sng_XDiff
                  'X = X * sFactorX + sOffsetX
                  If Not m_MultiScaleXReverse Then
                     X = X * sFactorX + sOffsetX
                  Else
                     X = objGraph.ScaleWidth - sMarginRight - (X * sFactorX)
                  End If
                  
                  Y = Y + sng_YDiff
                  If mvarYAxis.Reverse Then
                     Y = Y * sFactorY + sOffsetY
                  Else
                     Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY)
                  End If
                  'objGraph.CurrentX = sStartX
                  'objGraph.CurrentY = sStartY
               End If
            End If
         
         End If
         
'            If ((objGraph.CurrentX - sOffsetX) / sFactorX - sng_XDiff) < mvarXAxis.Min Or ((objGraph.CurrentX - sOffsetX) / sFactorX - sng_XDiff) > mvarXAxis.Max Then
'               'objGraph.CurrentX = X
'            End If
'
'            If ((objGraph.CurrentY - sOffsetY) / sFactorY - sng_YDiff) < mvarYAxis.Min Or ((objGraph.CurrentY - sOffsetY) / sFactorY - sng_YDiff) > mvarYAxis.Max Then
'               'objGraph.CurrentY = Y
'            End If
      Else
      End If
         
      'oDrawWidth = objGraph.DrawWidth
'      objGraph.DrawWidth = lRad
'      objGraph.DrawStyle = iStyle
      
      If Not bInLegend Then
         If Not bFirstPointInLine Then
            'objGraph.Line -(x, y) ', lColr
            LineAPI objGraph, objGraph.CurrentX, objGraph.CurrentY, X, Y, objGraph.DrawWidth, objGraph.ForeColor, objGraph.DrawStyle
            objGraph.CurrentX = X
            objGraph.CurrentY = Y
         Else
            'objGraph.Line (x, y)-(x, y) ', lColr
            LineAPI objGraph, X, Y, X, Y, objGraph.DrawWidth, objGraph.ForeColor, objGraph.DrawStyle
            objGraph.CurrentX = X
            objGraph.CurrentY = Y
            bFirstPointInLine = False
         End If
      Else
         'objGraph.Line (x, y)-(x + (Screen.TwipsPerPixelX * 5), y) ', lColr
         LineAPI objGraph, X, Y, X + (Screen.TwipsPerPixelX * 5), Y, objGraph.DrawWidth, objGraph.ForeColor, objGraph.DrawStyle
         objGraph.CurrentX = X + (Screen.TwipsPerPixelX * 5)
         objGraph.CurrentY = Y
      End If
      
      'objGraph.DrawWidth = oDrawWidth
   
   
'   If bInLegend Then
'      Set objGraph = oOldGraphObj
'   End If
exit_sub:
'   If bGotPriorSettings Then
'      objGraph.DrawWidth = oDrawWidth
'      objGraph.DrawStyle = oDrawStyle
'      objGraph.FillColor = oFillColr
'      objGraph.FillStyle = oFillStyle
'   End If
   
   lastX = thisX
   lastY = thisY
   bLastPointNotDrawn = bDontDrawPoint
   
   Exit Sub

err_handler:
   Resume exit_sub
End Sub


Private Sub DrawPointLineAttributes(ByVal X As Double, ByVal Y As Double, ByVal lColr As Long, ByVal lRad As Long, ByVal iStyle As DrawStyleConstants)
'Dim x1Cor As Double, y1Cor As Double, x2Cor As Double, y2Cor As Double, x3Cor As Double, y3Cor As Double
'Dim oFillColr As Long
'Dim oFillStyle As Integer
Dim oDrawWidth As Integer
Dim oDrawStyle As Integer
'Dim oOldGraphObj As Object
Dim iVar
Dim bDontDrawPoint As Boolean
Dim bGotPriorSettings As Boolean
Dim bRemapXY As Boolean

Dim sStartX As Double
Dim sStartY As Double

Static thisX As Double
Static thisY As Double

Dim xArr() As Double
Dim yArr() As Double
Dim sSlope As Double, sYSection As Double

   thisX = X - sng_XDiff
   thisY = Y - sng_YDiff
   
   On Error GoTo err_handler
   
   If Not bInLegend Then
      
      'If (X - sng_XDiff) < mvarXAxis.Min Or (X - sng_XDiff) > mvarXAxis.Max Then
      'If ((X - sng_XDiff) < m_ViewXMin) Or ((X - sng_XDiff) > m_ViewXMax) Then
      If (thisX < m_ViewXMin) Or (thisX > m_ViewXMax) Then
         'If iShape = stLine Then
            bDontDrawPoint = True
         'Else
         '   GoTo exit_sub
         'End If
      End If
      
      'If (Y - sng_YDiff) < mvarYAxis.Min Or (Y - sng_YDiff) > mvarYAxis.Max Then
      'If ((Y - sng_YDiff) < m_ViewXMin) Or ((Y - sng_YDiff) > m_ViewYMax) Then
      If (thisY < m_ViewYMin) Or (thisY > m_ViewYMax) Then
         'If iShape = stLine Then
            bDontDrawPoint = True
         'Else
         '   GoTo exit_sub
         'End If
      End If
      
      'X = X * sFactorX + sOffsetX
      If Not m_MultiScaleXReverse Then
         X = X * sFactorX + sOffsetX
      Else
         X = objGraph.ScaleWidth - sMarginRight - (X * sFactorX)
      End If
      
      If Not mvarYAxis.Reverse Then
         'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
         Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY) '+ sOffsetY
      Else
         Y = Y * sFactorY + sOffsetY
      End If
   End If
   
   
'   If lRad <= 0 Then
'      picGraph.PSet (X, Y), lColr
'      GoTo exit_sub
'   End If
   
'   oFillColr = objGraph.FillColor
'   oFillStyle = objGraph.FillStyle
   oDrawWidth = objGraph.DrawWidth
   oDrawStyle = objGraph.DrawStyle
   
   bGotPriorSettings = True
   '
   
      If Not bInLegend Then
'            If bLastPointNotDrawn And bDontDrawPoint Then
'               GoTo exit_sub
'            End If
         
         If bLastPointNotDrawn Or bDontDrawPoint Then
            If bFirstPointInLine Then
               bFirstPointInLine = False
               GoTo exit_sub
            End If
            
            If (thisX < m_ViewXMin) And (lastX < m_ViewXMin) Then
               GoTo exit_sub
            End If
            If (thisX > m_ViewXMax) And (lastX > m_ViewXMax) Then
               GoTo exit_sub
            End If
            If (thisY < m_ViewYMin) And (lastY < m_ViewYMin) Then
               GoTo exit_sub
            End If
            If (thisY > m_ViewYMax) And (lastY > m_ViewYMax) Then
               GoTo exit_sub
            End If
            
            ReDim xArr(1)
            ReDim yArr(1)
            
            xArr(0) = lastX
            xArr(1) = thisX
            yArr(0) = lastY
            yArr(1) = thisY
            
            LinRegsngArr xArr, yArr, sSlope, sYSection
            If sSlope = 0 Then
               If sYSection = 0 Then   'Vertical
                  'If lastX = thisX Then
                     If lastX < m_ViewXMin Then 'mvarXAxis.Min Then
                        GoTo exit_sub
                     ElseIf lastX > m_ViewXMax Then 'mvarXAxis.Max Then
                        GoTo exit_sub
                     'ElseIf thisX < m_ViewXMin Then  'mvarXAxis.Max Then
                     '   GoTo exit_sub
                     End If
                  'End If
                  
               'Horizontal
               ElseIf lastY = thisY Then
                  If lastY < m_ViewYMin Then 'mvarYAxis.Min Then
                     GoTo exit_sub
                  ElseIf lastY > m_ViewYMax Then 'mvarYAxis.Max Then
                     GoTo exit_sub
                  End If
               End If
               
               
            End If
            
            
            bRemapXY = False
            If bLastPointNotDrawn Then
               
               If lastX < m_ViewXMin Then 'mvarXAxis.Min Then
                  sStartX = m_ViewXMin 'mvarXAxis.Min
                  sStartY = sStartX * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
                  
                  If sStartY < m_ViewYMin Then 'mvarYAxis.Min Then
                     sStartY = m_ViewYMin 'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                        sStartX = lastX
                     End If
                     
                     
                  ElseIf sStartY > m_ViewYMax Then 'mvarYAxis.Max Then
                     sStartY = m_ViewYMax  'mvarYAxis.Max
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                  
                  End If
                  
               ElseIf lastX > m_ViewXMax Then 'mvarXAxis.Max Then
                  sStartX = m_ViewXMax  'mvarXAxis.Max
                  sStartY = sStartX * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
                  
                  If sStartY < m_ViewYMin Then 'mvarYAxis.Min Then
                     sStartY = m_ViewYMin  'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                  ElseIf sStartY > m_ViewYMax Then 'mvarYAxis.Max Then
                     sStartY = m_ViewYMax 'mvarYAxis.Max
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                     End If
                  
                  End If
                  
               ElseIf lastY < m_ViewYMin Then 'mvarYAxis.Min Then
                  'If sSlope = 0 And sYSection = 0 Then
                  '   sStartX = lastX
                  '   sStartY = mvarYAxis.Min
                  'Else
                     sStartY = m_ViewYMin 'mvarYAxis.Min
                     sStartX = (sStartY - sYSection)
                     If sSlope <> 0 Then
                        sStartX = sStartX / sSlope
                     Else
                        sStartX = 0
                        'If lastX < mvarXAxis.Min Then
                           sStartX = lastX
                        'End If
                     End If
                  'End If
                  bRemapXY = True
               ElseIf lastY > m_ViewYMax Then 'mvarYAxis.Max Then
                  sStartY = m_ViewYMax  'mvarYAxis.Max
                  sStartX = (sStartY - sYSection)
                  If sSlope <> 0 Then
                     sStartX = sStartX / sSlope
                  Else
                     sStartX = 0
                     sStartX = lastX
                  End If
                  bRemapXY = True
               End If
            
               If sStartX < m_ViewXMin Or sStartX > m_ViewXMax Then
                  GoTo exit_sub
               End If
            
               If sStartY < m_ViewYMin Or sStartY > m_ViewYMax Then
                  GoTo exit_sub
               End If
            
               If bRemapXY Then
                  sStartX = sStartX + sng_XDiff
                  'sStartX = sStartX * sFactorX + sOffsetX
                  If Not m_MultiScaleXReverse Then
                     sStartX = sStartX * sFactorX + sOffsetX
                  Else
                     sStartX = objGraph.ScaleWidth - sMarginRight - (sStartX * sFactorX)
                  End If
                  
                  sStartY = sStartY + sng_YDiff
                  If mvarYAxis.Reverse Then
                     sStartY = sStartY * sFactorY + sOffsetY
                  Else
                     sStartY = objGraph.ScaleHeight - sMarginBottom - (sStartY * sFactorY)
                  End If
                  objGraph.CurrentX = sStartX
                  objGraph.CurrentY = sStartY
               End If
            End If
         
            bRemapXY = False
            If bDontDrawPoint Then
               
               If thisX < m_ViewXMin Then 'mvarXAxis.Min Then
                  X = m_ViewXMin  'mvarXAxis.Min
                  Y = X * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
                  
                  If Y < m_ViewYMin Then 'mvarYAxis.Min Then
                     Y = m_ViewYMin  'mvarYAxis.Min
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                        X = thisX
                     End If
                  ElseIf Y > m_ViewYMax Then  'mvarYAxis.Max Then
                     Y = m_ViewYMax  'mvarYAxis.Max
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                        X = thisX
                     End If
                  End If
                  
               ElseIf thisX > m_ViewXMax Then 'mvarXAxis.Max Then
                  X = m_ViewXMax  'mvarXAxis.Max
                  Y = X * sSlope + sYSection '+ sng_YDiff
                  bRemapXY = True
               
                  If Y < m_ViewYMin Then 'mvarYAxis.Min Then
                     Y = m_ViewYMin  'mvarYAxis.Min
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                     End If
                  ElseIf Y > m_ViewYMax Then  'mvarYAxis.Max Then
                     Y = m_ViewYMax  'mvarYAxis.Max
                     X = (Y - sYSection)
                     If sSlope <> 0 Then
                        X = X / sSlope
                     Else
                        X = 0
                     End If
                  End If
                  
               ElseIf thisY < m_ViewYMin Then ' mvarYAxis.Min Then
                  Y = m_ViewYMin  'mvarYAxis.Min
                  X = (Y - sYSection)
                  If sSlope <> 0 Then
                     X = X / sSlope
                  Else
                     X = 0
                     X = thisX
                  End If
                  bRemapXY = True
               ElseIf thisY > m_ViewYMax Then 'mvarYAxis.Max Then
                  Y = m_ViewYMax  'mvarYAxis.Max
                  X = (Y - sYSection)
                  If sSlope <> 0 Then
                     X = X / sSlope
                  Else
                     X = 0
                     X = thisX
                  End If
                  bRemapXY = True
               End If
            
               If X < m_ViewXMin Or X > m_ViewXMax Then
                  GoTo exit_sub
               End If
            
               If Y < m_ViewYMin Or Y > m_ViewYMax Then
                  GoTo exit_sub
               End If
            
               If bRemapXY Then
                  X = X + sng_XDiff
                  'X = X * sFactorX + sOffsetX
                  If Not m_MultiScaleXReverse Then
                     X = X * sFactorX + sOffsetX
                  Else
                     X = objGraph.ScaleWidth - sMarginRight - (X * sFactorX)
                  End If
                  
                  Y = Y + sng_YDiff
                  If mvarYAxis.Reverse Then
                     Y = Y * sFactorY + sOffsetY
                  Else
                     Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY)
                  End If
                  'objGraph.CurrentX = sStartX
                  'objGraph.CurrentY = sStartY
               End If
            End If
         
         End If
         
'            If ((objGraph.CurrentX - sOffsetX) / sFactorX - sng_XDiff) < mvarXAxis.Min Or ((objGraph.CurrentX - sOffsetX) / sFactorX - sng_XDiff) > mvarXAxis.Max Then
'               'objGraph.CurrentX = X
'            End If
'
'            If ((objGraph.CurrentY - sOffsetY) / sFactorY - sng_YDiff) < mvarYAxis.Min Or ((objGraph.CurrentY - sOffsetY) / sFactorY - sng_YDiff) > mvarYAxis.Max Then
'               'objGraph.CurrentY = Y
'            End If
      Else
      End If
         
      'oDrawWidth = objGraph.DrawWidth
      objGraph.DrawWidth = lRad
      objGraph.DrawStyle = iStyle
      
      If Not bInLegend Then
         If Not bFirstPointInLine Then
            objGraph.Line -(X, Y), lColr
         Else
            objGraph.Line (X, Y)-(X, Y), lColr
            bFirstPointInLine = False
         End If
      Else
         objGraph.Line (X, Y)-(X + (Screen.TwipsPerPixelX * 5), Y), lColr
      End If
      
      'objGraph.DrawWidth = oDrawWidth
   
   
'   If bInLegend Then
'      Set objGraph = oOldGraphObj
'   End If
exit_sub:
   If bGotPriorSettings Then
      objGraph.DrawWidth = oDrawWidth
      objGraph.DrawStyle = oDrawStyle
'      objGraph.FillColor = oFillColr
'      objGraph.FillStyle = oFillStyle
   End If
   
   lastX = thisX
   lastY = thisY
   bLastPointNotDrawn = bDontDrawPoint
   
   Exit Sub

err_handler:
   Resume exit_sub
End Sub

Sub DrawBox(ByVal srcX As Double, ByVal srcY As Double, ByVal dstX As Double, ByVal dstY As Double, ByVal colrLin As Long, ByVal colrFill As Long)
Attribute DrawBox.VB_HelpID = 2610
Dim iOldFC As Integer
Dim iOldFS As Integer

   iOldFC = objGraph.FillColor
   iOldFS = objGraph.FillStyle
   
On Error GoTo err_handler

   'Picture1.FillColor = colrFill
   objGraph.FillStyle = vbFSSolid
   
   srcX = srcX * sFactorX + sOffsetX
   dstX = dstX * sFactorX + sOffsetX
   
   If Not mvarYAxis.Reverse Then
      srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
      dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
   Else
      srcY = srcY * sFactorY + sOffsetY
      dstY = dstY * sFactorY + sOffsetY
   End If
   
   objGraph.Line (srcX, srcY)-(dstX, dstY), colrFill, BF
   objGraph.FillStyle = vbFSTransparent
   objGraph.Line (srcX, srcY)-(dstX, dstY), colrLin, B

exit_sub:
   objGraph.FillColor = iOldFC
   objGraph.FillStyle = iOldFS
   Exit Sub
err_handler:
   Resume exit_sub
End Sub


Sub DrawAbsoluteBox(ByVal srcX As Double, ByVal srcY As Double, ByVal dstX As Double, ByVal dstY As Double, ByVal colrLin As Long, ByVal colrFill As Long, Optional ByVal FillStyle As FillStyleConstants = vbFSSolid)
Attribute DrawAbsoluteBox.VB_HelpID = 2611
Dim iOldFC As Integer
Dim iOldFS As Integer

   iOldFC = objGraph.FillColor
   iOldFS = objGraph.FillStyle
   
On Error GoTo err_handler
   
   'Picture1.FillColor = colrFill
   objGraph.FillStyle = FillStyle 'vbFSSolid
   
   'srcX = srcX * sFactorX + sOffsetX
   'dstX = dstX * sFactorX + sOffsetX
   'If Not mvarYAxis.Reverse Then
   '   srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
   '   dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
   'Else
   '   srcY = srcY * sFactorY + sOffsetY
   '   dstY = dstY * sFactorY + sOffsetY
   'End If
   If objGraph.FillStyle <> vbFSTransparent Then
      objGraph.Line (srcX, srcY)-(dstX, dstY), colrFill, BF
      objGraph.FillStyle = vbFSTransparent
   End If
   objGraph.Line (srcX, srcY)-(dstX, dstY), colrLin, B

exit_sub:
   objGraph.FillColor = iOldFC
   objGraph.FillStyle = iOldFS
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Sub DrawAbsoluteBorder(ByVal srcX As Double, ByVal srcY As Double, ByVal dstX As Double, ByVal dstY As Double, ByVal colrLin As Long)
Attribute DrawAbsoluteBorder.VB_HelpID = 2612
Dim iOldFC As Integer
Dim iOldFS As Integer

   iOldFC = objGraph.FillColor
   iOldFS = objGraph.FillStyle
   
On Error GoTo err_handler
   
   'Picture1.FillColor = colrFill
   'objGraph.FillStyle = vbFSSolid
   
   'srcX = srcX * sFactorX + sOffsetX
   'dstX = dstX * sFactorX + sOffsetX
   'If Not mvarYAxis.Reverse Then
   '   srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
   '   dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
   'Else
   '   srcY = srcY * sFactorY + sOffsetY
   '   dstY = dstY * sFactorY + sOffsetY
   'End If
   
   'objGraph.Line (srcX, srcY)-(dstX, dstY), colrFill, BF
   objGraph.FillStyle = vbFSTransparent
   objGraph.Line (srcX, srcY)-(dstX, dstY), colrLin, B

exit_sub:
   objGraph.FillColor = iOldFC
   objGraph.FillStyle = iOldFS
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub


Public Sub FindIntersections()
Attribute FindIntersections.VB_HelpID = 2613
Dim sng_r As Single
Dim sng_s As Single
Dim PtA As CSeriesPoint
Dim PtB As CSeriesPoint
Dim ptC As CSeriesPoint
Dim ptD As CSeriesPoint
Dim ptIntersect As CSeriesPoint
Dim sng_rDiv As Single

Dim nTrends As Integer
Dim iTrend As Integer
Dim jTrend As Integer
Dim xCor As Single
Dim yCor As Single
Dim bContinue As Boolean
Dim lOldFillStyle As Long
Dim oldFontName As String
Dim oldForeColor As Long
Dim oldFontBold As Boolean
Dim oldFontItalic As Boolean
Dim oldFontSize As Single
Dim oldFontStrikethru As Boolean
Dim oldFontUnderline As Boolean
Dim bHaveBackup As Boolean

   On Error GoTo err_handler
   
   If Not mvarShowInterceptPoint Then
      GoTo exit_sub
   End If
   
   bHaveBackup = False

   'Take backup
   lOldFillStyle = objGraph.FillStyle
   objGraph.FillStyle = vbFSTransparent
   
   If mvarShowInterceptDepth Then
      oldFontName = objGraph.FontName
      oldForeColor = objGraph.ForeColor
      oldFontBold = objGraph.FontBold
      oldFontItalic = objGraph.FontItalic
      oldFontSize = objGraph.FontSize
      oldFontStrikethru = objGraph.FontStrikethru
      oldFontUnderline = objGraph.FontUnderline
      
      
      objGraph.FontName = mvarInterceptFont.FontName
      objGraph.ForeColor = mvarInterceptFont.Color
      objGraph.FontBold = mvarInterceptFont.Bold
      objGraph.FontItalic = mvarInterceptFont.Italic
      objGraph.FontSize = mvarInterceptFont.Size
      objGraph.FontStrikethru = mvarInterceptFont.Strikethru
      objGraph.FontUnderline = mvarInterceptFont.Underline
   End If
   
   bHaveBackup = True
   
   nTrends = mvarTrends.Count
   
   For iTrend = 1 To nTrends
      For jTrend = 1 To nTrends
         
         bContinue = True
         
         If iTrend = jTrend Then
            bContinue = False
         End If
         If (Not (mvarTrends(iTrend).Visible And mvarTrends(jTrend).Visible)) Then
            bContinue = False
         End If
         'If (Not mvarTrends(iTrend).Visible) Then
         '   bContinue = False
         'End If
         'If (Not mvarTrends(jTrend).Visible) Then
         '   bContinue = False
         'End If
         
         If bContinue Then
            Set PtA = mvarTrends(iTrend).PointA
            Set PtB = mvarTrends(iTrend).PointB
            Set ptC = mvarTrends(jTrend).PointA
            Set ptD = mvarTrends(jTrend).PointB
            
            sng_r = (PtA.Y - ptC.Y) * (ptD.X - ptC.X) - (PtA.X - ptC.X) * (ptD.Y - ptC.Y)
            sng_rDiv = (PtB.X - PtA.X) * (ptD.Y - ptC.Y) - (PtB.Y - PtA.Y) * (ptD.X - ptC.X)
            If sng_rDiv <> 0 Then
               sng_r = sng_r / sng_rDiv
            Else
               sng_r = 0
            End If
         
            sng_s = (PtA.Y - ptC.Y) * (PtB.X - PtA.X) - (PtA.X - ptC.X) * (PtB.Y - PtA.Y)
            If sng_rDiv <> 0 Then
               sng_s = sng_s / sng_rDiv
            Else
               sng_s = 0
            End If
         
            If sng_rDiv <> 0 Then
               If sng_r >= 0 And sng_r <= 1 Then
                  If sng_s >= 0 And sng_s <= 1 Then
                     Set ptIntersect = New CSeriesPoint
                     ptIntersect.X = PtA.X + sng_r * (PtB.X - PtA.X)
                     ptIntersect.Y = PtA.Y + sng_r * (PtB.Y - PtA.Y)
                     'DrawPoint ptIntersect.X, ptIntersect.Y + sng_YDiff, 4, vbRed, stCircle
         
                     xCor = (ptIntersect.X + sng_XDiff) * sFactorX + sOffsetX
                     
                     If Not mvarYAxis.Reverse Then
                        'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
                        yCor = objGraph.ScaleHeight - sMarginBottom - (ptIntersect.Y * sFactorY) '+ sOffsetY
                     Else
                        yCor = (ptIntersect.Y + sng_YDiff) * sFactorY + sOffsetY
                     End If
         
                     'oFillColr = Picture1.FillColor
                     'oFillStyle = Picture1.FillStyle
         
                     'Picture1.FillColor = lColr
                     'Picture1.FillStyle = vbFSSolid
                     If ptIntersect.X < mvarXAxis.Min Or ptIntersect.X > mvarXAxis.Max Then
                     Else
                        If ptIntersect.Y < mvarYAxis.Min Or ptIntersect.Y > mvarYAxis.Max Then
                        Else
                           objGraph.Circle (xCor, yCor), (sTwipsPerPixelX * 4), vbRed
                           'objGraph.Print "P=" & xCor & " Z=" & yCor
                           
                           If mvarShowInterceptDepth Then
                              objGraph.CurrentX = xCor + sTwipsPerPixelX * 12
                              objGraph.CurrentY = yCor - objGraph.TextHeight("P") / 2
                              
                              'objGraph.Print "P=" & Format$(ptIntersect.X, "#,##0.0") & " Z=" & Format$(ptIntersect.Y, "#,##0.0")
                              objGraph.Print Trim$(Format$(ptIntersect.Y, "0.0") & " " & mvarInterceptUnits)
                           End If
                        End If
                     End If
                     
                  End If
               End If
            End If
         
         End If
         
      Next jTrend
   Next iTrend

exit_sub:
   'restore backup
   If bHaveBackup Then
      objGraph.FillStyle = lOldFillStyle
            
      If mvarShowInterceptDepth Then
         objGraph.FontName = oldFontName
         objGraph.ForeColor = oldForeColor
         objGraph.FontBold = oldFontBold
         objGraph.FontItalic = oldFontItalic
         objGraph.FontSize = oldFontSize
         objGraph.FontStrikethru = oldFontStrikethru
         objGraph.FontUnderline = oldFontUnderline
      End If
   End If
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".FindIntersections()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub

End Sub



Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'Dim xCor As Single, yCor As Single
'
'   xCor = X
'   yCor = Y
'   RaiseEvent Tracking(xCor, yCor)
End Sub


Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
On Error Resume Next
   Appearance = PropBag.ReadProperty("Appearance", 1)
   BorderStyle = PropBag.ReadProperty("BorderStyle", 1)
   NoRightMargin = PropBag.ReadProperty("NoRightMargin", False)
   
   'picGraph.BorderStyle = PropBag.ReadProperty("BorderStyle", 1)
End Sub


Private Sub UserControl_Resize()
On Error Resume Next

   If UserControl.Ambient.UserMode = True Then
   'If Ambient.p .UserMode = True Then
      m_DesignTime = False
   Else
      m_DesignTime = True
   End If

   With UserControl
      picGraph.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight
   End With
'   If Ambient.UserMode = True Then
      ReDrawIt picGraph
'   End If
End Sub


Private Sub UserControl_Terminate()
   If Not (m_CU Is Nothing) Then
      Set m_CU = Nothing
   End If
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
On Error Resume Next
   PropBag.WriteProperty "Appearance", Appearance, 1
   PropBag.WriteProperty "BorderStyle", BorderStyle, 1
   PropBag.WriteProperty "NoRightMargin", NoRightMargin, False
   
   'Call PropBag.WriteProperty("BorderStyle", picGraph.BorderStyle, 1)
End Sub


Public Sub ClearTools()
Attribute ClearTools.VB_HelpID = 2614
   picGraph.MousePointer = vbDefault
   
   mvarTrends.Remove "xxGradxx"
   mvarLineObjects.Remove "xxGradxx"
   bPickLine = False
   
   bSeriesSelectionTool = False
   bSelectionTool = False
   bGroupSelectionTool = False
   bGradientTool = False
   bZoomTool = False
   bZooming = False
   bLineTool_Hz = False
   bTextTool = False
   
   bManSelectionTool = False
End Sub


Private Sub DrawTextObjects(ByVal dstDevice As Object)
Dim oText As CTextObj
Dim oldFontName As String
Dim oldForeColor As Long
Dim oldFontBold As Boolean
Dim oldFontItalic As Boolean
Dim oldFontStrikethru As Boolean
Dim oldFontUnderline As Boolean
Dim oldFontSize As Double
Dim bGotCopy As Boolean
Dim iVar As Long
Dim srcX As Double ', dstX As Double
Dim srcY As Double ', dstY As Double
Dim sng_Temp As Double

   On Error GoTo err_handler
   
   'Copy current settings
   oldFontName = dstDevice.FontName
   oldForeColor = dstDevice.ForeColor
   oldFontBold = dstDevice.FontBold
   oldFontItalic = dstDevice.FontItalic
   oldFontStrikethru = dstDevice.FontStrikethru
   oldFontUnderline = dstDevice.FontUnderline
   oldFontSize = dstDevice.FontSize
   bGotCopy = True

   'Text Objects
   For iVar = 1 To mvarTextObjects.Count
     Set oText = mvarTextObjects(iVar)
     If oText.Visible And (Not oText.Deleted) Then
      With oText
         'dstX = .PtB.X: dstY = .PtB.Y
      
'         If srcX < mvarXAxis.Min Or srcX > mvarXAxis.Max Then 'Or (srcX - sng_XDiff) > mvarXAxis.Max Then
'            'srcX = srcX - sng_XDiff
'            If srcX < mvarXAxis.Min Then
'               srcX = mvarXAxis.Min
'            Else
'               srcX = mvarXAxis.Max
'            End If
'            'srcY = (srcX * sSlope) + sYSection
'
'            'Normalize
'            'srcX = srcX + sng_XDiff
'            'srcY = srcY + sng_YDiff
'         End If
'
'         If srcY < mvarYAxis.Min Or srcY > mvarYAxis.Max Then
'            If srcY < mvarYAxis.Min Then
'               srcY = mvarYAxis.Min
'            Else
'               srcY = mvarYAxis.Max
'            End If
'            'srcX = (srcY - sYSection) / sSlope
'         End If
      
         If .Caption <> "" Then
            dstDevice.FontName = .Font.FontName
            dstDevice.ForeColor = .Font.Color
            dstDevice.FontBold = .Font.Bold
            dstDevice.FontItalic = .Font.Italic
            dstDevice.FontStrikethru = .Font.Strikethru
            dstDevice.FontUnderline = .Font.Underline
            dstDevice.FontSize = .Font.Size
            
            'sng_MidX = ((.PointA.X + 0.5 * (.PointB.X - .PointA.X))) + sng_XDiff * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
            'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
            'sng_MidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
            
            srcX = .X: srcY = .Y
            
            If Not mvarXAxis.LogScale Then
               srcX = srcX + sng_XDiff
               srcX = srcX * sFactorX + sOffsetX
            Else
               sng_Temp = srcX + sng_XDiff
               If sng_Temp > 0 Then
                  sng_Temp = Log(sng_Temp * 10) / Log(10)
               Else
                  sng_Temp = 0
               End If
               srcX = sng_Temp * sFactorX + sOffsetX  '+ (sTwipsPerPixelX * 7)

            End If
            
            If Not mvarYAxis.Reverse Then
               srcY = objGraph.ScaleHeight - sMarginBottom - ((srcY + sng_YDiff) * sFactorY)
            Else
               srcY = (srcY + sng_YDiff) * sFactorY + sOffsetY
            End If
            
            .Leftx = srcX
            .Top = srcY
            
            .Wide = dstDevice.TextWidth(.Caption) + (sTwipsPerPixelX * 8)
            .Height = dstDevice.TextHeight(.Caption) '+ (sTwipsPerPixelY * 2)
            If Not .Transparent Then
               
               'Shadow
               'DrawAbsoluteBox .Leftx + (sTwipsPerPixelX * 2), .Top + (sTwipsPerPixelY * 2), .Leftx + .Wide + (sTwipsPerPixelX * 2), .Top + .Height + (sTwipsPerPixelY * 2), &HC0C0C0, &HC0C0C0
               
               If .Border Then
                  DrawAbsoluteBox .Leftx, .Top, .Leftx + .Wide, .Top + .Height, .BorderColor, .BackColor
               Else
                  DrawAbsoluteBox .Leftx, .Top, .Leftx + .Wide, .Top + .Height, .BackColor, .BackColor
               End If
            Else
               If .Border Then
                  DrawAbsoluteBorder .Leftx, .Top, .Leftx + .Wide, .Top + .Height, .BorderColor
               End If
            End If
            dstDevice.CurrentX = .Leftx + (sTwipsPerPixelX * 4)
            dstDevice.CurrentY = .Top
            dstDevice.ForeColor = .Font.Color

            dstDevice.Print .Caption
               
         End If
      
      End With
     End If 'If oText.Visible And (Not oText.Deleted) Then
   Next

exit_sub:
   'Restore settings
   If bGotCopy Then
      dstDevice.FontName = oldFontName
      dstDevice.ForeColor = oldForeColor
      dstDevice.FontBold = oldFontBold
      dstDevice.FontItalic = oldFontItalic
      dstDevice.FontStrikethru = oldFontStrikethru
      dstDevice.FontUnderline = oldFontUnderline
      dstDevice.FontSize = oldFontSize
   End If
   
   If Not (oText Is Nothing) Then
      Set oText = Nothing
   End If
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawTextObjects() " & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
   Resume
End Sub


Private Sub DrawTrendLines(ByVal dstDevice As Object)
Dim oTrend As CTrend
Dim xCor(1) As Double
Dim yCor(1) As Double
Dim srcX As Double, srcY As Double
Dim dstX As Double, dstY As Double
Dim sSlope As Double
Dim sYSection As Double
Dim sng_MidX As Double, sng_MidY As Double
Dim dblWidth As Double
Dim dblHeight As Double
Dim szEquation As String
Dim szRSquared As String
Dim dblActualMidX As Double
Dim dblActualMidY As Double

Dim oldFontName As String
Dim oldForeColor As Long
Dim oldFontBold As Boolean
Dim oldFontItalic As Boolean
Dim oldFontStrikethru As Boolean
Dim oldFontUnderline As Boolean
Dim oldFontSize As Double
Dim bGotCopy As Boolean

   On Error GoTo err_handler
   
   'Copy current settings
   oldFontName = dstDevice.FontName
   oldForeColor = dstDevice.ForeColor
   oldFontBold = dstDevice.FontBold
   oldFontItalic = dstDevice.FontItalic
   oldFontStrikethru = dstDevice.FontStrikethru
   oldFontUnderline = dstDevice.FontUnderline
   oldFontSize = dstDevice.FontSize
   bGotCopy = True

   
   For Each oTrend In mvarTrends 'iVar = 1 To mvarTrends.Count '
      'Set oTrend = mvarTrends(iVar)
      With oTrend
         If .Visible And (Not .Deleted) Then
            
'Dim sTmpX As Single
'Dim sTmpY As Single

      'If .PointB.X < .PointA.X Then
      '   srcX = .PointB.X: srcY = .PointB.Y
      '   dstX = .PointA.X: dstY = .PointA.Y
      'Else
         srcX = .PointA.X: srcY = .PointA.Y
         dstX = .PointB.X: dstY = .PointB.Y
      'End If
      
      xCor(0) = srcX: xCor(1) = dstX
      yCor(0) = srcY: yCor(1) = dstY
      LinRegsngArr xCor(), yCor(), sSlope, sYSection
      'oTrend.Slope = sSlope
      'oTrend.YSection = sYSection
      'oTrend.RSquared = dblRSquared
      
      'If srcX < mvarXAxis.Min Then 'Or (srcX - sng_XDiff) > mvarXAxis.Max Then
      If srcX < mvarXAxis.Min Or srcX > mvarXAxis.Max Then 'Or (srcX - sng_XDiff) > mvarXAxis.Max Then
         'srcX = srcX - sng_XDiff
         If srcX < mvarXAxis.Min Then
            srcX = mvarXAxis.Min
         Else
            srcX = mvarXAxis.Max
         End If
         srcY = (srcX * sSlope) + sYSection
         
         'Normalize
         'srcX = srcX + sng_XDiff
         'srcY = srcY + sng_YDiff
      End If
      
      If srcY < mvarYAxis.Min Or srcY > mvarYAxis.Max Then
         If srcY < mvarYAxis.Min Then
            srcY = mvarYAxis.Min
         Else
            srcY = mvarYAxis.Max
         End If
         
         'Previously experiencing /0 error
         srcX = (srcY - sYSection) '/ sSlope
         If sSlope <> 0 Then
            srcX = srcX / sSlope
         End If
      End If
      
      If dstX < mvarXAxis.Min Or dstX > mvarXAxis.Max Then
         If dstX < mvarXAxis.Min Then
            dstX = mvarXAxis.Min
         Else
            dstX = mvarXAxis.Max
         End If
         dstY = (dstX * sSlope) + sYSection
      End If
      If dstY < mvarYAxis.Min Or dstY > mvarYAxis.Max Then
         If dstY < mvarYAxis.Min Then
            dstY = mvarYAxis.Min
         Else
            dstY = mvarYAxis.Max
         End If
         
         'Previously experiencing /0 error
         dstX = (dstY - sYSection) '/ sSlope
         If sSlope <> 0 Then
            dstX = dstX / sSlope
         End If
      End If

          If (srcX = mvarXAxis.Min And dstX = mvarXAxis.Min) Or (srcX = mvarXAxis.Max And dstX = mvarXAxis.Max) Or (srcY = mvarYAxis.Min And dstY = mvarYAxis.Min) Or (srcY = mvarYAxis.Max And dstY = mvarYAxis.Max) Then
            'Line on boundary
          Else
            'DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size, .LineStyle
            DrawLine srcX + sng_XDiff, srcY + sng_YDiff, dstX + sng_XDiff, dstY + sng_YDiff, .Color, .Size, .LineStyle
            
            If oTrend.Key <> "xxGradxx" Then
               
               dstDevice.FontName = .Font.FontName
               dstDevice.ForeColor = .Font.Color
               dstDevice.FontBold = .Font.Bold
               dstDevice.FontItalic = .Font.Italic
               dstDevice.FontStrikethru = .Font.Strikethru
               dstDevice.FontUnderline = .Font.Underline
               dstDevice.FontSize = .Font.Size
               
               'sng_MidX = ((.PointA.X + 0.5 * (.PointB.X - .PointA.X))) + sng_XDiff * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
               'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
               sng_MidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
               If mvarXAxis.LogScale = True Then
                  sng_MidY = Log(sng_MidX) * 8.493068 + 125.9045
                  sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
               Else
                  'sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
                  sng_MidY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
               End If
               sng_MidX = sng_MidX * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
               
               dblActualMidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
               dblActualMidX = dblActualMidX * sFactorX + sOffsetX  ' + (sTwipsPerPixelX * 5)
               dblActualMidY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY  '- (dstDevice.TextHeight(oTrend.Caption) / 2)

               .CaptionX = sng_MidX
               .CaptionY = sng_MidY
'               oTrend.CaptionOffsetX = 0
'               oTrend.CaptionOffsetY = 0
               .CaptionWidth = 0 'dstDevice.TextWidth(oTrend.Caption)
               .CaptionHeight = 0 'dstDevice.TextHeight(oTrend.Caption)
            
               If .ShowGradient Then
                  dblWidth = dstDevice.TextWidth(.Caption)
                  If dblWidth > .CaptionWidth Then
                     .CaptionWidth = dblWidth
                  End If
                  .CaptionHeight = dstDevice.TextHeight(.Caption)
               End If
               
               If .ShowLabel Then
                  If .TrendLabel <> "" Then
                     dblWidth = dstDevice.TextWidth(.TrendLabel)
                  Else
                     dblWidth = dstDevice.TextWidth("NoName")
                  End If
                  If dblWidth > .CaptionWidth Then
                     .CaptionWidth = dblWidth
                  End If
                  .CaptionHeight = .CaptionHeight + dstDevice.TextHeight(.TrendLabel)
               End If
            
               If .ShowEquation Then
'                  szEquation = "y = " & Format$(.Slope, "0.0000") & "x"
'                  If .YSection > 0 Then
'                     szEquation = szEquation & " + " & Format$(.YSection, "0.0000")
'                  ElseIf .YSection < 0 Then
'                     szEquation = szEquation & " - " & Format$(Abs(.YSection), "0.0000")
'                  End If
                  

                  'Gradient value could be in different UOM so don't use for formula display
                  'szEquation = "Pressure = " & Format$(.Gradient, "0.000") & " x Depth"
                  szEquation = "Pressure = " & Format$((1 / .Slope), "0.000") & " x Depth"
                  If (-1 * .YSection > 0) Then
                     'szEquation = szEquation & " + " & Format$((.YSection * -1) * .Gradient, "0.00")
                     szEquation = szEquation & " + " & Format$((.YSection * -1) * (1 / .Slope), "0.00")
                  ElseIf (-1 * .YSection) < 0 Then
                     'szEquation = szEquation & " - " & Format$(Abs((.YSection * -1) * .Gradient), "0.00")
                     szEquation = szEquation & " - " & Format$(Abs((.YSection * -1) * (1 / .Slope)), "0.00")
                  End If
                  
                  dblWidth = dstDevice.TextWidth(szEquation)
                  If dblWidth > .CaptionWidth Then
                     .CaptionWidth = dblWidth
                  End If
                  .CaptionHeight = .CaptionHeight + dstDevice.TextHeight(szEquation)
               End If
               
               If .ShowRSquared Then
                  szRSquared = "R" & Chr$(178) & " = " & Format$(.Rsquared, "0.0000")
                  dblWidth = dstDevice.TextWidth(szRSquared)
                  If dblWidth > .CaptionWidth Then
                     .CaptionWidth = dblWidth
                  End If
                  .CaptionHeight = .CaptionHeight + dstDevice.TextHeight(szEquation)
               End If
               
               If .CaptionWidth <> 0 Then
                  .CaptionWidth = .CaptionWidth + (sTwipsPerPixelX * 6)
                  'If TypeName(dstDevice) = "Printer" Then
                  '   dstDevice.CurrentX = sng_MidX
                  '   dstDevice.CurrentY = sng_MidY
                  '   dstDevice.Print oTrend.Caption
                  'Else
   
                  'Draw Tag-Line
                  If .CaptionOffsetX <> 0 Or .CaptionOffsetY <> 0 Then
                     LineAPI dstDevice, dblActualMidX, dblActualMidY, .CaptionX + .CaptionOffsetX + (.CaptionWidth / 2), .CaptionY + .CaptionOffsetY + (.CaptionHeight / 2), 1, .TagLineColor, .TagLineStyle
                  End If
                  
                  If .CaptionTransparent Then
                     dstDevice.FillStyle = vbFSTransparent
                  Else
                     dstDevice.FillStyle = vbFSSolid
                  End If
                     
                  If .CaptionBorder Then
                     DrawAbsoluteBox .CaptionX + .CaptionOffsetX, .CaptionY + .CaptionOffsetY, .CaptionX + .CaptionOffsetX + .CaptionWidth, .CaptionY + .CaptionOffsetY + .CaptionHeight, .CaptionBorderColor, .CaptionBackColor, dstDevice.FillStyle
                  Else
                     If Not oTrend.CaptionTransparent Then
                        DrawAbsoluteBox .CaptionX + .CaptionOffsetX, .CaptionY + .CaptionOffsetY, .CaptionX + .CaptionOffsetX + .CaptionWidth, .CaptionY + .CaptionOffsetY + .CaptionHeight, .CaptionBackColor, .CaptionBackColor, dstDevice.FillStyle
                     End If
                  End If
               
               End If
               
               dstDevice.FillStyle = vbFSSolid
               
               dstDevice.CurrentX = .CaptionX + .CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
               dstDevice.CurrentY = .CaptionY + .CaptionOffsetY 'sng_MidY
               
               If .ShowLabel Then
                  dstDevice.CurrentX = .CaptionX + .CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
                  If .TrendLabel <> "" Then
                     dstDevice.Print .TrendLabel
                  Else
                     dstDevice.Print "NoName"
                  End If
               End If
               
               If .ShowGradient Then
                  dstDevice.CurrentX = .CaptionX + .CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
                  dstDevice.Print .Caption
               End If
               
               If .ShowEquation Then
                  dstDevice.CurrentX = .CaptionX + .CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
                  dstDevice.Print szEquation
               End If
            
               If .ShowRSquared Then
                  dstDevice.CurrentX = oTrend.CaptionX + oTrend.CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
                  dstDevice.Print szRSquared
               End If
               dstDevice.FillStyle = vbFSSolid
               'End If
            Else
                If iPickTrend > 0 Then
                    If mvarTrends(iPickTrend).KeepWithData = True And mvarTrends(iPickTrend).LinearRegressionLine = False Then
                        DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, vbBlack, stCircle
                        DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, vbBlack, stCircle
                    Else
                        DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
                        DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
                    End If
                Else
                   DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
                   DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
                End If
            End If
          End If  'Line on boundary
         End If   'If .Visible Then
         
      End With
   Next
   
exit_sub:
   'Restore settings
   If bGotCopy Then
      dstDevice.FontName = oldFontName
      dstDevice.ForeColor = oldForeColor
      dstDevice.FontBold = oldFontBold
      dstDevice.FontItalic = oldFontItalic
      dstDevice.FontStrikethru = oldFontStrikethru
      dstDevice.FontUnderline = oldFontUnderline
      dstDevice.FontSize = oldFontSize
   End If
   If Not (oTrend Is Nothing) Then
      Set oTrend = Nothing
   End If
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawTrendLines() " & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
   Resume
End Sub


Private Sub DrawLineObjects(ByVal dstDevice As Object)
Dim oLineObj As CLineObj
Dim xCor(1) As Double
Dim yCor(1) As Double
Dim srcX As Double, srcY As Double
Dim dstX As Double, dstY As Double
Dim tmpX As Double, tmpY As Double
Dim sSlope As Double
Dim sYSection As Double
Dim sng_MidX As Double, sng_MidY As Double
Dim dblWidth As Double
Dim dblHeight As Double
Dim szEquation As String
Dim szRSquared As String
Dim dblActualMidX As Double
Dim dblActualMidY As Double
Dim dblActualLeftX As Double
Dim dblActualRightX As Double

Dim oldFontName As String
Dim oldForeColor As Long
Dim oldFontBold As Boolean
Dim oldFontItalic As Boolean
Dim oldFontStrikethru As Boolean
Dim oldFontUnderline As Boolean
Dim oldFontSize As Double
Dim bGotCopy As Boolean

   On Error GoTo err_handler
   
   If mvarLineObjects.Count = 0 Then
      GoTo exit_sub
   End If
   
   'Copy current settings
   oldFontName = dstDevice.FontName
   oldForeColor = dstDevice.ForeColor
   oldFontBold = dstDevice.FontBold
   oldFontItalic = dstDevice.FontItalic
   oldFontStrikethru = dstDevice.FontStrikethru
   oldFontUnderline = dstDevice.FontUnderline
   oldFontSize = dstDevice.FontSize
   bGotCopy = True

   
   For Each oLineObj In mvarLineObjects   'iVar = 1 To mvarTrends.Count '
      'Set oTrend = mvarTrends(iVar)
      With oLineObj
         If .Visible Then
            
'Dim sTmpX As Single
'Dim sTmpY As Single

      'If .PointB.X < .PointA.X Then
      '   srcX = .PointB.X: srcY = .PointB.Y
      '   dstX = .PointA.X: dstY = .PointA.Y
      'Else
         srcX = .PointA.X: srcY = .PointA.Y
         dstX = .PointB.X: dstY = .PointB.Y
         If srcX > dstX Then
            tmpX = srcX: tmpY = srcY
            srcX = dstX: srcY = dstY
            dstX = tmpX: dstY = tmpY
         End If
         
      'End If
      
      xCor(0) = srcX: xCor(1) = dstX
      yCor(0) = srcY: yCor(1) = dstY
      LinRegsngArr xCor(), yCor(), sSlope, sYSection
      'oTrend.Slope = sSlope
      'oTrend.YSection = sYSection
      'oTrend.RSquared = dblRSquared
      
      'If srcX < mvarXAxis.Min Then 'Or (srcX - sng_XDiff) > mvarXAxis.Max Then
      If srcX < mvarXAxis.Min Or srcX > mvarXAxis.Max Then 'Or (srcX - sng_XDiff) > mvarXAxis.Max Then
         'srcX = srcX - sng_XDiff
         If srcX < mvarXAxis.Min Then
            srcX = mvarXAxis.Min
         Else
            srcX = mvarXAxis.Max
         End If
         srcY = (srcX * sSlope) + sYSection
         
         'Normalize
         'srcX = srcX + sng_XDiff
         'srcY = srcY + sng_YDiff
      End If
      
      If srcY < mvarYAxis.Min Or srcY > mvarYAxis.Max Then
         If srcY < mvarYAxis.Min Then
            srcY = mvarYAxis.Min
         Else
            srcY = mvarYAxis.Max
         End If
         
         'Previously experiencing /0 error
         srcX = (srcY - sYSection) '/ sSlope
         If sSlope <> 0 Then
            srcX = srcX / sSlope
         End If
      End If
      
      If dstX < mvarXAxis.Min Or dstX > mvarXAxis.Max Then
         If dstX < mvarXAxis.Min Then
            dstX = mvarXAxis.Min
         Else
            dstX = mvarXAxis.Max
         End If
         dstY = (dstX * sSlope) + sYSection
      End If
      If dstY < mvarYAxis.Min Or dstY > mvarYAxis.Max Then
         If dstY < mvarYAxis.Min Then
            dstY = mvarYAxis.Min
         Else
            dstY = mvarYAxis.Max
         End If
         
         'Previously experiencing /0 error
         dstX = (dstY - sYSection) '/ sSlope
         If sSlope <> 0 Then
            dstX = dstX / sSlope
         End If
      End If

          If (srcX = mvarXAxis.Min And dstX = mvarXAxis.Min) Or (srcX = mvarXAxis.Max And dstX = mvarXAxis.Max) Or (srcY = mvarYAxis.Min And dstY = mvarYAxis.Min) Or (srcY = mvarYAxis.Max And dstY = mvarYAxis.Max) Then
            'Line on boundary
          Else
            'DrawLine .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Color, .Size, .LineStyle
            DrawLine srcX + sng_XDiff, srcY + sng_YDiff, dstX + sng_XDiff, dstY + sng_YDiff, .Color, .Size, .LineStyle
            
            If .Key <> "xxGradxx" Then
               
               dstDevice.FontName = .Font.FontName
               dstDevice.ForeColor = .Font.Color
               dstDevice.FontBold = .Font.Bold
               dstDevice.FontItalic = .Font.Italic
               dstDevice.FontStrikethru = .Font.Strikethru
               dstDevice.FontUnderline = .Font.Underline
               dstDevice.FontSize = .Font.Size
               
               'sng_MidX = ((.PointA.X + 0.5 * (.PointB.X - .PointA.X))) + sng_XDiff * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
               'sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) + sng_XDiff
               sng_MidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
               If mvarXAxis.LogScale = True Then
                  sng_MidY = Log(sng_MidX) * 8.493068 + 125.9045
                  sng_MidY = (sng_MidY + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(.Label) / 2)
               Else
                  'sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(oTrend.Caption) / 2)
                  sng_MidY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(.Label) / 2)
               End If
               sng_MidX = sng_MidX * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
               
               dblActualMidX = (srcX + 0.5 * (dstX - srcX)) + sng_XDiff
               dblActualMidX = dblActualMidX * sFactorX + sOffsetX  ' + (sTwipsPerPixelX * 5)
               dblActualMidY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY  '- (dstDevice.TextHeight(oTrend.Caption) / 2)

               dblActualLeftX = (srcX + sng_XDiff) * sFactorX + sOffsetX
               dblActualRightX = (dstX + sng_XDiff) * sFactorX + sOffsetX
               
               .CaptionX = sng_MidX
               .CaptionY = sng_MidY
'               oTrend.CaptionOffsetX = 0
'               oTrend.CaptionOffsetY = 0
               .CaptionWidth = 0 'dstDevice.TextWidth(oTrend.Caption)
               .CaptionHeight = 0 'dstDevice.TextHeight(oTrend.Caption)
            
               dblWidth = 0
               If .ShowLabel Then
                  If .Label <> "" Then
                     dblWidth = dstDevice.TextWidth(.Label)
'                  Else
'                     dblWidth = dstDevice.TextWidth("NoName")
                  End If
                  If dblWidth > .CaptionWidth Then
                     .CaptionWidth = dblWidth
                  End If
                  .CaptionHeight = .CaptionHeight + dstDevice.TextHeight(.Label)
               End If
            
               If .CaptionWidth <> 0 Then
                  .CaptionWidth = .CaptionWidth + (sTwipsPerPixelX * 6)
                  'If TypeName(dstDevice) = "Printer" Then
                  '   dstDevice.CurrentX = sng_MidX
                  '   dstDevice.CurrentY = sng_MidY
                  '   dstDevice.Print oTrend.Caption
                  'Else
   
                  If .CaptionHzAlign = hAlignRight Then
                     .CaptionX = (dstX + sng_XDiff) * sFactorX + sOffsetX + (sTwipsPerPixelX * 3)
                  ElseIf .CaptionHzAlign = hAlignLeft Then
                     .CaptionX = (srcX + sng_XDiff) * sFactorX + sOffsetX - .CaptionWidth - (sTwipsPerPixelX * 3)
                  Else
                     .CaptionX = srcX + (0.5 * (dstX - srcX))
                     .CaptionX = (.CaptionX + sng_XDiff) * sFactorX + sOffsetX
                     .CaptionX = .CaptionX - (.CaptionWidth * 0.5)
                  End If
                  
                  If .CaptionVertAlign = vAlignNone Then
                     .CaptionY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY
                     .CaptionY = .CaptionY - (.CaptionHeight / 2)
                     'dblActualMidY = (srcY + 0.5 * (dstY - srcY) + sng_YDiff) * sFactorY + sOffsetY  '- (dstDevice.TextHeight(oTrend.Caption) / 2)
                  ElseIf .CaptionVertAlign = vAlignTop Then
                     .CaptionY = (srcY + sng_YDiff) * sFactorY + sOffsetY
                     .CaptionY = .CaptionY - .CaptionHeight - sTwipsPerPixelY
                  ElseIf .CaptionVertAlign = vAlignBottom Then
                     .CaptionY = (dstY + sng_YDiff) * sFactorY + sOffsetY + sTwipsPerPixelY
                     '.CaptionY = .CaptionY - .CaptionHeight
                  End If
                  
                  'Draw Tag-Line
                  If .CaptionOffsetX <> 0 Or .CaptionOffsetY <> 0 Then
                     'LineAPI dstDevice, dblActualMidX, dblActualMidY, .CaptionX + .CaptionOffsetX + (.CaptionWidth / 2), .CaptionY + .CaptionOffsetY + (.CaptionHeight / 2), 1, .TagLineColor, .TagLineStyle
                     If .CaptionHzAlign = hAlignLeft Then
                        LineAPI dstDevice, dblActualLeftX, dblActualMidY, .CaptionX + .CaptionOffsetX + (.CaptionWidth / 2), .CaptionY + .CaptionOffsetY + (.CaptionHeight / 2), 1, .TagLineColor, .TagLineStyle
                     ElseIf .CaptionHzAlign = hAlignRight Then
                        LineAPI dstDevice, dblActualRightX, dblActualMidY, .CaptionX + .CaptionOffsetX + (.CaptionWidth / 2), .CaptionY + .CaptionOffsetY + (.CaptionHeight / 2), 1, .TagLineColor, .TagLineStyle
                     Else
                        LineAPI dstDevice, dblActualMidX, dblActualMidY, .CaptionX + .CaptionOffsetX + (.CaptionWidth / 2), .CaptionY + .CaptionOffsetY + (.CaptionHeight / 2), 1, .TagLineColor, .TagLineStyle
                     End If
                  End If
                  
                  If .CaptionTransparent Then
                     dstDevice.FillStyle = vbFSTransparent
                  Else
                     dstDevice.FillStyle = vbFSSolid
                  End If
                     
                  
                  If .CaptionBorder Then
                     DrawAbsoluteBox .CaptionX + .CaptionOffsetX, .CaptionY + .CaptionOffsetY, .CaptionX + .CaptionOffsetX + .CaptionWidth, .CaptionY + .CaptionOffsetY + .CaptionHeight, .CaptionBorderColor, .CaptionBackColor, dstDevice.FillStyle
                  Else
                     If Not .CaptionTransparent Then
                        DrawAbsoluteBox .CaptionX + .CaptionOffsetX, .CaptionY + .CaptionOffsetY, .CaptionX + .CaptionOffsetX + .CaptionWidth, .CaptionY + .CaptionOffsetY + .CaptionHeight, .CaptionBackColor, .CaptionBackColor, dstDevice.FillStyle
                     End If
                  End If
               
               End If
               
               dstDevice.FillStyle = vbFSSolid
               
               dstDevice.CurrentX = .CaptionX + .CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
               dstDevice.CurrentY = .CaptionY + .CaptionOffsetY 'sng_MidY
               
               If .ShowLabel Then
                  dstDevice.CurrentX = .CaptionX + .CaptionOffsetX + (sTwipsPerPixelX * 3) 'sng_MidX
                  If .Label <> "" Then
                     dstDevice.Print .Label
'                  Else
'                     dstDevice.Print "NoName"
                  End If
               End If
               
               dstDevice.FillStyle = vbFSSolid
               'End If
            Else
               DrawPoint .PointA.X + sng_XDiff, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
               DrawPoint .PointB.X + sng_XDiff, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            End If
          End If  'Line on boundary
         End If   'If .Visible Then
         
      End With
   Next
   
exit_sub:
   'Restore settings
   If bGotCopy Then
      dstDevice.FontName = oldFontName
      dstDevice.ForeColor = oldForeColor
      dstDevice.FontBold = oldFontBold
      dstDevice.FontItalic = oldFontItalic
      dstDevice.FontStrikethru = oldFontStrikethru
      dstDevice.FontUnderline = oldFontUnderline
      dstDevice.FontSize = oldFontSize
   End If
   If Not (oLineObj Is Nothing) Then
      Set oLineObj = Nothing
   End If
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & ".DrawLineObjects() " & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
   Resume
End Sub

