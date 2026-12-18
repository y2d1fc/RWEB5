VERSION 5.00
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGraphing.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSurveyGraph 
   Caption         =   "Dialog Caption"
   ClientHeight    =   10080
   ClientLeft      =   2775
   ClientTop       =   3765
   ClientWidth     =   11400
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   2
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   10080
   ScaleWidth      =   11400
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ImageList imlToolbarIcons 
      Left            =   360
      Top             =   7710
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":0000
            Key             =   "imgGraphSelect"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":0352
            Key             =   "imgFormationsOff"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":06A4
            Key             =   "imgFormationsOn"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":09F6
            Key             =   "imgPointsOff"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":0D48
            Key             =   "imgPointsOn"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":109A
            Key             =   "imgSurveySelect"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":13EC
            Key             =   "imgZoomIn"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurveyGraph.frx":14FE
            Key             =   "imgZoomOut"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbrSurveyGraph 
      Align           =   1  'Align Top
      Height          =   570
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   1005
      ButtonWidth     =   1588
      ButtonHeight    =   953
      AllowCustomize  =   0   'False
      Appearance      =   1
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   10
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Graph"
            Key             =   "btnGraphType"
            Object.ToolTipText     =   "Graph Type"
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   9
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeTVD"
                  Text            =   "True Vertical Depth vs Vertical Section"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeXY"
                  Text            =   "X/Y"
               EndProperty
               BeginProperty ButtonMenu3 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeNorthingEasting"
                  Text            =   "Northing/Easting"
               EndProperty
               BeginProperty ButtonMenu4 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeTVD_DLS"
                  Text            =   "True Vertical Depth vs Dogleg Severity"
               EndProperty
               BeginProperty ButtonMenu5 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeTVD_Inclination"
                  Text            =   "True Vertical Depth vs Inclination"
               EndProperty
               BeginProperty ButtonMenu6 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeTVD_Azimuth"
                  Text            =   "True Vertical Depth vs Azimuth"
               EndProperty
               BeginProperty ButtonMenu7 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeMD_DLS"
                  Text            =   "Measured Depth vs Dogleg Severity"
               EndProperty
               BeginProperty ButtonMenu8 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeMD_Inclination"
                  Text            =   "Measured Depth vs Inclination"
               EndProperty
               BeginProperty ButtonMenu9 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnGraphTypeMD_Azimuth"
                  Text            =   "Measured Depth vs Azimuth"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Survey"
            Key             =   "btnSurvey"
            Object.ToolTipText     =   "Survey Selection"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Formations"
            Key             =   "btnFormations"
            Object.ToolTipText     =   "Formations"
            Style           =   1
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Points"
            Key             =   "btnPoints"
            Object.ToolTipText     =   "Show Points"
            Style           =   1
            Value           =   1
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Zoom"
            Key             =   "btnZoomIn"
            Object.ToolTipText     =   "Zoom In"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "UnZoom"
            Key             =   "btnZoomOut"
            Object.ToolTipText     =   "Default View"
         EndProperty
      EndProperty
      Begin VB.CheckBox chkLockAspect 
         Caption         =   "Lock Aspect 1:1"
         Height          =   225
         Left            =   8280
         TabIndex        =   7
         Top             =   90
         Width           =   1545
      End
   End
   Begin VB.CommandButton cmdSurveys 
      Caption         =   "Surveys..."
      Enabled         =   0   'False
      Height          =   375
      Left            =   8580
      TabIndex        =   5
      Top             =   9570
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CheckBox chkShowPointsx 
      Caption         =   "Show Points"
      Enabled         =   0   'False
      Height          =   225
      Left            =   3810
      TabIndex        =   4
      Top             =   9630
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CheckBox chkCurve 
      Caption         =   "Smooth Curve"
      Enabled         =   0   'False
      Height          =   225
      Left            =   2100
      TabIndex        =   3
      Top             =   9630
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CheckBox chkFormationsx 
      Caption         =   "Formations"
      Enabled         =   0   'False
      Height          =   225
      Left            =   60
      TabIndex        =   2
      Top             =   9630
      Visible         =   0   'False
      Width           =   1245
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   285
      Left            =   0
      TabIndex        =   1
      Top             =   9795
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   503
      ShowTips        =   0   'False
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
            Text            =   "XCor"
            TextSave        =   "XCor"
            Key             =   "pnlXCorLabel"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1773
            MinWidth        =   1764
            Text            =   "555"
            TextSave        =   "555"
            Key             =   "pnlXCorData"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
            Text            =   "YCor"
            TextSave        =   "YCor"
            Key             =   "pnlYCorLabel"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1773
            MinWidth        =   1764
            Key             =   "pnlYCorData"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin PDSIGraphing.PDSIGraph PDSIGraph1 
      Height          =   7605
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   13414
   End
End
Attribute VB_Name = "frmSurveyGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
'Modification
'
'ER-20140923-1.  Enable show formation tops (just like on TvsD vs VS) for all plots except XY and NorthingEasting
'ER-20140925-2.  Enable show formation tops for TVD report
'ER-20140925-3.  Enable show formation tops for MD report
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'ER-20140925-5.  Enable show formation tops for TVD report
'ER-20140925-6.  Enable show formation tops for MD report
'ER-20140925-7.  Enable show formation tops for TVD report
'ER-20140925-8.  Enable show formation tops for MD report

Public ors As ADODB.Recordset
Dim oCU As PDSIUOM.UOM

Dim bScale As Boolean
Dim lGraphType As Long
Public sGraphSurveyID As String

Dim dblVertSectAzimuth As Double

Dim oSurveyHdr As ADODB.Recordset
Private bAutoScale As Boolean
Private bUnzoomedLockState As Boolean
Private bUnzoomed As Boolean

Private l_SngMinX As Double
Private l_SngMaxX As Double
Private l_SngMinY As Double
Private l_SngMaxY As Double
Private sUOM As String

Private Const FORM_MIN_WIDTH = 11235
Private Const FORM_MIN_HEIGHT = 7230


Private Sub chkCurve_Click()
'   If lGraphType = 1 Then
'      GraphTVD
'   Else
'      GraphXY
'   End If
End Sub


Private Sub chkFormationsx_Click()
'   If chkFormations.Value Then
'      GetFormationData
'   Else
'      Do While PDSIGraph1.Lines.Count > 0
'      'Do While PDSIGraph1.Trends.Count > 0
'      '   PDSIGraph1.Trends.Remove 1
'         PDSIGraph1.Lines.Remove 1
'      Loop
'      PDSIGraph1.Refresh
'   End If
End Sub


Private Sub chkLockAspect_Click()
   If bUnzoomed Then
      bUnzoomedLockState = (chkLockAspect.value = vbChecked)
   End If

   If chkLockAspect.value = vbChecked Then
      bAutoScale = True
      Call ScaleSurveyGraphUnitWithAspect
      'Call ScaleSurveyGraphUnit
   Else
'      l_SngMinX = PDSIGraph1.XAxis.min
'      l_SngMaxX = PDSIGraph1.XAxis.Max
'      l_SngMinY = PDSIGraph1.YAxis.min
'      l_SngMaxY = PDSIGraph1.YAxis.Max
      
      PDSIGraph1.XAxis.min = l_SngMinX
      PDSIGraph1.XAxis.Max = l_SngMaxX
      PDSIGraph1.YAxis.min = l_SngMinY
      PDSIGraph1.YAxis.Max = l_SngMaxY
   
   
   End If

   Call ScaleSurveyGraphUnit

   PDSIGraph1.Refresh

End Sub

Private Sub chkShowPointsx_Click()
   
'   Select Case lGraphType
'      Case 1: GraphTVD
'      Case 2: GraphXY
'      Case 3: GraphEastingNorthing
'   End Select
End Sub

Private Sub cmdSurveys_Click()
Dim oSurveySelect As frmSurveySelect
Dim lVar As Long
Dim bRedraw As Boolean

   On Error GoTo err_handler
   
   bRedraw = False
   Set oSurveySelect = New frmSurveySelect
   oSurveySelect.sCurrentGraph = sGraphSurveyID
   oSurveySelect.Show vbModal, Me
   
   If oSurveySelect.bSurveyOK Then
      sGraphSurveyID = ""
      bRedraw = True
      
      For lVar = 1 To oSurveySelect.colSurveySelected.Count
         If Len(sGraphSurveyID) > 0 Then
            sGraphSurveyID = sGraphSurveyID & ","
         End If
         sGraphSurveyID = sGraphSurveyID & SqlChar(oSurveySelect.colSurveySelected(lVar))

      Next
   End If
   
   ReleaseObject oSurveySelect
   DoEvents
   
   GraphRecordSet
   
   If bRedraw Then
      
      If Not bAutoScale Then
         PDSIGraph1.ZoomXAxis.min = PDSIGraph1.XAxis.min
         PDSIGraph1.ZoomXAxis.Max = PDSIGraph1.XAxis.Max
         PDSIGraph1.ZoomXAxis.unit = PDSIGraph1.XAxis.unit
         PDSIGraph1.ZoomXAxis.MinorUnit = PDSIGraph1.XAxis.MinorUnit
         
         PDSIGraph1.ZoomYAxis.min = PDSIGraph1.YAxis.min
         PDSIGraph1.ZoomYAxis.Max = PDSIGraph1.YAxis.Max
         PDSIGraph1.ZoomYAxis.unit = PDSIGraph1.YAxis.unit
         PDSIGraph1.ZoomYAxis.MinorUnit = PDSIGraph1.YAxis.MinorUnit
      End If
      
'      Select Case lGraphType
'         Case 1: DrawGraph 1  'GraphTVD
'         Case 2: DrawGraph 2  'GraphXY
'         Case 3: DrawGraph 3  'GraphEastingNorthing
'         Case 4: DrawGraph 4  'Depth_v_DLS True    'TVD v DLS
'         Case 5: DrawGraph 5  'GraphTVD_v_Inclination
'         Case 6: DrawGraph 6  'GraphTVD_v_Azimuth
'
'         Case 7: DrawGraph 7  'Depth_v_DLS False   'MD v DLS
'         Case 8: DrawGraph 8  'GraphTVD_v_Inclination
'         Case 9: DrawGraph 9  'GraphTVD_v_Azimuth
'
'      End Select
   
      DrawGraph lGraphType
      
      If Not bAutoScale Then
         PDSIGraph1.XAxis.min = PDSIGraph1.ZoomXAxis.min
         PDSIGraph1.XAxis.Max = PDSIGraph1.ZoomXAxis.Max
         PDSIGraph1.XAxis.unit = PDSIGraph1.ZoomXAxis.unit
         PDSIGraph1.XAxis.MinorUnit = PDSIGraph1.ZoomXAxis.MinorUnit
         
         PDSIGraph1.YAxis.min = PDSIGraph1.ZoomYAxis.min
         PDSIGraph1.YAxis.Max = PDSIGraph1.ZoomYAxis.Max
         PDSIGraph1.YAxis.unit = PDSIGraph1.ZoomYAxis.unit
         PDSIGraph1.YAxis.MinorUnit = PDSIGraph1.ZoomYAxis.MinorUnit
         
         PDSIGraph1.Refresh
      End If
   End If

exit_sub:
   ReleaseObject oSurveySelect
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdSurveys_Click"
   Resume exit_sub
End Sub


Private Sub LoadGraphTitle()
   With PDSIGraph1.GraphText
      .Title = Current.Well.Name '"Title"
      .TitleFont.Bold = True
      .TitleFont.Size = 9
      
      .SubTitleFont.Size = 9
      Select Case lGraphType
         Case 1: .SubTitle = "True Vertical Depth"
         Case 2: .SubTitle = "X/Y Displacement"
         Case 3: .SubTitle = "Easting/Northing Displacement"
         Case 4: .SubTitle = "True Vertical Depth vs Dogleg Severity"
         Case 5: .SubTitle = "True Vertical Depth vs Inclination"
         Case 6: .SubTitle = "True Vertical Depth vs Azimuth"
         
         Case 7: .SubTitle = "Measured Depth vs Dogleg Severity"
         Case 8: .SubTitle = "Measured Depth vs Inclination"
         Case 9: .SubTitle = "Measured Depth vs Azimuth"
         
      End Select
      
      '.SubTitle = "Sub Title"
      .Text = "Vertical Section Azimuth = " & Format$(dblVertSectAzimuth, "0.00") & oCU.Label("Dir_Survey_Hdr", "Vert_Sect_Plane")
      .Visible = True
   End With

End Sub


'Private Sub GraphTVD()
'Dim oSurveySeries As PDSIGraphing.CSeries
''Dim oSurveyPoint As PDSIGraphing.CSeries
'Dim oSurveyInterpPoints As PDSIGraphing.CSeries
'Dim oCurvePoints As PDSIGraphing.CSeries
'
'Dim oPointAbove As cSurveyPoint
'Dim oPointBelow As cSurveyPoint
'Dim oPointNew As cSurveyPoint
'
''Dim oRS As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'Dim sSQL As String
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim dblLastMD As Double
'Dim dblNextMD As Double
'Dim dblCurveMD As Double
''Dim oSurveyHdr As ADODB.Recordset
'Dim sThisSurveyID As String
'Dim lSeriesColor As Long
'
'lSeriesColor = 0
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'   DoEvents
'
'   'chkFormations.Visible = True
'   'chkFormations.Enabled = True
'   tbrSurveyGraph.Buttons("btnFormations").Enabled = True
'
'   chkLockAspect.Enabled = True
'   chkLockAspect.Value = vbChecked
'   bUnzoomedLockState = True
'
''   Set oSurveyHdr = New ADODB.Recordset
''   RWEB_Open
''   Set ors = New ADODB.Recordset
''   sSQL = " SELECT *"
''   sSQL = sSQL & " FROM Dir_Survey_Station "
'''   If sGraphSurveyID = "" Then
'''      sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar("") 'sSurveyID)
'''   Else
''      sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
'''   End If
''   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
''   sSQL = sSQL & " ORDER BY Dir_Survey_ID,Survey_Depth"
''   ors.Open sSQL, cnRweb
''   Set ors.ActiveConnection = Nothing
''   ors.MoveFirst
'
''   sSQL = "SELECT * FROM Dir_Survey_Hdr "
''   'sSQL = sSQL & " WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
''   sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
''   oSurveyHdr.Open sSQL, cnRweb
''   Set oSurveyHdr.ActiveConnection = Nothing
''   RWEB_Close
'   oRS.MoveFirst
'   oSurveyHdr.MoveFirst
'   oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'
'   If oSurveyHdr.State = adStateOpen Then
'      If Not IsNull(oSurveyHdr.Fields("Vert_Sect_Plane").Value) Then
'         dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value)
'      End If
'   End If
'   lGraphType = 1
'
'   PDSIGraph1.InitGraph
'
'   PDSIGraph1.EnableTracking = True
'
'   LoadGraphTitle
'
'   PDSIGraph1.GraphLegend.Visible = True
'   PDSIGraph1.GraphLegend.HAlign = hAlignRight
'   PDSIGraph1.GraphLegend.VAlign = vAlignTop
'
'   PDSIGraph1.ChartLabel.Caption = "True Vertical Depth vs Vertical Section"
'   PDSIGraph1.ChartLabel.Font.Size = 10
'   PDSIGraph1.ChartLabel.Font.Bold = True
'
'   'Line
'   'If chkCurve.Value = vbChecked Then
'      'Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
'      Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'      oSurveySeries.SeriesShapeSize = 1.5 '1 '2
'      oSurveySeries.SeriesShape = stTube 'stLine 'Circle
'      lSeriesColor = vbRed
'      oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
'
'      oSurveySeries.ShowLine = True
'      oSurveySeries.LineColor = lSeriesColor
'      oSurveySeries.LineStyle = vbSolid
'      oSurveySeries.LineSize = 1
'
'      If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'         'oSurveySeries.ShowInLegend = False
'         oSurveySeries.ShowMarkers = True
'      Else
'         oSurveySeries.ShowMarkers = False
'      End If
'   'End If
'
'   'Survey Points
''   'No longer needed
''   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''      oSurveyPoint.SeriesShapeSize = 1.5 '2
''      oSurveyPoint.SeriesShape = stTube 'Circle
''      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
''   End If
'
'   'Interpolated Points (Curve Fitting)
''   Set oCurvePoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
''   oCurvePoints.SeriesShapeSize = 1 '.5 '2 '1.5 '2
''   oCurvePoints.SeriesShape = stLine
''   oCurvePoints.SeriesShapeColor = vbMagenta '&H8000&        'vbGreen
'
'   'nSeries = 0
'   'Set oRS = New ADODB.Recordset
'   'oRS.Open adoDataCon.Recordset.Clone
'   oRS.MoveFirst
'
'   Set oPointAbove = New cSurveyPoint
'
'   sThisSurveyID = ""
'
'   With oPointAbove
'      .MeasuredDepth = oRS.Fields("Survey_Depth").Value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").Value)
'      .Inclination = oRS.Fields("Inclination").Value 'oCU.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").Value)
'      .Azimuth = oCU.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'      If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'         .BuildRate = oRS.Fields("Build_Rate").Value 'oCU.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").Value)
'      End If
'      If Not IsNull(oRS.Fields("DLS").Value) Then
'         .DogLegSeverity = oRS.Fields("DLS").Value 'oCU.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").Value)
'      End If
'      If Not IsNull(oRS.Fields("UTM_X").Value) Then
'         .Easting = oRS.Fields("UTM_X").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_X").Value) Then
'         .EastWest = oRS.Fields("Local_X").Value 'oCU.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").Value)
'      End If
'      If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'         .Northing = oRS.Fields("UTM_Y").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_Y").Value) Then
'         .NorthSouth = oRS.Fields("Local_Y").Value 'oCU.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").Value)
'      End If
'      If Not IsNull(oRS.Fields("TVDRT").Value) Then
'         .TrueVerticalDepth = oRS.Fields("TVDRT").Value 'oCU.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").Value)
'      End If
'      If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'         .TurnRate = oRS.Fields("Walk_Rate").Value 'oCU.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").Value)
'      End If
'      If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'         .VerticalSection = oRS.Fields("Vert_Section").Value 'oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
'      End If
'   End With
'
'   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
'
'   'PDSISCALC.globals.DogLegDistance = 30 '100
'   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
'   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
'   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value) ' 88.6 '72.06
'   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.Fields("CL_for_DogLeg").Value)
'
'   PDSISCALC.globals.DogLegUnit = 0       'm
'   If oCU.Label <> "m" Then
'      PDSISCALC.globals.DogLegUnit = 1    'ft
'      PDSISCALC.globals.DogLegDistance = 100
'   Else
'      PDSISCALC.globals.DogLegDistance = 30
'   End If
'
'   dblLastMD = oRS.Fields("Survey_Depth").Value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").Value)
'   Do While Not oRS.EOF
'      dblNextMD = oRS.Fields("Survey_Depth").Value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").Value)
'
'      If chkCurve.Value = vbChecked Then
'
'         Set oPointBelow = New cSurveyPoint
'         With oPointBelow
'            .MeasuredDepth = oRS.Fields("Survey_Depth").Value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").Value)
'            .Inclination = oRS.Fields("Inclination").Value 'oCU.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").Value)
'            .Azimuth = oRS.Fields("Azimuth").Value 'oCU.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").Value)
'            If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'               .BuildRate = oRS.Fields("Build_Rate").Value 'oCU.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").Value)
'            End If
'            If Not IsNull(oRS.Fields("DLS").Value) Then
'               .DogLegSeverity = oRS.Fields("DLS").Value 'oCU.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").Value)
'            End If
'            If Not IsNull(oRS.Fields("UTM_X").Value) Then
'               .Easting = oRS.Fields("UTM_X").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_X").Value) Then
'               .EastWest = oRS.Fields("Local_X").Value 'oCU.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").Value)
'            End If
'            If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'               .Northing = oRS.Fields("UTM_Y").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_Y").Value) Then
'               .NorthSouth = oRS.Fields("Local_Y").Value 'oCU.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").Value)
'            End If
'            If Not IsNull(oRS.Fields("TVDRT").Value) Then
'               .TrueVerticalDepth = oRS.Fields("TVDRT").Value 'oCU.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").Value)
'            End If
'            If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'               .TurnRate = oRS.Fields("Walk_Rate").Value 'oCU.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").Value)
'            End If
'            If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'               .VerticalSection = oRS.Fields("Vert_Section").Value 'oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
'            End If
'         End With
'
'         If dblNextMD - dblLastMD > 30 Then
'            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
'               Set oPointNew = New cSurveyPoint
'               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
'                  sX = oPointNew.VerticalSection
'                  sY = oPointNew.TrueVerticalDepth
'                  'oCurvePoints.SeriesPoints.Add sX, sY
'                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
'               End If
'            Next
'         End If
'      End If   'If chkCurve.Value = vbChecked Then
'
'      If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'         oSurveyHdr.MoveFirst
'         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'         If sThisSurveyID <> "" Then
'
'            Select Case lSeriesColor
'               Case vbRed: lSeriesColor = vbBlue
'               Case vbBlue: lSeriesColor = vbMagenta
'               Case vbMagenta: lSeriesColor = vbGreen
'               Case vbGreen: lSeriesColor = vbCyan
'               Case vbCyan: lSeriesColor = vbBlack
'               Case vbBlack: lSeriesColor = vbRed
'            End Select
'
'            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'            With oSurveySeries
'               .ShowLine = True
'               .LineSize = 1  '1.5 '2
'               .LineStyle = vbSolid
'               .LineColor = lSeriesColor
'
'               .SeriesShapeSize = 1.5 '2
'               .SeriesShape = stTube 'Circle
'               .SeriesShapeColor = lSeriesColor
'
'               If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'                  'oSurveySeries.ShowInLegend = False
'                  .ShowMarkers = True
'               Else
'                  .ShowMarkers = False
'               End If
'            End With
'
'            'If chkShowPoints.Value = vbChecked Then
''            'No longer required
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''
''               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''               oSurveyPoint.SeriesShapeSize = 1.5 '2
''               oSurveyPoint.SeriesShape = stTube 'Circle
''               'oSurveyPoint.SeriesShapeColor = vbRed
''               oSurveyPoint.SeriesShapeColor = lSeriesColor
''            End If
'
'         End If
'         sThisSurveyID = oRS.Fields("Dir_Survey_ID").Value
'
'      End If
'
'      If Not IsNull(oRS.Fields("Vert_Section").Value) And (Not IsNull(oRS.Fields("TVDRT").Value)) Then
'         sX = oRS.Fields("Vert_Section").Value 'oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
'         sY = oRS.Fields("TVDRT").Value 'oCU.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").Value)
'         If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'            If oSurveyInterpPoints Is Nothing Then
'               'Interpolated Points
'               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value & " (Interpolations)", "")
'               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
'               oSurveyInterpPoints.SeriesShape = stCircle
'               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
'            End If
'            oSurveyInterpPoints.SeriesPoints.Add sX, sY
'         Else
'            'If chkCurve.Value = vbChecked Then
'
'               oSurveySeries.SeriesPoints.Add sX, sY     'Line
'            'End If
'            'If chkShowPoints.Value = vbChecked Then
'
''            'No longer needed
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveyPoint.SeriesPoints.Add sX, sY
''            End If
'         End If
'      End If
'
'
'      dblLastMD = dblNextMD
'      Set oPointAbove = oPointBelow
'
'      oRS.MoveNext
'   Loop
'
'   StatusBar1.Panels("pnlXCorLabel").Text = "Vertical Section (" & oCU.Label("Dir_Survey_Station", "Vert_Section") & ")"
'   StatusBar1.Panels("pnlYCorLabel").Text = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   StatusBar1.Panels("pnlXCorData").Text = ""
'   StatusBar1.Panels("pnlYCorData").Text = ""
'
'
'   Call ScaleSurveyGraph
'   'GetAxisMinMax
'
'   PDSIGraph1.YAxis.Reverse = True
'   PDSIGraph1.YAxis.ShowScale = True
'   PDSIGraph1.XAxis.ShowGridlines = True
'   PDSIGraph1.YAxis.ShowGridlines = True
'   PDSIGraph1.XAxisLabel.Caption = "Vertical Section (" & oCU.Label("Dir_Survey_Station", "Vert_Section") & ")"
'   PDSIGraph1.YAxisLabel.Caption = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   PDSIGraph1.Visible = True
'
'   'PDSIGraph1.Refresh
'   ScaleSurveyGraphUnitWithAspect
'
'
'   ScaleSurveyGraphUnit
'
''   chkFormations_Click
'   If tbrSurveyGraph.Buttons("btnFormations").Value = tbrPressed Then
'      GetFormationData
'   End If
'   PDSIGraph1.Refresh
'
'exit_sub:
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GraphTVD()"
'   Resume exit_sub
'Resume
'End Sub


'Private Sub GraphXY()
'Dim oSurveySeries As PDSIGraphing.CSeries
''Dim oSurveyPoint As PDSIGraphing.CSeries
'Dim oSurveyInterpPoints As PDSIGraphing.CSeries
'
'Dim oPointAbove As cSurveyPoint
'Dim oPointBelow As cSurveyPoint
'Dim oPointNew As cSurveyPoint
'
''Dim oRS As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'Dim sSQL As String
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim dblLastMD As Double
'Dim dblNextMD As Double
'Dim dblCurveMD As Double
''Dim oSurveyHdr As ADODB.Recordset
'Dim sThisSurveyID As String
'Dim lSeriesColor As Long
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'
'   lSeriesColor = 0
'
''   chkFormations.Visible = False
''   chkFormations.Enabled = False
'   tbrSurveyGraph.Buttons("btnFormations").Enabled = False
'   chkLockAspect.Enabled = True
'   chkLockAspect.Value = vbChecked
'   bUnzoomedLockState = True
'
''   Set oSurveyHdr = New ADODB.Recordset
''   RWEB_Open
''
''   Set oRS = New ADODB.Recordset
''   sSQL = " SELECT *"
''   sSQL = sSQL & " FROM Dir_Survey_Station "
'''   If sGraphSurveyID = "" Then
'''      'sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar("") 'sSurveyID)
'''   Else
''      sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
'''   End If
''   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
''   sSQL = sSQL & " ORDER BY Dir_Survey_ID,Survey_Depth"
''   oRS.Open sSQL, cnRweb
''   Set oRS.ActiveConnection = Nothing
''   oRS.MoveFirst
''
''   'oSurveyHdr.Open "SELECT * FROM Dir_Survey_Hdr WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value), cnRweb
''   sSQL = "SELECT * FROM Dir_Survey_Hdr "
''   'sSQL = sSQL & " WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
''   sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
''   oSurveyHdr.Open sSQL, cnRweb
''   Set oSurveyHdr.ActiveConnection = Nothing
''   RWEB_Close
'
'   oRS.MoveFirst
'   oSurveyHdr.MoveFirst
'   oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'
'   PDSIGraph1.InitGraph
'   Do While PDSIGraph1.Lines.Count > 0
'      PDSIGraph1.Lines.Remove 1
'   Loop
'
'   PDSIGraph1.EnableTracking = True
'   'PDSIGraph1.EnableTrackScanning = True
'
'   PDSIGraph1.GraphLegend.Visible = True
'   PDSIGraph1.GraphLegend.HAlign = hAlignRight
'   PDSIGraph1.GraphLegend.VAlign = vAlignTop
'
'   lGraphType = 2
'
'   LoadGraphTitle
'
'   PDSIGraph1.ChartLabel.Caption = "XY Displacement"
'   PDSIGraph1.ChartLabel.Font.Size = 10
'   PDSIGraph1.ChartLabel.Font.Bold = True
'
'   PDSIGraph1.ClearGraphPicture
'
'   'Line
'   Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "") '("Difinitive Survey", "")
'   lSeriesColor = vbRed  'vbBlue
'   With oSurveySeries
'      .LineSize = 1
'      .LineStyle = vbSolid
'      .LineColor = lSeriesColor
'      .ShowLine = True
'
'      .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'      .SeriesShapeSize = 1.5 '2
'      .SeriesShape = stTube 'stCircle
'      .SeriesShapeColor = lSeriesColor 'vbRed
'   End With
'
'   'Survey Points
'   'If chkShowPoints.Value = vbChecked Then
''   'No longer required
''   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''      oSurveyPoint.SeriesShapeSize = 1.5 '2
''      oSurveyPoint.SeriesShape = stTube 'stCircle
''      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
''   End If
'
'   'Interpolated Points (Curve Fitting)
''   Set oSurveyInterpPoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
''   oSurveyInterpPoints.SeriesShapeSize = 1.5 '2
''   oSurveyInterpPoints.SeriesShape = stCircle
''   oSurveyInterpPoints.SeriesShapeColor = &H8000&      'vbGreen
'
'
'   'nSeries = 0
'   'Set oRS = New ADODB.Recordset
'   'oRS.Open adoDataCon.Recordset.Clone
'   oRS.MoveFirst
'
'
'   sThisSurveyID = ""
'
'   Set oPointAbove = SurveyPointFromRS(oRS)
'
'   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
'
'   'PDSISCALC.globals.DogLegDistance = 30 '100
'   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
'   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
'   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value) ' 88.6 '72.06
'   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.Fields("CL_for_DogLeg").Value)
'
'   PDSISCALC.globals.DogLegUnit = 0       'm
'   If oCU.Label <> "m" Then
'      PDSISCALC.globals.DogLegUnit = 1    'ft
'      PDSISCALC.globals.DogLegDistance = 100
'   Else
'      PDSISCALC.globals.DogLegDistance = 30
'   End If
'
'   dblLastMD = oRS.Fields("Survey_Depth").Value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'
'   Do While Not oRS.EOF
'      dblNextMD = oRS.Fields("Survey_Depth").Value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'
'      If chkCurve.Value = vbChecked Then
'         Set oPointBelow = SurveyPointFromRS(oRS)
'
'         If (dblNextMD - dblLastMD) > 30 Then
'            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
'               Set oPointNew = New cSurveyPoint
'               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
'                  sX = oPointNew.EastWest
'                  sY = oPointNew.NorthSouth
'                  'oCurvePoints.SeriesPoints.Add sX, sY
'                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
'               Else
'                  'MsgBox ""
'               End If
'            Next
'         End If
'      End If   'If chkCurve.Value = vbChecked Then
'
'      If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'         oSurveyHdr.MoveFirst
'         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'         If sThisSurveyID <> "" Then
'
'            Select Case lSeriesColor
'               Case vbRed: lSeriesColor = vbBlue
'               Case vbBlue: lSeriesColor = vbMagenta
'               Case vbMagenta: lSeriesColor = vbGreen
'               Case vbGreen: lSeriesColor = vbCyan
'               Case vbCyan: lSeriesColor = vbBlack
'               Case vbBlack: lSeriesColor = vbRed
'            End Select
'
'            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'            With oSurveySeries
'               .LineSize = 1
'               .LineStyle = vbSolid
'               .LineColor = lSeriesColor
'               .ShowLine = True
'
'               .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'               .SeriesShapeSize = 1.5 '2
'               .SeriesShape = stTube 'stCircle
'               .SeriesShapeColor = lSeriesColor 'vbRed
'            End With
'
''            oSurveySeries.SeriesShapeSize = 1 '1.5 '2
''            oSurveySeries.SeriesShape = stLine 'Circle
''            oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveySeries.ShowInLegend = False
''            End If
''
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''               oSurveyPoint.SeriesShapeSize = 1.5 '2
''               oSurveyPoint.SeriesShape = stTube 'Circle
''               'oSurveyPoint.SeriesShapeColor = vbRed
''               oSurveyPoint.SeriesShapeColor = lSeriesColor
''            End If
'         End If
'         sThisSurveyID = oRS.Fields("Dir_Survey_ID").Value
'
'      End If   'If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'
'
'      If Not IsNull(oRS.Fields("Local_X").Value) And (Not IsNull(oRS.Fields("Local_Y").Value)) Then
'         sX = oRS.Fields("Local_X").Value 'oCU.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
'         sY = oRS.Fields("Local_Y").Value 'oCU.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
'
'         If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'            If oSurveyInterpPoints Is Nothing Then
'               'Interpolated Points
'               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value & " (Interpolations)", "")
'               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
'               oSurveyInterpPoints.SeriesShape = stCircle
'               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
'            End If
'            oSurveyInterpPoints.SeriesPoints.Add sX, sY
'         Else
'            oSurveySeries.SeriesPoints.Add sX, sY     'Line
'            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveyPoint.SeriesPoints.Add sX, sY
''            End If
'         End If
'      End If
'
'      dblLastMD = dblNextMD
'      Set oPointAbove = oPointBelow
'
'      oRS.MoveNext
'   Loop
'
'   StatusBar1.Panels("pnlXCorLabel").Text = "+E/W- (" & oCU.Label("Dir_Survey_Station", "Local_X") & ")"
'   StatusBar1.Panels("pnlYCorLabel").Text = "+N/S- (" & oCU.Label("Dir_Survey_Station", "Local_Y") & ")"
'   StatusBar1.Panels("pnlXCorData").Text = ""
'   StatusBar1.Panels("pnlYCorData").Text = ""
'
'   GetAxisMinMax
''   Call ScaleSurveyGraph
'
'   PDSIGraph1.YAxis.Reverse = False
'   PDSIGraph1.YAxis.ShowScale = True
'   PDSIGraph1.XAxis.ShowGridlines = True
'   PDSIGraph1.YAxis.ShowGridlines = True
'   PDSIGraph1.XAxisLabel.Caption = "+E/W- Displacement (" & oCU.Label("Dir_Survey_Station", "Local_X") & ")"
'   PDSIGraph1.YAxisLabel.Caption = "+N/S- Displacement (" & oCU.Label("Dir_Survey_Station", "Local_Y") & ")"
'   PDSIGraph1.Visible = True
'
'   'PDSIGraph1.XAxis.MinorUnit = 1
'   PDSIGraph1.XAxis.ShowMinorGridlines = False 'True
'   PDSIGraph1.XAxis.MinorAxisTickMark = tmInside
'   'PDSIGraph1.Refresh
'
'   ScaleSurveyGraphUnitWithAspect
'
'   ScaleSurveyGraphUnit
'
'   PDSIGraph1.Refresh
'
'exit_sub:
'  ' Set oRS = Nothing
'   Set oSurveySeries = Nothing
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GraphXY()"
'   Resume exit_sub
'Resume
'End Sub


'Private Sub GraphEastingNorthing()
'Dim oSurveySeries As PDSIGraphing.CSeries
''Dim oSurveyPoint As PDSIGraphing.CSeries
'Dim oSurveyInterpPoints As PDSIGraphing.CSeries
'
'Dim oPointAbove As cSurveyPoint
'Dim oPointBelow As cSurveyPoint
'Dim oPointNew As cSurveyPoint
'
''Dim oRS As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'Dim sSQL As String
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim dblLastMD As Double
'Dim dblNextMD As Double
'Dim dblCurveMD As Double
''Dim oSurveyHdr As ADODB.Recordset
'Dim sThisSurveyID As String
'Dim lSeriesColor As Long
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'
'   lSeriesColor = 0
'
''   chkFormations.Visible = False
''   chkFormations.Enabled = False
'   tbrSurveyGraph.Buttons("btnFormations").Enabled = False
'   chkLockAspect.Enabled = True
'   chkLockAspect.Value = vbChecked
'   bUnzoomedLockState = True
'
''   Set oSurveyHdr = New ADODB.Recordset
''   RWEB_Open
''
''   Set ors = New ADODB.Recordset
''   sSQL = " SELECT *"
''   sSQL = sSQL & " FROM Dir_Survey_Station "
'''   If sGraphSurveyID = "" Then
'''      'sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar("") 'sSurveyID)
'''   Else
''      sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
'''   End If
''   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
''   sSQL = sSQL & " ORDER BY Dir_Survey_ID,Survey_Depth"
''   ors.Open sSQL, cnRweb
''   Set ors.ActiveConnection = Nothing
''   ors.MoveFirst
'
''   'oSurveyHdr.Open "SELECT * FROM Dir_Survey_Hdr WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value), cnRweb
''   sSQL = "SELECT * FROM Dir_Survey_Hdr "
''   'sSQL = sSQL & " WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
''   sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
''   oSurveyHdr.Open sSQL, cnRweb
''   Set oSurveyHdr.ActiveConnection = Nothing
''   RWEB_Close
'
'   PDSIGraph1.InitGraph
'   Do While PDSIGraph1.Lines.Count > 0
'      PDSIGraph1.Lines.Remove 1
'   Loop
'   PDSIGraph1.EnableTracking = True
'
'   PDSIGraph1.GraphLegend.Visible = True
'   PDSIGraph1.GraphLegend.HAlign = hAlignRight
'   PDSIGraph1.GraphLegend.VAlign = vAlignTop
'
'   lGraphType = 3
'   LoadGraphTitle
'
'   PDSIGraph1.ChartLabel.Caption = "Easting/Northing Displacement"
'   PDSIGraph1.ChartLabel.Font.Size = 10
'   PDSIGraph1.ChartLabel.Font.Bold = True
'
'   PDSIGraph1.ClearGraphPicture
'
'   oRS.MoveFirst
'   oSurveyHdr.MoveFirst
'   oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'
'   'Line
'   Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "") '("Difinitive Survey", "")
''   oSurveySeries.SeriesShapeSize = 1 '1.5 '1.5 '2
''   oSurveySeries.SeriesShape = stLine 'Circle
'   lSeriesColor = vbRed  'vbBlue
'   With oSurveySeries
'      .LineSize = 1
'      .LineStyle = vbSolid
'      .LineColor = lSeriesColor
'      .ShowLine = True
'
'      .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'      .SeriesShapeSize = 1.5 '2
'      .SeriesShape = stTube 'stCircle
'      .SeriesShapeColor = lSeriesColor 'vbRed
'   End With
'
''   oSurveySeries.SeriesShapeColor = lSeriesColor
''      'If chkShowPoints.Value = vbChecked Then
''      If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''         oSurveySeries.ShowInLegend = False
''      End If
''
''   'Survey Points
''   'If chkShowPoints.Value = vbChecked Then
''   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''      oSurveyPoint.SeriesShapeSize = 1.5 '2
''      oSurveyPoint.SeriesShape = stTube 'stCircle
''      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
''   End If
'
'   'Interpolated Points (Curve Fitting)
''   Set oSurveyInterpPoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
''   oSurveyInterpPoints.SeriesShapeSize = 1.5 '2
''   oSurveyInterpPoints.SeriesShape = stCircle
''   oSurveyInterpPoints.SeriesShapeColor = &H8000&      'vbGreen
'
'
'   'nSeries = 0
'   'Set oRS = New ADODB.Recordset
'   'oRS.Open adoDataCon.Recordset.Clone
'   oRS.MoveFirst
'
'
'   sThisSurveyID = ""
'
'   Set oPointAbove = SurveyPointFromRS(oRS)
'
'   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
'
'   'PDSISCALC.globals.DogLegDistance = 30 '100
'   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
'   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
'   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value) ' 88.6 '72.06
'   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.Fields("CL_for_DogLeg").Value)
'
'   PDSISCALC.globals.DogLegUnit = 0       'm
'   If oCU.Label <> "m" Then
'      PDSISCALC.globals.DogLegUnit = 1    'ft
'      PDSISCALC.globals.DogLegDistance = 100
'   Else
'      PDSISCALC.globals.DogLegDistance = 30
'   End If
'
'   dblLastMD = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'
'   Do While Not oRS.EOF
'      dblNextMD = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'
'      If chkCurve.Value = vbChecked Then
'         Set oPointBelow = SurveyPointFromRS(oRS)
''         Set oPointBelow = New cSurveyPoint
''         With oPointBelow
''            .MeasuredDepth = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
''            .Inclination = oCU.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
''            .Azimuth = oCU.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
''            If Not IsNull(oRS.Fields("Build_Rate").Value) Then
''               .BuildRate = oCU.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
''            End If
''            If Not IsNull(oRS.Fields("DLS").Value) Then
''               .DogLegSeverity = oCU.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
''            End If
''            If Not IsNull(oRS.Fields("UTM_X").Value) Then
''               .Easting = oRS.Fields("UTM_X").Value
''            End If
''            If Not IsNull(oRS.Fields("Local_X").Value) Then
''               .EastWest = oCU.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
''            End If
''            If Not IsNull(oRS.Fields("UTM_Y").Value) Then
''               .Northing = oRS.Fields("UTM_Y").Value
''            End If
''            If Not IsNull(oRS.Fields("Local_Y").Value) Then
''               .NorthSouth = oCU.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
''            End If
''            If Not IsNull(oRS.Fields("TVDRT").Value) Then
''               .TrueVerticalDepth = oCU.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
''            End If
''            If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
''               .TurnRate = oCU.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
''            End If
''            If Not IsNull(oRS.Fields("Vert_Section").Value) Then
''               .VerticalSection = oCU.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
''            End If
''         End With
'
'         If (dblNextMD - dblLastMD) > 30 Then
'            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
'               Set oPointNew = New cSurveyPoint
'               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
'                  sX = oPointNew.EastWest
'                  sY = oPointNew.NorthSouth
'                  'oCurvePoints.SeriesPoints.Add sX, sY
'                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
'               Else
'                  'MsgBox ""
'               End If
'            Next
'         End If
'      End If   'If chkCurve.Value = vbChecked Then
'
'      If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'         If sThisSurveyID <> "" Then
'
'            Select Case lSeriesColor
'               Case vbRed: lSeriesColor = vbBlue
'               Case vbBlue: lSeriesColor = vbMagenta
'               Case vbMagenta: lSeriesColor = vbGreen
'               Case vbGreen: lSeriesColor = vbCyan
'               Case vbCyan: lSeriesColor = vbBlack
'               Case vbBlack: lSeriesColor = vbRed
'            End Select
'
'            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'            With oSurveySeries
'               .LineSize = 1
'               .LineStyle = vbSolid
'               .LineColor = lSeriesColor
'               .ShowLine = True
'
'               .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'               .SeriesShapeSize = 1.5 '2
'               .SeriesShape = stTube 'stCircle
'               .SeriesShapeColor = lSeriesColor 'vbRed
'            End With
'
''            oSurveySeries.SeriesShapeSize = 1 '1.5 '2
''            oSurveySeries.SeriesShape = stLine 'Circle
''            oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveySeries.ShowInLegend = False
''            End If
''
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''               oSurveyPoint.SeriesShapeSize = 1.5 '2
''               oSurveyPoint.SeriesShape = stTube 'Circle
''               'oSurveyPoint.SeriesShapeColor = vbRed
''               oSurveyPoint.SeriesShapeColor = lSeriesColor
''            End If
'         End If
'         sThisSurveyID = oRS.Fields("Dir_Survey_ID").Value
'
'      End If   'If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'
'
'      If Not IsNull(oRS.Fields("UTM_X").Value) And (Not IsNull(oRS.Fields("UTM_Y").Value)) Then
'         sX = oRS.Fields("UTM_X").Value
'         sY = oRS.Fields("UTM_Y").Value
'         sY = Abs(sY)
'
'         If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'            If oSurveyInterpPoints Is Nothing Then
'               'Interpolated Points
'               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value & " (Interpolations)", "")
'               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
'               oSurveyInterpPoints.SeriesShape = stCircle
'               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
'            End If
'            oSurveyInterpPoints.SeriesPoints.Add sX, sY
'         Else
'            oSurveySeries.SeriesPoints.Add sX, sY     'Line
'            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveyPoint.SeriesPoints.Add sX, sY
''            End If
'         End If
'      End If
'
'      dblLastMD = dblNextMD
'      Set oPointAbove = oPointBelow
'
'      oRS.MoveNext
'   Loop
'
'   StatusBar1.Panels("pnlXCorLabel").Text = "Easting (m)"
'   StatusBar1.Panels("pnlYCorLabel").Text = "Northing (m)"
'   StatusBar1.Panels("pnlXCorData").Text = ""
'   StatusBar1.Panels("pnlYCorData").Text = ""
'
'   GetAxisMinMax
''   Call ScaleSurveyGraph
'
'   PDSIGraph1.YAxis.Reverse = False
'   PDSIGraph1.YAxis.ShowScale = True
'   PDSIGraph1.XAxis.ShowGridlines = True
'   PDSIGraph1.YAxis.ShowGridlines = True
'   PDSIGraph1.XAxisLabel.Caption = "Easting Displacement (m)"
'   PDSIGraph1.YAxisLabel.Caption = "Northing Displacement (m)"
'   PDSIGraph1.Visible = True
'
'   'PDSIGraph1.XAxis.MinorUnit = 1
'   PDSIGraph1.XAxis.ShowMinorGridlines = False 'True
'   PDSIGraph1.XAxis.MinorAxisTickMark = tmInside
'   'PDSIGraph1.Refresh
'
'   ScaleSurveyGraphUnitWithAspect
'
'   ScaleSurveyGraphUnit
'
'   PDSIGraph1.Refresh
'
'exit_sub:
'  ' Set oRS = Nothing
'   Set oSurveySeries = Nothing
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GraphEastingNorthing()"
'   Resume exit_sub
'Resume
'End Sub

Private Sub Form_DblClick()
'   bScale = Not bScale
'   GetFormationData
End Sub


Private Sub Form_Initialize()

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Initialize()"
   Resume exit_sub

End Sub


Private Sub Form_Load()
Dim oButton As MSComctlLib.Button

   On Error GoTo err_handler
      
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
      
   
   bAutoScale = True
   
   Set oCU = New PDSIUOM.UOM
   oCU.connectionString = cnRweb.connectionString
   oCU.Load oCU.connectionString, Cur_DisplayUnit
   
   Me.Icon = mdiGeois.Icon
   Me.Caption = "Survey"
   
   On Error Resume Next
   tbrSurveyGraph.ImageList = imlToolbarIcons
   
   tbrSurveyGraph.Buttons("btnGraphType").Image = "imgGraphSelect"
   tbrSurveyGraph.Buttons("btnSurvey").Image = "imgSurveySelect"
   tbrSurveyGraph.Buttons("btnFormations").Image = "imgFormationsOff"
   tbrSurveyGraph.Buttons("btnPoints").Image = "imgPointsOn"
   tbrSurveyGraph.Buttons("btnZoomIn").Image = "imgZoomIn"
   tbrSurveyGraph.Buttons("btnZoomOut").Image = "imgZoomOut"

'   tbrSurveyGraph.Buttons("btnZoomIn").Visible = False
'   tbrSurveyGraph.Buttons("btnZoomIn").Enabled = False
'   tbrSurveyGraph.Buttons("btnZoomOut").Visible = False
'   tbrSurveyGraph.Buttons("btnZoomOut").Enabled = False
   
   On Error GoTo err_handler
   
   For Each oButton In tbrSurveyGraph.Buttons
      If CStr(oButton.Image) <> "" And CStr(oButton.Image) <> "0" Then
         oButton.Caption = ""
      End If
   Next

   tbrSurveyGraph.TextAlignment = tbrTextAlignBottom
   'tbrSurveyGraph.Refresh
   DoEvents
   
   
   PDSIGraph1.Top = tbrSurveyGraph.Top + tbrSurveyGraph.Height
   PDSIGraph1.Left = (Screen.TwipsPerPixelX * 2)
   
   PDSIGraph1.Height = StatusBar1.Top - PDSIGraph1.Top
   PDSIGraph1.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 4)

   DoEvents
   
   bScale = True
   
GraphRecordSet
   
   Call DrawGraph(1) 'GraphTVD
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
   Resume exit_sub
Resume

End Sub

Private Sub Form_Resize()
Dim sngWidth As Double
Dim sngHeight As Double

   DoEvents
   
   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If
   
   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then
         Me.Height = FORM_MIN_HEIGHT
      End If
   End If
   
   sngHeight = (Me.ScaleHeight - StatusBar1.Height) - PDSIGraph1.Top
   sngWidth = Me.ScaleWidth - (Screen.TwipsPerPixelX * 4)
   
   'If cmdTVD.Visible Then
   '   PDSIGraph1.Height = cmdTVD.Top - PDSIGraph1.Top - (Screen.TwipsPerPixelY * 6)
   'Else
      
'      PDSIGraph1.Height = StatusBar1.Top - PDSIGraph1.Top
   'End If
   
'   PDSIGraph1.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 4)
   
   PDSIGraph1.Move PDSIGraph1.Left, PDSIGraph1.Top, sngWidth, sngHeight
   
   If chkLockAspect.value = vbChecked Then
      If bUnzoomed Then
         If lGraphType = 1 Then
            Call ScaleSurveyGraph
         Else
            GetAxisMinMax
         End If
      Else
         PDSIGraph1.XAxis.min = l_SngMinX
         PDSIGraph1.XAxis.Max = l_SngMaxX
         PDSIGraph1.YAxis.min = l_SngMinY
         PDSIGraph1.YAxis.Max = l_SngMaxY
      End If
      
      ScaleSurveyGraphUnitWithAspect
      ScaleSurveyGraphUnit
      PDSIGraph1.Refresh
   End If
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
   ReleaseObject oCU
   ReleaseObject ors

    Unhook

End Sub


Private Sub GetAxisMinMax()
Dim sMinX As Double, sMaxX As Double
Dim sMinY As Double, sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim oInterpPoint As PDSIGraphing.CSeriesPoint
Dim sX As Double
Dim sY As Double

   If Not bAutoScale Then
      Exit Sub
   End If
   
   sMinX = 99999999
   sMinY = 99999999

   sMaxX = -99999999
   sMaxY = -99999999
   
   For Each oSeries In PDSIGraph1.Series
      For Each oPoint In oSeries.SeriesPoints
         sX = oPoint.X
         sY = oPoint.Y
      
         If sX < sMinX Then 'And (sX <> 0) Then
            sMinX = sX
         End If
         If sX > sMaxX Then
            sMaxX = sX
         End If
         If sY < sMinY Then 'And (sY <> 0) Then
            sMinY = sY
         End If
         If sY > sMaxY Then
            sMaxY = sY
         End If
      Next
   Next
   
   If sMinX = 99999999 Then
      sMinX = 0
   End If
   If sMinY = 99999999 Then
      sMinY = 0
   End If
   
   If sMaxX = -99999999 Then
      sMaxX = 0
   End If
   If sMaxY = -99999999 Then
      sMaxY = 0
   End If
   
'   If sMinX < 0 Then
'      sMinX = Abs(sMinX) \ 100 + 1
'      'sMinX = Int(sMinX / 1.005)
'      sMinX = sMinX * 100
'      sMinX = sMinX * -1
'   Else
'      sMinX = sMinX \ 100
'      'sMinX = Int(sMinX / 1.005)
'      sMinX = sMinX * 100
'   End If
'   'If sMaxX < sMinX Then sMaxX = sMinX
'   sMaxX = (sMaxX \ 100) + 1
'   'sMaxX = Int(sMaxX * 1.005)
'   sMaxX = sMaxX * 100
'
'   If sMinY < 0 Then
'      If Abs(sMaxX) > 100000 Then
'         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
'         sMinY = Int(sMinY * 1.0005)
'         sMinY = sMinY * 50 '100
'         sMinY = sMinY * -1
'      Else
'         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
'         sMinY = Int(sMinY * 1.005)
'         sMinY = sMinY * 50 '100
'         sMinY = sMinY * -1
'      End If
'   Else
'      sMinY = sMinY \ 50 '100
'      sMinY = Int(sMinY / 1.005)
'      sMinY = sMinY * 50 '100
'   End If
'
'   'If sMaxX < sMinX Then sMaxX = sMinX
'   If sMaxY < 0 Then
'      If Abs(sMaxX) > 100000 Then
'         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
'         sMaxY = Int(sMaxY / 1.0005)
'         sMaxY = sMaxY * 50 '100
'         sMaxY = sMaxY * -1
'      Else
'         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
'         sMaxY = Int(sMaxY / 1.005)
'         sMaxY = sMaxY * 50 '100
'         sMaxY = sMaxY * -1
'      End If
'   Else
'      sMaxY = (sMaxY \ 50) + 1 '100) + 1
'      sMaxY = Int(sMaxY * 1.005)
'      sMaxY = sMaxY * 50 '100
'   End If

   With PDSIGraph1.XAxis
      .min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .min Then
         .Max = .min + 10
      End If
   End With

   With PDSIGraph1.YAxis
      .min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .min Then
         .Max = .min + 10
      End If
   End With

   l_SngMinX = PDSIGraph1.XAxis.min
   l_SngMaxX = PDSIGraph1.XAxis.Max
   l_SngMinY = PDSIGraph1.YAxis.min
   l_SngMaxY = PDSIGraph1.YAxis.Max

'   ScaleSurveyGraphUnit
End Sub


Private Sub ScaleSurveyGraph()
Dim sMinX As Double, sMaxX As Double
Dim sMinY As Double, sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim oInterpPoint As PDSIGraphing.CSeriesPoint
Dim sX As Double
Dim sY As Double

   If Not bAutoScale Then
      Exit Sub
   End If
   
   sMinX = 99999999
   sMinY = 99999999

   sMaxX = -99999999
   sMaxY = -99999999
   
   For Each oSeries In PDSIGraph1.Series
      For Each oPoint In oSeries.SeriesPoints
         sX = oPoint.X
         sY = oPoint.Y
      
         If sX < sMinX Then 'And (sX <> 0) Then
            sMinX = sX
         End If
         If sX > sMaxX Then
            sMaxX = sX
         End If
         If sY < sMinY Then 'And (sY <> 0) Then
            sMinY = sY
         End If
         If sY > sMaxY Then
            sMaxY = sY
         End If
      Next
   Next
   
   If sMinX = 99999999 Then
      sMinX = 0
   End If
   If sMinY = 99999999 Then
      sMinY = 0
   End If
   
   If sMaxX = -99999999 Then
      sMaxX = 0
   End If
   If sMaxY = -99999999 Then
      sMaxY = 0
   End If
   
   If sMinX < 0 Then
      sMinX = Abs(sMinX) \ 100 + 1
      'sMinX = Int(sMinX / 1.005)
      sMinX = sMinX * 100
      sMinX = sMinX * -1
   Else
      sMinX = sMinX \ 100
      'sMinX = Int(sMinX / 1.005)
      sMinX = sMinX * 100
   End If
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxX = (sMaxX \ 100) + 1
   'sMaxX = Int(sMaxX * 1.005)
   sMaxX = sMaxX * 100
   
   If sMinY < 0 Then
      If Abs(sMaxX) > 100000 Then
         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
         sMinY = Int(sMinY * 1.0005)
         sMinY = sMinY * 50 '100
         sMinY = sMinY * -1
      Else
         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
         sMinY = Int(sMinY * 1.005)
         sMinY = sMinY * 50 '100
         sMinY = sMinY * -1
      End If
   Else
      sMinY = sMinY \ 50 '100
      sMinY = Int(sMinY / 1.005)
      sMinY = sMinY * 50 '100
   End If
   
   'If sMaxX < sMinX Then sMaxX = sMinX
   If sMaxY < 0 Then
      If Abs(sMaxX) > 100000 Then
         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
         sMaxY = Int(sMaxY / 1.0005)
         sMaxY = sMaxY * 50 '100
         sMaxY = sMaxY * -1
      Else
         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
         sMaxY = Int(sMaxY / 1.005)
         sMaxY = sMaxY * 50 '100
         sMaxY = sMaxY * -1
      End If
   Else
      sMaxY = (sMaxY \ 50) + 1 '100) + 1
      sMaxY = Int(sMaxY * 1.005)
      sMaxY = sMaxY * 50 '100
   End If

   With PDSIGraph1.XAxis
      .min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .min Then
         .Max = .min + 10
      End If
   End With
   
   
   
   With PDSIGraph1.YAxis
      .min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .min Then
         .Max = .min + 10
      End If
   End With
   
   l_SngMinX = PDSIGraph1.XAxis.min
   l_SngMaxX = PDSIGraph1.XAxis.Max
   l_SngMinY = PDSIGraph1.YAxis.min
   l_SngMaxY = PDSIGraph1.YAxis.Max
   
   ScaleSurveyGraphUnit
End Sub


Private Sub ScaleSurveyGraphUnit()
Dim iUnit As Integer
Dim sDiff As Double
   
   If Not bAutoScale Then
      Exit Sub
   End If
   
   With PDSIGraph1.XAxis
      sDiff = .Max - .min
      If (sDiff \ 1) < 8 Then
         iUnit = (sDiff \ 1)
         .unit = 1
      ElseIf (sDiff \ 2) < 8 Then
         iUnit = (sDiff \ 2)
         .unit = 2
      ElseIf (sDiff \ 5) < 8 Then
         iUnit = (sDiff \ 5)
         .unit = 5
      ElseIf (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .unit = 500
      ElseIf (sDiff \ 1000) < 10 Then
         iUnit = (sDiff \ 1000)
         .unit = 1000
      ElseIf (sDiff \ 2000) < 10 Then
         iUnit = (sDiff \ 2000)
         .unit = 2000
      ElseIf (sDiff \ 5000) < 10 Then
         iUnit = (sDiff \ 5000)
         .unit = 5000
      ElseIf (sDiff \ 10000) < 10 Then
         iUnit = (sDiff \ 10000)
         .unit = 10000
      ElseIf (sDiff \ 20000) < 10 Then
         iUnit = (sDiff \ 20000)
         .unit = 20000
      ElseIf (sDiff \ 50000) < 10 Then
         iUnit = (sDiff \ 50000)
         .unit = 50000
      ElseIf (sDiff \ 100000) < 10 Then
         iUnit = (sDiff \ 100000)
         .unit = 100000
      ElseIf (sDiff \ 200000) < 10 Then
         iUnit = (sDiff \ 200000)
         .unit = 200000
      ElseIf (sDiff \ 500000) < 10 Then
         iUnit = (sDiff \ 500000)
         .unit = 500000
      ElseIf (sDiff \ 1000000) < 10 Then
         iUnit = (sDiff \ 1000000)
         .unit = 1000000
      ElseIf (sDiff \ 2000000) < 10 Then
         iUnit = (sDiff \ 2000000)
         .unit = 2000000
      ElseIf (sDiff \ 5000000) < 10 Then
         iUnit = (sDiff \ 5000000)
         .unit = 5000000
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .unit = (.Max - .min) \ iUnit   '200
         'if
         '.Unit = 1
'         .ShowGridlines = False
'         .MinorUnit = .Unit / 5
      End If
      
      
   End With

   With PDSIGraph1.YAxis
      sDiff = .Max - .min
      If (sDiff \ 1) < 8 Then
         iUnit = (sDiff \ 1)
         .unit = 1
      ElseIf (sDiff \ 2) < 8 Then
         iUnit = (sDiff \ 2)
         .unit = 2
      ElseIf (sDiff \ 5) < 8 Then
         iUnit = (sDiff \ 5)
         .unit = 5
      ElseIf (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .unit = 500
      ElseIf (sDiff \ 1000) < 10 Then
         iUnit = (sDiff \ 1000)
         .unit = 1000
      ElseIf (sDiff \ 2000) < 10 Then
         iUnit = (sDiff \ 2000)
         .unit = 2000
      ElseIf (sDiff \ 5000) < 10 Then
         iUnit = (sDiff \ 5000)
         .unit = 5000
      ElseIf (sDiff \ 10000) < 10 Then
         iUnit = (sDiff \ 10000)
         .unit = 10000
      ElseIf (sDiff \ 20000) < 10 Then
         iUnit = (sDiff \ 20000)
         .unit = 20000
      ElseIf (sDiff \ 50000) < 10 Then
         iUnit = (sDiff \ 50000)
         .unit = 50000
      ElseIf (sDiff \ 100000) < 10 Then
         iUnit = (sDiff \ 100000)
         .unit = 100000
      ElseIf (sDiff \ 200000) < 10 Then
         iUnit = (sDiff \ 200000)
         .unit = 200000
      ElseIf (sDiff \ 500000) < 10 Then
         iUnit = (sDiff \ 500000)
         .unit = 500000
      ElseIf (sDiff \ 1000000) < 10 Then
         iUnit = (sDiff \ 1000000)
         .unit = 1000000
      ElseIf (sDiff \ 2000000) < 10 Then
         iUnit = (sDiff \ 2000000)
         .unit = 2000000
      ElseIf (sDiff \ 5000000) < 10 Then
         iUnit = (sDiff \ 5000000)
         .unit = 5000000
      End If

'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 10
'      If iUnit >= 100 Then
'         iUnit = (.Max - .min) \ 200
'      'ElseIf iUnit >= 100 Then
'      '   iUnit = (.Max - .min) \ 200
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      'ElseIf iUnit >= 20 Then
'      '   iUnit = (.Max - .min) \ 20
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .unit = (.Max - .min) \ iUnit   '200
         '.Unit = 1
      End If
      
'      .MinorUnit = .Unit / 5
   End With

End Sub

Private Sub ScaleSurveyGraphUnitWithAspect()
Dim sngYRatio As Double
Dim sngXRatio As Double

Dim dblMinX As Double, dblMaxX As Double
Dim dblMinY As Double, dblMaxY As Double
Dim asp_src As Double
Dim asp_Values As Double
Dim wid As Double
Dim hgt As Double

   If Not bAutoScale Then
      Exit Sub
   End If

   dblMinX = PDSIGraph1.XAxis.min
   dblMaxX = PDSIGraph1.XAxis.Max
   dblMinY = PDSIGraph1.YAxis.min
   dblMaxY = PDSIGraph1.YAxis.Max
   
   sngYRatio = (PDSIGraph1.GraphBottom - PDSIGraph1.GraphTop) / (PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min)
   sngXRatio = (PDSIGraph1.GraphRight - PDSIGraph1.GraphLeft) / (PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min)
   
   asp_src = (PDSIGraph1.GraphRight - PDSIGraph1.GraphLeft) / (PDSIGraph1.GraphBottom - PDSIGraph1.GraphTop)   'Width/Height
   asp_Values = (PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) / (PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min)
   
   
   If asp_Values < asp_src Then
      wid = (PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min) * asp_src   'asp_src * Heigt
      'PDSIGraph1.XAxis.min = PDSIGraph1.XAxis.min
      'PDSIGraph1.XAxis.Max = PDSIGraph1.XAxis.Max
      PDSIGraph1.XAxis.Max = PDSIGraph1.XAxis.min + wid
      
   Else
      hgt = (PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) / asp_src     'Width / asp_src
      'PDSIGraph1.YAxis.min = PDSIGraph1.YAxis.min
      PDSIGraph1.YAxis.Max = PDSIGraph1.YAxis.min + hgt 'PDSIGraph1.YAxis.Max
   End If
   
Exit Sub
   
   'PDSIGraph1.XAxis.Max = 100
   If sngXRatio > sngYRatio Then
      'PDSIGraph1.XAxis.Max = PDSIGraph1.XAxis.Max  * sngXRatio / sngYRatio
      'PDSIGraph1.XAxis.Max = PDSIGraph1.XAxis.Max + (PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) * sngXRatio / sngYRatio
      PDSIGraph1.XAxis.Max = dblMaxX + (dblMaxX - dblMinX) * sngXRatio / sngYRatio
      'PDSIGraph1.XAxis.min = PDSIGraph1.XAxis.min * sngXRatio / sngYRatio
      'PDSIGraph1.XAxis.min = PDSIGraph1.XAxis.min - (PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) * sngXRatio / sngYRatio
      PDSIGraph1.XAxis.min = dblMinX - (dblMaxX - dblMinX) * sngXRatio / sngYRatio
   Else
      'PDSIGraph1.YAxis.Max = PDSIGraph1.YAxis.Max + (PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min) * sngYRatio / sngXRatio
      'PDSIGraph1.YAxis.Max = PDSIGraph1.YAxis.Max * sngYRatio / sngXRatio
      PDSIGraph1.YAxis.Max = dblMaxY + (dblMaxY - dblMinY) * sngYRatio / sngXRatio
      'PDSIGraph1.YAxis.min = PDSIGraph1.YAxis.min - (PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min) * sngYRatio / sngXRatio
      'PDSIGraph1.YAxis.min = PDSIGraph1.YAxis.min * sngYRatio / sngXRatio
      PDSIGraph1.YAxis.min = dblMinY - (dblMaxY - dblMinY) * sngYRatio / sngXRatio
   End If

End Sub

Private Sub PDSIGraph1_Tracking(ByVal xCor As Double, ByVal yCor As Double)
   StatusBar1.Panels("pnlXCorData").Text = Format$(xCor, "0.00")
   StatusBar1.Panels("pnlYCorData").Text = Format$(yCor, "0.00")
End Sub


Public Sub GetFormationData()
Dim sSql As String
Dim oFormation As CFormation
Dim sngVar As Double
Dim lVar As Long
Dim sParentFilter As String
Dim oFormations As CFormations
Dim ors As ADODB.Recordset
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint
'Dim oTrend As CTrend
Dim oLine As CLine
Dim oNewPoint As cSurveyPoint

   On Error GoTo err_handler
   
   Set oFormations = New CFormations
   
   Set ors = New ADODB.Recordset
   RWEB_Open
   
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      'sSQL = "SELECT FTAuto, Formation_Name,Depth_Prognosis_MD, Actual_Prognosis_MD, Depth_Prognosis_TVD, Actual_Prognosis_TVD, "
      sSql = "SELECT FTAuto, Formation_Name,Actual_Prognosis_MD, "
      sSql = sSql & " ShowFormationLabel, ShowDepthLine "
      sSql = sSql & " FROM Well_Formation_Tops_Table WFT, LU_Formations F "
      sSql = sSql & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID) & " AND UserSetID = " & Cur_UserSet
      sSql = sSql & " AND WFT.FormationID = F.FormationID"
   Else
      'sSQL = "SELECT FTAuto, Formation_Name,Depth_Prognosis_MD, Actual_Prognosis_MD, Depth_Prognosis_TVD, Actual_Prognosis_TVD, "
      sSql = "SELECT FTAuto, Formation_Name,Actual_Prognosis_MD, Actual_Prognosis_TVD, "
      sSql = sSql & "  ShowFormationLabel, ShowDepthLine "
      sSql = sSql & " FROM (Well_Formation_Tops_Table WFT INNER JOIN LU_Formations F ON WFT.FormationID = F.FormationID) "
      sSql = sSql & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID) & " AND UserSetID = " & Cur_UserSet
   End If
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar))
         'sParentFilter = sParentFilter & " AND Depth_Prognosis_MD <= " & oCU.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar)))
         sParentFilter = sParentFilter & " AND Actual_Prognosis_MD <= " & oCU.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY Seq "
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 250914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-2.  Enable show formation tops for TVD report
'-------------------------------------------------------------------------------
   
   If lGraphType = 1 Or lGraphType = 4 Or lGraphType = 5 Or lGraphType = 6 Then
      Do While Not ors.EOF
         If (Not IsNull(ors.fields("Actual_Prognosis_MD").value)) Then
            Set oFormation = New CFormation
            With oFormation
               .FormationID = ors.fields("FTAuto").value
               .FormationName = ors.fields("Formation_Name").value
               .ActualPrognosisMD = ors.fields("Actual_Prognosis_MD").value
               If Not IsNull(ors.fields("ShowFormationLabel").value) Then
                  .ShowFormationLabel = (ors.fields("ShowFormationLabel").value <> 0)
               Else
                  .ShowFormationLabel = False
               End If
               If Not IsNull(ors.fields("ShowDepthLine").value) Then
                  .ShowDepthLine = (ors.fields("ShowDepthLine").value <> 0)
               Else
                  .ShowDepthLine = False
               End If
            End With
            oFormations.AddItem oFormation
         End If
         ors.MoveNext
      Loop
   End If
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 250914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-3.  Enable show formation tops for MD report
'-------------------------------------------------------------------------------
   
   If lGraphType = 7 Or lGraphType = 8 Or lGraphType = 9 Then
      Do While Not ors.EOF
         If (Not IsNull(ors.fields("Actual_Prognosis_MD").value)) Then
            Set oFormation = New CFormation
            With oFormation
               .FormationID = ors.fields("FTAuto").value
               .FormationName = ors.fields("Formation_Name").value
               .ActualPrognosisMD = ors.fields("Actual_Prognosis_MD").value
               If Not IsNull(ors.fields("ShowFormationLabel").value) Then
                  .ShowFormationLabel = (ors.fields("ShowFormationLabel").value <> 0)
               Else
                  .ShowFormationLabel = False
               End If
               If Not IsNull(ors.fields("ShowDepthLine").value) Then
                  .ShowDepthLine = (ors.fields("ShowDepthLine").value <> 0)
               Else
                  .ShowDepthLine = False
               End If
            End With
            oFormations.AddItem oFormation
         End If
         ors.MoveNext
      Loop
   End If
   
'Old coding
'   If Not ors.EOF Then
'      Do While Not ors.EOF
'         'If (Not IsNull(ors.Fields("Depth_Prognosis_MD").Value)) Or (Not IsNull(ors.Fields("Actual_Prognosis_MD").Value)) Or (Not IsNull(ors.Fields("Depth_Prognosis_TVD").Value)) Or (Not IsNull(ors.Fields("Actual_Prognosis_TVD").Value)) Then
'         If (Not IsNull(ors.fields("Actual_Prognosis_MD").value)) Then
'            Set oFormation = New CFormation
'
'            With oFormation
'               .FormationID = ors.fields("FTAuto").value
'               .FormationName = ors.fields("Formation_Name").value
'
'               'If Not IsNull(ors.Fields("Depth_Prognosis_MD").Value) Then
'               '   .DepthPrognosisMD = oCU.getX("Well_Formation_Tops_Table", "Depth_Prognosis_MD", ors.Fields("Depth_Prognosis_MD").Value)
'               'Else
'               '   .DepthPrognosisMD = -1
'               'End If
'               If Not IsNull(ors.fields("Actual_Prognosis_MD").value) Then
'                  .ActualPrognosisMD = ors.fields("Actual_Prognosis_MD").value
'               Else
'                  .ActualPrognosisMD = -1
'               End If
'               'If Not IsNull(ors.Fields("Depth_Prognosis_TVD").Value) Then
'               '   .DepthPrognosisTVD = oCU.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", ors.Fields("Depth_Prognosis_TVD").Value)
'               'Else
'               '   .DepthPrognosisTVD = -1
'               'End If
'               'If Not IsNull(ors.Fields("Actual_Prognosis_TVD").Value) Then
'               '   .ActualPrognosisTVD = oCU.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", ors.Fields("Actual_Prognosis_TVD").Value)
'               'Else
'               '   .ActualPrognosisTVD = -1
'               'End If
'               '
'               If Not IsNull(ors.fields("ShowFormationLabel").value) Then
'                  .ShowFormationLabel = (ors.fields("ShowFormationLabel").value <> 0)
'               Else
'                  .ShowFormationLabel = False
'               End If
'
'               If Not IsNull(ors.fields("ShowDepthLine").value) Then
'                  .ShowDepthLine = (ors.fields("ShowDepthLine").value <> 0)
'               Else
'                  .ShowDepthLine = False
'               End If
'
'            End With
'            oFormations.AddItem oFormation
'         End If
'         ors.MoveNext
'      Loop
'
'   End If
   

'   Do While PDSIGraph1.Trends.Count > 0
'      PDSIGraph1.Trends.Remove 1
'   Loop
   Do While PDSIGraph1.Lines.Count > 0
      PDSIGraph1.Lines.Remove 1
   Loop
   
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 250914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-5.  Enable show formation tops for TVD report
'-------------------------------------------------------------------------------
   If lGraphType = 1 Or lGraphType = 4 Or lGraphType = 5 Or lGraphType = 6 Then
      For Each oFormation In oFormations
         With oFormation
            If .ActualPrognosisMD <> -1 Then
               .ActualPrognosisMD = oCU.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", .ActualPrognosisMD)
            End If
         End With
      Next
   End If
   
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 250914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-6.  Enable show formation tops for MD report
'-------------------------------------------------------------------------------
   If lGraphType = 7 Or lGraphType = 8 Or lGraphType = 9 Then
      For Each oFormation In oFormations
         With oFormation
            If .ActualPrognosisMD <> -1 Then
               .ActualPrognosisMD = oCU.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", .ActualPrognosisMD)
            End If
         End With
      Next
   End If
   
'   For Each oFormation In oFormations
'      With oFormation
'         If .ActualPrognosisMD <> -1 Then
'            .ActualPrognosisMD = oCU.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", .ActualPrognosisMD)
'         End If
''         If .DepthPrognosisMD <> -1 Then
''            .DepthPrognosisMD = oCU.getX("Well_Formation_Tops_Table", "Depth_Prognosis_MD", .DepthPrognosisMD)
''         End If
''         If .DepthPrognosisTVD <> -1 Then
''            .DepthPrognosisTVD = oCU.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", .DepthPrognosisTVD)
''         End If
'      End With
'   Next
   
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 250914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-7.  Enable show formation tops for TVD report
'-------------------------------------------------------------------------------
   If lGraphType = 1 Or lGraphType = 4 Or lGraphType = 5 Or lGraphType = 6 Then
      For Each oFormation In oFormations
      If oFormation.ActualPrognosisMD <> -1 Then
         ReleaseObject oNewPoint

         If oFormation.ActualPrognosisMD <> -1 Then
            Set oNewPoint = InterpolatePoint(oFormation.ActualPrognosisMD)
            If Not (oNewPoint Is Nothing) Then
               oFormation.ActualPrognosisTVD = oNewPoint.TrueVerticalDepth

               Set oPtA = New CSeriesPoint
               oPtA.X = PDSIGraph1.XAxis.min
               'oPtA.X = oNewPoint.VerticalSection - 1000 'PDSIGraph1.XAxis.min
               oPtA.Y = oFormation.ActualPrognosisTVD

               Set oPtB = New CSeriesPoint
               'oPtB.X = oNewPoint.VerticalSection + 1000 'PDSIGraph1.XAxis.Max
               oPtB.X = PDSIGraph1.XAxis.min + ((PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) / 2)
               oPtB.Y = oFormation.ActualPrognosisTVD
            End If
         End If
         If Not (oNewPoint Is Nothing) Then
            Set oLine = PDSIGraph1.Lines.Add(oFormation.FormationName, vbMagenta, oPtA, oPtB) ', True, oFormation.FormationName)
            oLine.Color = &H808080
            oLine.LineStyle = vbDot
            oLine.LabelHorizontalPos = hPositionRight 'AlignLeft
            oLine.LabelVerticalPos = vPositionOffsetAbove
            oLine.Label.Caption = " " & oLine.Caption '& " - " & CStr(oFormation.ActualPrognosisTVD) & " (" & sUOM & ")"
            oLine.Label.Font.Color = oLine.Color
            oLine.Label.BorderColor = vbBlack
            oLine.Label.BackColor = vbInfoBackground
            oLine.Label.Font.Color = vbInfoText
         End If
      End If
      Next
   End If
   
'   If lGraphType = 1 Or lGraphType = 4 Or lGraphType = 5 Or lGraphType = 6 Then
'      For Each oFormation In oFormations
'         Set oNewPoint = InterpolatePoint(oFormation.ActualPrognosisTVD)
'         If Not (oNewPoint Is Nothing) Then
'            oFormation.ActualPrognosisTVD = oNewPoint.TrueVerticalDepth
'            Set oPtA = New CSeriesPoint
'            oPtA.X = PDSIGraph1.XAxis.min
'            oPtA.Y = oFormation.ActualPrognosisTVD
'            Set oPtB = New CSeriesPoint
'            oPtB.X = PDSIGraph1.XAxis.min + ((PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) / 2)
'            oPtB.Y = oFormation.ActualPrognosisTVD
'         End If
'         If Not (oNewPoint Is Nothing) Then
'            Set oLine = PDSIGraph1.Lines.Add(oFormation.FormationName, vbMagenta, oPtA, oPtB) ', True, oFormation.FormationName)
'            oLine.Color = &H808080
'            oLine.LineStyle = vbDot
'            oLine.LabelHorizontalPos = hPositionRight 'AlignLeft
'            oLine.LabelVerticalPos = vPositionOffsetAbove
'            oLine.Label.Caption = " " & oLine.Caption & " - " & CStr(oFormation.ActualPrognosisTVD) & " (" & sUOM & ")"
'            oLine.Label.Font.Color = oLine.Color
'            oLine.Label.BorderColor = vbBlack
'            oLine.Label.BackColor = vbInfoBackground
'            oLine.Label.Font.Color = vbInfoText
'         End If
'      Next
'   End If
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 250914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-8.  Enable show formation tops for MD report
'-------------------------------------------------------------------------------
           
   If lGraphType = 7 Or lGraphType = 8 Or lGraphType = 9 Then
      For Each oFormation In oFormations
         Set oNewPoint = InterpolatePoint(oFormation.ActualPrognosisMD)
         If Not (oNewPoint Is Nothing) Then
            oFormation.ActualPrognosisMD = oNewPoint.MeasuredDepth
            Set oPtA = New CSeriesPoint
            oPtA.X = PDSIGraph1.XAxis.min
            oPtA.Y = oFormation.ActualPrognosisMD
            Set oPtB = New CSeriesPoint
            oPtB.X = PDSIGraph1.XAxis.min + ((PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) / 2)
            oPtB.Y = oFormation.ActualPrognosisMD
         End If
         If Not (oNewPoint Is Nothing) Then
            Set oLine = PDSIGraph1.Lines.Add(oFormation.FormationName, vbMagenta, oPtA, oPtB) ', True, oFormation.FormationName)
            oLine.Color = &H808080
            oLine.LineStyle = vbDot
            oLine.LabelHorizontalPos = hPositionRight 'AlignLeft
            oLine.LabelVerticalPos = vPositionOffsetAbove
            oLine.Label.Caption = " " & oLine.Caption '& " - " & CStr(oFormation.ActualPrognosisMD) & " (" & sUOM & ")"
            oLine.Label.Font.Color = oLine.Color
            oLine.Label.BorderColor = vbBlack
            oLine.Label.BackColor = vbInfoBackground
            oLine.Label.Font.Color = vbInfoText
         End If
      Next
   End If
            
      
'old coding
'      For Each oFormation In oFormations
'      'Debug.Print oFormation.FormationName, oFormation.DepthPrognosisTVD
''      If oFormation.DepthPrognosisTVD <> -1 Then
''         Set oPtA = New CSeriesPoint
''         oPtA.X = PDSIGraph1.XAxis.min: oPtA.Y = oFormation.DepthPrognosisTVD
''         Set oPtB = New CSeriesPoint
''         oPtB.X = PDSIGraph1.XAxis.Max: oPtB.Y = oFormation.DepthPrognosisTVD
''
''         'Set oTrend = PDSIGraph1.Trends.Add(oPtA, oPtB, True, oFormation.FormationName)
''         Set oLine = PDSIGraph1.Lines.Add(oFormation.FormationName, vbMagenta, oPtA, oPtB) ', True, oFormation.FormationName)
''         'oTrend.Color = vbMagenta
''         oLine.LabelHorizontalPos = hPositionAlignLeft
''         oLine.LabelVerticalPos = vPositionOffsetAbove
''         oLine.Label.Caption = oLine.Caption
''         oLine.Label.Font.Color = oLine.Color
''         oLine.Label.BorderColor = -1
''      End If
'      'If oFormation.ActualPrognosisTVD <> -1 Then
'      If oFormation.ActualPrognosisMD <> -1 Then
'         'Set oPtA = New CSeriesPoint
'         'oPtA.X = PDSIGraph1.XAxis.min: oPtA.Y = oFormation.ActualPrognosisTVD
'         'Set oPtB = New CSeriesPoint
'         'oPtB.X = PDSIGraph1.XAxis.Max: oPtB.Y = oFormation.ActualPrognosisTVD
'
'         ReleaseObject oNewPoint
'
'         If oFormation.ActualPrognosisMD <> -1 Then
'            Set oNewPoint = InterpolatePoint(oFormation.ActualPrognosisMD)
'            If Not (oNewPoint Is Nothing) Then
'               oFormation.ActualPrognosisTVD = oNewPoint.TrueVerticalDepth
'
'               Set oPtA = New CSeriesPoint
'               oPtA.X = oNewPoint.VerticalSection - 1000 'PDSIGraph1.XAxis.min
'               oPtA.Y = oFormation.ActualPrognosisTVD
'
'               Set oPtB = New CSeriesPoint
'               oPtB.X = oNewPoint.VerticalSection + 1000 'PDSIGraph1.XAxis.Max
'               oPtB.Y = oFormation.ActualPrognosisTVD
'            End If
'         End If
'
'         If Not (oNewPoint Is Nothing) Then
'            'Set oTrend = PDSIGraph1.Trends.Add(oPtA, oPtB, True, oFormation.FormationName)
'            Set oLine = PDSIGraph1.Lines.Add(oFormation.FormationName, vbMagenta, oPtA, oPtB) ', True, oFormation.FormationName)
'
'            oLine.Color = &H808080
'            oLine.LineStyle = vbDot
'
'            'oTrend.Color = vbMagenta
'            oLine.LabelHorizontalPos = hPositionRight 'AlignLeft
'            oLine.LabelVerticalPos = vPositionOffsetAbove
'            oLine.Label.Caption = " " & oLine.Caption & " "
'            oLine.Label.Font.Color = oLine.Color
'            oLine.Label.BorderColor = vbBlack
'            oLine.Label.BackColor = vbInfoBackground
'            oLine.Label.Font.Color = vbInfoText
'         End If
'      End If
'   Next
   
   
   PDSIGraph1.DefaultTrend.Color = vbMagenta
   'PDSIGraph1.DefaultTrend.
   PDSIGraph1.Refresh
   
exit_sub:
   ReleaseObject ors
   ReleaseObject oPtA
   ReleaseObject oPtB
   ReleaseObject oFormation
   ReleaseObject oFormations
   
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetFormationData"
   Resume exit_sub
Resume
End Sub


Private Sub DrawGraph(ByVal GraphType As Long)
Dim oSurveySeries As PDSIGraphing.CSeries
'Dim oSurveyPoint As PDSIGraphing.CSeries
Dim oSurveyInterpPoints As PDSIGraphing.CSeries
Dim oCurvePoints As PDSIGraphing.CSeries

Dim oPointAbove As cSurveyPoint
Dim oPointBelow As cSurveyPoint
Dim oPointNew As cSurveyPoint

'Dim oRS As ADODB.Recordset
Dim sY As Double, sX As Double
Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
Dim sSql As String
Dim szRunDesc As String
Dim lVar As Long
Dim sSelectSQL As String
Dim dblLastMD As Double
Dim dblNextMD As Double
Dim dblCurveMD As Double
'Dim oSurveyHdr As ADODB.Recordset
Dim sThisSurveyID As String
Dim lSeriesColor As Long
Dim sFieldToPlotY As String
Dim sFieldToPlotX As String
Dim bIsDepthTVD As Boolean

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   lGraphType = GraphType
   
   lSeriesColor = 0
   
   'chkFormations.Visible = True
   'chkFormations.Enabled = True
'-------------------------------------------------------------------------------
'  Modify by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-1.  Enable show formation tops (just like on TvsD vs VS) for all plots except XY and NorthingEasting
'  Kondisi sebelum dimodify
'   If lGraphType = 1 Then
'-------------------------------------------------------------------------------
   If lGraphType = 1 Or lGraphType = 4 Or lGraphType = 5 Or lGraphType = 6 Or lGraphType = 7 Or lGraphType = 8 Or lGraphType = 9 Then
      tbrSurveyGraph.Buttons("btnFormations").Enabled = True
   Else
      tbrSurveyGraph.Buttons("btnFormations").Enabled = False
   End If
   
   If lGraphType = 1 Or lGraphType = 2 Or lGraphType = 3 Then '1-TVD 2-XY, 3-Northing/Easting
      chkLockAspect.Enabled = True
      chkLockAspect.value = vbChecked
   Else
      chkLockAspect.Enabled = False
      chkLockAspect.value = vbUnchecked
   End If
   
   bUnzoomedLockState = True
   
   ors.MoveFirst
   
   oSurveyHdr.MoveFirst
   oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(ors.fields("Dir_Survey_ID").value)
   
   dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.fields("Vert_Sect_Plane").value)
   
   
   Select Case lGraphType
      
      Case 2
         sFieldToPlotY = "Local_Y"
         sFieldToPlotX = "Local_X"
      
      Case 3
         sFieldToPlotY = "UTM_Y"
         sFieldToPlotX = "UTM_X"
      
      Case 1, 4, 5, 6
         bIsDepthTVD = True
         sFieldToPlotY = "TVDRT"
      Case 7, 8, 9
         bIsDepthTVD = False
         sFieldToPlotY = "Survey_Depth"
   End Select
   
'   If bIsDepthTVD Then
'   Else
'   End If
   
   PDSIGraph1.InitGraph
   
   Do While PDSIGraph1.Lines.Count > 0
      PDSIGraph1.Lines.Remove 1
   Loop
   PDSIGraph1.EnableTracking = True
   
   LoadGraphTitle
   
   PDSIGraph1.GraphLegend.Visible = True
   PDSIGraph1.GraphLegend.HAlign = hAlignRight
   PDSIGraph1.GraphLegend.VAlign = vAlignTop
   
   If bIsDepthTVD Then
      PDSIGraph1.ChartLabel.Caption = "True Vertical Depth vs " 'Dogleg Severity"
   Else
      PDSIGraph1.ChartLabel.Caption = "Measured Depth vs " 'Dogleg Severity"
   End If
   
   Select Case lGraphType
      Case 1:
         PDSIGraph1.ChartLabel.Caption = PDSIGraph1.ChartLabel.Caption & "Vertical Section"
         sFieldToPlotX = "Vert_Section"
      Case 2:
         PDSIGraph1.ChartLabel.Caption = "X/Y Displacement"
      Case 3:
         PDSIGraph1.ChartLabel.Caption = "Easting/Northing Displacement"
      Case 4, 7:
         PDSIGraph1.ChartLabel.Caption = PDSIGraph1.ChartLabel.Caption & "Dogleg Severity"
         sFieldToPlotX = "DLS"
      Case 5, 8:
         PDSIGraph1.ChartLabel.Caption = PDSIGraph1.ChartLabel.Caption & "Inclination"
         sFieldToPlotX = "Inclination"
      Case 6, 9:
         PDSIGraph1.ChartLabel.Caption = PDSIGraph1.ChartLabel.Caption & "Azimuth"
         sFieldToPlotX = "Azimuth"
   End Select
   
   PDSIGraph1.ChartLabel.Font.Size = 10
   PDSIGraph1.ChartLabel.Font.Bold = True
   
   'Line
   'If chkCurve.Value = vbChecked Then
      'Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
      Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.fields("Survey_Name").value, "")
'      oSurveySeries.SeriesShapeSize = 1 '1.5 '2
'      oSurveySeries.SeriesShape = stLine 'Circle
      lSeriesColor = vbRed
      With oSurveySeries
         .LineSize = 1
         .LineStyle = vbSolid
         .LineColor = lSeriesColor
         .ShowLine = True
         
         .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").value = tbrPressed)
         .SeriesShapeSize = 1.5 '2
         .SeriesShape = stTube 'stCircle
         .SeriesShapeColor = lSeriesColor 'vbRed
      End With
      
'      oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
'
'      'If chkShowPoints.Value = vbChecked Then
'      If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'         oSurveySeries.ShowInLegend = False
'      End If
'   'End If
'
'   'Survey Points
'   'If chkShowPoints.Value = vbChecked Then
'   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
'      oSurveyPoint.SeriesShapeSize = 1.5 '2
'      oSurveyPoint.SeriesShape = stTube 'Circle
'      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
'   End If
   
   'Interpolated Points (Curve Fitting)
'   Set oCurvePoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
'   oCurvePoints.SeriesShapeSize = 1 '.5 '2 '1.5 '2
'   oCurvePoints.SeriesShape = stLine
'   oCurvePoints.SeriesShapeColor = vbMagenta '&H8000&        'vbGreen
   
   'nSeries = 0
   'Set oRS = New ADODB.Recordset
   'oRS.Open adoDataCon.Recordset.Clone
   ors.MoveFirst
   
   Set oPointAbove = New cSurveyPoint
   
   sThisSurveyID = ""
   
   With oPointAbove
      .MeasuredDepth = ors.fields("Survey_Depth").value
      .Inclination = ors.fields("Inclination").value
      .Azimuth = ors.fields("Azimuth").value
      If Not IsNull(ors.fields("Build_Rate").value) Then
         .BuildRate = ors.fields("Build_Rate").value
      End If
      If Not IsNull(ors.fields("DLS").value) Then
         .DogLegSeverity = ors.fields("DLS").value
      End If
      If Not IsNull(ors.fields("UTM_X").value) Then
         .Easting = ors.fields("UTM_X").value
      End If
      If Not IsNull(ors.fields("Local_X").value) Then
         .EastWest = ors.fields("Local_X").value
      End If
      If Not IsNull(ors.fields("UTM_Y").value) Then
         .Northing = ors.fields("UTM_Y").value
      End If
      If Not IsNull(ors.fields("Local_Y").value) Then
         .NorthSouth = ors.fields("Local_Y").value
      End If
      If Not IsNull(ors.fields("TVDRT").value) Then
         .TrueVerticalDepth = ors.fields("TVDRT").value
      End If
      If Not IsNull(ors.fields("Walk_Rate").value) Then
         .TurnRate = ors.fields("Walk_Rate").value
      End If
      If Not IsNull(ors.fields("Vert_Section").value) Then
         .VerticalSection = ors.fields("Vert_Section").value
      End If
   End With
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals

   'PDSISCALC.globals.DogLegDistance = 30 '100
   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.fields("Vert_Sect_Plane").value) ' 88.6 '72.06
   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.fields("CL_for_DogLeg").value)
   
   PDSISCALC.globals.DogLegUnit = 0       'm
   If oCU.Label <> "m" Then
      PDSISCALC.globals.DogLegUnit = 1    'ft
      PDSISCALC.globals.DogLegDistance = 100
   Else
      PDSISCALC.globals.DogLegDistance = 30
   End If
   
   dblLastMD = ors.fields("Survey_Depth").value
   Do While Not ors.EOF
      dblNextMD = ors.fields("Survey_Depth").value
      
      If chkCurve.value = vbChecked Then
      
         Set oPointBelow = New cSurveyPoint
         With oPointBelow
            .MeasuredDepth = ors.fields("Survey_Depth").value
            .Inclination = ors.fields("Inclination").value
            .Azimuth = ors.fields("Azimuth").value
            If Not IsNull(ors.fields("Build_Rate").value) Then
               .BuildRate = ors.fields("Build_Rate").value
            End If
            If Not IsNull(ors.fields("DLS").value) Then
               .DogLegSeverity = ors.fields("DLS").value
            End If
            If Not IsNull(ors.fields("UTM_X").value) Then
               .Easting = ors.fields("UTM_X").value
            End If
            If Not IsNull(ors.fields("Local_X").value) Then
               .EastWest = ors.fields("Local_X").value
            End If
            If Not IsNull(ors.fields("UTM_Y").value) Then
               .Northing = ors.fields("UTM_Y").value
            End If
            If Not IsNull(ors.fields("Local_Y").value) Then
               .NorthSouth = ors.fields("Local_Y").value
            End If
            If Not IsNull(ors.fields("TVDRT").value) Then
               .TrueVerticalDepth = ors.fields("TVDRT").value
            End If
            If Not IsNull(ors.fields("Walk_Rate").value) Then
               .TurnRate = ors.fields("Walk_Rate").value
            End If
            If Not IsNull(ors.fields("Vert_Section").value) Then
               .VerticalSection = ors.fields("Vert_Section").value
            End If
         End With
         
         If dblNextMD - dblLastMD > 30 Then
            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
               Set oPointNew = New cSurveyPoint
               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
                  sX = oPointNew.VerticalSection
                  sY = oPointNew.TrueVerticalDepth
                  'oCurvePoints.SeriesPoints.Add sX, sY
                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
               End If
            Next
         End If
      End If   'If chkCurve.Value = vbChecked Then
      
      If sThisSurveyID <> ors.fields("Dir_Survey_ID").value Then
         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(ors.fields("Dir_Survey_ID").value)
         If sThisSurveyID <> "" Then
            
            Select Case lSeriesColor
               Case vbRed: lSeriesColor = vbBlue
               Case vbBlue: lSeriesColor = vbMagenta
               Case vbMagenta: lSeriesColor = vbGreen
               Case vbGreen: lSeriesColor = vbCyan
               Case vbCyan: lSeriesColor = vbBlack
               Case vbBlack: lSeriesColor = vbRed
            End Select
            
            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.fields("Survey_Name").value, "")
            With oSurveySeries
               .LineSize = 1
               .LineStyle = vbSolid
               .LineColor = lSeriesColor
               .ShowLine = True
               
               .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").value = tbrPressed)
               .SeriesShapeSize = 1.5 '2
               .SeriesShape = stTube 'stCircle
               .SeriesShapeColor = lSeriesColor 'vbRed
            End With
            
'            oSurveySeries.SeriesShapeSize = 1 '1.5 '2
'            oSurveySeries.SeriesShape = stLine 'Circle
'            oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
'            'If chkShowPoints.Value = vbChecked Then
'            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'               oSurveySeries.ShowInLegend = False
'            End If
'
'            'If chkShowPoints.Value = vbChecked Then
'            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'
'               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
'               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'               oSurveyPoint.SeriesShapeSize = 1.5 '2
'               oSurveyPoint.SeriesShape = stTube 'Circle
'               'oSurveyPoint.SeriesShapeColor = vbRed
'               oSurveyPoint.SeriesShapeColor = lSeriesColor
'            End If
         End If
         sThisSurveyID = ors.fields("Dir_Survey_ID").value
      
      End If
      

      
      'If Not IsNull(oRS.Fields("DLS").Value) And (Not IsNull(oRS.Fields("TVDRT").Value)) Then
      If Not IsNull(ors.fields(sFieldToPlotX).value) And (Not IsNull(ors.fields(sFieldToPlotY).value)) Then
         'sX = oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
         sX = ors.fields(sFieldToPlotX).value
         sY = ors.fields(sFieldToPlotY).value  'oRS.Fields("TVDRT").Value
         
         If lGraphType = 3 Then
            sY = Abs(sY)
         End If
         
         If ors.fields("Survey_Point_Type_ID").value = "Int" Then
            If oSurveyInterpPoints Is Nothing Then
               'Interpolated Points
               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.fields("Survey_Name").value & " (Interpolations)", "")
               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
               oSurveyInterpPoints.SeriesShape = stCircle
               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
            End If
            oSurveyInterpPoints.SeriesPoints.Add sX, sY
         Else
            'If chkCurve.Value = vbChecked Then
            
               oSurveySeries.SeriesPoints.Add sX, sY     'Line
            'End If
            'If chkShowPoints.Value = vbChecked Then
'            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'               oSurveyPoint.SeriesPoints.Add sX, sY
'            End If
         End If
      End If
      
      
      dblLastMD = dblNextMD
      Set oPointAbove = oPointBelow
      
      ors.MoveNext
   Loop
   
'   StatusBar1.Panels("pnlXCorLabel").Text = "DLS (" & oCU.Label("Dir_Survey_Station", "DLS") & ")"

   If lGraphType = 1 Then
      StatusBar1.Panels("pnlXCorLabel").Text = "Vertical Section (" & oCU.Label("Dir_Survey_Station", sFieldToPlotX) & ")"
      StatusBar1.Panels("pnlYCorLabel").Text = "TVDRT (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
   ElseIf lGraphType = 2 Then
      StatusBar1.Panels("pnlXCorLabel").Text = "+E/W- (" & oCU.Label("Dir_Survey_Station", sFieldToPlotX) & ")"
      StatusBar1.Panels("pnlYCorLabel").Text = "+N/S- (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
   ElseIf lGraphType = 3 Then
      StatusBar1.Panels("pnlXCorLabel").Text = "Easting (m)"
      StatusBar1.Panels("pnlYCorLabel").Text = "Northing (m)"
   Else
      StatusBar1.Panels("pnlXCorLabel").Text = sFieldToPlotX & " (" & oCU.Label("Dir_Survey_Station", sFieldToPlotX) & ")"
      If bIsDepthTVD Then
         StatusBar1.Panels("pnlYCorLabel").Text = "TVDRT (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
      Else
         StatusBar1.Panels("pnlYCorLabel").Text = "MDRT (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
      End If
   End If
   
   StatusBar1.Panels("pnlXCorData").Text = ""
   StatusBar1.Panels("pnlYCorData").Text = ""
   
   If lGraphType = 1 Then
      Call ScaleSurveyGraph
   Else
      Call GetAxisMinMax
   End If
   
   If lGraphType = 4 Or lGraphType = 7 Then
      If PDSIGraph1.XAxis.Max < 20.01 Then
         PDSIGraph1.XAxis.Max = 20.01
      End If
   End If
   
   If lGraphType = 2 Or lGraphType = 3 Then
      PDSIGraph1.YAxis.Reverse = False 'True 'False
   Else
      PDSIGraph1.YAxis.Reverse = True
   End If
   
   PDSIGraph1.YAxis.ShowScale = True
   PDSIGraph1.XAxis.ShowGridlines = True
   PDSIGraph1.YAxis.ShowGridlines = True
   
   If lGraphType = 1 Then
      sUOM = oCU.Label("Dir_Survey_Station", sFieldToPlotY)
      PDSIGraph1.XAxisLabel.Caption = "Vertical Section (" & oCU.Label("Dir_Survey_Station", sFieldToPlotX) & ")"
      PDSIGraph1.YAxisLabel.Caption = "TVDRT (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
   ElseIf lGraphType = 2 Then
      PDSIGraph1.XAxisLabel.Caption = "+E/W- Displacement (" & oCU.Label("Dir_Survey_Station", sFieldToPlotX) & ")"
      PDSIGraph1.YAxisLabel.Caption = "+N/S- Displacement (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
   ElseIf lGraphType = 3 Then
      PDSIGraph1.XAxisLabel.Caption = "Easting Displacement (m)"
      PDSIGraph1.YAxisLabel.Caption = "Northing Displacement (m)"
   Else
      sUOM = oCU.Label("Dir_Survey_Station", sFieldToPlotY)
      'PDSIGraph1.XAxisLabel.Caption = "DLS (" & oCU.Label("Dir_Survey_Station", "DLS") & ")"
      PDSIGraph1.XAxisLabel.Caption = sFieldToPlotX & " (" & oCU.Label("Dir_Survey_Station", sFieldToPlotX) & ")"
      If bIsDepthTVD Then
         PDSIGraph1.YAxisLabel.Caption = "TVDRT (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
      Else
         PDSIGraph1.YAxisLabel.Caption = "MDRT (" & oCU.Label("Dir_Survey_Station", sFieldToPlotY) & ")"
      End If
   End If
   PDSIGraph1.Visible = True
   
'   PDSIGraph1.Refresh
   If lGraphType = 1 Or lGraphType = 2 Or lGraphType = 3 Then
      PDSIGraph1.XAxis.ShowMinorGridlines = False
      PDSIGraph1.XAxis.MinorAxisTickMark = tmInside
      ScaleSurveyGraphUnitWithAspect
   End If
   
   ScaleSurveyGraphUnit
   
   If lGraphType = 1 Then
      If tbrSurveyGraph.Buttons("btnFormations").value = tbrPressed Then
         GetFormationData
      End If
   End If
   
   PDSIGraph1.Refresh
   
exit_sub:
   ReleaseObject oSurveySeries
   ReleaseObject oSurveyInterpPoints
   ReleaseObject oCurvePoints

   ReleaseObject oPointAbove
   ReleaseObject oPointBelow
   ReleaseObject oPointNew
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DrawGraph(" & Format$(lGraphType) & ")"
   Resume exit_sub
Resume
End Sub


'Private Sub GraphTVD_v_Inclination()
'Dim oSurveySeries As PDSIGraphing.CSeries
''Dim oSurveyPoint As PDSIGraphing.CSeries
'Dim oSurveyInterpPoints As PDSIGraphing.CSeries
'Dim oCurvePoints As PDSIGraphing.CSeries
'
'Dim oPointAbove As cSurveyPoint
'Dim oPointBelow As cSurveyPoint
'Dim oPointNew As cSurveyPoint
'
''Dim oRS As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'Dim sSQL As String
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim dblLastMD As Double
'Dim dblNextMD As Double
'Dim dblCurveMD As Double
''Dim oSurveyHdr As ADODB.Recordset
'Dim sThisSurveyID As String
'Dim lSeriesColor As Long
'
'lSeriesColor = 0
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'
'   'chkFormations.Visible = True
'   'chkFormations.Enabled = True
'   tbrSurveyGraph.Buttons("btnFormations").Enabled = False
'   chkLockAspect.Enabled = False
'   chkLockAspect.Value = vbUnchecked
'   bUnzoomedLockState = True
'
''   Set oSurveyHdr = New ADODB.Recordset
''   RWEB_Open
''   Set ors = New ADODB.Recordset
''   sSQL = " SELECT *"
''   sSQL = sSQL & " FROM Dir_Survey_Station "
'''   If sGraphSurveyID = "" Then
'''      sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar("") 'sSurveyID)
'''   Else
''      sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
'''   End If
''   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
''   sSQL = sSQL & " ORDER BY Dir_Survey_ID,Survey_Depth"
''   ors.Open sSQL, cnRweb
''   Set ors.ActiveConnection = Nothing
'   oRS.MoveFirst
'
''   sSQL = "SELECT * FROM Dir_Survey_Hdr "
''   'sSQL = sSQL & " WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
''   sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
''   oSurveyHdr.Open sSQL, cnRweb
''   Set oSurveyHdr.ActiveConnection = Nothing
''   RWEB_Close
''   If oSurveyHdr.State = adStateOpen Then
''      If Not IsNull(oSurveyHdr.Fields("Vert_Sect_Plane").Value) Then
''         dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value)
''      End If
''   End If
'   oSurveyHdr.MoveFirst
'   oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'
'   dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value)
'   lGraphType = 5
'
'   PDSIGraph1.InitGraph
'   Do While PDSIGraph1.Lines.Count > 0
'      PDSIGraph1.Lines.Remove 1
'   Loop
'   PDSIGraph1.EnableTracking = True
'
'   LoadGraphTitle
'
'   PDSIGraph1.GraphLegend.Visible = True
'   PDSIGraph1.GraphLegend.HAlign = hAlignRight
'   PDSIGraph1.GraphLegend.VAlign = vAlignTop
'
'   PDSIGraph1.ChartLabel.Caption = "True Vertical Depth vs Inclination"
'   PDSIGraph1.ChartLabel.Font.Size = 10
'   PDSIGraph1.ChartLabel.Font.Bold = True
'
'   'Line
'   'If chkCurve.Value = vbChecked Then
'      'Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
'      Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'      lSeriesColor = vbRed
'      With oSurveySeries
'         .LineSize = 1
'         .LineStyle = vbSolid
'         .LineColor = lSeriesColor
'         .ShowLine = True
'
'         .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'         .SeriesShapeSize = 1.5 '2
'         .SeriesShape = stTube 'stCircle
'         .SeriesShapeColor = lSeriesColor 'vbRed
'      End With
'
''      oSurveySeries.SeriesShapeSize = 1 '1.5 '2
''      oSurveySeries.SeriesShape = stLine 'Circle
''      oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
''
''      'If chkShowPoints.Value = vbChecked Then
''      If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''         oSurveySeries.ShowInLegend = False
''      End If
''   'End If
''
''   'Survey Points
''   'If chkShowPoints.Value = vbChecked Then
''   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''      oSurveyPoint.SeriesShapeSize = 1.5 '2
''      oSurveyPoint.SeriesShape = stTube 'Circle
''      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
''   End If
'
'   'Interpolated Points (Curve Fitting)
''   Set oCurvePoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
''   oCurvePoints.SeriesShapeSize = 1 '.5 '2 '1.5 '2
''   oCurvePoints.SeriesShape = stLine
''   oCurvePoints.SeriesShapeColor = vbMagenta '&H8000&        'vbGreen
'
'   'nSeries = 0
'   'Set oRS = New ADODB.Recordset
'   'oRS.Open adoDataCon.Recordset.Clone
'   oRS.MoveFirst
'
'   Set oPointAbove = New cSurveyPoint
'
'   sThisSurveyID = ""
'
'   With oPointAbove
'      .MeasuredDepth = oRS.Fields("Survey_Depth").Value
'      .Inclination = oRS.Fields("Inclination").Value
'      .Azimuth = oRS.Fields("Azimuth").Value
'      If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'         .BuildRate = oRS.Fields("Build_Rate").Value
'      End If
'      If Not IsNull(oRS.Fields("DLS").Value) Then
'         .DogLegSeverity = oRS.Fields("DLS").Value
'      End If
'      If Not IsNull(oRS.Fields("UTM_X").Value) Then
'         .Easting = oRS.Fields("UTM_X").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_X").Value) Then
'         .EastWest = oRS.Fields("Local_X").Value
'      End If
'      If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'         .Northing = oRS.Fields("UTM_Y").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_Y").Value) Then
'         .NorthSouth = oRS.Fields("Local_Y").Value
'      End If
'      If Not IsNull(oRS.Fields("TVDRT").Value) Then
'         .TrueVerticalDepth = oRS.Fields("TVDRT").Value
'      End If
'      If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'         .TurnRate = oRS.Fields("Walk_Rate").Value
'      End If
'      If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'         .VerticalSection = oRS.Fields("Vert_Section").Value
'      End If
'   End With
'
'   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
'
'   'PDSISCALC.globals.DogLegDistance = 30 '100
'   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
'   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
'   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value) ' 88.6 '72.06
'   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.Fields("CL_for_DogLeg").Value)
'
'   PDSISCALC.globals.DogLegUnit = 0       'm
'   If oCU.Label <> "m" Then
'      PDSISCALC.globals.DogLegUnit = 1    'ft
'      PDSISCALC.globals.DogLegDistance = 100
'   Else
'      PDSISCALC.globals.DogLegDistance = 30
'   End If
'
'   dblLastMD = oRS.Fields("Survey_Depth").Value
'   Do While Not oRS.EOF
'      dblNextMD = oRS.Fields("Survey_Depth").Value
'
'      If chkCurve.Value = vbChecked Then
'
'         Set oPointBelow = New cSurveyPoint
'         With oPointBelow
'            .MeasuredDepth = oRS.Fields("Survey_Depth").Value
'            .Inclination = oRS.Fields("Inclination").Value
'            .Azimuth = oRS.Fields("Azimuth").Value
'            If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'               .BuildRate = oRS.Fields("Build_Rate").Value
'            End If
'            If Not IsNull(oRS.Fields("DLS").Value) Then
'               .DogLegSeverity = oRS.Fields("DLS").Value
'            End If
'            If Not IsNull(oRS.Fields("UTM_X").Value) Then
'               .Easting = oRS.Fields("UTM_X").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_X").Value) Then
'               .EastWest = oRS.Fields("Local_X").Value
'            End If
'            If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'               .Northing = oRS.Fields("UTM_Y").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_Y").Value) Then
'               .NorthSouth = oRS.Fields("Local_Y").Value
'            End If
'            If Not IsNull(oRS.Fields("TVDRT").Value) Then
'               .TrueVerticalDepth = oRS.Fields("TVDRT").Value
'            End If
'            If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'               .TurnRate = oRS.Fields("Walk_Rate").Value
'            End If
'            If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'               .VerticalSection = oRS.Fields("Vert_Section").Value
'            End If
'         End With
'
'         If dblNextMD - dblLastMD > 30 Then
'            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
'               Set oPointNew = New cSurveyPoint
'               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
'                  sX = oPointNew.VerticalSection
'                  sY = oPointNew.TrueVerticalDepth
'                  'oCurvePoints.SeriesPoints.Add sX, sY
'                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
'               End If
'            Next
'         End If
'      End If   'If chkCurve.Value = vbChecked Then
'
'      If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'         If sThisSurveyID <> "" Then
'
'            Select Case lSeriesColor
'               Case vbRed: lSeriesColor = vbBlue
'               Case vbBlue: lSeriesColor = vbMagenta
'               Case vbMagenta: lSeriesColor = vbGreen
'               Case vbGreen: lSeriesColor = vbCyan
'               Case vbCyan: lSeriesColor = vbBlack
'               Case vbBlack: lSeriesColor = vbRed
'            End Select
'
'            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'            With oSurveySeries
'               .LineSize = 1
'               .LineStyle = vbSolid
'               .LineColor = lSeriesColor
'               .ShowLine = True
'
'               .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'               .SeriesShapeSize = 1.5 '2
'               .SeriesShape = stTube 'stCircle
'               .SeriesShapeColor = lSeriesColor 'vbRed
'            End With
'
''            oSurveySeries.SeriesShapeSize = 1 '1.5 '2
''            oSurveySeries.SeriesShape = stLine 'Circle
''            oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveySeries.ShowInLegend = False
''            End If
''
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''
''               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''               oSurveyPoint.SeriesShapeSize = 1.5 '2
''               oSurveyPoint.SeriesShape = stTube 'Circle
''               'oSurveyPoint.SeriesShapeColor = vbRed
''               oSurveyPoint.SeriesShapeColor = lSeriesColor
''            End If
'         End If
'         sThisSurveyID = oRS.Fields("Dir_Survey_ID").Value
'
'      End If
'
'      If Not IsNull(oRS.Fields("Inclination").Value) And (Not IsNull(oRS.Fields("TVDRT").Value)) Then
'         'sX = oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
'         sX = oRS.Fields("Inclination").Value
'         sY = oRS.Fields("TVDRT").Value
'         If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'            If oSurveyInterpPoints Is Nothing Then
'               'Interpolated Points
'               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value & " (Interpolations)", "")
'               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
'               oSurveyInterpPoints.SeriesShape = stCircle
'               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
'            End If
'            oSurveyInterpPoints.SeriesPoints.Add sX, sY
'         Else
'            'If chkCurve.Value = vbChecked Then
'
'               oSurveySeries.SeriesPoints.Add sX, sY     'Line
'            'End If
'            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveyPoint.SeriesPoints.Add sX, sY
''            End If
'         End If
'      End If
'
'
'      dblLastMD = dblNextMD
'      Set oPointAbove = oPointBelow
'
'      oRS.MoveNext
'   Loop
'
'   StatusBar1.Panels("pnlXCorLabel").Text = "Inclination (" & oCU.Label("Dir_Survey_Station", "Inclination") & ")"
'   StatusBar1.Panels("pnlYCorLabel").Text = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   StatusBar1.Panels("pnlXCorData").Text = ""
'   StatusBar1.Panels("pnlYCorData").Text = ""
'
'
'   'Call ScaleSurveyGraph
'   Call GetAxisMinMax
'
'   PDSIGraph1.YAxis.Reverse = True
'   PDSIGraph1.YAxis.ShowScale = True
'   PDSIGraph1.XAxis.ShowGridlines = True
'   PDSIGraph1.YAxis.ShowGridlines = True
'   PDSIGraph1.XAxisLabel.Caption = "Inclination (" & oCU.Label("Dir_Survey_Station", "Inclination") & ")"
'   PDSIGraph1.YAxisLabel.Caption = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   PDSIGraph1.Visible = True
'
''   PDSIGraph1.Refresh
''   ScaleSurveyGraphUnitWithAspect
'   ScaleSurveyGraphUnit
'
''   chkFormations_Click
''   If Toolbar1.Buttons("btnFormations").Value = tbrPressed Then
''      GetFormationData
''   End If
'   PDSIGraph1.Refresh
'
'exit_sub:
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GraphTVD_v_Inclination()"
'   Resume exit_sub
'Resume
'End Sub



'Private Sub GraphTVD_v_Azimuth()
'Dim oSurveySeries As PDSIGraphing.CSeries
''Dim oSurveyPoint As PDSIGraphing.CSeries
'Dim oSurveyInterpPoints As PDSIGraphing.CSeries
'Dim oCurvePoints As PDSIGraphing.CSeries
'
'Dim oPointAbove As cSurveyPoint
'Dim oPointBelow As cSurveyPoint
'Dim oPointNew As cSurveyPoint
'
''Dim oRS As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'Dim sSQL As String
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim dblLastMD As Double
'Dim dblNextMD As Double
'Dim dblCurveMD As Double
''Dim oSurveyHdr As ADODB.Recordset
'Dim sThisSurveyID As String
'Dim lSeriesColor As Long
'
'lSeriesColor = 0
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'
'   'chkFormations.Visible = True
'   'chkFormations.Enabled = True
'   tbrSurveyGraph.Buttons("btnFormations").Enabled = False
'   chkLockAspect.Enabled = False
'   chkLockAspect.Value = vbUnchecked
'   bUnzoomedLockState = True
'
'   Screen.MousePointer = vbHourglass
'
'   oRS.MoveFirst
'
'   oSurveyHdr.MoveFirst
'   oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'
'   dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value)
'   lGraphType = 6
'
'   PDSIGraph1.InitGraph
'   Do While PDSIGraph1.Lines.Count > 0
'      PDSIGraph1.Lines.Remove 1
'   Loop
'   PDSIGraph1.EnableTracking = True
'
'   LoadGraphTitle
'
'   PDSIGraph1.GraphLegend.Visible = True
'   PDSIGraph1.GraphLegend.HAlign = hAlignRight
'   PDSIGraph1.GraphLegend.VAlign = vAlignTop
'
'   PDSIGraph1.ChartLabel.Caption = "True Vertical Depth vs Azimuth"
'   PDSIGraph1.ChartLabel.Font.Size = 10
'   PDSIGraph1.ChartLabel.Font.Bold = True
'
'   'Line
'   'If chkCurve.Value = vbChecked Then
'      'Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
'      Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'      lSeriesColor = vbRed
'      With oSurveySeries
'         .LineSize = 1
'         .LineStyle = vbSolid
'         .LineColor = lSeriesColor
'         .ShowLine = True
'
'         .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'         .SeriesShapeSize = 1.5 '2
'         .SeriesShape = stTube 'stCircle
'         .SeriesShapeColor = lSeriesColor 'vbRed
'      End With
'
''      oSurveySeries.SeriesShapeSize = 1 '1.5 '2
''      oSurveySeries.SeriesShape = stLine 'Circle
''      oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
''
''      'If chkShowPoints.Value = vbChecked Then
''      If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''         oSurveySeries.ShowInLegend = False
''      End If
''   'End If
''
''   'Survey Points
''   'If chkShowPoints.Value = vbChecked Then
''   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''      oSurveyPoint.SeriesShapeSize = 1.5 '2
''      oSurveyPoint.SeriesShape = stTube 'Circle
''      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
''   End If
'
'   'Interpolated Points (Curve Fitting)
''   Set oCurvePoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
''   oCurvePoints.SeriesShapeSize = 1 '.5 '2 '1.5 '2
''   oCurvePoints.SeriesShape = stLine
''   oCurvePoints.SeriesShapeColor = vbMagenta '&H8000&        'vbGreen
'
'   'nSeries = 0
'   'Set oRS = New ADODB.Recordset
'   'oRS.Open adoDataCon.Recordset.Clone
'   oRS.MoveFirst
'
'   Set oPointAbove = New cSurveyPoint
'
'   sThisSurveyID = ""
'
'   With oPointAbove
'      .MeasuredDepth = oRS.Fields("Survey_Depth").Value
'      .Inclination = oRS.Fields("Inclination").Value
'      .Azimuth = oRS.Fields("Azimuth").Value
'      If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'         .BuildRate = oRS.Fields("Build_Rate").Value
'      End If
'      If Not IsNull(oRS.Fields("DLS").Value) Then
'         .DogLegSeverity = oRS.Fields("DLS").Value
'      End If
'      If Not IsNull(oRS.Fields("UTM_X").Value) Then
'         .Easting = oRS.Fields("UTM_X").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_X").Value) Then
'         .EastWest = oRS.Fields("Local_X").Value
'      End If
'      If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'         .Northing = oRS.Fields("UTM_Y").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_Y").Value) Then
'         .NorthSouth = oRS.Fields("Local_Y").Value
'      End If
'      If Not IsNull(oRS.Fields("TVDRT").Value) Then
'         .TrueVerticalDepth = oRS.Fields("TVDRT").Value
'      End If
'      If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'         .TurnRate = oRS.Fields("Walk_Rate").Value
'      End If
'      If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'         .VerticalSection = oRS.Fields("Vert_Section").Value
'      End If
'   End With
'
'   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
'
'   'PDSISCALC.globals.DogLegDistance = 30 '100
'   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
'   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
'   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value) ' 88.6 '72.06
'   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.Fields("CL_for_DogLeg").Value)
'
'   PDSISCALC.globals.DogLegUnit = 0       'm
'   If oCU.Label <> "m" Then
'      PDSISCALC.globals.DogLegUnit = 1    'ft
'      PDSISCALC.globals.DogLegDistance = 100
'   Else
'      PDSISCALC.globals.DogLegDistance = 30
'   End If
'
'   dblLastMD = oRS.Fields("Survey_Depth").Value
'   Do While Not oRS.EOF
'      dblNextMD = oRS.Fields("Survey_Depth").Value
'
'      If chkCurve.Value = vbChecked Then
'
'         Set oPointBelow = New cSurveyPoint
'         With oPointBelow
'            .MeasuredDepth = oRS.Fields("Survey_Depth").Value
'            .Inclination = oRS.Fields("Inclination").Value
'            .Azimuth = oRS.Fields("Azimuth").Value
'            If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'               .BuildRate = oRS.Fields("Build_Rate").Value
'            End If
'            If Not IsNull(oRS.Fields("DLS").Value) Then
'               .DogLegSeverity = oRS.Fields("DLS").Value
'            End If
'            If Not IsNull(oRS.Fields("UTM_X").Value) Then
'               .Easting = oRS.Fields("UTM_X").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_X").Value) Then
'               .EastWest = oRS.Fields("Local_X").Value
'            End If
'            If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'               .Northing = oRS.Fields("UTM_Y").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_Y").Value) Then
'               .NorthSouth = oRS.Fields("Local_Y").Value
'            End If
'            If Not IsNull(oRS.Fields("TVDRT").Value) Then
'               .TrueVerticalDepth = oRS.Fields("TVDRT").Value
'            End If
'            If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'               .TurnRate = oRS.Fields("Walk_Rate").Value
'            End If
'            If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'               .VerticalSection = oRS.Fields("Vert_Section").Value
'            End If
'         End With
'
'         If dblNextMD - dblLastMD > 30 Then
'            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
'               Set oPointNew = New cSurveyPoint
'               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
'                  sX = oPointNew.VerticalSection
'                  sY = oPointNew.TrueVerticalDepth
'                  'oCurvePoints.SeriesPoints.Add sX, sY
'                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
'               End If
'            Next
'         End If
'      End If   'If chkCurve.Value = vbChecked Then
'
'      If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'         oSurveyHdr.MoveFirst
'         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'         If sThisSurveyID <> "" Then
'
'            Select Case lSeriesColor
'               Case vbRed: lSeriesColor = vbBlue
'               Case vbBlue: lSeriesColor = vbMagenta
'               Case vbMagenta: lSeriesColor = vbGreen
'               Case vbGreen: lSeriesColor = vbCyan
'               Case vbCyan: lSeriesColor = vbBlack
'               Case vbBlack: lSeriesColor = vbRed
'            End Select
'
'            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'            With oSurveySeries
'               .LineSize = 1
'               .LineStyle = vbSolid
'               .LineColor = lSeriesColor
'               .ShowLine = True
'
'               .ShowMarkers = (tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed)
'               .SeriesShapeSize = 1.5 '2
'               .SeriesShape = stTube 'stCircle
'               .SeriesShapeColor = lSeriesColor 'vbRed
'            End With
''            oSurveySeries.SeriesShapeSize = 1 '1.5 '2
''            oSurveySeries.SeriesShape = stLine 'Circle
''            oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveySeries.ShowInLegend = False
''            End If
''
''            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''
''               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
''               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
''               oSurveyPoint.SeriesShapeSize = 1.5 '2
''               oSurveyPoint.SeriesShape = stTube 'Circle
''               'oSurveyPoint.SeriesShapeColor = vbRed
''               oSurveyPoint.SeriesShapeColor = lSeriesColor
''            End If
'         End If
'         sThisSurveyID = oRS.Fields("Dir_Survey_ID").Value
'
'      End If
'
'      If Not IsNull(oRS.Fields("Azimuth").Value) And (Not IsNull(oRS.Fields("TVDRT").Value)) Then
'         'sX = oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
'         sX = oRS.Fields("Azimuth").Value
'         sY = oRS.Fields("TVDRT").Value
'         If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'            If oSurveyInterpPoints Is Nothing Then
'               'Interpolated Points
'               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value & " (Interpolations)", "")
'               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
'               oSurveyInterpPoints.SeriesShape = stCircle
'               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
'            End If
'            oSurveyInterpPoints.SeriesPoints.Add sX, sY
'         Else
'            'If chkCurve.Value = vbChecked Then
'
'               oSurveySeries.SeriesPoints.Add sX, sY     'Line
'            'End If
'            'If chkShowPoints.Value = vbChecked Then
''            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
''               oSurveyPoint.SeriesPoints.Add sX, sY
''            End If
'         End If
'      End If
'
'
'      dblLastMD = dblNextMD
'      Set oPointAbove = oPointBelow
'
'      oRS.MoveNext
'   Loop
'
'   StatusBar1.Panels("pnlXCorLabel").Text = "Azimuth (" & oCU.Label("Dir_Survey_Station", "Azimuth") & ")"
'   StatusBar1.Panels("pnlYCorLabel").Text = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   StatusBar1.Panels("pnlXCorData").Text = ""
'   StatusBar1.Panels("pnlYCorData").Text = ""
'
'
'   'Call ScaleSurveyGraph
'   GetAxisMinMax
'
'   PDSIGraph1.YAxis.Reverse = True
'   PDSIGraph1.YAxis.ShowScale = True
'   PDSIGraph1.XAxis.ShowGridlines = True
'   PDSIGraph1.YAxis.ShowGridlines = True
'   PDSIGraph1.XAxisLabel.Caption = "Azimuth (" & oCU.Label("Dir_Survey_Station", "Azimuth") & ")"
'   PDSIGraph1.YAxisLabel.Caption = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   PDSIGraph1.Visible = True
'
''   PDSIGraph1.Refresh
''   ScaleSurveyGraphUnitWithAspect
'   ScaleSurveyGraphUnit
'
''   chkFormations_Click
''   If Toolbar1.Buttons("btnFormations").Value = tbrPressed Then
''      GetFormationData
''   End If
'   PDSIGraph1.Refresh
'
'exit_sub:
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GraphTVD_v_Azimuth()"
'   Resume exit_sub
'Resume
'End Sub


'Private Sub GraphTVD_v_AzimuthXX()
'Dim oSurveySeries As PDSIGraphing.CSeries
'Dim oSurveyPoint As PDSIGraphing.CSeries
'Dim oSurveyInterpPoints As PDSIGraphing.CSeries
'Dim oCurvePoints As PDSIGraphing.CSeries
'
'Dim oPointAbove As cSurveyPoint
'Dim oPointBelow As cSurveyPoint
'Dim oPointNew As cSurveyPoint
'
''Dim oRS As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'Dim sSQL As String
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim dblLastMD As Double
'Dim dblNextMD As Double
'Dim dblCurveMD As Double
'Dim oSurveyHdr As ADODB.Recordset
'Dim sThisSurveyID As String
'Dim lSeriesColor As Long
'
'lSeriesColor = 0
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'
'   'chkFormations.Visible = True
'   'chkFormations.Enabled = True
'   tbrSurveyGraph.Buttons("btnFormations").Enabled = False
'
'   Set oSurveyHdr = New ADODB.Recordset
'   RWEB_Open
'   Set oRS = New ADODB.Recordset
'   sSQL = " SELECT *"
'   sSQL = sSQL & " FROM Dir_Survey_Station "
''   If sGraphSurveyID = "" Then
''      sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar("") 'sSurveyID)
''   Else
'      sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
''   End If
'   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
'   sSQL = sSQL & " ORDER BY Dir_Survey_ID,Survey_Depth"
'   oRS.Open sSQL, cnRweb
'   Set oRS.ActiveConnection = Nothing
'   oRS.MoveFirst
'
'   sSQL = "SELECT * FROM Dir_Survey_Hdr "
'   'sSQL = sSQL & " WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'   sSQL = sSQL & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
'   oSurveyHdr.Open sSQL, cnRweb
'   Set oSurveyHdr.ActiveConnection = Nothing
'   RWEB_Close
'   If oSurveyHdr.State = adStateOpen Then
'      If Not IsNull(oSurveyHdr.Fields("Vert_Sect_Plane").Value) Then
'         dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value)
'      End If
'   End If
'   lGraphType = 6
'
'   PDSIGraph1.InitGraph
'   Do While PDSIGraph1.Lines.Count > 0
'      PDSIGraph1.Lines.Remove 1
'   Loop
'   PDSIGraph1.EnableTracking = True
'
'   LoadGraphTitle
'
'   PDSIGraph1.GraphLegend.Visible = True
'   PDSIGraph1.GraphLegend.HAlign = hAlignRight
'   PDSIGraph1.GraphLegend.VAlign = vAlignTop
'
'   PDSIGraph1.ChartLabel.Caption = "True Vertical Depth vs Azimuth"
'   PDSIGraph1.ChartLabel.Font.Size = 10
'   PDSIGraph1.ChartLabel.Font.Bold = True
'
'   'Line
'   'If chkCurve.Value = vbChecked Then
'      'Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
'      Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'      oSurveySeries.SeriesShapeSize = 1 '1.5 '2
'      oSurveySeries.SeriesShape = stLine 'Circle
'      lSeriesColor = vbRed
'      oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
'
'      'If chkShowPoints.Value = vbChecked Then
'      If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'         oSurveySeries.ShowInLegend = False
'      End If
'   'End If
'
'   'Survey Points
'   'If chkShowPoints.Value = vbChecked Then
'   If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'      Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'      'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
'      oSurveyPoint.SeriesShapeSize = 1.5 '2
'      oSurveyPoint.SeriesShape = stTube 'Circle
'      oSurveyPoint.SeriesShapeColor = lSeriesColor 'vbRed
'   End If
'
'   'Interpolated Points (Curve Fitting)
''   Set oCurvePoints = PDSIGraph1.Series.Add("Difinitive Survey", "")
''   oCurvePoints.SeriesShapeSize = 1 '.5 '2 '1.5 '2
''   oCurvePoints.SeriesShape = stLine
''   oCurvePoints.SeriesShapeColor = vbMagenta '&H8000&        'vbGreen
'
'   'nSeries = 0
'   'Set oRS = New ADODB.Recordset
'   'oRS.Open adoDataCon.Recordset.Clone
'   oRS.MoveFirst
'
'   Set oPointAbove = New cSurveyPoint
'
'   sThisSurveyID = ""
'
'   With oPointAbove
'      .MeasuredDepth = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'      .Inclination = oCU.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
'      .Azimuth = oCU.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'      If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'         .BuildRate = oCU.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
'      End If
'      If Not IsNull(oRS.Fields("DLS").Value) Then
'         .DogLegSeverity = oCU.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
'      End If
'      If Not IsNull(oRS.Fields("UTM_X").Value) Then
'         .Easting = oRS.Fields("UTM_X").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_X").Value) Then
'         .EastWest = oCU.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
'      End If
'      If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'         .Northing = oRS.Fields("UTM_Y").Value
'      End If
'      If Not IsNull(oRS.Fields("Local_Y").Value) Then
'         .NorthSouth = oCU.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
'      End If
'      If Not IsNull(oRS.Fields("TVDRT").Value) Then
'         .TrueVerticalDepth = oCU.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
'      End If
'      If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'         .TurnRate = oCU.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
'      End If
'      If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'         .VerticalSection = oCU.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
'      End If
'   End With
'
'   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
'
'   'PDSISCALC.globals.DogLegDistance = 30 '100
'   'PDSISCALC.globals.DogLegUnit = 0 '1-feet
'   PDSISCALC.globals.SurveyMethod = 0   'Minimum Curvature
'   PDSISCALC.globals.VerticalSectionAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.Fields("Vert_Sect_Plane").Value) ' 88.6 '72.06
'   PDSISCALC.globals.DogLegDistance = oCU.getX("Dir_Survey_Hdr", "CL_for_DogLeg", oSurveyHdr.Fields("CL_for_DogLeg").Value)
'
'   PDSISCALC.globals.DogLegUnit = 0       'm
'   If oCU.Label <> "m" Then
'      PDSISCALC.globals.DogLegUnit = 1    'ft
'      PDSISCALC.globals.DogLegDistance = 100
'   Else
'      PDSISCALC.globals.DogLegDistance = 30
'   End If
'
'   dblLastMD = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'   Do While Not oRS.EOF
'      dblNextMD = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'
'      If chkCurve.Value = vbChecked Then
'
'         Set oPointBelow = New cSurveyPoint
'         With oPointBelow
'            .MeasuredDepth = oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'            .Inclination = oCU.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
'            .Azimuth = oCU.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'            If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'               .BuildRate = oCU.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
'            End If
'            If Not IsNull(oRS.Fields("DLS").Value) Then
'               .DogLegSeverity = oCU.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
'            End If
'            If Not IsNull(oRS.Fields("UTM_X").Value) Then
'               .Easting = oRS.Fields("UTM_X").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_X").Value) Then
'               .EastWest = oCU.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
'            End If
'            If Not IsNull(oRS.Fields("UTM_Y").Value) Then
'               .Northing = oRS.Fields("UTM_Y").Value
'            End If
'            If Not IsNull(oRS.Fields("Local_Y").Value) Then
'               .NorthSouth = oCU.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
'            End If
'            If Not IsNull(oRS.Fields("TVDRT").Value) Then
'               .TrueVerticalDepth = oCU.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
'            End If
'            If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'               .TurnRate = oCU.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
'            End If
'            If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'               .VerticalSection = oCU.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
'            End If
'         End With
'
'         If dblNextMD - dblLastMD > 30 Then
'            For dblCurveMD = (dblLastMD + 30) To dblNextMD Step 30
'               Set oPointNew = New cSurveyPoint
'               If Interpolate(dblCurveMD, 0, oPointAbove, oPointBelow, oPointNew) = 0 Then
'                  sX = oPointNew.VerticalSection
'                  sY = oPointNew.TrueVerticalDepth
'                  'oCurvePoints.SeriesPoints.Add sX, sY
'                  oSurveySeries.SeriesPoints.Add sX, sY     'Line
'               End If
'            Next
'         End If
'      End If   'If chkCurve.Value = vbChecked Then
'
'      If sThisSurveyID <> oRS.Fields("Dir_Survey_ID").Value Then
'         oSurveyHdr.Find "Dir_Survey_ID=" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
'         If sThisSurveyID <> "" Then
'
'            Select Case lSeriesColor
'               Case vbRed: lSeriesColor = vbBlue
'               Case vbBlue: lSeriesColor = vbMagenta
'               Case vbMagenta: lSeriesColor = vbGreen
'               Case vbGreen: lSeriesColor = vbCyan
'               Case vbCyan: lSeriesColor = vbBlack
'               Case vbBlack: lSeriesColor = vbRed
'            End Select
'
'            Set oSurveySeries = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'            oSurveySeries.SeriesShapeSize = 1 '1.5 '2
'            oSurveySeries.SeriesShape = stLine 'Circle
'            oSurveySeries.SeriesShapeColor = lSeriesColor  'Blue
'            'If chkShowPoints.Value = vbChecked Then
'            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'               oSurveySeries.ShowInLegend = False
'            End If
'
'            'If chkShowPoints.Value = vbChecked Then
'            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'
'               'Set oSurveyPoint = PDSIGraph1.Series.Add("Difinitive Survey", "")
'               Set oSurveyPoint = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value, "")
'               oSurveyPoint.SeriesShapeSize = 1.5 '2
'               oSurveyPoint.SeriesShape = stTube 'Circle
'               'oSurveyPoint.SeriesShapeColor = vbRed
'               oSurveyPoint.SeriesShapeColor = lSeriesColor
'            End If
'         End If
'         sThisSurveyID = oRS.Fields("Dir_Survey_ID").Value
'
'      End If
'
'      If Not IsNull(oRS.Fields("Azimuth").Value) And (Not IsNull(oRS.Fields("TVDRT").Value)) Then
'         'sX = oCU.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").Value)
'         sX = oCU.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'         sY = oCU.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
'         If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'            If oSurveyInterpPoints Is Nothing Then
'               'Interpolated Points
'               Set oSurveyInterpPoints = PDSIGraph1.Series.Add(oSurveyHdr.Fields("Survey_Name").Value & " (Interpolations)", "")
'               oSurveyInterpPoints.SeriesShapeSize = 1.5 '2 '1.5 '2
'               oSurveyInterpPoints.SeriesShape = stCircle
'               oSurveyInterpPoints.SeriesShapeColor = &H8000&        'vbGreen
'            End If
'            oSurveyInterpPoints.SeriesPoints.Add sX, sY
'         Else
'            'If chkCurve.Value = vbChecked Then
'
'               oSurveySeries.SeriesPoints.Add sX, sY     'Line
'            'End If
'            'If chkShowPoints.Value = vbChecked Then
'            If tbrSurveyGraph.Buttons("btnPoints").Value = tbrPressed Then
'               oSurveyPoint.SeriesPoints.Add sX, sY
'            End If
'         End If
'      End If
'
'
'      dblLastMD = dblNextMD
'      Set oPointAbove = oPointBelow
'
'      oRS.MoveNext
'   Loop
'
'   StatusBar1.Panels("pnlXCorLabel").Text = "Azimuth (" & oCU.Label("Dir_Survey_Station", "Azimuth") & ")"
'   StatusBar1.Panels("pnlYCorLabel").Text = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   StatusBar1.Panels("pnlXCorData").Text = ""
'   StatusBar1.Panels("pnlYCorData").Text = ""
'
'
'   Call ScaleSurveyGraph
'
'   PDSIGraph1.YAxis.Reverse = True
'   PDSIGraph1.YAxis.ShowScale = True
'   PDSIGraph1.XAxis.ShowGridlines = True
'   PDSIGraph1.YAxis.ShowGridlines = True
'   PDSIGraph1.XAxisLabel.Caption = "Azimuth (" & oCU.Label("Dir_Survey_Station", "Azimuth") & ")"
'   PDSIGraph1.YAxisLabel.Caption = "TVDRT (" & oCU.Label("Dir_Survey_Station", "TVDRT") & ")"
'   PDSIGraph1.Visible = True
'
'   PDSIGraph1.Refresh
''   ScaleSurveyGraphUnitWithAspect
''   ScaleSurveyGraphUnit
'
''   chkFormations_Click
''   If Toolbar1.Buttons("btnFormations").Value = tbrPressed Then
''      GetFormationData
''   End If
''   PDSIGraph1.Refresh
'
'exit_sub:
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GraphTVD_v_Azimuth()"
'   Resume exit_sub
'Resume
'End Sub



Private Sub GraphRecordSet()
Dim oSurveySeries As PDSIGraphing.CSeries
Dim oSurveyPoint As PDSIGraphing.CSeries
Dim oSurveyInterpPoints As PDSIGraphing.CSeries
Dim oCurvePoints As PDSIGraphing.CSeries

Dim oPointAbove As cSurveyPoint
Dim oPointBelow As cSurveyPoint
Dim oPointNew As cSurveyPoint

'Dim oRS As ADODB.Recordset
Dim sY As Double, sX As Double
Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
Dim sSql As String
Dim szRunDesc As String
Dim lVar As Long
Dim sSelectSQL As String
Dim dblLastMD As Double
Dim dblNextMD As Double
Dim dblCurveMD As Double
Dim sThisSurveyID As String
Dim lSeriesColor As Long

lSeriesColor = 0

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oSurveyHdr = New ADODB.Recordset
   RWEB_Open
   Set ors = New ADODB.Recordset
   sSql = " SELECT *"
   sSql = sSql & " FROM Dir_Survey_Station "
'   If sGraphSurveyID = "" Then
'      sSQL = sSQL & " WHERE Dir_Survey_ID = " & SqlChar("") 'sSurveyID)
'   Else
      sSql = sSql & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
'   End If
   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
   sSql = sSql & " ORDER BY Dir_Survey_ID,Survey_Depth"
   ors.open sSql, cnRweb, adOpenDynamic, adLockOptimistic, adCmdText
   Set ors.ActiveConnection = Nothing
   ors.MoveFirst
   
   sSql = "SELECT * FROM Dir_Survey_Hdr "
   'sSQL = sSQL & " WHERE Dir_Survey_ID =" & SqlChar(oRS.Fields("Dir_Survey_ID").Value)
   sSql = sSql & " WHERE Dir_Survey_ID in (" & sGraphSurveyID & ")"
   oSurveyHdr.open sSql, cnRweb
   Set oSurveyHdr.ActiveConnection = Nothing
   RWEB_Close
   If oSurveyHdr.State = adStateOpen Then
      If Not IsNull(oSurveyHdr.fields("Vert_Sect_Plane").value) Then
         dblVertSectAzimuth = oCU.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.fields("Vert_Sect_Plane").value)
      End If
   End If
   
   If Not ors.EOF Then
      With ors
         .MoveFirst
         Do While Not .EOF
            .fields("Survey_Depth").value = oCU.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth").value)
            .MoveNext
         Loop
         
         .MoveFirst
         Do While Not .EOF
            .fields("Inclination").value = oCU.getX("Dir_Survey_Station", "Inclination", .fields("Inclination").value)
            .MoveNext
         Loop
         
         .MoveFirst
         Do While Not .EOF
            .fields("Azimuth").value = oCU.getX("Dir_Survey_Station", "Azimuth", .fields("Azimuth").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("TVDRT").value = oCU.getX("Dir_Survey_Station", "TVDRT", .fields("TVDRT").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("TVDSS").value = oCU.getX("Dir_Survey_Station", "TVDSS", .fields("TVDSS").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("Local_Y").value = oCU.getX("Dir_Survey_Station", "Local_Y", .fields("Local_Y").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("Local_X").value = oCU.getX("Dir_Survey_Station", "Local_X", .fields("Local_X").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("Build_Rate").value = oCU.getX("Dir_Survey_Station", "Build_Rate", .fields("Build_Rate").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("Walk_Rate").value = oCU.getX("Dir_Survey_Station", "Walk_Rate", .fields("Walk_Rate").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("DLS").value = oCU.getX("Dir_Survey_Station", "DLS", .fields("DLS").value)
            .MoveNext
         Loop
      
         .MoveFirst
         Do While Not .EOF
            .fields("Vert_Section").value = oCU.getX("Dir_Survey_Station", "Vert_Section", .fields("Vert_Section").value)
            .MoveNext
         Loop
         
      End With
   End If
   
exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GraphRecordSet()"
   Resume exit_sub
Resume
End Sub


Private Function SurveyPointFromRS(ByVal ors As ADODB.Recordset) As cSurveyPoint
Dim oTmpPoint As cSurveyPoint

   On Error GoTo err_handler
   
   Set oTmpPoint = New cSurveyPoint
   With oTmpPoint
      .MeasuredDepth = ors.fields("Survey_Depth").value 'oCU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
      .Inclination = ors.fields("Inclination").value 'oCU.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
      .Azimuth = ors.fields("Azimuth").value 'oCU.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
      If Not IsNull(ors.fields("Build_Rate").value) Then
         .BuildRate = ors.fields("Build_Rate").value 'oCU.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
      End If
      If Not IsNull(ors.fields("DLS").value) Then
         .DogLegSeverity = ors.fields("DLS").value 'oCU.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
      End If
      If Not IsNull(ors.fields("UTM_X").value) Then
         .Easting = ors.fields("UTM_X").value
      End If
      If Not IsNull(ors.fields("Local_X").value) Then
         .EastWest = ors.fields("Local_X").value 'oCU.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
      End If
      If Not IsNull(ors.fields("UTM_Y").value) Then
         .Northing = ors.fields("UTM_Y").value
      End If
      If Not IsNull(ors.fields("Local_Y").value) Then
         .NorthSouth = ors.fields("Local_Y").value 'oCU.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
      End If
      If Not IsNull(ors.fields("TVDRT").value) Then
         .TrueVerticalDepth = ors.fields("TVDRT").value 'oCU.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
      End If
      If Not IsNull(ors.fields("Walk_Rate").value) Then
         .TurnRate = ors.fields("Walk_Rate").value 'oCU.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
      End If
      If Not IsNull(ors.fields("Vert_Section").value) Then
         .VerticalSection = ors.fields("Vert_Section").value 'oCU.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
      End If
   End With
   Set SurveyPointFromRS = oTmpPoint

exit_function:
   Exit Function
   
err_handler:
   Set SurveyPointFromRS = Nothing
   Resume exit_function
End Function

Private Sub PDSIGraph1_ZoomScaleChanged()
   
   bUnzoomed = False
   
   With PDSIGraph1
      .XAxis.min = .ZoomXAxis.min
      .XAxis.Max = .ZoomXAxis.Max
      .XAxis.unit = .ZoomXAxis.unit
      .XAxis.MinorUnit = .ZoomXAxis.MinorUnit
      
      .YAxis.min = .ZoomYAxis.min
      .YAxis.Max = .ZoomYAxis.Max
      .YAxis.unit = .ZoomYAxis.unit
      .YAxis.MinorUnit = .ZoomYAxis.MinorUnit
      
      l_SngMinX = .XAxis.min
      l_SngMaxX = .XAxis.Max
      l_SngMinY = .YAxis.min
      l_SngMaxY = .YAxis.Max

      chkLockAspect.value = vbUnchecked
      
      If lGraphType = 1 Or lGraphType = 2 Or lGraphType = 3 Then 'TVD,X/Y,North/East
         
         If chkLockAspect.value = vbChecked And (chkLockAspect.Enabled = True) Then
            'Call ScaleSurveyGraph
            '.Refresh
            bAutoScale = True
            Call ScaleSurveyGraphUnitWithAspect
            Call ScaleSurveyGraphUnit
            '.Refresh
         End If
      End If
      
      Call ScaleSurveyGraphUnit
      
      .Refresh
      
   End With
End Sub

Private Sub tbrSurveyGraph_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim oSeries As PDSIGraphing.CSeries

         
   DoEvents
   
   Select Case Button.Key
      Case "btnSurvey"
         cmdSurveys_Click
         
      Case "btnFormations"
         If Button.value = tbrPressed Then
            Button.Image = "imgFormationsOn"
            DoEvents
            Screen.MousePointer = vbHourglass
            GetFormationData
            Screen.MousePointer = vbDefault
         Else
            Button.Image = "imgFormationsOff"
            DoEvents
            Do While PDSIGraph1.Lines.Count > 0
            'Do While PDSIGraph1.Trends.Count > 0
            '   PDSIGraph1.Trends.Remove 1
               PDSIGraph1.Lines.Remove 1
            Loop
            PDSIGraph1.Refresh
         End If
      
      Case "btnPoints"
         If Button.value = tbrPressed Then
            Button.Image = "imgPointsOn"
            DoEvents
         Else
            Button.Image = "imgPointsOff"
            DoEvents
         End If
         
         For Each oSeries In PDSIGraph1.Series
            If Button.value = tbrPressed Then
               oSeries.ShowMarkers = True
            Else
               If InStr(1, oSeries.SeriesLabel, "Interpolations") = 0 Then
                  oSeries.ShowMarkers = False
               End If
            End If
         Next
         PDSIGraph1.Refresh
         
'         Select Case lGraphType
'            Case 1: GraphTVD
'            Case 2: GraphXY
'            Case 3: GraphEastingNorthing
'            Case 4: GraphTVD_v_DLS
'            Case 5: GraphTVD_v_Inclination
'            Case 6: GraphTVD_v_Azimuth
'         End Select
         
      Case "btnZoomIn":
         PDSIGraph1.SelectZoomTool
         bAutoScale = False

      Case "btnZoomOut":
         bAutoScale = True
         bUnzoomed = True

         'ScaleSurveyGraph
         
         Select Case lGraphType
            Case 1:  'TVD
               ScaleSurveyGraph
               'ScaleSurveyGraphUnitWithAspect
               'ScaleSurveyGraphUnit
               
               If bUnzoomedLockState = True Then
                  chkLockAspect.value = vbChecked
                  ScaleSurveyGraphUnitWithAspect
                  ScaleSurveyGraphUnit
               Else
                  chkLockAspect.value = vbUnchecked
                  ScaleSurveyGraphUnit
               End If
               
            Case 6, 9: 'TVD_v_Azimuth
               GetAxisMinMax
               ScaleSurveyGraphUnit
            Case 4, 7: 'TVD_v_DLS , MD_v_DLS
               GetAxisMinMax
               If PDSIGraph1.XAxis.Max < 20.01 Then
                  PDSIGraph1.XAxis.Max = 20.01
               End If
               ScaleSurveyGraphUnit
            Case 5, 8: 'TVD_v_Inclination
               GetAxisMinMax
               ScaleSurveyGraphUnit
            Case 2:  'XY
               GetAxisMinMax
               'ScaleSurveyGraphUnitWithAspect
               'ScaleSurveyGraphUnit
               If bUnzoomedLockState = True Then
                  chkLockAspect.value = vbChecked
                  ScaleSurveyGraphUnitWithAspect
                  ScaleSurveyGraphUnit
               Else
                  chkLockAspect.value = vbUnchecked
                  ScaleSurveyGraphUnit
               End If
            
            Case 3:  'EastingNorthing
               GetAxisMinMax
               'ScaleSurveyGraphUnitWithAspect
               'ScaleSurveyGraphUnit
               If bUnzoomedLockState = True Then
                  chkLockAspect.value = vbChecked
                  ScaleSurveyGraphUnitWithAspect
                  ScaleSurveyGraphUnit
               Else
                  chkLockAspect.value = vbUnchecked
                  ScaleSurveyGraphUnit
               End If
            
            Case Else
               'ScaleSurveyGraphUnit
         End Select
         
         PDSIGraph1.XAxis.MinorUnit = 0
         PDSIGraph1.YAxis.MinorUnit = 0
         PDSIGraph1.Refresh
   
   End Select

   Screen.MousePointer = vbDefault

End Sub

Private Sub tbrSurveyGraph_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
   
   bAutoScale = True

   bUnzoomedLockState = True
   bUnzoomed = True
   
   Select Case ButtonMenu.Key
      Case "btnGraphTypeTVD"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 1 'GraphTVD
      Case "btnGraphTypeXY"
         DrawGraph 2 'GraphXY
      Case "btnGraphTypeNorthingEasting"
         DrawGraph 3 'GraphEastingNorthing
   
      Case "btnGraphTypeTVD_DLS"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 4  'Depth_v_DLS True
      Case "btnGraphTypeTVD_Inclination"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 5 'TVD_v_Inclination
      Case "btnGraphTypeTVD_Azimuth"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 6 'TVD_v_Azimuth
   
      Case "btnGraphTypeMD_DLS"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 7 'Depth_v_DLS False
      Case "btnGraphTypeMD_Inclination"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 8 'TVD_v_Inclination
      Case "btnGraphTypeMD_Azimuth"
'-------------------------------------------------------------------------------
'  Add by Erwin , 24 September 2014  -
'  Base on request at Workshop , 21 Sep 2014
'ER-20140924-4.  When user change report type, set button Formation to unpressed
'-------------------------------------------------------------------------------
         tbrSurveyGraph.Buttons(6).value = tbrUnpressed
         tbrSurveyGraph.Buttons(6).Image = "imgFormationsOff"
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
         DrawGraph 9 'TVD_v_Azimuth
   
   End Select
End Sub

Private Sub tbrSurveyGraph_DblClick()
Dim oSeries As CSeries
Dim oSeriesPt As CSeries
Dim lVar As Long
Dim sngRad As Double
Dim xVar As Double
Dim yVar As Double
Dim xOffset As Double
Dim yOffset As Double

Dim pi As Double
Dim degRad As Double

Exit Sub

pi = 4# * Atn(1#)
degRad = pi / 180

      
      'ReleaseObject oSeries
      
      
   
   Set oSeries = PDSIGraph1.Series.Add("", "")
   oSeries.ShowInLegend = False
   oSeries.ShowLine = False 'True
   oSeries.LineSize = 1
   
   oSeries.SeriesShape = stCircle
   oSeries.ShowMarkers = True 'False 'True
   oSeries.SeriesShapeSize = 0
      
   xOffset = 1000 '800
   yOffset = 1000 '2700
   sngRad = 50
      
   'Build a circle
'   For lVar = 1 To 361 '2 Step 10
'      'xVar = 800 + (Cos((90 - lVar) * pi / 180) * sngRad)
'      'yVar = 2700 + (Cos(lVar * pi / 180) * sngRad)
'
'      'multiply degrees by pi/180
'      xVar = xOffset + (sngRad * Cos(lVar * degRad))       'x = r * Cos(theta)
'      yVar = yOffset + (sngRad * Sin(lVar * degRad))      'y = r * Sin(theta)
'
'      oSeries.SeriesPoints.Add xVar, yVar
'   Next


   'Build an ellipse
'''''''''''''''''''''
'gred_ellipse (cx, cy, radius_x, radius_y, line_width, pw, pattern_pr)
'int      cx, cy;
'int      radius_x, radius_y;
'int   line_width;
'struct pixwin   *pw;
'struct pixrect   *pattern_pr;
'{
'    struct pixrect  *pr;
'    int   inner_radius_x;
'    int   inner_radius_y;
'    int   outer_radius_x;
'    int   outer_radius_y;
'
'/*******************************************************************/
'/* Calculate the inner, outer radiuses of the ellipse              */
'/*******************************************************************/
'    /* if one pixel wide, radiuses are same */
'    if (line_width < 2)
'    {
' inner_radius_x = outer_radius_x = radius_x;
' inner_radius_y = outer_radius_y = radius_y;
'    }
'    Else
'    {
' outer_radius_x = radius_x + (line_width >> 1);
' outer_radius_y = radius_y + (line_width >> 1);
' inner_radius_x = outer_radius_x - line_width + 1;
' inner_radius_y = outer_radius_y - line_width + 1;
'    }
'
'/*******************************************************************/
'/* Create a pixrect to build the ellipse in.                       */
'/*******************************************************************/
'    pr = mem_create ((outer_radius_x << 1) + 1, (outer_radius_y << 1) + 1, 1);
'    /* now clear it */
'    pr_rop (pr, 0, 0, pr -> pr_size.x, pr -> pr_size.y,
'  PIX_CLR, (struct pixrect *) 0, 0, 0);
'
'/*******************************************************************/
'/* If the inner_radius > 0 then outline the inner edge.            */
'/* Then if the outer radius of the ellipse is > than the inner     */
'/* radius, call the fill ellipse routine with the outer radius.    */
'/*******************************************************************/
'    if ((inner_radius_x > 0)
'         && (inner_radius_y > 0))
'        outline_ellipse (pr, outer_radius_x, outer_radius_y,
'  inner_radius_x, inner_radius_y);
'
'    if (line_width >=  2)
' fill_ellipse(pr, outer_radius_x, outer_radius_y,
'  outer_radius_x, outer_radius_y);
'
'/*******************************************************************/
'/* Now write the ellipse out to the window.                        */
'/*******************************************************************/
'    inner_radius_x = inner_radius_y = 0; /* normal source offset */
'    if ((cx -= outer_radius_x) < 0) /* ellipse extends beyond left edge? */
'    {
' inner_radius_x = -cx;
' cx = 0;
'    }
'    if ((cy -= outer_radius_y) < 0) /* above top edge? */
'    {
'     inner_radius_y = -cy;
' cy = 0;
'    }
'
'    if (pattern_pr == NULL)
'        pw_write (pw, cx, cy, pr->pr_size.x-inner_radius_x, pr->pr_size.y-inner_radius_y,
'     PIX_SRC ^ PIX_DST, pr, inner_radius_x, inner_radius_y);
'    Else
' pw_stencil (pw, cx, cy, pr -> pr_size.x, pr -> pr_size.y,
'     PIX_SRC, pr, inner_radius_x, inner_radius_y, pattern_pr, 0, 0);
'
'    pr_destroy (pr);
'}
 

'/* draw ellipse incrementally */
'Static outline_ellipse(pr, center_x, center_y, rx, ry)
Dim center_x As Double
Dim center_y As Double
Dim rx As Double
Dim ry As Double

center_x = xOffset
center_y = yOffset
rx = sngRad '* 2
ry = sngRad

'struct pixrect *pr;
'{
 '/* intermediate terms to speed up loop */
 'long t1 = rx*rx, t2 = t1<<1, t3 = t2<<1;
Dim t1 As Double, t2 As Double, t3 As Double
Dim t4 As Double, t5 As Double, t6 As Double
Dim t7 As Double, t8 As Double, t9 As Double
Dim D1 As Double
Dim D2 As Double
Dim X As Double, Y As Double

 t1 = rx * rx
 t2 = t1 * 2
 t3 = t2 * 2
 
 'long t4 = ry*ry, t5 = t4<<1, t6 = t5<<1;
 t4 = ry * ry
 t5 = t4 * 2
 t6 = t6 * 2
 
 'long t7 = rx*t5, t8 = t7<<1, t9 = 0L;
 t7 = rx * t5
 t8 = t7 * 2
 t9 = 0
 
 'long d1 = t2 - t7 + (t4>>1); /* error terms */
 D1 = t2 - t7 + (t4 / 2)
 
 'long d2 = (t1>>1) - t8 + t5;
 D2 = (t1 / 2) - t8 + t5
 
 'register int x = rx, y = 0; /* ellipse points */
 X = rx
 Y = 0
 
 'while (d2 < 0)   /* til slope = -1 */
 '{
 Do While (D2 < 0)
  '/* draw 4 points using symmetry */
      'pr_put (pr, center_x + x, center_y + y, 1);
      oSeries.SeriesPoints.Add center_x + X, center_y + Y
      'pr_put (pr, center_x + x, center_y - y, 1);
      oSeries.SeriesPoints.Add center_x + X, center_y - Y
      'pr_put (pr, center_x - x, center_y + y, 1);
      oSeries.SeriesPoints.Add center_x - X, center_y + Y
      'pr_put (pr, center_x - x, center_y - y, 1);
      oSeries.SeriesPoints.Add center_x - X, center_y - Y
 
  'y++;  /* always move up here */
  Y = Y + 1
  't9 += t3;
  t9 = t9 + t3
  
  If (D1 < 0) Then 'if (d1 < 0) /* move straight up */
  '{
   D1 = D1 + t9 + t2 'd1 += t9 + t2;
   D2 = D2 + t9 'd2 += t9;
  '}
  Else  '/* move up and left */
  '{
   X = X - 1 'x--;
   t8 = t8 - t6 't8 -= t6;
   D1 = D1 + t9 + t2 - t8 'd1 += t9 + t2 - t8;
   D2 = D2 + t9 + t5 - t8 'd2 += t9 + t5 - t8;
  End If '}
 '}
 Loop
 
 'do     /* rest of top right quadrant */
 Do
 '{
  '/* draw 4 points using symmetry */
      'pr_put (pr, center_x + x, center_y + y, 1);
      oSeries.SeriesPoints.Add center_x + X, center_y + Y
      'pr_put (pr, center_x + x, center_y - y, 1);
      oSeries.SeriesPoints.Add center_x + X, center_y - Y
      'pr_put (pr, center_x - x, center_y + y, 1);
      oSeries.SeriesPoints.Add center_x - X, center_y + Y
      'pr_put (pr, center_x - x, center_y - y, 1);
      oSeries.SeriesPoints.Add center_x - X, center_y - Y

  X = X - 1 'x--;  /* always move left here */
   
  t8 = t8 - t6 't8 -= t6;
   
  If (D2 < 0) Then 'if (d2 < 0) /* move up and left */
  '{
   Y = Y + 1 'y++;
   t9 = t9 + t3 't9 += t3;
   D2 = D2 + t9 + t5 - t8 'd2 += t9 + t5 - t8;
  '}
  Else  '/* move straight left */
   D2 = D2 + t5 - t8 'd2 += t5 - t8;
  End If
 Loop While (X > 0) '} while (x>=0);
'}
 

'Static fill_ellipse(pr, center_x, center_y, rx, ry)
'struct pixrect *pr;
'int    center_x, center_y;
'int    rx, ry;
'{
' long t1 = rx*rx, t2 = t1<<1, t3 = t2<<1;
' long t4 = ry*ry, t5 = t4<<1, t6 = t5<<1;
' long t7 = rx*t5, t8 = t7<<1, t9 = 0;
' long d1 = t2 - t7 + (t4>>1); /* error terms */
' long d2 = (t1>>1) - t8 + t5;
' register int x = rx, y = 0; /* ellipse points */
'        register int t;   /* used in fill operation */
' int wid;   /* width of fill */
'
' while (d2 < 0)   /* til slope = -1 */
' {
'   /* fill in leftward to inner ellipse */
'      for (t=x; (!pr_get(pr, center_x+t, center_y+y)) && t; t--);
'  wid = x - t + 1;
'  pr_rop (pr, center_x+t, center_y+y, wid, 1,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'  pr_rop (pr, center_x-x, center_y+y, wid, 1,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'  pr_rop (pr, center_x+t, center_y-y, wid, 1,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'  pr_rop (pr, center_x-x, center_y-y, wid, 1,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'
'  y++;  /* always move up here */
'  t9 += t3;
'  if (d1 < 0) /* move straight up */
'  {
'   d1 += t9 + t2;
'   d2 += t9;
'  }
'  else  /* move up and left */
'  {
'   x--;
'   t8 -= t6;
'   d1 += t9 + t2 - t8;
'   d2 += t9 + t5 - t8;
'  }
' }
'
' do     /* rest of top right quadrant */
' {
'  /* fill in downward to inner ellipse */
'      for (t=y; (!pr_get(pr, center_x+x, center_y+t)) && t; t--);
'  wid = y - t + 1;
'  pr_rop (pr, center_x+x, center_y+t, 1, wid,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'  pr_rop (pr, center_x+x, center_y-y, 1, wid,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'  pr_rop (pr, center_x-x, center_y+t, 1, wid,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'  pr_rop (pr, center_x-x, center_y-y, 1, wid,
'   PIX_SET | PIX_DONTCLIP, NULL, 0, 0);
'
'  x--;  /* always move left here */
'  t8 -= t6;
'  if (d2 < 0) /* move up and left */
'  {
'   y++;
'   t9 += t3;
'   d2 += t9 + t5 - t8;
'  }
'  else  /* move straight left */
'  {
'   d2 += t5 - t8;
'  }
' } while (x>=0);
'}

'''''''''''''''''''''

   Set oSeriesPt = PDSIGraph1.Series.Add("", "")
   oSeriesPt.ShowLine = False
   oSeriesPt.ShowMarkers = True
   oSeriesPt.SeriesShape = stBox
   oSeriesPt.ShowMarkers = True
   oSeriesPt.SeriesShapeSize = 2

   oSeriesPt.SeriesPoints.Add 800, 2700
  
  oSeriesPt.ShowInLegend = False

   PDSIGraph1.Refresh
End Sub

