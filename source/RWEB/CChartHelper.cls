VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CChartHelper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'YFC 20260209
#If False Then
   Dim Fields
   Dim VAlign
   Dim value
   Dim Filter
#End If

Public IsWirelinePressure As Boolean
Public CustomCaption As String
Public AllowDefinitiveDefinition As Boolean
 
Public Sub SaveView(Form As Form, lCurrentLoggingRun As String, m_CurViewID As String, FormName As String, m_DataHasChanged As Boolean, _
  m_UserIDCreated As String, m_GotProperties As Boolean, m_Description As String, m_Definitive As Boolean, _
  m_GroupSeries As Integer, sStatusFilter As String, graMainChart As PDSIGraphing.PDSIGraph, cu As PDSIUOM.UOM, _
  m_DateCreated As String, m_UserCreated As String, m_DateModified As String, m_IsFormClosing As Boolean, _
  mvarAllowDragLines As Boolean, graGamma As PDSIGraph, sSelectID As String, m_DrawFromLoadView As Boolean, _
  bAutoScale As Boolean, sSuiteNo As String, sRunNo As String, sSelectIDArr() As String, Secure As Boolean, _
  Optional bPreProcess As Boolean = False, Optional pCurrentType As String = SWIRELINE)
  'Table_Name As String, XAxis_Field_Name As String, Optional bPreProcess As Boolean = False)
  
Dim sSql As String
Dim ors As ADODB.Recordset
Dim bChanged As Boolean
Dim bInserting As Boolean
Dim oTrend As CTrend
Dim oText As CTextObj
Dim oLineObj As CLineObj
Dim oSeries As CSeries

Dim sRecID As String
Dim oRSGrad As ADODB.Recordset
Dim oRSGradPts As ADODB.Recordset
Dim bChangedLine As Boolean
Dim sFld As String
Dim dblVar As Double
Dim oRSPlot As ADODB.Recordset
Dim oRSAxis As ADODB.Recordset
Dim oRSSeries As ADODB.Recordset
Dim oRSLineObj As ADODB.Recordset
Dim bAnythingChanged As Boolean
Dim sXAxisID As String
Dim sYAxisID As String
Dim bCreateXAxis As Boolean
Dim bCreateYAxis As Boolean
Dim bChangedAxis As Boolean
Dim sPVP_ID As String
Dim sPVG_ID As String
Dim sPVL_ID As String
Dim sPVT_ID As String

Dim lVar As Long
Dim oPoint As CSeriesPoint

Dim sLegendFontID As String
Dim sLabelTitleFontID As String
Dim sLabelSubTitleFontID As String
Dim sLabelTextFontID As String
Dim sChartLabelFontID As String
Dim oRSFonts As ADODB.Recordset
Dim oRSText As ADODB.Recordset
Dim bDefinitiveChanged As Boolean
   
Dim szUOM As String
Dim sTempViewID As String

   Screen.MousePointer = vbHourglass
   
   m_DataHasChanged = False
   
   If (Secure) Then
     If Not objCurrentUser.HasAccess(PressureTemplateSave) Then
       GoTo exit_sub
     End If
   End If
   
   If bPreProcess Then
      'These 2 conditions will be for inserting
      If m_CurViewID = "" Then
         m_DataHasChanged = True
         GoTo exit_sub
      End If
      
      If m_CurViewID <> "" And (gUserID <> m_UserIDCreated) Then
         m_DataHasChanged = True
         GoTo exit_sub
      End If
   End If
   
   szUOM = "Wireline_Pressure_Gradient_Table"
   
   On Error GoTo err_handler
      
   'Header
   If m_CurViewID = "" Then
      If Not m_GotProperties Then
         ViewProperties Form, m_Description, m_Definitive, m_DateCreated, m_UserCreated, m_DateModified, m_GotProperties, Secure
         If Not m_GotProperties Then
            GoTo exit_sub
         End If
      End If
      
      Screen.MousePointer = vbHourglass
      
      bInserting = True
      m_CurViewID = CreateGUID
      sSql = "INSERT INTO WLPView (PVAuto,WRAuto,UserID,Descr,Definitive,Created,SeriesGroup,StatusFilter) "
      
      sSql = sSql & " VALUES ( "
      sSql = sSql & SqlChar(m_CurViewID)     'PVAuto
      If (IsWirelinePressure) Then
        sSql = sSql & "," & SqlChar(lCurrentLoggingRun)    'WRAuto
      Else
        sSql = sSql & ", NULL"    'WRAuto
      End If
      sSql = sSql & "," & SqlChar(gUserID)   'UserID
      m_UserIDCreated = gUserID
      sSql = sSql & "," & SqlChar(m_Description)  'Descr
      sSql = sSql & "," & IIf(m_Definitive, 1, 0)
      sSql = sSql & ",GETDATE()"
      sSql = sSql & "," & CStr(m_GroupSeries)
      sSql = sSql & "," & SqlChar(sStatusFilter)   'StatusFilter
      sSql = sSql & ")"
      RWEB_Open
      cnRweb.Execute sSql
      
      
'      Cur_UserSet
   Else
      'Update
      sSql = "SELECT * FROM WLPView WHERE PVAuto=" & SqlChar(m_CurViewID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
      
      bChanged = False
      bDefinitiveChanged = False
      UpdateField ors, "Descr", m_Description, bChanged
      UpdateField ors, "Definitive", m_Definitive, bDefinitiveChanged
      UpdateField ors, "SeriesGroup", m_GroupSeries, bChanged
      UpdateField ors, "StatusFilter", sStatusFilter, bChanged
   
      If bChanged Or bDefinitiveChanged Then
         bAnythingChanged = True
         If bPreProcess Then
            m_DataHasChanged = True
            GoTo exit_sub
         End If
         UpdateBatchObject ors
      End If
      
   End If

'
   'DataRun ID's
   '-------------
   If Not bPreProcess Then
      sSql = "DELETE FROM WLPView_DataRun WHERE PVAuto=" & SqlChar(m_CurViewID)
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
      
      For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
         If Len(sSelectIDArr(lVar)) <> 0 And IsWirelinePressure Then
            sSql = "INSERT INTO WLPView_DataRun (PVDRAuto,PVAuto,DataID) "
            sSql = sSql & " VALUES ( "
            sSql = sSql & SqlChar(CreateGUID)               'PVDRAuto
            sSql = sSql & "," & SqlChar(m_CurViewID)        'PVAuto
            sSql = sSql & "," & SqlChar(sSelectIDArr(lVar)) 'DataID
            sSql = sSql & ")"
            RWEB_Open
            cnRweb.Execute sSql
            RWEB_Close
         Else
            If (lVar = 0 And (LBound(sSelectIDArr) = 0) And (UBound(sSelectIDArr) = 0)) Or (Not IsWirelinePressure) Then
               sSql = "INSERT INTO WLPView_DataRun (PVDRAuto,PVAuto,DataID) "
               sSql = sSql & " VALUES ( "
               sSql = sSql & SqlChar(CreateGUID)               'PVDRAuto
               sSql = sSql & "," & SqlChar(m_CurViewID)        'PVAuto
               sSql = sSql & "," & SqlChar(lCurrentLoggingRun) 'DataID
               sSql = sSql & ")"
               RWEB_Open
               cnRweb.Execute sSql
               RWEB_Close
            End If
         End If
      Next lVar
   End If

   'Get Plot
   sSql = "SELECT * FROM WLPView_Plot "
   sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set oRSPlot = New ADODB.Recordset
   RWEB_Open
   oRSPlot.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSPlot.ActiveConnection = Nothing
   RWEB_Close
   
   'Get PlotAxis
   If oRSPlot.EOF Then
      sPVP_ID = CreateGUID
   Else
      sPVP_ID = oRSPlot.Fields("PVPAuto").value
   End If
   sSql = "SELECT * FROM WLPView_PlotAxis "
   sSql = sSql & " WHERE PVPAuto=" & SqlChar(sPVP_ID)
   Set oRSAxis = New ADODB.Recordset
   RWEB_Open
   oRSAxis.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSAxis.ActiveConnection = Nothing
   RWEB_Close
   
   'Get PlotSeries
   'If oRSPlot.EOF Then
   '   sPVP_ID = CreateGUID
   'Else
   '   sPVP_ID = oRSPlot.Fields("PVPAuto").Value
   'End If
   sSql = "SELECT * FROM WLPView_PlotSeries "
   sSql = sSql & " WHERE PVPAuto=" & SqlChar(sPVP_ID)
   Set oRSSeries = New ADODB.Recordset
   RWEB_Open
   oRSSeries.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSSeries.ActiveConnection = Nothing
   RWEB_Close
   
   'Get Trends
   sSql = "SELECT * FROM WLPView_Gradient "
   sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set oRSGrad = New ADODB.Recordset
   RWEB_Open
   oRSGrad.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSGrad.ActiveConnection = Nothing
   RWEB_Close

   'Get LineObjects
   sSql = "SELECT * FROM WLPView_Line "
   sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set oRSLineObj = New ADODB.Recordset
   RWEB_Open
   oRSLineObj.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSLineObj.ActiveConnection = Nothing
   RWEB_Close
   
   'Get TextObjs
   sSql = "SELECT * FROM WLPView_Text "
   sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set oRSText = New ADODB.Recordset
   RWEB_Open
   oRSText.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSText.ActiveConnection = Nothing
   RWEB_Close

   'Get Fonts
   sSql = "SELECT * FROM WLPView_Fonts "
   sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set oRSFonts = New ADODB.Recordset
   RWEB_Open
   oRSFonts.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set oRSFonts.ActiveConnection = Nothing
   RWEB_Close

   bChanged = False
   'Plot
   If oRSPlot.EOF Then
      bCreateXAxis = True
      sXAxisID = CreateGUID
      bCreateYAxis = True
      sYAxisID = CreateGUID
      sSql = "INSERT INTO WLPView_Plot (PVPAuto,PVAuto,XAxisID,YAxisID,ChartLabel,ShowChartLabel,ChartLabelFontID,ChartBackground, "
      sSql = sSql & " ShowLegend,LegendFontID,LegendBackground,LegendBorderColor,LegendHAlign,LegendVAlign,ShowInterceptPoints, "
      sSql = sSql & " ShowInterceptDepth, "
      sSql = sSql & " ShowLabel,LabelBackground,LabelBorder,LabelHAlign,LabelVAlign, "
      sSql = sSql & " LabelTitle,LabelTitleMask,LabelTitleFontID, "
      sSql = sSql & " LabelSubTitle,LabelSubTitleMask,LabelSubTitleFontID, "
      sSql = sSql & " LabelText,LabelTextMask,LabelTextFontID,LegendOffsetX,LegendOffsetY,LabelOffsetX,LabelOffsetY "
      sSql = sSql & " ) "
      sSql = sSql & " VALUES ( "
      sPVP_ID = CreateGUID
      sSql = sSql & SqlChar(sPVP_ID)               'PVPAuto
      sSql = sSql & "," & SqlChar(m_CurViewID)     'PVAuto
      sSql = sSql & "," & SqlChar(sXAxisID)
      sSql = sSql & "," & SqlChar(sYAxisID)
      
      sSql = sSql & "," & SqlChar(graMainChart.ChartLabel.Caption)
      sSql = sSql & "," & IIf(graMainChart.ChartLabel.Visible, 1, 0)
      sChartLabelFontID = CreateGUID
      sSql = sSql & "," & SqlChar(sChartLabelFontID)
      sSql = sSql & "," & CStr(graMainChart.ChartBackColor)
      
      sSql = sSql & "," & IIf(graMainChart.GraphLegend.Visible, 1, 0)
      sLegendFontID = CreateGUID
      sSql = sSql & "," & SqlChar(sLegendFontID)
      sSql = sSql & "," & CStr(graMainChart.GraphLegend.BackColor)
      sSql = sSql & "," & CStr(graMainChart.GraphLegend.BorderColor)
      sSql = sSql & "," & CStr(graMainChart.GraphLegend.HAlign)
      sSql = sSql & "," & CStr(graMainChart.GraphLegend.VAlign)
      sSql = sSql & "," & IIf(graMainChart.ShowInterceptPoint, 1, 0)
      sSql = sSql & "," & IIf(graMainChart.ShowInterceptDepth, 1, 0)
      
'      sSQL = sSQL & " ShowLabel,LabelBackground,LabelBorder,LabelHAlign,LabelVAlign, "
      sSql = sSql & "," & IIf(graMainChart.GraphText.Visible, 1, 0)
      sSql = sSql & "," & CStr(graMainChart.GraphText.BackColor)
      sSql = sSql & "," & CStr(graMainChart.GraphText.BorderColor)
      sSql = sSql & "," & CStr(graMainChart.GraphText.HAlign)
      sSql = sSql & "," & CStr(graMainChart.GraphText.VAlign)
'      sSQL = sSQL & " LabelTitle,LabelTitleMask,LabelTitleFontID, "
      sSql = sSql & "," & SqlChar(graMainChart.GraphText.Title)
      sSql = sSql & "," & CStr(graMainChart.GraphText.TitleMask)
      sLabelTitleFontID = CreateGUID
      sSql = sSql & "," & SqlChar(sLabelTitleFontID)
'      sSQL = sSQL & " LabelSubTitle,LabelSubTitleMask,LabelSubTitleFontID, "
      sSql = sSql & "," & SqlChar(graMainChart.GraphText.SubTitle)
      sSql = sSql & "," & CStr(graMainChart.GraphText.SubTitleMask)
      sLabelSubTitleFontID = CreateGUID
      sSql = sSql & "," & SqlChar(sLabelSubTitleFontID)
'      sSQL = sSQL & " LabelText,LabelTextMask,LabelTextFontID "
      sSql = sSql & "," & SqlChar(graMainChart.GraphText.Text)
      sSql = sSql & "," & CStr(graMainChart.GraphText.TextMask)
      sLabelTextFontID = CreateGUID
      sSql = sSql & "," & SqlChar(sLabelTextFontID)
      sSql = sSql & "," & CStr(graMainChart.GraphLegend.OffsetX)
      sSql = sSql & "," & CStr(graMainChart.GraphLegend.OffsetY)
      sSql = sSql & "," & CStr(graMainChart.GraphText.OffsetX)
      sSql = sSql & "," & CStr(graMainChart.GraphText.OffsetY)
      
      sSql = sSql & ")"
         
      bAnythingChanged = True
      
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
      
      
   Else
      sPVP_ID = oRSPlot.Fields("PVPAuto").value
      
      sFld = "XAxisID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sXAxisID = oRSPlot.Fields(sFld).value
      Else
         sXAxisID = CreateGUID
         bCreateXAxis = True
         oRSPlot.Fields(sFld).value = sXAxisID
         bChanged = True
      End If
      
      sFld = "YAxisID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sYAxisID = oRSPlot.Fields(sFld).value
      Else
         sYAxisID = CreateGUID
         bCreateYAxis = True
         oRSPlot.Fields(sFld).value = sYAxisID
         bChanged = True
      End If
      
      sFld = "ChartLabelFontID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sChartLabelFontID = oRSPlot.Fields(sFld).value
      Else
         sChartLabelFontID = CreateGUID
         oRSPlot.Fields(sFld).value = sChartLabelFontID
         bChanged = True
      End If
      
      sFld = "LegendFontID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sLegendFontID = oRSPlot.Fields(sFld).value
      Else
         sLegendFontID = CreateGUID
         oRSPlot.Fields(sFld).value = sLegendFontID
         bChanged = True
      End If
      
      
      UpdateField oRSPlot, "ChartLabel", graMainChart.ChartLabel.Caption, bChanged
      UpdateField oRSPlot, "ShowChartLabel", graMainChart.ChartLabel.Visible, bChanged
      'sSQL = sSQL & ",NULL" 'ChartLabelFont
      UpdateField oRSPlot, "ChartBackground", graMainChart.ChartBackColor, bChanged
      
      UpdateField oRSPlot, "ShowLegend", graMainChart.GraphLegend.Visible, bChanged
      UpdateField oRSPlot, "LegendBackground", graMainChart.GraphLegend.BackColor, bChanged
      UpdateField oRSPlot, "LegendBorderColor", graMainChart.GraphLegend.BorderColor, bChanged
      UpdateField oRSPlot, "LegendHAlign", graMainChart.GraphLegend.HAlign, bChanged
      UpdateField oRSPlot, "LegendVAlign", graMainChart.GraphLegend.VAlign, bChanged
      UpdateField oRSPlot, "ShowInterceptPoints", graMainChart.ShowInterceptPoint, bChanged
      UpdateField oRSPlot, "ShowInterceptDepth", graMainChart.ShowInterceptDepth, bChanged
      
      UpdateField oRSPlot, "ShowLabel", graMainChart.GraphText.Visible, bChanged
      UpdateField oRSPlot, "LabelBackground", graMainChart.GraphText.BackColor, bChanged
      UpdateField oRSPlot, "LabelBorder", graMainChart.GraphText.BorderColor, bChanged
      UpdateField oRSPlot, "LabelHAlign", graMainChart.GraphText.HAlign, bChanged
      UpdateField oRSPlot, "LabelVAlign", graMainChart.GraphText.VAlign, bChanged
      UpdateField oRSPlot, "LabelTitle", graMainChart.GraphText.Title, bChanged
      UpdateField oRSPlot, "LabelTitleMask", graMainChart.GraphText.TitleMask, bChanged
      UpdateField oRSPlot, "LabelSubTitle", graMainChart.GraphText.SubTitle, bChanged
      UpdateField oRSPlot, "LabelSubTitleMask", graMainChart.GraphText.SubTitleMask, bChanged
      UpdateField oRSPlot, "LabelText", graMainChart.GraphText.Text, bChanged
      UpdateField oRSPlot, "LabelTextMask", graMainChart.GraphText.TextMask, bChanged
      
      UpdateField oRSPlot, "LegendOffsetX", graMainChart.GraphLegend.OffsetX, bChanged
      UpdateField oRSPlot, "LegendOffsetY", graMainChart.GraphLegend.OffsetY, bChanged
      UpdateField oRSPlot, "LabelOffsetX", graMainChart.GraphText.OffsetX, bChanged
      UpdateField oRSPlot, "LabelOffsetY", graMainChart.GraphText.OffsetY, bChanged
      
      sFld = "LabelTitleFontID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sLabelTitleFontID = oRSPlot.Fields(sFld).value
      Else
         sLabelTitleFontID = CreateGUID
         oRSPlot.Fields(sFld).value = sLabelTitleFontID
         bChanged = True
      End If
      
      sFld = "LabelSubTitleFontID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sLabelSubTitleFontID = oRSPlot.Fields(sFld).value
      Else
         sLabelSubTitleFontID = CreateGUID
         oRSPlot.Fields(sFld).value = sLabelSubTitleFontID
         bChanged = True
      End If
      
      sFld = "LabelTextFontID"
      If Not IsNull(oRSPlot.Fields(sFld).value) Then
         sLabelTextFontID = oRSPlot.Fields(sFld).value
      Else
         sLabelTextFontID = CreateGUID
         oRSPlot.Fields(sFld).value = sLabelTextFontID
         bChanged = True
      End If
      
      If bChanged Then
         If bPreProcess Then
            m_DataHasChanged = True
            GoTo exit_sub
         End If
         bAnythingChanged = True
         UpdateBatchObject oRSPlot
      End If
   End If
   
   
   'Fonts
   '------
   bChanged = False

   'ChartLabel Font
   With graMainChart.ChartLabel.Font
      oRSFonts.Filter = "PVFAuto=" & SqlChar(sChartLabelFontID)
      If oRSFonts.EOF Then
         'Insert Font
         sSql = "INSERT INTO WLPView_Fonts (PVFAuto,PVAuto,FontName,FontSize,FontColor,IsBold,IsItalic,IsUnderline,IsStrikethru "
         sSql = sSql & " ) "
         sSql = sSql & " VALUES ("
         sSql = sSql & SqlChar(sChartLabelFontID)
         sSql = sSql & "," & SqlChar(m_CurViewID)
         sSql = sSql & "," & SqlChar(.FontName)
         sSql = sSql & "," & CStr(.Size)
         sSql = sSql & "," & CStr(.Color)
         sSql = sSql & "," & IIf(.Bold, 1, 0)
         sSql = sSql & "," & IIf(.Italic, 1, 0)
         sSql = sSql & "," & IIf(.Underline, 1, 0)
         sSql = sSql & "," & IIf(.Strikethru, 1, 0)
         sSql = sSql & " ) "
         
         
         
         bAnythingChanged = True
         
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
         
         
      Else
         'Update Font
         UpdateField oRSFonts, "FontName", .FontName, bChanged
         UpdateField oRSFonts, "FontSize", .Size, bChanged
         UpdateField oRSFonts, "FontColor", .Color, bChanged
         UpdateField oRSFonts, "IsBold", .Bold, bChanged
         UpdateField oRSFonts, "IsItalic", .Italic, bChanged
         UpdateField oRSFonts, "IsUnderline", .Underline, bChanged
         UpdateField oRSFonts, "IsStrikethru", .Strikethru, bChanged
      End If
   End With
   
   'Legend Font
   With graMainChart.GraphLegend.Font
      oRSFonts.Filter = "PVFAuto=" & SqlChar(sLegendFontID)
      If oRSFonts.EOF Then
         'Insert Font
         sSql = "INSERT INTO WLPView_Fonts (PVFAuto,PVAuto,FontName,FontSize,FontColor,IsBold,IsItalic,IsUnderline,IsStrikethru "
         sSql = sSql & " ) "
         sSql = sSql & " VALUES ("
         sSql = sSql & SqlChar(sLegendFontID)
         sSql = sSql & "," & SqlChar(m_CurViewID)
         sSql = sSql & "," & SqlChar(.FontName)
         sSql = sSql & "," & CStr(.Size)
         sSql = sSql & "," & CStr(.Color)
         sSql = sSql & "," & IIf(.Bold, 1, 0)
         sSql = sSql & "," & IIf(.Italic, 1, 0)
         sSql = sSql & "," & IIf(.Underline, 1, 0)
         sSql = sSql & "," & IIf(.Strikethru, 1, 0)
         sSql = sSql & " ) "
         
         
         
         bAnythingChanged = True
         
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
         
      Else
         'Update Font
         UpdateField oRSFonts, "FontName", .FontName, bChanged
         UpdateField oRSFonts, "FontSize", .Size, bChanged
         UpdateField oRSFonts, "FontColor", .Color, bChanged
         UpdateField oRSFonts, "IsBold", .Bold, bChanged
         UpdateField oRSFonts, "IsItalic", .Italic, bChanged
         UpdateField oRSFonts, "IsUnderline", .Underline, bChanged
         UpdateField oRSFonts, "IsStrikethru", .Strikethru, bChanged
      End If
   End With
   
   'Label Title Font
   With graMainChart.GraphText.TitleFont
      oRSFonts.Filter = "PVFAuto=" & SqlChar(sLabelTitleFontID)
      If oRSFonts.EOF Then
         'Insert Font
         sSql = "INSERT INTO WLPView_Fonts (PVFAuto,PVAuto,FontName,FontSize,FontColor,IsBold,IsItalic,IsUnderline,IsStrikethru "
         sSql = sSql & " ) "
         sSql = sSql & " VALUES ("
         sSql = sSql & SqlChar(sLabelTitleFontID)
         sSql = sSql & "," & SqlChar(m_CurViewID)
         sSql = sSql & "," & SqlChar(.FontName)
         sSql = sSql & "," & CStr(.Size)
         sSql = sSql & "," & CStr(.Color)
         sSql = sSql & "," & IIf(.Bold, 1, 0)
         sSql = sSql & "," & IIf(.Italic, 1, 0)
         sSql = sSql & "," & IIf(.Underline, 1, 0)
         sSql = sSql & "," & IIf(.Strikethru, 1, 0)
         sSql = sSql & " ) "
         
         bAnythingChanged = True
         
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
      Else
         'Update Font
         UpdateField oRSFonts, "FontName", .FontName, bChanged
         UpdateField oRSFonts, "FontSize", .Size, bChanged
         UpdateField oRSFonts, "FontColor", .Color, bChanged
         UpdateField oRSFonts, "IsBold", .Bold, bChanged
         UpdateField oRSFonts, "IsItalic", .Italic, bChanged
         UpdateField oRSFonts, "IsUnderline", .Underline, bChanged
         UpdateField oRSFonts, "IsStrikethru", .Strikethru, bChanged
      End If
   End With
   
   'Label SubTitle Font
   With graMainChart.GraphText.SubTitleFont
      oRSFonts.Filter = "PVFAuto=" & SqlChar(sLabelSubTitleFontID)
      If oRSFonts.EOF Then
         'Insert Font
         sSql = "INSERT INTO WLPView_Fonts (PVFAuto,PVAuto,FontName,FontSize,FontColor,IsBold,IsItalic,IsUnderline,IsStrikethru "
         sSql = sSql & " ) "
         sSql = sSql & " VALUES ("
         sSql = sSql & SqlChar(sLabelSubTitleFontID)
         sSql = sSql & "," & SqlChar(m_CurViewID)
         sSql = sSql & "," & SqlChar(.FontName)
         sSql = sSql & "," & CStr(.Size)
         sSql = sSql & "," & CStr(.Color)
         sSql = sSql & "," & IIf(.Bold, 1, 0)
         sSql = sSql & "," & IIf(.Italic, 1, 0)
         sSql = sSql & "," & IIf(.Underline, 1, 0)
         sSql = sSql & "," & IIf(.Strikethru, 1, 0)
         sSql = sSql & " ) "
         
         bAnythingChanged = True
         
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
      Else
         'Update Font
         UpdateField oRSFonts, "FontName", .FontName, bChanged
         UpdateField oRSFonts, "FontSize", .Size, bChanged
         UpdateField oRSFonts, "FontColor", .Color, bChanged
         UpdateField oRSFonts, "IsBold", .Bold, bChanged
         UpdateField oRSFonts, "IsItalic", .Italic, bChanged
         UpdateField oRSFonts, "IsUnderline", .Underline, bChanged
         UpdateField oRSFonts, "IsStrikethru", .Strikethru, bChanged
      End If
   End With
   
   'Label Text Font
   With graMainChart.GraphText.TextFont
      oRSFonts.Filter = "PVFAuto=" & SqlChar(sLabelTextFontID)
      If oRSFonts.EOF Then
         'Insert Font
         sSql = "INSERT INTO WLPView_Fonts (PVFAuto,PVAuto,FontName,FontSize,FontColor,IsBold,IsItalic,IsUnderline,IsStrikethru "
         sSql = sSql & " ) "
         sSql = sSql & " VALUES ("
         sSql = sSql & SqlChar(sLabelTextFontID)
         sSql = sSql & "," & SqlChar(m_CurViewID)
         sSql = sSql & "," & SqlChar(.FontName)
         sSql = sSql & "," & CStr(.Size)
         sSql = sSql & "," & CStr(.Color)
         sSql = sSql & "," & IIf(.Bold, 1, 0)
         sSql = sSql & "," & IIf(.Italic, 1, 0)
         sSql = sSql & "," & IIf(.Underline, 1, 0)
         sSql = sSql & "," & IIf(.Strikethru, 1, 0)
         sSql = sSql & " ) "
         
         
         
         bAnythingChanged = True
         
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
         
      Else
         'Update Font
         UpdateField oRSFonts, "FontName", .FontName, bChanged
         UpdateField oRSFonts, "FontSize", .Size, bChanged
         UpdateField oRSFonts, "FontColor", .Color, bChanged
         UpdateField oRSFonts, "IsBold", .Bold, bChanged
         UpdateField oRSFonts, "IsItalic", .Italic, bChanged
         UpdateField oRSFonts, "IsUnderline", .Underline, bChanged
         UpdateField oRSFonts, "IsStrikethru", .Strikethru, bChanged
      End If
   End With
   
   
   oRSFonts.Filter = ""
   
   If bChanged Then
      If bPreProcess Then
         m_DataHasChanged = True
         GoTo exit_sub
      End If
      bAnythingChanged = True
      UpdateBatchObject oRSFonts
   End If
   
   
   'Axis
   '-----
   bChanged = False
   
   If bCreateXAxis Then
      'XAxis
      sSql = "INSERT INTO WLPView_PlotAxis (PVAxAuto,PVPAuto,AxisColor,AxisLineStyle,AxisTickMark,Decimals,LogScale,"
      sSql = sSql & " AxisMax,AxisMin,Unit,MinorUnit,MinorAxisColor,MinorAxisLineStyle,MinorAxisTickMark,ReverseAxis,"
      sSql = sSql & " ShowGridlines,ShowMinorGridlines,ShowScale,FontID "
      sSql = sSql & " ) "
      sSql = sSql & " VALUES ( "
      sSql = sSql & SqlChar(sXAxisID)            'PVAxAuto
      sSql = sSql & "," & SqlChar(sPVP_ID)      'PVPAuto
      With graMainChart.XAxis
         sSql = sSql & "," & .AxisColor
         sSql = sSql & "," & .AxisLineStyle
         sSql = sSql & "," & .AxisTickMark
         sSql = sSql & "," & .Decimals
         sSql = sSql & "," & IIf(.LogScale, 1, 0)
         If (IsWirelinePressure) Then
           sSql = sSql & "," & cu.storeY(szUOM, "PressureStart", .Max)
           sSql = sSql & "," & cu.storeY(szUOM, "PressureStart", .min)
           sSql = sSql & "," & cu.storeY(szUOM, "PressureStart", .unit)
           sSql = sSql & "," & cu.storeY(szUOM, "PressureStart", .MinorUnit)
        Else
           sSql = sSql & "," & .Max
           sSql = sSql & "," & .min
           sSql = sSql & "," & .unit
           sSql = sSql & "," & .MinorUnit
        End If
         sSql = sSql & "," & .MinorAxisColor
         sSql = sSql & "," & .MinorAxisLineStyle
         sSql = sSql & "," & .MinorAxisTickMark
         sSql = sSql & "," & IIf(.Reverse, 1, 0)
         sSql = sSql & "," & IIf(.ShowGridlines, 1, 0)
         sSql = sSql & "," & IIf(.ShowMinorGridlines, 1, 0)
         sSql = sSql & "," & IIf(.ShowScale, 1, 0)
         sSql = sSql & ",NULL"
      End With
      sSql = sSql & ")"
         
      
            
      bAnythingChanged = True
      
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
      
      
         
   Else
      bChangedAxis = False
      oRSAxis.Filter = "PVAxAuto=" & SqlChar(sXAxisID)
      If Not oRSAxis.EOF Then
         With graMainChart.XAxis
            
            UpdateField oRSAxis, "AxisColor", .AxisColor, bChangedAxis
            UpdateField oRSAxis, "AxisLineStyle", .AxisLineStyle, bChangedAxis
            UpdateField oRSAxis, "AxisTickMark", .AxisTickMark, bChangedAxis
            UpdateField oRSAxis, "Decimals", .Decimals, bChangedAxis
            UpdateField oRSAxis, "LogScale", .LogScale, bChangedAxis
            If (IsWirelinePressure) Then
              UpdateField oRSAxis, "AxisMax", cu.storeY(szUOM, "PressureStart", .Max), bChangedAxis
              UpdateField oRSAxis, "AxisMin", cu.storeY(szUOM, "PressureStart", .min), bChangedAxis
              UpdateField oRSAxis, "Unit", cu.storeY(szUOM, "PressureStart", .unit), bChangedAxis
              UpdateField oRSAxis, "MinorUnit", cu.storeY(szUOM, "PressureStart", .MinorUnit), bChangedAxis
            Else
              UpdateField oRSAxis, "AxisMax", .Max, bChangedAxis
              UpdateField oRSAxis, "AxisMin", .min, bChangedAxis
              UpdateField oRSAxis, "Unit", .unit, bChangedAxis
              UpdateField oRSAxis, "MinorUnit", .MinorUnit, bChangedAxis
            End If
            UpdateField oRSAxis, "MinorAxisColor", .MinorAxisColor, bChangedAxis
            UpdateField oRSAxis, "MinorAxisLineStyle", .MinorAxisLineStyle, bChangedAxis
            UpdateField oRSAxis, "MinorAxisTickMark", .MinorAxisTickMark, bChangedAxis
            UpdateField oRSAxis, "ReverseAxis", .Reverse, bChangedAxis
            UpdateField oRSAxis, "ShowGridlines", .ShowGridlines, bChangedAxis
            UpdateField oRSAxis, "ShowMinorGridlines", .ShowMinorGridlines, bChangedAxis
            UpdateField oRSAxis, "ShowScale", .ShowScale, bChangedAxis
            
            'Font
         End With
      End If
   
      If bChangedAxis Then
         If bPreProcess Then
            m_DataHasChanged = True
            GoTo exit_sub
         End If
         bAnythingChanged = True
         bChanged = True
         oRSAxis.Update
      End If
   End If
   
   If bCreateYAxis Then
      'YAxis
      sSql = "INSERT INTO WLPView_PlotAxis (PVAxAuto,PVPAuto,AxisColor,AxisLineStyle,AxisTickMark,Decimals,LogScale,"
      sSql = sSql & " AxisMax,AxisMin,Unit,MinorUnit,MinorAxisColor,MinorAxisLineStyle,MinorAxisTickMark,ReverseAxis,"
      sSql = sSql & " ShowGridlines,ShowMinorGridlines,ShowScale,FontID "
      sSql = sSql & " ) "
      sSql = sSql & " VALUES ( "
      sSql = sSql & SqlChar(sYAxisID)            'PVAxAuto
      sSql = sSql & "," & SqlChar(sPVP_ID)      'PVPAuto
      With graMainChart.YAxis
         sSql = sSql & "," & .AxisColor
         sSql = sSql & "," & .AxisLineStyle
         sSql = sSql & "," & .AxisTickMark
         sSql = sSql & "," & .Decimals
         sSql = sSql & "," & IIf(.LogScale, 1, 0)
         sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", .Max)
         sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", .min)
         sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", .unit)
         sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", .MinorUnit)
         sSql = sSql & "," & .MinorAxisColor
         sSql = sSql & "," & .MinorAxisLineStyle
         sSql = sSql & "," & .MinorAxisTickMark
         sSql = sSql & "," & IIf(.Reverse, 1, 0)
         sSql = sSql & "," & IIf(.ShowGridlines, 1, 0)
         sSql = sSql & "," & IIf(.ShowMinorGridlines, 1, 0)
         sSql = sSql & "," & IIf(.ShowScale, 1, 0)
         sSql = sSql & ",NULL"
      End With
      sSql = sSql & ")"
         
      
            
      bAnythingChanged = True
      
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
      
         
   Else
      bChangedAxis = False
      oRSAxis.Filter = "PVAxAuto=" & SqlChar(sYAxisID)
      If Not oRSAxis.EOF Then
         With graMainChart.YAxis
            
            UpdateField oRSAxis, "AxisColor", .AxisColor, bChangedAxis
            UpdateField oRSAxis, "AxisLineStyle", .AxisLineStyle, bChangedAxis
            UpdateField oRSAxis, "AxisTickMark", .AxisTickMark, bChangedAxis
            UpdateField oRSAxis, "Decimals", .Decimals, bChangedAxis
            UpdateField oRSAxis, "LogScale", .LogScale, bChangedAxis
            UpdateField oRSAxis, "AxisMax", cu.storeY(szUOM, "DepthStart", .Max), bChangedAxis
            UpdateField oRSAxis, "AxisMin", cu.storeY(szUOM, "DepthStart", .min), bChangedAxis
            UpdateField oRSAxis, "Unit", cu.storeY(szUOM, "DepthStart", .unit), bChangedAxis
            UpdateField oRSAxis, "MinorUnit", cu.storeY(szUOM, "DepthStart", .MinorUnit), bChangedAxis
            UpdateField oRSAxis, "MinorAxisColor", .MinorAxisColor, bChangedAxis
            UpdateField oRSAxis, "MinorAxisLineStyle", .MinorAxisLineStyle, bChangedAxis
            UpdateField oRSAxis, "MinorAxisTickMark", .MinorAxisTickMark, bChangedAxis
            UpdateField oRSAxis, "ReverseAxis", .Reverse, bChangedAxis
            UpdateField oRSAxis, "ShowGridlines", .ShowGridlines, bChangedAxis
            UpdateField oRSAxis, "ShowMinorGridlines", .ShowMinorGridlines, bChangedAxis
            UpdateField oRSAxis, "ShowScale", .ShowScale, bChangedAxis
            
            'Font
         End With
      End If
   
      If bChangedAxis Then
         If bPreProcess Then
            m_DataHasChanged = True
            GoTo exit_sub
         End If
         bAnythingChanged = True
         bChanged = True
         oRSAxis.Update
      End If
   End If
   
   If bChanged Then
      bAnythingChanged = True
      oRSAxis.Filter = ""
      UpdateBatchObject oRSAxis
   End If
   
   'Series
   bChanged = False
   For Each oSeries In graMainChart.Series
      sSql = ""
      If (Not oSeries.Deleted) Then
         If oSeries.Created Or bInserting Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            
            sSql = "INSERT INTO WLPView_PlotSeries (PVSAuto,PVPAuto,SeriesID,DataLabelContents,DataLabelFontID,DataLabelHzPos,DataLabelVtPos, "
            sSql = sSql & " LineColor,LineSize,LineStyle,Locked,MarkerBorder,MarkerBorderColor,ScaleMaxX,ScaleMinX,ScaleXReverse, "
            sSql = sSql & " SeriesLabel,SeriesShape,SeriesShapeColor,SeriesShapeSize,ShowDataLabel,ShowInLegend,ShowLine,ShowMarkers, "
            sSql = sSql & " ShowTrendline,SpecialSeries,TrendA_X,TrendA_Y,TrendB_X,TrendB_Y,TrendForecastBack,TrendForecastFore, "
            sSql = sSql & " TrendlineColor,TrendlineLabel,TrendlineSize,TrendLineStyle,Visible,CanShift,ShiftDepth,ShiftPressure "
            sSql = sSql & " ) "
            sSql = sSql & " VALUES ( "
            sRecID = CreateGUID
            sSql = sSql & SqlChar(sRecID)      'PVSAuto
            sSql = sSql & "," & SqlChar(sPVP_ID)    'PVPAuto
            sSql = sSql & "," & SqlChar(oSeries.Key)      'SeriesID
               
            With oSeries
               sSql = sSql & "," & CStr(.DataLabelContents)
               sSql = sSql & "," & "NULL" '               .DataLabelFont
               sSql = sSql & "," & CStr(.DataLabelHorizontalPos)
               sSql = sSql & "," & CStr(.DataLabelVerticalPos)
               '.Deleted
               '.Key
               sSql = sSql & "," & CStr(.LineColor)
               sSql = sSql & "," & CStr(.LineSize)
               sSql = sSql & "," & CStr(.LineStyle)
               sSql = sSql & "," & IIf(.Locked, "1", "0")
               sSql = sSql & "," & IIf(.MarkerBorder, "1", "0")
               sSql = sSql & "," & CStr(.MarkerBorderColor)
               sSql = sSql & "," & CStr(.ScaleMaxX)
               sSql = sSql & "," & CStr(.ScaleMinX)
               sSql = sSql & "," & IIf(.ScaleXReverse, "1", "0")
               sSql = sSql & "," & SqlChar(.SeriesLabel)
               sSql = sSql & "," & CStr(.SeriesShape)
               sSql = sSql & "," & CStr(.SeriesShapeColor)
               sSql = sSql & "," & CStr(.SeriesShapeSize)
               sSql = sSql & "," & IIf(.ShowDataLabel, "1", "0")
               sSql = sSql & "," & IIf(.ShowInLegend, "1", "0")
               sSql = sSql & "," & IIf(.ShowLine, "1", "0")
               sSql = sSql & "," & IIf(.ShowMarkers, "1", "0")
               sSql = sSql & "," & IIf(.ShowTrendline, "1", "0")
               sSql = sSql & "," & IIf(.SpecialSeries, "1", "0")
               If (IsWirelinePressure) Then
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "PressureStart", .TrendA.X))
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "DepthStart", .TrendA.Y))
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "PressureStart", .TrendB.X))
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "DepthStart", .TrendB.Y))
               Else
                sSql = sSql & "," & CStr(.TrendA.X)
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "DepthStart", .TrendA.Y))
                sSql = sSql & "," & CStr(.TrendB.X)
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "DepthStart", .TrendB.Y))
              End If
               sSql = sSql & "," & CStr(.TrendForecastBackward)
               sSql = sSql & "," & CStr(.TrendForecastForward)
               sSql = sSql & "," & CStr(.TrendlineColor)
               sSql = sSql & "," & SqlChar(.TrendlineLabel)
               sSql = sSql & "," & CStr(.TrendlineSize)
               sSql = sSql & "," & CStr(.TrendLineStyle)
               sSql = sSql & "," & IIf(.Visible, "1", "0")
               sSql = sSql & "," & IIf(.CanShift, "1", "0")
               sSql = sSql & "," & CStr(cu.storeY(szUOM, "DepthStart", .ShiftDepth))
               If (IsWirelinePressure) Then
                sSql = sSql & "," & CStr(cu.storeY(szUOM, "PressureStart", .ShiftPressure))
              Else
                sSql = sSql & "," & CStr(.ShiftPressure)
              End If
               sSql = sSql & ")"
            End With
            
         
         Else
            oRSSeries.Filter = "SeriesID=" & SqlChar(oSeries.Key)
            If Not oRSSeries.EOF Then
               bChangedLine = False
               
               With oSeries
                  UpdateField oRSSeries, "DataLabelContents", .DataLabelContents, bChangedLine
                  'UpdateField oRSSeries, "DataLabelFontID", .DataLabelFont, bChangedLine
                  UpdateField oRSSeries, "DataLabelHzPos", .DataLabelHorizontalPos, bChangedLine
                  UpdateField oRSSeries, "DataLabelVtPos", .DataLabelVerticalPos, bChangedLine
                  '.Deleted
                  '.Key
                  UpdateField oRSSeries, "LineColor", .LineColor, bChangedLine
                  UpdateField oRSSeries, "LineSize", .LineSize, bChangedLine
                  UpdateField oRSSeries, "LineStyle", .LineStyle, bChangedLine
                  UpdateField oRSSeries, "Locked", .Locked, bChangedLine
                  UpdateField oRSSeries, "MarkerBorder", .MarkerBorder, bChangedLine
                  UpdateField oRSSeries, "MarkerBorderColor", .MarkerBorderColor, bChangedLine
                  UpdateField oRSSeries, "ScaleMaxX", .ScaleMaxX, bChangedLine
                  UpdateField oRSSeries, "ScaleMinX", .ScaleMinX, bChangedLine
                  UpdateField oRSSeries, "ScaleXReverse", .ScaleXReverse, bChangedLine
                  UpdateField oRSSeries, "SeriesLabel", .SeriesLabel, bChangedLine
                  UpdateField oRSSeries, "SeriesShape", .SeriesShape, bChangedLine
                  UpdateField oRSSeries, "SeriesShapeColor", .SeriesShapeColor, bChangedLine
                  UpdateField oRSSeries, "SeriesShapeSize", .SeriesShapeSize, bChangedLine
                  UpdateField oRSSeries, "ShowDataLabel", .ShowDataLabel, bChangedLine
                  UpdateField oRSSeries, "ShowInLegend", .ShowInLegend, bChangedLine
                  UpdateField oRSSeries, "ShowLine", .ShowLine, bChangedLine
                  UpdateField oRSSeries, "ShowMarkers", .ShowMarkers, bChangedLine
                  UpdateField oRSSeries, "ShowTrendline", .ShowTrendline, bChangedLine
                  UpdateField oRSSeries, "SpecialSeries", .SpecialSeries, bChangedLine
                  If (IsWirelinePressure) Then
                    UpdateField oRSSeries, "TrendA_X", cu.storeY(szUOM, "PressureStart", .TrendA.X), bChangedLine
                    UpdateField oRSSeries, "TrendA_Y", cu.storeY(szUOM, "DepthStart", .TrendA.Y), bChangedLine
                    UpdateField oRSSeries, "TrendB_X", cu.storeY(szUOM, "PressureStart", .TrendB.X), bChangedLine
                    UpdateField oRSSeries, "TrendB_Y", cu.storeY(szUOM, "DepthStart", .TrendB.Y), bChangedLine
                  Else
                    UpdateField oRSSeries, "TrendA_X", .TrendA.X, bChangedLine
                    UpdateField oRSSeries, "TrendA_Y", cu.storeY(szUOM, "DepthStart", .TrendA.Y), bChangedLine
                    UpdateField oRSSeries, "TrendB_X", .TrendB.X, bChangedLine
                    UpdateField oRSSeries, "TrendB_Y", cu.storeY(szUOM, "DepthStart", .TrendB.Y), bChangedLine
                  End If
                  UpdateField oRSSeries, "TrendForecastBack", .TrendForecastBackward, bChangedLine
                  UpdateField oRSSeries, "TrendForecastFore", .TrendForecastForward, bChangedLine
                  UpdateField oRSSeries, "TrendlineColor", .TrendlineColor, bChangedLine
                  UpdateField oRSSeries, "TrendlineLabel", .TrendlineLabel, bChangedLine
                  UpdateField oRSSeries, "TrendlineSize", .TrendlineSize, bChangedLine
                  UpdateField oRSSeries, "TrendLineStyle", .TrendLineStyle, bChangedLine
                  UpdateField oRSSeries, "Visible", .Visible, bChangedLine
                  UpdateField oRSSeries, "CanShift", .CanShift, bChangedLine
                  UpdateField oRSSeries, "ShiftDepth", cu.storeY(szUOM, "DepthStart", .ShiftDepth), bChangedLine
                  If (IsWirelinePressure) Then
                    UpdateField oRSSeries, "ShiftPressure", cu.storeY(szUOM, "PressureStart", .ShiftPressure), bChangedLine
                  Else
                    UpdateField oRSSeries, "ShiftPressure", .ShiftPressure, bChangedLine
                  End If
               End With
               
               If bChangedLine Then
                  If bPreProcess Then
                     m_DataHasChanged = True
                     GoTo exit_sub
                  End If
                  bChanged = True
                  oRSSeries.Update
               End If
            End If
         End If
      Else
         If Not oSeries.Created And (Not bInserting) Then
            If oSeries.Key <> "" Then
               If bPreProcess Then
                  m_DataHasChanged = True
                  GoTo exit_sub
               End If
               sSql = "DELETE WLPView_PlotSeries " _
                  & " WHERE SeriesID=" & SqlChar(oSeries.Key)
               sSql = sSql & " AND PVPAuto=" & SqlChar(sPVP_ID)    'PVPAuto
            End If
         End If
      End If
      
      If sSql <> "" Then
         bAnythingChanged = True
         RWEB_Open
         cnRweb.Execute sSql
         If oSeries.Created And (Not oSeries.Deleted) Then
            oSeries.Created = False
         End If
         
         RWEB_Close
         
         
      End If
      
   Next
   
   If bChanged Then
      bAnythingChanged = True
      oRSSeries.Filter = ""
      UpdateBatchObject oRSSeries
   End If
'---------------'
' End of Series '
'---------------'
   
   'Trends
   bChanged = False
   For Each oTrend In graMainChart.Trends

      sSql = ""
      'If ((Not oTrend.Deleted) And IsWirelinePressure = True) Or (IsWirelinePressure = False And oTrend.Visible = True) Then
      If (Not oTrend.Deleted) Then
         If oTrend.Key = "" Or bInserting Then
           If oTrend.Key <> "xxGradxx" Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            sSql = "INSERT INTO WLPView_Gradient (PVGAuto,PVAuto,DepthStart,PressureStart,DepthEnd,PressureEnd,Gradient, "
            sSql = sSql & " IsRegression,RSquare,YSection,Slope, Color,Caption,FontName,FontBold,FontColor,FontItalic, "
            sSql = sSql & " FontSize,FontStrikethru,FontUnderline,LineStyle,ShowEquation,ShowInLegend,ShowRSquared,TrendLabel, "
            sSql = sSql & " LineSize,Visible,CaptionOffsetX,CaptionOffsetY,CaptionHasBorder,CaptionBackColor, "
            sSql = sSql & " CaptionBorderColor,TaglineColor,TaglineStyle,CaptionTransparent,ShowGradient,ShowLabel,RegressionType, "
            sSql = sSql & " KeepWithData "
            sSql = sSql & " ) "
            sSql = sSql & " VALUES ( "
            sPVG_ID = CreateGUID
            
           
            oTrend.Key = sPVG_ID
            sSql = sSql & SqlChar(sPVG_ID)            'PVGAuto
            sSql = sSql & "," & SqlChar(m_CurViewID)    'PVAuto
            If (IsWirelinePressure) Then
              sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", oTrend.PointA.Y)      'DepthStart
              sSql = sSql & "," & cu.storeY(szUOM, "PressureStart", oTrend.PointA.X)   'PressureStart
              sSql = sSql & "," & cu.storeY(szUOM, "DepthEnd", oTrend.PointB.Y)        'DepthEnd
              sSql = sSql & "," & cu.storeY(szUOM, "PressureEnd", oTrend.PointB.X)     'PressureEnd
            Else
              sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", oTrend.PointA.Y)      'DepthStart
              sSql = sSql & "," & oTrend.PointA.X   'PressureStart
              sSql = sSql & "," & cu.storeY(szUOM, "DepthEnd", oTrend.PointB.Y)        'DepthEnd
              sSql = sSql & "," & oTrend.PointB.X     'PressureEnd
            End If
            sSql = sSql & "," & cu.storeY(szUOM, "Gradient", oTrend.Gradient)        'Gradient
            sSql = sSql & "," & IIf(oTrend.LinearRegressionLine, "1", "0")
            sSql = sSql & "," & CStr(oTrend.Rsquared)
            sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", oTrend.YSection)
            dblVar = cu.storeY(szUOM, "Gradient", oTrend.Slope)
            sSql = sSql & "," & dblVar
            
            sSql = sSql & "," & CStr(oTrend.Color)
            sSql = sSql & "," & SqlChar(oTrend.Caption)
            sSql = sSql & "," & SqlChar(oTrend.Font.FontName)
            sSql = sSql & "," & IIf(oTrend.Font.Bold, "1", "0")
            sSql = sSql & "," & CStr(oTrend.Font.Color)
            sSql = sSql & "," & IIf(oTrend.Font.Italic, "1", "0")
            sSql = sSql & "," & CStr(oTrend.Font.Size)
            sSql = sSql & "," & IIf(oTrend.Font.Strikethru, "1", "0")
            sSql = sSql & "," & IIf(oTrend.Font.Underline, "1", "0")
            sSql = sSql & "," & CStr(oTrend.LineStyle)
            sSql = sSql & "," & IIf(oTrend.ShowEquation, "1", "0")
            sSql = sSql & "," & IIf(oTrend.ShowInLegend, "1", "0")
            sSql = sSql & "," & IIf(oTrend.ShowRSquared, "1", "0")
            sSql = sSql & "," & SqlChar(oTrend.TrendLabel)
            sSql = sSql & "," & CStr(oTrend.Size)
            sSql = sSql & "," & IIf(oTrend.Visible, "1", "0")
            sSql = sSql & "," & CStr(oTrend.CaptionOffsetX)
            sSql = sSql & "," & CStr(oTrend.CaptionOffsetY)
            sSql = sSql & "," & IIf(oTrend.CaptionBorder, "1", "0")
            sSql = sSql & "," & CStr(oTrend.CaptionBackColor)
            sSql = sSql & "," & CStr(oTrend.CaptionBorderColor)
            sSql = sSql & "," & CStr(oTrend.TagLineColor)
            sSql = sSql & "," & CStr(oTrend.TagLineStyle)
            sSql = sSql & "," & IIf(oTrend.CaptionTransparent, "1", "0")
            sSql = sSql & "," & IIf(oTrend.ShowGradient, "1", "0")
            sSql = sSql & "," & IIf(oTrend.showLabel, "1", "0")
            sSql = sSql & "," & CStr(oTrend.RegressionType)
            sSql = sSql & "," & IIf(oTrend.KeepWithData, "1", "0")
            
            sSql = sSql & ")"
            
            
           End If
         Else
          If oTrend.Key <> "xxGradxx" Then
            oRSGrad.Filter = "PVGAuto=" & SqlChar(oTrend.Key)
            If Not oRSGrad.EOF Then
               bChangedLine = False
               
               dblVar = cu.storeY(szUOM, "DepthStart", oTrend.PointA.Y)     'DepthStart
               UpdateField oRSGrad, "DepthStart", dblVar, bChangedLine
            
               If (IsWirelinePressure) Then
                dblVar = cu.storeY(szUOM, "PressureStart", oTrend.PointA.X)  'PressureStart
              Else
                dblVar = oTrend.PointA.X  'PressureStart
              End If
               UpdateField oRSGrad, "PressureStart", dblVar, bChangedLine
            
               dblVar = cu.storeY(szUOM, "DepthEnd", oTrend.PointB.Y)        'DepthEnd
               UpdateField oRSGrad, "DepthEnd", dblVar, bChangedLine
            
              If (IsWirelinePressure) Then
               dblVar = cu.storeY(szUOM, "PressureEnd", oTrend.PointB.X)      'PressureEnd
              Else
                dblVar = oTrend.PointB.X      'PressureEnd
              End If
               UpdateField oRSGrad, "PressureEnd", dblVar, bChangedLine
            
               
               If bChangedLine Then
                  dblVar = cu.storeY(szUOM, "DepthStart", oTrend.YSection)         'YSection
                  UpdateField oRSGrad, "YSection", dblVar, bChangedLine
               End If
               
               UpdateField oRSGrad, "RSquare", oTrend.Rsquared, bChangedLine
            
            'sSQL = sSQL & "," & CStr(oTrend.Rsquared)
            'sSQL = sSQL & "," & cu.storeY(szUOM, "DepthStart", oTrend.YSection)
            'dblVar = cu.storeY(szUOM, "Gradient", oTrend.Slope)
            'sSQL = sSQL & "," & dblVar
            
               dblVar = cu.storeY(szUOM, "Gradient", oTrend.Gradient)        'Gradient
               UpdateField oRSGrad, "Gradient", dblVar, bChangedLine
               If bChangedLine Then
                  dblVar = cu.storeY(szUOM, "Gradient", oTrend.Slope)         'Slope
                  UpdateField oRSGrad, "Slope", dblVar, bChangedLine
               
                  UpdateField oRSGrad, "Caption", oTrend.Caption, bChangedLine
               End If
               
               UpdateField oRSGrad, "Color", oTrend.Color, bChangedLine
               UpdateField oRSGrad, "FontName", oTrend.Font.FontName, bChangedLine
               UpdateField oRSGrad, "FontBold", oTrend.Font.Bold, bChangedLine
               UpdateField oRSGrad, "FontColor", oTrend.Font.Color, bChangedLine
               UpdateField oRSGrad, "FontItalic", oTrend.Font.Italic, bChangedLine
               UpdateField oRSGrad, "FontSize", oTrend.Font.Size, bChangedLine
               UpdateField oRSGrad, "FontStrikethru", oTrend.Font.Strikethru, bChangedLine
               UpdateField oRSGrad, "FontUnderline", oTrend.Font.Underline, bChangedLine
               UpdateField oRSGrad, "LineStyle", oTrend.LineStyle, bChangedLine
               UpdateField oRSGrad, "ShowEquation", oTrend.ShowEquation, bChangedLine
               UpdateField oRSGrad, "ShowInLegend", oTrend.ShowInLegend, bChangedLine
               UpdateField oRSGrad, "ShowRSquared", oTrend.ShowRSquared, bChangedLine
               UpdateField oRSGrad, "TrendLabel", oTrend.TrendLabel, bChangedLine
               UpdateField oRSGrad, "LineSize", oTrend.Size, bChangedLine
               UpdateField oRSGrad, "Visible", oTrend.Visible, bChangedLine
               
               UpdateField oRSGrad, "CaptionOffsetX", oTrend.CaptionOffsetX, bChangedLine
               UpdateField oRSGrad, "CaptionOffsetY", oTrend.CaptionOffsetY, bChangedLine
               UpdateField oRSGrad, "CaptionHasBorder", oTrend.CaptionBorder, bChangedLine
               UpdateField oRSGrad, "CaptionBackColor", oTrend.CaptionBackColor, bChangedLine
               UpdateField oRSGrad, "CaptionBorderColor", oTrend.CaptionBorderColor, bChangedLine
               UpdateField oRSGrad, "TaglineColor", oTrend.TagLineColor, bChangedLine
               UpdateField oRSGrad, "TaglineStyle", oTrend.TagLineStyle, bChangedLine
               UpdateField oRSGrad, "CaptionTransparent", oTrend.CaptionTransparent, bChangedLine
               UpdateField oRSGrad, "ShowGradient", oTrend.ShowGradient, bChangedLine
               UpdateField oRSGrad, "ShowLabel", oTrend.showLabel, bChangedLine
               UpdateField oRSGrad, "RegressionType", oTrend.RegressionType, bChangedLine
               UpdateField oRSGrad, "KeepWithData", oTrend.KeepWithData, bChangedLine
               
               If bChangedLine Then
                  If bPreProcess Then
                     m_DataHasChanged = True
                     GoTo exit_sub
                  End If
                  bChanged = True
                  oRSGrad.Update
               End If
               
            End If
          
          End If
         
         End If
      Else
         If oTrend.Key <> "" And (Not bInserting) Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            sSql = "DELETE WLPView_GradientPoints WHERE PVGAuto=" & SqlChar(oTrend.Key)
            RWEB_Open
            cnRweb.Execute sSql
            RWEB_Close
            
            sSql = "DELETE WLPView_Gradient " _
               & " WHERE PVGAuto=" & SqlChar(oTrend.Key)
         End If
      End If
      
      If sSql <> "" Then
         bAnythingChanged = True
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
      End If
   Next

   If bChanged Then
      bAnythingChanged = True
      oRSGrad.Filter = ""
      UpdateBatchObject oRSGrad
   End If


   'Trend Points
   bChanged = False
   bChangedLine = False
   
   For Each oTrend In graMainChart.Trends
      sSql = ""
      If (oTrend.Key <> "xxGradxx") And (Not IsEmpty(oTrend.Key)) Then
         If (Not oTrend.Deleted) Then
            'Get Trend Points
            sSql = "SELECT * FROM WLPView_GradientPoints "
            sSql = sSql & " WHERE PVGAuto=" & SqlChar(oTrend.Key)
            Set oRSGradPts = New ADODB.Recordset
            RWEB_Open
            oRSGradPts.open sSql, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
            Set oRSGradPts.ActiveConnection = Nothing
            RWEB_Close
            
            sSql = ""
            For Each oPoint In oTrend.Points
               If Not oPoint.Deleted Then
                  If oPoint.IsNew Or bInserting Then
                     If bPreProcess Then
                        m_DataHasChanged = True
                        GoTo exit_sub
                     End If
                     
                     If Not bInserting Then
                        oRSGradPts.Filter = "PVGAuto=" & SqlChar(oTrend.Key) & " AND PointID=" & SqlChar(oPoint.Key)
                        If Not oRSGradPts.EOF Then
                           oRSGradPts.Delete
                           bChanged = True
                        End If
                     End If
                     
      'UpdateBatchObject oRSGradPts
                     
                     sSql = "INSERT INTO WLPView_GradientPoints (PVGPAuto,PVGAuto,Xcor,Ycor,PointID) "
                     sSql = sSql & " VALUES ("
                     oPoint.RecID = CreateGUID
                     sSql = sSql & " " & SqlChar(oPoint.RecID)
                     sSql = sSql & "," & SqlChar(oTrend.Key)
                     If (IsWirelinePressure) Then
                      sSql = sSql & "," & CStr(cu.storeY(szUOM, "PressureStart", oPoint.X))
                    Else
                      sSql = sSql & "," & CStr(oPoint.X)
                    End If
                     sSql = sSql & "," & CStr(cu.storeY(szUOM, "DepthStart", oPoint.Y))
                     sSql = sSql & "," & SqlChar(Left$(oPoint.Key, 40))
                     sSql = sSql & ")"
                     
                     
                     oPoint.IsNew = False
                  Else
                     oRSGradPts.Filter = "PVGPAuto=" & SqlChar(oPoint.RecID)
                     If Not oRSGradPts.EOF Then
                        bChangedLine = False
                        
                        If (IsWirelinePressure) Then
                          UpdateField oRSGradPts, "Xcor", cu.storeY(szUOM, "PressureStart", oPoint.X), bChangedLine
                        Else
                          UpdateField oRSGradPts, "Xcor", oPoint.X, bChangedLine
                        End If
                        UpdateField oRSGradPts, "Ycor", cu.storeY(szUOM, "DepthStart", oPoint.Y), bChangedLine
                        UpdateField oRSGradPts, "PointID", Left$(oPoint.Key, 40), bChangedLine
                        
                        If bChangedLine Then
                           If bPreProcess Then
                              m_DataHasChanged = True
                              GoTo exit_sub
                           End If
                           bChanged = True
                           oRSGradPts.Update
                        End If
                        
                     End If
                  End If
               Else
                  If Not oPoint.IsNew And (Not bInserting) Then
                     If bPreProcess Then
                        m_DataHasChanged = True
                        GoTo exit_sub
                     End If
                     sSql = "DELETE WLPView_GradientPoints "
                     sSql = sSql & " WHERE PVGPAuto=" & SqlChar(oPoint.RecID)
                  End If
               End If
            
               If sSql <> "" Then
                  bAnythingChanged = True
                  RWEB_Open
                  cnRweb.Execute sSql
                  RWEB_Close
                  sSql = ""
               End If
            Next
'
            If bChanged Then
               bAnythingChanged = True
               oRSGradPts.Filter = ""
               UpdateBatchObject oRSGradPts
            End If
         Else
            If oTrend.Key <> "" And (Not bInserting) Then
               If bPreProcess Then
                  m_DataHasChanged = True
                  GoTo exit_sub
               End If
               sSql = "DELETE WLPView_GradientPoints "
               sSql = sSql & " WHERE PVGAuto=" & SqlChar(oTrend.Key)
            End If
         End If
      End If
      
      If sSql <> "" Then
         bAnythingChanged = True
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         sSql = ""
      End If
   Next
   
   If bChanged Then
      bAnythingChanged = True
'      oRSGradPts.Filter = ""
'      UpdateBatchObject oRSGradPts
   End If
   
   
   'TextObjects
   bChanged = False
   For Each oText In graMainChart.TextObjects

      sSql = ""
      If (Not oText.Deleted) Then
         If oText.Key = "" Or bInserting Or oText.IsNew Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            sSql = "INSERT INTO WLPView_Text (PVTAuto,PVAuto,DepthStart,PressureStart, "
            sSql = sSql & " Caption,FontName,FontBold,FontColor,FontItalic, "
            sSql = sSql & " FontSize,FontStrikethru,FontUnderline, "
            sSql = sSql & " Visible,HasBorder,BackColor, "
            sSql = sSql & " BorderColor,Transparent "
            sSql = sSql & " ) "
            sSql = sSql & " VALUES ( "
            sPVT_ID = CreateGUID
            oText.Key = sPVT_ID
            oText.IsNew = False
            sSql = sSql & SqlChar(sPVT_ID)            'PVTAuto
            sSql = sSql & "," & SqlChar(m_CurViewID)    'PVAuto
            sSql = sSql & "," & cu.storeY(szUOM, "DepthStart", oText.Y)       'DepthStart
            If (IsWirelinePressure) Then
              sSql = sSql & "," & cu.storeY(szUOM, "PressureStart", oText.X)   'PressureStart
            Else
              sSql = sSql & "," & oText.X   'PressureStart
            End If
            
            sSql = sSql & "," & SqlChar(oText.Caption)
            sSql = sSql & "," & SqlChar(oText.Font.FontName)
            sSql = sSql & "," & IIf(oText.Font.Bold, "1", "0")
            sSql = sSql & "," & CStr(oText.Font.Color)
            sSql = sSql & "," & IIf(oText.Font.Italic, "1", "0")
            sSql = sSql & "," & CStr(oText.Font.Size)
            sSql = sSql & "," & IIf(oText.Font.Strikethru, "1", "0")
            sSql = sSql & "," & IIf(oText.Font.Underline, "1", "0")
            sSql = sSql & "," & IIf(oText.Visible, "1", "0")
            sSql = sSql & "," & IIf(oText.Border, "1", "0")
            sSql = sSql & "," & CStr(oText.BackColor)
            sSql = sSql & "," & CStr(oText.BorderColor)
            sSql = sSql & "," & IIf(oText.Transparent, "1", "0")
            sSql = sSql & ")"
            
            
         Else
            oRSText.Filter = "PVTAuto=" & SqlChar(oText.Key)
            If Not oRSText.EOF Then
               bChangedLine = False
               
               dblVar = cu.storeY(szUOM, "DepthStart", oText.Y)     'DepthStart
               UpdateField oRSText, "DepthStart", dblVar, bChangedLine
            
              If (IsWirelinePressure) Then
               dblVar = cu.storeY(szUOM, "PressureStart", oText.X)  'PressureStart
              Else
                dblVar = oText.X  'PressureStart
              End If
               UpdateField oRSText, "PressureStart", dblVar, bChangedLine
            
               UpdateField oRSText, "Caption", oText.Caption, bChangedLine
               UpdateField oRSText, "FontName", oText.Font.FontName, bChangedLine
               UpdateField oRSText, "FontBold", oText.Font.Bold, bChangedLine
               UpdateField oRSText, "FontColor", oText.Font.Color, bChangedLine
               UpdateField oRSText, "FontItalic", oText.Font.Italic, bChangedLine
               UpdateField oRSText, "FontSize", oText.Font.Size, bChangedLine
               UpdateField oRSText, "FontStrikethru", oText.Font.Strikethru, bChangedLine
               UpdateField oRSText, "FontUnderline", oText.Font.Underline, bChangedLine
               UpdateField oRSText, "Visible", oText.Visible, bChangedLine
               UpdateField oRSText, "HasBorder", oText.Border, bChangedLine
               UpdateField oRSText, "BackColor", oText.BackColor, bChangedLine
               UpdateField oRSText, "BorderColor", oText.BorderColor, bChangedLine
               UpdateField oRSText, "Transparent", oText.Transparent, bChangedLine
               
               If bChangedLine Then
                  If bPreProcess Then
                     m_DataHasChanged = True
                     GoTo exit_sub
                  End If
                  bChanged = True
                  oRSText.Update
               End If
               
            End If
         End If
      Else
         If oText.Key <> "" And (Not bInserting) Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            sSql = "DELETE WLPView_Text " _
               & " WHERE PVTAuto=" & SqlChar(oText.Key)
         End If
      End If
      
      If sSql <> "" Then
         bAnythingChanged = True
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
         
      End If
   Next

   If bChanged Then
      bAnythingChanged = True
      oRSText.Filter = ""
      UpdateBatchObject oRSText
   End If
   
   
   'Line Objects
   bChanged = False
   For Each oLineObj In graMainChart.LineObjects

      sSql = ""
      If Not oLineObj.Deleted Then
         If oLineObj.Key = "" Or bInserting Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            sSql = "INSERT INTO WLPView_Line (PVLAuto,PVAuto,DepthStart,PressureStart,DepthEnd,PressureEnd, "
            sSql = sSql & " Color,Label,FontName,FontBold,FontColor,FontItalic, "
            sSql = sSql & " FontSize,FontStrikethru,FontUnderline,LineStyle, "
            sSql = sSql & " LineSize,Visible,CaptionOffsetX,CaptionOffsetY,CaptionHasBorder,CaptionBackColor, "
            sSql = sSql & " CaptionBorderColor,TaglineColor,TaglineStyle,CaptionTransparent,ShowLabel,LineType, "
            sSql = sSql & " AlignHoriz,AlignVert "
            sSql = sSql & " ) "
            sSql = sSql & " VALUES ( "
            sPVL_ID = CreateGUID
            oLineObj.Key = sPVL_ID
            sSql = sSql & SqlChar(sPVL_ID)            'PVLAuto
            sSql = sSql & "," & SqlChar(m_CurViewID)    'PVAuto
            If (IsWirelinePressure) Then
              sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oLineObj.PointA.Y)      'DepthStart
              sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", oLineObj.PointA.X)   'PressureStart
              sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthEnd", oLineObj.PointB.Y)        'DepthEnd
              sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureEnd", oLineObj.PointB.X)     'PressureEnd
            Else
              sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oLineObj.PointA.Y)      'DepthStart
              sSql = sSql & "," & oLineObj.PointA.X   'PressureStart
              sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthEnd", oLineObj.PointB.Y)        'DepthEnd
              sSql = sSql & "," & oLineObj.PointB.X     'PressureEnd
            End If
            sSql = sSql & "," & CStr(oLineObj.Color)
            sSql = sSql & "," & SqlChar(oLineObj.Label)
            sSql = sSql & "," & SqlChar(oLineObj.Font.FontName)
            sSql = sSql & "," & IIf(oLineObj.Font.Bold, "1", "0")
            sSql = sSql & "," & CStr(oLineObj.Font.Color)
            sSql = sSql & "," & IIf(oLineObj.Font.Italic, "1", "0")
            sSql = sSql & "," & CStr(oLineObj.Font.Size)
            sSql = sSql & "," & IIf(oLineObj.Font.Strikethru, "1", "0")
            sSql = sSql & "," & IIf(oLineObj.Font.Underline, "1", "0")
            sSql = sSql & "," & CStr(oLineObj.LineStyle)
            sSql = sSql & "," & CStr(oLineObj.Size)
            sSql = sSql & "," & IIf(oLineObj.Visible, "1", "0")
            sSql = sSql & "," & CStr(oLineObj.CaptionOffsetX)
            sSql = sSql & "," & CStr(oLineObj.CaptionOffsetY)
            sSql = sSql & "," & IIf(oLineObj.CaptionBorder, "1", "0")
            sSql = sSql & "," & CStr(oLineObj.CaptionBackColor)
            sSql = sSql & "," & CStr(oLineObj.CaptionBorderColor)
            sSql = sSql & "," & CStr(oLineObj.TagLineColor)
            sSql = sSql & "," & CStr(oLineObj.TagLineStyle)
            sSql = sSql & "," & IIf(oLineObj.CaptionTransparent, "1", "0")
            sSql = sSql & "," & IIf(oLineObj.showLabel, "1", "0")
            sSql = sSql & "," & CStr(oLineObj.LineType)
            sSql = sSql & "," & CStr(oLineObj.CaptionHzAlign)
            sSql = sSql & "," & CStr(oLineObj.CaptionVertAlign)
            
            sSql = sSql & ")"
            
         Else
            oRSLineObj.Filter = "PVLAuto=" & SqlChar(oLineObj.Key)
            If Not oRSLineObj.EOF Then
               bChangedLine = False
               
               dblVar = cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oLineObj.PointA.Y)     'DepthStart
               UpdateField oRSLineObj, "DepthStart", dblVar, bChangedLine
              
              If (IsWirelinePressure) Then
               dblVar = cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", oLineObj.PointA.X)  'PressureStart
              Else
                dblVar = oLineObj.PointA.X  'PressureStart
              End If
               UpdateField oRSLineObj, "PressureStart", dblVar, bChangedLine
            
               dblVar = cu.storeY("Wireline_Pressure_Gradient_Table", "DepthEnd", oLineObj.PointB.Y)        'DepthEnd
               UpdateField oRSLineObj, "DepthEnd", dblVar, bChangedLine
              
              If (IsWirelinePressure) Then
               dblVar = cu.storeY("Wireline_Pressure_Gradient_Table", "PressureEnd", oLineObj.PointB.X)      'PressureEnd
              Else
                dblVar = oLineObj.PointB.X      'PressureEnd
              End If
               UpdateField oRSLineObj, "PressureEnd", dblVar, bChangedLine
            
               UpdateField oRSLineObj, "Color", oLineObj.Color, bChangedLine
               UpdateField oRSLineObj, "Label", oLineObj.Label, bChangedLine
               UpdateField oRSLineObj, "FontName", oLineObj.Font.FontName, bChangedLine
               UpdateField oRSLineObj, "FontBold", oLineObj.Font.Bold, bChangedLine
               UpdateField oRSLineObj, "FontColor", oLineObj.Font.Color, bChangedLine
               UpdateField oRSLineObj, "FontItalic", oLineObj.Font.Italic, bChangedLine
               UpdateField oRSLineObj, "FontSize", oLineObj.Font.Size, bChangedLine
               UpdateField oRSLineObj, "FontStrikethru", oLineObj.Font.Strikethru, bChangedLine
               UpdateField oRSLineObj, "FontUnderline", oLineObj.Font.Underline, bChangedLine
               UpdateField oRSLineObj, "LineStyle", oLineObj.LineStyle, bChangedLine
               UpdateField oRSLineObj, "LineSize", oLineObj.Size, bChangedLine
               UpdateField oRSLineObj, "Visible", oLineObj.Visible, bChangedLine
               
               UpdateField oRSLineObj, "CaptionOffsetX", oLineObj.CaptionOffsetX, bChangedLine
               UpdateField oRSLineObj, "CaptionOffsetY", oLineObj.CaptionOffsetY, bChangedLine
               UpdateField oRSLineObj, "CaptionHasBorder", oLineObj.CaptionBorder, bChangedLine
               UpdateField oRSLineObj, "CaptionBackColor", oLineObj.CaptionBackColor, bChangedLine
               UpdateField oRSLineObj, "CaptionBorderColor", oLineObj.CaptionBorderColor, bChangedLine
               UpdateField oRSLineObj, "TaglineColor", oLineObj.TagLineColor, bChangedLine
               UpdateField oRSLineObj, "TaglineStyle", oLineObj.TagLineStyle, bChangedLine
               UpdateField oRSLineObj, "CaptionTransparent", oLineObj.CaptionTransparent, bChangedLine
               UpdateField oRSLineObj, "ShowLabel", oLineObj.showLabel, bChangedLine
               UpdateField oRSLineObj, "LineType", oLineObj.LineType, bChangedLine
               UpdateField oRSLineObj, "AlignHoriz", oLineObj.CaptionHzAlign, bChangedLine
               UpdateField oRSLineObj, "AlignVert", oLineObj.CaptionVertAlign, bChangedLine
               
               If bChangedLine Then
                  If bPreProcess Then
                     m_DataHasChanged = True
                     GoTo exit_sub
                  End If
                  bChanged = True
                  oRSLineObj.Update
               End If
               
            End If
         End If
      Else
         If oLineObj.Key <> "" And (Not bInserting) Then
            If bPreProcess Then
               m_DataHasChanged = True
               GoTo exit_sub
            End If
            sSql = "DELETE WLPView_Line " _
               & " WHERE PVLAuto=" & SqlChar(oLineObj.Key)
         End If
      End If
      
      If sSql <> "" Then
         bAnythingChanged = True
         RWEB_Open
         cnRweb.Execute sSql
         RWEB_Close
         
      End If
   Next

   If bChanged Then
      bAnythingChanged = True
      oRSLineObj.Filter = ""
      UpdateBatchObject oRSLineObj
   End If
   
   
   'Finish up
   If bAnythingChanged And Not bInserting Then
      sSql = "UPDATE WLPView "
      sSql = sSql & " SET Modified = GETDATE() "
      sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
   End If
   
   If m_Definitive And (bInserting Or bDefinitiveChanged) Then
      sSql = "UPDATE WLPView "
      sSql = sSql & " SET Definitive=0 "
      sSql = sSql & " ,Modified = GETDATE() "
      sSql = sSql & " WHERE WRAuto=" & SqlChar(frmWLPressureHeader.lCurrentLoggingRun)
      sSql = sSql & " AND PVAuto<>" & SqlChar(m_CurViewID)
      sSql = sSql & " AND Definitive<>0"
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
   End If
   
   
   If (bInserting Or bAnythingChanged) Then
      ReleaseObject ors
      sSql = "SELECT PVAuto,UserID,Descr,Definitive,Created,SU.sec_UserName,Modified,V.UserID "
      sSql = sSql & " FROM WLPView V INNER JOIN tblSecurity_User SU ON V.UserID=SU.Sec_User"
      sSql = sSql & " WHERE V.PVAuto=" & SqlChar(m_CurViewID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      If ors.State <> adStateClosed Then
         If Not ors.EOF Then
            m_GotProperties = True
            If Not IsNull(ors.Fields("Descr").value) Then
               m_Description = ors.Fields("Descr").value
            Else
               m_Description = ""
            End If
            
            If Not IsNull(ors.Fields("Definitive").value) Then
               m_Definitive = (ors.Fields("Definitive").value <> 0)
            Else
               m_Definitive = False
            End If
         
            If Not IsNull(ors.Fields("Created").value) Then
               m_DateCreated = Format$(ors.Fields("Created").value, "dd-Mmm-yyyy HH:nn")
            Else
               m_DateCreated = ""
            End If
         
            If Not IsNull(ors.Fields("sec_UserName").value) Then
               m_UserCreated = ors.Fields("sec_UserName").value
            Else
               m_UserCreated = ""
            End If
         
            If Not IsNull(ors.Fields("UserID").value) Then
               m_UserIDCreated = ors.Fields("UserID").value
            Else
               m_UserIDCreated = ""
            End If
         
            If Not IsNull(ors.Fields("Modified").value) Then
               m_DateModified = Format$(ors.Fields("Modified").value, "dd-Mmm-yyyy HH:nn")
            Else
               m_DateModified = ""
            End If
         
            graMainChart.Text_ViewTitle = "View: " & m_Description
            graMainChart.Text_Author = "Author: " & m_UserCreated
            graMainChart.Text_Created = "Created: " & m_DateCreated
            graMainChart.Text_Modified = "Modified: " & m_DateModified
         
         End If
      End If
      RWEB_Close
      
      graMainChart.Refresh
   End If
   
'xxx
'Remove all deleted objects
'   For Each oTrend In graMainChart.Trends
'      For Each oPoint In oTrend.Points
'         If oPoint.Deleted Then
'            oTrend.Points.Remove oPoint.Key
'         End If
'      Next
'      If oTrend.Deleted Then
'         graMainChart.Trends.Remove oTrend.Key
'      End If
'   Next
   
   'Update last view used
   OpenSettingsRS sLocalPath
   UpdateSettingInRS App.Title, "PressureView", lCurrentLoggingRun, m_CurViewID
   SaveSettingsRS
   CloseSettingsRS
   
   'Reload it to clean up deleted objects
   sTempViewID = m_CurViewID
      
   graMainChart.UnselectAll
   NewView m_CurViewID, m_GroupSeries, graMainChart, m_GotProperties, m_Description, m_Definitive, m_DateCreated, m_UserCreated, _
    graGamma
    
   InitPressureGraph m_Description, m_UserCreated, m_DateCreated, m_DateModified, graMainChart, mvarAllowDragLines, cu, _
    graGamma
    
   m_CurViewID = sTempViewID
   
   If Not m_IsFormClosing Then
      LoadTheView lCurrentLoggingRun, m_CurViewID, FormName, sStatusFilter, m_GotProperties, m_Description, m_Definitive, m_DateCreated, _
        m_UserCreated, m_UserIDCreated, m_DateModified, m_GroupSeries, sSelectID, graMainChart, cu, m_DrawFromLoadView, graGamma, bAutoScale, _
        sSuiteNo, sRunNo, sSelectIDArr, "ALL" 'pCurrentType
        
        
   End If
   graMainChart.Refresh
   
exit_sub:
   ReleaseObject oRSLineObj
   ReleaseObject oRSText
   ReleaseObject oRSFonts
   ReleaseObject oRSPlot
   ReleaseObject oRSGrad
   ReleaseObject oRSGradPts
   ReleaseObject ors
   RWEB_Close
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   If bPreProcess Then
      m_DataHasChanged = False
      Resume exit_sub
   End If
   LogError Err.Number, Err.Description, FormName & ".SaveView()"
   If bInserting Then
      m_CurViewID = ""
   End If
   Resume exit_sub
Resume
End Sub

Public Sub ViewProperties(Form As Form, m_Description As String, m_Definitive As Boolean, m_DateCreated As String, m_UserCreated As String, _
  m_DateModified As String, m_GotProperties As Boolean, Secure As Boolean)

Dim ofrmProp As frmWLPressureViewProperies
   
   Set ofrmProp = New frmWLPressureViewProperies
      
   ofrmProp.Description = m_Description
   ofrmProp.Definitive = m_Definitive
   
   If (CustomCaption <> "") Then
     ofrmProp.Title = CustomCaption
   End If
   
   ofrmProp.UseDefinitive = AllowDefinitiveDefinition
   
   'If m_CurViewID <> "" Then
      ofrmProp.DateCreated = m_DateCreated
      ofrmProp.UserCreated = m_UserCreated
      ofrmProp.DateModified = m_DateModified
   'Else
   '   ofrmProp.Definitive = m_Definitive
   '   ofrmProp.Definitive = m_Definitive
   'End If
   
   If Secure Then
    ofrmProp.OKButton.Enabled = objCurrentUser.HasAccess(PressureTemplateSave)
   Else
    ofrmProp.OKButton.Enabled = True
   End If
   
   
   ofrmProp.Show vbModal, Form
   
   If ofrmProp.ReturnOK Then
      m_GotProperties = True
      m_Description = ofrmProp.Description
      m_Definitive = ofrmProp.Definitive
   End If

End Sub

Private Sub UpdateField(ors As ADODB.Recordset, sFldName As String, vPropVal As Variant, bChangedFlag As Boolean)
Dim oField As ADODB.Field

   Set oField = ors.Fields(sFldName)
   
   If oField.Type = adBoolean Then
      
      If Not IsNull(oField.value) Then
         If oField.value <> 0 Then
            If Not vPropVal Then
               oField.value = vPropVal
               bChangedFlag = True
            End If
         Else
            If vPropVal Then
               oField.value = vPropVal
               bChangedFlag = True
            End If
         End If
      Else
         oField.value = vPropVal
         bChangedFlag = True
      End If
   
   Else
      If Not IsNull(oField.value) Then
         If oField.Type = adDouble Then
            'If sFldName = "Slope" Then
            '   If Format(oField.Value, "0.00") <> Format(vPropVal, "0.00") Then
            '      oField.Value = vPropVal
            '      bChangedFlag = True
            '   End If
            'Else
               If Format(oField.value, "0.00000") <> Format(vPropVal, "0.00000") Then
                  oField.value = vPropVal
                  bChangedFlag = True
               End If
            'End If
         Else
            If oField.value <> vPropVal Then
               oField.value = vPropVal
               bChangedFlag = True
            End If
         End If
      Else
         oField.value = vPropVal
         bChangedFlag = True
      End If
  
   End If
End Sub

Private Sub UpdateBatchObject(obj As ADODB.Recordset)
   If obj.State <> adStateClosed Then
      RWEB_Open
      Set obj.ActiveConnection = cnRweb
      obj.UpdateBatch
      RWEB_Close
   End If
End Sub

Public Sub NewView(m_CurViewID As String, m_GroupSeries As Integer, graMainChart As PDSIGraph, m_GotProperties As Boolean, _
  m_Description As String, m_Definitive As Boolean, m_DateCreated As String, m_UserCreated As String, graGamma As PDSIGraph)
  
   m_CurViewID = ""
   
   'm_GroupSeries = 0 'Default Well
   m_GroupSeries = 1  'Default Hole
   'graMainChart.Trends(1).

   graMainChart.InitTools
   graMainChart.UnselectAll
   
   Do While graMainChart.Trends.Count > 0
      graMainChart.Trends.Remove 1
   Loop

   Do While graMainChart.Series.Count > 0
      graMainChart.Series.Remove 1
   Loop

   Do While graMainChart.TextObjects.Count > 0
      graMainChart.TextObjects.Remove 1
   Loop

   Do While graMainChart.Lines.Count > 0
      graMainChart.Lines.Remove 1
   Loop

   Do While graMainChart.LineObjects.Count > 0
      graMainChart.LineObjects.Remove 1
   Loop

   With graMainChart.GraphText
      .Visible = True
      .HAlign = hAlignRight
      .TitleMask = tmWellName
      .SubTitleMask = tmSuite
      .TextMask = tmView Or tmAuthor Or tmCreated Or tmModified
   End With
   
   With graMainChart.GraphLegend
      .VAlign = vAlignBottom
      .HAlign = hAlignLeft
      .Visible = True
      
      .Font.FontName = "Arial"
      .Font.Size = 8 '9
   End With

   graMainChart.Refresh

   m_GotProperties = False

   m_Description = ""
   m_Definitive = False
   m_DateCreated = ""
   m_UserCreated = ""

   SyncGamma graGamma, graMainChart
End Sub

Public Sub InitPressureGraph(m_Description As String, m_UserCreated As String, m_DateCreated As String, m_DateModified As String, _
  graMainChart As PDSIGraph, mvarAllowDragLines As Boolean, cu As PDSIUOM.UOM, graGamma As PDSIGraph)
   
   m_Description = ""
   m_UserCreated = ""
   m_DateCreated = ""
   m_DateModified = ""

   With graMainChart
      .InitGraph
      
      .AllowConfiguration = True
      
      .AllowDragLines = mvarAllowDragLines
      
      .ChartLabel.Visible = False
      .ChartLabel.Font.FontName = "Arial"
      .ChartLabel.Font.Size = 10
      .ChartLabel.Font.Bold = True
      .ChartLabel.Font.Italic = False
      
      .TrendLabelContents = tlGradient
      
      'X - Axis
      With .XAxisLabel
         '.ShowLabel = True
         .Caption = "Pressure (" & cu.Label("Wireline_Pressure_Data_Table", "FSIP_psia") & ")"   'psia
         .Font.FontName = "Arial"
         .Font.Size = 8
         .Font.Bold = True
         .Font.Italic = False
         '.Font.Color = vbBlue
      End With
   
      'Y - Axis
      With .YAxisLabel
         '.ShowLabel = False
         .Caption = "Depth (" & cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS") & " TVD" & Current.Well.ElevationCode & ")" 'SS)" 'ft
         .Font.FontName = "Arial"
         .Font.Size = 8
         .Font.Bold = True
         .Font.Italic = False
      End With
      
      With .XAxis
'         .min = 0
'         .Max = 1600
'         .Unit = .Max / 10
         .MinorAxisLineStyle = vbSolid 'vbDot
         .MinorUnit = .unit / 5
         .ShowMinorGridlines = True 'False
         .MinorAxisColor = &HFFC0C0 'vbBlue
      End With
      
      With .YAxis
'         .min = 0
'         .Max = 3000
'         .Unit = .Max / 10
         .MinorAxisLineStyle = vbSolid 'vbDot
         .MinorUnit = .unit / 5
         .ShowMinorGridlines = True
         .MinorAxisColor = &HFFC0C0 'vbBlue
         .Reverse = True
      End With
      
      With .GraphText
         .Visible = True
         .HAlign = hAlignRight
         .TitleMask = tmWellName
         .SubTitleMask = tmSuite
         .TextMask = tmView Or tmAuthor Or tmCreated Or tmModified
      End With
      
      With .GraphLegend
         .VAlign = vAlignBottom
         .HAlign = hAlignLeft
         .Visible = True
         
         .Font.FontName = "Arial"
         .Font.Size = 8 '9
      End With
   End With
   
   With graMainChart
      With .YAxis
         '.ShowGridlines = False
         '.ShowMinorGridlines = False
         .AxisTickMark = tmNone
         .MinorAxisTickMark = tmNone
         If (graGamma Is Nothing) Then
          .ShowScale = True
         Else
          .ShowScale = Not graGamma.Visible 'False
         End If
      End With
         
      '.YAxisLabel.Visible = Not graGamma.Visible 'False
      If (Not graGamma Is Nothing) Then
        If Not graGamma.Visible Then
           .YAxisLabel.Visible = True
        End If
      End If
   End With


End Sub

Public Sub LoadTheView(lCurrentLoggingRun As String, m_CurViewID As String, FormName As String, sStatusFilter As String, _
  m_GotProperties As Boolean, m_Description As String, m_Definitive As Boolean, m_DateCreated As String, m_UserCreated As String, _
  m_UserIDCreated As String, m_DateModified As String, m_GroupSeries As Integer, sSelectID As String, graMainChart As PDSIGraph, _
  cu As UOM, m_DrawFromLoadView As Boolean, graGamma As PDSIGraph, bAutoScale As Boolean, sSuiteNo As String, sRunNo As String, _
  sSelectIDArr() As String, Optional pCurrentType As String = SWIRELINE)
  
Dim ors As ADODB.Recordset
Dim sSql As String
Dim oTrend As CTrend
Dim oTextObj As CTextObj
Dim oSeries As CSeries
Dim oLineObj As CLineObj
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint
'Dim sTempViewID As String
'
'Dim ofrmSelect As frmWLPressureViewSelect
Dim sPVPAuto As String
Dim sXAxisID As String
Dim sYAxisID As String
Dim sSeriesLabel As String
Dim sTrendLabel As String
Dim sKey As String
Dim lVar As Long
Dim oPoint As CSeriesPoint
Dim sLegendFontID As String
Dim sChartLabelFontID As String
Dim sLabelTitleFontID As String
Dim sLabelSubTitleFontID As String
Dim sLabelTextFontID As String
Dim szUOM As String

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
'   Set ofrmSelect = New frmWLPressureViewSelect
'   ofrmSelect.RunID = lCurrentLoggingRun
'   ofrmSelect.Show vbModal, Me
'   If Not ofrmSelect.ReturnOK Then
'      GoTo exit_sub
'   Else
'      sTempViewID = ofrmSelect.ViewID
'   End If
'   ReleaseObject ofrmSelect
'
'   graMainChart.UnselectAll
'   NewView
'   InitPressureGraph
'
'   graMainChart.Refresh
'
'   m_CurViewID = sTempViewID
            
   szUOM = "Wireline_Pressure_Gradient_Table"
   
   sStatusFilter = ""
   
   ReleaseObject ors
    sSql = "SELECT PVAuto,UserID,Descr,Definitive,Created,SU.sec_UserName,Modified,V.UserID,SeriesGroup,StatusFilter "
    sSql = sSql & " FROM WLPView V INNER JOIN tblSecurity_User SU ON V.UserID=SU.Sec_User"
    sSql = sSql & " WHERE V.PVAuto=" & SqlChar(m_CurViewID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If ors.State <> adStateClosed Then
      If Not ors.EOF Then
         m_GotProperties = True
         If Not IsNull(ors.Fields("Descr").value) Then
            m_Description = ors.Fields("Descr").value
         Else
            m_Description = ""
         End If
         
         If Not IsNull(ors.Fields("Definitive").value) Then
            m_Definitive = (ors.Fields("Definitive").value <> 0)
         Else
            m_Definitive = False
         End If
      
         If Not IsNull(ors.Fields("Created").value) Then
            m_DateCreated = Format$(ors.Fields("Created").value, "dd-Mmm-yyyy HH:nn")
         Else
            m_DateCreated = ""
         End If
      
         If Not IsNull(ors.Fields("sec_UserName").value) Then
            m_UserCreated = ors.Fields("sec_UserName").value
         Else
            m_UserCreated = ""
         End If
      
         If Not IsNull(ors.Fields("UserID").value) Then
            m_UserIDCreated = ors.Fields("UserID").value
         Else
            m_UserIDCreated = ""
         End If
      
         If Not IsNull(ors.Fields("Modified").value) Then
            m_DateModified = Format$(ors.Fields("Modified").value, "dd-Mmm-yyyy HH:nn")
         Else
            m_DateModified = ""
         End If
         If Not IsNull(ors.Fields("SeriesGroup").value) Then
            m_GroupSeries = ors.Fields("SeriesGroup").value
         Else
            'm_GroupSeries = 0    'Default Well
            m_GroupSeries = 1     'Default Hole
         End If
      
         If Not IsNull(ors.Fields("StatusFilter").value) Then
            sStatusFilter = ors.Fields("StatusFilter").value
         Else
            sStatusFilter = ""
         End If
      Else
         m_CurViewID = ""
      End If
   Else
      m_CurViewID = ""
   End If
   
   If m_CurViewID = "" Then
      GoTo exit_sub
   End If
   
   RWEB_Close
   
   'Load DataRun ID's
   ReleaseObject ors
   ReDim sSelectIDArr(0)
   lVar = 0
   
   If (IsWirelinePressure) Then
    sSql = "SELECT PVDRAuto,PVAuto,DataID "
    sSql = sSql & " FROM WLPView_DataRun"
    sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
    Set ors = New ADODB.Recordset
    RWEB_Open
    ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set ors.ActiveConnection = Nothing
    RWEB_Close
    Do While Not ors.EOF
      ReDim Preserve sSelectIDArr(lVar)
      sSelectIDArr(lVar) = ors.Fields("DataID").value
      
      lVar = lVar + 1
      ors.MoveNext
    Loop
  End If
   
   sSelectID = Join(sSelectIDArr, ",")
   
   
   'Load Graph Details
   ReleaseObject ors
   
   sSql = "SELECT * FROM WLPView_Plot "
   sSql = sSql & " WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   If Not ors.EOF Then
      sPVPAuto = ors.Fields("PVPAuto").value
      If Not IsNull(ors.Fields("XAxisID").value) Then
         sXAxisID = ors.Fields("XAxisID").value
      End If
      If Not IsNull(ors.Fields("YAxisID").value) Then
         sYAxisID = ors.Fields("YAxisID").value
      End If
   
      
      With graMainChart.ChartLabel
         'If Not IsNull(ors.Fields("ChartLabel").Value) Then graMainChart.ChartLabel.Caption = ors.Fields("ChartLabel").Value
         .Caption = IIf(IsNull(ors.Fields("ChartLabel").value), "", ors.Fields("ChartLabel").value)
         'If Not IsNull(ors.Fields("ShowChartLabel").Value) Then graMainChart.ChartLabel.Visible = (ors.Fields("ShowChartLabel").Value <> 0)
         .Visible = IIf(IsNull(ors.Fields("ShowChartLabel").value), False, (ors.Fields("ShowChartLabel").value <> 0))
         'If Not IsNull(ors.Fields("ChartLabelFontID").Value) Then sChartLabelFontID = ors.Fields("ChartLabelFontID").Value
         sChartLabelFontID = IIf(IsNull(ors.Fields("ChartLabelFontID").value), "", ors.Fields("ChartLabelFontID").value)
      End With
      'If Not IsNull(ors.Fields("ChartBackground").Value) Then graMainChart.ChartBackColor = ors.Fields("ChartBackground").Value
      graMainChart.ChartBackColor = IIf(IsNull(ors.Fields("ChartBackground").value), vbWhite, ors.Fields("ChartBackground").value)
      
      With graMainChart.GraphLegend
         'If Not IsNull(ors.Fields("ShowLegend").Value) Then graMainChart.GraphLegend.Visible = (ors.Fields("ShowLegend").Value <> 0)
         'If Not IsNull(ors.Fields("LegendFontID").Value) Then sLegendFontID = ors.Fields("LegendFontID").Value
         'If Not IsNull(ors.Fields("LegendBackground").Value) Then graMainChart.GraphLegend.BackColor = ors.Fields("LegendBackground").Value
         'If Not IsNull(ors.Fields("LegendBorderColor").Value) Then graMainChart.GraphLegend.BorderColor = ors.Fields("LegendBorderColor").Value
   '      If Not IsNull(oRS.Fields("LegendHAlign").Value) Then graMainChart.GraphLegend.HAlign = oRS.Fields("LegendHAlign").Value
   '      If Not IsNull(oRS.Fields("LegendVAlign").Value) Then graMainChart.GraphLegend.VAlign = oRS.Fields("LegendVAlign").Value
         
         .Visible = IIf(IsNull(ors.Fields("ShowLegend").value), True, (ors.Fields("ShowLegend").value <> 0))
         sLegendFontID = IIf(IsNull(ors.Fields("LegendFontID").value), "", ors.Fields("LegendFontID").value)
         'If Not IsNull(ors.Fields("LegendBackground").Value) Then graMainChart.GraphLegend.BackColor = ors.Fields("LegendBackground").Value
         .BackColor = IIf(IsNull(ors.Fields("LegendBackground").value), vbWhite, ors.Fields("LegendBackground").value)
         'If Not IsNull(ors.Fields("LegendBorderColor").Value) Then graMainChart.GraphLegend.BorderColor = ors.Fields("LegendBorderColor").Value
         .BorderColor = IIf(IsNull(ors.Fields("LegendBorderColor").value), vbBlack, ors.Fields("LegendBorderColor").value)
         
         .HAlign = IIf(IsNull(ors.Fields("LegendHAlign").value), hAlignLeft, ors.Fields("LegendHAlign").value)
         .VAlign = IIf(IsNull(ors.Fields("LegendVAlign").value), vAlignBottom, ors.Fields("LegendVAlign").value)
         .OffsetX = IIf(IsNull(ors.Fields("LegendOffsetX").value), 0, ors.Fields("LegendOffsetX").value)
         .OffsetY = IIf(IsNull(ors.Fields("LegendOffsetY").value), 0, ors.Fields("LegendOffsetY").value)
      End With
      
      'If Not IsNull(ors.Fields("ShowInterceptPoints").Value) Then graMainChart.ShowInterceptPoint = (ors.Fields("ShowInterceptPoints").Value <> 0)
      graMainChart.ShowInterceptPoint = IIf(IsNull(ors.Fields("ShowInterceptPoints").value), True, (ors.Fields("ShowInterceptPoints").value <> 0))
      'If Not IsNull(ors.Fields("ShowInterceptDepth").Value) Then graMainChart.ShowInterceptDepth = (ors.Fields("ShowInterceptDepth").Value <> 0)
      graMainChart.ShowInterceptDepth = IIf(IsNull(ors.Fields("ShowInterceptDepth").value), True, (ors.Fields("ShowInterceptDepth").value <> 0))
   
      With graMainChart.GraphText
         'If Not IsNull(ors.Fields("ShowLabel").Value) Then graMainChart.GraphText.Visible = (ors.Fields("ShowLabel").Value <> 0)
         .Visible = IIf(IsNull(ors.Fields("ShowLabel").value), True, (ors.Fields("ShowLabel").value <> 0))
         'If Not IsNull(ors.Fields("LabelBackground").Value) Then graMainChart.GraphText.BackColor = ors.Fields("LabelBackground").Value
         .BackColor = IIf(IsNull(ors.Fields("LabelBackground").value), vbWhite, ors.Fields("LabelBackground").value)
         
         'If Not IsNull(ors.Fields("LabelBorder").Value) Then graMainChart.GraphText.BorderColor = ors.Fields("LabelBorder").Value
         .BorderColor = IIf(IsNull(ors.Fields("LabelBorder").value), vbBlack, ors.Fields("LabelBorder").value)
   '      If Not IsNull(oRS.Fields("LegendHAlign").Value) Then graMainChart.GraphLegend.HAlign = oRS.Fields("LegendHAlign").Value
   '      If Not IsNull(oRS.Fields("LegendVAlign").Value) Then graMainChart.GraphLegend.VAlign = oRS.Fields("LegendVAlign").Value
         'If Not IsNull(ors.Fields("LabelTitle").Value) Then graMainChart.GraphText.Title = ors.Fields("LabelTitle").Value
         .Title = IIf(IsNull(ors.Fields("LabelTitle").value), "", ors.Fields("LabelTitle").value)
         'If Not IsNull(ors.Fields("LabelTitleMask").Value) Then graMainChart.GraphText.TitleMask = ors.Fields("LabelTitleMask").Value
         .TitleMask = IIf(IsNull(ors.Fields("LabelTitleMask").value), tmWellName, ors.Fields("LabelTitleMask").value)
         'If Not IsNull(ors.Fields("LabelTitleFontID").Value) Then sLabelTitleFontID = ors.Fields("LabelTitleFontID").Value
         sLabelTitleFontID = IIf(IsNull(ors.Fields("LabelTitleFontID").value), "", ors.Fields("LabelTitleFontID").value)
         'If Not IsNull(ors.Fields("LabelSubTitle").Value) Then graMainChart.GraphText.SubTitle = ors.Fields("LabelSubTitle").Value
         .SubTitle = IIf(IsNull(ors.Fields("LabelSubTitle").value), "", ors.Fields("LabelSubTitle").value)
         'If Not IsNull(ors.Fields("LabelSubTitleMask").Value) Then graMainChart.GraphText.SubTitleMask = ors.Fields("LabelSubTitleMask").Value
         .SubTitleMask = IIf(IsNull(ors.Fields("LabelSubTitleMask").value), tmSuite, ors.Fields("LabelSubTitleMask").value)
         'If Not IsNull(ors.Fields("LabelSubTitleFontID").Value) Then sLabelSubTitleFontID = ors.Fields("LabelSubTitleFontID").Value
         sLabelSubTitleFontID = IIf(IsNull(ors.Fields("LabelSubTitleFontID").value), "", ors.Fields("LabelSubTitleFontID").value)
         'If Not IsNull(ors.Fields("LabelText").Value) Then graMainChart.GraphText.Text = ors.Fields("LabelText").Value
         .Text = IIf(IsNull(ors.Fields("LabelText").value), "", ors.Fields("LabelText").value)
         'If Not IsNull(ors.Fields("LabelTextMask").Value) Then graMainChart.GraphText.TextMask = ors.Fields("LabelTextMask").Value
         .TextMask = IIf(IsNull(ors.Fields("LabelTextMask").value), tmView, ors.Fields("LabelTextMask").value)
         'If Not IsNull(ors.Fields("LabelTextFontID").Value) Then sLabelTextFontID = ors.Fields("LabelTextFontID").Value
         sLabelTextFontID = IIf(IsNull(ors.Fields("LabelTextFontID").value), "", ors.Fields("LabelTextFontID").value)
      
         .HAlign = IIf(IsNull(ors.Fields("LabelHAlign").value), hAlignRight, ors.Fields("LabelHAlign").value)
         .VAlign = IIf(IsNull(ors.Fields("LabelVAlign").value), vAlignTop, ors.Fields("LabelVAlign").value)
         .OffsetX = IIf(IsNull(ors.Fields("LabelOffsetX").value), 0, ors.Fields("LabelOffsetX").value)
         .OffsetY = IIf(IsNull(ors.Fields("LabelOffsetY").value), 0, ors.Fields("LabelOffsetY").value)
      End With
   End If
   
   'Fonts
   '------
   
   'Chart Label
   '.ChartLabel.Visible = False
   graMainChart.ChartLabel.Font.FontName = "Arial"
   graMainChart.ChartLabel.Font.Size = 10
   graMainChart.ChartLabel.Font.Bold = True
   graMainChart.ChartLabel.Font.Italic = False
   graMainChart.ChartLabel.Font.Underline = False
   graMainChart.ChartLabel.Font.Strikethru = False
   graMainChart.ChartLabel.Font.Color = vbBlack
   
   ReleaseObject ors
   If sChartLabelFontID <> "" Then
      sSql = "SELECT * FROM WLPView_Fonts "
      sSql = sSql & " WHERE PVFAuto=" & SqlChar(sChartLabelFontID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
      If Not ors.EOF Then
         With graMainChart.ChartLabel.Font
            If Not IsNull(ors.Fields("FontName").value) Then
               .FontName = ors.Fields("FontName").value
            End If
            If Not IsNull(ors.Fields("FontSize").value) Then
               .Size = ors.Fields("FontSize").value
            End If
            If Not IsNull(ors.Fields("FontColor").value) Then
               .Color = ors.Fields("FontColor").value
            End If
            If Not IsNull(ors.Fields("IsBold").value) Then .Bold = (ors.Fields("IsBold").value <> 0)
            If Not IsNull(ors.Fields("IsItalic").value) Then .Italic = (ors.Fields("IsItalic").value <> 0)
            If Not IsNull(ors.Fields("IsUnderline").value) Then .Underline = (ors.Fields("IsUnderline").value <> 0)
            If Not IsNull(ors.Fields("IsStrikethru").value) Then .Strikethru = (ors.Fields("IsStrikethru").value <> 0)
         
         End With
      End If
   End If
   
   'Legend
   '.ChartLabel.Visible = False
   With graMainChart.GraphLegend.Font
      .FontName = "Arial"
      .Size = 8
      .Bold = False
      .Italic = False
      .Underline = False
      .Strikethru = False
      .Color = vbBlack
   
      ReleaseObject ors
      If sLegendFontID <> "" Then
         sSql = "SELECT * FROM WLPView_Fonts "
         sSql = sSql & " WHERE PVFAuto=" & SqlChar(sLegendFontID)
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         RWEB_Close
         If Not ors.EOF Then
            If Not IsNull(ors.Fields("FontName").value) Then
               .FontName = ors.Fields("FontName").value
            End If
            If Not IsNull(ors.Fields("FontSize").value) Then
               .Size = ors.Fields("FontSize").value
            End If
            If Not IsNull(ors.Fields("FontColor").value) Then
               .Color = ors.Fields("FontColor").value
            End If
            If Not IsNull(ors.Fields("IsBold").value) Then .Bold = (ors.Fields("IsBold").value <> 0)
            If Not IsNull(ors.Fields("IsItalic").value) Then .Italic = (ors.Fields("IsItalic").value <> 0)
            If Not IsNull(ors.Fields("IsUnderline").value) Then .Underline = (ors.Fields("IsUnderline").value <> 0)
            If Not IsNull(ors.Fields("IsStrikethru").value) Then .Strikethru = (ors.Fields("IsStrikethru").value <> 0)
         End If
      End If
   End With
   
   'Label Title
   With graMainChart.GraphText.TitleFont
      .FontName = "Arial"
      .Size = 8
      .Bold = False
      .Italic = False
      .Underline = False
      .Strikethru = False
      .Color = vbBlack
      
      ReleaseObject ors
      If sLabelTitleFontID <> "" Then
         sSql = "SELECT * FROM WLPView_Fonts "
         sSql = sSql & " WHERE PVFAuto=" & SqlChar(sLabelTitleFontID)
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         RWEB_Close
         If Not ors.EOF Then
            If Not IsNull(ors.Fields("FontName").value) Then
               .FontName = ors.Fields("FontName").value
            End If
            If Not IsNull(ors.Fields("FontSize").value) Then
               .Size = ors.Fields("FontSize").value
            End If
            If Not IsNull(ors.Fields("FontColor").value) Then
               .Color = ors.Fields("FontColor").value
            End If
            
            If Not IsNull(ors.Fields("IsBold").value) Then .Bold = (ors.Fields("IsBold").value <> 0)
            If Not IsNull(ors.Fields("IsItalic").value) Then .Italic = (ors.Fields("IsItalic").value <> 0)
            If Not IsNull(ors.Fields("IsUnderline").value) Then .Underline = (ors.Fields("IsUnderline").value <> 0)
            If Not IsNull(ors.Fields("IsStrikethru").value) Then .Strikethru = (ors.Fields("IsStrikethru").value <> 0)
         End If
      End If
   End With
   
   'Label SubTitle
   With graMainChart.GraphText.SubTitleFont
      .FontName = "Arial"
      .Size = 8
      .Bold = False
      .Italic = False
      .Underline = False
      .Strikethru = False
      .Color = vbBlack
      
      ReleaseObject ors
      If sLabelSubTitleFontID <> "" Then
         sSql = "SELECT * FROM WLPView_Fonts "
         sSql = sSql & " WHERE PVFAuto=" & SqlChar(sLabelSubTitleFontID)
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         RWEB_Close
         If Not ors.EOF Then
            If Not IsNull(ors.Fields("FontName").value) Then
               .FontName = ors.Fields("FontName").value
            End If
            If Not IsNull(ors.Fields("FontSize").value) Then
               .Size = ors.Fields("FontSize").value
            End If
            If Not IsNull(ors.Fields("FontColor").value) Then
               .Color = ors.Fields("FontColor").value
            End If
            If Not IsNull(ors.Fields("IsBold").value) Then .Bold = (ors.Fields("IsBold").value <> 0)
            If Not IsNull(ors.Fields("IsItalic").value) Then .Italic = (ors.Fields("IsItalic").value <> 0)
            If Not IsNull(ors.Fields("IsUnderline").value) Then .Underline = (ors.Fields("IsUnderline").value <> 0)
            If Not IsNull(ors.Fields("IsStrikethru").value) Then .Strikethru = (ors.Fields("IsStrikethru").value <> 0)
         End If
      End If
   End With
   
   'Label Text
   With graMainChart.GraphText.TextFont
      .FontName = "Arial"
      .Size = 8
      .Bold = False
      .Italic = False
      .Underline = False
      .Strikethru = False
      .Color = vbBlack
      
      ReleaseObject ors
      If sLabelTextFontID <> "" Then
         sSql = "SELECT * FROM WLPView_Fonts "
         sSql = sSql & " WHERE PVFAuto=" & SqlChar(sLabelTextFontID)
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         RWEB_Close
         If Not ors.EOF Then
            If Not IsNull(ors.Fields("FontName").value) Then
               .FontName = ors.Fields("FontName").value
            End If
            If Not IsNull(ors.Fields("FontSize").value) Then
               .Size = ors.Fields("FontSize").value
            End If
            If Not IsNull(ors.Fields("FontColor").value) Then
               .Color = ors.Fields("FontColor").value
            End If
            If Not IsNull(ors.Fields("IsBold").value) Then .Bold = (ors.Fields("IsBold").value <> 0)
            If Not IsNull(ors.Fields("IsItalic").value) Then .Italic = (ors.Fields("IsItalic").value <> 0)
            If Not IsNull(ors.Fields("IsUnderline").value) Then .Underline = (ors.Fields("IsUnderline").value <> 0)
            If Not IsNull(ors.Fields("IsStrikethru").value) Then .Strikethru = (ors.Fields("IsStrikethru").value <> 0)
         End If
      End If
   End With
   
   
   'Load XAxis
   ReleaseObject ors
   If sXAxisID <> "" Then
      sSql = "SELECT * FROM WLPView_PlotAxis "
      sSql = sSql & " WHERE PVAxAuto=" & SqlChar(sXAxisID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
      If Not ors.EOF Then
      
         With graMainChart.XAxis
            If Not IsNull(ors.Fields("Unit").value) Then
              If (IsWirelinePressure) Then
               .unit = cu.getX(szUOM, "PressureStart", ors.Fields("Unit").value)
              Else
                .unit = ors.Fields("Unit").value
              End If
            End If
            If Not IsNull(ors.Fields("MinorUnit").value) Then
              If (IsWirelinePressure) Then
               .MinorUnit = cu.getX(szUOM, "PressureStart", ors.Fields("MinorUnit").value)
              Else
                .MinorUnit = ors.Fields("MinorUnit").value
              End If
            End If
            'AxisColor
            If Not IsNull(ors.Fields("AxisColor").value) Then
               .AxisColor = ors.Fields("AxisColor").value
            End If
            'AxisLineStyle
            If Not IsNull(ors.Fields("AxisLineStyle").value) Then
               .AxisLineStyle = ors.Fields("AxisLineStyle").value
            End If
            'AxisTickMark
            If Not IsNull(ors.Fields("AxisTickMark").value) Then
               .AxisTickMark = ors.Fields("AxisTickMark").value
            End If
            'Decimals
            If Not IsNull(ors.Fields("Decimals").value) Then
               .Decimals = ors.Fields("Decimals").value
            End If
            'LogScale
            If Not IsNull(ors.Fields("LogScale").value) Then
               .LogScale = ors.Fields("LogScale").value
            End If
            'AxisMax
            If Not IsNull(ors.Fields("AxisMax").value) Then
              If (IsWirelinePressure) Then
               .Max = cu.getX(szUOM, "PressureStart", ors.Fields("AxisMax").value)
              Else
                .Max = ors.Fields("AxisMax").value
              End If
            End If
            'AxisMin
            If Not IsNull(ors.Fields("AxisMin").value) Then
              If (IsWirelinePressure) Then
               .min = cu.getX(szUOM, "PressureStart", ors.Fields("AxisMin").value)
              Else
                .min = ors.Fields("AxisMin").value
              End If
            End If
            'MinorAxisColor
            If Not IsNull(ors.Fields("MinorAxisColor").value) Then
               .MinorAxisColor = ors.Fields("MinorAxisColor").value
            End If
            'MinorAxisLineStyle
            If Not IsNull(ors.Fields("MinorAxisLineStyle").value) Then
               .MinorAxisLineStyle = ors.Fields("MinorAxisLineStyle").value
            End If
            'MinorAxisTickMark
            If Not IsNull(ors.Fields("MinorAxisTickMark").value) Then
               .MinorAxisTickMark = ors.Fields("MinorAxisTickMark").value
            End If
            'ReverseAxis
            If Not IsNull(ors.Fields("ReverseAxis").value) Then
               .Reverse = ors.Fields("ReverseAxis").value
            End If
            'ShowGridlines
            If Not IsNull(ors.Fields("ShowGridlines").value) Then
               .ShowGridlines = ors.Fields("ShowGridlines").value
            End If
            'ShowMinorGridlines
            If Not IsNull(ors.Fields("ShowMinorGridlines").value) Then
               .ShowMinorGridlines = ors.Fields("ShowMinorGridlines").value
            End If
            'ShowScale
            If Not IsNull(ors.Fields("ShowScale").value) Then
               .ShowScale = ors.Fields("ShowScale").value
            End If
            'FontID
         End With
      End If
   End If
   
   'Load YAxis
   ReleaseObject ors
   If sYAxisID <> "" Then
      sSql = "SELECT * FROM WLPView_PlotAxis "
      sSql = sSql & " WHERE PVAxAuto=" & SqlChar(sYAxisID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
      If Not ors.EOF Then
      
         With graMainChart.YAxis
            If Not IsNull(ors.Fields("Unit").value) Then
               .unit = cu.getX(szUOM, "DepthStart", ors.Fields("Unit").value)
            End If
            If Not IsNull(ors.Fields("MinorUnit").value) Then
               .MinorUnit = cu.getX(szUOM, "DepthStart", ors.Fields("MinorUnit").value)
            End If
            'AxisColor
            If Not IsNull(ors.Fields("AxisColor").value) Then
               .AxisColor = ors.Fields("AxisColor").value
            End If
            'AxisLineStyle
            If Not IsNull(ors.Fields("AxisLineStyle").value) Then
               .AxisLineStyle = ors.Fields("AxisLineStyle").value
            End If
            'AxisTickMark
            If Not IsNull(ors.Fields("AxisTickMark").value) Then
               .AxisTickMark = ors.Fields("AxisTickMark").value
            End If
            'Decimals
            If Not IsNull(ors.Fields("Decimals").value) Then
               .Decimals = ors.Fields("Decimals").value
            End If
            'LogScale
            If Not IsNull(ors.Fields("LogScale").value) Then
               .LogScale = ors.Fields("LogScale").value
            End If
            'AxisMax
            If Not IsNull(ors.Fields("AxisMax").value) Then
               .Max = cu.getX(szUOM, "DepthStart", ors.Fields("AxisMax").value)
            End If
            'AxisMin
            If Not IsNull(ors.Fields("AxisMin").value) Then
               .min = cu.getX(szUOM, "DepthStart", ors.Fields("AxisMin").value)
            End If
            'MinorAxisColor
            If Not IsNull(ors.Fields("MinorAxisColor").value) Then
               .MinorAxisColor = ors.Fields("MinorAxisColor").value
            End If
            'MinorAxisLineStyle
            If Not IsNull(ors.Fields("MinorAxisLineStyle").value) Then
               .MinorAxisLineStyle = ors.Fields("MinorAxisLineStyle").value
            End If
            'MinorAxisTickMark
            If Not IsNull(ors.Fields("MinorAxisTickMark").value) Then
               .MinorAxisTickMark = ors.Fields("MinorAxisTickMark").value
            End If
            'ReverseAxis
            If Not IsNull(ors.Fields("ReverseAxis").value) Then
               .Reverse = ors.Fields("ReverseAxis").value
            End If
            'ShowGridlines
            If Not IsNull(ors.Fields("ShowGridlines").value) Then
               .ShowGridlines = ors.Fields("ShowGridlines").value
            End If
            'ShowMinorGridlines
            If Not IsNull(ors.Fields("ShowMinorGridlines").value) Then
               .ShowMinorGridlines = ors.Fields("ShowMinorGridlines").value
            End If
            'ShowScale
            If Not IsNull(ors.Fields("ShowScale").value) Then
               .ShowScale = ors.Fields("ShowScale").value
            End If
            'FontID
         End With
      End If
   End If
   
   'Load Series
   '------------
   ReleaseObject ors
   If sPVPAuto <> "" Then
      sSql = "SELECT * FROM WLPView_PlotSeries WHERE PVPAuto=" & SqlChar(sPVPAuto)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Do While Not ors.EOF
         
         sSeriesLabel = ""
         sTrendLabel = ""
         
         sKey = ors.Fields("SeriesID").value
         If Not IsNull(ors.Fields("SeriesLabel").value) Then
            sSeriesLabel = ors.Fields("SeriesLabel").value
         End If
         If Not IsNull(ors.Fields("TrendlineLabel").value) Then
            sTrendLabel = ors.Fields("TrendlineLabel").value
         End If
         'oSeries.tr
         Set oSeries = graMainChart.Series.Add(sSeriesLabel, sTrendLabel, sKey)
         With oSeries
            .Created = False
            .AllowLineStyle = False
            .TipOrderXY = False
            .XLabel = "Pressure"
            .XDecimals = 2
            
            .YLabel = "Depth"
            .YDecimals = 1
            
            If Not IsNull(ors.Fields("DataLabelContents").value) Then .DataLabelContents = ors.Fields("DataLabelContents").value
            'If Not IsNull(oRS.Fields("DataLabelFontID").Value) Then .DataLabelFont = oRS.Fields("DataLabelFontID").Value
            If Not IsNull(ors.Fields("DataLabelHzPos").value) Then .DataLabelHorizontalPos = ors.Fields("DataLabelHzPos").value
            If Not IsNull(ors.Fields("DataLabelVtPos").value) Then .DataLabelVerticalPos = ors.Fields("DataLabelVtPos").value
            If Not IsNull(ors.Fields("LineColor").value) Then .LineColor = ors.Fields("LineColor").value
            If Not IsNull(ors.Fields("LineSize").value) Then .LineSize = ors.Fields("LineSize").value
            If Not IsNull(ors.Fields("LineStyle").value) Then .LineStyle = ors.Fields("LineStyle").value
            If Not IsNull(ors.Fields("Locked").value) Then .Locked = (ors.Fields("Locked").value <> 0)
            If Not IsNull(ors.Fields("MarkerBorder").value) Then .MarkerBorder = (ors.Fields("MarkerBorder").value <> 0)
            If Not IsNull(ors.Fields("MarkerBorderColor").value) Then .MarkerBorderColor = ors.Fields("MarkerBorderColor").value
            If Not IsNull(ors.Fields("ScaleMaxX").value) Then .ScaleMaxX = ors.Fields("ScaleMaxX").value
            If Not IsNull(ors.Fields("ScaleMinX").value) Then .ScaleMinX = ors.Fields("ScaleMinX").value
            If Not IsNull(ors.Fields("ScaleXReverse").value) Then .ScaleXReverse = (ors.Fields("ScaleXReverse").value <> 0)
            If Not IsNull(ors.Fields("SeriesLabel").value) Then .SeriesLabel = ors.Fields("SeriesLabel").value
            If Not IsNull(ors.Fields("SeriesShape").value) Then .SeriesShape = ors.Fields("SeriesShape").value
            If Not IsNull(ors.Fields("SeriesShapeColor").value) Then .SeriesShapeColor = ors.Fields("SeriesShapeColor").value
            If Not IsNull(ors.Fields("SeriesShapeSize").value) Then .SeriesShapeSize = ors.Fields("SeriesShapeSize").value
            If Not IsNull(ors.Fields("ShowDataLabel").value) Then .ShowDataLabel = (ors.Fields("ShowDataLabel").value <> 0)
            If Not IsNull(ors.Fields("ShowInLegend").value) Then .ShowInLegend = (ors.Fields("ShowInLegend").value <> 0)
            If Not IsNull(ors.Fields("ShowLine").value) Then .ShowLine = (ors.Fields("ShowLine").value <> 0)
            If Not IsNull(ors.Fields("ShowMarkers").value) Then .ShowMarkers = (ors.Fields("ShowMarkers").value <> 0)
            If Not IsNull(ors.Fields("ShowTrendline").value) Then .ShowTrendline = (ors.Fields("ShowTrendline").value <> 0)
            If Not IsNull(ors.Fields("SpecialSeries").value) Then .SpecialSeries = (ors.Fields("SpecialSeries").value <> 0)
            If Not IsNull(ors.Fields("TrendA_X").value) Then .TrendA.X = ors.Fields("TrendA_X").value
            If Not IsNull(ors.Fields("TrendA_Y").value) Then .TrendA.Y = ors.Fields("TrendA_Y").value
            If Not IsNull(ors.Fields("TrendB_X").value) Then .TrendB.X = ors.Fields("TrendB_X").value
            If Not IsNull(ors.Fields("TrendB_Y").value) Then .TrendB.Y = ors.Fields("TrendB_Y").value
            If (IsWirelinePressure) Then
              .TrendA.X = cu.getX(szUOM, "PressureStart", .TrendA.X)
              .TrendB.X = cu.getX(szUOM, "PressureStart", .TrendB.X)
              .XUOM = cu.Label(szUOM, "PressureStart")
            Else
              .TrendA.X = .TrendA.X
              .TrendB.X = .TrendB.X
              .XUOM = ""
            End If
            
            .TrendA.Y = cu.getX(szUOM, "DepthStart", .TrendA.Y)
            .TrendB.Y = cu.getX(szUOM, "DepthStart", .TrendB.Y)
            .YUOM = cu.Label(szUOM, "DepthStart")
            
            If Not IsNull(ors.Fields("TrendForecastBack").value) Then .TrendForecastBackward = ors.Fields("TrendForecastBack").value
            If Not IsNull(ors.Fields("TrendForecastFore").value) Then .TrendForecastForward = ors.Fields("TrendForecastFore").value
            If Not IsNull(ors.Fields("TrendlineColor").value) Then .TrendlineColor = ors.Fields("TrendlineColor").value
            If Not IsNull(ors.Fields("TrendlineLabel").value) Then .TrendlineLabel = ors.Fields("TrendlineLabel").value
            If Not IsNull(ors.Fields("TrendlineSize").value) Then .TrendlineSize = ors.Fields("TrendlineSize").value
            If Not IsNull(ors.Fields("TrendLineStyle").value) Then .TrendLineStyle = ors.Fields("TrendLineStyle").value
            If Not IsNull(ors.Fields("Visible").value) Then .Visible = (ors.Fields("Visible").value <> 0)
            'If Not IsNull(ors.Fields("CanShift").Value) Then .CanShift = True '= (ors.Fields("CanShift").Value <> 0)
            .CanShift = True
            If Not IsNull(ors.Fields("ShiftDepth").value) Then .ShiftDepth = ors.Fields("ShiftDepth").value
            If Not IsNull(ors.Fields("ShiftPressure").value) Then .ShiftPressure = ors.Fields("ShiftPressure").value
            .ShiftDepth = cu.getX(szUOM, "DepthStart", .ShiftDepth)
            If (IsWirelinePressure) Then
              .ShiftPressure = cu.getX(szUOM, "PressureStart", .ShiftPressure)
            Else
              .ShiftPressure = .ShiftPressure
            End If
         
         End With
         
         ors.MoveNext
      Loop
   End If
   
   'Load Gradients
   ReleaseObject ors
   sSql = "SELECT * FROM WLPView_Gradient WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   Do While Not ors.EOF
      Set oPtA = New CSeriesPoint
      Set oPtB = New CSeriesPoint
      
      If (IsWirelinePressure) Then
        oPtA.X = cu.getX(szUOM, "PressureStart", ors.Fields("PressureStart").value)        'DepthStart
        oPtA.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").value)        'DepthStart
        oPtB.X = cu.getX(szUOM, "PressureEnd", ors.Fields("PressureEnd").value)        'DepthStart
        oPtB.Y = cu.getX(szUOM, "DepthEnd", ors.Fields("DepthEnd").value)        'DepthStart
      Else
        oPtA.X = ors.Fields("PressureStart").value        'DepthStart
        oPtA.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").value)        'DepthStart
        oPtB.X = ors.Fields("PressureEnd").value        'DepthStart
        oPtB.Y = cu.getX(szUOM, "DepthEnd", ors.Fields("DepthEnd").value)        'DepthStart
      End If
      Set oTrend = graMainChart.Trends.Add(oPtA, oPtB, True, "", ors.Fields("PVGAuto").value)
      oTrend.Gradient = cu.getX(szUOM, "Gradient", ors.Fields("Gradient").value)       'Gradient
            
      oTrend.LinearRegressionLine = (ors.Fields("IsRegression").value <> 0)
      If Not IsNull(ors.Fields("RSquare").value) Then
         oTrend.Rsquared = ors.Fields("RSquare").value
      End If
      If Not IsNull(ors.Fields("YSection").value) Then
         oTrend.YSection = cu.getX(szUOM, "DepthStart", ors.Fields("YSection").value)
      End If
      
      If oTrend.Gradient <> 0 Then
         oTrend.Slope = 1 / oTrend.Gradient '.getX(szUOM, "Gradient", ors.Fields("Slope").Value)
      Else
         oTrend.Slope = 0
      End If
      
      If Not IsNull(ors.Fields("Color").value) Then oTrend.Color = ors.Fields("Color").value
      
      If Not IsNull(ors.Fields("Caption").value) Then oTrend.Caption = ors.Fields("Caption").value
      If (IsWirelinePressure) Then
        oTrend.Caption = Format(oTrend.Gradient, "0.000") & " " & graMainChart.TrendLabelUnits
      End If
      'graMainChart.TrendLabelUnits
      If Not IsNull(ors.Fields("FontName").value) Then oTrend.Font.FontName = ors.Fields("FontName").value
      If Not IsNull(ors.Fields("FontBold").value) Then oTrend.Font.Bold = (ors.Fields("FontBold").value <> 0)
      If Not IsNull(ors.Fields("FontColor").value) Then oTrend.Font.Color = ors.Fields("FontColor").value
      If Not IsNull(ors.Fields("FontItalic").value) Then oTrend.Font.Italic = (ors.Fields("FontItalic").value <> 0)
      If Not IsNull(ors.Fields("FontSize").value) Then oTrend.Font.Size = ors.Fields("FontSize").value
      If Not IsNull(ors.Fields("FontStrikethru").value) Then oTrend.Font.Strikethru = (ors.Fields("FontStrikethru").value <> 0)
      If Not IsNull(ors.Fields("FontUnderline").value) Then oTrend.Font.Underline = (ors.Fields("FontUnderline").value <> 0)
      If Not IsNull(ors.Fields("LineStyle").value) Then oTrend.LineStyle = ors.Fields("LineStyle").value
      If Not IsNull(ors.Fields("ShowEquation").value) Then oTrend.ShowEquation = (ors.Fields("ShowEquation").value <> 0)
      If Not IsNull(ors.Fields("ShowInLegend").value) Then oTrend.ShowInLegend = (ors.Fields("ShowInLegend").value <> 0)
      If Not IsNull(ors.Fields("ShowRSquared").value) Then oTrend.ShowRSquared = (ors.Fields("ShowRSquared").value <> 0)
      If Not IsNull(ors.Fields("TrendLabel").value) Then oTrend.TrendLabel = ors.Fields("TrendLabel").value
      If Not IsNull(ors.Fields("LineSize").value) Then oTrend.Size = ors.Fields("LineSize").value
      If Not IsNull(ors.Fields("Visible").value) Then oTrend.Visible = (ors.Fields("Visible").value <> 0)
      
      If Not IsNull(ors.Fields("CaptionOffsetX").value) Then oTrend.CaptionOffsetX = ors.Fields("CaptionOffsetX").value
      If Not IsNull(ors.Fields("CaptionOffsetY").value) Then oTrend.CaptionOffsetY = ors.Fields("CaptionOffsetY").value
      If Not IsNull(ors.Fields("CaptionHasBorder").value) Then oTrend.CaptionBorder = (ors.Fields("CaptionHasBorder").value <> 0)
      If Not IsNull(ors.Fields("CaptionBackColor").value) Then oTrend.CaptionBackColor = ors.Fields("CaptionBackColor").value
      If Not IsNull(ors.Fields("CaptionBorderColor").value) Then oTrend.CaptionBorderColor = ors.Fields("CaptionBorderColor").value
      If Not IsNull(ors.Fields("TaglineColor").value) Then oTrend.TagLineColor = ors.Fields("TaglineColor").value
      If Not IsNull(ors.Fields("TaglineStyle").value) Then oTrend.TagLineStyle = ors.Fields("TaglineStyle").value
      If Not IsNull(ors.Fields("CaptionTransparent").value) Then oTrend.CaptionTransparent = (ors.Fields("CaptionTransparent").value <> 0)
      If Not IsNull(ors.Fields("ShowGradient").value) Then oTrend.ShowGradient = (ors.Fields("ShowGradient").value <> 0)
      If Not IsNull(ors.Fields("ShowLabel").value) Then oTrend.showLabel = (ors.Fields("ShowLabel").value <> 0)
      If Not IsNull(ors.Fields("RegressionType").value) Then oTrend.RegressionType = ors.Fields("RegressionType").value
      If Not IsNull(ors.Fields("KeepWithData").value) Then oTrend.KeepWithData = ors.Fields("KeepWithData").value
      
      ors.MoveNext
   Loop
   
   'Load Gradient Points
   ReleaseObject ors
   sSql = "SELECT GP.PVGPAuto,GP.PVGAuto,Xcor,Ycor,PointID "
   sSql = sSql & " FROM WLPView_GradientPoints GP INNER JOIN WLPView_Gradient G ON GP.PVGAuto=G.PVGAuto "
   sSql = sSql & " WHERE G.PVAuto=" & SqlChar(m_CurViewID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   For Each oTrend In graMainChart.Trends
      If oTrend.LinearRegressionLine Then
         ors.Filter = "PVGAuto=" & SqlChar(oTrend.Key)
         Do While Not ors.EOF
            Set oPoint = oTrend.Points.Add(ors.Fields("Xcor").value, ors.Fields("Ycor").value, ors.Fields("PointID").value)
            If (IsWirelinePressure) Then
              oPoint.X = cu.getX(szUOM, "PressureStart", oPoint.X)
            Else
              oPoint.X = oPoint.X
            End If
            oPoint.Y = cu.getX(szUOM, "DepthStart", oPoint.Y)
            oPoint.IsNew = False
            oPoint.RecID = ors.Fields("PVGPAuto").value
            ors.MoveNext
         Loop
      End If
      
   Next
   
   'Load LineObjects
   ReleaseObject ors
   sSql = "SELECT * FROM WLPView_Line WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   Do While Not ors.EOF
      Set oPtA = New CSeriesPoint
      Set oPtB = New CSeriesPoint
      
      If (IsWirelinePressure) Then
        oPtA.X = cu.getX(szUOM, "PressureStart", ors.Fields("PressureStart").value)        'DepthStart
        oPtA.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").value)        'DepthStart
        oPtB.X = cu.getX(szUOM, "PressureEnd", ors.Fields("PressureEnd").value)        'DepthStart
        oPtB.Y = cu.getX(szUOM, "DepthEnd", ors.Fields("DepthEnd").value)        'DepthStart
      Else
        oPtA.X = ors.Fields("PressureStart").value        'DepthStart
        oPtA.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").value)        'DepthStart
        oPtB.X = ors.Fields("PressureEnd").value        'DepthStart
        oPtB.Y = cu.getX(szUOM, "DepthEnd", ors.Fields("DepthEnd").value)        'DepthStart
      End If
      
      Set oLineObj = graMainChart.LineObjects.Add(oPtA, oPtB, True, "", ors.Fields("PVLAuto").value)
            
      If Not IsNull(ors.Fields("Color").value) Then oLineObj.Color = ors.Fields("Color").value
      
      If Not IsNull(ors.Fields("Label").value) Then oLineObj.Label = ors.Fields("Label").value
      If Not IsNull(ors.Fields("FontName").value) Then oLineObj.Font.FontName = ors.Fields("FontName").value
      If Not IsNull(ors.Fields("FontBold").value) Then oLineObj.Font.Bold = (ors.Fields("FontBold").value <> 0)
      If Not IsNull(ors.Fields("FontColor").value) Then oLineObj.Font.Color = ors.Fields("FontColor").value
      If Not IsNull(ors.Fields("FontItalic").value) Then oLineObj.Font.Italic = (ors.Fields("FontItalic").value <> 0)
      If Not IsNull(ors.Fields("FontSize").value) Then oLineObj.Font.Size = ors.Fields("FontSize").value
      If Not IsNull(ors.Fields("FontStrikethru").value) Then oLineObj.Font.Strikethru = (ors.Fields("FontStrikethru").value <> 0)
      If Not IsNull(ors.Fields("FontUnderline").value) Then oLineObj.Font.Underline = (ors.Fields("FontUnderline").value <> 0)
      If Not IsNull(ors.Fields("LineStyle").value) Then oLineObj.LineStyle = ors.Fields("LineStyle").value
      If Not IsNull(ors.Fields("LineSize").value) Then oLineObj.Size = ors.Fields("LineSize").value
      If Not IsNull(ors.Fields("Visible").value) Then oLineObj.Visible = (ors.Fields("Visible").value <> 0)
      
      If Not IsNull(ors.Fields("CaptionOffsetX").value) Then oLineObj.CaptionOffsetX = ors.Fields("CaptionOffsetX").value
      If Not IsNull(ors.Fields("CaptionOffsetY").value) Then oLineObj.CaptionOffsetY = ors.Fields("CaptionOffsetY").value
      If Not IsNull(ors.Fields("CaptionHasBorder").value) Then oLineObj.CaptionBorder = (ors.Fields("CaptionHasBorder").value <> 0)
      If Not IsNull(ors.Fields("CaptionBackColor").value) Then oLineObj.CaptionBackColor = ors.Fields("CaptionBackColor").value
      If Not IsNull(ors.Fields("CaptionBorderColor").value) Then oLineObj.CaptionBorderColor = ors.Fields("CaptionBorderColor").value
      If Not IsNull(ors.Fields("TaglineColor").value) Then oLineObj.TagLineColor = ors.Fields("TaglineColor").value
      If Not IsNull(ors.Fields("TaglineStyle").value) Then oLineObj.TagLineStyle = ors.Fields("TaglineStyle").value
      If Not IsNull(ors.Fields("CaptionTransparent").value) Then oLineObj.CaptionTransparent = (ors.Fields("CaptionTransparent").value <> 0)
      If Not IsNull(ors.Fields("ShowLabel").value) Then oLineObj.showLabel = (ors.Fields("ShowLabel").value <> 0)
      If Not IsNull(ors.Fields("LineType").value) Then oLineObj.LineType = ors.Fields("LineType").value
      If Not IsNull(ors.Fields("AlignHoriz").value) Then oLineObj.CaptionHzAlign = ors.Fields("AlignHoriz").value
      If Not IsNull(ors.Fields("AlignVert").value) Then oLineObj.CaptionVertAlign = ors.Fields("AlignVert").value
      
      ors.MoveNext
   Loop
   
   
   'Load Text Objects
   ReleaseObject ors
   sSql = "SELECT * FROM WLPView_Text WHERE PVAuto=" & SqlChar(m_CurViewID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   Do While Not ors.EOF
      Set oTextObj = graMainChart.TextObjects.Add("", ors.Fields("PVTAuto").value)
      oTextObj.IsNew = False
      If Not IsNull(ors.Fields("Caption").value) Then oTextObj.Caption = ors.Fields("Caption").value
      
      If Not IsNull(ors.Fields("PressureStart").value) Then
        If (IsWirelinePressure) Then
         oTextObj.X = cu.getX(szUOM, "PressureStart", ors.Fields("PressureStart").value)        'DepthStart
        Else
          oTextObj.X = ors.Fields("PressureStart").value        'DepthStart
        End If
      End If
      If Not IsNull(ors.Fields("DepthStart").value) Then
         oTextObj.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").value)        'DepthStart
      End If
      
      If Not IsNull(ors.Fields("FontName").value) Then oTextObj.Font.FontName = ors.Fields("FontName").value
      If Not IsNull(ors.Fields("FontBold").value) Then oTextObj.Font.Bold = (ors.Fields("FontBold").value <> 0)
      If Not IsNull(ors.Fields("FontColor").value) Then oTextObj.Font.Color = ors.Fields("FontColor").value
      If Not IsNull(ors.Fields("FontItalic").value) Then oTextObj.Font.Italic = (ors.Fields("FontItalic").value <> 0)
      If Not IsNull(ors.Fields("FontSize").value) Then oTextObj.Font.Size = ors.Fields("FontSize").value
      If Not IsNull(ors.Fields("FontStrikethru").value) Then oTextObj.Font.Strikethru = (ors.Fields("FontStrikethru").value <> 0)
      If Not IsNull(ors.Fields("FontUnderline").value) Then oTextObj.Font.Underline = (ors.Fields("FontUnderline").value <> 0)
      If Not IsNull(ors.Fields("Visible").value) Then oTextObj.Visible = (ors.Fields("Visible").value <> 0)
      
      If Not IsNull(ors.Fields("HasBorder").value) Then oTextObj.Border = (ors.Fields("HasBorder").value <> 0)
      If Not IsNull(ors.Fields("BackColor").value) Then oTextObj.BackColor = ors.Fields("BackColor").value
      If Not IsNull(ors.Fields("BorderColor").value) Then oTextObj.BorderColor = ors.Fields("BorderColor").value
      If Not IsNull(ors.Fields("Transparent").value) Then oTextObj.Transparent = (ors.Fields("Transparent").value <> 0)
      'oTextObj.Font.Color = vbBlack
      ors.MoveNext
   Loop
   
   If (IsWirelinePressure) Then
    m_DrawFromLoadView = True
    DrawPressureGraph FormName, cu, graMainChart, lCurrentLoggingRun, sStatusFilter, m_GroupSeries, sSuiteNo, sRunNo, m_Description, _
      m_UserCreated, m_DateCreated, m_DateModified, m_DrawFromLoadView, graGamma, bAutoScale, sSelectIDArr, "ALL" 'pCurrentType
     
     m_DrawFromLoadView = False
   End If
   
   If sXAxisID = "" Or sYAxisID = "" Then
      bAutoScale = True
      ScalePressureGraph bAutoScale, graMainChart
   End If
   
   If (Not graGamma Is Nothing) Then
    graMainChart.YAxisLabel.Visible = Not graGamma.Visible
    graMainChart.YAxis.ShowScale = Not graGamma.Visible
    graMainChart.YAxis.AxisTickMark = tmNone
    graMainChart.YAxis.MinorAxisTickMark = tmNone
   
    graMainChart.Refresh
    SyncGamma graGamma, graMainChart
  End If
   
   'Update last view used
   OpenSettingsRS sLocalPath
   UpdateSettingInRS App.Title, "PressureView", lCurrentLoggingRun, m_CurViewID
   SaveSettingsRS
   CloseSettingsRS
   
exit_sub:
   m_DrawFromLoadView = False
   
   ReleaseObject oPtA
   ReleaseObject oPtB
   ReleaseObject oLineObj
   ReleaseObject oTextObj
   ReleaseObject oSeries
   ReleaseObject oTrend
   'ReleaseObject ofrmSelect
   ReleaseObject ors
   RWEB_Close
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, FormName & ".LoadTheView()"
   Resume exit_sub
Resume
End Sub

Public Sub SyncGamma(graGamma As PDSIGraph, graMainChart As PDSIGraph)
  If (Not graGamma Is Nothing) Then
  
   With graGamma
      .ChartLabel.Visible = graMainChart.ChartLabel.Visible
      .ChartLabel.Font.FontName = graMainChart.ChartLabel.Font.FontName
      .ChartLabel.Font.Size = graMainChart.ChartLabel.Font.Size
      .ChartLabel.Font.Bold = graMainChart.ChartLabel.Font.Bold
      .ChartLabel.Font.Italic = graMainChart.ChartLabel.Font.Italic
      .ChartLabel.Font.Underline = graMainChart.ChartLabel.Font.Underline
      .ChartLabel.Font.Strikethru = graMainChart.ChartLabel.Font.Strikethru
      '.ChartLabel.Font.FontName = oCtrl.ChartLabel.Font.FontName
      'X Axis
'               .XAxis.ShowGridlines = oCtrl.XAxis.ShowGridlines
'               .XAxis.ShowMinorGridlines = oCtrl.XAxis.ShowMinorGridlines
'               .XAxis.MinorAxisColor = oCtrl.XAxis.MinorAxisColor
'               .XAxis.MinorAxisLineStyle = oCtrl.XAxis.MinorAxisLineStyle
'               .XAxis.MinorAxisTickMark = oCtrl.XAxis.MinorAxisTickMark
'
'               .XAxis.AxisColor = oCtrl.XAxis.AxisColor
'               .XAxis.AxisLineStyle = oCtrl.XAxis.AxisLineStyle
'               .XAxis.AxisTickMark = oCtrl.XAxis.AxisTickMark
'
'               .XAxis.Font.Bold = oCtrl.XAxis.Font.Bold
'               .XAxis.Font.Color = oCtrl.XAxis.Font.Color
'               .XAxis.Font.FontName = oCtrl.XAxis.Font.FontName
'               .XAxis.Font.Italic = oCtrl.XAxis.Font.Italic
'               .XAxis.Font.Size = oCtrl.XAxis.Font.Size
'               .XAxis.Font.Strikethru = oCtrl.XAxis.Font.Strikethru
'               .XAxis.Font.Underline = oCtrl.XAxis.Font.Underline
      
      'Y Axis
      .YAxis.min = graMainChart.YAxis.min
      .YAxis.Max = graMainChart.YAxis.Max
      .YAxis.unit = graMainChart.YAxis.unit
      .YAxis.MinorUnit = graMainChart.YAxis.MinorUnit
      
'               .YAxis.ShowGridlines = oCtrl.YAxis.ShowGridlines
'               .YAxis.ShowMinorGridlines = oCtrl.YAxis.ShowMinorGridlines
'               .YAxis.AxisColor = oCtrl.YAxis.AxisColor
'               .YAxis.AxisLineStyle = oCtrl.YAxis.AxisLineStyle
'               .YAxis.AxisTickMark = oCtrl.YAxis.AxisTickMark
'               .YAxis.MinorAxisColor = oCtrl.YAxis.MinorAxisColor
'               .YAxis.MinorAxisLineStyle = oCtrl.YAxis.MinorAxisLineStyle
'               .YAxis.MinorAxisTickMark = oCtrl.YAxis.MinorAxisTickMark
      .YAxis.Reverse = graMainChart.YAxis.Reverse
      
'               .YAxis.Font.Bold = oCtrl.YAxis.Font.Bold
'               .YAxis.Font.Color = oCtrl.YAxis.Font.Color
'               .YAxis.Font.FontName = oCtrl.YAxis.Font.FontName
'               .YAxis.Font.Italic = oCtrl.YAxis.Font.Italic
'               .YAxis.Font.Size = oCtrl.YAxis.Font.Size
'               .YAxis.Font.Strikethru = oCtrl.YAxis.Font.Strikethru
'               .YAxis.Font.Underline = oCtrl.YAxis.Font.Underline
      
      With .YAxisLabel
'                  .Caption = oCtrl.YAxisLabel.Caption
'                  '.Visible = oCtrl.YAxisLabel.Visible
'                  With .Font
'                     .Bold = oCtrl.YAxisLabel.Font.Bold
'                     .Color = oCtrl.YAxisLabel.Font.Color
'                     .FontName = oCtrl.YAxisLabel.Font.FontName
'                     .Italic = oCtrl.YAxisLabel.Font.Italic
'                     .Size = oCtrl.YAxisLabel.Font.Size
'                     .Strikethru = oCtrl.YAxisLabel.Font.Strikethru
'                     .Underline = oCtrl.YAxisLabel.Font.Underline
'                  End With
      End With
      
      With .XAxisLabel
'                  .Caption = oCtrl.XAxisLabel.Caption ' sPlotItemName(0) ' "CGR"
         .Visible = graMainChart.XAxisLabel.Visible 'True
         With .Font
            .Bold = graMainChart.XAxisLabel.Font.Bold
            .Color = graMainChart.XAxisLabel.Font.Color
            .FontName = graMainChart.XAxisLabel.Font.FontName
            .Italic = graMainChart.XAxisLabel.Font.Italic
            .Size = graMainChart.XAxisLabel.Font.Size
            .Strikethru = graMainChart.XAxisLabel.Font.Strikethru
            .Underline = graMainChart.XAxisLabel.Font.Underline
         End With
      End With
               
'               .ChartBackColor = oCtrl.ChartBackColor
  
      .Refresh
   End With
   End If
End Sub

Private Sub drawPlotPressureGraph(m_GroupSeries As Integer, cu As UOM, graMainChart As PDSIGraph, lCurrentLoggingRun As String, FormName As String, sSql As String, sourceData As String)
   Dim oPressureSeries As PDSIGraphing.CSeries
   Dim oOutlierSeries As PDSIGraphing.CSeries
   Dim oHydrostaticPressureSeries As PDSIGraphing.CSeries
   Dim oAnnualPressureBeforeSeries As PDSIGraphing.CSeries
   Dim oAnnualPressureAfterSeries As PDSIGraphing.CSeries

   Dim ors As ADODB.Recordset
   Dim bAddGroup As Boolean
   Dim szRunDesc As String
   Dim sCurrentWellID As String
   Dim nSeriesColr As Long
   Dim nSeriesShape As Long
   Dim sCurrentRunID As String
   Dim sCurrentSuiteID As String
   Dim sCurrentHoleID As String
   Dim sY As Double
   Dim sX As Double
   Dim szXUOM_Label As String
   Dim szYUOM_Label As String
   Dim sKey As String
   Dim sFlagSource As String
   
   sCurrentRunID = ""
   nSeriesColr = 0
   nSeriesShape = 0
   szYUOM_Label = cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS")
   szXUOM_Label = cu.Label("Wireline_Pressure_Data_Table", "FSIP_psia")

   sFlagSource = ""
   If sourceData = SWIRELINE Then
      sFlagSource = "W"
   ElseIf sourceData = SLWD Then
      sFlagSource = "L"
   End If
   
   
   Set ors = New ADODB.Recordset 'rs.Clone(adLockReadOnly)
   RWEB_Open
   ors.open sSql, cnRweb, adOpenDynamic, adLockOptimistic
   Set ors.ActiveConnection = Nothing
   RWEB_Close
      
   If (Not ors.EOF) And (Not ors.BOF) Then   'Check if any data
      With ors
         'Process UOM (Pretest_Depth_TVDSS)
         .MoveFirst
         Do While Not .EOF
            If Not IsNull(.Fields("Pretest_Depth_TVDSS").value) Then
               .Fields("Pretest_Depth_TVDSS").value = cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", .Fields("Pretest_Depth_TVDSS").value)
            End If
            ors.MoveNext
         Loop
      
         
         'Process UOM (FSIP_psia)
         .MoveFirst
         Do While Not .EOF
            If Not IsNull(ors.Fields("FSIP_psia").value) Then
               .Fields("FSIP_psia").value = cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", .Fields("FSIP_psia").value)
            End If
            .MoveNext
         Loop
            
          
         .MoveFirst
         Do While Not .EOF
            If Not IsNull(ors.Fields("Hydrostatic_After_psia").value) Then
               .Fields("Hydrostatic_After_psia").value = cu.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", .Fields("Hydrostatic_After_psia").value)
            End If
            .MoveNext
         Loop
         
         
         'Process UOM (Annual Pressure Before)
         .MoveFirst
         Do While Not .EOF
            If Not IsNull(ors.Fields("AnnualPressureBefore").value) Then
               .Fields("AnnualPressureBefore").value = cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureBefore", .Fields("AnnualPressureBefore").value)
            End If
            .MoveNext
         Loop
         
         
         'Process UOM (Annual Pressure After)
         .MoveFirst
         Do While Not .EOF
            If Not IsNull(ors.Fields("AnnualPressureAfter").value) Then
               .Fields("AnnualPressureAfter").value = cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureAfter", .Fields("AnnualPressureAfter").value)
            End If
            .MoveNext
         Loop
     
         .MoveFirst
     End With  'With oRS
   End If   'If (Not oRS.EOF) And (Not oRS.BOF) Then   'Check if any data
   
   
   
   
   Do While Not ors.EOF
      
      With graMainChart
      
         bAddGroup = False
         
         Select Case m_GroupSeries
            Case 3 'ByRun
               If ors.Fields("WRAuto").value <> sCurrentRunID Then
                  bAddGroup = True
                  szRunDesc = sFlagSource & "- " & ors.Fields("Well").value & ", Suite: " & ors.Fields("Suite").value & ", Run: " & ors.Fields("Run_Number").value 'YFC 20251003 Add Flag Source Data Pressure
                  sCurrentWellID = ors.Fields("WRAuto").value
               End If
            Case 2 'BySuite
               If ors.Fields("WHAuto").value <> sCurrentSuiteID Then
                  bAddGroup = True
                  szRunDesc = sFlagSource & "- " & ors.Fields("Well").value & ", Suite: " & ors.Fields("Suite").value 'YFC 20251003 Add Flag Source Data Pressure
                  sCurrentWellID = ors.Fields("WHAuto").value
               End If
            Case 1   'ByHole
               If ors.Fields("WRAuto").value <> sCurrentRunID Then
                  bAddGroup = True
                  szRunDesc = sFlagSource & "- " & ors.Fields("Well").value & " " & ors.Fields("WellType").value 'YFC 20251003 Add Flag Source Data Pressure
                  sCurrentWellID = ors.Fields("HoleID").value
               End If
            Case Else  'Group by Well
               If ors.Fields("Seq").value <> sCurrentWellID Then
                  bAddGroup = True
                  szRunDesc = sFlagSource & ors.Fields("Well").value 'YFC 20251003 Add Flag Source Data Pressure
                  sCurrentWellID = ors.Fields("Seq").value
               End If
         End Select
         
         If bAddGroup Then
            nSeriesColr = nSeriesColr + 1
            If nSeriesColr > 14 Then
               nSeriesColr = 0
            End If
            
            nSeriesShape = nSeriesShape + 1
            If nSeriesShape = stCross Then
               nSeriesShape = nSeriesShape + 1
            ElseIf nSeriesShape > stCrossX Then
               nSeriesShape = 1
            End If
            
            ReleaseObject oPressureSeries
            ReleaseObject oOutlierSeries
            ReleaseObject oHydrostaticPressureSeries
            ReleaseObject oAnnualPressureBeforeSeries
            ReleaseObject oAnnualPressureAfterSeries
         End If
         
         If ors.Fields("WRAuto").value <> sCurrentRunID Then
            sCurrentRunID = ors.Fields("WRAuto").value
         End If
         If ors.Fields("WHAuto").value <> sCurrentSuiteID Then
            sCurrentSuiteID = ors.Fields("WHAuto").value
         End If
         If ors.Fields("HoleID").value <> sCurrentHoleID Then
            sCurrentHoleID = ors.Fields("HoleID").value
         End If
         
         'Pretest_Depth_TVDSS
         If Not IsNull(ors.Fields("Pretest_Depth_TVDSS").value) Then
            sY = ors.Fields("Pretest_Depth_TVDSS").value
         Else
            sY = 0
         End If
         'FSIP_psia
         If Not IsNull(ors.Fields("FSIP_psia").value) Then
            sX = ors.Fields("FSIP_psia").value
         Else
            sX = 0
         End If
         
         
         If sX <> 0 And sY <> 0 Then
            'Outlier_Point
            If Not IsNull(ors.Fields("Outlier_Point").value) Then
               If ors.Fields("Outlier_Point").value <> False Then
                  If sX <> 0 And sY <> 0 Then
                     If oOutlierSeries Is Nothing Then
                        sKey = "O" & CStr(sCurrentWellID)
                        On Error Resume Next
                        Set oOutlierSeries = .Series(sKey)
                        On Error GoTo err_handler
                        If oOutlierSeries Is Nothing Then
                           Set oOutlierSeries = .Series.Add("Outlier " & szRunDesc, "", sKey)
                           Select Case nSeriesColr
                              Case 0:  oOutlierSeries.SeriesShapeColor = CLng(&H0&)     'Black
                              Case 1:  oOutlierSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
                              Case 2:  oOutlierSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
                              Case 3:  oOutlierSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
                              Case 4:  oOutlierSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
                              Case 5:  oOutlierSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
                              Case 6:  oOutlierSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
                              
                              Case 7:  oOutlierSeries.SeriesShapeColor = CLng(&HFF&)    'Red
                              Case 8:  oOutlierSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
                              Case 9:  oOutlierSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
                              Case 10: oOutlierSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
                              Case 11: oOutlierSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
                              Case 12: oOutlierSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
                              
                              Case 13: oOutlierSeries.SeriesShapeColor = CLng(&H808080) 'Grey
                              Case 14: oOutlierSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
                              
                              Case Else
                                 'oOutlierSeries.SeriesShapeColor = vbRed
                           End Select
                           With oOutlierSeries
                              .SeriesShapeSize = 3 '2
                              .SeriesShape = stCross
                              .CanShift = True
                              
                              .TipOrderXY = False
                              .XLabel = "Pressure"
                              .XDecimals = 2
                              .XUOM = szXUOM_Label
                              
                              .YLabel = "Depth"
                              .YDecimals = 1
                              .YUOM = szYUOM_Label
                           End With
                        Else
                           oOutlierSeries.Deleted = False
                        End If
                     End If
                     oOutlierSeries.SeriesPoints.Add sX, sY, "O" & ors.Fields("WPDAuto").value
                  End If
               Else
                  If oPressureSeries Is Nothing Then
                     sKey = "P" & CStr(sCurrentWellID)
                     On Error Resume Next
                     Set oPressureSeries = .Series(sKey)
                     'Set oPressureSeries = Nothing
                     On Error GoTo err_handler
                     If oPressureSeries Is Nothing Then
                        Set oPressureSeries = .Series.Add(szRunDesc, "", sKey)
                        Select Case nSeriesColr
                           Case 0:  oPressureSeries.SeriesShapeColor = CLng(&H0&)     'Black
                           Case 1:  oPressureSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
                           Case 2:  oPressureSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
                           Case 3:  oPressureSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
                           Case 4:  oPressureSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
                           Case 5:  oPressureSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
                           Case 6:  oPressureSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
                           
                           Case 7:  oPressureSeries.SeriesShapeColor = CLng(&HFF&)    'Red
                           Case 8:  oPressureSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
                           Case 9:  oPressureSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
                           Case 10: oPressureSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
                           Case 11: oPressureSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
                           Case 12: oPressureSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
                           
                           Case 13: oPressureSeries.SeriesShapeColor = CLng(&H808080) 'Grey
                           Case 14: oPressureSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
                           Case Else
                              'oPressureSeries.SeriesShapeColor = vbRed
                        End Select
                        With oPressureSeries
                           .SeriesShapeSize = 3
                           .SeriesShape = nSeriesShape
                           
                           .CanShift = True
                              
                           .TipOrderXY = False
                           .XLabel = "Pressure"
                           .XDecimals = 2
                           .XUOM = szXUOM_Label
                           .YLabel = "Depth"
                           .YDecimals = 1
                           .YUOM = szYUOM_Label
                        End With
                     Else
                        oPressureSeries.Deleted = False
                     End If
                  End If
                  
                  'YFC 20241024 sumber data dari wireline bentuknya bulat penuh, jika tidak bentuknya bulat kosong
                  If sourceData = "LWDP" Then
                     oPressureSeries.SeriesShape = 2
                  Else
                     oPressureSeries.SeriesShape = nSeriesShape
                  End If
                  
                  oPressureSeries.SeriesPoints.Add sX, sY, "P" & ors.Fields("WPDAuto").value
               End If
            Else
               If oPressureSeries Is Nothing Then
                  sKey = "P" & CStr(sCurrentWellID)
                  On Error Resume Next
                  Set oPressureSeries = .Series(sKey)
                  On Error GoTo err_handler
                  If oPressureSeries Is Nothing Then
                     Set oPressureSeries = .Series.Add(szRunDesc, "", sKey)
                     Select Case nSeriesColr
                        Case 0:  oPressureSeries.SeriesShapeColor = CLng(&H0&)     'Black
                        Case 1:  oPressureSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
                        Case 2:  oPressureSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
                        Case 3:  oPressureSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
                        Case 4:  oPressureSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
                        Case 5:  oPressureSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
                        Case 6:  oPressureSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
                        
                        Case 7:  oPressureSeries.SeriesShapeColor = CLng(&HFF&)    'Red
                        Case 8:  oPressureSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
                        Case 9:  oPressureSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
                        Case 10: oPressureSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
                        Case 11: oPressureSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
                        Case 12: oPressureSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
                        
                        Case 13: oPressureSeries.SeriesShapeColor = CLng(&H808080) 'Grey
                        Case 14: oPressureSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
                        Case Else
                           'oPressureSeries.SeriesShapeColor = vbRed
                     End Select
                     
                     With oPressureSeries
                        .SeriesShapeSize = 3
                        .SeriesShape = nSeriesShape
                        .CanShift = True
                  
                        .TipOrderXY = False
                        .XLabel = "Pressure"
                        .XDecimals = 2
                        .XUOM = szXUOM_Label
                        .YLabel = "Depth"
                        .YDecimals = 1
                        .YUOM = szYUOM_Label
                     
                     End With
                  Else
                     oPressureSeries.Deleted = False
                  End If
               End If
               oPressureSeries.SeriesPoints.Add sX, sY, "P" & ors.Fields("WPDAuto").value
            End If
         End If
         
         'Hydrostatic_After_psia
         If sCurrentRunID = lCurrentLoggingRun Then    'Restrict to current Run
            If Not IsNull(ors.Fields("Hydrostatic_After_psia").value) Then
               sX = ors.Fields("Hydrostatic_After_psia").value 'cu.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", oRS.Fields("Hydrostatic_After_psia").Value)
            Else
               sX = 0
            End If
            If sX <> 0 And sY <> 0 Then
               If oHydrostaticPressureSeries Is Nothing Then
                  sKey = "H" & CStr(sCurrentWellID)
                  On Error Resume Next
                  Set oHydrostaticPressureSeries = .Series(sKey)
                  On Error GoTo err_handler
                  If oHydrostaticPressureSeries Is Nothing Then
                     Set oHydrostaticPressureSeries = .Series.Add("Hydrostatic " & szRunDesc, "", sKey)
                     Select Case nSeriesColr
                        Case 0:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H0&)     'Black
                        Case 1:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
                        Case 2:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
                        Case 3:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
                        Case 4:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
                        Case 5:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
                        Case 6:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
                        
                        Case 7:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF&)    'Red
                        Case 8:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
                        Case 9:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
                        Case 10: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
                        Case 11: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
                        Case 12: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
                        
                        Case 13: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H808080) 'Grey
                        Case 14: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
                        Case Else
                           'oHydrostaticPressureSeries.SeriesShapeColor = vbRed
                     End Select
                     With oHydrostaticPressureSeries
                        .SeriesShapeSize = 1
                        .SeriesShape = stCircle
                        .CanShift = True
                        
                        .TipOrderXY = False
                        .XLabel = "Pressure"
                        .XDecimals = 2
                        .XUOM = szXUOM_Label
                        .YLabel = "Depth"
                        .YDecimals = 1
                        .YUOM = szYUOM_Label
                     End With
                  Else
                     oHydrostaticPressureSeries.Deleted = False
                  End If
               End If
               oHydrostaticPressureSeries.SeriesPoints.Add sX, sY, "H" & ors.Fields("WPDAuto").value
            End If
         End If
         
         
         
         'AnnualPressureBefore
         If sCurrentRunID = lCurrentLoggingRun Then    'Restrict to current Run
            If Not IsNull(ors.Fields("AnnualPressureBefore").value) Then
               sX = ors.Fields("AnnualPressureBefore").value 'cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureBefore", oRS.Fields("AnnualPressureBefore").Value)
            Else
               sX = 0
            End If
            If sX <> 0 And sY <> 0 Then
               If oAnnualPressureBeforeSeries Is Nothing Then
                  sKey = "APB" & CStr(sCurrentWellID)
                  On Error Resume Next
                  Set oAnnualPressureBeforeSeries = .Series(sKey)
                  On Error GoTo err_handler
                  If oAnnualPressureBeforeSeries Is Nothing Then
                     Set oAnnualPressureBeforeSeries = .Series.Add("Annual Pressure Before " & szRunDesc, "", sKey)
                     Select Case nSeriesColr
                        Case 0:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H0&)     'Black
                        Case 1:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
                        Case 2:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
                        Case 3:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
                        Case 4:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
                        Case 5:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
                        Case 6:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
                        
                        Case 7:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF&)    'Red
                        Case 8:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
                        Case 9:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
                        Case 10: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
                        Case 11: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
                        Case 12: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
                        
                        Case 13: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H808080) 'Grey
                        Case 14: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
                        Case Else
                           'oAnnualPressureBeforeSeries.SeriesShapeColor = vbRed
                     End Select
                     With oAnnualPressureBeforeSeries
                        .SeriesShapeSize = 3
                        .SeriesShape = stTriangle
                        .CanShift = True
                        
                        .TipOrderXY = False
                        .XLabel = "Pressure"
                        .XDecimals = 2
                        .XUOM = szXUOM_Label
                        .YLabel = "Depth"
                        .YDecimals = 1
                        .YUOM = szYUOM_Label
                     
                     End With
                  Else
                     oAnnualPressureBeforeSeries.Deleted = False
                  End If
               End If
               oAnnualPressureBeforeSeries.SeriesPoints.Add sX, sY, "APB" & ors.Fields("WPDAuto").value
            End If
         End If
         
         
         
         'AnnualPressureAfter
         If sCurrentRunID = lCurrentLoggingRun Then
            If Not IsNull(ors.Fields("AnnualPressureAfter").value) Then
               sX = ors.Fields("AnnualPressureAfter").value
            Else
               sX = 0
            End If
            If sX <> 0 And sY <> 0 Then
               If oAnnualPressureAfterSeries Is Nothing Then
                  sKey = "APA" & CStr(sCurrentWellID)
                  On Error Resume Next
                  Set oAnnualPressureAfterSeries = .Series(sKey)
                  On Error GoTo err_handler
                  If oAnnualPressureAfterSeries Is Nothing Then
                     Set oAnnualPressureAfterSeries = .Series.Add("Annual Pressure After " & szRunDesc, "", sKey) ', "APB" & CStr(.Series.Count + 1))
                     Select Case nSeriesColr
                        Case 0:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H0&)     'Black
                        Case 1:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
                        Case 2:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
                        Case 3:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
                        Case 4:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
                        Case 5:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
                        Case 6:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
                        
                        Case 7:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF&)    'Red
                        Case 8:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
                        Case 9:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
                        Case 10: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
                        Case 11: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
                        Case 12: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
                        
                        Case 13: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H808080) 'Grey
                        Case 14: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
                        Case Else
                           'oAnnualPressureBeforeSeries.SeriesShapeColor = vbRed
                     End Select
                     With oAnnualPressureAfterSeries
                        .SeriesShapeSize = 3
                        .SeriesShape = stBox
                        .CanShift = True
                        
                        .TipOrderXY = False
                        .XLabel = "Pressure"
                        .XDecimals = 2
                        .XUOM = szXUOM_Label
                        .YLabel = "Depth"
                        .YDecimals = 1
                        .YUOM = szYUOM_Label
                     
                     End With
                  Else
                     oAnnualPressureAfterSeries.Deleted = False
                  End If
               End If
               oAnnualPressureAfterSeries.SeriesPoints.Add sX, sY, "APA" & ors.Fields("WPDAuto").value
            End If
         End If
         
         
         ors.MoveNext
         
      End With
   Loop
   
exit_sub:
   RWEB_Close
   ReleaseObject ors
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, FormName & ".drawPlotPressureGraph"

End Sub

Private Function querySQL(sStatusFilter As String, lCurrentLoggingRun As String, sSelectSQL As String, pCurrentType As String) As String
   Dim sSql As String
   If pCurrentType = SWIRELINE Then
      sSql = "SELECT W.Well, W.Seq,WR.WRAuto, WR.Run_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia, AnnualPressureBefore, AnnualPressureAfter, "
      sSql = sSql & " WPDAuto,Suite, WH.WHAuto, ST.HoleID, ST.WellType "
      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
      sSql = sSql & "   INNER JOIN Wireline_Run_Table WR ON WPD.WRAuto=WR.WRAuto) "
      sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WR.WHAuto=WH.WHAuto "
      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID"
      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
   
      If Len(sSelectSQL) <> 0 Then
         sSql = sSql & " WHERE WR.WRAuto IN (" & sSelectSQL & ")"
      Else
         ReDim sSelectIDArr(0)
         sSql = sSql & " WHERE WR.WRAuto = " & SqlChar(lCurrentLoggingRun)
      End If
      
      If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
         sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
         sSql = sSql & " OR WPD.WRAuto=" & SqlChar(lCurrentLoggingRun)
      End If
         
      sSql = sSql & " ORDER BY W.Well,W.Seq,ST.Sidetrack,ST.ko_depth,WH.WHAuto,WR.Seq"
      
   ElseIf pCurrentType = "LWDP" Then
      sSql = "SELECT  W.Well, W.Seq, WR.LWDHeader_ID AS WRAuto, Convert(Nvarchar(2),WR.RunNo) AS Run_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia, AnnualPressureBefore, AnnualPressureAfter, "
      sSql = sSql & " WPDAuto, 'None' AS Suite, NULL AS WHAuto, ST.HoleID, ST.WellType "
      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
      sSql = sSql & "   INNER JOIN LWD_HEADER WR ON WPD.WRAuto=WR.LWDHeader_ID) "
      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WR.Hole_ID = ST.HoleID "
      sSql = sSql & "   INNER JOIN Well_Table W ON WR.Well_ID = W.Seq "
   
      If Len(sSelectSQL) <> 0 Then
         sSql = sSql & " WHERE WR.LWDHeader_ID IN (" & sSelectSQL & ")"
      Else
         ReDim sSelectIDArr(0)
         sSql = sSql & " WHERE WR.LWDHeader_ID = " & SqlChar(lCurrentLoggingRun)
      End If
      
      If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
         sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
         sSql = sSql & " OR WPD.WRAuto=" & SqlChar(lCurrentLoggingRun)
      End If
      
      sSql = sSql & " ORDER BY W.Well,W.Seq,ST.Sidetrack,ST.ko_depth"
      
   End If
      
   querySQL = sSql
End Function



Public Sub DrawPressureGraph(FormName As String, cu As UOM, graMainChart As PDSIGraph, lCurrentLoggingRun As String, sStatusFilter As String, _
  m_GroupSeries As Integer, sSuiteNo As String, sRunNo As String, m_Description As String, m_UserCreated As String, m_DateCreated As String, _
  m_DateModified As String, m_DrawFromLoadView As Boolean, graGamma As PDSIGraph, bAutoScale As Boolean, sSelectIDArr() As String, Optional pCurrentType As String = SWIRELINE)

   Dim sSql As String
   Dim lVar As Long
   Dim sSelectSQL As String
   Dim oSeries As CSeries

   On Error GoTo err_handler
   
   With graMainChart
      If (IsWirelinePressure) Then
         For Each oSeries In .Series
            oSeries.Deleted = True
            Do While oSeries.SeriesPoints.Count > 0
               oSeries.SeriesPoints.Remove (1)
            Loop
         Next
      End If
   
      
      
      sSelectSQL = ""
      For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
         If Len(sSelectIDArr(lVar)) <> 0 Then
            If Len(sSelectSQL) <> 0 Then
               sSelectSQL = sSelectSQL & ","
            End If
            sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
         End If
      Next lVar
      
      If pCurrentType = SWIRELINE Then
         sSql = querySQL(sStatusFilter, lCurrentLoggingRun, sSelectSQL, pCurrentType)
         Call drawPlotPressureGraph(m_GroupSeries, cu, graMainChart, lCurrentLoggingRun, FormName, sSql, SWIRELINE)
      ElseIf pCurrentType = SLWD Then
         sSql = querySQL(sStatusFilter, lCurrentLoggingRun, sSelectSQL, pCurrentType)
         Call drawPlotPressureGraph(m_GroupSeries, cu, graMainChart, lCurrentLoggingRun, FormName, sSql, SLWD)
      ElseIf pCurrentType = SALL Then
         sSql = querySQL(sStatusFilter, lCurrentLoggingRun, sSelectSQL, SWIRELINE)
         Call drawPlotPressureGraph(m_GroupSeries, cu, graMainChart, lCurrentLoggingRun, FormName, sSql, SWIRELINE)
         
         sSql = querySQL(sStatusFilter, lCurrentLoggingRun, sSelectSQL, SLWD)
         Call drawPlotPressureGraph(m_GroupSeries, cu, graMainChart, lCurrentLoggingRun, FormName, sSql, SLWD)
      End If
      
      With .GraphLegend
         '.VAlign = vAlignBottom
         '.HAlign = hAlignLeft
         '.Visible = True
            
         '.Font.FontName = "Arial"
         '.Font.Size = 9
      End With
   
   End With
   
   graMainChart.Text_WellPath = Current.Well.Name
   graMainChart.Text_Suite = "Suite: " & sSuiteNo & " / Run: " & sRunNo
   graMainChart.Text_ViewTitle = "View: " & m_Description
   graMainChart.Text_Author = "Author: " & m_UserCreated
   graMainChart.Text_Created = "Created: " & m_DateCreated
   graMainChart.Text_Modified = "Modified: " & m_DateModified
   graMainChart.ClearTools
   graMainChart.UnselectAll
   
On Error Resume Next
   graMainChart.Trends.Remove "xxGradxx"
   
On Error GoTo err_handler
   If pCurrentType = SWIRELINE Or pCurrentType = SLWD Then
      RecalcGradientLine FormName, m_GroupSeries, graMainChart, cu, pCurrentType
   ElseIf pCurrentType = SALL Then
      RecalcGradientLine FormName, m_GroupSeries, graMainChart, cu, SALL
   End If
   
   If Not m_DrawFromLoadView Then
      Call ScalePressureGraph(bAutoScale, graMainChart)
   End If
   
   If Not m_DrawFromLoadView Then
      With graMainChart
         With .YAxis
            .AxisTickMark = tmNone
            .MinorAxisTickMark = tmNone
            .ShowScale = Not graGamma.Visible 'False
         End With
            
         .YAxisLabel.Visible = Not graGamma.Visible 'False
      End With
   End If
   
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, FormName & ".DrawPressureGraph"
   Resume exit_sub
   Resume
   Resume Next

End Sub


'Public Sub DrawPressureGraph(FormName As String, cu As UOM, graMainChart As PDSIGraph, lCurrentLoggingRun As String, sStatusFilter As String, _
'  m_GroupSeries As Integer, sSuiteNo As String, sRunNo As String, m_Description As String, m_UserCreated As String, m_DateCreated As String, _
'  m_DateModified As String, m_DrawFromLoadView As Boolean, graGamma As PDSIGraph, bAutoScale As Boolean, sSelectIDArr() As String, Optional pCurrentType As String = "WIRELINEP")
'
'
'Dim oPressureSeries As PDSIGraphing.CSeries
'Dim oOutlierSeries As PDSIGraphing.CSeries
'Dim oHydrostaticPressureSeries As PDSIGraphing.CSeries
'Dim oAnnualPressureBeforeSeries As PDSIGraphing.CSeries
'Dim oAnnualPressureAfterSeries As PDSIGraphing.CSeries
'
'
'Dim ors As ADODB.Recordset
'Dim sY As Double, sX As Double
'Dim sMinX As Double, sMaxX As Double, sMinY As Double, sMaxY As Double
'
'Dim sSql As String
'Dim nSeriesColr As Long
'Dim nSeriesShape As Long
'Dim szRunDesc As String
'Dim lVar As Long
'Dim sSelectSQL As String
'Dim sCurrentWellID As String
'Dim sCurrentRunID As String
'Dim sCurrentSuiteID As String
'Dim sCurrentHoleID As String
'Dim oSeries As CSeries
'Dim sKey As String
'Dim bAddGroup As Boolean
'Dim szXUOM_Label As String
'Dim szYUOM_Label As String
'
'Dim filterAll1 As String
'Dim filterAll2 As String
'Dim filterAll3 As String
'
'
'   On Error GoTo err_handler
'
'   'SetupGraphRecordSet
'
'   sCurrentRunID = ""
'   nSeriesColr = 0
'   nSeriesShape = 0 '1 '1=stCircle  'stTube=6
'
'   szYUOM_Label = cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS")
'   szXUOM_Label = cu.Label("Wireline_Pressure_Data_Table", "FSIP_psia")
'
'
'   With graMainChart
'      '.InitGraph
'
''      Do While .Series.Count > 0
''         .Series.Remove (1)
''      Loop
'  If (IsWirelinePressure) Then
'      For Each oSeries In .Series
'         'oSeries.Visible = False
'         oSeries.Deleted = True
'         Do While oSeries.SeriesPoints.Count > 0
'            oSeries.SeriesPoints.Remove (1)
'         Loop
'      Next
'   End If
'
'   filterAll1 = ""
'   filterAll2 = ""
'
'   sSelectSQL = ""
'   If pCurrentType = "WIRELINEP" Then
'      sSql = "SELECT W.Well, W.Seq,WR.WRAuto, WR.Run_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia, AnnualPressureBefore, AnnualPressureAfter, "
'      sSql = sSql & " WPDAuto,Suite, WH.WHAuto, ST.HoleID, ST.WellType "
'      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
'      sSql = sSql & "   INNER JOIN Wireline_Run_Table WR ON WPD.WRAuto=WR.WRAuto) "
'      sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WR.WHAuto=WH.WHAuto "
'      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID"
'      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
'   ElseIf pCurrentType = "LWDP" Then
'      sSql = "SELECT  W.Well, W.Seq, WR.LWDHeader_ID AS WRAuto, Convert(Nvarchar(2),WR.RunNo) AS Run_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia, AnnualPressureBefore, AnnualPressureAfter, "
'      sSql = sSql & " WPDAuto, 'None' AS Suite, NULL AS WHAuto, ST.HoleID, ST.WellType "
'      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
'      sSql = sSql & "   INNER JOIN LWD_HEADER WR ON WPD.WRAuto=WR.LWDHeader_ID) "
'      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WR.Hole_ID = ST.HoleID "
'      sSql = sSql & "   INNER JOIN Well_Table W ON WR.Well_ID = W.Seq "
'   End If
'
'
'   'sSQL = sSQL & "         AND Wireline_Header_Table.WHAuto=" & SqlChar(lCurrentLoggingSuite)
''sSQL = sSQL & " AND Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'   For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'      If Len(sSelectIDArr(lVar)) <> 0 Then
'         If Len(sSelectSQL) <> 0 Then
'            sSelectSQL = sSelectSQL & ","
'         End If
'         sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'      End If
'   Next lVar
'   If Len(sSelectSQL) <> 0 Then
'      If pCurrentType = "WIRELINEP" Then
'         sSql = sSql & " WHERE WR.WRAuto IN (" & sSelectSQL & ")"
'      ElseIf pCurrentType = "LWDP" Then
'         sSql = sSql & " WHERE WR.LWDHeader_ID IN (" & sSelectSQL & ")"
'      ElseIf pCurrentType = "ALL" Then
'         filterAll1 = " WHERE WR.WRAuto IN (" & sSelectSQL & ")"
'         filterAll2 = " WHERE WR.LWDHeader_ID IN (" & sSelectSQL & ")"
'      End If
'
'   Else
'      ReDim sSelectIDArr(0)
''      sSelectIDArr(0) = lCurrentLoggingRun
''      sSelectSQL = lCurrentLoggingRun
'      If pCurrentType = "WIRELINEP" Then
'         sSql = sSql & " WHERE WR.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      ElseIf pCurrentType = "LWDP" Then
'         sSql = sSql & " WHERE WR.LWDHeader_ID = " & SqlChar(lCurrentLoggingRun)
'      ElseIf pCurrentType = "ALL" Then
'         filterAll1 = " WHERE WR.WRAuto = " & SqlChar(lCurrentLoggingRun)
'         filterAll2 = " WHERE WR.LWDHeader_ID = " & SqlChar(lCurrentLoggingRun)
'      End If
'
'   End If
'
'   filterAll3 = ""
''   If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
''      sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
''      sSql = sSql & " OR WPD.WRAuto=" & SqlChar(lCurrentLoggingRun)
''
''      filterAll3 = " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter) & " OR WPD.WRAuto=" & SqlChar(lCurrentLoggingRun)
''   End If
'
'   Dim sqlTambahan As String
'   sqlTambahan = ""
'   If pCurrentType = "WIRELINEP" Then
'      sSql = sSql & " ORDER BY W.Well,W.Seq,ST.Sidetrack,ST.ko_depth,WH.WHAuto,WR.Seq"
'   ElseIf pCurrentType = "LWDP" Then
'      sSql = sSql & " ORDER BY W.Well,W.Seq,ST.Sidetrack,ST.ko_depth"
'   ElseIf pCurrentType = "ALL" Then
'      sSql = "(SELECT W.Well, W.Seq,WR.WRAuto, WR.Run_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia, AnnualPressureBefore, AnnualPressureAfter, "
'      sSql = sSql & " WPDAuto,Suite, WH.WHAuto, ST.HoleID, ST.WellType "
'      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
'      sSql = sSql & "   INNER JOIN Wireline_Run_Table WR ON WPD.WRAuto=WR.WRAuto) "
'      sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WR.WHAuto=WH.WHAuto "
'      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID"
'      sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
'      sSql = sSql & "   " & filterAll1 & " " & filterAll3
'      sSql = sSql & ") UNION ("
'      sSql = sSql & "SELECT W.Well, W.Seq, WR.LWDHeader_ID AS WRAuto, Convert(nvarchar(2),WR.RunNo) AS Run_Number,Pretest_Depth_TVDSS, FSIP_psia, Outlier_Point, Hydrostatic_After_psia, AnnualPressureBefore, AnnualPressureAfter, "
'      sSql = sSql & " WPDAuto, 'None' AS Suite, NULL AS WHAuto, ST.HoleID, ST.WellType "
'      sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
'      sSql = sSql & "   INNER JOIN LWD_HEADER WR ON WPD.WRAuto=WR.LWDHeader_ID) "
'      sSql = sSql & "   INNER JOIN tblSideTrack ST ON WR.Hole_ID = ST.HoleID "
'      sSql = sSql & "   INNER JOIN Well_Table W ON WR.Well_ID = W.Seq "
'      sSql = sSql & "   " & filterAll2 & "  " & filterAll3 & ") "
'   End If
'
'   Call drawPlotPressureGraph(m_GroupSeries, cu, graMainChart, lCurrentLoggingRun, FormName, sSql)
'
'
'   'sSQL = sSQL & " WHERE    WRAuto = " & SqlChar(lCurrentLoggingRun)
'
''      Set ors = New ADODB.Recordset 'rs.Clone(adLockReadOnly)
''      RWEB_Open
''      ors.open sSql, cnRweb, adOpenDynamic, adLockOptimistic
''      'ors.open sSql, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
''      Set ors.ActiveConnection = Nothing
''      RWEB_Close
''
''      If (Not ors.EOF) And (Not ors.BOF) Then   'Check if any data
''         With ors
''
''            'Process UOM (Pretest_Depth_TVDSS)
''            .MoveFirst
''            Do While Not .EOF
''               MsgBox (IIf(IsNull(.fields("Pretest_Depth_TVDSS").value), "", .fields("Pretest_Depth_TVDSS").value))
''               If Not IsNull(.fields("Pretest_Depth_TVDSS").value) Then
''                  .fields("Pretest_Depth_TVDSS").value = cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", .fields("Pretest_Depth_TVDSS").value)
''                  MsgBox ("Step 1.2")
''               End If
''               ors.MoveNext
''            Loop
''
''         MsgBox ("Step 2")
''
''            'Process UOM (FSIP_psia)
''            .MoveFirst
''            Do While Not .EOF
''               If Not IsNull(ors.fields("FSIP_psia").value) Then
''                  .fields("FSIP_psia").value = cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", .fields("FSIP_psia").value)
''               End If
''               .MoveNext
''            Loop
''
''
''         MsgBox ("Step 3")
''
''             'Process UOM (Hydrostatic_After_psia)
''            .MoveFirst
''            Do While Not .EOF
''               If Not IsNull(ors.fields("Hydrostatic_After_psia").value) Then
''                  .fields("Hydrostatic_After_psia").value = cu.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", .fields("Hydrostatic_After_psia").value)
''               End If
''               .MoveNext
''            Loop
''
''
''
''
''            'Process UOM (Annual Pressure Before)
''            .MoveFirst
''            Do While Not .EOF
''               If Not IsNull(ors.fields("AnnualPressureBefore").value) Then
''                  .fields("AnnualPressureBefore").value = cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureBefore", .fields("AnnualPressureBefore").value)
''               End If
''               .MoveNext
''            Loop
''
''            'Process UOM (Annual Pressure After)
''            .MoveFirst
''            Do While Not .EOF
''               If Not IsNull(ors.fields("AnnualPressureAfter").value) Then
''                  .fields("AnnualPressureAfter").value = cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureAfter", .fields("AnnualPressureAfter").value)
''               End If
''               .MoveNext
''            Loop
''
''            .MoveFirst
''        End With  'With oRS
''
''      End If   'If (Not oRS.EOF) And (Not oRS.BOF) Then   'Check if any data
''
''      Do While Not ors.EOF
''
''         bAddGroup = False
''
''         Select Case m_GroupSeries
''            Case 3 'ByRun
''               If ors.fields("WRAuto").value <> sCurrentRunID Then
''                  bAddGroup = True
''                  szRunDesc = ors.fields("Well").value & ", Suite: " & ors.fields("Suite").value & ", Run: " & ors.fields("Run_Number").value
''                  sCurrentWellID = ors.fields("WRAuto").value
''               End If
''            Case 2 'BySuite
''               If ors.fields("WHAuto").value <> sCurrentSuiteID Then
''                  bAddGroup = True
''                  szRunDesc = ors.fields("Well").value & ", Suite: " & ors.fields("Suite").value
''                  sCurrentWellID = ors.fields("WHAuto").value
''               End If
''            Case 1   'ByHole
''               If ors.fields("WRAuto").value <> sCurrentRunID Then
''                  bAddGroup = True
''                  szRunDesc = ors.fields("Well").value & " " & ors.fields("WellType").value
''                  sCurrentWellID = ors.fields("HoleID").value
''               End If
''            Case Else  'Group by Well
''               If ors.fields("Seq").value <> sCurrentWellID Then
''                  bAddGroup = True
''                  szRunDesc = ors.fields("Well").value
''                  sCurrentWellID = ors.fields("Seq").value
''               End If
''         End Select
''
''         If bAddGroup Then
''            nSeriesColr = nSeriesColr + 1
''            If nSeriesColr > 14 Then
''               nSeriesColr = 0
''            End If
''
''            nSeriesShape = nSeriesShape + 1
''            If nSeriesShape = stCross Then
''               nSeriesShape = nSeriesShape + 1
''            ElseIf nSeriesShape > stCrossX Then
''               nSeriesShape = 1
''            End If
''
''            ReleaseObject oPressureSeries
''            ReleaseObject oOutlierSeries
''            ReleaseObject oHydrostaticPressureSeries
''            ReleaseObject oAnnualPressureBeforeSeries
''            ReleaseObject oAnnualPressureAfterSeries
''         End If
''
''         If ors.fields("WRAuto").value <> sCurrentRunID Then
''            sCurrentRunID = ors.fields("WRAuto").value
''         End If
''         If ors.fields("WHAuto").value <> sCurrentSuiteID Then
''            sCurrentSuiteID = ors.fields("WHAuto").value
''         End If
''         If ors.fields("HoleID").value <> sCurrentHoleID Then
''            sCurrentHoleID = ors.fields("HoleID").value
''         End If
''
''         'Pretest_Depth_TVDSS
''         If Not IsNull(ors.fields("Pretest_Depth_TVDSS").value) Then
''            sY = ors.fields("Pretest_Depth_TVDSS").value 'cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", oRS.Fields("Pretest_Depth_TVDSS").Value)
''         Else
''            sY = 0
''         End If
''         'FSIP_psia
''         If Not IsNull(ors.fields("FSIP_psia").value) Then
''            sX = ors.fields("FSIP_psia").value 'cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", oRS.Fields("FSIP_psia").Value)
''         Else
''            sX = 0
''         End If
''
'''         'AnnualPressureBefore
'''         If Not IsNull(ors.fields("AnnualPressureBefore").value) Then
'''            sX = ors.fields("AnnualPressureBefore").value 'cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", oRS.Fields("FSIP_psia").Value)
'''         Else
'''            sX = 0
'''         End If
'''
'''         'AnnualPressureAfter
'''         If Not IsNull(ors.fields("AnnualPressureAfter").value) Then
'''            sX = ors.fields("AnnualPressureAfter").value 'cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", oRS.Fields("FSIP_psia").Value)
'''         Else
'''            sX = 0
'''         End If
''
''
''
''         If sX <> 0 And sY <> 0 Then
''            'Outlier_Point
''            If Not IsNull(ors.fields("Outlier_Point").value) Then
''               If ors.fields("Outlier_Point").value <> False Then
''                  If sX <> 0 And sY <> 0 Then
''                     If oOutlierSeries Is Nothing Then
''                        'Set oOutlierSeries = .Series.Add("Outlier" & szRunDesc, "")
''                        sKey = "O" & CStr(sCurrentWellID)
''                        On Error Resume Next
''                        Set oOutlierSeries = .Series(sKey)
''                        On Error GoTo err_handler
''                        If oOutlierSeries Is Nothing Then
''                           Set oOutlierSeries = .Series.Add("Outlier " & szRunDesc, "", sKey) ',  "O" & CStr(.Series.Count + 1))
''                           'oOutlierSeries.Key = "O" & CStr(sCurrentWellID) '.Series.Count
''                           'oOutlierSeries.SeriesShapeColor = &H808080 'Grey
''                           Select Case nSeriesColr
''                              Case 0:  oOutlierSeries.SeriesShapeColor = CLng(&H0&)     'Black
''                              Case 1:  oOutlierSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
''                              Case 2:  oOutlierSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
''                              Case 3:  oOutlierSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
''                              Case 4:  oOutlierSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
''                              Case 5:  oOutlierSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
''                              Case 6:  oOutlierSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
''
''                              Case 7:  oOutlierSeries.SeriesShapeColor = CLng(&HFF&)    'Red
''                              Case 8:  oOutlierSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
''                              Case 9:  oOutlierSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
''                              Case 10: oOutlierSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
''                              Case 11: oOutlierSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
''                              Case 12: oOutlierSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
''
''                              Case 13: oOutlierSeries.SeriesShapeColor = CLng(&H808080) 'Grey
''                              Case 14: oOutlierSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
''
''                              Case Else
''                                 'oOutlierSeries.SeriesShapeColor = vbRed
''                           End Select
''                           With oOutlierSeries
''                              .SeriesShapeSize = 3 '2
''                              .SeriesShape = stCross
''                              .CanShift = True
''
''                              .TipOrderXY = False
''                              .XLabel = "Pressure"
''                              .XDecimals = 2
''                              .XUOM = szXUOM_Label
''
''                              .YLabel = "Depth"
''                              .YDecimals = 1
''                              .YUOM = szYUOM_Label
''                           End With
''                        Else
''                           'oOutlierSeries.Visible = True
''                           oOutlierSeries.Deleted = False
''                        End If
''                     End If
''                     'oOutlierSeries.SeriesPoints.Add sX, sY, oOutlierSeries.Key & "-" & CStr(oOutlierSeries.SeriesPoints.Count + 1)
''                     oOutlierSeries.SeriesPoints.Add sX, sY, "O" & ors.fields("WPDAuto").value
''                  End If
''               Else
''                  If oPressureSeries Is Nothing Then
''                     'Set oPressureSeries = .Series.Add("Pressure" & szRunDesc, "")
''                     sKey = "P" & CStr(sCurrentWellID)
''                     On Error Resume Next
''                     Set oPressureSeries = .Series(sKey)
''                     On Error GoTo err_handler
''                     If oPressureSeries Is Nothing Then
''                        Set oPressureSeries = .Series.Add(szRunDesc, "", sKey) ', "P" & CStr(.Series.Count + 1))
''                        'oPressureSeries.Key = "P" & CStr(sCurrentWellID)
''                        Select Case nSeriesColr
''                           Case 0:  oPressureSeries.SeriesShapeColor = CLng(&H0&)     'Black
''                           Case 1:  oPressureSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
''                           Case 2:  oPressureSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
''                           Case 3:  oPressureSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
''                           Case 4:  oPressureSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
''                           Case 5:  oPressureSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
''                           Case 6:  oPressureSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
''
''                           Case 7:  oPressureSeries.SeriesShapeColor = CLng(&HFF&)    'Red
''                           Case 8:  oPressureSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
''                           Case 9:  oPressureSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
''                           Case 10: oPressureSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
''                           Case 11: oPressureSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
''                           Case 12: oPressureSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
''
''                           Case 13: oPressureSeries.SeriesShapeColor = CLng(&H808080) 'Grey
''                           Case 14: oPressureSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
''                           Case Else
''                              'oPressureSeries.SeriesShapeColor = vbRed
''                        End Select
''                        With oPressureSeries
''                           .SeriesShapeSize = 3 '2 '3 'nSeries + 1 '2
''                           .SeriesShape = nSeriesShape 'stTube 'stCircle 'stTube
''                           .CanShift = True
''
''                           .TipOrderXY = False
''                           .XLabel = "Pressure"
''                           .XDecimals = 2
''                           .XUOM = szXUOM_Label
''                           .YLabel = "Depth"
''                           .YDecimals = 1
''                           .YUOM = szYUOM_Label
''                        End With
''                     Else
''                        'oPressureSeries.Visible = True
''                        oPressureSeries.Deleted = False
''                     End If
''                  End If
''                  'oPressureSeries.SeriesPoints.Add sX, sY, oPressureSeries.Key & "-" & CStr(oPressureSeries.SeriesPoints.Count + 1)
''                  oPressureSeries.SeriesPoints.Add sX, sY, "P" & ors.fields("WPDAuto").value
''               End If
''            Else
''               If oPressureSeries Is Nothing Then
''                  'Set oPressureSeries = .Series.Add("Pressure" & szRunDesc, "")
''                  sKey = "P" & CStr(sCurrentWellID)
''                  On Error Resume Next
''                  Set oPressureSeries = .Series(sKey)
''                  On Error GoTo err_handler
''                  If oPressureSeries Is Nothing Then
''                     Set oPressureSeries = .Series.Add(szRunDesc, "", sKey) ', "P" & CStr(.Series.Count + 1))
''                     'oPressureSeries.Key = "P" & CStr(sCurrentWellID)
''                     Select Case nSeriesColr
''                        Case 0:  oPressureSeries.SeriesShapeColor = CLng(&H0&)     'Black
''                        Case 1:  oPressureSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
''                        Case 2:  oPressureSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
''                        Case 3:  oPressureSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
''                        Case 4:  oPressureSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
''                        Case 5:  oPressureSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
''                        Case 6:  oPressureSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
''
''                        Case 7:  oPressureSeries.SeriesShapeColor = CLng(&HFF&)    'Red
''                        Case 8:  oPressureSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
''                        Case 9:  oPressureSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
''                        Case 10: oPressureSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
''                        Case 11: oPressureSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
''                        Case 12: oPressureSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
''
''                        Case 13: oPressureSeries.SeriesShapeColor = CLng(&H808080) 'Grey
''                        Case 14: oPressureSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
''                        Case Else
''                           'oPressureSeries.SeriesShapeColor = vbRed
''                     End Select
''
''                     With oPressureSeries
''                        .SeriesShapeSize = 3 '2 '3 'nSeries + 1 '2
''                        .SeriesShape = nSeriesShape 'stTube 'stCircle 'stTube
''                        .CanShift = True
''
''                        .TipOrderXY = False
''                        .XLabel = "Pressure"
''                        .XDecimals = 2
''                        .XUOM = szXUOM_Label
''                        .YLabel = "Depth"
''                        .YDecimals = 1
''                        .YUOM = szYUOM_Label
''
''                     End With
''                  Else
''                     'oPressureSeries.Visible = True
''                     oPressureSeries.Deleted = False
''                  End If
''               End If
''               'oPressureSeries.SeriesPoints.Add sX, sY, oPressureSeries.Key & "-" & CStr(oPressureSeries.SeriesPoints.Count + 1)
''               oPressureSeries.SeriesPoints.Add sX, sY, "P" & ors.fields("WPDAuto").value
''            End If
''         End If
''
''         'Hydrostatic_After_psia
''         'If sCurrentWellID = WellID Then  'Restrict to current Well
''         If sCurrentRunID = lCurrentLoggingRun Then    'Restrict to current Run
''            If Not IsNull(ors.fields("Hydrostatic_After_psia").value) Then
''               sX = ors.fields("Hydrostatic_After_psia").value 'cu.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", oRS.Fields("Hydrostatic_After_psia").Value)
''            Else
''               sX = 0
''            End If
''            If sX <> 0 And sY <> 0 Then
''               If oHydrostaticPressureSeries Is Nothing Then
''                  sKey = "H" & CStr(sCurrentWellID)
''                  On Error Resume Next
''                  Set oHydrostaticPressureSeries = .Series(sKey)
''                  On Error GoTo err_handler
''                  If oHydrostaticPressureSeries Is Nothing Then
''                     Set oHydrostaticPressureSeries = .Series.Add("Hydrostatic " & szRunDesc, "", sKey) ', "H" & CStr(.Series.Count + 1))
''                     'oHydrostaticPressureSeries.Key = "H" & CStr(sCurrentWellID)
''                     'oHydrostaticPressureSeries.SeriesShapeColor = vbMagenta
''                     Select Case nSeriesColr
''                        Case 0:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H0&)     'Black
''                        Case 1:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
''                        Case 2:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
''                        Case 3:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
''                        Case 4:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
''                        Case 5:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
''                        Case 6:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
''
''                        Case 7:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF&)    'Red
''                        Case 8:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
''                        Case 9:  oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
''                        Case 10: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
''                        Case 11: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
''                        Case 12: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
''
''                        Case 13: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&H808080) 'Grey
''                        Case 14: oHydrostaticPressureSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
''                        Case Else
''                           'oHydrostaticPressureSeries.SeriesShapeColor = vbRed
''                     End Select
''                     With oHydrostaticPressureSeries
''                        .SeriesShapeSize = 1
''                        .SeriesShape = stCircle 'stCross 'Diamond
''                        .CanShift = True
''
''                        .TipOrderXY = False
''                        .XLabel = "Pressure"
''                        .XDecimals = 2
''                        .XUOM = szXUOM_Label
''                        .YLabel = "Depth"
''                        .YDecimals = 1
''                        .YUOM = szYUOM_Label
''
''                     End With
''                  Else
''                     'oHydrostaticPressureSeries.Visible = True
''                     oHydrostaticPressureSeries.Deleted = False
''                  End If
''               End If
''               'oHydrostaticPressureSeries.SeriesPoints.Add sX, sY, oHydrostaticPressureSeries.Key & "-" & CStr(oHydrostaticPressureSeries.SeriesPoints.Count + 1)
''               oHydrostaticPressureSeries.SeriesPoints.Add sX, sY, "H" & ors.fields("WPDAuto").value
''            End If
''         End If
''
''
''
''
''
''         'AnnualPressureBefore
''         'If sCurrentWellID = WellID Then  'Restrict to current Well
''         If sCurrentRunID = lCurrentLoggingRun Then    'Restrict to current Run
''            If Not IsNull(ors.fields("AnnualPressureBefore").value) Then
''               sX = ors.fields("AnnualPressureBefore").value 'cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureBefore", oRS.Fields("AnnualPressureBefore").Value)
''            Else
''               sX = 0
''            End If
''            If sX <> 0 And sY <> 0 Then
''               If oAnnualPressureBeforeSeries Is Nothing Then
''                  sKey = "APB" & CStr(sCurrentWellID)
''                  On Error Resume Next
''                  Set oAnnualPressureBeforeSeries = .Series(sKey)
''                  On Error GoTo err_handler
''                  If oAnnualPressureBeforeSeries Is Nothing Then
''                     Set oAnnualPressureBeforeSeries = .Series.Add("Annual Pressure Before " & szRunDesc, "", sKey) ', "APB" & CStr(.Series.Count + 1))
''                     Select Case nSeriesColr
''                        Case 0:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H0&)     'Black
''                        Case 1:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
''                        Case 2:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
''                        Case 3:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
''                        Case 4:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
''                        Case 5:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
''                        Case 6:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
''
''                        Case 7:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF&)    'Red
''                        Case 8:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
''                        Case 9:  oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
''                        Case 10: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
''                        Case 11: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
''                        Case 12: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
''
''                        Case 13: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&H808080) 'Grey
''                        Case 14: oAnnualPressureBeforeSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
''                        Case Else
''                           'oAnnualPressureBeforeSeries.SeriesShapeColor = vbRed
''                     End Select
''                     With oAnnualPressureBeforeSeries
''                        .SeriesShapeSize = 3
''                        .SeriesShape = stTriangle 'stCircle 'stCross 'Diamond
''                        .CanShift = True
''
''                        .TipOrderXY = False
''                        .XLabel = "Pressure"
''                        .XDecimals = 2
''                        .XUOM = szXUOM_Label
''                        .YLabel = "Depth"
''                        .YDecimals = 1
''                        .YUOM = szYUOM_Label
''
''                     End With
''                  Else
''                     oAnnualPressureBeforeSeries.Deleted = False
''                  End If
''               End If
''               oAnnualPressureBeforeSeries.SeriesPoints.Add sX, sY, "APB" & ors.fields("WPDAuto").value
''            End If
''         End If
''
''
''
''         'AnnualPressureAfter
''         'If sCurrentWellID = WellID Then  'Restrict to current Well
''         If sCurrentRunID = lCurrentLoggingRun Then    'Restrict to current Run
''            If Not IsNull(ors.fields("AnnualPressureAfter").value) Then
''               sX = ors.fields("AnnualPressureAfter").value 'cu.getX("Wireline_Pressure_Data_Table", "AnnualPressureBefore", oRS.Fields("AnnualPressureBefore").Value)
''            Else
''               sX = 0
''            End If
''            If sX <> 0 And sY <> 0 Then
''               If oAnnualPressureAfterSeries Is Nothing Then
''                  sKey = "APA" & CStr(sCurrentWellID)
''                  On Error Resume Next
''                  Set oAnnualPressureAfterSeries = .Series(sKey)
''                  On Error GoTo err_handler
''                  If oAnnualPressureAfterSeries Is Nothing Then
''                     Set oAnnualPressureAfterSeries = .Series.Add("Annual Pressure After " & szRunDesc, "", sKey) ', "APB" & CStr(.Series.Count + 1))
''                     Select Case nSeriesColr
''                        Case 0:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H0&)     'Black
''                        Case 1:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H80&)    'Maroon        'vbRed
''                        Case 2:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H8000&)  'Green      'vbGreen
''                        Case 3:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H8080&)  'Olive      'vbBlue
''                        Case 4:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H800000) 'Navy       'vbMagenta
''                        Case 5:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H800080) 'Purple     'vbCyan
''                        Case 6:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H808000) 'Teal       'vbYellow
''
''                        Case 7:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF&)    'Red
''                        Case 8:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF00&)  'Lime
''                        Case 9:  oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFFFF&)  'Yellow
''                        Case 10: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF0000) 'Blue
''                        Case 11: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFF00FF) 'Fuchsia
''                        Case 12: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HFFFF00) 'Aqua
''
''                        Case 13: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&H808080) 'Grey
''                        Case 14: oAnnualPressureAfterSeries.SeriesShapeColor = CLng(&HC0C0C0) 'Silver
''                        Case Else
''                           'oAnnualPressureBeforeSeries.SeriesShapeColor = vbRed
''                     End Select
''                     With oAnnualPressureAfterSeries
''                        .SeriesShapeSize = 3
''                        .SeriesShape = stBox  'stTriangle 'stCircle 'stCross 'Diamond
''                        .CanShift = True
''
''                        .TipOrderXY = False
''                        .XLabel = "Pressure"
''                        .XDecimals = 2
''                        .XUOM = szXUOM_Label
''                        .YLabel = "Depth"
''                        .YDecimals = 1
''                        .YUOM = szYUOM_Label
''
''                     End With
''                  Else
''                     oAnnualPressureAfterSeries.Deleted = False
''                  End If
''               End If
''               oAnnualPressureAfterSeries.SeriesPoints.Add sX, sY, "APA" & ors.fields("WPDAuto").value
''            End If
''         End If
''
''
''         ors.MoveNext
''      Loop
'
'
'      With .GraphLegend
'         '.VAlign = vAlignBottom
'         '.HAlign = hAlignLeft
'         '.Visible = True
'
'         '.Font.FontName = "Arial"
'         '.Font.Size = 9
'      End With
'
''      For Each oSeries In .Series
''         If oSeries.Deleted Then
''            oSeries.Visible = False
''         End If
''      Next
'
'   End With
'   'End With
'
'
'graMainChart.Text_WellPath = Current.Well.Name
'graMainChart.Text_Suite = "Suite: " & sSuiteNo & " / Run: " & sRunNo
''Dim lCurrentLoggingSuite As String
''Dim lCurrentLoggingRun As String
'
'graMainChart.Text_ViewTitle = "View: " & m_Description
'graMainChart.Text_Author = "Author: " & m_UserCreated
'graMainChart.Text_Created = "Created: " & m_DateCreated
'graMainChart.Text_Modified = "Modified: " & m_DateModified
'
'   graMainChart.ClearTools
'   graMainChart.UnselectAll
'
'On Error Resume Next
'   graMainChart.Trends.Remove "xxGradxx"
'On Error GoTo err_handler
'
'   RecalcGradientLine FormName, m_GroupSeries, graMainChart, cu, pCurrentType
'
'   If Not m_DrawFromLoadView Then
'      Call ScalePressureGraph(bAutoScale, graMainChart)
'   End If
'
'   'graMainChart.Refresh
'
'   If Not m_DrawFromLoadView Then
'      With graMainChart
'         With .YAxis
'            '.ShowGridlines = False
'            '.ShowMinorGridlines = False
'            .AxisTickMark = tmNone
'            .MinorAxisTickMark = tmNone
'            .ShowScale = Not graGamma.Visible 'False
'         End With
'
'         .YAxisLabel.Visible = Not graGamma.Visible 'False
'      End With
'   End If
'
'exit_sub:
'   RWEB_Close
'   ReleaseObject ors
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, FormName & ".DrawPressureGraph"
'   Resume exit_sub
'Resume
'Resume Next
'End Sub


Public Sub ScalePressureGraph(bAutoScale As Boolean, graMainChart As PDSIGraph)
Dim sMinX As Double, sMaxX As Double
Dim sMinY As Double, sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim sX As Double
Dim sY As Double

   If Not bAutoScale Then
      Exit Sub
   End If
   
   sMinX = 99999
   sMinY = 99999

   For Each oSeries In graMainChart.Series
      If (oSeries.Visible) And (Not oSeries.Deleted) Then
         For Each oPoint In oSeries.SeriesPoints
            sX = oPoint.X + oSeries.ShiftPressure
            sY = oPoint.Y + oSeries.ShiftDepth
         
            If sX < sMinX And (sX <> 0) Then
               sMinX = sX
            End If
            If sX > sMaxX Then
               sMaxX = sX
            End If
            If sY < sMinY And (sY <> 0) Then
               sMinY = sY
            End If
            If sY > sMaxY Then
               sMaxY = sY
            End If
         Next
      End If
   Next
   
   If sMinX = 99999 Then
      sMinX = 0
   End If
   If sMinY = 99999 Then
      sMinY = 0
   End If
   
   sMinX = sMinX \ 100
   'sMinX = Int(sMinX / 1.005)
   sMinX = sMinX * 100
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxX = (sMaxX \ 100) + 1
   'sMaxX = Int(sMaxX * 1.005)
   sMaxX = sMaxX * 100
   
   sMinY = sMinY \ 50 '100
   sMinY = Int(sMinY / 1.005)
   sMinY = sMinY * 50 '100
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxY = (sMaxY \ 50) + 1 '100) + 1
   sMaxY = Int(sMaxY * 1.005)
   sMaxY = sMaxY * 50 '100
   
Dim iUnit As Integer
Dim sDiff As Double

   With graMainChart.XAxis
      .min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .min Then
         .Max = .min + 10
      End If
      sDiff = .Max - .min
      If (sDiff \ 10) < 8 Then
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
      ElseIf (sDiff \ 1000) < 8 Then
         iUnit = (sDiff \ 1000)
         .unit = 1000
      ElseIf (sDiff \ 2000) < 8 Then
         iUnit = (sDiff \ 2000)
         .unit = 2000
      ElseIf (sDiff \ 5000) < 8 Then
         iUnit = (sDiff \ 5000)
         .unit = 5000
      ElseIf (sDiff \ 10000) < 8 Then
         iUnit = (sDiff \ 10000)
         .unit = 10000
      ElseIf (sDiff \ 20000) < 8 Then
         iUnit = (sDiff \ 20000)
         .unit = 20000
      ElseIf (sDiff \ 50000) < 8 Then
         iUnit = (sDiff \ 50000)
         .unit = 50000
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
      End If
      
      .MinorUnit = .unit / 5
   End With
   
   
   With graMainChart.YAxis
      .min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .min Then
         .Max = .min + 10
      End If
   
      sDiff = .Max - .min
      If (sDiff \ 10) < 8 Then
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
      ElseIf (sDiff \ 1000) < 8 Then
         iUnit = (sDiff \ 1000)
         .unit = 1000
      ElseIf (sDiff \ 2000) < 8 Then
         iUnit = (sDiff \ 2000)
         .unit = 2000
      ElseIf (sDiff \ 5000) < 8 Then
         iUnit = (sDiff \ 5000)
         .unit = 5000
      ElseIf (sDiff \ 10000) < 8 Then
         iUnit = (sDiff \ 10000)
         .unit = 10000
      ElseIf (sDiff \ 20000) < 8 Then
         iUnit = (sDiff \ 20000)
         .unit = 20000
      ElseIf (sDiff \ 50000) < 8 Then
         iUnit = (sDiff \ 50000)
         .unit = 50000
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
      End If
      
      .MinorUnit = .unit / 5
   End With
End Sub

Public Sub RecalcGradientLine(FormName As String, m_GroupSeries As Integer, graMainChart As PDSIGraph, cu As UOM, Optional ByVal pCurrentType As String = SWIRELINE)
Dim oTrend As CTrend
Dim oRSTemp As ADODB.Recordset
Dim ors As ADODB.Recordset
Dim sSql As String
Dim lTheGrouping As Long
Dim XArr() As Double
Dim yArr() As Double
Dim XArrSI() As Double
Dim yArrSI() As Double
Dim oPoint As CSeriesPoint
Dim lPoints As Long
Dim nPoints As Long
Dim sSeriesID As String
Dim dblShiftX As Double
Dim dblShiftY As Double
Dim dblShiftXSI As Double
Dim dblShiftYSI As Double
Dim dblMinX As Double
Dim dblMaxX As Double
Dim dblMinY As Double
Dim dblMaxY As Double
Dim sItemID As String
Dim dblSlope As Double
Dim dblYSection As Double
Dim dblRSquared As Double
Dim dblGradient As Double

Dim dblSlopeSI As Double, dblYSectionSI As Double, dblRSquaredSI As Double, dblGradientSI As Double

Dim dblNewDepthStart As Double
Dim dblNewPressureStart As Double
Dim dblNewPressureEnd As Double
Dim dblNewDepthEnd As Double
Dim lPointCount As Long
Dim dblVar As Double
Dim bIncurredPrressureShift As Boolean
Dim bPressureChange As Boolean
Dim idxSeries As Long
Dim bGotSeries As Boolean
Dim strGotSeriesKey As String

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   lTheGrouping = m_GroupSeries
   
       For Each oTrend In graMainChart.Trends
      If ((Not oTrend.Deleted) And (oTrend.Key <> "xxGradxx")) Or (IsEmpty(oTrend.Key) = False) Then
               
               'Recalc the line
               bIncurredPrressureShift = False
               bPressureChange = False
               
               nPoints = oTrend.Points.Count
               If nPoints > 0 And (oTrend.LinearRegressionLine = True) And (oTrend.KeepWithData = True) Then
                  'ReDim xArr(nPoints - 1)
                  'ReDim yArr(nPoints - 1)
                  ReDim XArr(0)
                  ReDim yArr(0)
                  ReDim XArrSI(0)
                  ReDim yArrSI(0)
                  lPointCount = -1
                  For lPoints = 1 To nPoints
                     'ReDim xArr(lponPoints - 1)
                     'ReDim yArr(nPoints - 1)
                     
                    If Not oTrend.Points(lPoints).Deleted And IsEmpty(oTrend.Points(lPoints).Key) = False Then
                     
                     'If Left$(GradPointArr(4, lPoints), 1) = "H" Then
                     If Left$(oTrend.Points(lPoints).Key, 1) = "H" Then
                        sSql = "SELECT Pretest_Depth_TVDSS,Hydrostatic_After_psia"
                     ElseIf Left$(oTrend.Points(lPoints).Key, 3) = "APB" Then
                        sSql = "SELECT Pretest_Depth_TVDSS,AnnualPressureBefore"
                     ElseIf Left$(oTrend.Points(lPoints).Key, 3) = "APA" Then
                        sSql = "SELECT Pretest_Depth_TVDSS,AnnualPressureAfter"
                     Else
                        sSql = "SELECT Pretest_Depth_TVDSS,FSIP_psia"
                     End If
                     sSql = sSql & " FROM Wireline_Pressure_Data_Table "
                     sSql = sSql & " WHERE WPDAuto=" & SqlChar(Mid$(oTrend.Points(lPoints).Key, 2))  '& " AND Outlier_Point = 0 "
                     
                     Set ors = New ADODB.Recordset
                     RWEB_Open
                     ors.open sSql, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
                     
                     If ors.State = adStateOpen Then
                        If Not ors.EOF Then
                           If Not IsNull(ors.Fields(1).value) And Not IsNull(ors.Fields(0).value) Then
                              lPointCount = lPointCount + 1
                              ReDim Preserve XArr(lPointCount)
                              ReDim Preserve yArr(lPointCount)
                              ReDim Preserve XArrSI(lPointCount)
                              ReDim Preserve yArrSI(lPointCount)
                              XArrSI(lPointCount) = ors.Fields(1).value
                              XArr(lPointCount) = cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", XArrSI(lPointCount))
                              yArrSI(lPointCount) = ors.Fields(0).value
                              yArr(lPointCount) = cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", yArrSI(lPointCount))
                              
                              'Resolve X/Y shift from Series
                              dblShiftX = 0: dblShiftY = 0
                              dblShiftXSI = 0: dblShiftYSI = 0
                              
                              sItemID = Mid$(oTrend.Points(lPoints).Key, 2)
                              sSql = ""
                              Select Case lTheGrouping
                                 Case 0:  'Well
                                    If pCurrentType = SWIRELINE Then
                                       sSql = "SELECT WellID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table,Wireline_Header_Table,tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                       sSql = sSql & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                       sSql = sSql & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                                    ElseIf pCurrentType = SLWD Then
                                       sSql = "SELECT WellID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,LWD_HEADER,tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=LWD_HEADER.LWDHeader_ID"
                                       sSql = sSql & " AND LWD_HEADER.Hole_ID=tblSidetrack.HoleID"
                                    ElseIf pCurrentType = SALL Then
                                       sSql = "(SELECT WellID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table,Wireline_Header_Table,tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                       sSql = sSql & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                       sSql = sSql & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                                       sSql = sSql & ") UNION ("
                                       sSql = sSql & " SELECT WellID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,LWD_HEADER,tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=LWD_HEADER.LWDHeader_ID"
                                       sSql = sSql & " AND LWD_HEADER.Hole_ID=tblSidetrack.HoleID)"
                                    End If
                                    
                                 Case 1:  'Hole
                                    If pCurrentType = SWIRELINE Then
                                       sSql = "SELECT HoleID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table,Wireline_Header_Table" ',tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                       sSql = sSql & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                       'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                                    ElseIf pCurrentType = SLWD Then
                                       sSql = "SELECT Hole_ID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,LWD_HEADER" ',tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=LWD_HEADER.LWDHeader_ID"
                                    ElseIf pCurrentType = SALL Then
                                       sSql = "(SELECT HoleID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table,Wireline_Header_Table" ',tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                       sSql = sSql & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                       sSql = sSql & ") UNION ("
                                       sSql = sSql & " SELECT Hole_ID,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,LWD_HEADER" ',tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=LWD_HEADER.LWDHeader_ID)"
                                    End If
                                 Case 2:  'Suite
                                    If pCurrentType = SWIRELINE Then
                                       sSql = "SELECT WHAuto,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table" ',Wireline_Header_Table,tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                       'sSQL = sSQL & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                       'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                                    ElseIf pCurrentType = SLWD Then
                                       sSql = "SELECT NULL AS WHAuto,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID)
                                    ElseIf pCurrentType = SALL Then
                                       sSql = "(SELECT WHAuto,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table" ',Wireline_Header_Table,tblSideTrack"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                       sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                       sSql = sSql & ") UNION ("
                                       sSql = sSql & " SELECT NULL AS WHAuto,WPDAuto"
                                       sSql = sSql & " FROM Wireline_Pressure_Data_Table"
                                       sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) & ")"
                                    End If
                                 Case 3:  'Run
                                    sSql = "SELECT WRAuto,WPDAuto"
                                    sSql = sSql & " FROM Wireline_Pressure_Data_Table" ',Wireline_Run_Table,Wireline_Header_Table,tblSideTrack"
                                    sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                    'sSQL = sSQL & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                    'sSQL = sSQL & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                    'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                              End Select
                              
                              Set oRSTemp = New ADODB.Recordset
                              oRSTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
                              Set oRSTemp.ActiveConnection = Nothing
                              sSeriesID = ""
                              If oRSTemp.State <> adStateClosed Then
                                 If Not oRSTemp.EOF Then
                                    sSeriesID = Left$(oTrend.Points(lPoints).Key, 1) & oRSTemp.Fields(0).value
                                 End If
                              End If
                              
                              If sSeriesID <> "" Then
                                 On Error GoTo SeriesNotThere
                                 'Possibly doesn't exist
                                 If Not bGotSeries Or (strGotSeriesKey <> sSeriesID) Then
                                    bGotSeries = False
                                    For idxSeries = 1 To graMainChart.Series.Count
                                       If sSeriesID = graMainChart.Series(idxSeries).Key Then
                                          bGotSeries = True
                                          strGotSeriesKey = sSeriesID
                                          Exit For
                                       End If
                                    Next
                                 End If
                                 
                                 If bGotSeries Then
                                    dblShiftX = graMainChart.Series(sSeriesID).ShiftPressure
                                    If (IsWirelinePressure) Then
                                      dblShiftXSI = cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", dblShiftX) 'Needs to be in SI
                                    Else
                                        dblShiftXSI = dblShiftX 'Needs to be in SI
                                    End If
                                    If dblShiftX <> 0 Then
                                       bIncurredPrressureShift = True
                                    End If
                                    dblShiftY = graMainChart.Series(sSeriesID).ShiftDepth
                                    dblShiftYSI = cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", dblShiftY) ''Needs to be in SI
                                 End If
SeriesNotThere:
                                 On Error GoTo err_handler
                              End If
                                    
                              'Apply X/Y Shift
                              XArr(lPointCount) = XArr(lPointCount) + dblShiftX
                              yArr(lPointCount) = yArr(lPointCount) + dblShiftY
                              XArrSI(lPointCount) = XArrSI(lPointCount) + dblShiftXSI
                              yArrSI(lPointCount) = yArrSI(lPointCount) + dblShiftYSI
                                    
                              dblVar = XArr(lPointCount)
                              
                              If lPointCount = 0 Then
                                 dblMinX = XArr(0)
                                 dblMaxX = dblMinX
                                 dblMinY = yArr(0)
                                 dblMaxY = dblMinY
                              Else
                                 If dblMinX > dblVar Then
                                    dblMinX = dblVar
                                    dblMinY = yArr(lPointCount)
                                 End If
                                 If dblMaxX < dblVar Then
                                    dblMaxX = dblVar
                                    dblMaxY = yArr(lPointCount)
                                 End If
                              
                                 If dblVar = dblMaxX Then
                                    If dblMinY > yArr(lPointCount) Then
                                       dblMinY = yArr(lPointCount)
                                    End If
                                    If dblMaxY < yArr(lPointCount) Then
                                       dblMaxY = yArr(lPointCount)
                                    End If
                                 End If
                              End If
                                    
                              If Format(oTrend.Points(lPoints).X, "0.0000") <> Format(XArr(lPointCount), "0.0000") Then
                                 oTrend.Points(lPoints).X = XArr(lPointCount)
                                 bPressureChange = True
                              End If
                              oTrend.Points(lPoints).Y = yArr(lPointCount)
                           
                           End If   'If Not IsNull(ors.Fields(1).Value) And Not IsNull(ors.Fields(0).Value) Then
                           
                        End If
                        
                     End If
                  
                  
                   End If
                  Next
                  
                  If (lPointCount + 1) < 2 Then
                     'Delete line
                     oTrend.Deleted = True
                     oTrend.Visible = False
                  Else
                     LinRegsngArr_RSQR XArr, yArr, dblSlope, dblYSection, dblRSquared
                     LinRegsngArr_RSQR XArrSI, yArrSI, dblSlopeSI, dblYSectionSI, dblRSquaredSI
                  
                     dblGradientSI = 0
                     If dblSlopeSI <> 0 Then
                        dblGradientSI = 1 / dblSlopeSI
                     End If
                     
                     dblGradient = 0
                     If dblSlope <> 0 Then
                        dblGradient = 1 / dblSlope
                     End If
      
                     dblNewPressureStart = dblMinX
                     If dblSlope <> 0 Then
                        dblNewDepthStart = dblMinX * dblSlope + dblYSection  'sGradient
                     Else
                        dblNewDepthStart = dblMinY + dblYSection  'sGradient
                     End If
                           
                     If dblNewDepthStart > dblMinY Then
                        dblNewDepthStart = dblMinY
                        dblNewPressureStart = dblMinY - dblYSection
                        If dblSlope <> 0 Then
                           dblNewPressureStart = dblNewPressureStart / dblSlope
                        End If
                     End If
                           
                     dblNewPressureEnd = dblMaxX
                     If dblSlope <> 0 Then
                        dblNewDepthEnd = dblMaxX * dblSlope + dblYSection  'sGradient
                     Else
                        dblNewDepthEnd = dblMaxY + dblYSection  'sGradient
                     End If
                  
                     dblGradientSI = cu.getX("Wireline_Pressure_Gradient_Table", "Gradient", dblGradientSI)
                     'oTrend.Gradient = dblGradientSI
                     'oTrend.Caption = Format$(dblGradientSI, "0.000") & " " & graMainChart.TrendLabelUnits
                        
                     If (Format(dblSlope, "0.00000") <> Format(oTrend.Slope, "0.00000")) Or (Format(dblYSection, "0.00000") <> Format(oTrend.YSection, "0.00000")) Then
                           
                        If Format(dblSlope, "0.00000") <> Format(oTrend.Slope, "0.00000") Then
                           oTrend.PointA.X = dblNewPressureStart
                           oTrend.PointB.X = dblNewPressureEnd
                           oTrend.PointA.Y = dblNewDepthStart
                           oTrend.PointB.Y = dblNewDepthEnd
                        Else
                           If Format(dblYSection, "0.00000") <> Format(oTrend.YSection, "0.00000") Then
                              'Just apply depth shift
                              oTrend.PointA.Y = oTrend.PointA.Y + (dblYSection - oTrend.YSection)
                              oTrend.PointB.Y = oTrend.PointB.Y + (dblYSection - oTrend.YSection)
                           End If
                           
                           If bPressureChange Then
                              oTrend.PointA.X = dblNewPressureStart
                              oTrend.PointB.X = dblNewPressureEnd
                              oTrend.PointA.Y = dblNewDepthStart
                              oTrend.PointB.Y = dblNewDepthEnd
                           End If
                        End If
                        
                        'dblGradientSI = cu.getX("Wireline_Pressure_Gradient_Table", "Gradient", dblGradientSI)
                        'oTrend.Gradient = cu.getX("Wireline_Pressure_Gradient_Table", "Gradient", dblGradientSI)
                        oTrend.Gradient = dblGradientSI
                        'oTrend.Caption = Format$(dblGradient, "0.000") & " " & graMainChart.TrendLabelUnits
                        oTrend.Caption = Format$(dblGradientSI, "0.000") & " " & graMainChart.TrendLabelUnits
                        oTrend.Rsquared = dblRSquared
                        oTrend.YSection = dblYSection
                        oTrend.Slope = dblSlope
                     
                     End If
                  End If   'If (lPointCount + 1) < 2 Then
               End If   'If nPoints > 0 And oTrend.LinearRegressionLine Then
      End If   'Not Deleted
   Next  'oTrend

On Error Resume Next
   graMainChart.Refresh
   
exit_sub:
   ReleaseObject ors
   ReleaseObject oRSTemp
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Screen.MousePointer = vbDefault
   LogError Err.Number, Err.Description, FormName & ".RecalcGradientLine()"
   Resume exit_sub
Resume
End Sub

Public Sub LoadView(lCurrentLoggingRun As String, graMainChart As PDSIGraph, m_CurViewID As String, m_GroupSeries As Integer, _
  m_GotProperties As Boolean, m_Description As String, m_Definitive As Boolean, m_DateCreated As String, m_UserCreated As String, _
  graGamma As PDSIGraph, m_DateModified As String, mvarAllowDragLines As Boolean, cu As UOM, Form As Form, sStatusFilter As String, _
  m_UserIDCreated As String, sSelectID As String, m_DrawFromLoadView As Boolean, bAutoScale As Boolean, sSuiteNo As String, _
  sRunNo As String, sSelectIDArr() As String, Loading As Boolean, Optional ByVal pCurrentType As String = SWIRELINE)
  
'Dim ors As ADODB.Recordset
'Dim sSQL As String
'Dim oTrend As CTrend
'Dim oTextObj As CTextObj
'Dim oSeries As CSeries
'Dim oLineObj As CLineObj
'Dim oPtA As CSeriesPoint
'Dim oPtB As CSeriesPoint
Dim sTempViewID As String

Dim ofrmSelect As frmWLPressureViewSelect
'Dim sPVPAuto As String
'Dim sXAxisID As String
'Dim sYAxisID As String
'Dim sSeriesLabel As String
'Dim sTrendLabel As String
'Dim sKey As String
'Dim lVar As Long
'Dim oPoint As CSeriesPoint
'Dim sLegendFontID As String
'Dim sChartLabelFontID As String
'Dim sLabelTitleFontID As String
'Dim sLabelSubTitleFontID As String
'Dim sLabelTextFontID As String
'Dim szUOM As String

   On Error GoTo err_handler
   
'   szUOM = "Wireline_Pressure_Gradient_Table"
   
   Set ofrmSelect = New frmWLPressureViewSelect
   ofrmSelect.RunID = lCurrentLoggingRun
   ofrmSelect.IsWirelinePressure = IsWirelinePressure
   If (CustomCaption <> "") Then
     ofrmSelect.Title = CustomCaption
   End If
   
   ofrmSelect.Show vbModal, Form
   If Not ofrmSelect.ReturnOK Then
     Loading = False
      GoTo exit_sub
   Else
     Loading = True
     sTempViewID = ofrmSelect.ViewID
   End If
   ReleaseObject ofrmSelect
   
   graMainChart.UnselectAll
   NewView m_CurViewID, m_GroupSeries, graMainChart, m_GotProperties, m_Description, m_Definitive, m_DateCreated, m_UserCreated, graGamma
   
   InitPressureGraph m_Description, m_UserCreated, m_DateCreated, m_DateModified, graMainChart, mvarAllowDragLines, cu, graGamma

   graMainChart.Refresh
   
   m_CurViewID = sTempViewID
   
   LoadTheView lCurrentLoggingRun, m_CurViewID, Form.Name, sStatusFilter, m_GotProperties, m_Description, m_Definitive, m_DateCreated, _
     m_UserCreated, m_UserIDCreated, m_DateModified, m_GroupSeries, sSelectID, graMainChart, cu, m_DrawFromLoadView, graGamma, bAutoScale, _
     sSuiteNo, sRunNo, sSelectIDArr, pCurrentType
   
   bAutoScale = False
   
'
'
'   sStatusFilter = ""
'
'   ReleaseObject ors
'   sSQL = "SELECT PVAuto,UserID,Descr,Definitive,Created,SU.sec_UserName,Modified,V.UserID,SeriesGroup,StatusFilter "
'   sSQL = sSQL & " FROM WLPView V INNER JOIN tblSecurity_User SU ON V.UserID=SU.Sec_User"
'   sSQL = sSQL & " WHERE V.PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   If ors.State <> adStateClosed Then
'      If Not ors.EOF Then
'         m_GotProperties = True
'         If Not IsNull(ors.Fields("Descr").Value) Then
'            m_Description = ors.Fields("Descr").Value
'         Else
'            m_Description = ""
'         End If
'
'         If Not IsNull(ors.Fields("Definitive").Value) Then
'            m_Definitive = (ors.Fields("Definitive").Value <> 0)
'         Else
'            m_Definitive = False
'         End If
'
'         If Not IsNull(ors.Fields("Created").Value) Then
'            m_DateCreated = Format$(ors.Fields("Created").Value, "dd-Mmm-yyyy HH:nn")
'         Else
'            m_DateCreated = ""
'         End If
'
'         If Not IsNull(ors.Fields("sec_UserName").Value) Then
'            m_UserCreated = ors.Fields("sec_UserName").Value
'         Else
'            m_UserCreated = ""
'         End If
'
'         If Not IsNull(ors.Fields("UserID").Value) Then
'            m_UserIDCreated = ors.Fields("UserID").Value
'         Else
'            m_UserIDCreated = ""
'         End If
'
'         If Not IsNull(ors.Fields("Modified").Value) Then
'            m_DateModified = Format$(ors.Fields("Modified").Value, "dd-Mmm-yyyy HH:nn")
'         Else
'            m_DateModified = ""
'         End If
'         If Not IsNull(ors.Fields("SeriesGroup").Value) Then
'            m_GroupSeries = ors.Fields("SeriesGroup").Value
'         Else
'            m_GroupSeries = 0    'Default Well
'         End If
'
'         If Not IsNull(ors.Fields("StatusFilter").Value) Then
'            sStatusFilter = ors.Fields("StatusFilter").Value
'         Else
'            sStatusFilter = ""
'         End If
'      End If
'   End If
'   RWEB_Close
'
'   'Load DataRun ID's
'   ReleaseObject ors
'   ReDim sSelectIDArr(0)
'   lVar = 0
'
'   sSQL = "SELECT PVDRAuto,PVAuto,DataID "
'   sSQL = sSQL & " FROM WLPView_DataRun"
'   sSQL = sSQL & " WHERE PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close
'   Do While Not ors.EOF
'      ReDim Preserve sSelectIDArr(lVar)
'      sSelectIDArr(lVar) = ors.Fields("DataID").Value
'
'      lVar = lVar + 1
'      ors.MoveNext
'   Loop
'
'   'Load Graph Details
'   ReleaseObject ors
'
'   sSQL = "SELECT * FROM WLPView_Plot "
'   sSQL = sSQL & " WHERE PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close
'   If Not ors.EOF Then
'      sPVPAuto = ors.Fields("PVPAuto").Value
'      If Not IsNull(ors.Fields("XAxisID").Value) Then
'         sXAxisID = ors.Fields("XAxisID").Value
'      End If
'      If Not IsNull(ors.Fields("YAxisID").Value) Then
'         sYAxisID = ors.Fields("YAxisID").Value
'      End If
'
'
'      With graMainChart.ChartLabel
'         'If Not IsNull(ors.Fields("ChartLabel").Value) Then graMainChart.ChartLabel.Caption = ors.Fields("ChartLabel").Value
'         .Caption = IIf(IsNull(ors.Fields("ChartLabel").Value), "", ors.Fields("ChartLabel").Value)
'         'If Not IsNull(ors.Fields("ShowChartLabel").Value) Then graMainChart.ChartLabel.Visible = (ors.Fields("ShowChartLabel").Value <> 0)
'         .Visible = IIf(IsNull(ors.Fields("ShowChartLabel").Value), False, (ors.Fields("ShowChartLabel").Value <> 0))
'         'If Not IsNull(ors.Fields("ChartLabelFontID").Value) Then sChartLabelFontID = ors.Fields("ChartLabelFontID").Value
'         sChartLabelFontID = IIf(IsNull(ors.Fields("ChartLabelFontID").Value), "", ors.Fields("ChartLabelFontID").Value)
'      End With
'      'If Not IsNull(ors.Fields("ChartBackground").Value) Then graMainChart.ChartBackColor = ors.Fields("ChartBackground").Value
'      graMainChart.ChartBackColor = IIf(IsNull(ors.Fields("ChartBackground").Value), vbWhite, ors.Fields("ChartBackground").Value)
'
'      With graMainChart.GraphLegend
'         'If Not IsNull(ors.Fields("ShowLegend").Value) Then graMainChart.GraphLegend.Visible = (ors.Fields("ShowLegend").Value <> 0)
'         'If Not IsNull(ors.Fields("LegendFontID").Value) Then sLegendFontID = ors.Fields("LegendFontID").Value
'         'If Not IsNull(ors.Fields("LegendBackground").Value) Then graMainChart.GraphLegend.BackColor = ors.Fields("LegendBackground").Value
'         'If Not IsNull(ors.Fields("LegendBorderColor").Value) Then graMainChart.GraphLegend.BorderColor = ors.Fields("LegendBorderColor").Value
'   '      If Not IsNull(oRS.Fields("LegendHAlign").Value) Then graMainChart.GraphLegend.HAlign = oRS.Fields("LegendHAlign").Value
'   '      If Not IsNull(oRS.Fields("LegendVAlign").Value) Then graMainChart.GraphLegend.VAlign = oRS.Fields("LegendVAlign").Value
'
'         .Visible = IIf(IsNull(ors.Fields("ShowLegend").Value), True, (ors.Fields("ShowLegend").Value <> 0))
'         sLegendFontID = IIf(IsNull(ors.Fields("LegendFontID").Value), "", ors.Fields("LegendFontID").Value)
'         'If Not IsNull(ors.Fields("LegendBackground").Value) Then graMainChart.GraphLegend.BackColor = ors.Fields("LegendBackground").Value
'         .BackColor = IIf(IsNull(ors.Fields("LegendBackground").Value), vbWhite, ors.Fields("LegendBackground").Value)
'         'If Not IsNull(ors.Fields("LegendBorderColor").Value) Then graMainChart.GraphLegend.BorderColor = ors.Fields("LegendBorderColor").Value
'         .BorderColor = IIf(IsNull(ors.Fields("LegendBorderColor").Value), vbBlack, ors.Fields("LegendBorderColor").Value)
'
'         .HAlign = IIf(IsNull(ors.Fields("LegendHAlign").Value), hAlignLeft, ors.Fields("LegendHAlign").Value)
'         .VAlign = IIf(IsNull(ors.Fields("LegendVAlign").Value), vAlignBottom, ors.Fields("LegendVAlign").Value)
'         .OffsetX = IIf(IsNull(ors.Fields("LegendOffsetX").Value), 0, ors.Fields("LegendOffsetX").Value)
'         .OffsetY = IIf(IsNull(ors.Fields("LegendOffsetY").Value), 0, ors.Fields("LegendOffsetY").Value)
'      End With
'
'      'If Not IsNull(ors.Fields("ShowInterceptPoints").Value) Then graMainChart.ShowInterceptPoint = (ors.Fields("ShowInterceptPoints").Value <> 0)
'      graMainChart.ShowInterceptPoint = IIf(IsNull(ors.Fields("ShowInterceptPoints").Value), True, (ors.Fields("ShowInterceptPoints").Value <> 0))
'      'If Not IsNull(ors.Fields("ShowInterceptDepth").Value) Then graMainChart.ShowInterceptDepth = (ors.Fields("ShowInterceptDepth").Value <> 0)
'      graMainChart.ShowInterceptDepth = IIf(IsNull(ors.Fields("ShowInterceptDepth").Value), True, (ors.Fields("ShowInterceptDepth").Value <> 0))
'
'      With graMainChart.GraphText
'         'If Not IsNull(ors.Fields("ShowLabel").Value) Then graMainChart.GraphText.Visible = (ors.Fields("ShowLabel").Value <> 0)
'         .Visible = IIf(IsNull(ors.Fields("ShowLabel").Value), True, (ors.Fields("ShowLabel").Value <> 0))
'         'If Not IsNull(ors.Fields("LabelBackground").Value) Then graMainChart.GraphText.BackColor = ors.Fields("LabelBackground").Value
'         .BackColor = IIf(IsNull(ors.Fields("LabelBackground").Value), vbWhite, ors.Fields("LabelBackground").Value)
'
'         'If Not IsNull(ors.Fields("LabelBorder").Value) Then graMainChart.GraphText.BorderColor = ors.Fields("LabelBorder").Value
'         .BorderColor = IIf(IsNull(ors.Fields("LabelBorder").Value), vbBlack, ors.Fields("LabelBorder").Value)
'   '      If Not IsNull(oRS.Fields("LegendHAlign").Value) Then graMainChart.GraphLegend.HAlign = oRS.Fields("LegendHAlign").Value
'   '      If Not IsNull(oRS.Fields("LegendVAlign").Value) Then graMainChart.GraphLegend.VAlign = oRS.Fields("LegendVAlign").Value
'         'If Not IsNull(ors.Fields("LabelTitle").Value) Then graMainChart.GraphText.Title = ors.Fields("LabelTitle").Value
'         .Title = IIf(IsNull(ors.Fields("LabelTitle").Value), "", ors.Fields("LabelTitle").Value)
'         'If Not IsNull(ors.Fields("LabelTitleMask").Value) Then graMainChart.GraphText.TitleMask = ors.Fields("LabelTitleMask").Value
'         .TitleMask = IIf(IsNull(ors.Fields("LabelTitleMask").Value), tmWellName, ors.Fields("LabelTitleMask").Value)
'         'If Not IsNull(ors.Fields("LabelTitleFontID").Value) Then sLabelTitleFontID = ors.Fields("LabelTitleFontID").Value
'         sLabelTitleFontID = IIf(IsNull(ors.Fields("LabelTitleFontID").Value), "", ors.Fields("LabelTitleFontID").Value)
'         'If Not IsNull(ors.Fields("LabelSubTitle").Value) Then graMainChart.GraphText.SubTitle = ors.Fields("LabelSubTitle").Value
'         .SubTitle = IIf(IsNull(ors.Fields("LabelSubTitle").Value), "", ors.Fields("LabelSubTitle").Value)
'         'If Not IsNull(ors.Fields("LabelSubTitleMask").Value) Then graMainChart.GraphText.SubTitleMask = ors.Fields("LabelSubTitleMask").Value
'         .SubTitleMask = IIf(IsNull(ors.Fields("LabelSubTitleMask").Value), tmSuite, ors.Fields("LabelSubTitleMask").Value)
'         'If Not IsNull(ors.Fields("LabelSubTitleFontID").Value) Then sLabelSubTitleFontID = ors.Fields("LabelSubTitleFontID").Value
'         sLabelSubTitleFontID = IIf(IsNull(ors.Fields("LabelSubTitleFontID").Value), "", ors.Fields("LabelSubTitleFontID").Value)
'         'If Not IsNull(ors.Fields("LabelText").Value) Then graMainChart.GraphText.Text = ors.Fields("LabelText").Value
'         .Text = IIf(IsNull(ors.Fields("LabelText").Value), "", ors.Fields("LabelText").Value)
'         'If Not IsNull(ors.Fields("LabelTextMask").Value) Then graMainChart.GraphText.TextMask = ors.Fields("LabelTextMask").Value
'         .TextMask = IIf(IsNull(ors.Fields("LabelTextMask").Value), tmView, ors.Fields("LabelTextMask").Value)
'         'If Not IsNull(ors.Fields("LabelTextFontID").Value) Then sLabelTextFontID = ors.Fields("LabelTextFontID").Value
'         sLabelTextFontID = IIf(IsNull(ors.Fields("LabelTextFontID").Value), "", ors.Fields("LabelTextFontID").Value)
'
'         .HAlign = IIf(IsNull(ors.Fields("LabelHAlign").Value), hAlignRight, ors.Fields("LabelHAlign").Value)
'         .VAlign = IIf(IsNull(ors.Fields("LabelVAlign").Value), vAlignTop, ors.Fields("LabelVAlign").Value)
'         .OffsetX = IIf(IsNull(ors.Fields("LabelOffsetX").Value), 0, ors.Fields("LabelOffsetX").Value)
'         .OffsetY = IIf(IsNull(ors.Fields("LabelOffsetY").Value), 0, ors.Fields("LabelOffsetY").Value)
'      End With
'   End If
'
'   'Fonts
'   '------
'
'   'Chart Label
'   '.ChartLabel.Visible = False
'   graMainChart.ChartLabel.Font.FontName = "Arial"
'   graMainChart.ChartLabel.Font.Size = 10
'   graMainChart.ChartLabel.Font.Bold = True
'   graMainChart.ChartLabel.Font.Italic = False
'   graMainChart.ChartLabel.Font.Underline = False
'   graMainChart.ChartLabel.Font.Strikethru = False
'   graMainChart.ChartLabel.Font.Color = vbBlack
'
'   ReleaseObject ors
'   If sChartLabelFontID <> "" Then
'      sSQL = "SELECT * FROM WLPView_Fonts "
'      sSQL = sSQL & " WHERE PVFAuto=" & SqlChar(sChartLabelFontID)
'      Set ors = New ADODB.Recordset
'      RWEB_Open
'      ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set ors.ActiveConnection = Nothing
'      RWEB_Close
'      If Not ors.EOF Then
'         With graMainChart.ChartLabel.Font
'            If Not IsNull(ors.Fields("FontName").Value) Then
'               .FontName = ors.Fields("FontName").Value
'            End If
'            If Not IsNull(ors.Fields("FontSize").Value) Then
'               .Size = ors.Fields("FontSize").Value
'            End If
'            If Not IsNull(ors.Fields("FontColor").Value) Then
'               .Color = ors.Fields("FontColor").Value
'            End If
'            If Not IsNull(ors.Fields("IsBold").Value) Then .Bold = (ors.Fields("IsBold").Value <> 0)
'            If Not IsNull(ors.Fields("IsItalic").Value) Then .Italic = (ors.Fields("IsItalic").Value <> 0)
'            If Not IsNull(ors.Fields("IsUnderline").Value) Then .Underline = (ors.Fields("IsUnderline").Value <> 0)
'            If Not IsNull(ors.Fields("IsStrikethru").Value) Then .Strikethru = (ors.Fields("IsStrikethru").Value <> 0)
'
'         End With
'      End If
'   End If
'
'   'Legend
'   '.ChartLabel.Visible = False
'   With graMainChart.GraphLegend.Font
'      .FontName = "Arial"
'      .Size = 8
'      .Bold = False
'      .Italic = False
'      .Underline = False
'      .Strikethru = False
'      .Color = vbBlack
'
'      ReleaseObject ors
'      If sLegendFontID <> "" Then
'         sSQL = "SELECT * FROM WLPView_Fonts "
'         sSQL = sSQL & " WHERE PVFAuto=" & SqlChar(sLegendFontID)
'         Set ors = New ADODB.Recordset
'         RWEB_Open
'         ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'         Set ors.ActiveConnection = Nothing
'         RWEB_Close
'         If Not ors.EOF Then
'            If Not IsNull(ors.Fields("FontName").Value) Then
'               .FontName = ors.Fields("FontName").Value
'            End If
'            If Not IsNull(ors.Fields("FontSize").Value) Then
'               .Size = ors.Fields("FontSize").Value
'            End If
'            If Not IsNull(ors.Fields("FontColor").Value) Then
'               .Color = ors.Fields("FontColor").Value
'            End If
'            If Not IsNull(ors.Fields("IsBold").Value) Then .Bold = (ors.Fields("IsBold").Value <> 0)
'            If Not IsNull(ors.Fields("IsItalic").Value) Then .Italic = (ors.Fields("IsItalic").Value <> 0)
'            If Not IsNull(ors.Fields("IsUnderline").Value) Then .Underline = (ors.Fields("IsUnderline").Value <> 0)
'            If Not IsNull(ors.Fields("IsStrikethru").Value) Then .Strikethru = (ors.Fields("IsStrikethru").Value <> 0)
'         End If
'      End If
'   End With
'
'   'Label Title
'   With graMainChart.GraphText.TitleFont
'      .FontName = "Arial"
'      .Size = 8
'      .Bold = False
'      .Italic = False
'      .Underline = False
'      .Strikethru = False
'      .Color = vbBlack
'
'      ReleaseObject ors
'      If sLabelTitleFontID <> "" Then
'         sSQL = "SELECT * FROM WLPView_Fonts "
'         sSQL = sSQL & " WHERE PVFAuto=" & SqlChar(sLabelTitleFontID)
'         Set ors = New ADODB.Recordset
'         RWEB_Open
'         ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'         Set ors.ActiveConnection = Nothing
'         RWEB_Close
'         If Not ors.EOF Then
'            If Not IsNull(ors.Fields("FontName").Value) Then
'               .FontName = ors.Fields("FontName").Value
'            End If
'            If Not IsNull(ors.Fields("FontSize").Value) Then
'               .Size = ors.Fields("FontSize").Value
'            End If
'            If Not IsNull(ors.Fields("FontColor").Value) Then
'               .Color = ors.Fields("FontColor").Value
'            End If
'
'            If Not IsNull(ors.Fields("IsBold").Value) Then .Bold = (ors.Fields("IsBold").Value <> 0)
'            If Not IsNull(ors.Fields("IsItalic").Value) Then .Italic = (ors.Fields("IsItalic").Value <> 0)
'            If Not IsNull(ors.Fields("IsUnderline").Value) Then .Underline = (ors.Fields("IsUnderline").Value <> 0)
'            If Not IsNull(ors.Fields("IsStrikethru").Value) Then .Strikethru = (ors.Fields("IsStrikethru").Value <> 0)
'         End If
'      End If
'   End With
'
'   'Label SubTitle
'   With graMainChart.GraphText.SubTitleFont
'      .FontName = "Arial"
'      .Size = 8
'      .Bold = False
'      .Italic = False
'      .Underline = False
'      .Strikethru = False
'      .Color = vbBlack
'
'      ReleaseObject ors
'      If sLabelSubTitleFontID <> "" Then
'         sSQL = "SELECT * FROM WLPView_Fonts "
'         sSQL = sSQL & " WHERE PVFAuto=" & SqlChar(sLabelSubTitleFontID)
'         Set ors = New ADODB.Recordset
'         RWEB_Open
'         ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'         Set ors.ActiveConnection = Nothing
'         RWEB_Close
'         If Not ors.EOF Then
'            If Not IsNull(ors.Fields("FontName").Value) Then
'               .FontName = ors.Fields("FontName").Value
'            End If
'            If Not IsNull(ors.Fields("FontSize").Value) Then
'               .Size = ors.Fields("FontSize").Value
'            End If
'            If Not IsNull(ors.Fields("FontColor").Value) Then
'               .Color = ors.Fields("FontColor").Value
'            End If
'            If Not IsNull(ors.Fields("IsBold").Value) Then .Bold = (ors.Fields("IsBold").Value <> 0)
'            If Not IsNull(ors.Fields("IsItalic").Value) Then .Italic = (ors.Fields("IsItalic").Value <> 0)
'            If Not IsNull(ors.Fields("IsUnderline").Value) Then .Underline = (ors.Fields("IsUnderline").Value <> 0)
'            If Not IsNull(ors.Fields("IsStrikethru").Value) Then .Strikethru = (ors.Fields("IsStrikethru").Value <> 0)
'         End If
'      End If
'   End With
'
'   'Label Text
'   With graMainChart.GraphText.TextFont
'      .FontName = "Arial"
'      .Size = 8
'      .Bold = False
'      .Italic = False
'      .Underline = False
'      .Strikethru = False
'      .Color = vbBlack
'
'      ReleaseObject ors
'      If sLabelTextFontID <> "" Then
'         sSQL = "SELECT * FROM WLPView_Fonts "
'         sSQL = sSQL & " WHERE PVFAuto=" & SqlChar(sLabelTextFontID)
'         Set ors = New ADODB.Recordset
'         RWEB_Open
'         ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'         Set ors.ActiveConnection = Nothing
'         RWEB_Close
'         If Not ors.EOF Then
'            If Not IsNull(ors.Fields("FontName").Value) Then
'               .FontName = ors.Fields("FontName").Value
'            End If
'            If Not IsNull(ors.Fields("FontSize").Value) Then
'               .Size = ors.Fields("FontSize").Value
'            End If
'            If Not IsNull(ors.Fields("FontColor").Value) Then
'               .Color = ors.Fields("FontColor").Value
'            End If
'            If Not IsNull(ors.Fields("IsBold").Value) Then .Bold = (ors.Fields("IsBold").Value <> 0)
'            If Not IsNull(ors.Fields("IsItalic").Value) Then .Italic = (ors.Fields("IsItalic").Value <> 0)
'            If Not IsNull(ors.Fields("IsUnderline").Value) Then .Underline = (ors.Fields("IsUnderline").Value <> 0)
'            If Not IsNull(ors.Fields("IsStrikethru").Value) Then .Strikethru = (ors.Fields("IsStrikethru").Value <> 0)
'         End If
'      End If
'   End With
'
'
'   'Load XAxis
'   ReleaseObject ors
'   If sXAxisID <> "" Then
'      sSQL = "SELECT * FROM WLPView_PlotAxis "
'      sSQL = sSQL & " WHERE PVAxAuto=" & SqlChar(sXAxisID)
'      Set ors = New ADODB.Recordset
'      RWEB_Open
'      ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set ors.ActiveConnection = Nothing
'      RWEB_Close
'      If Not ors.EOF Then
'
'         With graMainChart.XAxis
'            If Not IsNull(ors.Fields("Unit").Value) Then
'               .Unit = cu.getX(szUOM, "PressureStart", ors.Fields("Unit").Value)
'            End If
'            If Not IsNull(ors.Fields("MinorUnit").Value) Then
'               .MinorUnit = cu.getX(szUOM, "PressureStart", ors.Fields("MinorUnit").Value)
'            End If
'            'AxisColor
'            If Not IsNull(ors.Fields("AxisColor").Value) Then
'               .AxisColor = ors.Fields("AxisColor").Value
'            End If
'            'AxisLineStyle
'            If Not IsNull(ors.Fields("AxisLineStyle").Value) Then
'               .AxisLineStyle = ors.Fields("AxisLineStyle").Value
'            End If
'            'AxisTickMark
'            If Not IsNull(ors.Fields("AxisTickMark").Value) Then
'               .AxisTickMark = ors.Fields("AxisTickMark").Value
'            End If
'            'Decimals
'            If Not IsNull(ors.Fields("Decimals").Value) Then
'               .Decimals = ors.Fields("Decimals").Value
'            End If
'            'LogScale
'            If Not IsNull(ors.Fields("LogScale").Value) Then
'               .LogScale = ors.Fields("LogScale").Value
'            End If
'            'AxisMax
'            If Not IsNull(ors.Fields("AxisMax").Value) Then
'               .Max = cu.getX(szUOM, "PressureStart", ors.Fields("AxisMax").Value)
'            End If
'            'AxisMin
'            If Not IsNull(ors.Fields("AxisMin").Value) Then
'               .min = cu.getX(szUOM, "PressureStart", ors.Fields("AxisMin").Value)
'            End If
'            'MinorAxisColor
'            If Not IsNull(ors.Fields("MinorAxisColor").Value) Then
'               .MinorAxisColor = ors.Fields("MinorAxisColor").Value
'            End If
'            'MinorAxisLineStyle
'            If Not IsNull(ors.Fields("MinorAxisLineStyle").Value) Then
'               .MinorAxisLineStyle = ors.Fields("MinorAxisLineStyle").Value
'            End If
'            'MinorAxisTickMark
'            If Not IsNull(ors.Fields("MinorAxisTickMark").Value) Then
'               .MinorAxisTickMark = ors.Fields("MinorAxisTickMark").Value
'            End If
'            'ReverseAxis
'            If Not IsNull(ors.Fields("ReverseAxis").Value) Then
'               .Reverse = ors.Fields("ReverseAxis").Value
'            End If
'            'ShowGridlines
'            If Not IsNull(ors.Fields("ShowGridlines").Value) Then
'               .ShowGridlines = ors.Fields("ShowGridlines").Value
'            End If
'            'ShowMinorGridlines
'            If Not IsNull(ors.Fields("ShowMinorGridlines").Value) Then
'               .ShowMinorGridlines = ors.Fields("ShowMinorGridlines").Value
'            End If
'            'ShowScale
'            If Not IsNull(ors.Fields("ShowScale").Value) Then
'               .ShowScale = ors.Fields("ShowScale").Value
'            End If
'            'FontID
'         End With
'      End If
'   End If
'
'   'Load YAxis
'   ReleaseObject ors
'   If sYAxisID <> "" Then
'      sSQL = "SELECT * FROM WLPView_PlotAxis "
'      sSQL = sSQL & " WHERE PVAxAuto=" & SqlChar(sYAxisID)
'      Set ors = New ADODB.Recordset
'      RWEB_Open
'      ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set ors.ActiveConnection = Nothing
'      RWEB_Close
'      If Not ors.EOF Then
'
'         With graMainChart.YAxis
'            If Not IsNull(ors.Fields("Unit").Value) Then
'               .Unit = cu.getX(szUOM, "DepthStart", ors.Fields("Unit").Value)
'            End If
'            If Not IsNull(ors.Fields("MinorUnit").Value) Then
'               .MinorUnit = cu.getX(szUOM, "DepthStart", ors.Fields("MinorUnit").Value)
'            End If
'            'AxisColor
'            If Not IsNull(ors.Fields("AxisColor").Value) Then
'               .AxisColor = ors.Fields("AxisColor").Value
'            End If
'            'AxisLineStyle
'            If Not IsNull(ors.Fields("AxisLineStyle").Value) Then
'               .AxisLineStyle = ors.Fields("AxisLineStyle").Value
'            End If
'            'AxisTickMark
'            If Not IsNull(ors.Fields("AxisTickMark").Value) Then
'               .AxisTickMark = ors.Fields("AxisTickMark").Value
'            End If
'            'Decimals
'            If Not IsNull(ors.Fields("Decimals").Value) Then
'               .Decimals = ors.Fields("Decimals").Value
'            End If
'            'LogScale
'            If Not IsNull(ors.Fields("LogScale").Value) Then
'               .LogScale = ors.Fields("LogScale").Value
'            End If
'            'AxisMax
'            If Not IsNull(ors.Fields("AxisMax").Value) Then
'               .Max = cu.getX(szUOM, "DepthStart", ors.Fields("AxisMax").Value)
'            End If
'            'AxisMin
'            If Not IsNull(ors.Fields("AxisMin").Value) Then
'               .min = cu.getX(szUOM, "DepthStart", ors.Fields("AxisMin").Value)
'            End If
'            'MinorAxisColor
'            If Not IsNull(ors.Fields("MinorAxisColor").Value) Then
'               .MinorAxisColor = ors.Fields("MinorAxisColor").Value
'            End If
'            'MinorAxisLineStyle
'            If Not IsNull(ors.Fields("MinorAxisLineStyle").Value) Then
'               .MinorAxisLineStyle = ors.Fields("MinorAxisLineStyle").Value
'            End If
'            'MinorAxisTickMark
'            If Not IsNull(ors.Fields("MinorAxisTickMark").Value) Then
'               .MinorAxisTickMark = ors.Fields("MinorAxisTickMark").Value
'            End If
'            'ReverseAxis
'            If Not IsNull(ors.Fields("ReverseAxis").Value) Then
'               .Reverse = ors.Fields("ReverseAxis").Value
'            End If
'            'ShowGridlines
'            If Not IsNull(ors.Fields("ShowGridlines").Value) Then
'               .ShowGridlines = ors.Fields("ShowGridlines").Value
'            End If
'            'ShowMinorGridlines
'            If Not IsNull(ors.Fields("ShowMinorGridlines").Value) Then
'               .ShowMinorGridlines = ors.Fields("ShowMinorGridlines").Value
'            End If
'            'ShowScale
'            If Not IsNull(ors.Fields("ShowScale").Value) Then
'               .ShowScale = ors.Fields("ShowScale").Value
'            End If
'            'FontID
'         End With
'      End If
'   End If
'
'   'Load Series
'   '------------
'   ReleaseObject ors
'   If sPVPAuto <> "" Then
'      sSQL = "SELECT * FROM WLPView_PlotSeries WHERE PVPAuto=" & SqlChar(sPVPAuto)
'      Set ors = New ADODB.Recordset
'      RWEB_Open
'      ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Do While Not ors.EOF
'
'         sSeriesLabel = ""
'         sTrendLabel = ""
'
'         sKey = ors.Fields("SeriesID").Value
'         If Not IsNull(ors.Fields("SeriesLabel").Value) Then
'            sSeriesLabel = ors.Fields("SeriesLabel").Value
'         End If
'         If Not IsNull(ors.Fields("TrendlineLabel").Value) Then
'            sTrendLabel = ors.Fields("TrendlineLabel").Value
'         End If
'         'oSeries.tr
'         Set oSeries = graMainChart.Series.Add(sSeriesLabel, sTrendLabel, sKey)
'         With oSeries
'            .Created = False
'            .AllowLineStyle = False
'            .TipOrderXY = False
'            .xLabel = "Pressure"
'            .XDecimals = 2
'
'            .YLabel = "Depth"
'            .YDecimals = 1
'
'            If Not IsNull(ors.Fields("DataLabelContents").Value) Then .DataLabelContents = ors.Fields("DataLabelContents").Value
'            'If Not IsNull(oRS.Fields("DataLabelFontID").Value) Then .DataLabelFont = oRS.Fields("DataLabelFontID").Value
'            If Not IsNull(ors.Fields("DataLabelHzPos").Value) Then .DataLabelHorizontalPos = ors.Fields("DataLabelHzPos").Value
'            If Not IsNull(ors.Fields("DataLabelVtPos").Value) Then .DataLabelVerticalPos = ors.Fields("DataLabelVtPos").Value
'            If Not IsNull(ors.Fields("LineColor").Value) Then .LineColor = ors.Fields("LineColor").Value
'            If Not IsNull(ors.Fields("LineSize").Value) Then .LineSize = ors.Fields("LineSize").Value
'            If Not IsNull(ors.Fields("LineStyle").Value) Then .LineStyle = ors.Fields("LineStyle").Value
'            If Not IsNull(ors.Fields("Locked").Value) Then .Locked = (ors.Fields("Locked").Value <> 0)
'            If Not IsNull(ors.Fields("MarkerBorder").Value) Then .MarkerBorder = (ors.Fields("MarkerBorder").Value <> 0)
'            If Not IsNull(ors.Fields("MarkerBorderColor").Value) Then .MarkerBorderColor = ors.Fields("MarkerBorderColor").Value
'            If Not IsNull(ors.Fields("ScaleMaxX").Value) Then .ScaleMaxX = ors.Fields("ScaleMaxX").Value
'            If Not IsNull(ors.Fields("ScaleMinX").Value) Then .ScaleMinX = ors.Fields("ScaleMinX").Value
'            If Not IsNull(ors.Fields("ScaleXReverse").Value) Then .ScaleXReverse = (ors.Fields("ScaleXReverse").Value <> 0)
'            If Not IsNull(ors.Fields("SeriesLabel").Value) Then .SeriesLabel = ors.Fields("SeriesLabel").Value
'            If Not IsNull(ors.Fields("SeriesShape").Value) Then .SeriesShape = ors.Fields("SeriesShape").Value
'            If Not IsNull(ors.Fields("SeriesShapeColor").Value) Then .SeriesShapeColor = ors.Fields("SeriesShapeColor").Value
'            If Not IsNull(ors.Fields("SeriesShapeSize").Value) Then .SeriesShapeSize = ors.Fields("SeriesShapeSize").Value
'            If Not IsNull(ors.Fields("ShowDataLabel").Value) Then .ShowDataLabel = (ors.Fields("ShowDataLabel").Value <> 0)
'            If Not IsNull(ors.Fields("ShowInLegend").Value) Then .ShowInLegend = (ors.Fields("ShowInLegend").Value <> 0)
'            If Not IsNull(ors.Fields("ShowLine").Value) Then .ShowLine = (ors.Fields("ShowLine").Value <> 0)
'            If Not IsNull(ors.Fields("ShowMarkers").Value) Then .ShowMarkers = (ors.Fields("ShowMarkers").Value <> 0)
'            If Not IsNull(ors.Fields("ShowTrendline").Value) Then .ShowTrendline = (ors.Fields("ShowTrendline").Value <> 0)
'            If Not IsNull(ors.Fields("SpecialSeries").Value) Then .SpecialSeries = (ors.Fields("SpecialSeries").Value <> 0)
'            If Not IsNull(ors.Fields("TrendA_X").Value) Then .TrendA.X = ors.Fields("TrendA_X").Value
'            If Not IsNull(ors.Fields("TrendA_Y").Value) Then .TrendA.Y = ors.Fields("TrendA_Y").Value
'            If Not IsNull(ors.Fields("TrendB_X").Value) Then .TrendB.X = ors.Fields("TrendB_X").Value
'            If Not IsNull(ors.Fields("TrendB_Y").Value) Then .TrendB.Y = ors.Fields("TrendB_Y").Value
'            .TrendA.X = cu.getX(szUOM, "PressureStart", .TrendA.X)
'            .TrendB.X = cu.getX(szUOM, "PressureStart", .TrendB.X)
'            .XUOM = cu.Label(szUOM, "PressureStart")
'
'            .TrendA.Y = cu.getX(szUOM, "DepthStart", .TrendA.Y)
'            .TrendB.Y = cu.getX(szUOM, "DepthStart", .TrendB.Y)
'            .YUOM = cu.Label(szUOM, "DepthStart")
'
'            If Not IsNull(ors.Fields("TrendForecastBack").Value) Then .TrendForecastBackward = ors.Fields("TrendForecastBack").Value
'            If Not IsNull(ors.Fields("TrendForecastFore").Value) Then .TrendForecastForward = ors.Fields("TrendForecastFore").Value
'            If Not IsNull(ors.Fields("TrendlineColor").Value) Then .TrendlineColor = ors.Fields("TrendlineColor").Value
'            If Not IsNull(ors.Fields("TrendlineLabel").Value) Then .TrendlineLabel = ors.Fields("TrendlineLabel").Value
'            If Not IsNull(ors.Fields("TrendlineSize").Value) Then .TrendlineSize = ors.Fields("TrendlineSize").Value
'            If Not IsNull(ors.Fields("TrendLineStyle").Value) Then .TrendLineStyle = ors.Fields("TrendLineStyle").Value
'            If Not IsNull(ors.Fields("Visible").Value) Then .Visible = (ors.Fields("Visible").Value <> 0)
'            'If Not IsNull(ors.Fields("CanShift").Value) Then .CanShift = True '= (ors.Fields("CanShift").Value <> 0)
'            .CanShift = True
'            If Not IsNull(ors.Fields("ShiftDepth").Value) Then .ShiftDepth = ors.Fields("ShiftDepth").Value
'            If Not IsNull(ors.Fields("ShiftPressure").Value) Then .ShiftPressure = ors.Fields("ShiftPressure").Value
'            .ShiftDepth = cu.getX(szUOM, "DepthStart", .ShiftDepth)
'            .ShiftPressure = cu.getX(szUOM, "PressureStart", .ShiftPressure)
'
'         End With
'
'         ors.MoveNext
'      Loop
'   End If
'
'   'Load Gradients
'   ReleaseObject ors
'   sSQL = "SELECT * FROM WLPView_Gradient WHERE PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close
'   Do While Not ors.EOF
'      Set oPtA = New CSeriesPoint
'      Set oPtB = New CSeriesPoint
'
'      oPtA.X = cu.getX(szUOM, "PressureStart", ors.Fields("PressureStart").Value)        'DepthStart
'      oPtA.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").Value)        'DepthStart
'      oPtB.X = cu.getX(szUOM, "PressureEnd", ors.Fields("PressureEnd").Value)        'DepthStart
'      oPtB.Y = cu.getX(szUOM, "DepthEnd", ors.Fields("DepthEnd").Value)        'DepthStart
'
'      Set oTrend = graMainChart.Trends.Add(oPtA, oPtB, True, "", ors.Fields("PVGAuto").Value)
'      oTrend.Gradient = cu.getX(szUOM, "Gradient", ors.Fields("Gradient").Value)       'Gradient
'
'      oTrend.LinearRegressionLine = (ors.Fields("IsRegression").Value <> 0)
'      If Not IsNull(ors.Fields("RSquare").Value) Then
'         oTrend.Rsquared = ors.Fields("RSquare").Value
'      End If
'      If Not IsNull(ors.Fields("YSection").Value) Then
'         oTrend.YSection = cu.getX(szUOM, "DepthStart", ors.Fields("YSection").Value)
'      End If
'
'      If oTrend.Gradient <> 0 Then
'         oTrend.Slope = 1 / oTrend.Gradient '.getX(szUOM, "Gradient", ors.Fields("Slope").Value)
'      Else
'         oTrend.Slope = 0
'      End If
'
'      If Not IsNull(ors.Fields("Color").Value) Then oTrend.Color = ors.Fields("Color").Value
'
'      If Not IsNull(ors.Fields("Caption").Value) Then oTrend.Caption = ors.Fields("Caption").Value
'      oTrend.Caption = Format(oTrend.Gradient, "0.000") & " " & graMainChart.TrendLabelUnits
'      'graMainChart.TrendLabelUnits
'      If Not IsNull(ors.Fields("FontName").Value) Then oTrend.Font.FontName = ors.Fields("FontName").Value
'      If Not IsNull(ors.Fields("FontBold").Value) Then oTrend.Font.Bold = (ors.Fields("FontBold").Value <> 0)
'      If Not IsNull(ors.Fields("FontColor").Value) Then oTrend.Font.Color = ors.Fields("FontColor").Value
'      If Not IsNull(ors.Fields("FontItalic").Value) Then oTrend.Font.Italic = (ors.Fields("FontItalic").Value <> 0)
'      If Not IsNull(ors.Fields("FontSize").Value) Then oTrend.Font.Size = ors.Fields("FontSize").Value
'      If Not IsNull(ors.Fields("FontStrikethru").Value) Then oTrend.Font.Strikethru = (ors.Fields("FontStrikethru").Value <> 0)
'      If Not IsNull(ors.Fields("FontUnderline").Value) Then oTrend.Font.Underline = (ors.Fields("FontUnderline").Value <> 0)
'      If Not IsNull(ors.Fields("LineStyle").Value) Then oTrend.LineStyle = ors.Fields("LineStyle").Value
'      If Not IsNull(ors.Fields("ShowEquation").Value) Then oTrend.ShowEquation = (ors.Fields("ShowEquation").Value <> 0)
'      If Not IsNull(ors.Fields("ShowInLegend").Value) Then oTrend.ShowInLegend = (ors.Fields("ShowInLegend").Value <> 0)
'      If Not IsNull(ors.Fields("ShowRSquared").Value) Then oTrend.ShowRSquared = (ors.Fields("ShowRSquared").Value <> 0)
'      If Not IsNull(ors.Fields("TrendLabel").Value) Then oTrend.TrendLabel = ors.Fields("TrendLabel").Value
'      If Not IsNull(ors.Fields("LineSize").Value) Then oTrend.Size = ors.Fields("LineSize").Value
'      If Not IsNull(ors.Fields("Visible").Value) Then oTrend.Visible = (ors.Fields("Visible").Value <> 0)
'
'      If Not IsNull(ors.Fields("CaptionOffsetX").Value) Then oTrend.CaptionOffsetX = ors.Fields("CaptionOffsetX").Value
'      If Not IsNull(ors.Fields("CaptionOffsetY").Value) Then oTrend.CaptionOffsetY = ors.Fields("CaptionOffsetY").Value
'      If Not IsNull(ors.Fields("CaptionHasBorder").Value) Then oTrend.CaptionBorder = (ors.Fields("CaptionHasBorder").Value <> 0)
'      If Not IsNull(ors.Fields("CaptionBackColor").Value) Then oTrend.CaptionBackColor = ors.Fields("CaptionBackColor").Value
'      If Not IsNull(ors.Fields("CaptionBorderColor").Value) Then oTrend.CaptionBorderColor = ors.Fields("CaptionBorderColor").Value
'      If Not IsNull(ors.Fields("TaglineColor").Value) Then oTrend.TagLineColor = ors.Fields("TaglineColor").Value
'      If Not IsNull(ors.Fields("TaglineStyle").Value) Then oTrend.TagLineStyle = ors.Fields("TaglineStyle").Value
'      If Not IsNull(ors.Fields("CaptionTransparent").Value) Then oTrend.CaptionTransparent = (ors.Fields("CaptionTransparent").Value <> 0)
'      If Not IsNull(ors.Fields("ShowGradient").Value) Then oTrend.ShowGradient = (ors.Fields("ShowGradient").Value <> 0)
'      If Not IsNull(ors.Fields("ShowLabel").Value) Then oTrend.ShowLabel = (ors.Fields("ShowLabel").Value <> 0)
'      If Not IsNull(ors.Fields("RegressionType").Value) Then oTrend.RegressionType = ors.Fields("RegressionType").Value
'
'      ors.MoveNext
'   Loop
'
'   'Load Gradient Points
'   ReleaseObject ors
'   sSQL = "SELECT GP.PVGPAuto,GP.PVGAuto,Xcor,Ycor,PointID "
'   sSQL = sSQL & " FROM WLPView_GradientPoints GP INNER JOIN WLPView_Gradient G ON GP.PVGAuto=G.PVGAuto "
'   sSQL = sSQL & " WHERE G.PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close
'
'   For Each oTrend In graMainChart.Trends
'      If oTrend.LinearRegressionLine Then
'         ors.Filter = "PVGAuto=" & SqlChar(oTrend.Key)
'         Do While Not ors.EOF
'            Set oPoint = oTrend.Points.Add(ors.Fields("Xcor").Value, ors.Fields("Ycor").Value, ors.Fields("PointID").Value)
'            oPoint.X = cu.getX(szUOM, "PressureStart", oPoint.X)
'            oPoint.Y = cu.getX(szUOM, "DepthStart", oPoint.Y)
'            oPoint.IsNew = False
'            oPoint.RecID = ors.Fields("PVGPAuto").Value
'            ors.MoveNext
'         Loop
'      End If
'   Next
'
'   'Load LineObjects
'   ReleaseObject ors
'   sSQL = "SELECT * FROM WLPView_Line WHERE PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close
'   Do While Not ors.EOF
'      Set oPtA = New CSeriesPoint
'      Set oPtB = New CSeriesPoint
'
'      oPtA.X = cu.getX(szUOM, "PressureStart", ors.Fields("PressureStart").Value)        'DepthStart
'      oPtA.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").Value)        'DepthStart
'      oPtB.X = cu.getX(szUOM, "PressureEnd", ors.Fields("PressureEnd").Value)        'DepthStart
'      oPtB.Y = cu.getX(szUOM, "DepthEnd", ors.Fields("DepthEnd").Value)        'DepthStart
'
'      Set oLineObj = graMainChart.LineObjects.Add(oPtA, oPtB, True, "", ors.Fields("PVLAuto").Value)
'
'      If Not IsNull(ors.Fields("Color").Value) Then oLineObj.Color = ors.Fields("Color").Value
'
'      If Not IsNull(ors.Fields("Label").Value) Then oLineObj.Label = ors.Fields("Label").Value
'      If Not IsNull(ors.Fields("FontName").Value) Then oLineObj.Font.FontName = ors.Fields("FontName").Value
'      If Not IsNull(ors.Fields("FontBold").Value) Then oLineObj.Font.Bold = (ors.Fields("FontBold").Value <> 0)
'      If Not IsNull(ors.Fields("FontColor").Value) Then oLineObj.Font.Color = ors.Fields("FontColor").Value
'      If Not IsNull(ors.Fields("FontItalic").Value) Then oLineObj.Font.Italic = (ors.Fields("FontItalic").Value <> 0)
'      If Not IsNull(ors.Fields("FontSize").Value) Then oLineObj.Font.Size = ors.Fields("FontSize").Value
'      If Not IsNull(ors.Fields("FontStrikethru").Value) Then oLineObj.Font.Strikethru = (ors.Fields("FontStrikethru").Value <> 0)
'      If Not IsNull(ors.Fields("FontUnderline").Value) Then oLineObj.Font.Underline = (ors.Fields("FontUnderline").Value <> 0)
'      If Not IsNull(ors.Fields("LineStyle").Value) Then oLineObj.LineStyle = ors.Fields("LineStyle").Value
'      If Not IsNull(ors.Fields("LineSize").Value) Then oLineObj.Size = ors.Fields("LineSize").Value
'      If Not IsNull(ors.Fields("Visible").Value) Then oLineObj.Visible = (ors.Fields("Visible").Value <> 0)
'
'      If Not IsNull(ors.Fields("CaptionOffsetX").Value) Then oLineObj.CaptionOffsetX = ors.Fields("CaptionOffsetX").Value
'      If Not IsNull(ors.Fields("CaptionOffsetY").Value) Then oLineObj.CaptionOffsetY = ors.Fields("CaptionOffsetY").Value
'      If Not IsNull(ors.Fields("CaptionHasBorder").Value) Then oLineObj.CaptionBorder = (ors.Fields("CaptionHasBorder").Value <> 0)
'      If Not IsNull(ors.Fields("CaptionBackColor").Value) Then oLineObj.CaptionBackColor = ors.Fields("CaptionBackColor").Value
'      If Not IsNull(ors.Fields("CaptionBorderColor").Value) Then oLineObj.CaptionBorderColor = ors.Fields("CaptionBorderColor").Value
'      If Not IsNull(ors.Fields("TaglineColor").Value) Then oLineObj.TagLineColor = ors.Fields("TaglineColor").Value
'      If Not IsNull(ors.Fields("TaglineStyle").Value) Then oLineObj.TagLineStyle = ors.Fields("TaglineStyle").Value
'      If Not IsNull(ors.Fields("CaptionTransparent").Value) Then oLineObj.CaptionTransparent = (ors.Fields("CaptionTransparent").Value <> 0)
'      If Not IsNull(ors.Fields("ShowLabel").Value) Then oLineObj.ShowLabel = (ors.Fields("ShowLabel").Value <> 0)
'      If Not IsNull(ors.Fields("LineType").Value) Then oLineObj.LineType = ors.Fields("LineType").Value
'      If Not IsNull(ors.Fields("AlignHoriz").Value) Then oLineObj.CaptionHzAlign = ors.Fields("AlignHoriz").Value
'      If Not IsNull(ors.Fields("AlignVert").Value) Then oLineObj.CaptionVertAlign = ors.Fields("AlignVert").Value
'
'      ors.MoveNext
'   Loop
'
'
'   'Load Text Objects
'   ReleaseObject ors
'   sSQL = "SELECT * FROM WLPView_Text WHERE PVAuto=" & SqlChar(m_CurViewID)
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set ors.ActiveConnection = Nothing
'   RWEB_Close
'   Do While Not ors.EOF
'      Set oTextObj = graMainChart.TextObjects.Add("", ors.Fields("PVTAuto").Value)
'      oTextObj.IsNew = False
'      If Not IsNull(ors.Fields("Caption").Value) Then oTextObj.Caption = ors.Fields("Caption").Value
'
'      If Not IsNull(ors.Fields("PressureStart").Value) Then
'         oTextObj.X = cu.getX(szUOM, "PressureStart", ors.Fields("PressureStart").Value)        'DepthStart
'      End If
'      If Not IsNull(ors.Fields("DepthStart").Value) Then
'         oTextObj.Y = cu.getX(szUOM, "DepthStart", ors.Fields("DepthStart").Value)        'DepthStart
'      End If
'
'      If Not IsNull(ors.Fields("FontName").Value) Then oTextObj.Font.FontName = ors.Fields("FontName").Value
'      If Not IsNull(ors.Fields("FontBold").Value) Then oTextObj.Font.Bold = (ors.Fields("FontBold").Value <> 0)
'      If Not IsNull(ors.Fields("FontColor").Value) Then oTextObj.Font.Color = ors.Fields("FontColor").Value
'      If Not IsNull(ors.Fields("FontItalic").Value) Then oTextObj.Font.Italic = (ors.Fields("FontItalic").Value <> 0)
'      If Not IsNull(ors.Fields("FontSize").Value) Then oTextObj.Font.Size = ors.Fields("FontSize").Value
'      If Not IsNull(ors.Fields("FontStrikethru").Value) Then oTextObj.Font.Strikethru = (ors.Fields("FontStrikethru").Value <> 0)
'      If Not IsNull(ors.Fields("FontUnderline").Value) Then oTextObj.Font.Underline = (ors.Fields("FontUnderline").Value <> 0)
'      If Not IsNull(ors.Fields("Visible").Value) Then oTextObj.Visible = (ors.Fields("Visible").Value <> 0)
'
'      If Not IsNull(ors.Fields("HasBorder").Value) Then oTextObj.Border = (ors.Fields("HasBorder").Value <> 0)
'      If Not IsNull(ors.Fields("BackColor").Value) Then oTextObj.BackColor = ors.Fields("BackColor").Value
'      If Not IsNull(ors.Fields("BorderColor").Value) Then oTextObj.BorderColor = ors.Fields("BorderColor").Value
'      If Not IsNull(ors.Fields("Transparent").Value) Then oTextObj.Transparent = (ors.Fields("Transparent").Value <> 0)
'      'oTextObj.Font.Color = vbBlack
'      ors.MoveNext
'   Loop
'
'   m_DrawFromLoadView = True
'   DrawPressureGraph
'   m_DrawFromLoadView = False
'
'   If sXAxisID = "" Or sYAxisID = "" Then
'      bAutoScale = True
'      ScalePressureGraph
'   End If
'   graMainChart.Refresh
'   SyncGamma
   
exit_sub:
'   m_DrawFromLoadView = False
   
'   ReleaseObject oPtA
'   ReleaseObject oPtB
'   ReleaseObject oLineObj
'   ReleaseObject oTextObj
'   ReleaseObject oSeries
'   ReleaseObject oTrend
   ReleaseObject ofrmSelect
'   ReleaseObject ors
'   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Form.Name & ".LoadView()"
   Resume exit_sub
Resume
End Sub

Private Sub Class_Initialize()
  IsWirelinePressure = True
  CustomCaption = ""
  AllowDefinitiveDefinition = True
End Sub
