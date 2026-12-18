VERSION 5.00
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGraphing.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmPlatformSpider 
   Caption         =   "Slot Well Path"
   ClientHeight    =   8595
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
   HelpContextID   =   14
   Icon            =   "frmPlatformSpider.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.Toolbar tbrSpider 
      Align           =   1  'Align Top
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   661
      ButtonWidth     =   609
      ButtonHeight    =   556
      ImageList       =   "imgTool"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnZoomIn"
            Object.ToolTipText     =   "Zoom In"
            ImageKey        =   "imgZoomIn"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnZoomOut"
            Object.ToolTipText     =   "Zoom Out"
            ImageKey        =   "imgZoomOut"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnTextObj"
            Object.ToolTipText     =   "Add Text Object"
            Object.Tag             =   "Text"
            ImageKey        =   "imgTextObj"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   7800
      TabIndex        =   1
      Top             =   8970
      Width           =   1215
   End
   Begin PDSIGraphing.PDSIGraph graSlots 
      Height          =   2025
      Left            =   390
      TabIndex        =   0
      Top             =   930
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   3572
   End
   Begin MSComctlLib.ImageList imgTool 
      Left            =   0
      Top             =   6780
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSpider.frx":000C
            Key             =   "imgZoomIn"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSpider.frx":011E
            Key             =   "imgPrint"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSpider.frx":0660
            Key             =   "imgZoomOut"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSpider.frx":0772
            Key             =   "imgTextObj"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmPlatformSpider"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 14
Option Explicit
'Modification
'
'ER-20140923-1. Chart at Spider Plot should be able to add textbox , just like chart at Pressure Chart

Public sPlatformID As String
Public sPlatformName As String

Private Sub cmdClose_Click()
   Unload Me
End Sub


Public Sub InitForm()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim cu As PDSIUOM.UOM
Dim dOffX As Double
Dim dOffY As Double
Dim lSlotNo As Long
Dim sMinX As Double
Dim sMaxX As Double
Dim sMinY As Double
Dim sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   graSlots.AllowConfiguration = True

   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   sSql = "SELECT Slot_ID, Slot_Name, Slot_Number, Offset_X,Offset_Y "
   sSql = sSql & " FROM Platform_Slots "
   sSql = sSql & " WHERE Platform_ID=" & SqlChar(sPlatformID)
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      Do While Not rs.EOF
         lSlotNo = rs.fields("Slot_Number").value
         
         
         'Set oSeries = graSlots.Series.Add("Slot #" & lSlotNo, "")
         Set oSeries = graSlots.Series.Add("Slot #" & CStr(lSlotNo), "", rs.fields("Slot_ID").value)
         If SlotInUse(rs.fields("Slot_ID")) Then
            oSeries.SeriesShape = stCircle
            oSeries.SeriesShapeColor = vbGreen
         Else
            oSeries.SeriesShape = stCircle 'stTube
            oSeries.SeriesShapeColor = &HC0C0C0
         End If
         oSeries.SeriesShapeSize = 5
         oSeries.DataLabelHorizontalPos = hPositionRight
         oSeries.DataLabelVerticalPos = vPositionAbove
         oSeries.SpecialSeries = True
         
         dOffX = 0
         If Not IsNull(rs.fields("Offset_X").value) Then
            dOffX = cu.getX("Platform_Slots", "Offset_X", rs.fields("Offset_X").value)
         End If
         
         dOffY = 0
         If Not IsNull(rs.fields("Offset_Y").value) Then
            dOffY = cu.getX("Platform_Slots", "Offset_Y", rs.fields("Offset_Y").value)
         End If
         
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         
         'AS-20140526
         If bUseSlotReference And lSlotNo = -1 Then
            oSeries.ShowDataLabel = False
         Else
            oSeries.ShowDataLabel = True
         End If
         
         'oSeries.ShowDataLabel = True
         oSeries.DataLabelContents = dlSeriesLabel
         
         
         Set oSeries = graSlots.Series.Add(rs.fields("Slot_Name").value, "")
         'If SlotInUse(rs.Fields("Slot_ID")) Then
         '   oSeries.SeriesShape = stCircle
         '   oSeries.SeriesShapeColor = vbGreen
         'Else
            oSeries.SeriesShape = stTube
            oSeries.SeriesShapeColor = vbBlack
         'End If
         oSeries.SeriesShapeSize = 5
         oSeries.SpecialSeries = True
               
         'dOffX = cu.getX("Platform_Slots", "Offset_X", rs.Fields("Offset_X").Value)
         'dOffY = cu.getX("Platform_Slots", "Offset_Y", rs.Fields("Offset_Y").Value)
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         
         If rs.fields("Slot_Name").value <> "Reserved" Then
            oSeries.ShowDataLabel = True
            oSeries.DataLabelContents = dlSeriesLabel
         Else
            oSeries.ShowDataLabel = False
         End If
         
         If rs.fields("Slot_Name").value = "Open" Then
            oSeries.ShowDataLabel = False
         End If
         
         
         
         If dOffX < sMinX Then
            sMinX = dOffX
         ElseIf dOffX > sMaxX Then
            sMaxX = dOffX
         End If
         
         If dOffY < sMinY Then
            sMinY = dOffY
         ElseIf dOffY > sMaxY Then
            sMaxY = dOffY
         End If
         
         rs.MoveNext
      Loop
   End If
   
   sMinX = ((sMinX \ 50) - 1) * 50
   sMaxX = ((sMaxX \ 50) + 1) * 50
   sMinY = ((sMinY \ 50) - 1) * 50
   sMaxY = ((sMaxY \ 50) + 1) * 50
   
   graSlots.ChartLabel.Caption = sPlatformName & " Platform"
   graSlots.ChartLabel.Font.Size = 12
   graSlots.ChartLabel.Font.Bold = True
      
   With graSlots.XAxisLabel
      .Caption = "<<< W  (" & cu.Label("Platform_Slots", "Offset_X") & ")  E >>>"
      On Error Resume Next
      '.Font.FontName = "Arial Narrow"
      .Font.Size = 10
      .Font.Bold = True
   End With
   
   With graSlots.YAxisLabel
      .Caption = "<<< S  (" & cu.Label("Platform_Slots", "Offset_Y") & ")  N >>>"
      On Error Resume Next
      '.Font.FontName = "Arial Narrow"
      .Font.Size = 10
      .Font.Bold = True
   End With
   
   With graSlots.XAxis
      .min = sMinX
      .Max = sMaxX
      .ShowMinorGridlines = True
      .unit = 10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
   End With
   
   
   With graSlots.YAxis
      .min = sMinY
      .Max = sMaxY
      .ShowMinorGridlines = True
      .unit = 10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
   End With
   
   
   sSql = "SELECT Well,WellType,tblSidetrack.HoleID,Platform_Slots.Slot_ID"
   sSql = sSql & " FROM Well_Table,tblSideTrack,Platform_Slots"
   sSql = sSql & " WHERE Platform_Slots.Platform_ID=" & SqlChar(sPlatformID)
   sSql = sSql & " AND Well_Table.Slot_ID=Platform_Slots.Slot_ID"
   sSql = sSql & " AND tblSidetrack.WellID=Well_Table.Seq"
   sSql = sSql & " ORDER BY Sidetrack"
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
'Dim sTime As Variant
'Dim eTime As Variant
'
'   sTime = Timer
   
   If rs.State <> adStateClosed Then
      Do While Not rs.EOF
         AddSpiderSeries rs.fields("HoleID").value, rs.fields("Slot_ID").value, rs.fields("Well").value & "/" & rs.fields("WellType").value
         rs.MoveNext
      Loop
   End If
   
'   eTime = Timer
'   Debug.Print "Elapsed: " & eTime - sTime
   graSlots.Refresh
   
exit_sub:
   Screen.MousePointer = vbDefault
   ReleaseObject cu
   RWEB_Close
   ReleaseObject rs
   Exit Sub
   
err_handler:
   Screen.MousePointer = vbDefault
   LogError Err.Number, Err.Description, Me.Name & ".InitForm()"
   Resume exit_sub
Resume
End Sub

Private Sub Form_Activate()
Static bBeenHere As Boolean
   'dbgPressures.SetFocus
   'dbgPressures.Col = 0
   'dbgPressures.Row = 0
    
    If Not bBeenHere Then
        Me.WindowState = vbMaximized
        bBeenHere = True
    End If
End Sub

Private Sub Form_Load()
   Me.Icon = mdiGeois.Icon
   
   cmdClose.Enabled = False
   cmdClose.Visible = False
   
   tbrSpider.Appearance = cc3D
   tbrSpider.BorderStyle = ccFixedSingle
   tbrSpider.Style = tbrFlat 'tbrStandard
   
End Sub

Private Sub Form_Resize()
   'graSlots.Move 0, 0
   'cmdClose.Top = Me.ScaleHeight - cmdClose.Height - (Screen.TwipsPerPixelY * 6)
   'cmdClose.Left = Me.ScaleWidth - cmdClose.Width - (Screen.TwipsPerPixelX * 6)
   graSlots.Move 0, tbrSpider.Height, Me.ScaleWidth, Me.ScaleHeight - tbrSpider.Height '- cmdClose.Height - (Screen.TwipsPerPixelY * 10)
End Sub


Private Sub AddSpiderSeries(ByVal sHoleID As String, ByVal sSlotID As String, ByVal sPathName As String)
Dim ors As ADODB.Recordset
Dim sSql As String
Dim cu As PDSIUOM.UOM
Dim oSeries As CSeries
Dim oSeriesPt As CSeriesPoint
Dim OriginX As Double
Dim OriginY As Double
Dim szSurveyID As String
Dim oCmd As ADODB.Command
Dim oParam As ADODB.Parameter

Dim bUseProc As Boolean

   bUseProc = False ' True
   
   On Error GoTo err_handler

   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit


'   If Not bUseProc Then
      sSql = "SELECT Dir_Survey_ID "
      sSql = sSql & " FROM Dir_Survey_Hdr"
      sSql = sSql & " WHERE Hole_ID= " & SqlChar(sHoleID) '012F90C4-317E-4E43-A6C7-C3EE6DE9F202'
      sSql = sSql & " AND Definitive_Survey=1"
   
      Set ors = New ADODB.Recordset
      ors.CursorLocation = adUseClient
      RWEB_Open
      ors.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
'   Else
'      RWEB_Open
'      Set oCmd = New ADODB.Command
'      oCmd.ActiveConnection = cnRweb
'      oCmd.CommandType = adCmdStoredProc
'      oCmd.CommandText = "DefinitiveSurveyID"
'      Set oParam = oCmd.CreateParameter("HoleID", adGUID, adParamInput, , sHoleID)
'      oCmd.Parameters.Append oParam
'
'      Set ors = oCmd.Execute
'      Set ors.ActiveConnection = Nothing
'      Set oCmd.ActiveConnection = Nothing
'   End If
   
   RWEB_Close
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         If Not IsNull(ors.fields("Dir_Survey_ID").value) Then
            szSurveyID = ors.fields("Dir_Survey_ID").value
         End If
      End If
   End If
   
   ReleaseObject ors
   ReleaseObject oCmd
   
   
   If szSurveyID = "" Then
      GoTo exit_sub
   End If
   
'   If Not bUseProc Then
      sSql = "SELECT Local_X,Local_Y"
      sSql = sSql & " FROM Dir_Survey_Station "
      sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(szSurveyID)
      sSql = sSql & " AND ((Local_X IS NOT NULL) AND (Local_Y IS NOT NULL)) "
      sSql = sSql & " ORDER BY Survey_Depth"
   
      Set ors = New ADODB.Recordset
      ors.CursorLocation = adUseClient
      RWEB_Open
      ors.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
'   Else
'      RWEB_Open
'      Set oCmd = New ADODB.Command
'      oCmd.ActiveConnection = cnRweb
'      oCmd.CommandType = adCmdStoredProc
'      oCmd.CommandText = "Survey_XY"
'      Set oParam = oCmd.CreateParameter("SurveyID", adGUID, adParamInput, , szSurveyID)
'      oCmd.Parameters.Append oParam
'
'      Set ors = oCmd.Execute
'      Set ors.ActiveConnection = Nothing
'      Set oCmd.ActiveConnection = Nothing
'   End If
   
   RWEB_Close
   
   If ors.State <> adStateClosed Then
      If Not ors.EOF Then
         'Set oSeries = graSlots.Series.Add(sPathName, "", ors.Fields("Dir_Survey_ID").Value)
         Set oSeries = graSlots.Series.Add(sPathName, "", szSurveyID)
         
         With oSeries
            .SeriesShape = stTube
            .SeriesShapeSize = 2
            .ShowMarkers = False
            .ShowLine = True
            .LineSize = 2
            .LineStyle = vbSolid
         End With
         
         OriginX = 0
         OriginY = 0
         
         OriginX = graSlots.Series(sSlotID).SeriesPoints(1).X
         OriginY = graSlots.Series(sSlotID).SeriesPoints(1).Y
      Else
         GoTo exit_sub
      End If
      
      Do While Not ors.EOF
         oSeries.SeriesPoints.Add ors.fields("Local_X").value, ors.fields("Local_Y").value
         ors.MoveNext
      Loop
      
      For Each oSeriesPt In oSeries.SeriesPoints
         With oSeriesPt
            .X = cu.getX("Dir_Survey_Station", "Local_X", .X)
            .X = .X + OriginX
         End With
      Next
      
      For Each oSeriesPt In oSeries.SeriesPoints
         With oSeriesPt
            .Y = cu.getX("Dir_Survey_Station", "Local_Y", .Y)
            .Y = .Y + OriginY
         End With
      Next
      
   End If


exit_sub:
   ReleaseObject oSeriesPt
   ReleaseObject oSeries
   
   ReleaseObject cu
   ReleaseObject oParam
   ReleaseObject oCmd
   ReleaseObject ors
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".AddSpiderSeries()"
   Resume exit_sub
Resume
End Sub


Private Sub tbrSpider_ButtonClick(ByVal Button As MSComctlLib.Button)
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   DoEvents
   
   If Button.Key = "btnZoomOut" Then
      ZoomOut
   End If

   If Button.Key = "btnZoomIn" Then
      ZoomIn
   End If
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-1. Chart at Spider Plot should be able to add textbox , just like chart at Pressure Chart
'-------------------------------------------------------------------------------
   
   If Button.Key = "btnTextObj" Then
      graSlots.SelectTextTool
   End If
   
   bInHere = False
End Sub


Private Sub ZoomOut()
Dim dblDiff As Double
Dim iUnit As Long

Dim oldXMin As Double
Dim oldXMax As Double
Dim oldYMin As Double
Dim oldYMax As Double
Dim oldXUnit As Double
Dim oldXMinorUnit As Double
Dim oldYUnit As Double
Dim oldYMinorUnit As Double
Dim bBackOut As Boolean
   
   With graSlots.XAxis
      oldXMin = .min
      oldXMax = .Max
      oldXUnit = .unit
      oldXMinorUnit = .MinorUnit
   End With
   
   With graSlots.YAxis
      oldYMin = .min
      oldYMax = .Max
      oldYUnit = .unit
      oldYMinorUnit = .MinorUnit
   End With
   
   bBackOut = False
   
   With graSlots.XAxis
   
      dblDiff = .Max - .min
      'dblDiff = dblDiff * 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min)
      .Max = .Max + (dblDiff / 2) * Sgn(.Max)
'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .unit = 50000
      Else
         bBackOut = True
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
   
   
   With graSlots.YAxis
      dblDiff = .Max - .min
      'dblDiff = dblDiff * 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min)
      .Max = .Max + (dblDiff / 2) * Sgn(.Max)
'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .unit = 50000
      Else
         bBackOut = True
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
   
   If bBackOut Then
      With graSlots.XAxis
         .min = oldXMin
         .Max = oldXMax
         .unit = oldXUnit
         .MinorUnit = oldXMinorUnit
      End With
      
      With graSlots.YAxis
         .min = oldYMin
         .Max = oldYMax
         .unit = oldYUnit
         .MinorUnit = oldYMinorUnit
      End With
   Else
      graSlots.Refresh
   End If
   
End Sub


Private Sub ZoomIn()
Dim dblDiff As Double
Dim iUnit As Long

   With graSlots.XAxis
   
      dblDiff = .Max - .min
      dblDiff = dblDiff / 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min) * -1
      .Max = .Max + (dblDiff / 2) * Sgn(.Max) * -1
'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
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
   
   
   With graSlots.YAxis
'      dblDiff = .Max - .min
'      dblDiff = dblDiff / 2
'
'      .min = .min + (dblDiff / 2) * Sgn(.min)
'      .Max = .Max + (dblDiff / 2) * Sgn(.Max)
      dblDiff = .Max - .min
      dblDiff = dblDiff / 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min) * -1
      .Max = .Max + (dblDiff / 2) * Sgn(.Max) * -1

'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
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
   
   graSlots.Refresh
End Sub

