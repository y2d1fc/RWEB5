VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWellSketch 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Well Sketch"
   ClientHeight    =   5715
   ClientLeft      =   60
   ClientTop       =   330
   ClientWidth     =   7365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   7365
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox picLithoCache 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   5415
      ScaleHeight     =   1215
      ScaleWidth      =   645
      TabIndex        =   7
      Top             =   1725
      Visible         =   0   'False
      Width           =   645
   End
   Begin VB.PictureBox picView 
      Height          =   3285
      Left            =   0
      ScaleHeight     =   3225
      ScaleWidth      =   4965
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   5025
      Begin MSComctlLib.Toolbar tbrSketch 
         Height          =   1320
         Left            =   0
         TabIndex        =   4
         Top             =   0
         Visible         =   0   'False
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   2328
         ButtonWidth     =   609
         ButtonHeight    =   556
         AllowCustomize  =   0   'False
         Appearance      =   1
         ImageList       =   "imgTool"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   5
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "ZoomIn"
               Object.ToolTipText     =   "Zoom In"
               ImageKey        =   "imgZoomIn"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Enabled         =   0   'False
               Key             =   "ZoomOut"
               Object.ToolTipText     =   "Zoom Out"
               ImageKey        =   "imgZoomOut"
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "ScaleGas"
               Object.ToolTipText     =   "Set Gas Scale"
               ImageKey        =   "imgScaleGas"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "ScaleDeviation"
               Object.ToolTipText     =   "Set Deviation Scale"
               ImageKey        =   "imgCurve"
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.Visible         =   0   'False
               Key             =   "Invoker"
            EndProperty
         EndProperty
      End
      Begin VB.VScrollBar VScrollView 
         Enabled         =   0   'False
         Height          =   2895
         LargeChange     =   20
         Left            =   4710
         Max             =   100
         SmallChange     =   5
         TabIndex        =   3
         Top             =   60
         Width           =   255
      End
      Begin VB.PictureBox picSketch 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         Height          =   2955
         Left            =   0
         ScaleHeight     =   2895
         ScaleWidth      =   4485
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   210
         Width           =   4545
         Begin VB.Label lblDepthPointer 
            AutoSize        =   -1  'True
            BackColor       =   &H0080FF80&
            Caption         =   "Label2"
            Height          =   195
            Left            =   615
            TabIndex        =   6
            Top             =   1275
            Visible         =   0   'False
            Width           =   480
         End
      End
   End
   Begin VB.PictureBox picPrint 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   1995
      Left            =   720
      ScaleHeight     =   1935
      ScaleWidth      =   2805
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   2520
      Visible         =   0   'False
      Width           =   2865
   End
   Begin MSComctlLib.ImageList imgTool 
      Left            =   5610
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0000
            Key             =   "imgZoomIn"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0112
            Key             =   "imgPrint"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0654
            Key             =   "imgCurve"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":075E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0868
            Key             =   "imgGradient"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0972
            Key             =   "imgZoomOut"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0A84
            Key             =   "imgOpsDiary"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0B8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellSketch.frx":0CEC
            Key             =   "imgScaleGas"
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label1"
      Height          =   735
      Left            =   5520
      TabIndex        =   5
      Top             =   4230
      Width           =   1005
   End
End
Attribute VB_Name = "frmWellSketch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim user32
#End If

Const HIDE_QLITH_LOG As Boolean = True

'Private Casing() As Variant
'Private Formations() As Variant

'EA 20150213   Procedure Draw Litho New method

Dim oSketch As CWellSketch

'Private oCasing As CCasing

'Dim CX, CY, Msg, XPos, YPos   ' Declare variables.
Dim dTD As Double
Dim dPostDrillTD As Double

'Dim aCasing() As Variant

'Dim sRig As String
Dim dWaterDepth As Double
Dim dAirGap As Double
Dim vText As Variant
Dim rs As ADODB.Recordset

Dim cnRwebASync As ADODB.Connection
Dim WithEvents rsASync As ADODB.Recordset
Attribute rsASync.VB_VarHelpID = -1
Dim WithEvents rsASync2 As ADODB.Recordset
Attribute rsASync2.VB_VarHelpID = -1

Dim ThisModule As String
Dim picDatum As Double
Dim cu As UOM

Private sngMaxY As Single

Dim sglTemp As Single

Dim sglFactorY As Single
Dim sglOffsetY As Single
Dim sglFactorX As Single
Dim sglOffsetX As Single
Dim sglMarginBottom As Single
Dim sglMarginRight As Single

Dim sglOffsetHoleDepth As Single
Dim sglOffsetCasingDepth As Single
Dim sglOffsetWellSketch As Single
Dim sglOffsetFormation As Single
Dim sglOffsetFormationRight As Single
Dim sglOffsetColumnData As Single
Dim sglOffsetLithology As Single    'ARS-20130405
Dim sglOffsetFTIR As Single    'ARS-20140514
Dim sglOffsetBitRun As Single
Dim sglOffsetDeviation As Single    'ARS-20130405
Dim sglOffsetLogging As Single
Dim sglOffsetLWD As Single
Dim sglOffsetCoring As Single
Dim sglOffsetSurvey As Single
Dim sglOffsetCuttings As Single
Dim sglOffsetMud As Single
Dim sglOffsetGas As Single
Dim sglOffsetMLGas As Single
Dim sglOffsetTarget As Single
Dim sglOffsetFluroShows As Single

Dim bShowSurvey As Boolean
Dim bShowMud As Boolean
Dim bShowMLGas As Boolean
Dim bShowGas As Boolean

Dim sglOffsetColumnDataRight As Single
Dim sglOffsetWellDetails As Single
Dim sglOffsetWellDetailsText As Single
Dim sglOffsetWellDetailsTitlesWidth As Single
Dim sglOffsetWellDetailsTextWidth As Single

Dim bAllowDrillDown As Boolean
Dim sDrillSection As String
Dim sDrillID As String
Dim LessonDrillDepth As Single
Dim LessonDrillSection As String
Dim LessonDrillID As String
Dim LessonDrillSourceTitle As String
Dim LessonDrillSourceItem As String

Dim sZoomFactor As Single

Private lBitColumns As Long

Private sTwipsPerPixelX As Double
Private sTwipsPerPixelX2 As Double
Private sTwipsPerPixelX3 As Double
Private sTwipsPerPixelX4 As Double
Private sTwipsPerPixelX5 As Double
Private sTwipsPerPixelX6 As Double
Private sTwipsPerPixelX8 As Double
Private sTwipsPerPixelX32 As Double

Private sTwipsPerPixelY As Double
Private sTwipsPerPixelY2 As Double
Private sTwipsPerPixelY3 As Double
Private sTwipsPerPixelY4 As Double
Private sTwipsPerPixelY5 As Double
Private sTwipsPerPixelY6 As Double
Private sTwipsPerPixelY32 As Double

'--- AS modification variable declaration

'ARS-20130411 -- Lithology log
'Private objLithos As CLithos
'Private rsLithos As ADODB.Recordset 'using recordset is much more simple than CLithos because will perform filtering and sort
'now we use oSketch.Lithologies

'ARS-20130611 -- For separated log drawing, so this variable can be accessed from other drawing method
Dim sCasingLeft As Single

'ARS-20130623 avoid resizing event fired if resizing is in progress
Private bInResizing As Boolean
Private lastMdiWindowState As Integer

'ARS-20130713 Lithology log area selector
Private pLithoSelectorStart As POINTAPI
Private pLithoSelectorEnd As POINTAPI
Private bLithoSelector As Boolean
Private shapeLithoSelector As Shape
Private adrOverlay As ADODB.Recordset
Private adrLU_Litho As ADODB.Recordset

'ARS-20140514
Private adrFTIR As ADODB.Recordset

'Windows API
Private Declare Function LockWindowUpdate Lib "user32" (ByVal hwnd As Long) As Long

'--- end of AS modification


Public Property Get MaxY() As Single
'ARS-20130623, read only property for other module to check if there is max depth changes or not
   MaxY = sngMaxY
End Property

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub Form_Load()
'   Get well Information
'   What is the TD
'   What is the water depth
'   What is the Airgap
'   What is the GL
'   How may casing strings
'   What are the hole sizes

Dim Y As Integer
Dim sMsg As String
Dim sSetting As String

   Screen.MousePointer = vbHourglass
   
   lastMdiWindowState = mdiGeois.WindowState
   
   On Error GoTo err_handler
   FontFormControls Me
   
   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   bShowMud = False
   bShowGas = True 'False
   bShowMLGas = True 'False
   bShowSurvey = False
   
   OpenSettingsRS sLocalPath
   sSetting = GetSettingFromRS(App.Title, "WellSketchZoom", Current.Well.HoleID, "1")
   sZoomFactor = val(sSetting)
   If sZoomFactor <= 1 Then
      sZoomFactor = 1
   ElseIf sZoomFactor >= 4 Then
      sZoomFactor = 4
   End If
   UpdateSettingInRS App.Title, "WellSketchZoom", Current.Well.HoleID, Format(sZoomFactor, "0.0")
   
   'AS-20130719
   'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1") = "1"   'ARS-20130719
   
'   'YFC 20241123 di buat saat awal default selalu tidak terchecked
'   'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1") = "0"
'   gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0") = "1"
'
'   'to save default value for very first time
'   UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, IIf(gInterpretiveLithoVisibility, "1", "0")
'
'   mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = IIf(gInterpretiveLithoVisibility, vbChecked, vbUnchecked)
   
   
   SaveSettingsRS
   CloseSettingsRS
   
   
   If sZoomFactor > 1 Then
      tbrSketch.Buttons("ZoomOut").Enabled = True
      VScrollView.Enabled = True
   End If
   If sZoomFactor >= 4 Then
      tbrSketch.Buttons("ZoomIn").Enabled = False
   End If
   
   Set oSketch = New CWellSketch
   
   With tbrSketch
      .Appearance = cc3D 'Flat
      .BorderStyle = ccNone
      .Style = tbrFlat
   End With
   
   With picView
      .Appearance = 0 '0-Flat,1-3D
      .BorderStyle = 0  '0-None,1-Single
      .AutoRedraw = True
      
      .BackColor = &HEBF5FE   '&HEDFEED   '&HDEFEDE   'vbWhite
      
      .ScaleMode = vbTwips
   End With
   
   With picSketch
      .Appearance = 0 '0-Flat,1-3D
      .BorderStyle = 0  '0-None,1-Single
      .AutoRedraw = True
      
      .BackColor = &HEBF5FE   '&HEDFEED   '&HDEFEDE   'vbWhite
      
      .ScaleMode = vbTwips
   End With


   With picPrint
      .Appearance = 0 '0-Flat,1-3D
      .BorderStyle = 0  '0-None,1-Single
      .AutoRedraw = True
      
      .BackColor = &HEBF5FE   '&HEDFEED   '&HDEFEDE   'vbWhite
      
      .ScaleMode = vbTwips
   End With

   sTwipsPerPixelX = Screen.TwipsPerPixelX
   sTwipsPerPixelY = Screen.TwipsPerPixelY
   
   sTwipsPerPixelX2 = sTwipsPerPixelX * 2
   sTwipsPerPixelX3 = sTwipsPerPixelX * 3
   sTwipsPerPixelX4 = sTwipsPerPixelX * 4
   sTwipsPerPixelX5 = sTwipsPerPixelX * 5
   sTwipsPerPixelX6 = sTwipsPerPixelX * 6
   sTwipsPerPixelX8 = sTwipsPerPixelX * 8
   sTwipsPerPixelX32 = sTwipsPerPixelX * 32

   sTwipsPerPixelY2 = sTwipsPerPixelY * 2
   sTwipsPerPixelY3 = sTwipsPerPixelY * 3
   sTwipsPerPixelY4 = sTwipsPerPixelY * 4
   sTwipsPerPixelY5 = sTwipsPerPixelY * 5
   sTwipsPerPixelY6 = sTwipsPerPixelY * 6
   sTwipsPerPixelY32 = sTwipsPerPixelY * 32
   
   GetWellData
   GetFormationData
   GetCasingData
   GetPlugData
   GetTargetData
   
   GetLoggingData
   GetCoringData
   GetCuttingsData
   GetGasData
   GetBitRunData
   GetDeviationData 'ARS-20130405
   GetLWDData
   GetMudData
   
   GetLessonData
   GetLithoData 'ARS-20130411
   GetFTIRData 'ARS-20140514
   
   DetermineDepthScale
   
   
   'Draw well sketch
   
   'picWellGraphic.ScaleHeight = dTD
   'picWellGraphic.ScaleWidth = 1000
   
'sglFactorY = dTD / picWellGraphic.ScaleHeight
'sglFactorY = dTD / picWellGraphic.ScaleHeight
'   sldX.Value = 100
'   sldY.Value = 100

'Dim lCnt As Long
'Dim bSelectWellLoaded As Boolean

   'bSelectWellLoaded = False
   '
   'For lCnt = 0 To Forms.Count - 1
   '   If Forms(lCnt).Name = "frmSelectWell" Then
   '      bSelectWellLoaded = True
   '      Exit For
   '   End If
   'Next lCnt
   'If Not bSelectWellLoaded Then
   If Not IsFormLoaded("frmSelectWell") Then
      Me.Move 0, 0, mdiGeois.ScaleWidth, mdiGeois.ScaleHeight
   Else
      frmSelectWell.Move 0, 0
      Me.Move frmSelectWell.Width, 0, mdiGeois.ScaleWidth - frmSelectWell.Width, mdiGeois.ScaleHeight
   End If

   mdiGeois.mnuReportWellSketch.Enabled = True

exit_sub:
   tbrSketch.Visible = True
   Screen.MousePointer = vbDefault
   Exit Sub
 
err_handler:
   If Err = -2147467259 Then
      RWEB_Close 'cn = Nothing
      RWEB_Open
      Resume Next
   ElseIf Err <> 0 Then ' another error
      ThisModule = Me.Name & ".FormLoad"
      LogError Err.Number, Err.Description, ThisModule
      Resume exit_sub
      Resume Next
   End If


End Sub


Public Sub DetermineDepthScale()
Dim oCasing As CCasing
Dim oLogSuite As CLoggingSuite
Dim oLWD As CLWD
Dim oCoring As CCoring
Dim oCutting As CCutting
Dim oGas As CGas
Dim oFormation As CFormation
Dim oPlug As CPlug
Dim oTarget As CTarget
Dim oBit As CBit
Dim oSidetrack As CSidetrack

   'Check Max Depth value
   '======================
   sngMaxY = dTD
   'If dPostDrillTD > sngMaxY Then
   If dPostDrillTD <> 0 Then
      sngMaxY = dPostDrillTD
   End If
   
   'Check Sidetracks
   If oSketch.Sidetracks.Count > 0 Then
      For Each oSidetrack In oSketch.Sidetracks
         With oSidetrack
            If .KickOffDepth > sngMaxY Then
               sngMaxY = .KickOffDepth
            End If
            If .ParentHoleID <> Current.Well.HoleID Then
               If .DrillerMD > sngMaxY Then
                  sngMaxY = .DrillerMD
               End If
            End If
         End With
      Next
   End If
   
   'Check Casing
   If oSketch.Casings.Count > 0 Then
      For Each oCasing In oSketch.Casings
         With oCasing
            If oSketch.UseMeasureDepth Then
               If .HoleDepth > sngMaxY Then
                  sngMaxY = .HoleDepth
               End If
               If .Shoe > sngMaxY Then
                  sngMaxY = .Shoe
               End If
            Else
               If .HoleDepthTVDRT > sngMaxY Then
                  sngMaxY = .HoleDepthTVDRT
               End If
               If .ShoeDepthTVDRT > sngMaxY Then
                  sngMaxY = .ShoeDepthTVDRT
               End If
            End If
         End With
      Next
   End If
   
   'Check LoggingData
   If oSketch.LogSuites.Count > 0 Then
      For Each oLogSuite In oSketch.LogSuites
         With oLogSuite
            If .MaxDepth > sngMaxY Then
               sngMaxY = .MaxDepth
            End If
         End With
      Next
   End If
   
      'Check LWD data
   Dim MaxDepth As Double
   If Not (oSketch.LWDs Is Nothing) Then
      If oSketch.LWDs.Count > 0 Then
         For Each oLWD In oSketch.LWDs
            MaxDepth = GetLWDAcquisitionInterval(SqlChar(oLWD.LWDID))(1)
            If MaxDepth > sngMaxY Then
                sngMaxY = MaxDepth
            End If
            
         Next
      End If
   End If
   
   'Check CoringData
   If oSketch.Corings.Count > 0 Then
      For Each oCoring In oSketch.Corings
         With oCoring
            If .MaxDepth > sngMaxY Then
               sngMaxY = .MaxDepth
            End If
         End With
      Next
   End If
   
   'Check CuttingsData
   'If mcolCuttings.Count > 0 Then
   '   For Each oCutting In mcolCuttings
   '      With oCutting
   '         If .IntervalBottomDepth > sngMaxY Then
   '            sngMaxY = .IntervalBottomDepth
   '         End If
   '      End With
   '   Next
   'End If
   
   'Check GasData
   If oSketch.Gases.Count > 0 Then
      For Each oGas In oSketch.Gases
         With oGas
            If .GasBottomDepth > sngMaxY Then
               sngMaxY = .GasBottomDepth
            End If
         End With
      Next
   End If
   
   'Check FormationData
   If oSketch.Formations.Count > 0 Then
      For Each oFormation In oSketch.Formations
         With oFormation
            'If .ActualPrognosisMD <> -1 Then
            If .ActualPrognosisMD > 0 Then
               If .ActualPrognosisMD > sngMaxY Then
                  sngMaxY = .ActualPrognosisMD
               End If
            Else
               If .DepthPrognosisMD > sngMaxY Then
                  sngMaxY = .DepthPrognosisMD
               End If
            End If
         End With
      Next
   End If
   
   'Check TargetData
   If oSketch.Targets.Count > 0 Then
      For Each oTarget In oSketch.Targets
         With oTarget
            If .TargetMD > sngMaxY Then
               sngMaxY = .TargetMD
            End If
         End With
      Next
   End If
   
   'Check BitRunData
   If oSketch.Bits.Count > 0 Then
      For Each oBit In oSketch.Bits
         With oBit
            If .DepthOut > sngMaxY Then
               sngMaxY = .DepthOut
            End If
         End With
      Next
   End If
End Sub


Private Sub DrawWellDetails(ByVal picWellGraphic As Object)
Dim sTextSpacer As Single
Dim sngX As Single, sngY As Single
Dim sngDstX As Single, sngDstY As Single
Dim sngBoxX As Single, sngBoxY As Single
Dim sngBoxDstX As Single, sngBoxDstY As Single
   
Dim lSuccess As Long
Dim sTxt As String
Dim MyRect As RECT
   
   sTextSpacer = (Screen.TwipsPerPixelY * 2)
   
   With picWellGraphic
      'sglOffsetWellDetails = picWellGraphic.ScaleWidth - (Screen.TwipsPerPixelX * 305)
      'sglOffsetWellDetails = picWellGraphic.ScaleWidth - (Screen.TwipsPerPixelX * (130 + 8 + 5)) - sglOffsetWellDetailsTextWidth
      sglOffsetWellDetails = picWellGraphic.ScaleWidth - (Screen.TwipsPerPixelX * (8 + 5)) - sglOffsetWellDetailsTextWidth - sglOffsetWellDetailsTitlesWidth
      sngX = sglOffsetWellDetails
      'sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      'sngY = picWellGraphic.ScaleHeight - sglMarginBottom - 1600 - (Screen.TwipsPerPixelY * 10)
      'sngY = sglOffsetY - .TextHeight(sTxt) - (Screen.TwipsPerPixelY * 5)
      sngY = sglOffsetY '+- .TextHeight(sTxt) - (Screen.TwipsPerPixelY * 5)
      On Error Resume Next
      .FontName = "Arial"
      .FontSize = 8
      .FontBold = True
   '   DrawBox picWellGraphic, sngX, sngY, sngX + (Screen.TwipsPerPixelX * (130 + 8) + sglOffsetWellDetailsTextWidth), (sglOffsetY + (.TextHeight("Height") + sTextSpacer) * 13), &HC0C0C0, vbWhite
      'sngDstX = sngX + (Screen.TwipsPerPixelX * (130 + 8) + sglOffsetWellDetailsTextWidth)
      sngDstX = sngX + (Screen.TwipsPerPixelX * 8) + sglOffsetWellDetailsTextWidth + sglOffsetWellDetailsTitlesWidth
      sngDstY = (sglOffsetY + (.TextHeight("Height") + sTextSpacer) * 13)
      
      sngBoxX = sngX
      sngBoxY = sngY
      sngBoxDstX = sngDstX
      sngBoxDstY = sngDstY
      
      picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      
     
      sngX = sglOffsetWellDetails + (Screen.TwipsPerPixelX * 4)
      'sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngY = sngY + (Screen.TwipsPerPixelY * 5)
      
'      picWellGraphic.Font = "Arial"
'      picWellGraphic.FontBold = True
'      picWellGraphic.FontSize = 10
      
      On Error Resume Next
      .FontName = "Arial"
      .FontSize = 10 '12
      .FontBold = True
      
      'sglOffsetWellDetails = sglOffsetX + (sglOffsetWellDetails - sglOffsetX) * sglFactorX
      'sglOffsetWellDetailsText = sglOffsetWellDetails + (130 * Screen.TwipsPerPixelX) 'sglOffsetX + (sglOffsetWellDetails - sglOffsetX) * sglFactorX
      sglOffsetWellDetailsText = sglOffsetWellDetails + sglOffsetWellDetailsTitlesWidth
      
      
      sTxt = "Well Details"
   '   sngX = sglOffsetWellDetails + (sglOffsetWellDetailsText - sglOffsetWellDetails) / 2
      sngX = sglOffsetWellDetails + ((sglOffsetWellDetails + (sglOffsetWellDetailsText - sglOffsetWellDetails) + sglOffsetWellDetailsTextWidth + (Screen.TwipsPerPixelX * 8)) - sglOffsetWellDetails) / 2
      sngX = sngX - .TextWidth(sTxt) / 2
      sngY = sglOffsetY - .TextHeight(sTxt)
      'sngY = sglOffsetY + (Screen.TwipsPerPixelY * 5)
      DrawSimpleText picWellGraphic, sTxt, sngX, sngY
      
      On Error Resume Next
      .FontName = "Arial"
      .FontSize = 8
      
      'Project
      sngY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) + (sTextSpacer * 3)
      .FontBold = True
      'sngY = sglOffsetY + (Screen.TwipsPerPixelY * 5)
      DrawSimpleText picWellGraphic, "Project:", sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.ProjectName
      'DrawSimpleText sTxt, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Well Name
      'sngY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) + (sTextSpacer * 3)
      .FontBold = True
      'sngY = sglOffsetY + (Screen.TwipsPerPixelY * 5)
      sTxt = "Well Name:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.WellName
      'DrawSimpleText sTxt, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Hole
      .FontBold = True
      'sTxt = "Contract Operator:"
      sTxt = "Hole:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = Current.Well.Type  'oSketch.Well.ContractOperator
      'DrawSimpleText sTxt, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Contract Operator
      .FontBold = True
      'sTxt = "Contract Operator:"
      sTxt = "Operator:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.ContractOperator
      'DrawSimpleText sTxt, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Location
      .FontBold = True
      sTxt = "Location:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.Location
      '.BackColor = vbRed
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      'DrawSimpleText oWell.Location, sglOffsetWellDetailsText, sngY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Permit
      .FontBold = True
      sTxt = "Permit:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + (lSuccess) ' * Screen.TwipsPerPixelY)
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.Permit
      'DrawSimpleText oWell.Permit, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Spud Date
      .FontBold = True
      sTxt = "Spud Date:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + (.TextHeight(sTxt) * 1) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      'DrawSimpleText picWellGraphic, Format(oSketch.Well.SpudDate, "dd-MMM-yyyy Hh:Nn AMPM"), sglOffsetWellDetailsText, sngY
      If oSketch.Well.HasSpudDate Then
         DrawSimpleText picWellGraphic, Format(oSketch.Well.SpudDate, "dd-MMM-yyyy Hh:Nn"), sglOffsetWellDetailsText, sngY
      Else
         DrawSimpleText picWellGraphic, "N/A", sglOffsetWellDetailsText, sngY
      End If
      
      'Status
      .FontBold = True
      sTxt = "Status:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.Status
      'DrawSimpleText oWell.Status, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Rig Name
      .FontBold = True
      sTxt = "Rig Name:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + (.TextHeight(sTxt) * 3) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.RigName
      'DrawSimpleText oWell.RigName, sglOffsetWellDetailsText, sngY
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Rig RT
      .FontBold = True
      sTxt = "Rig RT:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      sngDstY = sngY + .TextHeight(sTxt) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      DrawSimpleText picWellGraphic, Format$(dAirGap, "0.00") & " " & cu.Label("Well_Table", "Rig_RT_Above_Datum"), sglOffsetWellDetailsText, sngY
      
      'Latitude
      .FontBold = True
      sTxt = "Latitude:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      sngDstY = sngY + .TextHeight(sTxt) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      'sTxt = Format(oSketch.Well.LatDeg, "0") & " " & Chr(176) & " " & Format(oSketch.Well.LatMin, " 0") & " ' " & Format(oSketch.Well.LatSec, " 0.0")
      sTxt = ""
      If Not IsNull(oSketch.Well.LatDeg) Then
          sTxt = Format(Abs(oSketch.Well.LatDeg), "000")
      End If
      sTxt = sTxt & Chr(176) & " " & Format(oSketch.Well.LatMin, "00") & "' " & Format(oSketch.Well.LatSec, "00.000")
      If Not IsNull(oSketch.Well.LatDeg) Then
          If oSketch.Well.LatDeg < 0 Then
              sTxt = sTxt & " South"
          Else
              sTxt = sTxt & " North"
          End If
      End If
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetailsText, sngY
      
      'Longitude
      .FontBold = True
      sTxt = "Longitude:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      sngDstY = sngY + .TextHeight(sTxt) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      'sTxt = Format(oSketch.Well.LongDeg, "0") & " " & Chr(176) & " " & Format(oSketch.Well.LongMin, " 0") & " ' " & Format(oSketch.Well.LongSec, " 0.0")
      sTxt = ""
      If Not IsNull(oSketch.Well.LongDeg) Then
          sTxt = Format(Abs(oSketch.Well.LongDeg), "000")
      End If
      sTxt = sTxt & Chr(176) & " " & Format(oSketch.Well.LongMin, "00") & "' " & Format(oSketch.Well.LongSec, "00.000")
      If Not IsNull(oSketch.Well.LongDeg) Then
          If oSketch.Well.LongDeg < 0 Then
              sTxt = sTxt & " West"
          Else
              sTxt = sTxt & " East"
          End If
      End If
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetailsText, sngY
      
      'Easting
      .FontBold = True
      sTxt = "Easting:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) '+ sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      If oSketch.Well.Easting < 0 Then
         sTxt = Format$(Abs(oSketch.Well.Easting), "0.000") & " m West"
      Else
         sTxt = Format$(oSketch.Well.Easting, "0.000") & " m East"
      End If
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetailsText, sngY
      
      'Northing
      .FontBold = True
      sTxt = "Northing:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      sngDstY = sngY + .TextHeight(sTxt) + sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
'      sTxt = ""
'      If Not IsNull(oSketch.Well.Northing) Then
'          sTxt = Format(Abs(oSketch.Well.Northing), "0.00") & " m"
'          If oSketch.Well.Northing < 0 Then
'              sTxt = sTxt & " South"
'          Else
'              sTxt = sTxt & " North"
'          End If
'      End If
      If oSketch.Well.Northing < 0 Then
         sTxt = Format$(Abs(oSketch.Well.Northing), "0.000") & " m South"
      Else
         sTxt = Format$(oSketch.Well.Northing, "0.000") & " m North"
      End If
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetailsText, sngY
      
      'UTM Zone
      .FontBold = True
      sTxt = "UTM Zone:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) '+ sTextSpacer
      picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.UTMZone
      DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetailsText, sngY
      
      'Ellipsoid/Spheroid
      .FontBold = True
      sTxt = "Spheroid:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      
      .FontBold = False
      sTxt = oSketch.Well.Ellipsoid
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
         'Draw Ellipsoid/Spheroid again to set background properly
         .FontBold = True
         sTxt = "Spheroid:"
         sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) + lSuccess '+ sTextSpacer
         picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
         DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
         
         .FontBold = False
         sTxt = oSketch.Well.Ellipsoid
         lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
         lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
         If lSuccess < 0 Then lSuccess = 0
         If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'Geodetic Datum
      .FontBold = True
      sTxt = "Geod Datum:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer
      
      .FontBold = False
      sTxt = oSketch.Well.GeodeticDatum
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
         'Draw Geodetic Datum again to set background properly
         .FontBold = True
         sTxt = "Geod Datum:"
         sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) + lSuccess '+ sTextSpacer
         picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
         DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
         
         .FontBold = False
         sTxt = oSketch.Well.GeodeticDatum
         lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
         lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
         If lSuccess < 0 Then lSuccess = 0
         If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      'AFE Cost Code
      .FontBold = True
      sTxt = "AFE Code:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      'sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) '+ sTextSpacer
      'picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      'DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.AFECostCode
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
         
         'Draw AFE Cost Code again to set background properly
         .FontBold = True
         sTxt = "AFE Code:"
         sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) + lSuccess '+ sTextSpacer
         picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
         DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
         
         .FontBold = False
         sTxt = oSketch.Well.AFECostCode
         lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
         lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
         If lSuccess < 0 Then lSuccess = 0
         If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      
      'User Set
      .FontBold = True
      sTxt = "Fm Tops:"
      sngY = sngY + .TextHeight(sTxt) + sTextSpacer + lSuccess
      'sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) '+ sTextSpacer
      'picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
      'DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
      
      .FontBold = False
      sTxt = oSketch.Well.UserSet
      MyRect.Left = (sglOffsetWellDetailsText) / Screen.TwipsPerPixelX
      MyRect.Right = (sglOffsetWellDetailsText + sglOffsetWellDetailsTextWidth) / Screen.TwipsPerPixelX
      MyRect.Top = sngY / Screen.TwipsPerPixelY
      MyRect.Bottom = (sngY + (.TextHeight(sTxt) * 3)) / Screen.TwipsPerPixelY
      lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
      lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
      If lSuccess < 0 Then lSuccess = 0
      If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
         
         'Draw User Set again to set background properly
         .FontBold = True
         sTxt = "Fm Tops:"
         sngDstY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5) + lSuccess '+ sTextSpacer
         picWellGraphic.Line (sngBoxX, sngY)-(sngBoxDstX, sngDstY), oSketch.WellDetailsBackColor, BF
         DrawSimpleText picWellGraphic, sTxt, sglOffsetWellDetails + (Screen.TwipsPerPixelX * 10), sngY
         
         .FontBold = False
         sTxt = oSketch.Well.UserSet
         lSuccess = DrawTextEx(picWellGraphic.hDC, sTxt, Len(sTxt), MyRect, DT_WORDBREAK Or DT_WORD_ELLIPSIS Or DT_END_ELLIPSIS Or DT_MODIFYSTRING, 0)
         lSuccess = lSuccess * Screen.TwipsPerPixelY - (.TextHeight(sTxt))
         If lSuccess < 0 Then lSuccess = 0
         If lSuccess > (.TextHeight(sTxt) * 2) Then lSuccess = (.TextHeight(sTxt) * 2)
      
      
      sngY = sngY + .TextHeight(sTxt) + (Screen.TwipsPerPixelY * 5)
      sngBoxDstY = sngY
      
      'Show box border
      picWellGraphic.FillStyle = vbFSTransparent
      picWellGraphic.Line (sngBoxX, sngBoxY)-(sngBoxDstX, sngBoxDstY), oSketch.WellDetailsBorderColor, B
   End With
   
End Sub


Private Sub DrawLegend(ByVal picWellGraphic As Object)
Dim sngX As Single, sngY As Single

On Error GoTo err_handler

   With picWellGraphic
      sngX = sglOffsetWellDetails
      'sngY = picWellGraphic.ScaleHeight - sglMarginBottom - 1600 - (Screen.TwipsPerPixelY * 10)
      
      sngY = picWellGraphic.ScaleHeight - sglMarginBottom - (6 * 20 * Screen.TwipsPerPixelY) - (Screen.TwipsPerPixelY * 25) - (Screen.TwipsPerPixelY * 10)
      
      DrawBox picWellGraphic, sngX, sngY, sngX + (Screen.TwipsPerPixelX * 160), (picWellGraphic.ScaleHeight - sglMarginBottom), oSketch.LegendBorderColor, oSketch.LegendBackColor
      
      sngX = sglOffsetWellDetails + (Screen.TwipsPerPixelX * 4)
      sngY = sngY + (Screen.TwipsPerPixelY * 5)
      
      picWellGraphic.Font = "Arial"
      picWellGraphic.FontBold = True
      picWellGraphic.FontSize = 10
      
          
      sngX = sglOffsetWellDetails + ((sglOffsetWellDetails + (Screen.TwipsPerPixelX * 160)) - sglOffsetWellDetails) / 2
      sngX = sngX - .TextWidth("Legend") / 2
      
      DrawSimpleText picWellGraphic, "Legend", sngX, sngY
      
      picWellGraphic.Font = "Arial"
      picWellGraphic.FontBold = False
      picWellGraphic.FontSize = 8 '9
      
      sngX = sglOffsetWellDetails + (Screen.TwipsPerPixelX * 12)
      
      sngY = sngY + (Screen.TwipsPerPixelY * 25)
      On Error Resume Next
      mdiGeois.imlLessonFlag.ListImages(1).Draw .hDC, sngX, sngY, imlTransparent
      On Error GoTo err_handler
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Critical Lesson", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
      sngY = sngY + (Screen.TwipsPerPixelY * 20)
      On Error Resume Next
      mdiGeois.imlLessonFlag.ListImages(2).Draw .hDC, sngX, sngY, imlTransparent
      On Error GoTo err_handler
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Serious Lesson", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
      sngY = sngY + (Screen.TwipsPerPixelY * 20)
      On Error Resume Next
      mdiGeois.imlLessonFlag.ListImages(3).Draw .hDC, sngX, sngY, imlTransparent
      On Error GoTo err_handler
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Minor Lesson", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
      sngY = sngY + (Screen.TwipsPerPixelY * 20)
      On Error Resume Next
      mdiGeois.imlLessonFlag.ListImages(4).Draw .hDC, sngX, sngY, imlTransparent
      On Error GoTo err_handler
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Suggestion", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
      sngY = sngY + (Screen.TwipsPerPixelY * 20)
      .FillStyle = vbFSTransparent
      .DrawStyle = vbSolid
      picWellGraphic.Circle (sngX + (6 * Screen.TwipsPerPixelX), sngY + (4 * Screen.TwipsPerPixelY)), (4 * Screen.TwipsPerPixelX), oSketch.TargetColor
      .FillStyle = vbFSSolid
      .fillColor = oSketch.TargetColor
      .DrawStyle = vbSolid
      picWellGraphic.Circle (sngX + (6 * Screen.TwipsPerPixelX), sngY + (4 * Screen.TwipsPerPixelY)), (1 * Screen.TwipsPerPixelX), oSketch.TargetColor
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Well Target", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
      sngY = sngY + (Screen.TwipsPerPixelY * 20)
      On Error Resume Next
      mdiGeois.imlLessonFlag.ListImages("SidetrackStart").Draw .hDC, sngX + (2 * Screen.TwipsPerPixelX), sngY, imlTransparent
      On Error GoTo err_handler
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Sidetrack", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
      sngY = sngY + (Screen.TwipsPerPixelY * 20)
      On Error Resume Next
      mdiGeois.imlLessonFlag.ListImages("SidetrackJoinsMain").Draw .hDC, sngX + (2 * Screen.TwipsPerPixelX), sngY, imlTransparent
      On Error GoTo err_handler
      sngY = sngY - (Screen.TwipsPerPixelY * 3)
      DrawSimpleText picWellGraphic, "Sidetrack Join Parent", sngX + (Screen.TwipsPerPixelX * 20), sngY
      
   End With

exit_sub:
   Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DrawLegend()"
    Resume exit_sub
Resume
End Sub


Public Sub DrawSketch(ByVal picWellGraphic As Object)

Const isUseSeparatedDrawing As Boolean = True

Dim Y As Long, i As Long, X As Double
Dim Casingwidths As Integer
   'Dim picDatum As Double
Dim oCasing As CCasing
   'Dim oLogSuite As CLoggingSuite
   'Dim oCoring As CCoring
   'Dim oCutting As CCutting
   'Dim oGas As CGas
'Dim oFormation As CFormation
'Dim oLesson As CLesson
Dim oPlug As CPlug
Dim oTarget As CTarget
'Dim oBit As CBit
'Dim oFluro As CFluro
Dim oSidetrack As CSidetrack
'Dim oLWD As CLWD
'Dim oMud As CMud

Dim nCasings As Integer
Dim iCasing As Integer
'Dim iLogSuite As Integer
'Dim iBitRun As Integer
'Dim iLWDRun As Integer
'Dim iCoring As Integer
Dim sPlatformRight As Single
Dim sPlatformLeft As Single
'Dim sCasingLeft As Single
Dim sRigTitleTop As Single

Dim sngX As Single
Dim sngY As Single
Dim sngDstX As Single
Dim sngDstY As Single

Dim sngTemp As Single

Dim hPrintDC As Long
Dim Font As LOGFONT
Dim hFont As Long
Dim prevFont As Long
Dim ret As Long

Dim sTxt As String
Dim sSeaLevel As Single
Dim sSeaBed As Single
Dim sSeaGroundLevel As Single

Dim bFoundGasInCore As Boolean

Dim lOldForeColor As Long

Dim sX As Single, sY As Single
Dim sFIT As String

'Dim xCor As Single
'Dim yCor As Single
Dim lVar As Long
'Dim TimeStart As Long
'Dim TimeEnd As Long
Dim dblAxisStep As Double

    If oSketch Is Nothing Then
        Exit Sub
    End If

   FreezeApp True
   
   'TimeStart = GetTickCount

   'If StrComp(picWellGraphic.Name, "picsketch", vbTextCompare) = 0 Then
   '   picWellGraphic.AutoRedraw = False
   'End If
   
   On Error GoTo err_handler
   'Resize the forms controls

   picSketch.Height = picView.ScaleHeight * sZoomFactor
   
   Call VScrollView_Change

   

   On Error Resume Next
   picWellGraphic.FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      picWellGraphic.FontName = "Arial"
   End If
   On Error GoTo err_handler
   
   picWellGraphic.FontSize = 10
   picWellGraphic.FontBold = True
   
   sglOffsetX = 500 + picWellGraphic.TextHeight("DepthMD")
   sglOffsetY = sTwipsPerPixelY * 55 '20
   sglMarginBottom = sTwipsPerPixelY * 12


   'Work out Section X-Scale Offsets
   '=================================

   sPlatformLeft = sglOffsetX + (sTwipsPerPixelX * 80) '100)
   'sngX = (122 + 6) * 15 + 495 + (((nCasings - iCasing) * 8) + (iCasing - 1) * 4) * Screen.TwipsPerPixelX + Screen.TwipsPerPixelX * 4
   sPlatformRight = sPlatformLeft + (20 * sTwipsPerPixelX) 'Rig
   sPlatformRight = sPlatformRight + (sTwipsPerPixelX2)  'Riser
   sPlatformRight = sPlatformRight + (sTwipsPerPixelX6)  'Shoe
   sPlatformRight = sPlatformRight + (sTwipsPerPixelX * 30)  'Gap -450
   'sPlatformRight = sPlatformRight + (((mcolCasings.Count - 1) * 8) + ((mcolCasings.Count - 1) * 8) * Screen.TwipsPerPixelX)
   'sPlatformRight = sPlatformRight + (((oSketch.Casings.Count - 1) * 14) + ((oSketch.Casings.Count - 1) * 14) * Screen.TwipsPerPixelX)
   sPlatformRight = sPlatformRight + (((oSketch.Casings.Count - 1) * 14) * sTwipsPerPixelX) + sTwipsPerPixelX * (4 + 3)
   sPlatformRight = sPlatformRight + sTwipsPerPixelX4
   sPlatformRight = sPlatformRight + (sTwipsPerPixelX6)  'Shoe
   sPlatformRight = sPlatformRight + (sTwipsPerPixelX2)  'Riser
   sPlatformRight = sPlatformRight + (20 * sTwipsPerPixelX) 'Rig
   
   sCasingLeft = sPlatformLeft + ((20 + 2 + 6) * sTwipsPerPixelX) '+Rig+Riser+Shoe
   
   sglOffsetTarget = sglOffsetX + (15 * sTwipsPerPixelX)
   sglOffsetWellSketch = sPlatformLeft 'sglOffsetX + (100 * Screen.TwipsPerPixelX)
   sglOffsetCasingDepth = sPlatformRight - (sTwipsPerPixelX * 20) '+ (STwipsPerPixelX5) 'sglOffsetX + (250 * Screen.TwipsPerPixelX)
   sglOffsetHoleDepth = sPlatformLeft + (sTwipsPerPixelX * 20) 'sglOffsetX + 5 * 15
   
   sglOffsetColumnData = ((sglOffsetCasingDepth + 2300) \ sTwipsPerPixelX + 1) * sTwipsPerPixelX
   sglOffsetFormationRight = sglOffsetColumnData
   
    'ARS-20130411
   sglOffsetLithology = sglOffsetColumnData
   
   If bIsVersion5_15 Then
      sglOffsetFTIR = sglOffsetLithology + sTwipsPerPixelX32
   Else
      sglOffsetFTIR = sglOffsetLithology  'no FTIR log
   End If
   
   If bIsVersion5_14 And Not HIDE_QLITH_LOG Then
      sglOffsetBitRun = sglOffsetFTIR + sTwipsPerPixelX32
   Else
      sglOffsetBitRun = sglOffsetFTIR
   End If
   

    'Calculate Left Position of Deviation Log
   lBitColumns = 1
   For lVar = 2 To oSketch.Bits.Count
      If oSketch.Bits(lVar).DepthIn < oSketch.Bits(lVar - 1).DepthOut Then
         lBitColumns = lBitColumns + 1
      End If
   Next
   'lBitColumns = 5
   
'   'If oSketch.Bits.Count > 3 Then
'   If lBitColumns > 1 Then
'      'sglOffsetLogging = sglOffsetBitRun + ((oSketch.Bits.Count + 1) * 8) * Screen.TwipsPerPixelX
'      'sglOffsetLogging = sglOffsetBitRun + ((lBitColumns + 1) * (8 + 4)) * sTwipsPerPixelX
'      'sglOffsetLogging = sglOffsetBitRun + ((lBitColumns + 0) * (8 + 0)) * sTwipsPerPixelX + sTwipsPerPixelX4 + sTwipsPerPixelX4
'      'sglOffsetLogging = sglOffsetBitRun + (lBitColumns * sTwipsPerPixelX8) + sTwipsPerPixelX8
      sglOffsetDeviation = sglOffsetBitRun + (lBitColumns * sTwipsPerPixelX8) + sTwipsPerPixelX8
'   Else
'      'sglOffsetLogging = sglOffsetBitRun + ((4) * 8) * Screen.TwipsPerPixelX
'      'sglOffsetLogging = sglOffsetBitRun + ((2) * (8 + 4)) * sTwipsPerPixelX
'      'sglOffsetLogging = sglOffsetBitRun + ((1) * (8 + 0)) * sTwipsPerPixelX + sTwipsPerPixelX4 + sTwipsPerPixelX4
'      'sglOffsetLogging = sglOffsetBitRun + (1 * sTwipsPerPixelX8) + sTwipsPerPixelX8
'      sglOffsetDeviation = sglOffsetBitRun + (1 * sTwipsPerPixelX8) + sTwipsPerPixelX8
'   End If
  
    'Calculate Left Position of Wireline Logging Log
    If bIsVersion5_14 Then
      sglOffsetLogging = sglOffsetDeviation + (sTwipsPerPixelX32)
    Else
      sglOffsetLogging = sglOffsetDeviation
    End If
  
   If oSketch.LogSuites.Count > 1 Then
      'sglOffsetLWD = sglOffsetLogging + ((oSketch.LogSuites.Count + 1) * 8) * sTwipsPerPixelX
      sglOffsetLWD = sglOffsetLogging + (oSketch.LogSuites.Count * sTwipsPerPixelX8) + sTwipsPerPixelX8
   Else
      'sglOffsetLWD = sglOffsetLogging + ((4) * 8) * sTwipsPerPixelX
      'sglOffsetLWD = sglOffsetLogging + (3 * sTwipsPerPixelX8) + sTwipsPerPixelX8
      sglOffsetLWD = sglOffsetLogging + (1 * sTwipsPerPixelX8) + sTwipsPerPixelX8
   End If

'   sglOffsetCoring = sglOffsetLWD + ((4) * 8) * Screen.TwipsPerPixelX
   If oSketch.LWDs.Count > 1 Then
      'sglOffsetCoring = sglOffsetLWD + ((oSketch.LWDs.Count + 1) * 8) * sTwipsPerPixelX
      sglOffsetCoring = sglOffsetLWD + (oSketch.LWDs.Count * sTwipsPerPixelX8) + sTwipsPerPixelX8
   Else
      'sglOffsetCoring = sglOffsetLWD + ((4) * 8) * sTwipsPerPixelX
      'sglOffsetCoring = sglOffsetLWD + (3 * sTwipsPerPixelX8) + sTwipsPerPixelX8
      sglOffsetCoring = sglOffsetLWD + (1 * sTwipsPerPixelX8) + sTwipsPerPixelX8
   End If
   
   'sglOffsetSurvey = sglOffsetCoring + (32 * Screen.TwipsPerPixelX)
   sglOffsetCuttings = sglOffsetCoring + (sTwipsPerPixelX32)
   'sglOffsetMud = sglOffsetCuttings + (32 * Screen.TwipsPerPixelX)
   sglOffsetColumnDataRight = sglOffsetCuttings + (sTwipsPerPixelX32)
   
   If bShowGas Then
      sglOffsetGas = sglOffsetColumnDataRight 'sglOffsetCuttings + (32 * Screen.TwipsPerPixelX)
      sglOffsetColumnDataRight = sglOffsetGas + (sTwipsPerPixelX32)
   End If
   
   If bShowMLGas Then
      sglOffsetMLGas = sglOffsetColumnDataRight ' + (32 * Screen.TwipsPerPixelX)
      sglOffsetColumnDataRight = sglOffsetMLGas + (sTwipsPerPixelX32)
   End If
   
   sglOffsetFluroShows = sglOffsetColumnDataRight ' + (32 * Screen.TwipsPerPixelX)
   sglOffsetColumnDataRight = sglOffsetFluroShows + (sTwipsPerPixelX32)
   
   If bShowSurvey Then
      sglOffsetSurvey = sglOffsetColumnDataRight ' + (32 * Screen.TwipsPerPixelX)
      sglOffsetColumnDataRight = sglOffsetSurvey + (sTwipsPerPixelX32)
   End If
   
   If bShowMud Then
      sglOffsetMud = sglOffsetColumnDataRight ' + (32 * Screen.TwipsPerPixelX)
      sglOffsetColumnDataRight = sglOffsetMud + (sTwipsPerPixelX32)
   End If
   
   'sglOffsetColumnDataRight = sglOffsetMud + (32 * Screen.TwipsPerPixelX)
   
   sglOffsetWellDetails = sglOffsetColumnDataRight + (sTwipsPerPixelX5)
   'sglOffsetWellDetailsText = sglOffsetWellDetails + (130 * Screen.TwipsPerPixelX)
   sglOffsetWellDetailsText = sglOffsetWellDetails + (80 * sTwipsPerPixelX)
   sglOffsetWellDetailsTitlesWidth = 90 * sTwipsPerPixelX
   'sglOffsetWellDetailsTextWidth = 162 * Screen.TwipsPerPixelX
   sglOffsetWellDetailsTextWidth = 120 * sTwipsPerPixelX
   'sglOffsetWellDetailsTextWidth = 50 * Screen.TwipsPerPixelX


If sngMaxY <> 0 Then
   sglFactorY = (picWellGraphic.ScaleHeight - sglOffsetY - sglMarginBottom) / sngMaxY
Else
   sglFactorY = 1
End If

'If sngMaxY <> 0 Then
   sglTemp = picWellGraphic.ScaleWidth - sglOffsetX - sglMarginRight  '- (310 * Screen.TwipsPerPixelX)
   'sglTemp = sglTemp - (sglOffsetWellDetailsText - sglOffsetWellDetails + sglOffsetWellDetailsTextWidth) - ((8 + 10) * Screen.TwipsPerPixelX)
   sglTemp = sglTemp - (sglOffsetWellDetailsTextWidth + sglOffsetWellDetailsTitlesWidth) - ((8 + 10) * sTwipsPerPixelX)
   sglFactorX = sglTemp / (sglOffsetColumnDataRight - sglOffsetX)
'Else
'   sglFactorY = 1
'End If

'Debug.Print sglFactorY; dTD; picWellGraphic.ScaleHeight

'sglOffsetColumnData = ((sglOffsetCasingDepth + 2300) \ Screen.TwipsPerPixelX + 1) * Screen.TwipsPerPixelX
sglOffsetColumnData = sglOffsetX + (sglOffsetColumnData - sglOffsetX) * sglFactorX
sglOffsetFormationRight = sglOffsetColumnData


With picWellGraphic
   .Cls
   
'   .ScaleHeight = dTD '* ((sldY.Value + 5) / 100)
'   .ScaleWidth = 1000 '* (sldX.Value / 100)
   .CurrentX = 0
   .CurrentY = 0
    On Error Resume Next
   .FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      .FontName = "Arial"
   End If
   On Error GoTo err_handler
   .FontSize = 7
   picDatum = 150
   

   On Error Resume Next
   .FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      .FontName = "Arial"
   End If
   On Error GoTo err_handler
   .FontSize = 10
   .FontBold = True
   
   sglOffsetY = sTwipsPerPixelY * 55 '20
   sglMarginBottom = sTwipsPerPixelY * 12

   sTxt = "Depth (" & cu.Label("Well_Table", "Post_Drill_TD") & " MDRT)"
   sngY = sglOffsetY
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
   sngY = sglOffsetY + ((sngDstY - sglOffsetY) / 2) + (.TextWidth(sTxt) / 2)
   
   DrawClippedText picWellGraphic, (sTwipsPerPixelX6), sngY, 100, 0, True, 0, sTxt

   
   On Error Resume Next
   .FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      .FontName = "Arial"
   End If
   On Error GoTo err_handler
   .FontSize = 8
   .FontBold = False
   
   'Draw depth scales
   picWellGraphic.Line (sglOffsetX, sglOffsetY)-(sglOffsetX, picWellGraphic.ScaleHeight - sglMarginBottom)
   'For y = 0 To dTD Step 500 '.ScaleHeight Step 500
   '    picWellGraphic.Line (5, y * sglFactorY + picDatum)-(15, y * sglFactorY + picDatum)
   '    DoEvents
   'Next y
   
   If sngMaxY <= 100 Then
      dblAxisStep = 10
   ElseIf sngMaxY <= 1000 Then
      dblAxisStep = 100
   ElseIf sngMaxY <= 4000 Then
      dblAxisStep = 500
   Else
      dblAxisStep = 1000
   End If
   
   'Axis ticks
   For Y = 0 To sngMaxY Step (dblAxisStep / 10) '.ScaleHeight Step 100
      If Y Mod (dblAxisStep / 2) Then  'mod 500
       picWellGraphic.Line (sglOffsetX, Y * sglFactorY + sglOffsetY)-(sglOffsetX - (sTwipsPerPixelX4), Y * sglFactorY + sglOffsetY)
      Else
       picWellGraphic.Line (sglOffsetX, Y * sglFactorY + sglOffsetY)-(sglOffsetX - (7 * sTwipsPerPixelX), Y * sglFactorY + sglOffsetY)
      End If
       'DoEvents
   Next Y
   
   'Axis labels
   For Y = 0 To sngMaxY Step dblAxisStep  '100
       'picWellGraphic.Line (5, y + picDatum)-(20, y + picDatum)
       picWellGraphic.Line (sglOffsetX, Y * sglFactorY + sglOffsetY)-(sglOffsetX - (7 * sTwipsPerPixelX), Y * sglFactorY + sglOffsetY)
       'picWellGraphic.Line (5, y * sglFactorY)-(20, y * sglFactorY)
       .CurrentX = sglOffsetX - (8 * sTwipsPerPixelX) - .TextWidth(Str(Y))
       .CurrentY = (Y * sglFactorY + sglOffsetY) - (.TextHeight(Y) / 2)
       '.CurrentY = (y * sglFactorY) - (.TextHeight(y) / 2)
       picWellGraphic.Print Str(Y)
       'DoEvents
   Next Y
   
   DrawFormations picWellGraphic
   
   'Draw rig
   
   
   .fillColor = vbBlack
   .DrawStyle = vbSolid
   
  
   'Draw the well Name and Logo.
    On Error Resume Next
   .FontName = "Arial"
   On Error GoTo err_handler
   .FontBold = True
   .FontSize = 10
   .fillColor = vbBlack
   .DrawStyle = vbSolid
   '.CurrentY = ((picDatum - 50) - (.TextHeight(sRig) / 2))
   .CurrentY = sglOffsetY - .TextHeight(oSketch.Well.RigName)
   sRigTitleTop = .CurrentY
   
   sngX = sPlatformLeft
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   sngDstX = sPlatformRight
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   .CurrentX = (sngX + (sngDstX - sngX) / 2) - (.TextWidth(oSketch.Well.RigName) / 2)
   picWellGraphic.Print oSketch.Well.RigName
   
   
   
   'Show Well Details
   '------------------
   DrawWellDetails picWellGraphic
   
   
   'Hole Size Label
   '================
    On Error Resume Next
   .FontName = "Arial"
   On Error GoTo err_handler
   .FontBold = True
   .FontSize = 8
   
   sngX = sglOffsetHoleDepth
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   
   sTxt = "Hole Size"
   .CurrentY = sRigTitleTop - .TextHeight(sTxt)
   .CurrentX = sngX - .TextWidth(sTxt)
   picWellGraphic.Print sTxt
   
   
   sngX = sglOffsetCasingDepth
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   
   sTxt = "Casing Size"
   .CurrentY = sRigTitleTop - .TextHeight(sTxt)
   .CurrentX = sngX
   picWellGraphic.Print sTxt
   
   
   On Error Resume Next
   .FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      .FontName = "Arial"
   End If
    On Error GoTo err_handler
   .FontSize = 7.5 '8
   .FontBold = False
   
   
   'Draw Rig
   '=========
   .FillStyle = vbFSSolid
   .fillColor = oSketch.RigColor        'vbBlue
   lOldForeColor = .ForeColor
   .ForeColor = oSketch.RigBorderColor  'vbblack
   
   If oSketch.Well.OffShore Then
      sngX = sglOffsetX + (sPlatformLeft - sglOffsetX) * sglFactorX
      sngDstX = sglOffsetX + (sPlatformRight - sglOffsetX) * sglFactorX
      picWellGraphic.Line (sngX, sglOffsetY)-(sngDstX, (dAirGap * 0.5) * sglFactorY + sglOffsetY), , B 'F
      
      sngX = sglOffsetX + (sPlatformLeft - sglOffsetX) * sglFactorX
      sngDstX = sglOffsetX + (sPlatformLeft + (20 * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
      picWellGraphic.Line (sngX, (dAirGap * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, (dAirGap * sglFactorY + sglOffsetY + 20)), , B
      picWellGraphic.Line (sngX + (sTwipsPerPixelX), (dAirGap * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, (dAirGap * 0.5) * sglFactorY + sglOffsetY), oSketch.RigColor ' , B
      
      sngX = sglOffsetX + (sPlatformRight - (20 * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
      sngDstX = sglOffsetX + (sPlatformRight - sglOffsetX) * sglFactorX
      picWellGraphic.Line (sngX, (dAirGap * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, (dAirGap * sglFactorY + sglOffsetY + 20)), , B
      picWellGraphic.Line (sngX + (sTwipsPerPixelX), (dAirGap * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, (dAirGap * 0.5) * sglFactorY + sglOffsetY), oSketch.RigColor ' , B
   Else
      sngX = sglOffsetX + (sPlatformLeft - sglOffsetX) * sglFactorX
      sngDstX = sglOffsetX + (sPlatformRight - sglOffsetX) * sglFactorX
      picWellGraphic.Line (sngX, sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY), , B 'F
'
      sngX = sglOffsetX + (sPlatformLeft - sglOffsetX) * sglFactorX
      sngDstX = sglOffsetX + (sPlatformLeft + (20 * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
      'picWellGraphic.Line (sngX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * sglFactorY + sglOffsetY + 20)), , B
      picWellGraphic.Line (sngX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * sglFactorY + sglOffsetY)), , B
      picWellGraphic.Line (sngX + (sTwipsPerPixelX), ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY), oSketch.RigColor ' , B
'
      sngX = sglOffsetX + (sPlatformRight - (20 * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
      sngDstX = sglOffsetX + (sPlatformRight - sglOffsetX) * sglFactorX
      'picWellGraphic.Line (sngX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * sglFactorY + sglOffsetY + 20)), , B
      picWellGraphic.Line (sngX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * sglFactorY + sglOffsetY)), , B
      picWellGraphic.Line (sngX + (sTwipsPerPixelX), ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY)-(sngDstX, ((dAirGap - dWaterDepth) * 0.5) * sglFactorY + sglOffsetY), oSketch.RigColor ' , B
   End If
   
   .ForeColor = lOldForeColor
   
   
   'Draw Sea Level Lines
   '=====================
   .fillColor = vbBlack
   .DrawStyle = vbDot
   'picWellGraphic.Line (sglOffsetX, dAirGap * sglFactorY + sglOffsetY)-(300 * 15, dAirGap * sglFactorY + sglOffsetY)
   sngX = sglOffsetX
   sngDstX = sglOffsetX + (sPlatformRight + (50 * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
   'picWellGraphic.Line (sglOffsetX, dAirGap * sglFactorY + sglOffsetY)-(sPlatformRight + (50 * Screen.TwipsPerPixelX), dAirGap * sglFactorY + sglOffsetY)
   'picWellGraphic.Line (sngX, dAirGap * sglFactorY + sglOffsetY)-(sngDstX, dAirGap * sglFactorY + sglOffsetY)
   sSeaGroundLevel = dAirGap * sglFactorY + sglOffsetY
   'picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngDstX, sSeaGroundLevel)
   '.CurrentX = sngDstX
   '.CurrentY = ((sSeaGroundLevel) - (.TextHeight(dAirGap) / 2))
   If oSketch.Well.OffShore Then
      sSeaGroundLevel = dAirGap * sglFactorY + sglOffsetY
      picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngDstX, sSeaGroundLevel)
      .CurrentX = sngDstX
      .CurrentY = ((sSeaGroundLevel) - (.TextHeight(dAirGap) / 2))
      picWellGraphic.Print " Sea Level " & Format(dAirGap, "0.0") & " " & cu.Label("Well_Table", "Rig_RT_Above_Datum")
   Else
      sSeaGroundLevel = (dAirGap - dWaterDepth) * sglFactorY + sglOffsetY
      picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngDstX, sSeaGroundLevel)
      .CurrentX = sngDstX
      .CurrentY = ((sSeaGroundLevel) - (.TextHeight(dAirGap) / 2))
      'picWellGraphic.Print " Ground Level " & Format(dAirGap, "0.0") & " " & cu.Label("Well_Table", "Rig_RT_Above_Datum")
      picWellGraphic.Print " Ground Level " & Format(dAirGap - dWaterDepth, "0.0") & " " & cu.Label("Well_Table", "Rig_RT_Above_Datum")
   End If
   
   'Draw SeaBed Lines
   '==================
   sngX = sglOffsetX
   sngDstX = sglOffsetX + (sPlatformRight + (50 * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
   'picWellGraphic.Line (sglOffsetX, sSeaBed)-(sPlatformRight + (50 * Screen.TwipsPerPixelX), sSeaBed)
   If oSketch.Well.OffShore Then
      sSeaBed = (dWaterDepth + dAirGap) * sglFactorY + sglOffsetY
      picWellGraphic.Line (sngX, sSeaBed)-(sngDstX, sSeaBed)
      .CurrentX = sngDstX
      .CurrentY = sSeaBed - (.TextHeight(dWaterDepth) / 2)
      picWellGraphic.Print " Seabed " & Format((dWaterDepth + dAirGap), "0.0") & " " & cu.Label("Well_Table", "Water_Depth")
   Else
      sSeaBed = (dAirGap) * sglFactorY + sglOffsetY
      picWellGraphic.Line (sngX, sSeaBed)-(sngDstX, sSeaBed)
      .CurrentX = sngDstX
      .CurrentY = sSeaBed - (.TextHeight(dWaterDepth) / 2)
      'picWellGraphic.Print " Datum " & Format((dWaterDepth + dAirGap), "0.0") & " " & cu.Label("Well_Table", "Water_Depth")
      picWellGraphic.Print " Datum " & Format(dAirGap, "0.0") & " " & cu.Label("Well_Table", "Water_Depth")
   End If
   .DrawStyle = vbSolid
   
   Casingwidths = 60
   X = 0.1
   
   'Draw the Riser
   '===============
   sngX = sglOffsetX + (sPlatformLeft + ((20 + 2) * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
   sngDstX = sglOffsetX + (sPlatformRight - ((20 + 2) * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
   If oSketch.Well.OffShore Then
      'picWellGraphic.Line (sPlatformLeft + (20 + 2) * 15, sglOffsetY)-(sPlatformLeft + (20 + 2) * 15, sSeaBed)
      picWellGraphic.Line (sngX, sglOffsetY)-(sngX, sSeaBed)
      'picWellGraphic.Line (sPlatformRight - ((20 + 2) * 15), sglOffsetY)-(sPlatformRight - ((20 + 2) * 15), sSeaBed)
      picWellGraphic.Line (sngDstX, sglOffsetY)-(sngDstX, sSeaBed)
   Else
      picWellGraphic.Line (sngX, sglOffsetY)-(sngX, sSeaGroundLevel)
      picWellGraphic.Line (sngDstX, sglOffsetY)-(sngDstX, sSeaGroundLevel)
   End If
   
   
   'Draw the Casing
   '================
   
   'draw the left outer side followed by the right outer side
   iCasing = 0
   nCasings = oSketch.Casings.Count

Dim sngTopHole As Single
Dim sngBottomHole As Single
Dim sngBottomCasing As Single

'      sSeaGroundLevel = (dAirGap - dWaterDepth) * sglFactorY + sglOffsetY
'      sSeaBed = (dWaterDepth + dAirGap) * sglFactorY + sglOffsetY

   If oSketch.Well.OffShore Then
      sngTopHole = sSeaBed
   Else
      sngTopHole = sSeaGroundLevel
   End If
   
   For Each oCasing In oSketch.Casings
      iCasing = iCasing + 1
      
      
      'sngX = sglOffsetX + (122 + 6) * 15 + ((iCasing - 1) * 4) * Screen.TwipsPerPixelX
      sngX = sCasingLeft + ((iCasing - 1) * 4) * sTwipsPerPixelX
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
      
      oCasing.X = sngX
      'oCasing.y = sSeaBed
      If oCasing.TopDepth <> 0 Then
         If Not oSketch.UseMeasureDepth Then
            oCasing.Y = sglOffsetY + oCasing.TopDepthTVDRT * sglFactorY
         Else
            oCasing.Y = sglOffsetY + oCasing.TopDepth * sglFactorY
         End If
      Else
         If oSketch.Well.OffShore Then
            oCasing.Y = sSeaBed
         Else
            oCasing.Y = sSeaGroundLevel
         End If
      End If
      
      If Not oSketch.UseMeasureDepth Then
         sngBottomHole = sglOffsetY + oCasing.HoleDepthTVDRT * sglFactorY
         sngBottomCasing = CSng(sglOffsetY + oCasing.ShoeDepthTVDRT * sglFactorY)
      Else
         sngBottomHole = sglOffsetY + oCasing.HoleDepth * sglFactorY
         sngBottomCasing = CSng(sglOffsetY + oCasing.Shoe * sglFactorY)
      End If
         
      oCasing.Height = sngBottomCasing - oCasing.Y
      sngTemp = sngBottomHole - oCasing.Y
      If sngTemp > oCasing.Height Then
         oCasing.Height = sngTemp
      End If
         
      'Left side of casing
      sngX = sCasingLeft + ((iCasing - 1) * 7) * sTwipsPerPixelX + (sTwipsPerPixelX5) '2
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
      'picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomCasing)
      'If oSketch.Well.OffShore Then
      '   picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomCasing)
      'Else
      '   picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngX, sngBottomCasing)
      'End If
      picWellGraphic.Line (sngX, oCasing.Y)-(sngX, sngBottomCasing)
      DrawTriangleLeft picWellGraphic, .CurrentX - sTwipsPerPixelX, sngBottomCasing  '.CurrentY
      
      'Right side of casing
      'sngX = sglOffsetX + (122 + 6) * 15 + 450 + (((nCasings - iCasing) * 8) + (iCasing - 1) * 4) * sTwipsPerPixelX + sTwipsPerPixelX * 4
      'sngX = sCasingLeft + 450 + 60 + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
      sngX = sCasingLeft + (30 + 4) * sTwipsPerPixelX + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = ((sngX \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
      'picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomCasing)
      'If oSketch.Well.OffShore Then
      '   picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomCasing)
      'Else
      '   picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngX, sngBottomCasing)
      'End If
      picWellGraphic.Line (sngX, oCasing.Y)-(sngX, sngBottomCasing)
      DrawTriangleRight picWellGraphic, .CurrentX + sTwipsPerPixelX, sngBottomCasing
         
      'Left side of hole
      'sngX = sglOffsetX + (122 + 6) * 15 + ((iCasing - 1) * 4) * sTwipsPerPixelX + sTwipsPerPixelX * 2
      sngX = sCasingLeft + ((iCasing - 1) * 7) * sTwipsPerPixelX
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = ((sngX \ sTwipsPerPixelX) + 0) * sTwipsPerPixelX
      oCasing.X = sngX
      'picWellGraphic.Line (sngX, sngTopHole)-(sngX, sngBottomHole), vbRed
      
'      If oSketch.Well.OffShore Then
'         picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomHole), vbRed
'      Else
'         picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngX, sngBottomHole), vbRed
'      End If

      ''picWellGraphic.Line (sngX, sngTopHole)-(sngX, sngBottomHole), vbRed
      DrawCustomLine picWellGraphic, sngX, sngTopHole, sngX, sngBottomHole, vbRed
      sngDstX = sCasingLeft + ((iCasing - 1) * 7) * sTwipsPerPixelX + (sTwipsPerPixelX5)  '2
      sngDstX = sngDstX + (sTwipsPerPixelX2)    'Add space for Hole
      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      sngDstX = (sngDstX \ sTwipsPerPixelX) * sTwipsPerPixelX
      ''picWellGraphic.Line (sngX, sngBottomHole)-(sngDstX, sngBottomHole), vbRed
      DrawCustomLine picWellGraphic, sngX, sngBottomHole, sngDstX, sngBottomHole, vbRed
      
      
      'Right side of hole
      'sngX = sglOffsetX + (122 + 6) * 15 + 450 + (((nCasings - iCasing) * 8) + (iCasing - 1) * 4) * sTwipsPerPixelX + sTwipsPerPixelX * 2
      'sngX = sCasingLeft + 450 + 60 + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX * (4 + 3)
      sngX = sCasingLeft + (30 + 4) * sTwipsPerPixelX + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX * (4 + 3)
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = ((sngX \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
      'picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomHole), vbRed
'      If oSketch.Well.OffShore Then
'         picWellGraphic.Line (sngX, sSeaBed)-(sngX, sngBottomHole), vbRed
'      Else
'         picWellGraphic.Line (sngX, sSeaGroundLevel)-(sngX, sngBottomHole), vbRed
'      End If
      
      ''picWellGraphic.Line (sngX, sngTopHole)-(sngX, sngBottomHole), vbRed
      DrawCustomLine picWellGraphic, sngX, sngTopHole, sngX, sngBottomHole, vbRed, False
      sngDstX = sngX
      sngX = sCasingLeft + (30 + 4) * sTwipsPerPixelX + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX '+ sTwipsPerPixelX * 2
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = ((sngX \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
      'picWellGraphic.Line (sngX, sngBottomHole)-(sngDstX, sngBottomHole), vbRed
      DrawCustomLine picWellGraphic, sngX, sngBottomHole, sngDstX, sngBottomHole, vbRed, False
      
      oCasing.Width = sngX - oCasing.X
      
      sngTopHole = sngBottomHole
      
      X = X + 0.05
      .fillColor = vbBlack
      .DrawStyle = vbDot
      sngX = sglOffsetCasingDepth
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      .CurrentY = sngBottomCasing '(.CurrentY - (.TextHeight(dWaterDepth) / 2))
      
      picWellGraphic.Line (.CurrentX, .CurrentY)-(sngX, .CurrentY)
      .CurrentY = (.CurrentY - (.TextHeight(dWaterDepth) / 2))
      'picWellGraphic.Print " " & oCasing.CasingString & " set at " & oCasing.Shoe & " MDRT (" & oCasing.ShoeDepthTVDRT & " TVDRT) "
      
      sX = .CurrentX
      sY = .CurrentY
      If Not oSketch.UseMeasureDepth Then
         picWellGraphic.Print " " & oCasing.CasingString & " @ " & Format(oCasing.ShoeDepthTVDRT, "0.0") & " " & cu.Label("Well_Casing_Table", "Shoe_Depth_TVDRT") ' & " TVDRT "
      Else
         picWellGraphic.Print " " & oCasing.CasingString & " @ " & Format(oCasing.Shoe, "0.0") & " " & cu.Label("Well_Casing_Table", "Shoe") ' & " MDRT "
      End If

      If oCasing.IntegrityTest <> 0 And oCasing.IntegrityTestDepth <> 0 Then
         sFIT = Format(oCasing.IntegrityTest, "0.00") & " " & cu.Label("Well_Casing_Table", "Integrity_Test") & " EMW @ "
         sFIT = sFIT & Format(oCasing.IntegrityTestDepth, "0.0 ") & cu.Label("Well_Casing_Table", "Test_Depth") '& " MDRT"
         
         .CurrentX = sX
         .CurrentY = sY + .TextHeight(sFIT)
         picWellGraphic.Print " " & sFIT
      End If
      
      'AS-20151015
      Dim holeSizeText As String
      If mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED Then
         holeSizeText = DoubleToFraction(oCasing.HoleSize) & " " & cu.Label("Well_Casing_Table", "Hole_Size")
      Else
         holeSizeText = oCasing.HoleComments
      End If
      
      If Not oSketch.UseMeasureDepth Then
         sTxt = holeSizeText & " @ " & Format(oCasing.HoleDepthTVDRT, "0.0") & " " & cu.Label("Well_Casing_Table", "Hole_Depth_TVDRT") & " " ' & " TVDRT "
      Else
         sTxt = holeSizeText & " @ " & Format(oCasing.HoleDepth, "0.0") & " " & cu.Label("Well_Casing_Table", "Hole_Depth") & " " ' & " MDRT "
      End If
      
      sngX = sglOffsetHoleDepth
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
     
      .CurrentX = sngX - .TextWidth(sTxt)
      .CurrentY = (sngBottomHole - (.TextHeight(dWaterDepth) / 2))
      picWellGraphic.Print sTxt
      
      sngDstX = sCasingLeft + ((iCasing - 1) * 7) * sTwipsPerPixelX
      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      
      picWellGraphic.Line (sngX, sngBottomHole)-(sngDstX, sngBottomHole)
      
      .fillColor = vbBlack
      .DrawStyle = vbSolid
   Next

   If oSketch.Casings.Count > 0 Then
      Set oCasing = oSketch.Casings(oSketch.Casings.Count)
      sngY = oCasing.HoleDepth * sglFactorY + sglOffsetY
   Else
      If oSketch.Well.OffShore Then
         sngY = sSeaBed
      Else
         sngY = sSeaGroundLevel
      End If
   End If
   
      'sngX = 122 * 15 + ((iCasing) * 4) * sTwipsPerPixelX + sTwipsPerPixelX * 2
'      sngX = sCasingLeft + ((iCasing) * 8) * Screen.TwipsPerPixelX - (Screen.TwipsPerPixelX * 3)
'      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      
      sngX = sCasingLeft + ((iCasing - 1) * 7) * sTwipsPerPixelX + (sTwipsPerPixelX5)
      sngX = sngX + (sTwipsPerPixelX2)    'Add space for Hole
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
      
      
      'picWellGraphic.Line (122 + (Casingwidths * X), oCasing.HoleDepth * sglFactorY + sglOffsetY)-(122 + (Casingwidths * X), sglOffsetY + dTD * sglFactorY), vbBlue
      'picWellGraphic.Line (sngX, oCasing.HoleDepth * sglFactorY + sglOffsetY)-(sngX, sglOffsetY + dTD * sglFactorY), vbBlue
      
      
Dim bUseSidetrack As Single
Dim dTDDrillerMD As Single

      bUseSidetrack = False
      For Each oSidetrack In oSketch.Sidetracks
         
         'sngX = sCasingLeft + ((nCasings) * 8) * Screen.TwipsPerPixelX - Screen.TwipsPerPixelX * 2
         'sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
         'sngX = sngX + Screen.TwipsPerPixelX
         'sngX = (sngX \ Screen.TwipsPerPixelX + 1) * Screen.TwipsPerPixelX
        '
        ' sngY = oSidetrack.KickOffDepth * sglFactorY + sglOffsetY
        ' sngY = sngY '- (Screen.TwipsPerPixelY * 5)
         
         If oSidetrack.Sidetrack And oSidetrack.SidetrackID = Current.Well.HoleID Then
            bUseSidetrack = True
            If oSidetrack.DrillerMD <> 0 Then
               sngDstY = oSidetrack.DrillerMD
               dTDDrillerMD = oSidetrack.DrillerMD
            Else
               sngDstY = dTD
            End If
            Exit For
         End If
      Next
      
      If Not bUseSidetrack Then
         sngDstY = dTD
         If dPostDrillTD <> 0 Then
            sngDstY = dPostDrillTD
         End If
      End If
      sngDstY = sglOffsetY + sngDstY * sglFactorY
      
      'picWellGraphic.Line (sngX, oCasing.HoleDepth * sglFactorY + sglOffsetY)-(sngX, sglOffsetY + sngMaxY * sglFactorY), vbBlue
      ''picWellGraphic.Line (sngX, sngY)-(sngX, sngDstY), vbBlue
      DrawCustomLine picWellGraphic, sngX, sngY, sngX, sngDstY, vbBlue
         
      'sngX = 122 * 15 + 500 + (((nCasings - iCasing) * 8) + (iCasing - 1) * 4) * Screen.TwipsPerPixelX + Screen.TwipsPerPixelX * 4
      'sngDstX = sCasingLeft + 450 + (((nCasings - iCasing) * 8) + (iCasing - 1) * 8) * Screen.TwipsPerPixelX '+ Screen.TwipsPerPixelX * 2
'      sngDstX = sCasingLeft + 450 + (((nCasings - iCasing) * 8) + (iCasing - 1) * 8) * Screen.TwipsPerPixelX - (Screen.TwipsPerPixelX * 1)
'      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      'picWellGraphic.Line (178 - (Casingwidths * X), oCasing.HoleDepth * sglFactorY + sglOffsetY)-(178 - (Casingwidths * X), sglOffsetY + dTD * sglFactorY), vbBlue
      'picWellGraphic.Line (sngX, oCasing.HoleDepth * sglFactorY + sglOffsetY)-(sngX, sglOffsetY + dTD * sglFactorY), vbBlue
      'picWellGraphic.Line (sngDstX, oCasing.HoleDepth * sglFactorY + sglOffsetY)-(sngDstX, sglOffsetY + sngMaxY * sglFactorY), vbBlue

      'sngDstX = sCasingLeft + 450 + 60 + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
      sngDstX = sCasingLeft + (30 + 4) * sTwipsPerPixelX + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
      sngDstX = sngDstX - (sTwipsPerPixelX2)
      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      sngDstX = ((sngDstX \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX

      
      ''picWellGraphic.Line (sngDstX, sngY)-(sngDstX, sngDstY), vbBlue
      DrawCustomLine picWellGraphic, sngDstX, sngY, sngDstX, sngDstY, vbBlue, False
      
      .fillColor = vbBlack
      .DrawStyle = vbDot
      picWellGraphic.Line (sglOffsetX, .CurrentY)-(sglOffsetColumnData, .CurrentY)
      
      sTxt = ""
      If dPostDrillTD <> 0 Then
         sTxt = " Post Drill TD " & Format(dPostDrillTD, "0.0") & " " & cu.Label("Well_Table", "Post_Drill_TD")
      Else
         If dTD > 0 Then
            sTxt = " Planned TD " & Format(dTD, "0.0") & " " & cu.Label("Well_Table", "Planned_TD")
         End If
      End If
      
      If bUseSidetrack Then
         If dTDDrillerMD > 0 Then
            sTxt = " Sidetrack Driller TD " & Format(dTDDrillerMD, "0.0") & " " & cu.Label("tblsidetrack", "td_drillermd")
         Else
            sTxt = " Planned TD " & Format(dTD, "0.0") & " " & cu.Label("Well_Table", "Planned_TD")
         End If
      End If
      
      If Len(sTxt) > 0 Then
         .CurrentY = .CurrentY - (sTwipsPerPixelY2)
         
         sngX = sngX + (sngDstX - sngX) / 2
         sngX = sngX - (.TextWidth(sTxt) / 2)
         .CurrentX = sngX
         picWellGraphic.Print sTxt
      End If
      .fillColor = vbBlack
      .DrawStyle = vbSolid
   'End If


   'Abandonment Plugs
   '==================
   
   For Each oPlug In oSketch.Plugs
      .CurrentY = oPlug.PlugTop * sglFactorY + sglOffsetY
      
'      sngX = sCasingLeft + ((nCasings) * 8) * Screen.TwipsPerPixelX - Screen.TwipsPerPixelX * 2
'      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = sCasingLeft + ((nCasings - 1) * 7) * sTwipsPerPixelX + (sTwipsPerPixelX5)
      sngX = sngX + (sTwipsPerPixelX4)    'Add space for Hole
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
      
'      sngDstX = sCasingLeft + 450 + (((nCasings - 1) * 8)) * Screen.TwipsPerPixelX - (Screen.TwipsPerPixelX * 2)
'      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      'sngDstX = sCasingLeft + 450 + 60 + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
      sngDstX = sCasingLeft + (30 + 4) * sTwipsPerPixelX + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
      sngDstX = sngDstX - (sTwipsPerPixelX4)
      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      sngDstX = ((sngDstX \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
      
      oPlug.X = sngX 'sCasingLeft + ((nCasings) * 4) * Screen.TwipsPerPixelX + Screen.TwipsPerPixelX
      oPlug.Y = oPlug.PlugTop * sglFactorY + sglOffsetY
      'oPlug.Width = (sCasingLeft + 450 + ((nCasings - 1) * 4) * Screen.TwipsPerPixelX - Screen.TwipsPerPixelX) - oPlug.x   '+ Screen.TwipsPerPixelX * 2
      oPlug.Width = sngDstX - oPlug.X    '+ Screen.TwipsPerPixelX * 2
      oPlug.Height = ((oPlug.PlugBottom - oPlug.PlugTop) * sglFactorY) '+ sglOffsetY) '- oPlug.PlugTop
      
      picWellGraphic.fillColor = oSketch.PlugColor
      If oPlug.ThisHole Then
         picWellGraphic.FillStyle = vbFSSolid
      Else
         picWellGraphic.FillStyle = vbDiagonalCross
      End If
      
      picWellGraphic.Line (oPlug.X, oPlug.Y)-(oPlug.X + oPlug.Width, (oPlug.Y + oPlug.Height)), oSketch.PlugColor, B 'F
   Next


   'Sidetracks
   '===========
   
   For Each oSidetrack In oSketch.Sidetracks
      
'      sngX = sCasingLeft + ((nCasings) * 8) * Screen.TwipsPerPixelX - Screen.TwipsPerPixelX * 2
'      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
'      sngX = sngX + Screen.TwipsPerPixelX
'      sngX = (sngX \ Screen.TwipsPerPixelX + 1) * Screen.TwipsPerPixelX
      
      sngX = sCasingLeft + ((nCasings - 1) * 7) * sTwipsPerPixelX + (sTwipsPerPixelX5)
      sngX = sngX + (sTwipsPerPixelX4)    'Add space for Hole
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
      sngX = sngX + sTwipsPerPixelX
      
      sngY = oSidetrack.KickOffDepth * sglFactorY + sglOffsetY
      sngY = sngY '- (Screen.TwipsPerPixelY * 5)
      
      With oSidetrack
         .X = sngX
         .Y = sngY '- (Screen.TwipsPerPixelY * 5)
         .Width = (sTwipsPerPixelX * 10)
         .Height = (sTwipsPerPixelY * 10)
      End With
      On Error Resume Next
      If oSidetrack.ParentHoleID = Current.Well.HoleID Then
         mdiGeois.imlLessonFlag.ListImages("SidetrackStart").Draw .hDC, sngX, sngY, imlTransparent
      Else
         If oSidetrack.Sidetrack Then
            mdiGeois.imlLessonFlag.ListImages("SidetrackJoinsMain").Draw .hDC, sngX, sngY, imlTransparent
         End If
      End If
   Next


   'Targets
   '========
   
   For Each oTarget In oSketch.Targets
      
      .fillColor = vbBlack 'picWellGraphic.BackColor 'vbBlack
      .FillStyle = vbFSSolid
      .DrawStyle = vbDot
      lOldForeColor = picWellGraphic.ForeColor
      
      .CurrentY = oTarget.TargetMD * sglFactorY + sglOffsetY
      sngX = sglOffsetTarget
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      
      picWellGraphic.Line (sglOffsetX, .CurrentY)-(sngX, .CurrentY), oSketch.TargetLineColor
      '.CurrentY = .CurrentY - (.TextHeight(oTarget.TargetName) / 2)
      '.CurrentX = sglOffsetTarget
      
      
      oTarget.X = sngX 'sglOffsetTarget
      oTarget.Y = .CurrentY - (.TextHeight(oTarget.TargetName) / 2)
      
      .FillStyle = vbFSTransparent
      .DrawStyle = vbSolid
      'picWellGraphic.Circle (oTarget.X + (6 * Screen.TwipsPerPixelX), oTarget.Y + (Screen.TwipsPerPixelY * 10)), (4 * Screen.TwipsPerPixelX), mvarTargetColor
      picWellGraphic.Circle (oTarget.X + (sTwipsPerPixelX6), .CurrentY), (sTwipsPerPixelX4), oSketch.TargetColor
      .FillStyle = vbFSSolid
      .fillColor = oSketch.TargetColor
      .DrawStyle = vbSolid
      'picWellGraphic.Circle (oTarget.X + (6 * Screen.TwipsPerPixelX), oTarget.Y + (Screen.TwipsPerPixelY * 10)), (1 * Screen.TwipsPerPixelX), mvarTargetColor
      picWellGraphic.Circle (oTarget.X + (sTwipsPerPixelX6), .CurrentY), (sTwipsPerPixelX), oSketch.TargetColor
      
      oTarget.Width = .TextWidth(oTarget.TargetName) + (13 * sTwipsPerPixelX)
      oTarget.Height = .TextHeight(oTarget.TargetName)
      
            
      'picWellGraphic.Print " " & oCasing.CasingString & " set at " & oCasing.Shoe & " MDRT (" & oCasing.ShoeDepthTVDRT & " TVDRT) "
      picWellGraphic.ForeColor = oSketch.TargetTextColor
      .CurrentX = oTarget.X + (13 * sTwipsPerPixelX)
      .CurrentY = oTarget.Y ' + (12 * Screen.TwipsPerPixelX)
      picWellGraphic.Print oTarget.TargetName
      
      picWellGraphic.ForeColor = lOldForeColor
      
      .fillColor = vbBlack
      .DrawStyle = vbSolid
   Next
   
'   DrawFormations picWellGraphic
   
   
   'Lithology
   '-------
   DrawLithology picWellGraphic
   
   'Bit Runs
   '=========
   DrawBitRuns picWellGraphic
   
   'Deviation
   DrawDeviations picWellGraphic
   
   'Logging Suites
   '===============
   DrawLoggingSuites picWellGraphic ', iLogSuite

   
   'LWD
   '====
   
'   picWellGraphic.DrawStyle = vbSolid
'
'   sngX = sglOffsetLWD
'   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
'   sngY = sglOffsetY
'   'sngDstX = sglOffsetLWD + (32 * Screen.TwipsPerPixelX) 'sglOffsetCoring
'   If oSketch.LWDs.Count > 1 Then
'      'sngDstX = sglOffsetLWD + ((oSketch.LWDs.Count + 1) * 8) * sTwipsPerPixelX
'      sngDstX = sglOffsetLWD + (oSketch.LWDs.Count * sTwipsPerPixelX8) + sTwipsPerPixelX8
'   Else
'      'sngDstX = sglOffsetLWD + (sTwipsPerPixelX32)
'      sngDstX = sglOffsetLWD + sTwipsPerPixelX8 + sTwipsPerPixelX8
'   End If
'   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
'   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
'
'
'   .FillStyle = vbFSSolid
'   .FillColor = oSketch.LWDBackColor
'   picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B 'F
'
'   On Error Resume Next
'   .FontName = "Arial Narrow"
'   If Err.Number <> 0 Then
'      .FontName = "Arial"
'   End If
'   On Error GoTo err_handler
'   .FontSize = 10
'   .FontBold = True
'   DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "LWD"
'
'   If Not (oSketch.LWDs Is Nothing) Then
'      If oSketch.LWDs.Count > 0 Then
'         iLWDRun = 0
'         For Each oLWD In oSketch.LWDs
'            iLWDRun = iLWDRun + 1
'
'            'sngX = sglOffsetX + (122 + 6) * 15 + ((iCasing - 1) * 4) * Screen.TwipsPerPixelX
'            'sngX = sglOffsetLogging + ((iLogSuite - 1) * 8) * Screen.TwipsPerPixelX
'            sngX = sglOffsetX + ((sglOffsetLWD + ((iLWDRun) * 8) * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
'            sngY = (((oLWD.DepthIn * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
'
'            picWellGraphic.DrawStyle = vbSolid
'            With oLWD
'               .X = sngX - (sTwipsPerPixelX3)
'               .Width = (sTwipsPerPixelX * 9)
'               .Y = sngY
'               .Height = (oLWD.DepthOut * sglFactorY) + sglOffsetY - sngY
'            End With
'
'            picWellGraphic.DrawStyle = vbSolid
'            picWellGraphic.Line (sngX - (sTwipsPerPixelX4), sngY)-(sngX + (sTwipsPerPixelX5), sngY), oSketch.LWDColor
'            '''picWellGraphic.Line (sngX - (sTwipsPerPixelX4), 1200)-(sngX + (sTwipsPerPixelX5), 1200), oSketch.LWDColor
'            picWellGraphic.Line (sngX - (sTwipsPerPixelX3), (oLWD.DepthIn * sglFactorY) + sglOffsetY + (sTwipsPerPixelY3))-(sngX, (oLWD.DepthIn * sglFactorY) + sglOffsetY), oSketch.LWDColor
'            picWellGraphic.Line (sngX + (sTwipsPerPixelX3), (oLWD.DepthIn * sglFactorY) + sglOffsetY + (sTwipsPerPixelY3))-(sngX, (oLWD.DepthIn * sglFactorY) + sglOffsetY), oSketch.LWDColor
'
'            If Not oLWD.ThisHole Then
'               'picWellGraphic.DrawStyle = vbDash
'               picWellGraphic.DrawStyle = vbDot
'            End If
'            picWellGraphic.Line (sngX, (oLWD.DepthIn * sglFactorY) + sglOffsetY)-(sngX, (oLWD.DepthOut * sglFactorY) + sglOffsetY), oSketch.LWDColor
'
'            picWellGraphic.DrawStyle = vbSolid
'            picWellGraphic.Line (sngX - (sTwipsPerPixelX3), (oLWD.DepthOut * sglFactorY) + sglOffsetY - (sTwipsPerPixelY3))-(sngX, (oLWD.DepthOut * sglFactorY) + sglOffsetY), oSketch.LWDColor
'            picWellGraphic.Line (sngX + (sTwipsPerPixelX3), (oLWD.DepthOut * sglFactorY) + sglOffsetY - (sTwipsPerPixelY3))-(sngX, (oLWD.DepthOut * sglFactorY) + sglOffsetY), oSketch.LWDColor
'            picWellGraphic.Line (sngX - (sTwipsPerPixelX4), (oLWD.DepthOut * sglFactorY) + sglOffsetY)-(sngX + (sTwipsPerPixelX5), (oLWD.DepthOut * sglFactorY) + sglOffsetY), oSketch.LWDColor
'         Next
'      End If
'   End If
   
   
   'Revised LWD: logic like Logging Suites
   '===========================
   DrawLWD picWellGraphic
   
   'Coring
   '=======
   DrawCoring picWellGraphic

   'Survey
   '=======
   DrawSurvey picWellGraphic

   'Cuttings
   '=========
   DrawCuttings picWellGraphic

   'Gas
   '====
   DrawGas picWellGraphic
      

   'Hydrocarbon Fluorescence Shows
   '===============================
   DrawHfShow picWellGraphic

   'Mud
   '====
   DrawMud picWellGraphic
   

   'Lessons Learnt
   '===============
   DrawLessonsLearnt picWellGraphic
      

'   'Lithology
'   '-------
'   DrawLithology picWellGraphic
   
   'FTIR
   '----
   If Not HIDE_QLITH_LOG Then
      DrawFTIR picWellGraphic
   End If
   
   picWellGraphic.ForeColor = vbBlack

   'Legend
   '-------
   DrawLegend picWellGraphic
   
End With



exit_sub:
'TimeEnd = GetTickCount
'Debug.Print TimeStart & "  " & TimeEnd & "  " & TimeEnd - TimeStart
   'If StrComp(picWellGraphic.Name, "picsketch", vbTextCompare) = 0 Then
   '   picWellGraphic.AutoRedraw = True
   'End If
   FreezeApp False
   Exit Sub

err_handler:
    ThisModule = Me.Name & ".DrawSketch"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub

End Sub

Friend Sub SetFormSize(dWidth As Double, dHeight As Double)
   'to avoid Form_Resize run twice
   bInResizing = True
   
   Me.Width = dWidth
   
   Me.Height = dHeight
   bInResizing = False
   
   Form_Resize
End Sub


Private Sub Form_Resize()
   On Error GoTo err_handler
   
   If bInResizing Then Exit Sub
   
   Screen.MousePointer = vbHourglass
   
   ShowStatus "Please wait..."
   
   With Me
      If .WindowState <> vbMinimized And .Visible = True And mdiGeois.WindowState <> vbMinimized And lastMdiWindowState <> vbMinimized Then
         'picWellGraphic.Move (Screen.TwipsPerPixelX * 5), (Screen.TwipsPerPixelY * 5), .ScaleWidth - (Screen.TwipsPerPixelX * 10), .ScaleHeight - (Screen.TwipsPerPixelY * 10)
         
         picView.Move 0, 0, .ScaleWidth, .ScaleHeight
         VScrollView.Width = 240
         VScrollView.Move picView.ScaleWidth - VScrollView.Width, 0, VScrollView.Width, picView.ScaleHeight
         picSketch.Move 0, 0, VScrollView.Left, picView.ScaleHeight
         
         picSketch.Height = picView.ScaleHeight * sZoomFactor
         
         Call VScrollView_Change
         
         DoEvents
         
         DrawSketch picSketch
      
'      Else
'         Screen.MousePointer = vbDefault
'         ShowStatus ""
'         lastMdiWindowState = mdiGeois.WindowState
'         Exit Sub
      End If
   End With
   

exit_sub:
   Screen.MousePointer = vbDefault
   ShowStatus ""
   lastMdiWindowState = mdiGeois.WindowState
   Exit Sub

err_handler:
    ThisModule = Me.Name & ".Resize"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub Form_Unload(Cancel As Integer)
   mdiGeois.mnuReportWellSketch.Enabled = False
End Sub


Public Sub mnuDeviationProperties_Click()
'ARS-20130529

Dim sNewMax As String
Dim oForm As frmGasScale
Dim sSetting As String

   Set oForm = New frmGasScale
   
   oForm.sCaption = "Deviation Scale"
   oForm.sMaxAllowed = oSketch.MaxDeviation
   oForm.sMaxScale = oSketch.MaxScaleDeviation
   
   oForm.IsDeviationScale = True
   
   oForm.InitForm
   
   oForm.Show vbModal ', Me.pa
   
   If oForm.bOK Then
      oSketch.MaxScaleDeviation = oForm.sMaxScale
      DrawSketch picSketch '.Refresh
      'DrawDeviations picSketch
   
      OpenSettingsRS sLocalPath
      
      UpdateSettingInRS App.Title, "WellSketchDeviationScale", Current.Well.HoleID, Format$(oSketch.MaxScaleDeviation, "0")
      
      SaveSettingsRS
      CloseSettingsRS
   
   End If
   
   ReleaseObject frmGasScale
   
End Sub

Public Sub mnuGasProperties_Click()
Dim sNewMax As String
Dim oForm As frmGasScale
Dim sSetting As String

   Set oForm = New frmGasScale
   
   oForm.sCaption = "Gas Scale"
   If bShowGas Then
      oForm.sMaxAllowed = oSketch.MaxTotalGas
      oForm.sMaxScale = oSketch.MaxScaleGas
   Else
      oForm.sMaxAllowed = oSketch.MaxTotalMLGas
      oForm.sMaxScale = oSketch.MaxScaleMLGas
   End If
   
   oForm.InitForm
   
   oForm.Show vbModal ', Me.pa
   
   If oForm.bOK Then
      If bShowGas Then
         oSketch.MaxScaleGas = oForm.sMaxScale
      Else
         oSketch.MaxScaleMLGas = oForm.sMaxScale
      End If
      DrawSketch picSketch '.Refresh
   
      OpenSettingsRS sLocalPath
      'sSetting = GetSettingFromRS(App.Title, "WellSketchZoom", HoleId, "1")
      'sZoomFactor = Val(sSetting)
      'If sZoomFactor <= 1 Then
      '   sZoomFactor = 1
      'ElseIf sZoomFactor >= 4 Then
      '   sZoomFactor = 4
      'End If
      If bShowGas Then
         If oSketch.MaxScaleGas = oSketch.MaxTotalGas Then
            UpdateSettingInRS App.Title, "WellSketchGasScale", Current.Well.HoleID, "-1"
         Else
            UpdateSettingInRS App.Title, "WellSketchGasScale", Current.Well.HoleID, Format$(oSketch.MaxScaleGas, "0")
         End If
      Else
         If oSketch.MaxScaleMLGas = oSketch.MaxTotalMLGas Then
            UpdateSettingInRS App.Title, "WellSketchGasScaleML", Current.Well.HoleID, "-1"
         Else
            UpdateSettingInRS App.Title, "WellSketchGasScaleML", Current.Well.HoleID, Format$(oSketch.MaxScaleMLGas, "0")
         End If
      End If
      SaveSettingsRS
      CloseSettingsRS
   
   End If
   
   ReleaseObject frmGasScale
End Sub


Private Sub picSketch_DblClick()
Dim oLogSuite As CLoggingSuite
Dim bFoundLogSuite As Boolean
Dim iLogSuite As Integer
    
   If Not bAllowDrillDown Then
      Exit Sub
   End If
   
   Select Case sDrillSection
      Case "BITRUN"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.EditWell) Then
            Exit Sub
        End If
        
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Bit Run Data Form...")
         frmBitRunData.InitialRecID = sDrillID
         Load frmBitRunData
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frmBitRunData.Show vbModal, mdiGeois
         ShowStatus ("Ready")
         ReleaseObject frmBitRunData
      
      Case "LWDRUN"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.LWD) Then
            Exit Sub
        End If
        
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading LWD Run Data Form...")
         frmLWD.InitialHeader = sDrillID
         frmLWD.Hole = Current.Well.HoleID
         Load frmLWD
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frmLWD.Show vbModal, mdiGeois
         ShowStatus ("Ready")
         ReleaseObject frmLWD
      
      Case "LESSON"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Lessons) Then
            Exit Sub
        End If
         Screen.MousePointer = vbHourglass
         'Lessons Learnt Code
         Dim frm As frmLessonsLearned
         
         'On Error GoTo err_handler
         
         Screen.MousePointer = vbHourglass
         If LessonDrillSection <> "LWD_TOOLS" Then
            ShowStatus ("Loading Lessons Learned...")
         Else
            ShowStatus ("Loading Tool Failures...")
         End If
         
         Set frm = New frmLessonsLearned
          
         frm.Well = Current.Well.ID
         frm.Hole = Current.Well.HoleID
         
         If LessonDrillSourceTitle <> "Well_Table" Then
            frm.SourceKeyId = LessonDrillID
            frm.SourceTableName = LessonDrillSection
            frm.SourceTitle = LessonDrillSourceTitle
            frm.SourceItem = LessonDrillSourceItem  'CStr(Format(LessonDrillDepth, "0.0"))
         End If
         
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frm.Show vbModal, mdiGeois
              
         ReleaseObject frm
      
      Case "LOGGING"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.WirelineLogging) Then
            Exit Sub
        End If
        
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Wireline LQC data " & Trim(Current.Well.Name) & "...")
         frmLoggingSuite.InitialRecID = sDrillID
         Load frmLoggingSuite
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frmLoggingSuite.Show vbModal, mdiGeois '.hwnd
         ReleaseObject frmLoggingSuite
      
      Case "CORING"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Coring) Then
            Exit Sub
        End If
        
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Core Chip Data for " & Trim(Current.Well.Name) & "...")
         frmCoreHeader.InitialRecID = sDrillID
         Load frmCoreHeader
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frmCoreHeader.Show vbModal, mdiGeois
         ReleaseObject frmCoreHeader
   
      Case "CUTTING"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Cuttings) Then
            Exit Sub
        End If

         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading cuttings and lithologies for " & Trim(Current.Well.Name) & "...")
         CuttingsHeader_bEdit = True      ' Used by sub Initialise, which is now
         CuttingsHeader_bShows = False    ' called by frmCuttingsHeader.Form_Load
                                          ' This change is to allow tdbgrid to initialise
                                          ' properly in unbound extended mode.
         'frmCuttingsHeader.InitialRecID = sDrillID
         Load frmCuttingsHeader
         Call frmCuttingsHeader.Initialise(True, False, sDrillID) ' ## see above
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frmCuttingsHeader.Show vbModal, mdiGeois
         ReleaseObject frmCuttingsHeader
         
      Case "DEVIATION"
        If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Surveys) Then
            Exit Sub
        End If
        
        Screen.MousePointer = vbHourglass
         ShowStatus ("Loading surveys for " & Trim(Current.Well.Name) & "...")
         
         Load frmSurvey
         Call frmSurvey.Initialize(True, sDrillID) ' ## see above
         
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         frmSurvey.Show vbModal, mdiGeois
         ReleaseObject frmSurvey
         
      Case "INTERPRETIVE_LITHO"
         If Not objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Cuttings) Then
            Exit Sub
        End If

         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Interpretive lithology for " & Trim(Current.Well.Name) & "...")
         
         Load frmInterpretiveLithology
         
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         Call frmInterpretiveLithology.ShowDialog(CDbl(sDrillID))
         
         ReleaseObject frmInterpretiveLithology
   End Select
End Sub


Private Sub picSketch_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyAdd Then
      picSketch.Height = picSketch.Height * 2
      DrawSketch picSketch
   End If
   
   If KeyCode = vbKeySubtract Then
      picSketch.Height = picSketch.Height / 2
      DrawSketch picSketch
   End If
End Sub

Private Sub createLithoSelector()

   'AS-20140428
   If Not bUseInterpretiveLithology Then Exit Sub
'   If bInterpretiveLithologyLocked And bInterpretiveLockCheck Then Exit Sub
   
   bLithoSelector = True
   
   Set shapeLithoSelector = Me.Controls.Add("VB.Shape", "shapeLithoSelector1")
   Set shapeLithoSelector.Container = picSketch
   
   shapeLithoSelector.Shape = vbShapeRectangle
   shapeLithoSelector.BorderColor = vbBlack
   shapeLithoSelector.BorderWidth = 1
   shapeLithoSelector.BorderStyle = vbDot
   shapeLithoSelector.BackStyle = vbTransparent
   shapeLithoSelector.ZOrder vbBringToFront
End Sub

Private Sub checkLithoSelector(X As Single, Y As Single)

If Not bUseInterpretiveLithology Then Exit Sub

Dim sglLithologyLeft As Single
Dim sglLithologyRight As Single
Dim sglLithologyTop As Single
Dim sglLithologyBottom As Single

   sglLithologyLeft = (sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX) + sTwipsPerPixelX
   sglLithologyRight = (sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX)

   sglLithologyTop = sglOffsetY
   sglLithologyBottom = picSketch.ScaleHeight - sglMarginBottom
   
   If sglLithologyBottom < Me.MaxY Then
      sglLithologyBottom = Me.MaxY
   End If

   If Not bLithoSelector Then

      If X >= sglLithologyLeft And X <= sglLithologyRight Then
         If Y >= sglLithologyTop And Y <= sglLithologyBottom Then
      
            Call GetCursorPos(pLithoSelectorStart)
            Call GetCursorPos(pLithoSelectorEnd)
            
            pLithoSelectorStart.X = X
            pLithoSelectorStart.Y = Y
            pLithoSelectorEnd.X = X
            pLithoSelectorEnd.Y = Y
            
            If shapeLithoSelector Is Nothing Then
               createLithoSelector
            Else
               cleanLithoSelector
            End If
            
         End If
      End If
   
   Else
      If Y >= sglLithologyTop And Y <= sglLithologyBottom Then
         pLithoSelectorEnd.X = X
         pLithoSelectorEnd.Y = Y
         
         shapeLithoSelector.Left = sglLithologyLeft
         shapeLithoSelector.Width = sglLithologyRight - sglLithologyLeft
         
         If pLithoSelectorEnd.Y - pLithoSelectorStart.Y >= 0 Then
            shapeLithoSelector.Top = (pLithoSelectorStart.Y)
            shapeLithoSelector.Height = (pLithoSelectorEnd.Y - pLithoSelectorStart.Y)
         Else
            shapeLithoSelector.Top = (pLithoSelectorEnd.Y)
            shapeLithoSelector.Height = (pLithoSelectorStart.Y - pLithoSelectorEnd.Y)
         End If
         
         shapeLithoSelector.Visible = True
      End If
   End If
   
End Sub

Private Sub cleanLithoSelector()
   If Not bUseInterpretiveLithology Then Exit Sub
   
   bLithoSelector = False
   If Not shapeLithoSelector Is Nothing Then
   
      shapeLithoSelector.Visible = False
      Me.Controls.Remove shapeLithoSelector
      Set shapeLithoSelector = Nothing
      
   End If
End Sub

Private Sub picSketch_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim sngTempGasOffset As Single
Dim sngTempGasRight As Single

Dim hMenu As Long

Dim p As POINTAPI
Dim i As Integer
Dim iSubMenu As Integer
Dim r As RECT

'
'Not currently in use
'
'Exit Sub

   If Button = vbLeftButton Then
      checkLithoSelector X, Y
   End If

   If Button <> vbRightButton Then
      Exit Sub
   End If
   
   If bShowGas Then
      sngTempGasOffset = sglOffsetGas
   Else
      sngTempGasOffset = sglOffsetMLGas
   End If
   sngTempGasRight = sngTempGasOffset + (32 * Screen.TwipsPerPixelX)
   
   'Check if in Gas column
   If X >= (sglOffsetX + (sngTempGasOffset - sglOffsetX) * sglFactorX) And (X <= (sglOffsetX + (sngTempGasRight - sglOffsetX) * sglFactorX)) Then
      'MsgBox "Gas"
      'PopupMenu mdiGeois.mnuProperties
   
      hMenu = CreatePopupMenu()
      AppendMenu hMenu, 0 And (Not MF_DEFAULT), 1, "Gas Scale..."
      AppendMenu hMenu, MF_SEPARATOR, 2, "-"
      AppendMenu hMenu, 0 And (Not MF_DEFAULT), 3, "Copy to Clipboard"
   
      Call GetCursorPos(p)
      
      'i = M.Popup(Me.hWnd, P.x, P.y)
      r.Bottom = 100
      r.Right = 100
      i = TrackPopupMenu(hMenu, &H100, p.X + 1, p.Y + 1, 0, Me.hwnd, r)

      DestroyMenu hMenu
      
      hMenu = 0
      If i <> 0 Then
         If i = 1 Then
            mnuGasProperties_Click
         ElseIf i = 3 Then
            CopySketchToClipboard
         End If
      End If
   
   ElseIf X >= (sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX) And (X <= (sglOffsetX + (sglOffsetBitRun - sglOffsetX) * sglFactorX)) Then
      
      'ARS-20130713
      Dim sLithoAddCaption As String
      Dim dblTopDepth As Double
      Dim dblBottomDepth As Double
      
      hMenu = CreatePopupMenu()
      
      If bUseInterpretiveLithology Then
      
         'AS-20140428
         modMain.CheckInterpretiveLithology
      
         If Not shapeLithoSelector Is Nothing Then
            dblTopDepth = getDepthFromY(shapeLithoSelector.Top)
            dblBottomDepth = getDepthFromY(shapeLithoSelector.Top + shapeLithoSelector.Height)
            
            If (Not bInterpretiveLithologyLocked) Or (Sec_Level = Ops_User) Then
               If Not (dblTopDepth < 0 Or dblBottomDepth < 0) Then
                  sLithoAddCaption = "Add Interpretive Lithology (Depth " & _
                                  Format(dblTopDepth, "0.0") & "-" & _
                                  Format(dblBottomDepth, "0.0") & ")"
                                  
                  AppendMenu hMenu, 0 And (Not MF_DEFAULT), 9, sLithoAddCaption
               End If
            End If
            
         End If
         
         AppendMenu hMenu, 0 And (Not MF_DEFAULT), 1, "Interpretive Lithology..."
         AppendMenu hMenu, MF_SEPARATOR, 2, "-"
      End If
      
      AppendMenu hMenu, 0 And (Not MF_DEFAULT), 3, "Copy to Clipboard"
   
      Call GetCursorPos(p)
      
      'i = M.Popup(Me.hWnd, P.x, P.y)
      r.Bottom = 100
      r.Right = 100
      i = TrackPopupMenu(hMenu, &H100, p.X + 1, p.Y + 1, 0, Me.hwnd, r)

      DestroyMenu hMenu
      
      hMenu = 0
      If i <> 0 Then
         If i = 1 Then
            dblTopDepth = getDepthFromY(CDbl(Y))
            mdiGeois.EditLithologyPreference dblTopDepth
         ElseIf i = 9 Then
            mdiGeois.EditLithologyPreference dblTopDepth, dblBottomDepth
         ElseIf i = 3 Then
            CopySketchToClipboard
         End If
      End If
      
   Else
      
      hMenu = CreatePopupMenu()
      AppendMenu hMenu, 0 And (Not MF_DEFAULT), 3, "Copy to Clipboard"
   
      Call GetCursorPos(p)
      
      'i = M.Popup(Me.hWnd, P.x, P.y)
      r.Bottom = 100
      r.Right = 100
      i = TrackPopupMenu(hMenu, &H100, p.X + 1, p.Y + 1, 0, Me.hwnd, r)

      DestroyMenu hMenu
      
      hMenu = 0
      If i <> 0 Then
         If i = 3 Then
            CopySketchToClipboard
         End If
      End If
   End If
   
   cleanLithoSelector
   
End Sub


Public Sub CopySketchToClipboard()
Dim GraphPicture As StdPicture

   cleanLithoSelector

   Clipboard.Clear
   Clipboard.SetData picSketch.Image, vbCFBitmap
   
   Exit Sub
 
   'Copy to clipboard
   picPrint.Width = picSketch.Width
   picPrint.Height = picSketch.Height
         
   picPrint.Picture = LoadPicture("")
   
   picSketch.Picture = picSketch.Image
   Set GraphPicture = picSketch.Picture 'mvarGraphPicture
   picPrint.Picture = GraphPicture
   
   picSketch.Picture = LoadPicture("")
         
   Clipboard.Clear
   Clipboard.SetData picPrint.Picture, vbCFBitmap
   Set picPrint.Picture = LoadPicture("")
   DrawSketch picSketch

End Sub

Public Sub SaveSketchToFile(FileName As String)
Dim GraphPicture As StdPicture
  
   Dim imgHandle As Long
   imgHandle = picSketch.Image
   
   Set GraphPicture = picSketch.Image
   SavePicture GraphPicture, FileName
   
   Set GraphPicture = Nothing
   'picSketch.Cls
   'picSketch.Image.hPal = imgHandle
   Exit Sub

   picPrint.Width = picSketch.Width
   picPrint.Height = picSketch.Height
         
   picPrint.Picture = LoadPicture("")
   
   picSketch.Picture = picSketch.Image
   Set GraphPicture = picSketch.Picture
   picPrint.Picture = GraphPicture
   picSketch.Picture = LoadPicture("")
         
   SavePicture picPrint.Picture, FileName
   
   Set picPrint.Picture = LoadPicture("")
   DrawSketch picSketch

End Sub

Public Sub AddWellSketchToPropertyBag()
    CopySketchToClipboard
    objBag.WriteProperty "WellSketchImage", Clipboard.GetData
End Sub

Private Sub showDepthPointer(ByVal MinDepth As Single, ByVal MaxDepth As Single, ByVal currentDepth As Single, ByVal Y As Single)
    If Y >= MinDepth And Y <= MaxDepth Then
        'currentDepth = (Y - sglOffsetY) / sglFactorY
        currentDepth = getDepthFromY(CDbl(Y))
        
        '(y * sglFactorY + sglOffsetY)
        lblDepthPointer.Caption = Format(currentDepth, "0") & " -"
        lblDepthPointer.Top = Y - (0.5 * lblDepthPointer.Height)
        lblDepthPointer.Left = sglOffsetX - lblDepthPointer.Width - 50
        lblDepthPointer.Visible = True
    Else
        lblDepthPointer.Visible = False
    End If
End Sub


Private Sub picSketch_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim oLogSuite As CLoggingSuite
Dim oCoring As CCoring
Dim oCasing As CCasing
Dim oCutting As CCutting
Dim oGas As CGas
Dim oFormation As CFormation
Dim oLesson As CLesson
Dim oPlug As CPlug
Dim oTarget As CTarget
Dim oBitRun As CBit
Dim oFluro As CFluro
Dim oSidetrack As CSidetrack
Dim oLWD As CLWD
Dim oDeviation As CSurveyPt

Dim bFoundSidetrack As Boolean
Dim bFoundBitRun As Boolean
Dim bFoundPlug As Boolean
Dim bFoundLogSuite As Boolean
Dim bFoundLWDRun As Boolean
Dim bFoundCoring As Boolean
Dim bFoundCasing As Boolean
Dim bFoundCutting As Boolean
Dim bFoundGas As Boolean
Dim bFoundFormation As Boolean
Dim bFoundLesson As Boolean
Dim bFoundTarget  As Boolean
Dim bFoundFluro  As Boolean
Dim bFoundLitho As Boolean
Dim bFoundLithoOverlay As Boolean
Dim bFoundDeviation As Boolean
Dim bFoundFTIR As Boolean

Dim iCasing As Integer

Dim sTxt As String

'Dim iLogSuite As Integer
'lblX.Caption = "X : " & Format(X, "##.#")
'lblY.Caption = "Y : " & Format(y - picDatum, "##.#")

   bAllowDrillDown = False

   On Error GoTo err_handler
   
   If (oSketch Is Nothing) Then
        GoTo exit_sub
   End If
   
   'Just moving around
   '===================
   
   If bLithoSelector Then
      checkLithoSelector X, Y
      Exit Sub
   End If
   
   'showDepthPointer sglOffsetY, 15000, Y, Y
   
   'Check Lessons
   '--------------
   If Not bAllowDrillDown Then
      bFoundLesson = False
      
      'If X > sglOffsetHoleDepth Then
         If oSketch.Lessons.Count > 0 Then
            
            iCasing = oSketch.Lessons.Count
            Do While iCasing > 0
               Set oLesson = oSketch.Lessons(iCasing)
               If X >= oLesson.X And X <= (oLesson.X + oLesson.Width) Then
                  If Y >= oLesson.Y And Y <= (oLesson.Y + oLesson.Height) Then
                     
                     'If Not bFoundLesson Then
                        bFoundLesson = True
                        
                        bAllowDrillDown = True
                        sDrillSection = "LESSON"
                        sDrillID = oLesson.LessonID
                        LessonDrillSection = oLesson.SourceName
                        LessonDrillSourceTitle = oLesson.SourceTitle
                        LessonDrillID = oLesson.SourceID
                        LessonDrillSourceItem = oLesson.SourceItem  ''oLesson.Depth
                        
                        picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                        If oLesson.ProblemTitle <> "" Then
                           picSketch.ToolTipText = "Lesson - " & oLesson.ProblemTitle & " - (Depth " & Format(oLesson.Depth, "0.0") & ")"
                        Else
                           picSketch.ToolTipText = "Lesson - (Depth " & Format(oLesson.Depth, "0.0") & ")"
                        End If
                        Exit Do
                     'Else
                     '   If oLesson.ProblemTitle <> "" Then
                     '      picSketch.ToolTipText = picSketch.ToolTipText & vbCrLf & "Lesson - " & oLesson.ProblemTitle & " - (Depth " & Format(oLesson.Depth, "0.0") & ")"
                     '   Else
                     '      picSketch.ToolTipText = picSketch.ToolTipText & vbCrLf & "Lesson - (Depth " & Format(oLesson.Depth, "0.0") & ")"
                     '   End If
                     'End If
                  
                  End If
               End If
               iCasing = iCasing - 1
            Loop 'Do While iCasing > 0
         
         End If   'If mcolCasings.Count > 0 Then
      'End If   'If X > sglOffsetHoleDepth Then
   End If
   
   
   'Check Targets
   '--------------
   If Not bAllowDrillDown Then
      bFoundTarget = False

      If X > (sglOffsetX + (sglOffsetTarget - sglOffsetX) * sglFactorX) Then 'sglOffsetTarget Then
         If oSketch.Targets.Count > 0 Then
            
            For Each oTarget In oSketch.Targets
               If X >= oTarget.X And X <= (oTarget.X + oTarget.Width) Then
                  If Y >= oTarget.Y And Y <= (oTarget.Y + oTarget.Height) Then
                     bFoundTarget = True
                     
                     bAllowDrillDown = False 'True
                     'sDrillSection = "TARGET"
                     'sDrillID = oTarget.TargetID
                     sDrillSection = ""
                     sDrillID = ""
                     
                     picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                     If oTarget.TargetName <> "" Then
                        sTxt = "Target - " & oTarget.TargetName
                     Else
                        sTxt = "Target"
                     End If
                     sTxt = sTxt & " - (MD " & Format(oTarget.TargetMD, "0.0")
                     If oTarget.TargetTVD <> 0 Then
                        sTxt = sTxt & ", TVD " & Format(oTarget.TargetTVD, "0.0")
                     End If
                     sTxt = sTxt & ")"
                     
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
            Next
         
         End If   'If mcolTargets.Count > 0 Then
      End If   'If X > sglOffsetTarget Then
   End If
   
   
   'Check Casing
   '-------------
   If Not bAllowDrillDown Then
      bFoundCasing = False
      
      If X > (sglOffsetX + (sglOffsetHoleDepth - sglOffsetX) * sglFactorX) Then 'sglOffsetHoleDepth Then
         If oSketch.Casings.Count > 0 Then
            
            iCasing = oSketch.Casings.Count
            Do While iCasing > 0
               Set oCasing = oSketch.Casings(iCasing)
               If X >= oCasing.X And X <= (oCasing.X + oCasing.Width) Then
                  If Y >= oCasing.Y And Y <= (oCasing.Y + oCasing.Height) Then
                     bFoundCasing = True
                     
                     bAllowDrillDown = False 'True
                     'sDrillSection = "CASING"
                     'sDrillID = oCasing.CasingID
                     sDrillSection = ""
                     sDrillID = ""
                     
                     picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                     If oCasing.CasingString <> "" Then
                        picSketch.ToolTipText = "Casing - " & oCasing.CasingString
                     Else
                        picSketch.ToolTipText = "Casing"
                     End If
                     Exit Do
                  End If
               End If
               iCasing = iCasing - 1
            Loop 'Do While iCasing > 0
         
         End If   'If mcolCasings.Count > 0 Then
      End If   'If X > sglOffsetHoleDepth Then
   End If
   
   
   'Check Abandonment Plugs
   '------------------------
   If Not bAllowDrillDown Then
      bFoundPlug = False

      If X > (sglOffsetX + (sglOffsetHoleDepth - sglOffsetX) * sglFactorX) Then 'sglOffsetHoleDepth Then
         If oSketch.Plugs.Count > 0 Then
            
            'iCasing = mcolCasings.Count
            For Each oPlug In oSketch.Plugs
               'Set oCasing = mcolCasings(iCasing)
               If X >= oPlug.X And X <= (oPlug.X + oPlug.Width) Then
                  If Y >= oPlug.Y And Y <= (oPlug.Y + oPlug.Height) Then
                     bFoundPlug = True
                     
                     bAllowDrillDown = False 'True
                     'sDrillSection = "PLUG"
                     'sDrillID = oPlug.PlugID
                     sDrillSection = ""
                     sDrillID = ""
                     
                     picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                     If oPlug.PlugNo <> "" Then
                        If oPlug.PlugName <> "" Then    'ARS-20130126
                            sTxt = "Plug - " & oPlug.PlugNo & " - " & oPlug.PlugName
                        Else
                            sTxt = "Plug - " & oPlug.PlugNo
                        End If
                     Else
                        sTxt = "Plug"
                     End If
                     sTxt = sTxt & " - (Depth " & Format(oPlug.PlugTop, "0.0") & "-" & Format(oPlug.PlugBottom, "0.0") & ")"
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
               iCasing = iCasing - 1
            Next
         
         End If   'If mcolCasings.Count > 0 Then
      End If   'If X > sglOffsetHoleDepth Then
   End If
   
   
   'Check Sidetracks
   '------------------------
   If Not bAllowDrillDown Then
      bFoundSidetrack = False

      If X > (sglOffsetX + (sglOffsetHoleDepth - sglOffsetX) * sglFactorX) Then
         If oSketch.Sidetracks.Count > 0 Then
            
            For Each oSidetrack In oSketch.Sidetracks
               If X >= oSidetrack.X And X <= (oSidetrack.X + oSidetrack.Width) Then
                  If Y >= oSidetrack.Y And Y <= (oSidetrack.Y + oSidetrack.Height) Then
                     bFoundSidetrack = True
                     
                     bAllowDrillDown = False 'True
                     'sDrillSection = "PLUG"
                     'sDrillID = oPlug.PlugID
                     sDrillSection = ""
                     sDrillID = ""
                     
                     picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                     'If oSidetrack.ParentHoleID = HoleId Then
                        sTxt = "Sidetrack - " & oSidetrack.WellType
                     'Else
                     '   sTxt = "Sidetrack"
                     'End If
                     sTxt = sTxt & " - (Kickoff Depth " & Format(oSidetrack.KickOffDepth, "0.0") & ")"
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
               iCasing = iCasing - 1
            Next
         
         End If   'If mcolSidetracks.Count > 0 Then
      End If   'If X > (sglOffsetX + (sglOffsetHoleDepth - sglOffsetX) * sglFactorX) Then
   End If
   
   
   'Check Formation
   '----------------
   If Not bAllowDrillDown Then
      bFoundFormation = False
      
      If X > sglOffsetFormation And X < sglOffsetFormationRight Then
         If oSketch.Formations.Count > 0 Then
            
            For Each oFormation In oSketch.Formations
               If X >= oFormation.X And X <= (oFormation.X + oFormation.Width) Then
                  If Y >= oFormation.Y And Y <= (oFormation.Y + oFormation.Height) Then
                     bFoundFormation = True
                     
                     bAllowDrillDown = False 'True
                     'sDrillSection = "FORMATION"
                     'sDrillID = oFormationg.FormationID
                     sDrillSection = ""
                     sDrillID = ""
                     
                     picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                     'If oFormation.ActualPrognosisMD <> "-1" Then
                     If oFormation.ActualPrognosisMD > 0 Then
                        'sTxt = "Actual Formation - " & oFormation.FormationName & " - (Depth " & Format(oFormation.ActualPrognosisMD, "0.0") & ")"
                        sTxt = "Actual Formation - " & oFormation.FormationName & " - (MD " & Format(oFormation.ActualPrognosisMD, "0.0")
                        If oFormation.ActualPrognosisTVD <> -1 Then
                            sTxt = sTxt & ", TVD " & Format(oFormation.ActualPrognosisTVD, "0.0")
                        End If
                        sTxt = sTxt & ")"
                     Else
                        'sTxt = "Prognosed Formation - " & oFormation.FormationName & " - (Depth " & Format(oFormation.DepthPrognosisMD, "0.0") & ")"
                        sTxt = "Predicted Formation - " & oFormation.FormationName & " - (MD " & Format(oFormation.DepthPrognosisMD, "0.0")
                        'If oFormation.DepthPrognosisTVD <> -1 Then
                        If oFormation.DepthPrognosisTVD > 0 Then
                            sTxt = sTxt & ", TVD " & Format(oFormation.DepthPrognosisTVD, "0.0")
                        End If
                        sTxt = sTxt & ")"
                     End If
                     
                     picSketch.ToolTipText = sTxt
                     
                     Exit For
                  End If
               End If
            Next  'For Each oFormation In mcolFormations
         
         End If   'If mcolFormations.Count > 0 Then
      End If   'If X > sglOffsetFormation And X < sglOffsetFormationRight Then
   End If
   
   
   'Check Bit Runs
   '---------------
   If Not bAllowDrillDown Then
      bFoundBitRun = False
      
      If X > (sglOffsetX + (sglOffsetBitRun - sglOffsetX) * sglFactorX) Then
         If oSketch.Bits.Count > 0 Then
            
            For Each oBitRun In oSketch.Bits
               If X >= oBitRun.X And X <= (oBitRun.X + oBitRun.Width) Then
                  If Y >= oBitRun.Y And Y <= (oBitRun.Y + oBitRun.Height) Then
                     bFoundBitRun = True
                     
                     If oBitRun.ThisHole Then
                        bAllowDrillDown = True
                        sDrillSection = "BITRUN"
                        sDrillID = oBitRun.BitID
                        picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                     End If
                     
                     If oBitRun.RunNo <> CStr(0) And (oBitRun.RunNo <> "") Then
                        sTxt = "Bit Run - " & oBitRun.RunNo
                     Else
                        sTxt = "Bit Run"
                     End If
                     sTxt = sTxt & " - (Depth " & Format(oBitRun.DepthIn, "0.0") & "-" & Format(oBitRun.DepthOut, "0.0") & ")"
                     
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
            Next  'For Each oBitRun In mcolBits
         
         End If   'If mcolBits.Count > 0 Then
      End If   'If X > sglOffsetBitRun Then
   End If
   
   
   'Check Logging Suites
   '---------------------
   If Not bAllowDrillDown Then
      bFoundLogSuite = False

      If X > (sglOffsetX + (sglOffsetLogging - sglOffsetX) * sglFactorX) Then 'sglOffsetLogging Then
         If oSketch.LogSuites.Count > 0 Then
            
            'iLogSuite = 0
            For Each oLogSuite In oSketch.LogSuites
               'iLogSuite = iLogSuite + 1
               If X >= oLogSuite.X And X <= (oLogSuite.X + oLogSuite.Width) Then
                  If Y >= oLogSuite.Y And Y <= (oLogSuite.Y + oLogSuite.Height) Then
                     bFoundLogSuite = True
                     
                     If oLogSuite.ThisHole Then
                        bAllowDrillDown = True
                        sDrillSection = "LOGGING"
                        sDrillID = oLogSuite.SuiteID
                        picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                     End If
                     
                     If oLogSuite.SuiteNo <> CStr(0) And (oLogSuite.SuiteNo <> "") Then
                        sTxt = "Log Suite - " & oLogSuite.SuiteNo
                     Else
                        sTxt = "Log Suite"
                     End If
                     sTxt = sTxt & " - (Depth " & Format(oLogSuite.MinDepth, "0.0") & "-" & Format(oLogSuite.MaxDepth, "0.0") & ")"
                     
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
            Next  'For Each oLogSuite In mcolLogSuites
         
         End If   'If mcolLogSuites.Count > 0 Then
      End If   'If X > sglOffsetLogging Then
   End If
   
   
   'Check LWD Runs
   '---------------
   If Not bAllowDrillDown Then
      bFoundLWDRun = False
      
      If X > (sglOffsetX + (sglOffsetLWD - sglOffsetX) * sglFactorX) Then
         If oSketch.LWDs.Count > 0 Then
            
            Dim MinDepth As Double
            Dim MaxDepth As Double
            
            For Each oLWD In oSketch.LWDs
               If X >= oLWD.X And X <= (oLWD.X + oLWD.Width) Then
                  If Y >= oLWD.Y And Y <= (oLWD.Y + oLWD.Height) Then
                     bFoundLWDRun = True
                     
                     MinDepth = GetLWDAcquisitionInterval(SqlChar(oLWD.LWDID))(0)
                     MaxDepth = GetLWDAcquisitionInterval(SqlChar(oLWD.LWDID))(1)
                     
                     If oLWD.ThisHole Then
                        bAllowDrillDown = True
                        sDrillSection = "LWDRUN"
                        sDrillID = oLWD.LWDID
                        picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                     End If
                     
                     If oLWD.RunNo <> CStr(0) And (oLWD.RunNo <> "") Then
                        sTxt = "LWD Run - " & oLWD.RunNo
                     Else
                        sTxt = "LWD Run"
                     End If
'                     sTxt = sTxt & " - (Depth " & Format(oLWD.DepthIn, "0.0") & "-" & Format(oLWD.DepthOut, "0.0") & ")"
                     sTxt = sTxt & " - (Depth " & Format(MinDepth, "0.0") & "-" & Format(MaxDepth, "0.0") & ")"
                     
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
            Next  'For Each oLWD In mcolLWDs
         
         End If   'If mcolLWDs.Count > 0 Then
      End If   'If X > sglOffsetLWD Then
   End If
   
   
   'Check Coring Runs
   '------------------
   If Not bAllowDrillDown Then
      bFoundCoring = False

      If X > (sglOffsetX + (sglOffsetCoring - sglOffsetX) * sglFactorX) Then 'sglOffsetCoring Then
         If oSketch.Corings.Count > 0 Then
            
            For Each oCoring In oSketch.Corings
               If X >= oCoring.X And X <= (oCoring.X + oCoring.Width) Then
                  If Y >= oCoring.Y And Y <= (oCoring.Y + oCoring.Height) Then
                     bFoundCoring = True
                     
                     If oCoring.ThisHole Then
                        bAllowDrillDown = True
                        sDrillSection = "CORING"
                        sDrillID = oCoring.CoreID
                        picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                     End If
                     
                     If oCoring.CoreNo <> CStr(0) And (oCoring.CoreNo <> "") Then
                        sTxt = "Coring - " & oCoring.CoreNo
                     Else
                        sTxt = "Coring"
                     End If
                     sTxt = sTxt & " - (Depth " & Format(oCoring.MinDepth, "0.0") & "-" & Format(oCoring.MaxDepth, "0.0") & ")"
                     
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
            Next  'For Each oCoring In mcolCorings
         
         End If   'If mcolCorings.Count > 0 Then
      End If   'If X > sglOffsetCoring Then
   End If
   
   
   Dim tooltipResultId As String
   
   'Check Cuttings
   '---------------
   If Not bAllowDrillDown Then
      bFoundCutting = False

      If (X > (sglOffsetX + (sglOffsetCuttings - sglOffsetX) * sglFactorX)) Then
      
         tooltipResultId = setTooltipByCuttingXY(X, Y)
         If tooltipResultId <> vbNullString Then
         
               bFoundCutting = True

               bAllowDrillDown = True
               sDrillSection = "CUTTING"
               sDrillID = tooltipResultId 'oCutting.CuttingID

               picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
               
         End If
         
'         If oSketch.Cuttings.Count > 0 Then
'
'            For Each oCutting In oSketch.Cuttings
'               'If x >= oCutting.x And x <= (oCutting.x + oCutting.Width) Then
'               If (x >= oCutting.x And x <= (oCutting.x + oCutting.Width)) Then
'                  If y >= oCutting.y And y <= (oCutting.y + oCutting.Height) Then
'                     bFoundCutting = True
'
'                     bAllowDrillDown = True
'                     sDrillSection = "CUTTING"
'                     sDrillID = oCutting.CuttingID
'
'                     picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
'                     If oCutting.Summary <> "" Then
'                        sTxt = oCutting.Summary
'                     Else
'                        sTxt = "Cutting"
'                     End If
'                     sTxt = sTxt & " - (Depth " & Format(oCutting.IntervalTopDepth, "0.0") & "-" & Format(oCutting.IntervalBottomDepth, "0.0") & ")"
'
'                     picSketch.ToolTipText = sTxt
'                     Exit For
'                  End If
'               End If
'            Next  'For Each oCoring In mcolCorings
'
'         End If   'If mcolCorings.Count > 0 Then
      End If   'If X > sglOffsetCoring Then
   End If
   
   
   
   'if set true, then show cutting page when double clicked
   'if set false, then show overlay page when double clicked
   Dim bUseCuttingDrillDown As Boolean
   Dim currentDepth As Double
   
   If bIsVersion5_14 Then
   
      'Check Lithology
      '---------------
      If Not bAllowDrillDown Then
         bFoundLitho = False
         bUseCuttingDrillDown = True
         
         Dim lithoX As Single
         Dim lithoDiff As Single
   
         'Check Lithology Overlay
         bFoundLithoOverlay = False
         
         If bUseInterpretiveLithology And gInterpretiveLithoVisibility Then
            If (X > (sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX)) And (X < (sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX)) Then
               If (Y > sglOffsetY) And (Y < picSketch.Height - sglMarginBottom) Then
                  
                  currentDepth = getDepthFromY(CDbl(Y))
                  
                     If Not adrOverlay Is Nothing Then
                     
                        '---
                        Dim sCOAuto As String
                        
                        sCOAuto = GetOverlayKeyByDepth(adrOverlay, currentDepth)
                     
                        If Trim(sCOAuto) <> "" Then
                     
                           If adrOverlay.RecordCount > 0 Then
                              adrOverlay.MoveFirst
                              adrOverlay.Find "COAuto=" & SqlChar(sCOAuto)
                              
                              If Not adrOverlay.EOF Then
                              
                                 picSketch.MousePointer = vbUpArrow
                                 
                                 bAllowDrillDown = True
                                 sDrillSection = "INTERPRETIVE_LITHO"
                                 sDrillID = CStr(currentDepth)
                                 
                                 'interpretive info but drilled down to cutting
                                 If bUseCuttingDrillDown Then
                                    sDrillSection = "CUTTING"
                                    sDrillID = setTooltipByCuttingXY(X, Y, True) 'tooltip set but will be replaced with litho's tooltip
                                 End If
                              
                                 sTxt = "I: "
                                 
                                 sTxt = sTxt & getLithologyNameByCode(adrOverlay("Lithology"))
                                 sTxt = sTxt & " "
                                 
'                                 If Not adrLU_Litho Is Nothing Then
'                                    If adrLU_Litho.RecordCount > 0 Then
'                                       adrLU_Litho.MoveFirst
'                                       adrLU_Litho.Find "Code=" & adrOverlay("Lithology")
'                                       If Not adrLU_Litho.EOF Then
'                                          sTxt = sTxt & adrLU_Litho("Description") & " "
'                                       End If
'                                    End If
'                                 End If
                                 
                                 sTxt = sTxt & "- (Depth " & Format(adrOverlay("TopDepth"), "0.0") & "-" & Format(adrOverlay("BottomDepth"), "0.0") & ")"
                                 picSketch.ToolTipText = sTxt
                                 
                                 bFoundLithoOverlay = True
                                 
                              End If
                           
                           End If
'
                        End If
                        '---
                     End If
               End If
            End If
         End If
   
         If Not bFoundLithoOverlay Then
            If (X > (sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX)) And (X < (sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX)) Then
               
               tooltipResultId = setTooltipByCuttingXY(X, Y, True)
               If tooltipResultId <> vbNullString Then
               
                  bFoundCutting = True
                  bAllowDrillDown = True
                  sDrillSection = "CUTTING"
                  sDrillID = tooltipResultId 'oCutting.CuttingID
                  picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
               
               End If

            End If   'If X > sglOffsetCoring Then
         
         End If   'If Not bFoundLithoOverlay Then


      End If


      If bIsVersion5_15 And Not HIDE_QLITH_LOG Then
      
         If Not bAllowDrillDown Then
         
            bFoundFTIR = False
            
               If (X > (sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX)) And (X < (sglOffsetX + (sglOffsetBitRun - sglOffsetX) * sglFactorX)) Then
                  If (Y > sglOffsetY) And (Y < picSketch.Height - sglMarginBottom) Then
                     
                     currentDepth = getDepthFromY(CDbl(Y))
                     
                     Dim adrMineralClone As ADODB.Recordset
                     Set adrMineralClone = oSketch.Minerals.Clone
                     
                     If Not adrMineralClone Is Nothing Then
                        If adrMineralClone.RecordCount > 0 Then
                           
                           adrMineralClone.MoveFirst
                           adrMineralClone.Filter = "(Depth <= " & currentDepth & " and DepthTo >= " & currentDepth & ")"
                           
                           If adrMineralClone.RecordCount > 0 Then
                           
                              bFoundFTIR = True
                              bAllowDrillDown = True
                              sDrillSection = "FTIR"
                              sDrillID = adrMineralClone("WFTIRAuto")
                              picSketch.MousePointer = vbNormal
                              
                              
                              sTxt = getLithologyNameByCode(adrMineralClone("Lithology"))
                              sTxt = sTxt & " - (Depth " & Format(adrMineralClone("Depth"), "0.0") & "-" & Format(adrMineralClone("DepthTo"), "0.0") & ")"
                              picSketch.ToolTipText = sTxt
               
                           End If
                           
                           adrMineralClone.Filter = adFilterNone
                        End If
                     End If
                     
                  End If
                  
               End If
         
         End If
      
      End If

      'Check Deviation
      '---------------
      If Not bAllowDrillDown Then
         bFoundDeviation = False
   
         Dim dblProximity As Double
         dblProximity = sTwipsPerPixelX3
   
         If (X > (sglOffsetX + (sglOffsetDeviation - sglOffsetX) * sglFactorX)) And (X < (sglOffsetX + (sglOffsetLogging - sglOffsetX) * sglFactorX)) Then
            If oSketch.SurveyPoints.Count > 0 Then
   
               Dim dblDivDiff As Double
               Dim dblDivX As Double
               
               For Each oDeviation In oSketch.SurveyPoints
   
                  dblDivX = (sglOffsetX + (sglOffsetDeviation - sglOffsetX) * sglFactorX)
                  If ((X >= oDeviation.X - oDeviation.Width - dblProximity) And (X <= oDeviation.X + oDeviation.Width + dblProximity)) Then
                     If ((Y >= oDeviation.Y - oDeviation.Height - dblProximity) And (Y <= oDeviation.Y + oDeviation.Height + dblProximity)) Then
                        bFoundDeviation = True
   '
                        bAllowDrillDown = True
                        sDrillSection = "DEVIATION"
                        sDrillID = oDeviation.SurveyPointID
   '
                        picSketch.MousePointer = vbUpArrow
                        
                        If oDeviation.Comments <> "" Then
                           sTxt = oDeviation.Comments
                        Else
                           sTxt = "Deviation"
                        End If
                        sTxt = sTxt & " - (Depth " & Format(oDeviation.MeasuredDepth, "0.0") & ", Inclination " & Format(oDeviation.Inclination, "0.00") & ")"
   
                        picSketch.ToolTipText = sTxt
                        picSketch.ToolTipText = sTxt
                           
                        Exit For
                     End If
                  End If
               Next  'For Each oCoring In mcolCorings
   
            End If   'If mcolCorings.Count > 0 Then
         End If   'If X > sglOffsetCoring Then
      End If
   
   End If
   
   'Check Gas
   '----------
Dim GasCollection As CGases
Dim sngTempGasOffset As Single

   If Not bAllowDrillDown Then
      bFoundGas = False
      
      If bShowGas Then
         Set GasCollection = oSketch.Gases
         sngTempGasOffset = sglOffsetGas
      Else
         Set GasCollection = oSketch.MLGases
         sngTempGasOffset = sglOffsetMLGas
      End If
      
      If X > (sglOffsetX + (sngTempGasOffset - sglOffsetX) * sglFactorX) Then
         If GasCollection.Count > 0 Then
            
            For Each oGas In GasCollection
               If oGas.GasType = "PK" Or oGas.GasType = "TG" Then
                  If X >= oGas.X And X <= (oGas.X + oGas.Width) Then
                     If Y >= oGas.Y And Y <= (oGas.Y + oGas.Height) Then
                        bFoundGas = True
                        
                        bAllowDrillDown = False 'True
                        'sDrillSection = "GAS"
                        'sDrillID = oGas.GasID
                        sDrillSection = ""
                        sDrillID = ""
                        
                        picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                        sTxt = ""
                        'If oGas.GasBottomDepth = oGas.GasTopDepth Then
                           'picSketch.ToolTipText = "Gas Peak - " & Format$(oGas.TotalGas) & "%" & " - (Depth " & Format(oGas.GasTopDepth, "0.0") & ")"
                           If oGas.GasType = "PK" Then
                              sTxt = "Gas Peak: "
                           Else
                              sTxt = "Trip Gas: "
                           End If
                           sTxt = sTxt & Format$(oGas.TotalGas) & " " & cu.Label("Gas_Table", "Total_Gas")
                           If oGas.C1 <> 0 Then
                              sTxt = sTxt & "; C1-" & oGas.C1
                           End If
                           If oGas.C2 <> 0 Then
                              sTxt = sTxt & "; C2-" & oGas.C2
                           End If
                           If oGas.C3 <> 0 Then
                              sTxt = sTxt & "; C3-" & oGas.C3
                           End If
                           If oGas.iC4 <> 0 Then
                              sTxt = sTxt & "; iC4-" & oGas.iC4
                           End If
                           If oGas.nC4 <> 0 Then
                              sTxt = sTxt & "; nC4-" & oGas.nC4
                           End If
                           If oGas.iC5 <> 0 Then
                              sTxt = sTxt & "; iC5-" & oGas.iC5
                           End If
                           If oGas.nC5 <> 0 Then
                              sTxt = sTxt & "; nC5-" & oGas.nC5
                           End If
                        If oGas.GasBottomDepth = oGas.GasTopDepth Then
                           
                           sTxt = sTxt & " (Depth " & Format(oGas.GasTopDepth, "0.0") & ")"
                           'picSketch.ToolTipText = sTxt
                        Else
                           'picSketch.ToolTipText = "Gas Peak - " & Format$(oGas.TotalGas) & "%" & " - (Depth " & Format(oGas.GasTopDepth, "0.0") & "-" & Format(oGas.GasBottomDepth, "0.0") & ")"
                           'If oGas.GasType = "PK" Then
                           '   picSketch.ToolTipText = "Gas Peak - " & Format$(oGas.TotalGas) & " " & cu.Label("Gas_Table", "Total_Gas") & " - (Depth " & Format(oGas.GasTopDepth, "0.0") & "-" & Format(oGas.GasBottomDepth, "0.0") & ")"
                           'Else
                           '   picSketch.ToolTipText = "Trip Gas - " & Format$(oGas.TotalGas) & " " & cu.Label("Gas_Table", "Total_Gas")
                           '
                           'End If
                           sTxt = sTxt & " (Depth " & Format(oGas.GasTopDepth, "0.0") & "-" & Format(oGas.GasBottomDepth, "0.0") & ")"
                        End If
                        picSketch.ToolTipText = sTxt
                        Exit For
                     End If
                  End If   'If X >= oGas.X And X <= (oGas.X + oGas.Width) Then
               End If   'If oGas.GasType = "PK" Then
            Next  'For Each oGas In mcolGases
            
            If Not bFoundGas Then
               For Each oGas In GasCollection
                  If oGas.GasType <> "PK" And oGas.GasType <> "TG" Then
                  '(sglOffsetX + (sglOffsetGas - sglOffsetX) * sglFactorX)
                     'If x >= sglOffsetGas And x <= (sglOffsetGas + (Screen.TwipsPerPixelY * 31)) Then
                     If X <= sglOffsetX + ((sngTempGasOffset + (Screen.TwipsPerPixelY * 31)) - sglOffsetX) * sglFactorX Then
                        If Y >= oGas.Y And Y <= (oGas.Y + oGas.Height) Then
                           bFoundGas = True
                           
                           bAllowDrillDown = False 'True
                           'sDrillSection = "GAS"
                           'sDrillID = oGas.GasID
                           sDrillSection = ""
                           sDrillID = ""
                           
                           picSketch.MousePointer = vbDefault 'UpArrow 'vbCrosshair   'vbArrowQuestion
                           'picWellGraphic.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                           'If oGas.GasType = "BG" Then
                           'picSketch.ToolTipText = "Background Gas - " & Format$(oGas.TotalGas) & "%" & " - (Depth " & Format(oGas.GasTopDepth, "0.0") & "-" & Format(oGas.GasBottomDepth, "0.0") & ")"
                           If bShowGas Then
                              sTxt = "Background Gas: " & Format$(oGas.TotalGas) & " " & cu.Label("Gas_Table", "Total_Gas")
                           Else
                              sTxt = "Gas Curve: " & Format$(oGas.TotalGas) & " " & cu.Label("tblMLGasData", "TotalGas")
                           End If
                           
                           If oGas.C1 <> 0 Then
                              sTxt = sTxt & "; C1-" & oGas.C1
                           End If
                           If oGas.C2 <> 0 Then
                              sTxt = sTxt & "; C2-" & oGas.C2
                           End If
                           If oGas.C3 <> 0 Then
                              sTxt = sTxt & "; C3-" & oGas.C3
                           End If
                           If oGas.iC4 <> 0 Then
                              sTxt = sTxt & "; iC4-" & oGas.iC4
                           End If
                           If oGas.nC4 <> 0 Then
                              sTxt = sTxt & "; nC4-" & oGas.nC4
                           End If
                           If oGas.iC5 <> 0 Then
                              sTxt = sTxt & "; iC5-" & oGas.iC5
                           End If
                           If oGas.nC5 <> 0 Then
                              sTxt = sTxt & "; nC5-" & oGas.nC5
                           End If
                           
                           If bShowGas Then
                              sTxt = sTxt & " (Depth " & Format(oGas.GasTopDepth, "0.0") & "-" & Format(oGas.GasBottomDepth, "0.0") & ")"
                           Else
                              sTxt = sTxt & " (Depth " & Format(oGas.LagDepthMD, "0.0") & ")"
                           End If
                           picSketch.ToolTipText = sTxt
                           'End If
                           Exit For
                        End If
                     End If
                  End If   'If oGas.GasType <> "PK" Then
               Next  'For Each oGas In mcolGases
            End If   'If Not bFoundGas Then
            
         End If   'If mcolGases.Count > 0 Then
      End If   'If X > sglOffsetGas Then
   End If
   
   
   'Check Hydrocarbon Fluorescence Shows
   '-------------------------------------
   If Not bAllowDrillDown Then
      bFoundFluro = False

      If X > (sglOffsetX + (sglOffsetFluroShows - sglOffsetX) * sglFactorX) Then 'sglOffsetFluroShows Then
         If oSketch.Fluros.Count > 0 Then
            
            For Each oFluro In oSketch.Fluros
               If X >= oFluro.X And X <= (oFluro.X + oFluro.Width) Then
                  If Y >= oFluro.Y And Y <= (oFluro.Y + oFluro.Height) Then
                     bFoundFluro = True
                     
                     bAllowDrillDown = True
                     sDrillSection = "CUTTING"
                     sDrillID = oFluro.CuttingID
                     
                     picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion
                     If oFluro.Summary <> "" Then
                        sTxt = oFluro.Summary
                     Else
                        sTxt = "Hydrocarbon Show - " & oFluro.Fluro & "%"
                     End If
                     sTxt = sTxt & " - (Depth " & Format(oFluro.IntervalTopDepth, "0.0") & "-" & Format(oFluro.IntervalBottomDepth, "0.0") & ")"
                     
                     picSketch.ToolTipText = sTxt
                     Exit For
                  End If
               End If
            Next  'For Each oFluro In mcolFluros
         
         End If   'If mcolFluros.Count > 0 Then
      End If   'If X > sglOffsetFluroShows Then
   End If
   
exit_sub:
   If (Not bFoundLesson) And (Not bFoundSidetrack) And (Not bFoundPlug) And (Not bFoundLogSuite) And _
        (Not bFoundFormation) And (Not bFoundCasing) And (Not bFoundCoring) And (Not bFoundCutting) And _
        (Not bFoundGas) And (Not bFoundTarget) And (Not bFoundBitRun) And (Not bFoundFluro) And _
        (Not bFoundLWDRun) And (Not bFoundLitho) And (Not bFoundDeviation) And (Not bFoundLithoOverlay) And _
        (Not bFoundFTIR) Then
      bAllowDrillDown = False
      picSketch.ToolTipText = ""
      picSketch.MousePointer = vbDefault
   End If

    Exit Sub

err_handler:
    ThisModule = Me.Name & "picSketch_MouseMove"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub

End Sub

Private Function setTooltipByCuttingXY(X As Single, Y As Single, Optional ignoreX As Boolean = False) As String
   'ignoreX is for cutting tooltip that called by lithology
Dim oCutting As CCutting
Dim sTxt As String
Dim resultId As String

   resultId = vbNullString
   
   If oSketch.Cuttings.Count > 0 Then
      For Each oCutting In oSketch.Cuttings
         If (X >= oCutting.X And X <= (oCutting.X + oCutting.Width) Or ignoreX) Then
            If Y >= oCutting.Y And Y <= (oCutting.Y + oCutting.Height) Then
               
               resultId = oCutting.CuttingID
'               bFoundCutting = True
'
'               bAllowDrillDown = True
'               sDrillSection = "CUTTING"
'               sDrillID = oCutting.CuttingID
'
'               picSketch.MousePointer = vbUpArrow 'vbCrosshair   'vbArrowQuestion

               If oCutting.Summary <> "" Then
                  sTxt = oCutting.Summary
               Else
                  sTxt = "Cutting"
               End If
               sTxt = sTxt & " - (Depth " & Format(oCutting.IntervalTopDepth, "0.0") & "-" & Format(oCutting.IntervalBottomDepth, "0.0") & ")"
               
               picSketch.ToolTipText = sTxt
               Exit For
            End If
         End If
      Next
   End If
   
   setTooltipByCuttingXY = resultId
End Function


Private Function GetElipsoid(ByVal EllipsoidID As String) As String
Dim sSql As String
Dim sEllipsoid As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sEllipsoid = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT Ellipsoid " _
      & " FROM LU_Geodetic_Ellipsoid " _
      & " WHERE Ellipsoid_ID = " & EllipsoidID 'SqlChar(EllipsoidID)
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.fields("ELlipsoid").value) Then
         sEllipsoid = rsTemp.fields("ELlipsoid").value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetElipsoid = sEllipsoid
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Private Function GetGeodeticDatum(ByVal DatumID As String) As String
Dim sSql As String
Dim sDatum As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sDatum = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT Geodetic_Datum " _
      & " FROM LU_Geodetic_Datum " _
      & " WHERE Datum_ID = " & DatumID  'SqlChar(EllipsoidID)
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.fields("Geodetic_Datum").value) Then
         sDatum = rsTemp.fields("Geodetic_Datum").value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetGeodeticDatum = sDatum
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetGeodeticDatum"
   Resume exit_function
   
End Function


Public Sub GetWellData()
Dim sSql As String
Dim sSetting As String

   On Error GoTo err_handler
    
   OpenSettingsRS sLocalPath
   sSetting = GetSettingFromRS(App.Title, "WellSketchZoom", Current.Well.HoleID, "1")
   sZoomFactor = val(sSetting)
   If sZoomFactor <= 1 Then
      sZoomFactor = 1
   ElseIf sZoomFactor >= 4 Then
      sZoomFactor = 4
   End If
   UpdateSettingInRS App.Title, "WellSketchZoom", Current.Well.HoleID, Format(sZoomFactor, "0.0")
   SaveSettingsRS
   CloseSettingsRS
   
   If sZoomFactor > 1 Then
      tbrSketch.Buttons("ZoomOut").Enabled = True
      VScrollView.Enabled = True
      VScrollView.value = 0
   Else
      tbrSketch.Buttons("ZoomOut").Enabled = False
      VScrollView.Enabled = False
   End If
   
   If sZoomFactor >= 4 Then
      tbrSketch.Buttons("ZoomIn").Enabled = False
   Else
      tbrSketch.Buttons("ZoomIn").Enabled = True
   End If
    
    
   Set oSketch.Sidetracks = New CSidetracks
    

   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit

   RWEB_Open
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = "SELECT Well,Contract_Operator,Location,Permit,Spud_Date,Class_Name AS Status,Planned_TD,Rig_Name,Water_Depth,Rig_RT_Above_Datum,Post_Drill_TD, "
      sSql = sSql & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, "
      sSql = sSql & " UTM_Zone, Ellipsoid_ID, Cost_Code, GL_Elevation, Datum_ID "
      sSql = sSql & " FROM  Well_Table, LU_Well_Classification "
      sSql = sSql & " WHERE Seq = " & SqlGUID(Current.Well.ID)
      sSql = sSql & " AND Well_Table.StatusID = LU_Well_Classification.WellClassID (+) "
   Else
      sSql = "SELECT Well,Contract_Operator,Location,Permit,Spud_Date,Class_Name AS 'Status',Planned_TD,Rig_Name,Water_Depth,Rig_RT_Above_Datum,Post_Drill_TD ," _
         & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, " _
         & " UTM_Zone, Ellipsoid_ID, Cost_Code, GL_Elevation, Datum_ID " _
         & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) " _
         & " WHERE Seq = " & SqlGUID(Current.Well.ID)
   End If
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs.ActiveConnection = Nothing
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         On Error Resume Next
         oSketch.Well.WellID = Current.Well.ID
         
         oSketch.Well.ProjectName = Current.Project.Name
         
         If Not IsNull(rs.fields("Well").value) Then
            oSketch.Well.WellName = rs.fields("Well").value
         Else
            oSketch.Well.WellName = ""
         End If
         
         If Not IsNull(rs.fields("Contract_Operator").value) Then
            oSketch.Well.ContractOperator = rs.fields("Contract_Operator").value
         Else
            oSketch.Well.ContractOperator = ""
         End If
         
         If Not IsNull(rs.fields("Location").value) Then
            oSketch.Well.Location = rs.fields("Location").value
         Else
            oSketch.Well.Location = ""
         End If
         
         'ARS-20130701
         If Not IsNull(rs.fields("Permit").value) Then
            oSketch.Well.Permit = rs.fields("Permit").value
         Else
            oSketch.Well.Permit = ""
         End If
         
'         If Not IsNull(rs.fields("Licence_Number").value) Then ' Permit").Value) Then
'            oSketch.Well.Permit = rs.fields("Licence_Number").value
'         Else
'            oSketch.Well.Permit = ""
'         End If
         
         If Not IsNull(rs.fields("Spud_Date").value) Then
            oSketch.Well.SpudDate = rs.fields("Spud_Date").value
            oSketch.Well.HasSpudDate = True
         Else
            oSketch.Well.SpudDate = Null ' "unknown" 'vbNull ' "unknown"
            oSketch.Well.HasSpudDate = False
         End If
         
         If Not IsNull(rs.fields("Status").value) Then
            oSketch.Well.Status = UCase(rs.fields("Status").value)
         Else
            oSketch.Well.Status = ""
         End If
         
         If Not IsNull(rs.fields("Rig_Name").value) Then
            oSketch.Well.RigName = rs.fields("Rig_Name").value
         Else
            oSketch.Well.RigName = ""
         End If
         
         If Not IsNull(rs.fields("Lat_Deg").value) Then
            oSketch.Well.LatDeg = rs.fields("Lat_Deg").value
         Else
            oSketch.Well.LatDeg = 0
         End If
   
         If Not IsNull(rs.fields("Lat_Min").value) Then
            oSketch.Well.LatMin = rs.fields("Lat_Min").value
         Else
            oSketch.Well.LatMin = 0
         End If
         
         If Not IsNull(rs.fields("Lat_Sec").value) Then
            oSketch.Well.LatSec = rs.fields("Lat_Sec").value
         Else
            oSketch.Well.LatSec = 0
         End If
         
         If Not IsNull(rs.fields("Long_Deg").value) Then
            oSketch.Well.LongDeg = rs.fields("Long_Deg").value
         Else
            oSketch.Well.LongDeg = 0
         End If
         
         If Not IsNull(rs.fields("Long_Min").value) Then
            oSketch.Well.LongMin = rs.fields("Long_Min").value
         Else
            oSketch.Well.LongMin = 0
         End If
         
         If Not IsNull(rs.fields("Long_Sec").value) Then
            oSketch.Well.LongSec = rs.fields("Long_Sec").value
         Else
            oSketch.Well.LongSec = 0
         End If
         
         If Not IsNull(rs.fields("Easting").value) Then
            oSketch.Well.Easting = rs.fields("Easting").value
         Else
            oSketch.Well.Easting = 0
         End If
         
         If Not IsNull(rs.fields("Northing").value) Then
            oSketch.Well.Northing = rs.fields("Northing").value
         Else
            oSketch.Well.Northing = 0
         End If
         
         'If Not IsNull(rs.Fields("Northing").Value) Then
         '   oSketch.Well.Northing = rs.Fields("Northing").Value
         'Else
         '   oSketch.Well.Northing = 0
         'End If
         
         If Not IsNull(rs.fields("OffShore").value) Then
            oSketch.Well.OffShore = (rs.fields("OffShore").value <> 0)
         Else
            oSketch.Well.OffShore = False
         End If
         
         dTD = 0
         If Not IsNull(rs.fields("Planned_TD").value) Then
            dTD = cu.getX("Well_Table", "Planned_TD", rs.fields("Planned_TD").value)
         End If
         'sRig = rs.Fields("Rig_Name").Value
         dWaterDepth = 0
         If oSketch.Well.OffShore <> False Then
            If Not IsNull(rs.fields("Water_Depth").value) Then
                dWaterDepth = cu.getX("Well_Table", "Water_Depth", rs.fields("Water_Depth").value)
            End If
         Else
            If Not IsNull(rs.fields("GL_Elevation").value) Then
                dWaterDepth = cu.getX("Well_Table", "GL_Elevation", rs.fields("GL_Elevation").value)
            End If
         End If
         
         dAirGap = 0
         If Not IsNull(rs.fields("Rig_RT_Above_datum").value) Then
            dAirGap = cu.getX("Well_Table", "Rig_RT_Above_Datum", rs.fields("Rig_RT_Above_datum").value)
         End If
         dPostDrillTD = 0
         If Not IsNull(rs.fields("Post_Drill_TD").value) Then
            dPostDrillTD = cu.getX("Well_Table", "Post_Drill_TD", rs.fields("Post_Drill_TD").value)
         End If
      
         If Not IsNull(rs.fields("UTM_Zone").value) Then
            oSketch.Well.UTMZone = rs.fields("UTM_Zone").value
         Else
            oSketch.Well.UTMZone = ""
         End If
         
         If Not IsNull(rs.fields("Ellipsoid_ID").value) Then
            oSketch.Well.Ellipsoid = GetElipsoid(rs.fields("Ellipsoid_ID").value)
         Else
            oSketch.Well.Ellipsoid = ""
         End If
         
         If Not IsNull(rs.fields("Datum_ID").value) Then
            oSketch.Well.GeodeticDatum = GetGeodeticDatum(rs.fields("Datum_ID").value)
         Else
            oSketch.Well.GeodeticDatum = ""
         End If
         
         If Not IsNull(rs.fields("Cost_Code").value) Then
            oSketch.Well.AFECostCode = rs.fields("Cost_Code").value
         Else
            oSketch.Well.AFECostCode = ""
         End If
         
      End If
   End If
   ReleaseObject rs
   
   
Dim lSidetrack As Long
   RWEB_Open
   sSql = "SELECT ParentHoleID,Sidetrack,WellType,Lat_Deg,Lat_Min,Lat_Sec,Long_Deg,Long_Min,Long_Sec, " _
       & " Primary_Objective,Secondary_Objective,Seismic_Ref,DateTDReached,PlayType,Class_Name AS 'Status', " _
       & " Planned_TD_MDRT, Planned_TD_TVDSS, PostDrill_TD_MDRT, PostDrill_TD_TVDSS " _
       & " FROM tblSideTrack "
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = sSql & " ,LU_Well_Classification "
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
      sSql = sSql & " tblSideTrack.StatusID = LU_Well_Classification.WellClassID (+)"
   Else
      sSql = sSql & " LEFT OUTER JOIN LU_Well_Classification ON tblSideTrack.StatusID = LU_Well_Classification.WellClassID"
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
   End If
 'LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID
 
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs.ActiveConnection = Nothing
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.fields("Sidetrack").value) Then
             lSidetrack = rs.fields("Sidetrack").value
         End If
         
        If lSidetrack <> 0 Then
            If Not IsNull(rs.fields("Status").value) Then
               oSketch.Well.Status = UCase(rs.fields("Status").value)
            Else
               oSketch.Well.Status = ""
            End If
                
            dTD = 0
            If Not IsNull(rs.fields("Planned_TD_MDRT").value) Then
               dTD = cu.getX("tblSidetrack", "Planned_TD_MDRT", rs.fields("Planned_TD_MDRT").value)
            End If
            
            dPostDrillTD = 0
            If Not IsNull(rs.fields("PostDrill_TD_MDRT").value) Then
               dPostDrillTD = cu.getX("tblSidetrack", "PostDrill_TD_MDRT", rs.fields("PostDrill_TD_MDRT").value)
            End If
         End If
      End If
   End If
   
   RWEB_Close


   'Read Sidetrack info
   '--------------------
   'Set oSketch.Sidetracks = New CSidetracks
   
   GetSidetrackData
   
   
   'Get UserSet
   '============
   RWEB_Open
   sSql = "SELECT UserSetName FROM LU_UserSet WHERE UserSetID = " & Cur_UserSet
   ReleaseObject rs
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.fields("UserSetName").value) Then
             oSketch.Well.UserSet = rs.fields("UserSetName").value
         End If
      End If
   End If
   

   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetWellData"
   Resume exit_sub
   
End Sub


Private Sub GetSidetrackData()
Dim sSql As String
Dim oSidetrack As CSidetrack

   On Error GoTo err_handler
   
   Set rs = New ADODB.Recordset

   RWEB_Open
   sSql = "SELECT HoleID,WellID,ParentHoleID,Sidetrack,WellType,ko_depth,td_drillermd,ko_date,td_datetime " _
      & " FROM  tblSidetrack "
   sSql = sSql & " WHERE WellID = " & SqlGUID(Current.Well.ID)
   sSql = sSql & " AND ParentHoleID = " & SqlGUID(Current.Well.HoleID)
   sSql = sSql & " OR HoleID = " & SqlGUID(Current.Well.HoleID)
   rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
               
         Do While Not rs.EOF
            'If (Not IsNull(rs.Fields("Gas_Bottom_Depth").Value)) And (Not IsNull(rs.Fields("Gas_Top_Depth").Value)) And (Not IsNull(rs.Fields("Total_Gas").Value)) Then
               Set oSidetrack = New CSidetrack
               
               With oSidetrack
                  .SidetrackID = rs.fields("HoleID").value
                  .WellID = rs.fields("WellID").value
                  If Not IsNull(rs.fields("ParentHoleID").value) Then
                     .ParentHoleID = rs.fields("ParentHoleID").value
                  Else
                     .ParentHoleID = ""
                  End If
                  
                  If Not IsNull(rs.fields("Sidetrack").value) Then
                     .Sidetrack = (rs.fields("Sidetrack").value <> 0)
                  Else
                     .Sidetrack = False
                  End If
                  
                  If Not IsNull(rs.fields("WellType").value) Then
                     .WellType = rs.fields("WellType").value
                  Else
                     .WellType = "Main"
                  End If
                  
                  If Not IsNull(rs.fields("ko_depth").value) Then
                     .KickOffDepth = cu.getX("tblSidetrack", "ko_depth", rs.fields("ko_depth").value)
                  Else
                     .KickOffDepth = 0
                  End If
                  If Not IsNull(rs.fields("td_drillermd").value) Then
                     .DrillerMD = cu.getX("tblSidetrack", "td_drillermd", rs.fields("td_drillermd").value)
                  Else
                     .DrillerMD = 0
                  End If
               
                  If Not IsNull(rs.fields("ko_date").value) Then
                     .KickOffDate = rs.fields("ko_date").value
                  'Else
                  '   .KickOffDepth = ""
                  End If
               
                  If Not IsNull(rs.fields("td_datetime").value) Then
                     .TDDate = rs.fields("td_datetime").value
                  'Else
                  '   .KickOffDepth = ""
                  End If
               
               End With
               
               oSketch.Sidetracks.AddItem oSidetrack
            
            'End If
            rs.MoveNext
         Loop
         
      End If
   End If

   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetSidetrackData"
   Resume exit_sub
   
End Sub


Public Sub GetCasingData()
Dim sSql As String
Dim oCasing As CCasing
Dim sParentFilter As String
Dim lVar As Long

   On Error GoTo err_handler
   
   Set oSketch.Casings = New CCasings

   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT WCAuto, String, Shoe, Casing_OD, Hole_Size, Shoe_Depth_TVDRT, " _
      & " Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Depth, Casing_Top_Depth, Casing_Top_Depth_TVDRT, Casing_Comments, Hole_Comments " _
      & " FROM Well_Casing_Table " _
      & " WHERE HoleID = " & SqlGUID(Current.Well.HoleID)
   sSql = sSql & " AND CsgSetDateTime IS NOT NULL "
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND Shoe <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY Shoe"
   rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         Set oCasing = New CCasing
         oCasing.CasingID = rs.fields("WCAuto")
         If Not IsNull(rs.fields("String").value) Then
            oCasing.CasingString = rs.fields("String")
         End If
         If Not IsNull(rs.fields("Shoe").value) Then
            oCasing.Shoe = cu.getX("Well_Casing_Table", "Shoe", rs.fields("Shoe").value)
         End If
         If Not IsNull(rs.fields("Casing_OD").value) Then
            oCasing.CasingOuterDepth = cu.getX("Well_Casing_Table", "Casing_OD", rs.fields("Casing_OD").value)
         End If
         If Not IsNull(rs.fields("Hole_Size").value) Then
            oCasing.HoleSize = cu.getX("Well_Casing_Table", "Hole_Size", rs.fields("Hole_Size").value)
         End If
         If Not IsNull(rs.fields("Shoe_Depth_TVDRT").value) Then
            oCasing.ShoeDepthTVDRT = cu.getX("Well_Casing_Table", "Shoe_Depth_TVDRT", rs.fields("Shoe_Depth_TVDRT").value)
         End If
         
         If Not IsNull(rs.fields("Hole_Depth").value) Then
            oCasing.HoleDepth = cu.getX("Well_Casing_Table", "Hole_Depth", rs.fields("Hole_Depth").value)
         End If
         
         If Not IsNull(rs.fields("Hole_Depth_TVDRT").value) Then
            oCasing.HoleDepthTVDRT = cu.getX("Well_Casing_Table", "Hole_Depth_TVDRT", rs.fields("Hole_Depth_TVDRT").value)
         End If
         
         If Not IsNull(rs.fields("Integrity_Test").value) Then
            oCasing.IntegrityTest = cu.getX("Well_Casing_Table", "Integrity_Test", rs.fields("Integrity_Test").value)
         Else
            oCasing.IntegrityTest = 0
         End If
         
         If Not IsNull(rs.fields("Test_Depth").value) Then
            oCasing.IntegrityTestDepth = cu.getX("Well_Casing_Table", "Test_Depth", rs.fields("Test_Depth").value)
         Else
            oCasing.IntegrityTestDepth = 0
         End If
         
         If Not IsNull(rs.fields("Casing_Top_Depth").value) Then
            oCasing.TopDepth = cu.getX("Well_Casing_Table", "Casing_Top_Depth", rs.fields("Casing_Top_Depth").value)
         Else
            oCasing.TopDepth = 0
         End If
         
         If Not IsNull(rs.fields("Casing_Top_Depth_TVDRT").value) Then
            oCasing.TopDepthTVDRT = cu.getX("Well_Casing_Table", "Casing_Top_Depth_TVDRT", rs.fields("Casing_Top_Depth_TVDRT").value)
         Else
            oCasing.TopDepthTVDRT = 0
         End If
         
         'AS-20151015
         oCasing.Comments = "" & rs.fields("Casing_Comments").value
         oCasing.HoleComments = "" & rs.fields("Hole_Comments").value
         
         oSketch.Casings.AddItem oCasing
         
         rs.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetCasingData"
   Resume exit_sub
   Resume
End Sub


Public Sub GetLoggingData()
Dim sSql As String
Dim oLogSuite As CLoggingSuite
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.LogSuites = New CLoggingSuites
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = "SELECT HoleID,WH.WHAuto,Suite,MAX(Log_From_Depth) AS MaxDepth, MIN(Log_To_Depth) AS MinDepth "
      sSql = sSql & " FROM Wireline_Header_Table WH, Wireline_Run_Table WR "
      sSql = sSql & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID)
      sSql = sSql & " AND WH.WHAuto = WR.WHAuto "
   Else
      sSql = "SELECT HoleID,WH.WHAuto,Suite,MAX(Log_From_Depth) AS MaxDepth, MIN(Log_To_Depth) AS MinDepth, MIN(Log_From_Depth) As MinDepth2, MAX(Log_To_Depth) As MaxDepth2 " _
         & " FROM (Wireline_Header_Table WH INNER JOIN Wireline_Run_Table WR on WH.WHAuto = WR.WHAuto) " _
         & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID)
   End If
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar))
         'sParentFilter = sParentFilter & " AND Log_From_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
         sParentFilter = sParentFilter & " AND Log_To_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   sSql = sSql & " GROUP BY HoleID,Suite,WH.WHAuto ORDER BY Suite"
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   '// TODO: Get Maximum and Minimum for depth
   If Not rs.EOF Then
      Dim dblMax As Double, dblMin As Double
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("MinDepth").value)) And (Not IsNull(rs.fields("MaxDepth").value)) Then
            Set oLogSuite = New CLoggingSuite
            
            If rs.fields("HoleID") = Current.Well.HoleID Then
               oLogSuite.ThisHole = True
            Else
               oLogSuite.ThisHole = False
            End If
            
            oLogSuite.SuiteID = rs.fields("WHAuto").value
            If (Not IsNull(rs.fields("Suite").value)) Then
               oLogSuite.SuiteNo = rs.fields("Suite").value
            Else
               oLogSuite.SuiteNo = 0
            End If
            
            'Define minimum and maximum
            dblMin = IIf(rs.fields("MinDepth") < rs.fields("MinDepth2"), rs.fields("MinDepth"), rs.fields("MinDepth2"))
            dblMax = IIf(rs.fields("MaxDepth") > rs.fields("MaxDepth2"), rs.fields("MaxDepth"), rs.fields("MaxDepth2"))
            
            oLogSuite.MinDepth = cu.getX("Wireline_Run_Table", "Log_To_Depth", dblMin)
            oLogSuite.MaxDepth = cu.getX("Wireline_Run_Table", "Log_From_Depth", dblMax)
            
            'oLogSuite.MinDepth = cu.getX("Wireline_Run_Table", "Log_To_Depth", rs.Fields("MinDepth").Value)
            'oLogSuite.MaxDepth = cu.getX("Wireline_Run_Table", "Log_From_Depth", rs.Fields("MaxDepth").Value)
            If oLogSuite.MaxDepth < oLogSuite.MinDepth Then
               sngVar = oLogSuite.MinDepth
               oLogSuite.MinDepth = oLogSuite.MaxDepth
               oLogSuite.MaxDepth = sngVar
            End If
            oSketch.LogSuites.AddItem oLogSuite
         End If
         rs.MoveNext
      Loop
      
   End If
   
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetLoggingData"
   Resume exit_sub
   
End Sub


Private Sub DrawTriangleLeft(ByVal picWellGraphic As Object, ByRef CurrentX As Single, ByRef CurrentY As Single)
Dim iVar As Integer

   For iVar = 4 To 2 Step -1
      picWellGraphic.Line (CurrentX, CurrentY)-(CurrentX, CurrentY - Screen.TwipsPerPixelY * iVar)  ', , B
      picWellGraphic.Line (CurrentX, CurrentY - Screen.TwipsPerPixelY * iVar)-(CurrentX - Screen.TwipsPerPixelX * iVar, CurrentY)
      picWellGraphic.Line (CurrentX - Screen.TwipsPerPixelX * iVar, CurrentY)-(CurrentX, CurrentY)
   Next iVar
    
End Sub

Private Sub DrawTriangleRight(ByVal picWellGraphic As Object, ByRef CurrentX As Single, ByRef CurrentY As Single)
Dim iVar As Integer

   For iVar = 4 To 2 Step -1
      picWellGraphic.Line (CurrentX, CurrentY)-(CurrentX, CurrentY - Screen.TwipsPerPixelY * iVar)  ', , B
      picWellGraphic.Line (CurrentX, CurrentY - Screen.TwipsPerPixelY * iVar)-(CurrentX + Screen.TwipsPerPixelX * iVar, CurrentY)
      picWellGraphic.Line (CurrentX + Screen.TwipsPerPixelX * iVar, CurrentY)-(CurrentX, CurrentY)
   Next iVar
   
End Sub


Public Sub GetCoringData()
Dim sSql As String
Dim oCoring As CCoring
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.Corings = New CCorings

   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT HoleID,CHAuto,Core_Number,Start_Depth, End_Depth " _
      & " FROM Core_Header_Table " _
      & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID)
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND End_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY Core_Number"
   
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("Start_Depth").value)) And (Not IsNull(rs.fields("End_Depth").value)) Then
            Set oCoring = New CCoring
            
            If rs.fields("HoleID").value <> Current.Well.HoleID Then
               oCoring.ThisHole = False
            Else
               oCoring.ThisHole = True
            End If
            
            oCoring.CoreID = rs.fields("CHAuto").value
            If (Not IsNull(rs.fields("Core_Number").value)) Then
               oCoring.CoreNo = rs.fields("Core_Number").value
            Else
               oCoring.CoreNo = "0"
            End If
            oCoring.MinDepth = cu.getX("Core_Header_Table", "Start_Depth", rs.fields("Start_Depth").value)
            oCoring.MaxDepth = cu.getX("Core_Header_Table", "End_Depth", rs.fields("End_Depth").value)
            If oCoring.MaxDepth < oCoring.MinDepth Then
               sngVar = oCoring.MinDepth
               oCoring.MinDepth = oCoring.MaxDepth
               oCoring.MaxDepth = sngVar
            End If
            oSketch.Corings.AddItem oCoring
         End If
         rs.MoveNext
      Loop
      
   End If
   
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetCoringData"
   Resume exit_sub
   
End Sub

Private Function GetLithoOverlayData(ByVal pHoleId As String, ByVal pUserId As String) As ADODB.Recordset
'ARS-20130712
   Dim objOverlay As LithologyOverlay
   
   Set objOverlay = New LithologyOverlay
   
   RWEB_Open
   
   Set adrOverlay = objOverlay.GetOverlayData(cnRweb, pHoleId, pUserId)
    
   RWEB_Close
   
   If Not adrOverlay Is Nothing Then
      If adrOverlay.State = adStateOpen Then
         
         If adrOverlay.RecordCount > 0 Then
         
            adrOverlay.MoveFirst
            Do While Not adrOverlay.EOF
               adrOverlay("TopDepth") = cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", adrOverlay("TopDepth"))
               adrOverlay("BottomDepth") = cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", adrOverlay("BottomDepth"))
            
               adrOverlay.MoveNext
            Loop
         
         End If
         
         Set GetLithoOverlayData = adrOverlay
         
      End If
   End If
   
End Function

Public Sub GetLithoData()
'ARS-20130411
'adapted from TvsD Project

    'get cutting litho
    Dim sSql As String
'    Dim oLitho As CLitho
    Dim sParentFilter As String
    Dim lVar As Integer

    'Set rsLithos = New ADODB.Recordset
    Set oSketch.Lithologies = New ADODB.Recordset
    
    RWEB_Open

    sSql = "Select B.CLAuto, B.CDAuto, B.Seq, B.Lithology, B.Lithology_pc from "
    sSql = sSql & "Cuttings_Lithology_Table as B INNER JOIN Cuttings_Description_Header_Table as A "
    sSql = sSql & "ON B.CDAuto = A.CDAuto where A.HoleId = " & SqlGUID(Current.Well.HoleID)

    sParentFilter = ""
    If UBound(ParentHoles, 2) > 0 Then
        For lVar = 1 To UBound(ParentHoles, 2)
            sParentFilter = sParentFilter _
               & " OR (A.HoleID = " & SqlChar(ParentHoles(1, lVar)) _
               & " AND A.Interval_Bottom_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
        Next
    End If
    sSql = sSql & sParentFilter

    oSketch.Lithologies.open sSql, cnRweb, CursorTypeEnum.adOpenForwardOnly, LockTypeEnum.adLockReadOnly, CommandTypeEnum.adCmdText
    Set oSketch.Lithologies.ActiveConnection = Nothing
    RWEB_Close
    
End Sub


Public Sub GetFTIRData()
'ARS-20140514

   'get cutting litho
    Dim sSql As String
    'Dim rsLithos As ADODB.Recordset
    Dim oLitho As CLitho
    Dim sParentFilter As String
    Dim lVar As Integer

    Set oSketch.Minerals = New ADODB.Recordset
    RWEB_Open

    sSql = "Select WFTIRAuto, HoleID, Depth, Depth as DepthTo, Lithology FROM Well_FTIR "
    sSql = sSql & "WHERE HoleID = " & SqlGUID(Current.Well.HoleID)

    sParentFilter = ""
    If UBound(ParentHoles, 2) > 0 Then
        For lVar = 1 To UBound(ParentHoles, 2)
            sParentFilter = sParentFilter _
               & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
               & " AND Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
        Next
    End If
    sSql = sSql & sParentFilter

    sSql = sSql & " order by Depth"
   
    oSketch.Minerals.open sSql, cnRweb, CursorTypeEnum.adOpenForwardOnly, LockTypeEnum.adLockBatchOptimistic, CommandTypeEnum.adCmdText
    Set oSketch.Minerals.ActiveConnection = Nothing
    RWEB_Close
    
    
    'convert Depth value into current active UnitSystem's value
    If Not oSketch.Minerals Is Nothing Then
      If oSketch.Minerals.RecordCount > 0 Then
         oSketch.Minerals.MoveFirst
         Do While Not oSketch.Minerals.EOF
            oSketch.Minerals("Depth") = cu.getX("Well_Table", "Water_Depth", oSketch.Minerals("Depth"))
            oSketch.Minerals.MoveNext
         Loop
      End If
    End If
    
    
    '---- Manipulate DepthTo value ---
    'DepthTo is Depth of row N+1.
    'Last row's DepthTo is taken from TD
    Dim adrClone As ADODB.Recordset
    
    If Not oSketch.Minerals Is Nothing Then
      If oSketch.Minerals.RecordCount > 0 Then
      
         Set adrClone = oSketch.Minerals.Clone
         
         oSketch.Minerals.MoveFirst
         Do While Not oSketch.Minerals.EOF
         
            If oSketch.Minerals.AbsolutePosition < oSketch.Minerals.RecordCount Then
               adrClone.AbsolutePosition = oSketch.Minerals.AbsolutePosition + 1
               oSketch.Minerals("DepthTo") = adrClone("Depth")
            End If
         
            oSketch.Minerals.MoveNext
         Loop
         
         oSketch.Minerals.MoveLast
         oSketch.Minerals("DepthTo") = dPostDrillTD
         
      End If
    End If
    
    Set adrClone = Nothing
    
End Sub

Public Sub GetCuttingsData()
Dim sSql As String
Dim oCutting As CCutting
Dim oFluro As CFluro
Dim sngVar As Single
Dim sngMaxInterval As Single
Dim lVar As Long
Dim sParentFilter As String
Dim DataArr() As Variant
Dim lnRecs As Long
'Dim sTimeStart As Single
'Dim sTimeEnd As Single

   On Error GoTo err_handler
   
   Set oSketch.Cuttings = New CCuttings
   Set oSketch.Fluros = New CFluros
   
   sngMaxInterval = 0
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = "SELECT HoleID,CDAuto,Sample_Interval, Interval_Bottom_Depth, Interval_Top_Depth,Summary, " _
         & "  (SELECT     MAX(Cuttings_Lithology_Table.Fluorescence_PC)" _
         & "      FROM  Cuttings_Lithology_Table " _
         & "      WHERE Cuttings_Lithology_Table.CDAuto = CuttingsDescriptionHeaderTable.CDAuto) AS MaxFluro " _
         & " FROM CuttingsDescriptionHeaderTable " _
         & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID)
   Else
      sSql = "SELECT HoleID,CDAuto,Sample_Interval, Interval_Bottom_Depth, Interval_Top_Depth,Summary, " _
         & "  (SELECT     MAX(Cuttings_Lithology_Table.Fluorescence_PC)" _
         & "      FROM  Cuttings_Lithology_Table " _
         & "      WHERE Cuttings_Lithology_Table.CDAuto = Cuttings_Description_Header_Table.CDAuto) AS MaxFluro " _
         & " FROM Cuttings_Description_Header_Table " _
         & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID)
   End If
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND Interval_Bottom_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter & " order by Interval_Top_Depth"
   
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
'sTimeStart = Timer
      DataArr = rs.GetRows
            
      lnRecs = UBound(DataArr, 2)
      For lVar = 0 To lnRecs
         Set oCutting = New CCutting
         With oCutting
            If DataArr(0, lVar) = Current.Well.HoleID Then
               .ThisHole = True
            'Else
            '   .ThisHole = False
            End If
            .CuttingID = DataArr(1, lVar)
            If Not IsNull(DataArr(2, lVar)) Then
               .SampleInterval = DataArr(2, lVar)
            End If
            .IntervalTopDepth = DataArr(4, lVar)
            .IntervalBottomDepth = DataArr(3, lVar)
            If Not IsNull(DataArr(5, lVar)) Then
               .Summary = DataArr(5, lVar)
            End If
            If Not IsNull(DataArr(6, lVar)) Then
               .Fluro = DataArr(6, lVar)
            End If
         End With
         
         oSketch.Cuttings.AddItem oCutting
      Next
   End If
'sTimeEnd = Timer
'Debug.Print "GetRows: " & vbTab & sTimeStart & vbTab & sTimeEnd & vbTab & (sTimeEnd - sTimeStart) & vbTab & lnRecs

'GoTo end_recordset
            
'   Set oSketch.Cuttings = New CCuttings
'
'   Set rs = New ADODB.Recordset
'   RWEB_Open
'
'   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
'      sSQL = "SELECT HoleID,CDAuto,Sample_Interval, Interval_Bottom_Depth, Interval_Top_Depth,Summary, " _
'         & "  (SELECT     MAX(Cuttings_Lithology_Table.Fluorescence_PC)" _
'         & "      FROM  Cuttings_Lithology_Table " _
'         & "      WHERE Cuttings_Lithology_Table.CDAuto = CuttingsDescriptionHeaderTable.CDAuto) AS MaxFluro " _
'         & " FROM CuttingsDescriptionHeaderTable " _
'         & " WHERE HoleId = " & SqlGUID(HoleId)
'   Else
'      sSQL = "SELECT HoleID,CDAuto,Sample_Interval, Interval_Bottom_Depth, Interval_Top_Depth,Summary, " _
'         & "  (SELECT     MAX(Cuttings_Lithology_Table.Fluorescence_PC)" _
'         & "      FROM  Cuttings_Lithology_Table " _
'         & "      WHERE Cuttings_Lithology_Table.CDAuto = Cuttings_Description_Header_Table.CDAuto) AS MaxFluro " _
'         & " FROM Cuttings_Description_Header_Table " _
'         & " WHERE HoleId = " & SqlGUID(HoleId)
'   End If
'   'build parent hole filter to make top-hole data visible (& read only!)
'   sParentFilter = ""
'   If UBound(ParentHoles, 2) > 0 Then
'      For lVar = 1 To UBound(ParentHoles, 2)
'         sParentFilter = sParentFilter _
'            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
'            & " AND Interval_Bottom_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
'      Next
'   End If
'   sSQL = sSQL & sParentFilter
'
'   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set rs.ActiveConnection = Nothing
'
'   If Not rs.EOF Then
'sTimeStart = Timer
'
'      Do While Not rs.EOF
'         If (Not IsNull(rs.Fields("Interval_Bottom_Depth").Value)) And (Not IsNull(rs.Fields("Interval_Top_Depth").Value)) Then
'            Set oCutting = New CCutting
'
'            With oCutting
'               If rs.Fields("HoleID").Value = HoleId Then
'                  .ThisHole = True
'               'Else
'               '   .ThisHole = False
'               End If
'
'               .CuttingID = rs.Fields("CDAuto").Value
'
'               If (Not IsNull(rs.Fields("Sample_Interval").Value)) Then
'                  .SampleInterval = rs.Fields("Sample_Interval").Value 'Abs(cu.getX("Cuttings_Description_Header_Table", "Sample_Interval", rs.Fields("Sample_Interval").Value))
'               'Else
'               '   .SampleInterval = 0
'               End If
'
'               'If .SampleInterval > sngMaxInterval Then
'               '   sngMaxInterval = .SampleInterval
'               'End If
'
'               .IntervalTopDepth = rs.Fields("Interval_Top_Depth").Value 'cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", rs.Fields("Interval_Top_Depth").Value)
'               .IntervalBottomDepth = rs.Fields("Interval_Bottom_Depth").Value 'cu.getX("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", rs.Fields("Interval_Bottom_Depth").Value)
'               'If .IntervalBottomDepth < .IntervalTopDepth Then
'               '   sngVar = .IntervalTopDepth
'               '   .IntervalTopDepth = .IntervalBottomDepth
'               '   .IntervalBottomDepth = sngVar
'               'End If
'
'               If (Not IsNull(rs.Fields("Summary").Value)) Then
'                  .Summary = Trim$(rs.Fields("Summary").Value)
'               'Else
'               '   .Summary = ""
'               End If
'
'               If (Not IsNull(rs.Fields("MaxFluro").Value)) Then
'                  .Fluro = rs.Fields("MaxFluro").Value
'               'Else
'               '   .Fluro = 0
'               End If
'               oSketch.Cuttings.AddItem oCutting
'
'            End With
'         End If
'         rs.MoveNext
'      Loop
end_recordset:
'sTimeEnd = Timer
'Debug.Print "Recordset: " & vbTab & sTimeStart & vbTab & sTimeEnd & vbTab & (sTimeEnd - sTimeStart)
'
'   End If
   
   'Conversions - Sample Interval
   For Each oCutting In oSketch.Cuttings
      With oCutting
         .SampleInterval = Abs(cu.getX("Cuttings_Description_Header_Table", "Sample_Interval", .SampleInterval))
         
         If StrComp(Left$(.Summary, 9), "no return", vbTextCompare) = 0 Then
            .NoReturn = True
         ElseIf StrComp(Left$(.Summary, 13), "not recovered", vbTextCompare) = 0 Then
            .NoReturn = True
         ElseIf StrComp(Left$(.Summary, 7), "no lith", vbTextCompare) = 0 Then
            .NoReturn = True
         ElseIf StrComp(Left$(.Summary, 8), "<no lith", vbTextCompare) = 0 Then
            .NoReturn = True
         End If
         
         If Not .NoReturn Then
            If .SampleInterval > sngMaxInterval Then
               sngMaxInterval = .SampleInterval
            End If
         End If
      End With
   Next
   
   'Conversions - Interval Top Depth
   For Each oCutting In oSketch.Cuttings
      With oCutting
         .IntervalTopDepth = cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", .IntervalTopDepth)
      End With
   Next
   
   'Conversions - Interval Bottom Depth
   'Also last pass check for Fluro
   For Each oCutting In oSketch.Cuttings
      With oCutting
         .IntervalBottomDepth = cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", .IntervalBottomDepth)
      
         If .IntervalBottomDepth < .IntervalTopDepth Then
            sngVar = .IntervalTopDepth
            .IntervalTopDepth = .IntervalBottomDepth
            .IntervalBottomDepth = sngVar
         End If
      
         If oCutting.Fluro <> 0 Then
            Set oFluro = New CFluro
            Set oFluro = oSketch.Fluros.Add(.CuttingID, .SampleInterval, .IntervalTopDepth, .IntervalBottomDepth, .Fluro, .Summary)
         End If
      End With
   Next
   
   
exit_sub:
   oSketch.MaxCuttingInterval = CLng(sngMaxInterval)
   If oSketch.MaxCuttingInterval < sngMaxInterval Then
      oSketch.MaxCuttingInterval = oSketch.MaxCuttingInterval + 1
   End If
   If oSketch.MaxCuttingInterval = 0 Then
      oSketch.MaxCuttingInterval = 10
   End If
   
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetCuttingsData"
   Resume exit_sub
   Resume Next
   
End Sub


Public Sub GetGasData()
Dim sSql As String
Dim oGas As CGas
Dim sngVar As Single
Dim sngMaxGas As Single
Dim sngMaxMLGas As Single
Dim lVar As Long
Dim sParentFilter As String

Dim GasCollection As CGases
Dim sSetting As String
Dim DataArr() As Variant
Dim lnRecs As Long
Dim sTimeStart As Single
Dim sTimeEnd As Single
Dim oCmd As ADODB.Command
Dim oParam As ADODB.Parameter

'sTimeStart = Timer

   bShowGas = mdiGeois.mnuFileWellSketchShowGas.CHECKED
   bShowMLGas = mdiGeois.mnuFileWellSketchShowMLGas.CHECKED 'Not bShowGas

   On Error GoTo err_handler
   
   Set oSketch.Gases = New CGases
   Set oSketch.MLGases = New CGases
   
   sngMaxGas = 0
   sngMaxMLGas = 0
   
   Set rs = New ADODB.Recordset
'   RWEB_Open
   
   Set cnRwebASync = New ADODB.Connection
   cnRwebASync.connectionString = cnRweb.connectionString
   Call cnRwebASync.open(, , , adAsyncConnect)
   Do While cnRwebASync.State = adStateConnecting
      DoEvents
   Loop
   
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      'sSQL = "SELECT GAuto, Gas_Type,Gas_Top_Depth, Gas_Bottom_Depth,Total_Gas, C1,C2,C3,iC4,nC4,iC5,nC5 "
      sSql = "SELECT GAuto, Gas_Type,Gas_Top_Depth, Gas_Bottom_Depth,Total_Gas, C1,C2,C3,iC4,nC4,iC5,nC5 "
      sSql = sSql & " FROM Gas_Table GT, Morning_Report_Table MRT "
      sSql = sSql & " WHERE ( GT.MRAuto=MRT.MRAuto AND ( MRT.HoleID = " & SqlGUID(Current.Well.HoleID)
   Else
      sSql = "SELECT GAuto, Gas_Type,Gas_Top_Depth, Gas_Bottom_Depth,Total_Gas, C1,C2,C3,iC4,nC4,iC5,nC5  " _
         & " FROM Gas_Table GT INNER JOIN Morning_Report_Table MRT ON ( GT.MRAuto=MRT.MRAuto AND ( MRT.HoleID = " & SqlGUID(Current.Well.HoleID)
   End If
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND Gas_Bottom_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   sSql = sSql & "))"
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      If mdiGeois.mnuFileWellSketchShowGas.CHECKED Then
         sSql = sSql & " AND (Gas_Type='BG' OR Gas_Type='PK' OR Gas_Type='TG')"
      Else
         sSql = sSql & " AND (Gas_Type='PK' OR Gas_Type='TG')"
      End If
   Else
      If bShowGas Then
         sSql = sSql & " WHERE (Gas_Type='BG' OR Gas_Type='PK' OR Gas_Type='TG')"
      Else
         sSql = sSql & " WHERE (Gas_Type='PK' OR Gas_Type='TG')"
      End If
   End If

   If bShowGas Then
      Set GasCollection = oSketch.Gases
   Else
      Set GasCollection = oSketch.MLGases
   End If

'      & " WHERE HoleId = " & SqlGuid(HoleId)
   Set rsASync = New ADODB.Recordset
   
   'ARS-20130702 reopen connection jika connection closed
   If cnRwebASync.State <> adStateOpen Then
      Call cnRwebASync.open(, , , adAsyncConnect)
   End If
   Do While cnRwebASync.State = adStateConnecting
      DoEvents
   Loop
   
   rsASync.open sSql, cnRwebASync, adOpenForwardOnly, adLockReadOnly, adAsyncFetch   'adCmdText
   
   Do While rsASync.State = adStateExecuting Or rsASync.State = adStateOpen + adStateFetching '<- If the query is trying to execute or has finished but is still fetching, then DoEvents
      DoEvents
'      If blnCancel Then '<- the user clicked the cancel button so cancel the query
'         rstQuery.Cancel
'         Set rstQuery.ActiveConnection = Nothing
'         cnQuery.Cancel
'         cnQuery.Close
'         blnCancel = False 'Reset the flag
'      Else
'         If lngRecordsFetched > 0 Then '<- the query is in the process of fetching
'            txtStatusBar.Text = "Records Fetched: " & lngRecordsFetched
'         Else '<- the query is still in the process of executing
'            txtStatusBar.Text = "Executing Query..."
'         End If
'      End If
'      DoEvents
   Loop
   
   Set rsASync.ActiveConnection = Nothing
   
   If Not rsASync.EOF Then
            
      Do While Not rsASync.EOF
         If (Not IsNull(rsASync.fields("Gas_Bottom_Depth").value)) And (Not IsNull(rsASync.fields("Gas_Top_Depth").value)) And (Not IsNull(rsASync.fields("Total_Gas").value)) Then
            Set oGas = New CGas
            
            With oGas
               .GasID = rsASync.fields("GAuto").value
               .GasType = rsASync.fields("Gas_Type").value
               
               '.TotalGas = rs.Fields("Total_Gas").Value
               .TotalGas = rsASync.fields("Total_Gas").value 'cu.getX("Gas_Table", "Total_Gas", rs.Fields("Total_Gas").Value)
               'If .TotalGas > sngMaxGas Then
               '   sngMaxGas = .TotalGas
               'End If
               
               .GasTopDepth = rsASync.fields("Gas_Top_Depth").value 'cu.getX("Gas_Table", "Gas_Top_Depth", rs.Fields("Gas_Top_Depth").Value)
               .GasBottomDepth = rsASync.fields("Gas_Bottom_Depth").value 'cu.getX("Gas_Table", "Gas_Bottom_Depth", rs.Fields("Gas_Bottom_Depth").Value)
'               If .GasBottomDepth < .GasTopDepth Then
'                  sngVar = .GasTopDepth
'                  .GasTopDepth = .GasBottomDepth
'                  .GasBottomDepth = sngVar
'               End If
                  If Not IsNull(rsASync.fields("C1").value) Then
                     .C1 = rsASync.fields("C1").value
                  End If
                  If Not IsNull(rsASync.fields("C2").value) Then
                     .C2 = rsASync.fields("C2").value
                  End If
                  If Not IsNull(rsASync.fields("C3").value) Then
                     .C3 = rsASync.fields("C3").value
                  End If
                  If Not IsNull(rsASync.fields("iC4").value) Then
                     .iC4 = rsASync.fields("iC4").value
                  End If
                  If Not IsNull(rsASync.fields("nC4").value) Then
                     .nC4 = rsASync.fields("nC4").value
                  End If
                  If Not IsNull(rsASync.fields("iC5").value) Then
                     .iC5 = rsASync.fields("iC5").value
                  End If
                  If Not IsNull(rsASync.fields("nC5").value) Then
                     .nC5 = rsASync.fields("nC5").value
                  End If
            
            End With
            'oSketch.Gases.AddItem oGas
            GasCollection.AddItem oGas
         End If
         rsASync.MoveNext
      Loop
      
   End If
   
   
   For Each oGas In GasCollection 'oSketch.Gases
      With oGas
         .TotalGas = cu.getX("Gas_Table", "Total_Gas", .TotalGas)
         If .TotalGas > sngMaxGas Then
            sngMaxGas = .TotalGas
         End If
      End With
   Next

   'Top Depth
   For Each oGas In GasCollection 'oSketch.Gases
      With oGas
         .GasTopDepth = cu.getX("Gas_Table", "Gas_Top_Depth", .GasTopDepth)
      End With
   Next

   'Bottom Depth
   For Each oGas In GasCollection 'oSketch.Gases
      With oGas
         .GasBottomDepth = cu.getX("Gas_Table", "Gas_Bottom_Depth", .GasBottomDepth)
         If .GasBottomDepth < .GasTopDepth Then
            sngVar = .GasTopDepth
            .GasTopDepth = .GasBottomDepth
            .GasBottomDepth = sngVar
         End If
      End With
   Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .C1 <> 0 Then
               .C1 = cu.getX("Gas_Table", "C1", .C1)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .C2 <> 0 Then
               .C2 = cu.getX("Gas_Table", "C2", .C2)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .C3 <> 0 Then
               .C3 = cu.getX("Gas_Table", "C3", .C3)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .iC4 <> 0 Then
               .iC4 = cu.getX("Gas_Table", "iC4", .iC4)
            End If
         End With
      Next
      
      For Each oGas In oSketch.MLGases
         With oGas
            If .nC4 <> 0 Then
               .nC4 = cu.getX("Gas_Table", "nC4", .nC4)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .iC5 <> 0 Then
               .iC5 = cu.getX("Gas_Table", "iC5", .iC5)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .nC5 <> 0 Then
               .nC5 = cu.getX("Gas_Table", "nC5", .nC5)
            End If
         End With
      Next
   
   
   'Mud Logger Gas
   '===============
   
   If mdiGeois.mnuFileWellSketchShowMLGas.CHECKED Then
      Set rsASync = New ADODB.Recordset
'      RWEB_Open
      
'      If UBound(ParentHoles, 2) > 0 Then

'SELECT GDAuto,xxx

         sSql = "SELECT LagDepthMD, TotalGas, C1,C2,C3,iC4,nC4,iC5,nC5 " _
            & " FROM tblMLGasData "
         sSql = sSql & " WHERE HoleID = " & SqlGUID(Current.Well.HoleID)
         sSql = sSql & " AND TotalGas >0"
         sSql = sSql & " AND LagDepthMD IS NOT NULL"
         sSql = sSql & " AND TotalGas IS NOT NULL"
         'build parent hole filter to make top-hole data visible (& read only!)
         sParentFilter = ""
         If UBound(ParentHoles, 2) > 0 Then
            For lVar = 1 To UBound(ParentHoles, 2)
               sParentFilter = sParentFilter _
                  & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
                  & " AND LagDepthMD <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar)))
               sParentFilter = sParentFilter & " AND TotalGas IS NOT NULL "
               sParentFilter = sParentFilter & " )"
            Next
         End If
         sSql = sSql & sParentFilter
         sSql = sSql & " ORDER BY LagDepthMD"
         
         rsASync.open sSql, cnRwebASync, adOpenForwardOnly, adLockReadOnly, adAsyncFetch  'adCmdText
         Do While rsASync.State = adStateExecuting Or rsASync.State = adStateOpen + adStateFetching '<- If the query is trying to execute or has finished but is still fetching, then DoEvents
            DoEvents
         Loop
         Set rsASync.ActiveConnection = Nothing
'      Else
'         Set oCmd = New ADODB.Command
'         oCmd.ActiveConnection = cnRweb
'         oCmd.CommandType = adCmdStoredProc
'         oCmd.CommandText = "MudLoggerGas"
'         Set oParam = oCmd.CreateParameter("HoleID", adGUID, adParamInput, , HoleId)
'         oCmd.Parameters.Append oParam
'
'         Set rs = oCmd.Execute
'         Set rs.ActiveConnection = Nothing
'         Set oCmd.ActiveConnection = Nothing
'      End If
      'sSQL = sSQL & "))"
      'sSQL = sSQL & " WHERE (Gas_Type='BG' OR Gas_Type='PK')"
      
   
   '      & " WHERE HoleId = " & SqlGuid(HoleId)
      
      If Not rsASync.EOF Then
'GoTo oldway
'         Set oSketch.MLGases = New CGases
'         rs.MoveFirst
'
'sTimeStart = Timer
         DataArr = rsASync.GetRows
               
         lnRecs = UBound(DataArr, 2)
         For lVar = 0 To lnRecs
            Set oGas = New CGas
            With oGas
               '.GasID = DataArr(0, lVar)
               .GasType = "BG"
               .LagDepthMD = DataArr(0, lVar)
               .TotalGas = DataArr(1, lVar)
               If Not IsNull(DataArr(2, lVar)) Then
                  .C1 = DataArr(2, lVar)
               End If
               If Not IsNull(DataArr(3, lVar)) Then
                  .C2 = DataArr(3, lVar)
               End If
               If Not IsNull(DataArr(4, lVar)) Then
                  .C3 = DataArr(4, lVar)
               End If
               If Not IsNull(DataArr(5, lVar)) Then
                  .iC4 = DataArr(5, lVar)
               End If
               If Not IsNull(DataArr(6, lVar)) Then
                  .nC4 = DataArr(6, lVar)
               End If
               If Not IsNull(DataArr(7, lVar)) Then
                  .iC5 = DataArr(7, lVar)
               End If
               If Not IsNull(DataArr(8, lVar)) Then
                  .nC5 = DataArr(8, lVar)
               End If
            End With
            
            oSketch.MLGases.AddItem oGas
         Next
'sTimeEnd = Timer
'Debug.Print "GetRows: " & sTimeEnd - sTimeStart

GoTo end_recordset
         Set oSketch.MLGases = New CGases
         rsASync.MoveFirst
'sTimeStart = Timer
         
oldway:
         Do While Not rsASync.EOF
            'If (Not IsNull(rs.Fields("LagDepthMD").Value)) And (Not IsNull(rs.Fields("TotalGas").Value)) Then
               Set oGas = New CGas
               
               With oGas
                  .GasID = rsASync.fields("GDAuto").value
                  .GasType = "BG"   'Background Gas

                  '.TotalGas = cu.getX("tblMLGasData", "TotalGas", rs.Fields("TotalGas").Value)
                  .TotalGas = rsASync.fields("TotalGas").value
                  
                  '.LagDepthMD = cu.getX("tblMLGasData", "LagDepthMD", rs.Fields("LagDepthMD").Value)
                  .LagDepthMD = rsASync.fields("LagDepthMD").value
               
                  'If .TotalGas > sngMaxMLGas Then
                  '   sngMaxMLGas = .TotalGas
                  'End If
               
                  If Not IsNull(rsASync.fields("C1").value) Then
                     .C1 = rsASync.fields("C1").value
                  End If
                  If Not IsNull(rsASync.fields("C2").value) Then
                     .C2 = rsASync.fields("C2").value
                  End If
                  If Not IsNull(rsASync.fields("C3").value) Then
                     .C3 = rsASync.fields("C3").value
                  End If
                  If Not IsNull(rsASync.fields("iC4").value) Then
                     .iC4 = rsASync.fields("iC4").value
                  End If
                  If Not IsNull(rsASync.fields("nC4").value) Then
                     .nC4 = rsASync.fields("nC4").value
                  End If
                  If Not IsNull(rsASync.fields("iC5").value) Then
                     .iC5 = rsASync.fields("iC5").value
                  End If
                  If Not IsNull(rsASync.fields("nC5").value) Then
                     .nC5 = rsASync.fields("nC5").value
                  End If
               End With
               oSketch.MLGases.AddItem oGas
            'End If
            rsASync.MoveNext
         Loop
end_recordset:
'sTimeEnd = Timer
'Debug.Print "Recordset: " & sTimeEnd - sTimeStart
      End If
      
'sTimeStart = Timer
      
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      sSQL = "SELECT MAX(TotalGas) FROM tblMLGasData "
'      sSQL = sSQL & " WHERE HoleID = " & SqlGUID(HoleId)
'      sSQL = sSQL & " AND TotalGas >0"
'      sSQL = sSQL & " AND LagDepthMD IS NOT NULL"
'      sSQL = sSQL & " AND TotalGas IS NOT NULL"
'      'build parent hole filter to make top-hole data visible (& read only!)
'      sParentFilter = ""
'      If UBound(ParentHoles, 2) > 0 Then
'         For lVar = 1 To UBound(ParentHoles, 2)
'            sParentFilter = sParentFilter & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar))
'            sParentFilter = sParentFilter & " AND LagDepthMD <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
'         Next
'      End If
'      sSQL = sSQL & sParentFilter
'      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      If Not rs.EOF Then
'         If Not IsNull(rs.Fields(0).Value) Then
'            sngMaxMLGas = rs.Fields(0).Value
'            sngMaxMLGas = cu.getX("tblMLGasData", "TotalGas", sngMaxMLGas)
'         End If
'      End If
'GoTo exit_sub
      
      'Perform conversion
      For Each oGas In oSketch.MLGases
         With oGas
            If .GasType = "BG" Then
               .TotalGas = cu.getX("tblMLGasData", "TotalGas", .TotalGas)
            End If
            If .TotalGas > sngMaxMLGas Then
               sngMaxMLGas = .TotalGas
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .GasType = "BG" Then
               .LagDepthMD = cu.getX("tblMLGasData", "LagDepthMD", .LagDepthMD)
            End If
         End With
      Next
      
      For Each oGas In oSketch.MLGases
         With oGas
            If .C1 <> 0 Then
               .C1 = cu.getX("tblMLGasData", "C1", .C1)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .C2 <> 0 Then
               .C2 = cu.getX("tblMLGasData", "C2", .C2)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .C3 <> 0 Then
               .C3 = cu.getX("tblMLGasData", "C3", .C3)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .iC4 <> 0 Then
               .iC4 = cu.getX("tblMLGasData", "iC4", .iC4)
            End If
         End With
      Next
      
      For Each oGas In oSketch.MLGases
         With oGas
            If .nC4 <> 0 Then
               .nC4 = cu.getX("tblMLGasData", "nC4", .nC4)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .iC5 <> 0 Then
               .iC5 = cu.getX("tblMLGasData", "iC5", .iC5)
            End If
         End With
      Next
   
      For Each oGas In oSketch.MLGases
         With oGas
            If .nC5 <> 0 Then
               .nC5 = cu.getX("tblMLGasData", "nC5", .nC5)
            End If
         End With
      Next
   

   End If
   
exit_sub:

'sTimeEnd = Timer
'Debug.Print "Conversion: " & sTimeEnd - sTimeStart
   
   If cu.Label("Gas_Table", "Total_Gas") = "%" Or (cu.Label("Gas_Table", "Total_Gas") = "volpercent") Then
      oSketch.MaxTotalGas = CDbl(Format$(sngMaxGas, "0.00")) 'CLng(sngMaxGas + 0.5)
   Else
      oSketch.MaxTotalGas = ((sngMaxGas \ 5) + 1) * 5
   End If
   oSketch.MaxScaleGas = oSketch.MaxTotalGas
   
   If cu.Label("tblMLGasData", "TotalGas") = "%" Or (cu.Label("tblMLGasData", "TotalGas") = "volpercent") Then
      oSketch.MaxTotalMLGas = CDbl(Format$(sngMaxMLGas, "0.00")) 'CLng(sngMaxMLGas + 0.5)
   Else
      oSketch.MaxTotalMLGas = ((sngMaxMLGas \ 5) + 1) * 5
   End If
   oSketch.MaxScaleMLGas = oSketch.MaxTotalMLGas
      
      On Error Resume Next
      OpenSettingsRS sLocalPath
      
      sSetting = GetSettingFromRS(App.Title, "WellSketchGasScale", Current.Well.HoleID, "-1")
      If sSetting <> -1 Then
         oSketch.MaxScaleGas = val(sSetting)
      End If
      
      sSetting = GetSettingFromRS(App.Title, "WellSketchGasScaleML", Current.Well.HoleID, "-1")
      If sSetting <> -1 Then
         oSketch.MaxScaleMLGas = val(sSetting)
      End If
      
      CloseSettingsRS
   
   ReleaseObject rsASync

   On Error Resume Next
   If cnRwebASync.State <> adStateClosed Then
      cnRwebASync.Close
   End If
   
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetGasData"
   Resume exit_sub
Resume Next
End Sub


Public Sub GetFormationData()
Dim sSql As String
Dim oFormation As CFormation
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.Formations = New CFormations
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = "SELECT FTAuto, Formation_Name,Depth_Prognosis_MD, Actual_Prognosis_MD, Depth_Prognosis_TVD, Actual_Prognosis_TVD, "
      sSql = sSql & " ShowFormationLabel, ShowDepthLine "
      sSql = sSql & " FROM Well_Formation_Tops_Table WFT, LU_Formations F "
      sSql = sSql & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID) & " AND UserSetID = " & Cur_UserSet
      sSql = sSql & " AND WFT.FormationID = F.FormationID"
   Else
      sSql = "SELECT FTAuto, Formation_Name,Depth_Prognosis_MD, Actual_Prognosis_MD, Depth_Prognosis_TVD, Actual_Prognosis_TVD, " _
         & "  ShowFormationLabel, ShowDepthLine " _
         & " FROM (Well_Formation_Tops_Table WFT INNER JOIN LU_Formations F ON WFT.FormationID = F.FormationID) " _
         & " WHERE HoleId = " & SqlGUID(Current.Well.HoleID) & " AND UserSetID = " & Cur_UserSet
   End If
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND Depth_Prognosis_MD <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) _
            & " AND Actual_Prognosis_MD <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) _
            & " AND UserSetID = " & Cur_UserSet & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY Seq "
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("Depth_Prognosis_MD").value)) Or (Not IsNull(rs.fields("Actual_Prognosis_MD").value)) Or (Not IsNull(rs.fields("Depth_Prognosis_TVD").value)) Or (Not IsNull(rs.fields("Actual_Prognosis_TVD").value)) Then
            Set oFormation = New CFormation
            
            With oFormation
               .FormationID = rs.fields("FTAuto").value
               .FormationName = rs.fields("Formation_Name").value
               
               If Not IsNull(rs.fields("Depth_Prognosis_MD").value) Then
                  .DepthPrognosisMD = cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_MD", rs.fields("Depth_Prognosis_MD").value)
               Else
                  .DepthPrognosisMD = -1
               End If
               If Not IsNull(rs.fields("Actual_Prognosis_MD").value) Then
                  .ActualPrognosisMD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs.fields("Actual_Prognosis_MD").value)
               Else
                  .ActualPrognosisMD = -1
               End If
               If Not IsNull(rs.fields("Depth_Prognosis_TVD").value) Then
                  .DepthPrognosisTVD = cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", rs.fields("Depth_Prognosis_TVD").value)
               Else
                  .DepthPrognosisTVD = -1
               End If
               If Not IsNull(rs.fields("Actual_Prognosis_TVD").value) Then
                  .ActualPrognosisTVD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.fields("Actual_Prognosis_TVD").value)
               Else
                  .ActualPrognosisTVD = -1
               End If
               
               If Not IsNull(rs.fields("ShowFormationLabel").value) Then
                  .ShowFormationLabel = (rs.fields("ShowFormationLabel").value <> 0)
               Else
                  .ShowFormationLabel = False
               End If
               
               If Not IsNull(rs.fields("ShowDepthLine").value) Then
                  .ShowDepthLine = (rs.fields("ShowDepthLine").value <> 0)
               Else
                  .ShowDepthLine = False
               End If
               
            End With
            oSketch.Formations.AddItem oFormation
         End If
         rs.MoveNext
      Loop
      
   End If
   
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetFormationData"
   Resume exit_sub
   
End Sub


Public Sub GetLessonData()
Dim sSql As String
Dim oLesson As CLesson
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.Lessons = New CLessons
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   
'   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
'      sSQL = "SELECT FTAuto, Formation_Name,Depth_Prognosis_MD, Actual_Prognosis_MD "
'      sSQL = sSQL & " FROM Well_Formation_Tops_Table WFT, LU_Formations F "
'      sSQL = sSQL & " WHERE HoleId = " & SqlGUID(HoleId)
'      sSQL = sSQL & " AND WFT.FormationID = F.FormationID"
'   Else
'      sSQL = "SELECT FTAuto, Formation_Name,Depth_Prognosis_MD, Actual_Prognosis_MD " _
'         & " FROM Well_Formation_Tops_Table WFT INNER JOIN LU_Formations F ON WFT.FormationID = F.FormationID " _
'         & " WHERE HoleId = " & SqlGUID(HoleId)
'   End If
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (LLHoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND LLDepth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") " _
            '& " OR Actual_Prognosis_MD <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
'   sSQL = sSQL & sParentFilter
   
   sSql = sSql & " ORDER BY Seq "
   
   sSql = "SELECT * FROM Lessons_Learnt "
   sSql = sSql & " WHERE LLHoleID = " & SqlGUID(Current.Well.HoleID)
   sSql = sSql & sParentFilter
   sSql = sSql & " ORDER BY LLImpactOnOpsID DESC"
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         'If (Not IsNull(rs.Fields("Depth_Prognosis_MD").Value)) Or (Not IsNull(rs.Fields("Actual_Prognosis_MD").Value)) Then
            Set oLesson = New CLesson
            
            With oLesson 'Formation
               .LessonID = rs.fields("LLID").value
               .ProblemTitle = rs.fields("LLProblemTitle").value
               
               If Not IsNull(rs.fields("LLDepth").value) Then
                  .Depth = cu.getX("Lessons_Learnt", "LLDepth", rs.fields("LLDepth").value)
               Else
                  .Depth = 0
               End If
               If Not IsNull(rs.fields("LLSourceID").value) Then
                  .SourceID = rs.fields("LLSourceID").value
               End If
               If Not IsNull(rs.fields("LLSourceName").value) Then
                  .SourceName = rs.fields("LLSourceName").value
               End If
               If Not IsNull(rs.fields("LLImpactOnOpsID").value) Then
                  .ImpactOnOps = rs.fields("LLImpactOnOpsID").value
               Else
                  .ImpactOnOps = -1
               End If
               
               'If Not IsNull(rs.Fields("Actual_Prognosis_MD").Value) Then
               '   .ActualPrognosisMD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs.Fields("Actual_Prognosis_MD").Value)
               'Else
               '   .ActualPrognosisMD = -1
               'End If
               If .SourceName = "Cuttings_Description_Header_Table" Then
                  .SourceTitle = "Cutting"
                  .SourceItem = Format$(.Depth, "0.0")
               ElseIf .SourceName = "Well_Targets_Table" Then
                  .SourceTitle = "Target"
                  .SourceItem = GetLessonSourceItem("Well_Targets_Table", "WTAuto", .SourceID, "Target_Name")
               ElseIf .SourceName = "Wireline_Run_Table" Then
                  .SourceTitle = "Logging Run"
                  .SourceItem = GetLessonSourceItem("Wireline_Run_Table", "WRAuto", .SourceID, "Run_Number")
               ElseIf .SourceName = "Wireline_Header_Table" Then
                  .SourceTitle = "Logging Suite"
                  .SourceItem = GetLessonSourceItem("Wireline_Header_Table", "WHAuto", .SourceID, "Date_Start")
               ElseIf .SourceName = "Well_Table" Then
                  .SourceTitle = "Well_Table"
                  '.SourceItem = GetLessonSourceItem("Wireline_Run_Table", "WRAuto", .SourceID, "Run_Number")
               ElseIf .SourceName = "Well_Formation_Top_Table" Then
                  .SourceTitle = "Formation"
                  '.SourceItem = GetLessonSourceItem("Well_Formation_Tops_Table", "Well_Formation_Tops_Table.FTAuto", .SourceID, "FormationID")
                  .SourceItem = GetLessonSourceItem("(Well_Formation_Tops_Table INNER JOIN LU_Formations ON Well_Formation_Tops_Table.FormationID=LU_Formations.FormationID)", "Well_Formation_Tops_Table.FTAuto", .SourceID, "Formation_Name")
               ElseIf .SourceName = "Well_Abandonment_Plug_Table" Then
                  .SourceTitle = "Plug"
                  .SourceItem = GetLessonSourceItem("Well_Abandonment_Plug_Table", "PTAuto", .SourceID, "Plug_Number")
               ElseIf .SourceName = "Well_Casing_Table" Then
                  .SourceTitle = "Casing"
                  .SourceItem = GetLessonSourceItem("Well_Casing_Table", "WCAuto", .SourceID, "String")
               ElseIf .SourceName = "Core_Header_Table" Then
                  .SourceTitle = "Core"
                  .SourceItem = GetLessonSourceItem("Core_Header_Table", "CHAuto", .SourceID, "Core_Number")
               ElseIf .SourceName = "Wireline_Mud_Table" Then
                  .SourceTitle = "Mud Data"
                  .SourceItem = GetLessonSourceItem("Wireline_Mud_Table", "WMAuto", .SourceID, "Date_Mud_Check")
               ElseIf .SourceName = "LWD_HEADER" Then
                  .SourceTitle = "LWD Data"
                  .SourceItem = GetLessonSourceItem("LWD_HEADER", "LWDHeader_ID", .SourceID, "RunNo")
               ElseIf .SourceName = "LWD_TOOLS" Then
                  .SourceTitle = "Tool Failure"
                  .SourceItem = GetLessonSourceItem("(((LWD_HEADER INNER JOIN LWD_TOOLS ON LWD_HEADER.LWDHeader_ID = LWD_TOOLS.LWDHeader_ID) INNER JOIN LU_LWD_TOOL_SPECS ON LWD_TOOLS.LU_Tool_ID = LU_LWD_TOOL_SPECS.ToolSpec_ID) INNER JOIN LU_LWD_TOOL_MNEMONICS ON LU_LWD_TOOL_SPECS.ToolMnemonic_Id = LU_LWD_TOOL_MNEMONICS.ToolMnemonic_ID)", "Tool_ID", .SourceID, "ToolMnemonic")
               ElseIf .SourceName = "Dir_Survey_Hdr" Then
                  .SourceTitle = "Survey"
                  .SourceItem = GetLessonSourceItem("Dir_Survey_Hdr", "Dir_Survey_ID", .SourceID, "Survey_Name")
               Else

               End If
               
            End With
            oSketch.Lessons.AddItem oLesson
         'End If
         rs.MoveNext
      Loop
      
   End If
   
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetLessonData"
   Resume exit_sub
   
End Sub


Public Sub GetMudData()
Dim sSql As String
Dim oMud As CMud
Dim sngVar As Single
Dim sngMaxMud As Single, sngMinMud As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.Muds = New CMuds
   
   sngMaxMud = 0
   sngMinMud = 999
   
GoTo exit_sub

   'Mud Logger
   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT MLDAuto, DepthMD, MWin,MWOut " _
      & " FROM tblMLData "
   sSql = sSql & " WHERE HoleID = " & SqlGUID(Current.Well.HoleID)
   'sSQL = sSQL & " AND TotalGas >0"
   'sSQL = sSQL & " AND LagDepthMD IS NOT NULL"
   'sSQL = sSQL & " AND TotalGas IS NOT NULL"
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND DepthMD <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   sSql = sSql & " ORDER BY DepthMD"
   'sSQL = sSQL & "))"
   'sSQL = sSQL & " WHERE (Gas_Type='BG' OR Gas_Type='PK')"
   

'      & " WHERE HoleId = " & SqlGuid(HoleId)
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("DepthMD").value)) And (Not IsNull(rs.fields("MWin").value)) Then
            Set oMud = New CMud
            
            With oMud
               .MudID = rs.fields("MLDAuto").value
               
               '.TotalGas = cu.getX("tblMLGasData", "TotalGas", rs.Fields("TotalGas").Value)
               .MudWeightIn = rs.fields("MWin").value
               If .MudWeightIn > sngMaxMud Then
                  sngMaxMud = .MudWeightIn
               End If
               If .MudWeightIn < sngMinMud And (.MudWeightIn > 0) Then
                  sngMinMud = .MudWeightIn
               End If
               
               '.LagDepthMD = cu.getX("tblMLGasData", "LagDepthMD", rs.Fields("LagDepthMD").Value)
               .DepthMD = rs.fields("DepthMD").value
            
               If Not IsNull(rs.fields("MWOut").value) Then
                  .MudWeightOut = rs.fields("MWOut").value
               Else
                  .MudWeightOut = 0
               End If
            
            End With
            oSketch.Muds.AddItem oMud
         End If
         rs.MoveNext
      Loop
      
   End If
   
   
exit_sub:
   oSketch.MaxTotalMud = CInt((sngMaxMud + 0.1) * 10) / 10 'CInt(sngMaxMud + 1)
   oSketch.MinTotalMud = CInt((sngMinMud - 0.1) * 10) / 10 'CInt(sngMaxMud + 1)
   
   If oSketch.MaxTotalMud < 1 Then
      oSketch.MaxTotalMud = 10
   End If
   If oSketch.MinTotalMud > 20 Then
      oSketch.MinTotalMud = 8
   End If
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetMudData"
   Resume exit_sub
   
End Sub


Private Function LWDRunFromTool(ByVal sToolID) As String
Dim sSql As String
Dim sRunID As String
Dim rsTemp As ADODB.Recordset
   
   sRunID = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT LWDHeader_ID " _
      & " FROM LWD_TOOLS " _
      & " WHERE Tool_ID = " & SqlGUID(sToolID)
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      sRunID = rsTemp.fields("LWDHeader_ID").value
   End If
   
   ReleaseObject rsTemp
   
   RWEB_Close
   
   LWDRunFromTool = sRunID
End Function


Private Function SuiteFromRun(ByVal sRunID) As String
Dim sSql As String
Dim sSuiteID As String
Dim rsTemp As ADODB.Recordset
   sSuiteID = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT WHAuto " _
      & " FROM Wireline_Run_Table " _
      & " WHERE WRAuto = " & SqlGUID(sRunID)
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      sSuiteID = rsTemp.fields("WHAuto").value
   End If
   
   ReleaseObject rsTemp
   
   If sSuiteID = "" Then
      Set rsTemp = New ADODB.Recordset
      sSql = "SELECT WHAuto " & " FROM Wireline_Mud_Table " & " WHERE WMAuto = " & SqlGUID(sRunID)
      rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsTemp.ActiveConnection = Nothing
      
      If Not rsTemp.EOF Then
         sSuiteID = rsTemp.fields("WHAuto").value
      End If
      
      ReleaseObject rsTemp
   End If
   
   RWEB_Close
   
   SuiteFromRun = sSuiteID
End Function

Private Function GetLWDAcquisitionInterval(LWDHeaderID As String) As Variant
    
    Dim intervals(2) As Double
    Dim rsLWDDataAcquisition As ADODB.Recordset, sSql As String
    Dim MinDepth As Double, MaxDepth As Double
    
'    sSQL = "SELECT MIN(DA.Start_Interval), MAX(DA.End_Interval) " _
'        & " FROM ((LWD_HEADER HE " _
'        & " LEFT JOIN LWD_TOOLS TL ON HE.LWDHeader_ID = TL.LWDHeader_ID) " _
'        & " LEFT JOIN LWD_DATA_ACQUISITION DA ON TL.Tool_ID = DA.Tool_ID) " _
'        & " WHERE HE.LWDHeader_ID = " & LWDHeaderID _
'        & " GROUP BY HE.LWDHeader_Id "
        
    sSql = "SELECT MIN(ISNULL(DA.Start_Interval, 0)), MAX(ISNULL(DA.End_Interval, 0)) " _
        & " FROM ((LWD_HEADER HE " _
        & " LEFT JOIN LWD_TOOLS TL ON HE.LWDHeader_ID = TL.LWDHeader_ID) " _
        & " LEFT JOIN LWD_DATA_ACQUISITION DA ON TL.Tool_ID = DA.Tool_ID) " _
        & " WHERE HE.LWDHeader_ID = " & LWDHeaderID _
        & " GROUP BY HE.LWDHeader_Id "
                        
                                                    
    'Open new recordset
    RWEB_Open
    Set rsLWDDataAcquisition = New ADODB.Recordset
    rsLWDDataAcquisition.CursorLocation = adUseClient
    rsLWDDataAcquisition.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLWDDataAcquisition.ActiveConnection = Nothing
    RWEB_Close
                
    If rsLWDDataAcquisition.RecordCount > 0 Then
'        MinDepth = cu.getX("LWD_DATA_ACQUISITION", "Start_Interval", rsLWDDataAcquisition(0).Value)
'        MaxDepth = cu.getX("LWD_DATA_ACQUISITION", "End_Interval", rsLWDDataAcquisition(1).Value)
        MinDepth = cu.getX("LWD_DATA_ACQUISITION", "Start_Interval", IIf(IsNull(rsLWDDataAcquisition(0).value), 0, rsLWDDataAcquisition(0).value))
        MaxDepth = cu.getX("LWD_DATA_ACQUISITION", "End_Interval", IIf(IsNull(rsLWDDataAcquisition(1).value), 0, rsLWDDataAcquisition(1).value))
    End If
                
    intervals(0) = MinDepth
    intervals(1) = MaxDepth
                
'    GetLWDAcquisitionInterval(0) = minDepth
'    GetLWDAcquisitionInterval(1) = maxDepth

    GetLWDAcquisitionInterval = intervals
                
End Function

Public Sub GetPlugData()
Dim sSql As String
Dim oPlug As CPlug
Dim sngVar As Single
Dim sParentFilter As String
Dim lVar As Long

   On Error GoTo err_handler
   
   Set oSketch.Plugs = New CPlugs
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT HoleID,PTAuto,Plug_Number,Bottom,Top_Plug,Plug_Name FROM Well_Abandonment_Plug_Table "
   sSql = sSql & " WHERE HoleID = " & SqlGUID(Current.Well.HoleID)
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar))
         'sParentFilter = sParentFilter & " AND Bottom <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
         sParentFilter = sParentFilter & " AND Top_Plug <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("Bottom").value)) And (Not IsNull(rs.fields("Top_Plug").value)) Then
            Set oPlug = New CPlug
            
            With oPlug
               If rs.fields("HoleID") = Current.Well.HoleID Then
                  .ThisHole = True
               Else
                  .ThisHole = False
               End If
               
               .PlugID = rs.fields("PTAuto").value
               .PlugNo = rs.fields("Plug_Number").value
               .PlugBottom = cu.getX("Well_Abandonment_Plug_Table", "Bottom", rs.fields("Bottom").value)
               .PlugTop = cu.getX("Well_Abandonment_Plug_Table", "Top_Plug", rs.fields("Top_Plug").value)
               .PlugName = "" & rs.fields("Plug_Name").value    'ARS-20130126
               
               If .PlugBottom < .PlugTop Then
                  sngVar = .PlugTop
                  .PlugTop = .PlugBottom
                  .PlugBottom = sngVar
               End If
               
            End With
            oSketch.Plugs.AddItem oPlug
         End If
         rs.MoveNext
      Loop
      
   End If
   
exit_sub:
   ReleaseObject rs
   
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetPlugData"
   Resume exit_sub
End Sub


Public Sub GetTargetData()
Dim sSql As String
Dim oTarget As CTarget
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   Set oSketch.Targets = New CTargets
   
   On Error GoTo err_handler
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT WTAuto,Target_Name,Target_md, Target_tvd "
   sSql = sSql & " FROM Well_Targets_Table "
   sSql = sSql & " WHERE HoleID = " & SqlGUID(Current.Well.HoleID)
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (HoleID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND Target_md <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY Seq "
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         'If (Not IsNull(rs.Fields("Bottom").Value)) And (Not IsNull(rs.Fields("Top_Plug").Value)) Then
            Set oTarget = New CTarget
            
            With oTarget
               .TargetID = rs.fields("WTAuto").value
               If Not IsNull(rs.fields("Target_Name").value) Then
                  .TargetName = rs.fields("Target_Name").value
               Else
                  .TargetName = ""
               End If
               If Not IsNull(rs.fields("Target_md").value) Then
                  .TargetMD = cu.getX("Well_Targets_Table", "Target_md", rs.fields("Target_md").value)
               Else
                  .TargetMD = 0
               End If
               If Not IsNull(rs.fields("Target_tvd").value) Then
                  .TargetTVD = cu.getX("Well_Targets_Table", "Target_tvd", rs.fields("Target_tvd").value)
               Else
                  .TargetTVD = 0
               End If
            End With
            oSketch.Targets.AddItem oTarget
         'End If
         rs.MoveNext
      Loop
      
   End If
   
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetTargetData"
   Resume exit_sub
   
End Sub


Public Sub GetBitRunData()
Dim sSql As String
Dim oBit As CBit
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.Bits = New CBits
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT Hole_ID,BitRun_ID,BitRunNo,DepthIn,DepthOut "
   sSql = sSql & " FROM BitRunData INNER JOIN tblSideTrack st ON Hole_ID=st.HoleID"
   sSql = sSql & " WHERE Hole_ID = " & SqlGUID(Current.Well.HoleID)
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter _
            & " OR (Hole_ID = " & SqlChar(ParentHoles(1, lVar)) _
            & " AND DepthIn <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   
   'sSQL = sSQL & " ORDER BY ko_depth,BitRunNo "
   sSql = sSql & " ORDER BY ko_depth,BitRunData.DateIn,BitRunNo "
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("DepthIn").value)) And (Not IsNull(rs.fields("DepthOut").value)) Then
            Set oBit = New CBit
            
            With oBit
               If rs.fields("Hole_ID").value = Current.Well.HoleID Then
                  .ThisHole = True
               Else
                  .ThisHole = False
               End If
               
               .BitID = rs.fields("BitRun_ID").value
               If Not IsNull(rs.fields("BitRunNo").value) Then
                  .RunNo = rs.fields("BitRunNo").value
               Else
                  .RunNo = ""
               End If
               If Not IsNull(rs.fields("DepthIn").value) Then
                  .DepthIn = cu.getX("BitRunData", "DepthIn", rs.fields("DepthIn").value)
               Else
                  .DepthIn = 0
               End If
               If Not IsNull(rs.fields("DepthOut").value) Then
                  .DepthOut = cu.getX("BitRunData", "DepthOut", rs.fields("DepthOut").value)
               Else
                  .DepthOut = 0
               End If
            
               If .DepthIn > .DepthOut Then
                  sngVar = .DepthIn
                  .DepthIn = .DepthOut
                  .DepthOut = sngVar
               End If
            End With
            
            oSketch.Bits.AddItem oBit
         End If
         rs.MoveNext
      Loop
      
   End If
   
exit_sub:
   ReleaseObject rs
   
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetBitRunData"
   Resume exit_sub
End Sub



Private Function GetLessonSourceItem(ByVal sSourceTbl As String, ByVal sSourceKeyFld, ByVal sSourceID As String, ByVal sReturnFld) As String
Dim sSql As String
Dim sRetVal As String
Dim rsTemp As ADODB.Recordset

   sRetVal = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT " & sReturnFld _
      & " FROM " & sSourceTbl _
      & " WHERE " & sSourceKeyFld & " = " & SqlGUID(sSourceID)
   On Error GoTo err_handler
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      sRetVal = rsTemp.fields(sReturnFld).value
   End If
   
exit_sub:
   ReleaseObject rsTemp
   
   RWEB_Close
   
   GetLessonSourceItem = sRetVal
   Exit Function
   
err_handler:
   Resume exit_sub
End Function


Private Sub DrawBox(oDrawDev, ByVal srcX As Single, ByVal srcY As Single, ByVal DstX As Single, ByVal DstY As Single, ByVal colrLin As Long, ByVal colrFill As Long)
Dim iOldFC As Long
Dim iOldFS As Integer

   iOldFC = oDrawDev.fillColor
   iOldFS = oDrawDev.FillStyle
   
   'Picture1.FillColor = colrFill
   oDrawDev.FillStyle = vbFSSolid
   
   'srcX = srcX * sFactorX + sOffsetX
   'dstX = dstX * sFactorX + sOffsetX
   
   'If Not mvarYAxis.Reverse Then
   '   srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
   '   dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
   'Else
   '   srcY = srcY * sFactorY + sOffsetY
   '   dstY = dstY * sFactorY + sOffsetY
   'End If
   
   oDrawDev.Line (srcX, srcY)-(DstX, DstY), colrFill, BF
   oDrawDev.FillStyle = vbFSTransparent
   oDrawDev.Line (srcX, srcY)-(DstX, DstY), colrLin, B

   oDrawDev.fillColor = iOldFC
   oDrawDev.FillStyle = iOldFS

End Sub


Private Sub DrawSimpleText(ByVal picWellGraphic As Object, ByVal sTxt As String, ByVal X As Single, ByVal Y As Single)
   picWellGraphic.CurrentX = X
   picWellGraphic.CurrentY = Y
   picWellGraphic.Print sTxt
End Sub


Private Sub DrawClippedText(oDrawDev, ByVal srcX As Single, ByVal srcY As Single, ByVal DstX As Single, ByVal DstY As Single, bRotated As Boolean, ByVal colrFill As Long, sTxt As String)
Dim hPrintDX As Long
Dim Font As LOGFONT
Dim hFont As Long
Dim hPrevFont As Long
Dim lRet As Long
Dim hPrintDC As Long

   hPrintDC = oDrawDev.hDC

   'hPrintDC = picWellGraphic.hdc

   If bRotated Then
      Font.lfEscapement = 900    '90-degree rotation
   End If
   On Error Resume Next
   Err.Clear
   Font.lfFaceName = oDrawDev.FontName & Chr$(0)   'Null character at end
   If Err.Number <> 0 Then
      Font.lfFaceName = "Arial" & Chr$(0)   'Null character at end
   End If
   On Error GoTo 0
   ' Windows expects the font size to be in pixels and to
   ' be negative if you are specifying the character height
   ' you want.
'   oDrawDev.FontSize = 10
   Font.lfHeight = (oDrawDev.Font.Size * -20) / Screen.TwipsPerPixelX
   'Font.lfHeight = (9 * -20) / Screen.TwipsPerPixelX
   'font.lfWidth = (FONTSIZE * -20) / sTwipsPerPixelX
'   oDrawDev.FontBold = True
   Font.lfWeight = IIf(oDrawDev.Font.Bold, 800, 400)   '800-Bold,400-Normal
   
   Font.lfItalic = IIf(oDrawDev.Font.Italic, 1, 0)
   Font.lfStrikeOut = IIf(oDrawDev.Font.Strikethrough, 1, 0)
   Font.lfUnderline = IIf(oDrawDev.Font.Underline, 1, 0)
   
   hFont = CreateFontIndirect(Font)
   hPrevFont = SelectObject(hPrintDC, hFont)
   
   If TypeName(oDrawDev) = "Printer" Then
      'lRet = TextOut(hPrintDC, (.Leftx / sTwipsPerPixelX), (.Top / sTwipsPerPixelY), .Caption, Len(.Caption))
   Else
      'picWellGraphic.CurrentX = sglOffsetBitRun + ((sngDstX - sglOffsetBitRun) / 2) - (picWellGraphic.TextHeight("Bit Run") / 2)
      oDrawDev.CurrentX = srcX + ((DstX - srcX) / 2) - (oDrawDev.TextHeight(sTxt) / 2)
      oDrawDev.CurrentY = srcY 'sglOffsetY - (Screen.TwipsPerPixelX * 2)
      oDrawDev.Print sTxt
   End If
   
   ' Clean up by restoring original font.
   lRet = SelectObject(hPrintDC, hPrevFont)
   lRet = DeleteObject(hFont)
End Sub


Public Sub GetLWDData()
Dim sSql As String
Dim oLWD As CLWD
Dim sngVar As Single
Dim lVar As Long
Dim sParentFilter As String

   On Error GoTo err_handler
   
   Set oSketch.LWDs = New CLWDs
   
   Set rs = New ADODB.Recordset
   RWEB_Open

   sSql = "SELECT LWD_HEADER.Hole_ID,LWD_HEADER.LWDHeader_ID, LWD_HEADER.RunNo, BitRunData.DepthIn, BitRunData.DepthOut "
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = sSql & " FROM LWD_HEADER, BitRunData "
      sSql = sSql & " WHERE LWD_HEADER.Hole_ID = " & SqlGUID(Current.Well.HoleID)
      sSql = sSql & " AND   LWD_HEADER.BitRun_ID = BitRunData.BitRun_ID "
   Else
      sSql = sSql & " FROM (LWD_HEADER INNER JOIN "
      sSql = sSql & "   BitRunData ON LWD_HEADER.BitRun_ID = BitRunData.BitRun_ID) "
      sSql = sSql & " WHERE LWD_HEADER.Hole_ID = " & SqlGUID(Current.Well.HoleID)
   End If
   
   'build parent hole filter to make top-hole data visible (& read only!)
   sParentFilter = ""
   If UBound(ParentHoles, 2) > 0 Then
      For lVar = 1 To UBound(ParentHoles, 2)
         sParentFilter = sParentFilter & " OR (LWD_HEADER.Hole_ID = " & SqlChar(ParentHoles(1, lVar))
         'sParentFilter = sParentFilter & " AND BitRunData.DepthOut <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
         sParentFilter = sParentFilter & " AND BitRunData.DepthIn <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, lVar)), 0, ParentHoles(2, lVar))) & ") "
      Next
   End If
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY RunNo "
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   If Not rs.EOF Then
            
      Do While Not rs.EOF
         If (Not IsNull(rs.fields("DepthIn").value)) And (Not IsNull(rs.fields("DepthOut").value)) Then
            Set oLWD = New CLWD
            
            With oLWD
               If rs.fields("Hole_ID") = Current.Well.HoleID Then
                  .ThisHole = True
               Else
                  .ThisHole = False
               End If
               
               .LWDID = rs.fields("LWDHeader_ID").value
               If Not IsNull(rs.fields("RunNo").value) Then
                  .RunNo = rs.fields("RunNo").value
               Else
                  .RunNo = ""
               End If
               If Not IsNull(rs.fields("DepthIn").value) Then
                  .DepthIn = cu.getX("BitRunData", "DepthIn", rs.fields("DepthIn").value)
               Else
                  .DepthIn = 0
               End If
               If Not IsNull(rs.fields("DepthOut").value) Then
                  .DepthOut = cu.getX("BitRunData", "DepthOut", rs.fields("DepthOut").value)
               Else
                  .DepthOut = 0
               End If
            
               If .DepthIn > .DepthOut Then
                  sngVar = .DepthIn
                  .DepthIn = .DepthOut
                  .DepthOut = sngVar
               End If
            End With
            
            oSketch.LWDs.AddItem oLWD
         End If
         rs.MoveNext
      Loop
      
   End If
   
exit_sub:
   ReleaseObject rs
   
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetLWDData"
   
   Resume exit_sub

End Sub


Private Sub picSketch_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   'litho selector
   
   
   If Not shapeLithoSelector Is Nothing Then
      If shapeLithoSelector.Height <= sTwipsPerPixelY Then
         cleanLithoSelector
         Exit Sub
      End If
   
      If Not bLithoSelector Then
         cleanLithoSelector
      End If
      
   End If
   
   bLithoSelector = False
   
End Sub

Private Sub tbrSketch_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim sDummy  As String
   cleanLithoSelector
   
   Select Case Button.Key
      Case "Invoker":
         'this button only as development helper for invoking method
         invokeTestingMethod
   
      Case "ZoomIn":
         Screen.MousePointer = vbHourglass
         
         If sZoomFactor < 4 Then
            If sZoomFactor <= 1 Then sZoomFactor = 1
            sZoomFactor = sZoomFactor + 0.5
            VScrollView.Enabled = True
            tbrSketch.Buttons("ZoomOut").Enabled = True
         End If
         
         If sZoomFactor >= 4 Then
            sZoomFactor = 4
            Button.Enabled = False
         End If
         
         OpenSettingsRS sLocalPath
         'sDummy = GetSettingFromRS(App.Title, "WellSketchZoom", HoleId, "1")
         UpdateSettingInRS App.Title, "WellSketchZoom", Current.Well.HoleID, Format(sZoomFactor, "0.0")
         SaveSettingsRS
         CloseSettingsRS
         
         DoEvents
         
         picSketch.Height = picView.ScaleHeight * sZoomFactor
         
         VScrollView_Change
         
         DrawSketch picSketch
         
         Screen.MousePointer = vbDefault
         
      Case "ZoomOut":
         Screen.MousePointer = vbHourglass
         
         If sZoomFactor > 1 Then
            sZoomFactor = sZoomFactor - 0.5
            tbrSketch.Buttons("ZoomIn").Enabled = True
         End If
         
         If sZoomFactor <= 1 Then
            sZoomFactor = 1
            Button.Enabled = False
            VScrollView.Enabled = False
         End If
         
         OpenSettingsRS sLocalPath
         'sDummy = GetSettingFromRS(App.Title, "WellSketchZoom", HoleId, "1")
         UpdateSettingInRS App.Title, "WellSketchZoom", Current.Well.HoleID, Format(sZoomFactor, "0.0")
         SaveSettingsRS
         CloseSettingsRS
         
         DoEvents
         
         picSketch.Height = picView.ScaleHeight * sZoomFactor
         
         VScrollView_Change
         
         DrawSketch picSketch
         
         Screen.MousePointer = vbDefault
         
      Case "ScaleGas":
         mnuGasProperties_Click
         
      Case "ScaleDeviation":
         mnuDeviationProperties_Click
      
   End Select
End Sub


Private Sub VScrollView_Change()
   picSketch.Top = -1 * (picSketch.Height - picView.ScaleHeight) * (VScrollView.value / 100)
End Sub


Private Sub VScrollView_GotFocus()
On Error Resume Next
   picSketch.SetFocus
End Sub


Private Sub DrawFormations(ByVal picWellGraphic As Object)
Dim oFormation As CFormation
Dim lOldForeColor As Long
Dim sngDstX As Single

   On Error GoTo err_handler

   'Formation Tops
   '===============
   
   'Preprocess steps
   '1. Sort by used depth
   '2. Start from the top and work out vertical positioning
   '3. Shuffle down Formations that may overlap
   '4. If run out of room then bubble up
With picWellGraphic
   For Each oFormation In oSketch.Formations
      
      .fillColor = vbBlack
      
      '.DrawStyle = vbDot
      lOldForeColor = picWellGraphic.ForeColor
      
      'If oFormation.ActualPrognosisMD <> -1 Then
      If oFormation.ActualPrognosisMD > 0 Then
         .CurrentY = oFormation.ActualPrognosisMD * sglFactorY + sglOffsetY
      Else
         .CurrentY = oFormation.DepthPrognosisMD * sglFactorY + sglOffsetY
      End If
      
      .DrawStyle = vbDot
      'sngDstX = sglOffsetX + (sPlatformRight + (50 * Screen.TwipsPerPixelX) - sglOffsetX) * sglFactorX

      'picWellGraphic.Line (sglOffsetX, .CurrentY)-(sglOffsetFormationRight, .CurrentY)
      sngDstX = sglOffsetFormationRight
      If oFormation.ShowDepthLine Then
         picWellGraphic.Line (sglOffsetX, .CurrentY)-(sngDstX, .CurrentY), &H808080
         
         '.DrawStyle = vbDot 'Solid
         'picWellGraphic.Line (sngDstX, .CurrentY)-(sglOffsetFormationRight, .CurrentY)
         
         If oFormation.ShowFormationLabel Then
            .CurrentY = .CurrentY - (Screen.TwipsPerPixelY * 2) '+ .TextHeight(oFormation.FormationName)
            .CurrentX = sglOffsetFormationRight - .TextWidth(oFormation.FormationName) - (Screen.TwipsPerPixelX * 2)
            If .CurrentX < sglOffsetFormation Then
               sglOffsetFormation = .CurrentX
            End If
            
            oFormation.X = .CurrentX
            oFormation.Y = .CurrentY
            oFormation.Width = .TextWidth(oFormation.FormationName)
            oFormation.Height = .TextHeight(oFormation.FormationName)
            
            'picWellGraphic.Print " " & oCasing.CasingString & " set at " & oCasing.Shoe & " MDRT (" & oCasing.ShoeDepthTVDRT & " TVDRT) "
            'If (oFormation.ActualPrognosisMD <> -1) Or (oFormation.ActualPrognosisMD <> 0) Then
            If (oFormation.ActualPrognosisMD > 0) Then
               picWellGraphic.ForeColor = oSketch.FormationActualColor
            Else
               picWellGraphic.ForeColor = oSketch.FormationPrognosisColor
            End If
            picWellGraphic.Print oFormation.FormationName
         End If
      End If
      
      picWellGraphic.ForeColor = lOldForeColor
      
      .fillColor = vbBlack
      .DrawStyle = vbSolid
   Next
End With

exit_sub:
   ReleaseObject oFormation
   Exit Sub

err_handler:
   Resume exit_sub
End Sub


Public Sub DrawBitRuns(ByVal picWellGraphic As Object)
Dim lastDepthOut As Double
'Dim lastDepthIn As Double
Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim oBit As CBit
Dim lBitRun As Long
Dim lBitColor As Long
'Dim startTime As Long
'Dim endTime As Long
Dim dblDepthInPos As Double
Dim dblDepthOutPos As Double

'   startTime = GetTickCount
   
   picWellGraphic.DrawStyle = vbSolid

   lBitColor = oSketch.BitColor
   
   sngX = sglOffsetBitRun
   sngX = sglOffsetX + (sglOffsetBitRun - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   'If oSketch.Bits.Count > 3 Then
   If lBitColumns > 1 Then
      'sngDstX = sglOffsetBitRun + ((oSketch.Bits.Count + 1) * 8) * Screen.TwipsPerPixelX
      'sngDstX = sglOffsetBitRun + ((lBitColumns + 1) * (8 + 4)) * sTwipsPerPixelX
      'sngDstX = sglOffsetBitRun + ((lBitColumns + 0) * (8 + 4)) * sTwipsPerPixelX
      'sngDstX = sglOffsetBitRun + ((lBitColumns + 0) * (8)) * sTwipsPerPixelX
      'sngDstX = sglOffsetBitRun + ((lBitColumns + 0) * (8)) * sTwipsPerPixelX + sTwipsPerPixelX8 '4 + sTwipsPerPixelX4
      sngDstX = sglOffsetBitRun + (lBitColumns * sTwipsPerPixelX8) + sTwipsPerPixelX8  '4 + sTwipsPerPixelX4
   Else
      'sngDstX = sglOffsetBitRun + (32 * Screen.TwipsPerPixelX)   '4 * 8
      'sngDstX = sglOffsetBitRun + (24 * Screen.TwipsPerPixelX)   '3 * 8
      'sngDstX = sglOffsetBitRun + (2 * (8 + 4) * sTwipsPerPixelX)
      'sngDstX = sglOffsetBitRun + (1 * (8 + 4) * sTwipsPerPixelX)
      'sngDstX = sglOffsetBitRun + (1 * (8) * sTwipsPerPixelX) + sTwipsPerPixelX8 '4 + sTwipsPerPixelX4
      sngDstX = sglOffsetBitRun + (sTwipsPerPixelX8) + sTwipsPerPixelX8 '4 + sTwipsPerPixelX4
   End If
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom

   picWellGraphic.FillStyle = vbFSSolid
   picWellGraphic.fillColor = oSketch.BitBackColor
   picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B  'F


   'Clear Log Area
   ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite


   On Error Resume Next
   picWellGraphic.FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      picWellGraphic.FontName = "Arial"
   End If
   On Error GoTo err_handler
   picWellGraphic.FontSize = 10
   picWellGraphic.FontBold = True
   DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Bit Run"
   
   If Not (oSketch.Bits Is Nothing) Then
      If oSketch.Bits.Count > 0 Then
         lBitRun = 1
         lastDepthOut = 0
         For Each oBit In oSketch.Bits
            If oBit.DepthIn < lastDepthOut Then
               lBitRun = lBitRun + 1
            End If
            lastDepthOut = oBit.DepthOut     'Bottom Depth
            
            dblDepthOutPos = (lastDepthOut * sglFactorY) + sglOffsetY
            dblDepthInPos = (oBit.DepthIn * sglFactorY) + sglOffsetY
            
            dblDepthInPos = (dblDepthInPos \ sTwipsPerPixelY) * sTwipsPerPixelY
            dblDepthOutPos = (dblDepthOutPos \ sTwipsPerPixelY) * sTwipsPerPixelY
            'lastDepthIn = oBit.DepthIn       'Top Depth
            
            'sngX = sglOffsetX + (122 + 6) * 15 + ((iCasing - 1) * 4) * Screen.TwipsPerPixelX
            'sngX = sglOffsetLogging + ((iLogSuite - 1) * 8) * Screen.TwipsPerPixelX
            'sngX = sglOffsetX + ((sglOffsetBitRun + ((lBitRun) * 8) * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
            sngX = sglOffsetX + (sglOffsetBitRun + (lBitRun * sTwipsPerPixelX8) - sglOffsetX) * sglFactorX
            sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
            
            'sngY = (((lastDepthIn * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
            'sngY = (dblDepthInPos \ sTwipsPerPixelY) * sTwipsPerPixelY
            sngY = dblDepthInPos
            
            picWellGraphic.DrawStyle = vbSolid
            With oBit
               .X = sngX - (sTwipsPerPixelX5)
               .Width = (sTwipsPerPixelX * 9)
               .Y = sngY   'dblDepthInPos
               .Height = dblDepthOutPos - sngY
            End With
            
            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.Line (sngX - sTwipsPerPixelX4, sngY)-(sngX + sTwipsPerPixelX5, sngY), lBitColor
            picWellGraphic.Line (sngX - sTwipsPerPixelX3, (dblDepthInPos + sTwipsPerPixelY3))-(sngX, dblDepthInPos), lBitColor
            picWellGraphic.Line (sngX + sTwipsPerPixelX3, (dblDepthInPos + sTwipsPerPixelY3))-(sngX, dblDepthInPos), lBitColor
            
            If Not oBit.ThisHole Then
               'picWellGraphic.DrawStyle = vbDash
               picWellGraphic.DrawStyle = vbDot
            End If
            picWellGraphic.Line (sngX, dblDepthInPos)-(sngX, dblDepthOutPos), lBitColor
            
            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.Line (sngX - sTwipsPerPixelX3, (dblDepthOutPos - sTwipsPerPixelY3))-(sngX, dblDepthOutPos), lBitColor
            picWellGraphic.Line (sngX + sTwipsPerPixelX3, (dblDepthOutPos - sTwipsPerPixelY3))-(sngX, dblDepthOutPos), lBitColor
            picWellGraphic.Line (sngX - sTwipsPerPixelX4, dblDepthOutPos)-(sngX + sTwipsPerPixelX5, dblDepthOutPos), lBitColor
         Next
      End If
   End If

exit_sub:
'DoEvents
'   endTime = GetTickCount
'Debug.Print startTime & "  " & endTime & "  " & endTime - startTime
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub DrawSurvey(ByVal picWellGraphic As Object)
   Dim sngX As Double
   Dim sngY As Double
   Dim sngDstX As Double
   Dim sngDstY As Double
   Dim sTxt As String
   Dim oCutting As CCutting
   Dim sngTemp As Single

   If bShowSurvey Then
      picWellGraphic.DrawStyle = vbSolid
      
      With picWellGraphic
      
         sngX = sglOffsetSurvey
         sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
         sngY = sglOffsetY
         sngDstX = sglOffsetSurvey + (sTwipsPerPixelX32)
         sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
         sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
         
         .FillStyle = vbFSSolid
         .fillColor = oSketch.SurveyBackColor
         picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
         
         On Error Resume Next
         .FontName = "Arial Narrow"
         If Err.Number <> 0 Then
            .FontName = "Arial"
         End If
         On Error GoTo err_handler
         .FontSize = 10
         .FontBold = True
         DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Survey"
         
      End With
      
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Public Sub DrawCuttings(ByVal picWellGraphic As Object)
'separated from DrawSketch function (ARS-20130406)

   Dim lPlotCuttingNoReturnColor As Long
   Dim lPlotCuttingColor As Long
   
   Dim dblMaxCuttingInterval As Single

   Dim sngX As Double
   Dim sngY As Double
   Dim sngDstX As Double
   Dim sngDstY As Double
   Dim sTxt As String
   Dim oCutting As CCutting
   Dim sngTemp As Single

   dblMaxCuttingInterval = oSketch.MaxCuttingInterval
   lPlotCuttingColor = oSketch.CuttingColor
   lPlotCuttingNoReturnColor = oSketch.CuttingNoReturnColor
   
   picWellGraphic.DrawStyle = vbSolid
   
   sngX = sglOffsetCuttings
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   sngDstX = sglOffsetCuttings + (sTwipsPerPixelX32)
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
   
   With picWellGraphic
   
      .FillStyle = vbFSSolid
      .fillColor = oSketch.CuttingBackColor
      picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
      
      'Clear Log Area
      ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
      
      picWellGraphic.FontSize = 7.5 '8
      picWellGraphic.FontBold = False
      sTxt = Trim$(Format(dblMaxCuttingInterval)) 'oSketch.MaxCuttingInterval
      'picWellGraphic.CurrentX = sglOffsetCuttings + (Screen.TwipsPerPixelX * 32) - .TextWidth(sTxt)
      picWellGraphic.CurrentX = sngDstX - .TextWidth(sTxt)
      picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
      picWellGraphic.Print sTxt
   
      
   
       On Error Resume Next
      .FontName = "Arial Narrow"
      If Err.Number <> 0 Then
         .FontName = "Arial"
      End If
      On Error GoTo err_handler
      .FontSize = 10
      .FontBold = True
      DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Cuttings"
   
      If Not (oSketch.Cuttings Is Nothing) Then
         If oSketch.Cuttings.Count > 0 Then
            sngX = sngX + (sTwipsPerPixelX)
            
            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.FillStyle = vbFSSolid
            picWellGraphic.fillColor = lPlotCuttingColor
            
            For Each oCutting In oSketch.Cuttings
               
               'sngX = sglOffsetCuttings + (Screen.TwipsPerPixelX * 1)
               sngY = (((oCutting.IntervalTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
      
               
               With oCutting
               'If .IntervalTopDepth = 4290 Then Stop
                  .X = sngX 'sglOffsetCuttings + (Screen.TwipsPerPixelX * 1)
                  .Width = 1
                  If dblMaxCuttingInterval > 0 Then
                     If Not .NoReturn Then
                        sngTemp = .SampleInterval / dblMaxCuttingInterval
                     Else
                        sngTemp = 1 '.SampleInterval / oSketch.MaxCuttingInterval
                     End If
                     '.Width = (sngDstX - sngX) / sglFactorX - sglOffsetX - (Screen.TwipsPerPixelX * 1)   '(Screen.TwipsPerPixelX * 30) * sngTemp
                     .Width = ((sngDstX - sngX) - (sTwipsPerPixelX)) * sngTemp
                  Else
                     .Width = 0
                  End If
                  .Y = sngY
                  .Height = (.IntervalBottomDepth * sglFactorY) + sglOffsetY - sngY
                  
                  'If .ThisHole Then
                  'Else
                  '   picWellGraphic.FillStyle = vbDiagonalCross
                  'End If
                  
                  If Not .NoReturn Then
                     'picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), lPlotCuttingColor, B 'F     'vbGreen, B
                     picWellGraphic.Line (sngX, sngY)-((sngX + .Width), (sngY + .Height)), lPlotCuttingColor, B 'F     'vbGreen, B
                  Else
                     picWellGraphic.fillColor = lPlotCuttingNoReturnColor
                     picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), lPlotCuttingNoReturnColor, B  'F     'vbGreen, B
                     picWellGraphic.fillColor = lPlotCuttingColor
                  End If
               End With
            Next
         End If
      End If
   End With
   
   DrawLessonsLearnt picWellGraphic, LME_CUTTING
   
   picWellGraphic.ForeColor = vbBlack
   
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub DrawLessonsLearnt(ByVal picWellGraphic As Object, Optional ModuleName As LessonsModuleEnum = LME_ALL)

Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim oLesson As CLesson

Dim iLogSuite As Integer
Dim oLogSuite As CLoggingSuite
Dim iCasing As Integer
Dim nCasings As Integer
Dim oCasing As CCasing
Dim iLWDRun As Integer
Dim oLWD As CLWD

Dim bDrawLesson As Boolean

      If Not (oSketch.Lessons Is Nothing) Then
         If oSketch.Lessons.Count > 0 Then
            For Each oLesson In oSketch.Lessons
            
               bDrawLesson = False
            
                  Select Case oLesson.SourceName
                     Case "Cuttings_Description_Header_Table"
                        If ModuleName = LME_CUTTING Or ModuleName = LME_ALL Then
                           
                           sngX = sglOffsetCuttings
                           sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                           sngX = sngX + (sTwipsPerPixelX)
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                     
                           bDrawLesson = True
                     
                        End If
                     
                     Case "Well_Targets_Table"
                        If ModuleName = LME_TARGET Or ModuleName = LME_ALL Then
                        
                           sngX = sglOffsetX + (sTwipsPerPixelX)
                           sngY = ((oLesson.Depth * sglFactorY) + sglOffsetY) - ((sTwipsPerPixelY5))
                        
                           bDrawLesson = True
                           
                        End If
                        
                     Case "Wireline_Run_Table", "Wireline_Mud_Table", "Wireline_Header_Table"
                        If ModuleName = LME_WIRELINE Or ModuleName = LME_ALL Then
                        
                           sngX = sglOffsetLogging '+ (Screen.TwipsPerPixelX * 1)
                           sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                           sngX = sngX + (sTwipsPerPixelX)
                           
                           If oSketch.LogSuites.Count > 0 Then
                              iLogSuite = 0
                              For Each oLogSuite In oSketch.LogSuites
                                 iLogSuite = iLogSuite + 1
                                 If oLogSuite.SuiteID = oLesson.SourceID Then
                                    sngX = (sglOffsetLogging + ((iLogSuite) * 8) * sTwipsPerPixelX)
                                    sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                                    sngX = sngX - (sTwipsPerPixelX5)
                                    Exit For
                                 ElseIf oLogSuite.SuiteID = SuiteFromRun(oLesson.SourceID) Then
                                    sngX = (sglOffsetLogging + ((iLogSuite) * 8) * sTwipsPerPixelX)
                                    sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                                    sngX = sngX - (sTwipsPerPixelX5)
                                    Exit For
                                 End If
                              Next
                           End If
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                        
                           bDrawLesson = True
                           
                        End If
                        
                     Case "Well_Table"
                        If ModuleName = LME_WELL Or ModuleName = LME_ALL Then
                        
                           sngX = sglOffsetX + (sTwipsPerPixelX)
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                        
                           bDrawLesson = True
                           
                        End If
                        
                     Case "Core_Header_Table"
                        If ModuleName = LME_CORING Or ModuleName = LME_ALL Then
                        
                           sngX = sglOffsetCoring + (sTwipsPerPixelX * 11)
                           sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                     
                           bDrawLesson = True
                           
                        End If
                        
                     Case "Well_Formation_Top_Table"
                        If ModuleName = LME_FORMATION Or ModuleName = LME_ALL Then
                        
                           sngX = sglOffsetFormationRight - (sTwipsPerPixelX * 10)
                           sngY = ((oLesson.Depth * sglFactorY) + sglOffsetY) - ((sTwipsPerPixelY5))
                        
                           bDrawLesson = True
                           
                        End If
                        
                     Case "Well_Casing_Table"
                        If ModuleName = LME_CASING Or ModuleName = LME_ALL Then
                        
                           If oSketch.Casings.Count > 0 Then
                              iCasing = 0
                              nCasings = oSketch.Casings.Count
                              For Each oCasing In oSketch.Casings
                                 iCasing = iCasing + 1
                                 If oCasing.CasingID = oLesson.SourceID Then
                                    
         '                           sngX = sCasingLeft + ((nCasings) * 8) * Screen.TwipsPerPixelX - Screen.TwipsPerPixelX * 2
         '                           sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                                    sngX = sCasingLeft + ((nCasings - 1) * 7) * sTwipsPerPixelX + (sTwipsPerPixelX5)
                                    sngX = sngX + (sTwipsPerPixelX4)    'Add space for Hole
                                    sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                                    sngX = (sngX \ sTwipsPerPixelX) * sTwipsPerPixelX
         '                           sngDstX = sCasingLeft + 450 + (((nCasings - 1) * 8)) * Screen.TwipsPerPixelX - (Screen.TwipsPerPixelX * 2)
         '                           sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
                                    'sngDstX = sCasingLeft + 450 + 60 + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
                                    sngDstX = sCasingLeft + (30 + 4) * sTwipsPerPixelX + (((nCasings - iCasing) * 14) + (iCasing - 1) * 7) * sTwipsPerPixelX + sTwipsPerPixelX2
                                    sngDstX = sngDstX - (sTwipsPerPixelX4)
                                    sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
                                    sngDstX = ((sngDstX \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
                                    
                                    sngX = sngX + (sngDstX - sngX) / 2
                                    sngX = sngX - (sTwipsPerPixelX5)
                                    Exit For
                                 End If
                              Next
                           End If
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                        
                           bDrawLesson = True
                           
                        End If
                          
                     Case "Well_Abandonment_Plug_Table"
                        If ModuleName = LME_ABANDONMENT_PLUG Or ModuleName = LME_ALL Then
                     
                           If oSketch.Plugs.Count > 0 Then
                              sngX = oSketch.Plugs(1).X + (oSketch.Plugs(1).Width / 2) - (sTwipsPerPixelX5)
                           Else
                              sngX = sglOffsetX + (sTwipsPerPixelX)
                           End If
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                        
                           bDrawLesson = True
                           
                        End If
                        
                     Case "LWD_HEADER", "LWD_TOOLS"
                     
                        If ModuleName = LME_LWD Or ModuleName = LME_ALL Then
                        
                        'If oLesson.SourceName = "LWD_HEADER" Or oLesson.SourceName = "LWD_TOOLS" Then
                           sngX = sglOffsetLWD  '+ (Screen.TwipsPerPixelX * 1)
                           sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                           sngX = sngX + (sTwipsPerPixelX)
                           
                           If oSketch.LWDs.Count > 0 Then
                              iLWDRun = 0
                              For Each oLWD In oSketch.LWDs
                                 iLWDRun = iLWDRun + 1
                                 If oLWD.LWDID = oLesson.SourceID Then
                                    sngX = (sglOffsetLWD + ((iLWDRun) * 8) * sTwipsPerPixelX)
                                    sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                                    sngX = sngX - (sTwipsPerPixelX5)
                                    Exit For
                                 ElseIf oLWD.LWDID = LWDRunFromTool(oLesson.SourceID) Then
                                    sngX = (sglOffsetLWD + ((iLWDRun) * 8) * sTwipsPerPixelX)
                                    sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
                                    sngX = sngX - (sTwipsPerPixelX5)
                                    Exit For
                                 End If
                              Next
                           End If
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                           
                           'sngX = sglOffsetX + (Screen.TwipsPerPixelX * 1)
                           'sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ Screen.TwipsPerPixelY) * Screen.TwipsPerPixelY
                        
                           bDrawLesson = True
                           
                        End If
                        
                     Case Else
                        If ModuleName = LME_ALL Then
                        
                           sngX = sglOffsetX + (sTwipsPerPixelX)
                           sngY = (((oLesson.Depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                  
                           bDrawLesson = True
                           
                        End If
                        
                  End Select
               
                  If bDrawLesson Then
                  
                     With oLesson
                        .X = sngX
                        .Y = sngY - (sTwipsPerPixelY5)
                        .Width = (sTwipsPerPixelX * 10)
                        .Height = (sTwipsPerPixelY * 10)
                     End With
                     'mdiGeois.imlLessonFlag.ListImages("Lesson").Draw .hdc, sngX, sngY, imlTransparent
                     'mdiGeois.imlLessonFlag.ListImages(1).Draw .hdc, sngX, sngY, imlTransparent
                     On Error Resume Next
                     mdiGeois.imlLessonFlag.ListImages(oLesson.ImpactOnOps + 1).Draw picWellGraphic.hDC, sngX, sngY, imlTransparent
                     If Err.Number <> 0 Then
                        mdiGeois.imlLessonFlag.ListImages("Lesson").Draw picWellGraphic.hDC, sngX, sngY, imlTransparent
                     End If
                  
                  End If
               
            Next
         End If
      End If

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub

Private Sub DrawMud(ByVal picWellGraphic As Object)
Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim sTxt As String
Dim oMud As CMud
Dim sngTemp As Single

If bShowMud Then
      picWellGraphic.DrawStyle = vbSolid
      
      sngX = sglOffsetMud
      sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
      sngY = sglOffsetY
      sngDstX = sglOffsetMud + (sTwipsPerPixelX32)
      sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
      
      picWellGraphic.FillStyle = vbFSSolid
      picWellGraphic.fillColor = oSketch.MudBackColor
      picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
      
      picWellGraphic.FontSize = 7.5 '8
      picWellGraphic.FontBold = False
      
      picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
      picWellGraphic.CurrentX = sngX + (sTwipsPerPixelX2)
      sTxt = Trim$(Format(oSketch.MinTotalMud))
      picWellGraphic.Print sTxt
      
      sTxt = Trim$(Format(oSketch.MaxTotalMud))
      picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt) 'sglOffsetGas + (Screen.TwipsPerPixelX * 32) - .TextWidth(sTxt)
      picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
      picWellGraphic.Print sTxt
      
      'sngDstX = sglOffsetMud + (32 * Screen.TwipsPerPixelX)
      'sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
      'picWellGraphic.CurrentX = sngDstX
      'picWellGraphic.CurrentY = sglOffsetY - (Screen.TwipsPerPixelY * 2)
      
      On Error Resume Next
      picWellGraphic.FontName = "Arial Narrow"
      If Err.Number <> 0 Then
         picWellGraphic.FontName = "Arial"
      End If
      On Error GoTo err_handler
      picWellGraphic.FontSize = 10
      picWellGraphic.FontBold = True
      DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Mud"
   
      If Not (oSketch.Muds Is Nothing) Then
         If oSketch.Muds.Count > 0 Then
            sngX = sglOffsetMud
            sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
            sngX = sngX + (sTwipsPerPixelX)
            For Each oMud In oSketch.Muds
               
               With oMud
               'If .DepthMD > 1350 Then Stop
               
                  If .MudWeightIn > 0 Then
                     'sngY = (((oGas.LagDepthMD * sglFactorY) + sglOffsetY) \ Screen.TwipsPerPixelY) * Screen.TwipsPerPixelY
                     sngY = ((oMud.DepthMD * sglFactorY) + sglOffsetY)
            
                     picWellGraphic.DrawStyle = vbSolid
                  
                     .X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                     .Width = 1
                     If oSketch.MaxTotalMud > 0 Then
                        If (oSketch.MaxTotalMud - oSketch.MinTotalMud) <> 0 Then
                           sngTemp = (.MudWeightIn - oSketch.MinTotalMud) / (oSketch.MaxTotalMud - oSketch.MinTotalMud)
                        Else
                           sngTemp = 0
                        End If
                        '.x = .x + (Screen.TwipsPerPixelX * 30) * sngTemp
                        '.x = (sngDstX - .x - Screen.TwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                        .X = sngX + (sngDstX - sngX - sTwipsPerPixelX) * sngTemp '.x+ (sTwipsPerPixelX * 30) * sngTemp
                        '.Width = 1 ' * Screen.TwipsPerPixelX
                        .Width = .X
                        .X = sngX
                        .Width = .Width - .X
                     Else
                        .Width = 0
                     End If
                     .Y = sngY
                     .Height = (((.DepthMD * sglFactorY) + sglOffsetY - sngY) \ sTwipsPerPixelY + 1) * sTwipsPerPixelY
                     
                     '.Width = .X
                     '.X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                     '.Width = .Width - .X
                     picWellGraphic.Line (.X, sngY)-((.X + .Width), sngY), oSketch.MudColor
                     'picWellGraphic.Line (.X, (.Y + (.Height / 2)))-((.X + .Width), (.Y + (.Height / 2))), oSketch.GasBackgroundColor
                     'picWellGraphic.Line ((.X + .Width), (.Y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width), (.Y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2)), oSketch.GasPeakColor
                     'picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), mvarGasPeakColor
                  End If
               End With
            Next
         
         End If
      End If
   
      picWellGraphic.ForeColor = vbBlack
   End If

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   
End Sub


Public Sub DrawHfShow(ByVal picWellGraphic As Object)
Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim sTxt As String
Dim oFluro As CFluro
Dim sngTemp As Single

   picWellGraphic.DrawStyle = vbSolid
   
   sngX = sglOffsetFluroShows
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   sngDstX = sglOffsetFluroShows + (sTwipsPerPixelX32)
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
   
   picWellGraphic.FillStyle = vbFSSolid
   picWellGraphic.fillColor = oSketch.FluroBackColor
   picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
   
   'Clear Log Area
   ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
      
   picWellGraphic.FontSize = 7.5 '8
   picWellGraphic.FontBold = False
   sTxt = "100"
   picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt) 'sglOffsetFluroShows + (Screen.TwipsPerPixelX * 32) - .TextWidth(sTxt)
   picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
   picWellGraphic.Print sTxt
   
   On Error Resume Next
   
   picWellGraphic.FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      picWellGraphic.FontName = "Arial"
   End If
   
   On Error GoTo err_handler
   
   picWellGraphic.FontSize = 10
   picWellGraphic.FontBold = True
   DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Shows"

   If Not (oSketch.Fluros Is Nothing) Then
      If oSketch.Fluros.Count > 0 Then
         sngX = sngX + sTwipsPerPixelX 'sglOffsetFluroShows + (sTwipsPerPixelX)
         For Each oFluro In oSketch.Fluros
            sngY = (((oFluro.IntervalTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
   
            picWellGraphic.DrawStyle = vbSolid
            
            With oFluro
               .X = sngX 'sglOffsetFluroShows + (Screen.TwipsPerPixelX * 1)
               .Width = 1
               sngTemp = .Fluro / 100
               .Width = (sngDstX - sngX - sTwipsPerPixelX) * sngTemp '(Screen.TwipsPerPixelX * 30) * sngTemp
               .Width = ((.Width \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
               .Y = sngY
               .Height = (.IntervalBottomDepth * sglFactorY) + sglOffsetY - sngY
               picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), oSketch.FluroColor, BF      'vbGreen, B
            End With
         Next
      End If
   End If

   picWellGraphic.ForeColor = vbBlack


exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   
End Sub


Public Sub DrawGas(ByVal picWellGraphic As Object)
Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim sTxt As String
Dim oGas As CGas
Dim sngTemp As Single
Dim xCor As Single
Dim yCor As Single

      Dim lPlotColor As Long
      Dim lPlotTripColor As Long
      Dim lPlotPeakColor As Long
      Dim dblMaxScaleGas As Single
      
      If bShowGas Then
         sglOffsetGas = sglOffsetCuttings + (sTwipsPerPixelX32)
         sglOffsetColumnDataRight = sglOffsetGas + (sTwipsPerPixelX32)
      End If
      
      If bShowMLGas Then
         sglOffsetMLGas = sglOffsetCuttings + (sTwipsPerPixelX32)
         sglOffsetColumnDataRight = sglOffsetMLGas + (sTwipsPerPixelX32)
      End If
      
      If bShowGas Then
         
         lPlotColor = oSketch.GasBackgroundColor
         lPlotTripColor = oSketch.GasTripColor
         lPlotPeakColor = oSketch.GasPeakColor
         
         dblMaxScaleGas = oSketch.MaxScaleGas
         
         picWellGraphic.DrawStyle = vbSolid
         
         sngX = sglOffsetGas
         sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
         sngY = sglOffsetY
         sngDstX = sglOffsetGas + (sTwipsPerPixelX32)
         sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
         sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
         
         picWellGraphic.FillStyle = vbFSSolid
         picWellGraphic.fillColor = oSketch.GasBackColor
         picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
         
         'Clear Log Area
         ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
         
         picWellGraphic.FontSize = 7.5 '8
         picWellGraphic.FontBold = False
         sTxt = Trim$(Format(dblMaxScaleGas))
         If dblMaxScaleGas <> oSketch.MaxTotalGas Then
            sTxt = sTxt & "+"
         End If
         picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt) 'sglOffsetGas + (Screen.TwipsPerPixelX * 32) - .TextWidth(sTxt)
         picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
         picWellGraphic.Print sTxt
         
         
   
         On Error Resume Next
         
         picWellGraphic.FontName = "Arial Narrow"
         If Err.Number <> 0 Then
            picWellGraphic.FontName = "Arial"
         End If
         
         On Error GoTo err_handler
         picWellGraphic.FontSize = 10
         picWellGraphic.FontBold = True
         DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Gas"
      
         If Not (oSketch.Gases Is Nothing) Then
            If oSketch.Gases.Count > 0 Then
               'sngX = sngX + (Screen.TwipsPerPixelX * 1) 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
               sngX = sglOffsetGas
               sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
               sngX = sngX + (sTwipsPerPixelX)
                     
               picWellGraphic.DrawStyle = vbSolid
               
               For Each oGas In oSketch.Gases
                  
                  With oGas
                     If .GasType = "BG" Then
                     sngY = (((oGas.GasTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                     
                     'If .IntervalTopDepth = 4290 Then Stop
                        .X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                        .Width = 1
                        If dblMaxScaleGas > 0 Then
                           If Not (.TotalGas > dblMaxScaleGas) Then  'Check for clipping
                              sngTemp = .TotalGas / dblMaxScaleGas
                           Else
                              sngTemp = 1 'oSketch.MaxTotalGas
                           End If
                           
                           '.x = .x + (Screen.TwipsPerPixelX * 30) * sngTemp
                           '.x = (sngDstX - .x - Screen.TwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                           .X = sngX + (sngDstX - sngX - sTwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                           '.Width = 1 ' * Screen.TwipsPerPixelX
                           .Width = .X
                           .X = sngX
                           .Width = .Width - .X
                        Else
                           .Width = 0
                        End If
                        .Y = sngY
                        .Height = (((.GasBottomDepth * sglFactorY) + sglOffsetY - sngY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                        
                        picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), lPlotColor, BF 'oSketch.GasBackgroundColor, BF
                     End If
                  End With
               Next
            
               'sngX = sngX + (Screen.TwipsPerPixelX * 1) 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
               sngX = sglOffsetGas
               sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
               sngX = sngX + (sTwipsPerPixelX)
               
               picWellGraphic.DrawStyle = vbSolid
               
               For Each oGas In oSketch.Gases
                  
                  With oGas
                     If .GasType = "PK" Or .GasType = "TG" Then
                     sngY = (((oGas.GasTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
            
                     
                     'If .IntervalTopDepth = 4290 Then Stop
                        .X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                        .Width = 1
                        If dblMaxScaleGas > 0 Then
                           If Not (.TotalGas > dblMaxScaleGas) Then  'Check for clipping
                              sngTemp = .TotalGas / dblMaxScaleGas
                           Else
                              sngTemp = 1 'oSketch.MaxTotalGas
                           End If
                           
                           '.x = .x + (Screen.TwipsPerPixelX * 30) * sngTemp
                           '.x = (sngDstX - .x - Screen.TwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                           .X = sngX + (sngDstX - sngX - sTwipsPerPixelX) * sngTemp '.x+ (STwipsPerPixelX * 30) * sngTemp
                           '.Width = 1 ' * Screen.TwipsPerPixelX
                           .Width = .X
                           .X = sngX
                           .Width = .Width - .X
                           .Width = ((.Width \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
                        Else
                           .Width = 0
                        End If
                        .Y = sngY
                        .Height = (((.GasBottomDepth * sglFactorY) + sglOffsetY - sngY) \ sTwipsPerPixelY + 1) * sTwipsPerPixelY
                        
                        '.Width = .X
                        '.X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                        '.Width = .Width - .X
                        If .GasType <> "TG" Then
                           picWellGraphic.Line (.X, (.Y + (.Height / 2)))-((.X + .Width), (.Y + (.Height / 2))), lPlotPeakColor 'oSketch.GasPeakColor
                           picWellGraphic.Line ((.X + .Width), (.Y + (.Height / 2)) - (sTwipsPerPixelY2))-((.X + .Width), (.Y + (.Height / 2)) + (sTwipsPerPixelY2)), lPlotPeakColor 'oSketch.GasPeakColor
                        Else
                         '  picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2)), oSketch.GasPeakColor
                         '  'picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2)), oSketch.GasPeakColor
                         '  picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width), (.y + (.Height / 2))), oSketch.GasPeakColor
                         '  picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2))-((.X + .Width), (.y + (.Height / 2))), oSketch.GasPeakColor
                           
                           xCor = (((.X + .Width) - (sTwipsPerPixelX4)) \ sTwipsPerPixelX) * sTwipsPerPixelX
                           yCor = (((.Y + (.Height / 2)) - (sTwipsPerPixelY3)) \ sTwipsPerPixelY) * sTwipsPerPixelY
                           
                           picWellGraphic.PSet (xCor, yCor), lPlotTripColor 'oSketch.GasPeakColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY5), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY6), lPlotTripColor 'oSketch.GasTripColor
                           
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY5), lPlotTripColor 'oSketch.GasTripColor
                        
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
                        
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
                        
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                        End If
                        'picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), mvarGasPeakColor
                     End If
                  End With
               Next
            
            End If
         End If
      
         picWellGraphic.ForeColor = vbBlack
      End If
   
      'Mud Logger Gas
      '===============
      
      Dim dblMaxScaleMLGas As Single
   
      If bShowMLGas Then
         dblMaxScaleMLGas = oSketch.MaxScaleMLGas
         
         lPlotColor = oSketch.GasBackgroundColor
         lPlotTripColor = oSketch.GasTripColor
         lPlotPeakColor = oSketch.GasPeakColor
         
         picWellGraphic.DrawStyle = vbSolid
         
         sngX = sglOffsetMLGas
         sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
         sngY = sglOffsetY
         sngDstX = sglOffsetMLGas + (sTwipsPerPixelX32)
         sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
         sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
         
         picWellGraphic.FillStyle = vbFSSolid
         picWellGraphic.fillColor = oSketch.GasBackColor
         picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
         
         'Clear Log Area
         ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
         
         picWellGraphic.FontSize = 7.5 '8
         picWellGraphic.FontBold = False
         'sTxt = Trim$(Format(oSketch.MaxTotalMLGas)) & "+"
         sTxt = Trim$(Format(dblMaxScaleMLGas))
         If dblMaxScaleMLGas <> oSketch.MaxTotalMLGas Then
            sTxt = sTxt & "+"
         End If
         picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt) 'sglOffsetGas + (Screen.TwipsPerPixelX * 32) - .TextWidth(sTxt)
         picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
         picWellGraphic.Print sTxt
         
         On Error Resume Next
         
         picWellGraphic.FontName = "Arial Narrow"
         If Err.Number <> 0 Then
            picWellGraphic.FontName = "Arial"
         End If
         
         On Error GoTo err_handler
         
         picWellGraphic.FontSize = 10
         picWellGraphic.FontBold = True
         DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Gas" ' "ML Gas"
      
         If Not (oSketch.MLGases Is Nothing) Then
            If oSketch.MLGases.Count > 0 Then
               sngX = sglOffsetMLGas
               sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
               sngX = sngX + (sTwipsPerPixelX)
               
               picWellGraphic.DrawStyle = vbSolid
               
               For Each oGas In oSketch.MLGases
                  
                  With oGas
                     If .TotalGas > 0 Then
                        If .GasType = "BG" Then
                           'sngY = (((oGas.LagDepthMD * sglFactorY) + sglOffsetY) \ Screen.TwipsPerPixelY) * Screen.TwipsPerPixelY
                           sngY = ((.LagDepthMD * sglFactorY) + sglOffsetY)
                  
                        
                           .X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                           .Width = 1
                           If dblMaxScaleMLGas > 0 Then
                              
                              If Not (.TotalGas > dblMaxScaleMLGas) Then  'Check for clipping
                                 sngTemp = .TotalGas / dblMaxScaleMLGas
                              Else
                                 sngTemp = 1 'oSketch.MaxTotalMLGas
                              End If
                              
                              '.x = .x + (Screen.TwipsPerPixelX * 30) * sngTemp
                              '.x = (sngDstX - .x - Screen.TwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                              .X = sngX + (sngDstX - sngX - sTwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                              '.Width = 1 ' * Screen.TwipsPerPixelX
                              .Width = .X
                              .X = sngX
                              .Width = .Width - .X
                              .Width = ((.Width \ sTwipsPerPixelX) + 1) * sTwipsPerPixelX
                           Else
                              .Width = 0
                           End If
                           .Y = sngY
                           .Height = (((.LagDepthMD * sglFactorY) + sglOffsetY - sngY) \ sTwipsPerPixelY + 1) * sTwipsPerPixelY
                           
                           '.Width = .X
                           '.X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                           '.Width = .Width - .X
                           picWellGraphic.Line (.X, sngY)-((.X + .Width), sngY), lPlotColor
                           'picWellGraphic.Line (.X, (.Y + (.Height / 2)))-((.X + .Width), (.Y + (.Height / 2))), oSketch.GasBackgroundColor
                           'picWellGraphic.Line ((.X + .Width), (.Y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width), (.Y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2)), oSketch.GasPeakColor
                           'picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), mvarGasPeakColor
                        End If
                     End If
                  End With
               Next  'For Each oGas In oSketch.MLGases
            
               sngX = sglOffsetMLGas
               sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
               sngX = sngX + (sTwipsPerPixelX)
   
               picWellGraphic.DrawStyle = vbSolid
   
               For Each oGas In oSketch.MLGases
   
                  With oGas
                     If .GasType = "PK" Or .GasType = "TG" Then
                        sngY = (((.GasTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
   
   
                     'If .IntervalTopDepth = 4290 Then Stop
                        .X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                        .Width = 1
                        If dblMaxScaleMLGas > 0 Then
                           If Not (.TotalGas > dblMaxScaleMLGas) Then  'Check for clipping
                              sngTemp = .TotalGas / dblMaxScaleMLGas
                           Else
                              sngTemp = 1 'oSketch.MaxTotalMLGas
                           End If
                           'sngTemp = .TotalGas / oSketch.MaxTotalMLGas
                           '.x = .x + (Screen.TwipsPerPixelX * 30) * sngTemp
                           '.x = (sngDstX - .x - Screen.TwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                           .X = sngX + (sngDstX - sngX - sTwipsPerPixelX) * sngTemp '.x+ (Screen.TwipsPerPixelX * 30) * sngTemp
                           '.Width = 1 ' * Screen.TwipsPerPixelX
                           .Width = .X
                           .X = sngX
                           .Width = .Width - .X
                        Else
                           .Width = 0
                        End If
                        .Y = sngY
                        .Height = (((.GasBottomDepth * sglFactorY) + sglOffsetY - sngY) \ sTwipsPerPixelY + 1) * sTwipsPerPixelY
   
                        '.Width = .X
                        '.X = sngX 'sglOffsetGas + (Screen.TwipsPerPixelX * 1)
                        '.Width = .Width - .X
                        If .GasType <> "TG" Then
                           picWellGraphic.Line (.X, (.Y + (.Height / 2)))-((.X + .Width), (.Y + (.Height / 2))), lPlotPeakColor 'oSketch.GasPeakColor
                           picWellGraphic.Line ((.X + .Width), (.Y + (.Height / 2)) - (sTwipsPerPixelY2))-((.X + .Width), (.Y + (.Height / 2)) + (sTwipsPerPixelY2)), lPlotPeakColor 'oSketch.GasPeakColor
                        Else
                         '  picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2)), oSketch.GasPeakColor
                         '  'picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2)), oSketch.GasPeakColor
                         '  picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) - (Screen.TwipsPerPixelY * 2))-((.X + .Width), (.y + (.Height / 2))), oSketch.GasPeakColor
                         '  picWellGraphic.Line ((.X + .Width) - (Screen.TwipsPerPixelX * 3), (.y + (.Height / 2)) + (Screen.TwipsPerPixelY * 2))-((.X + .Width), (.y + (.Height / 2))), oSketch.GasPeakColor
   
   
   
                           xCor = (((.X + .Width) - (sTwipsPerPixelX4)) \ sTwipsPerPixelX) * sTwipsPerPixelX
                           yCor = (((.Y + (.Height / 2)) - (sTwipsPerPixelY3)) \ sTwipsPerPixelY) * sTwipsPerPixelY
   
                           picWellGraphic.PSet (xCor, yCor), lPlotTripColor  'oSketch.GasPeakColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY5), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY6), lPlotTripColor 'oSketch.GasTripColor
   
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY5), lPlotTripColor 'oSketch.GasTripColor
   
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
   
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY2), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY4), lPlotTripColor 'oSketch.GasTripColor
   
                           xCor = xCor + sTwipsPerPixelX
                           picWellGraphic.PSet (xCor, yCor + sTwipsPerPixelY3), lPlotTripColor 'oSketch.GasTripColor
                        End If
                        'picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), mvarGasPeakColor
                     End If
                  End With
               Next
            
            End If
         End If
      
         picWellGraphic.ForeColor = vbBlack
      End If

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   
End Sub

Public Sub DrawCoring(ByVal picWellGraphic As Object)
Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim iCoring As Integer
Dim oCoring As CCoring

   picWellGraphic.DrawStyle = vbSolid
   
   sngX = sglOffsetCoring
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   sngDstX = sglOffsetCoring + (sTwipsPerPixelX32) 'sglOffsetCuttings
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
   
   picWellGraphic.FillStyle = vbFSSolid
   picWellGraphic.fillColor = oSketch.CoringBackColor
   picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B
   
   'Clear Log Area
   ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
   
   On Error Resume Next
   
   picWellGraphic.FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      picWellGraphic.FontName = "Arial"
   End If
   
   On Error GoTo err_handler
   
   picWellGraphic.FontSize = 10
   picWellGraphic.FontBold = True
   DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Coring"
   
   If Not (oSketch.Corings Is Nothing) Then
      If oSketch.Corings.Count > 0 Then
         iCoring = 0
         For Each oCoring In oSketch.Corings
            iCoring = iCoring + 1
            
            sngX = sglOffsetCoring + (8 * sTwipsPerPixelX)
            sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
            sngY = (((oCoring.MinDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
   
            picWellGraphic.DrawStyle = vbSolid
            
            With oCoring
               .X = sngX '- (Screen.TwipsPerPixelX * 3)
               .Width = (sTwipsPerPixelX * 16) '7)
               .Width = .Width * sglFactorX
               'sngX = sglOffsetCoring + ((4) * 8) * Screen.TwipsPerPixelX
               .Y = sngY
               .Height = (oCoring.MaxDepth * sglFactorY) + sglOffsetY - sngY
   
               picWellGraphic.fillColor = oSketch.CoringColor
               If .ThisHole Then
                  picWellGraphic.FillStyle = vbFSSolid
               Else
                  picWellGraphic.FillStyle = vbDiagonalCross
               End If
               
               picWellGraphic.Line (.X, .Y)-((.X + .Width), (.Y + .Height)), oSketch.CoringColor, B 'F     'vbGreen, B
               picWellGraphic.Line (.X - (sTwipsPerPixelX5), .Y)-((.X + .Width + (sTwipsPerPixelX6)), .Y), oSketch.CoringSectionColor
               picWellGraphic.Line (.X - (sTwipsPerPixelX5), (.Y + .Height))-((.X + .Width) + (sTwipsPerPixelX6), (.Y + .Height)), oSketch.CoringSectionColor
               
            
            End With
         Next
      End If
   End If

   picWellGraphic.ForeColor = vbBlack

   DrawLessonsLearnt picWellGraphic, LME_CORING

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   
End Sub

Public Sub DrawLWD(ByVal picWellGraphic As Object)
Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim iLWDRun As Integer
Dim oLWD As CLWD

   picWellGraphic.DrawStyle = vbSolid

   sngX = sglOffsetLWD
   sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   'sngDstX = sglOffsetLWD + (32 * Screen.TwipsPerPixelX) 'sglOffsetCoring
   If oSketch.LWDs.Count > 1 Then
      'sngDstX = sglOffsetLWD + ((oSketch.LWDs.Count + 1) * 8) * sTwipsPerPixelX
      sngDstX = sglOffsetLWD + (oSketch.LWDs.Count * sTwipsPerPixelX8) + sTwipsPerPixelX8
   Else
      'sngDstX = sglOffsetLWD + (sTwipsPerPixelX32)
      sngDstX = sglOffsetLWD + sTwipsPerPixelX8 + sTwipsPerPixelX8
   End If
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom


   picWellGraphic.FillStyle = vbFSSolid
   picWellGraphic.fillColor = oSketch.LWDBackColor
   picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B 'F

   'Clear Log Area
   ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite

   On Error Resume Next
   picWellGraphic.FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      picWellGraphic.FontName = "Arial"
   End If
   
   On Error GoTo err_handler
   
   picWellGraphic.FontSize = 10
   picWellGraphic.FontBold = True
   DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "LWD"

   If Not (oSketch.LWDs Is Nothing) Then
      If oSketch.LWDs.Count > 0 Then
         iLWDRun = 0
         For Each oLWD In oSketch.LWDs
            iLWDRun = iLWDRun + 1

            Dim MinDepth As Double, MaxDepth As Double
            MinDepth = GetLWDAcquisitionInterval(SqlChar(oLWD.LWDID))(0)
            MaxDepth = GetLWDAcquisitionInterval(SqlChar(oLWD.LWDID))(1)

            'sngX = sglOffsetX + (122 + 6) * 15 + ((iCasing - 1) * 4) * Screen.TwipsPerPixelX
            'sngX = sglOffsetLogging + ((iLogSuite - 1) * 8) * Screen.TwipsPerPixelX
            sngX = sglOffsetX + ((sglOffsetLWD + ((iLWDRun) * 8) * sTwipsPerPixelX) - sglOffsetX) * sglFactorX
            sngY = (((MinDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY

            picWellGraphic.DrawStyle = vbSolid
            With oLWD
               .X = sngX - (sTwipsPerPixelX3)
               .Width = (sTwipsPerPixelX * 9)
               .Y = sngY
               .Height = (MaxDepth * sglFactorY) + sglOffsetY - sngY
            End With

            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.Line (sngX - (sTwipsPerPixelX4), sngY)-(sngX + (sTwipsPerPixelX5), sngY), oSketch.LWDColor
            '''picWellGraphic.Line (sngX - (sTwipsPerPixelX4), 1200)-(sngX + (sTwipsPerPixelX5), 1200), oSketch.LWDColor
            picWellGraphic.Line (sngX - (sTwipsPerPixelX3), (MinDepth * sglFactorY) + sglOffsetY + (sTwipsPerPixelY3))-(sngX, (MinDepth * sglFactorY) + sglOffsetY), oSketch.LWDColor
            picWellGraphic.Line (sngX + (sTwipsPerPixelX3), (MinDepth * sglFactorY) + sglOffsetY + (sTwipsPerPixelY3))-(sngX, (MinDepth * sglFactorY) + sglOffsetY), oSketch.LWDColor

            If Not oLWD.ThisHole Then
               'picWellGraphic.DrawStyle = vbDash
               picWellGraphic.DrawStyle = vbDot
            End If
            picWellGraphic.Line (sngX, (MinDepth * sglFactorY) + sglOffsetY)-(sngX, (MaxDepth * sglFactorY) + sglOffsetY), oSketch.LWDColor

            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.Line (sngX - (sTwipsPerPixelX3), (MaxDepth * sglFactorY) + sglOffsetY - (sTwipsPerPixelY3))-(sngX, (MaxDepth * sglFactorY) + sglOffsetY), oSketch.LWDColor
            picWellGraphic.Line (sngX + (sTwipsPerPixelX3), (MaxDepth * sglFactorY) + sglOffsetY - (sTwipsPerPixelY3))-(sngX, (MaxDepth * sglFactorY) + sglOffsetY), oSketch.LWDColor
            picWellGraphic.Line (sngX - (sTwipsPerPixelX4), (MaxDepth * sglFactorY) + sglOffsetY)-(sngX + (sTwipsPerPixelX5), (MaxDepth * sglFactorY) + sglOffsetY), oSketch.LWDColor
         Next
      End If
   End If
      
   DrawLessonsLearnt picWellGraphic, LME_LWD
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   
End Sub


Public Sub DrawLoggingSuites(ByVal picWellGraphic As Object)  ', ByRef iLogSuite As Integer
'separated from DrawSketch function (ARS-20130405)

Dim sngX As Double
Dim sngY As Double
Dim sngDstX As Double
Dim sngDstY As Double
Dim oLogSuite As CLoggingSuite
Dim iLogSuite As Integer

    picWellGraphic.DrawStyle = vbSolid
   
   sngX = sglOffsetX + (sglOffsetLogging - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   If oSketch.LogSuites.Count > 1 Then
      'sngDstX = sglOffsetLogging + ((oSketch.LogSuites.Count + 1) * 8) * sTwipsPerPixelX
      sngDstX = sglOffsetLogging + (oSketch.LogSuites.Count * sTwipsPerPixelX8) + sTwipsPerPixelX8
   Else
      'sngDstX = sglOffsetLogging + (sTwipsPerPixelX32)
      'sngDstX = sglOffsetLogging + (3 * sTwipsPerPixelX8) + sTwipsPerPixelX8
      sngDstX = sglOffsetLogging + (sTwipsPerPixelX8) + sTwipsPerPixelX8
   End If
   sngDstX = sglOffsetX + (sngDstX - sglOffsetX) * sglFactorX
   sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
   
   picWellGraphic.FillStyle = vbFSSolid
   picWellGraphic.fillColor = oSketch.LoggingBackColor
   picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B 'F
   
   'dstDevice.ForeColor = .Font.Color
   
   'Clear Log Area
   ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
   
   On Error Resume Next
   picWellGraphic.FontName = "Arial Narrow"
   If Err.Number <> 0 Then
      picWellGraphic.FontName = "Arial"
   End If
   On Error GoTo err_handler
   picWellGraphic.FontSize = 10
   picWellGraphic.FontBold = True
   DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Logging"
   
   If Not (oSketch.LogSuites Is Nothing) Then
      If oSketch.LogSuites.Count > 0 Then
         iLogSuite = 0
         For Each oLogSuite In oSketch.LogSuites
            iLogSuite = iLogSuite + 1
            
            'sngX = sglOffsetX + (122 + 6) * 15 + ((iCasing - 1) * 4) * Screen.TwipsPerPixelX
            'sngX = sglOffsetLogging + ((iLogSuite - 1) * 8) * Screen.TwipsPerPixelX
            sngX = sglOffsetLogging + ((iLogSuite) * 8) * sTwipsPerPixelX
            sngX = sglOffsetX + (sngX - sglOffsetX) * sglFactorX
            sngY = (((oLogSuite.MinDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
            
            picWellGraphic.DrawStyle = vbSolid
            With oLogSuite
               .X = sngX - (sTwipsPerPixelX3)
               .Width = (sTwipsPerPixelX * 9)
               .Y = sngY
               .Height = (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY - sngY
            End With
            
            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.Line (sngX - (sTwipsPerPixelX4), sngY)-(sngX + (sTwipsPerPixelX5), sngY), oSketch.LoggingColor
            picWellGraphic.Line (sngX - (sTwipsPerPixelX3), (oLogSuite.MinDepth * sglFactorY) + sglOffsetY + (sTwipsPerPixelY3))-(sngX, (oLogSuite.MinDepth * sglFactorY) + sglOffsetY), oSketch.LoggingColor
            picWellGraphic.Line (sngX + (sTwipsPerPixelX3), (oLogSuite.MinDepth * sglFactorY) + sglOffsetY + (sTwipsPerPixelY3))-(sngX, (oLogSuite.MinDepth * sglFactorY) + sglOffsetY), oSketch.LoggingColor
            
            If Not oLogSuite.ThisHole Then
               'picWellGraphic.DrawStyle = vbDash
               picWellGraphic.DrawStyle = vbDot
            End If
            picWellGraphic.Line (sngX, (oLogSuite.MinDepth * sglFactorY) + sglOffsetY)-(sngX, (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY), oSketch.LoggingColor
            
            picWellGraphic.DrawStyle = vbSolid
            picWellGraphic.Line (sngX - (sTwipsPerPixelX3), (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY - (sTwipsPerPixelY3))-(sngX, (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY), oSketch.LoggingColor
            picWellGraphic.Line (sngX + (sTwipsPerPixelX3), (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY - (sTwipsPerPixelY3))-(sngX, (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY), oSketch.LoggingColor
            picWellGraphic.Line (sngX - (sTwipsPerPixelX4), (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY)-(sngX + (sTwipsPerPixelX5), (oLogSuite.MaxDepth * sglFactorY) + sglOffsetY), oSketch.LoggingColor
         Next
      End If
   End If
   
   DrawLessonsLearnt picWellGraphic, LME_WIRELINE
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Function getSurveyId() As String
'ARS-20130405
'temporary for getting definitive survey id
    Dim ors As ADODB.Recordset
    Dim sSql As String
    Dim surveyId As String

    Set ors = New ADODB.Recordset
    sSql = " SELECT Dir_Survey_ID "
    sSql = sSql & " FROM Dir_Survey_Hdr "
    sSql = sSql & " WHERE Hole_ID = '" & Current.Well.HoleID & "' and Definitive_Survey <> 0"

    RWEB_Open
    ors.open sSql, cnRweb, adOpenDynamic, adLockOptimistic, adCmdText
    Set ors.ActiveConnection = Nothing
    If ors.RecordCount > 0 Then
        surveyId = ors.fields("Dir_Survey_ID").value
    End If

    getSurveyId = surveyId
End Function
    
Public Sub GetDeviationData()
'ARS-20130405
Dim sSql As String
        
        Dim oSurveyHdr As ADODB.Recordset
        Dim ors As ADODB.Recordset
        Dim surveyId As String
        Dim vertSectAzimuth As Single
        
        Dim MaxX As Single
        
        surveyId = getSurveyId()

        Set oSketch.SurveyPoints = New CSurveyPts
        
        oSketch.MaxScaleDeviation = 0
        oSketch.MaxDeviation = 0
        oSketch.MinDeviation = 0


        If Trim(surveyId) = "" Then Exit Sub

        Set oSurveyHdr = New ADODB.Recordset
        RWEB_Open
        Set ors = New ADODB.Recordset
        sSql = " SELECT *"
        sSql = sSql & " FROM Dir_Survey_Station "
        sSql = sSql & " WHERE Dir_Survey_ID = '" & surveyId & "'"
        sSql = sSql & " ORDER BY Dir_Survey_ID,Survey_Depth"
        ors.open sSql, cnRweb, adOpenDynamic, adLockOptimistic, adCmdText
        Set ors.ActiveConnection = Nothing
        ors.MoveFirst

        sSql = "SELECT * FROM Dir_Survey_Hdr "
        sSql = sSql & " WHERE Dir_Survey_ID = '" & surveyId & "'"
        oSurveyHdr.open sSql, cnRweb
        Set oSurveyHdr.ActiveConnection = Nothing
        RWEB_Close
        If oSurveyHdr.State = ObjectStateEnum.adStateOpen Then
            If Not IsNull(oSurveyHdr.fields("Vert_Sect_Plane").value) Then
                vertSectAzimuth = cu.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", oSurveyHdr.fields("Vert_Sect_Plane").value)
            End If
        End If

        Dim oSurvey As CSurveyPt

        If Not ors.EOF Then

            'copy data first
            ors.MoveFirst
            Do While Not ors.EOF
                Set oSurvey = New CSurveyPt
                With oSurvey
                    .SurveyPointID = ors.fields("Station_ID").value
                    .MeasuredDepth = ors.fields("Survey_Depth").value
                    .Inclination = ors.fields("Inclination").value
                    .DogLegSeverity = IIf(Not IsNull(ors.fields("DLS").value), ors.fields("DLS").value, 0)
                End With
                oSketch.SurveyPoints.AddItem oSurvey
                ors.MoveNext
            Loop

            'conversion
            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.MeasuredDepth) Then
                    oSurvey.MeasuredDepth = cu.getX("Dir_Survey_Station", "Survey_Depth", oSurvey.MeasuredDepth)
                End If
            Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.Inclination) Then
                    oSurvey.Inclination = cu.getX("Dir_Survey_Station", "Inclination", oSurvey.Inclination)
                End If
            Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.Azimuth) Then
                    oSurvey.Azimuth = cu.getX("Dir_Survey_Station", "Azimuth", oSurvey.Azimuth)
                End If
            Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.TrueVerticalDepth) Then
                    oSurvey.TrueVerticalDepth = cu.getX("Dir_Survey_Station", "TVDRT", oSurvey.TrueVerticalDepth)
                End If
            Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.TrueVerticalDepthSS) Then
                    oSurvey.TrueVerticalDepthSS = cu.getX("Dir_Survey_Station", "TVDSS", oSurvey.TrueVerticalDepthSS)
                End If
            Next

            'For Each oSurvey In oSketch.SurveyPoints
            '    If Not Double.IsNaN(oSurvey.Local_Y) Then
            '        oSurvey.Local_Y = cu.getX("Dir_Survey_Station", "Local_Y", oSurvey.Local_Y)
            '    End If
            'Next

            'For Each oSurvey In oSketch.SurveyPoints
            '    If Not Double.IsNaN(oSurvey.Local_X) Then
            '        oSurvey.Local_X = cu.getX("Dir_Survey_Station", "Local_X", oSurvey.Local_X)
            '    End If
            'Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.BuildRate) Then
                    oSurvey.BuildRate = cu.getX("Dir_Survey_Station", "Build_Rate", oSurvey.BuildRate)
                End If
            Next

            'For Each oSurvey In oSketch.SurveyPoints
            '    If Not Double.IsNaN(oSurvey.Walk_Rate) Then
            '        oSurvey.Walk_Rate = cu.getX("Dir_Survey_Station", "Walk_Rate", oSurvey.Walk_Rate)
            '    End If
            'Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.DogLegSeverity) Then
                    oSurvey.DogLegSeverity = cu.getX("Dir_Survey_Station", "DLS", oSurvey.DogLegSeverity)
                End If
            Next

            For Each oSurvey In oSketch.SurveyPoints
                If IsNumeric(oSurvey.VerticalSection) Then
                    oSurvey.VerticalSection = cu.getX("Dir_Survey_Station", "Vert_Section", oSurvey.VerticalSection)
                End If
            Next

        End If

        'find max value of inclination
        MaxX = 0
        For Each oSurvey In oSketch.SurveyPoints
            If IsNumeric(oSurvey.Inclination) Then
                If oSurvey.Inclination > MaxX Then
                    MaxX = oSurvey.Inclination
                End If
            End If
        Next
        MaxX = Math.Round(MaxX)
        
        
        '-- ARS-20130529
        
        oSketch.MaxDeviation = MaxX
        
        On Error Resume Next
        OpenSettingsRS sLocalPath
        
        Dim sSetting As String
        
        sSetting = GetSettingFromRS(App.Title, "WellSketchDeviationScale", Current.Well.HoleID, "-1")
        If sSetting <> -1 Then
           oSketch.MaxScaleDeviation = val(sSetting)
        Else
            oSketch.MaxScaleDeviation = MaxX
        End If
        
        CloseSettingsRS
      
        '-- end of ARS-20130529
        
        

exit_sub:
        Exit Sub

err_handler:
        Resume exit_sub
End Sub

Public Sub DrawDeviations(ByVal picWellGraphic As Object)
'ARS-20130405
'MD vs Inclination
    
    If Not bIsVersion5_14 Then Exit Sub
    
    Dim sngX As Double
    Dim sngY As Double
    Dim sngDstX As Double
    Dim sngDstY As Double
    
    Dim sngTop As Double
    Dim sngLeft As Double
    Dim sngBottom As Double
    Dim sngRight As Double
    
    Dim lSectionBorderColor As Long
    Dim lLineColor As Long
    Dim lDotColor As Long
    
    Dim dblAreaWidth As Double
    Dim ScaleX As Double
    Dim oSurvey As CSurveyPt
    Dim dblMaxInclination As Double
    Dim sTxt As String
    
    picWellGraphic.DrawStyle = vbSolid

   'get max inclination
'   If oSketch.SurveyPoints.Count > 0 Then
'      dblMaxInclination = 0
'      For Each oSurvey In oSketch.SurveyPoints
'          If oSurvey.Inclination > dblMaxInclination Then dblMaxInclination = oSurvey.Inclination
'      Next
'   End If
    dblMaxInclination = oSketch.MaxScaleDeviation

    'InitializeColor
    lSectionBorderColor = oSketch.SectionBorderColor
    lLineColor = vbBlack
    lDotColor = vbRed

    'CalculateTopLeft
    sngX = sglOffsetX + (sglOffsetDeviation - sglOffsetX) * sglFactorX
    sngY = sglOffsetY
    sngLeft = sngX
    sngTop = sngY

    'CalculateBottomRight
    'sngDstX = sglOffsetX + (sglOffsetDeviation + sTwipsPerPixelX32 - sglOffsetX) * sglFactorX
    'sngDstX = sngX + (sTwipsPerPixelX32 * sglFactorX)
    sngDstX = sglOffsetX + (sglOffsetDeviation + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
    sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
    sngRight = sngDstX
    sngBottom = sngDstY
    
    
    'DrawLogAreaBox
    picWellGraphic.FillStyle = vbFSSolid
    picWellGraphic.fillColor = oSketch.BitBackColor
    picWellGraphic.Line (sngX, sngY)-(sngDstX, sngDstY), oSketch.SectionBorderColor, B  'F   'oSketch.SectionBorderColor
   
   'Clear Log Area
   ClearLogArea picWellGraphic, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
   
    'DrawMaxValue
   picWellGraphic.FontSize = 7.5 '8
   picWellGraphic.FontBold = False
   sTxt = Trim$(CInt(dblMaxInclination))
   picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt)
   picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
   picWellGraphic.Print sTxt
   
    'DrawLogTitle()
    On Error Resume Next
    picWellGraphic.FontName = "Arial Narrow"
    If Err.Number <> 0 Then
       picWellGraphic.FontName = "Arial"
    End If
    On Error GoTo err_handler
    picWellGraphic.FontSize = 10
    picWellGraphic.FontBold = True
    DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Deviation"
            
    If oSketch.SurveyPoints.Count > 0 Then
            
       'startPoint = calculateStartPoint(oSketch.SurveyPoints(0))
       sngX = sngLeft + (sTwipsPerPixelX)
       sngY = (((oSketch.SurveyPoints(1).MeasuredDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY

       picWellGraphic.DrawStyle = vbSolid
       
       For Each oSurvey In oSketch.SurveyPoints
           'endPoint = calculateEndPoint(s, startPoint)
           dblAreaWidth = (sngRight - sngLeft - sTwipsPerPixelX)
           ScaleX = (oSurvey.Inclination / oSketch.MaxScaleDeviation)
           sngDstX = sngLeft + (ScaleX * dblAreaWidth) '* (oSketch.MaxDeviation / oSketch.MaxScaleDeviation)
           sngDstY = (((oSurvey.MeasuredDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY

           oSurvey.X = sngX
           oSurvey.Y = sngY
           oSurvey.Height = sTwipsPerPixelY
           oSurvey.Width = sTwipsPerPixelX


'           If sngRight > sngX And sngRight > sngDstX Then
      
               picSketch.DrawStyle = vbSolid
               picSketch.Line (sngX, sngY)-(sngDstX, sngDstY), lLineColor
               picSketch.PSet (sngDstX, sngDstY), lDotColor
               
'            End If

           'set new startpoint = endpoint
           'startPoint = New Point(endPoint.X, endPoint.Y)
           sngX = sngDstX
           sngY = sngDstY

       Next

    End If

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub


Private Function getOrderedCuttingTable() As ADODB.Recordset
    Dim ret As New ADODB.Recordset
    ret.fields.Append "Y", adDouble
    ret.fields.Append "Lithology", adInteger
    ret.open
    
    Set getOrderedCuttingTable = ret
End Function

'Original procedure drawing Litho
Public Sub DrawLithology(ByVal picWellGraphic As Object)
'ARS-20130405
'Lithology
    'to avoid flickering, we used picLithoCache hidden picturebox to draw lithology
    'and when drawing process finish, then copy image from picLithoCache to picWellGraphic
    
    DrawLithologyEx picWellGraphic
    Exit Sub
    
    
    If Not bIsVersion5_14 Then Exit Sub
    
    ShowStatus "Drawing Cutting Lithology log, please wait..."
    
'    Debug.Print "********"
'    DebugPrintTime "DrawLithology start"
    
    Dim isUseLithoGraph As Boolean
    
'    DebugPrintTime "Load_Lithology start"
    isUseLithoGraph = gIsUseLithograph    'PrepareLithoDictionary()
'    DebugPrintTime "Load_Lithology finish"
    
    Dim sngX As Double
    Dim sngY As Double
    Dim sngDstX As Double
    Dim sngDstY As Double
    
    Dim sngTop As Double
    Dim sngLeft As Double
    Dim sngBottom As Double
    Dim sngRight As Double
    
    Dim lSectionBorderColor As Long
    Dim lPlotCuttingNoReturnColor As Long
    Dim lPlotCuttingColor As Long
   
    Dim dblAreaWidth As Double
    Dim ScaleX As Double
    Dim oCutting As CCutting
    Dim dblMaxCuttingInterval As Double
    Dim sTxt As String
    
    Dim lg As LithoGraph
    Dim lithoX As Single
    Dim lithoY As Single
    Dim lithoWidth As Single
    Dim lithoHeight As Single
    
    Dim picTarget As PictureBox
    Set picTarget = picLithoCache   'picWellGraphic  '
    
    picWellGraphic.DrawStyle = vbSolid

    'InitializeColor
    lSectionBorderColor = oSketch.SectionBorderColor
    lPlotCuttingColor = oSketch.CuttingColor
    lPlotCuttingNoReturnColor = oSketch.CuttingNoReturnColor
    
    dblMaxCuttingInterval = oSketch.MaxCuttingInterval

    'CalculateTopLeft
    sngX = sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX
    sngY = sglOffsetY
    sngLeft = sngX
    sngTop = sngY

    'CalculateBottomRight
    'sngDstX = sglOffsetX + (sglOffsetDeviation + sTwipsPerPixelX32 - sglOffsetX) * sglFactorX
    'sngDstX = sngX + (sTwipsPerPixelX32 * sglFactorX)
    sngDstX = sglOffsetX + (sglOffsetLithology + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
    sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
    sngRight = sngDstX
    sngBottom = sngDstY
    
    'DrawLogAreaBox
    picWellGraphic.FillStyle = vbFSSolid
    picWellGraphic.fillColor = oSketch.BitBackColor
    picWellGraphic.Line (sngLeft, sngTop)-(sngRight, sngBottom), oSketch.SectionBorderColor, B  'F   'oSketch.SectionBorderColor
   
    'Clear Log Area  -> for partial redraw
    ClearLogArea picWellGraphic, sngLeft, sngTop, sngRight - sngLeft, sngBottom - sngTop, vbWhite
   
    Set lg = New LithoGraph
    Set lg.Dictionary = gObjLithoDict
   
      If picTarget Is picLithoCache Then
          
          'draw the cache Picturebox
          'cache's height is from top line of log area, until bottom line + sglMarginBottom
          'because some logs will be drawn exceed the bottom of log area
          picTarget.Width = sngRight - sngLeft - sTwipsPerPixelX2
          picTarget.Height = sngBottom - sngTop - sTwipsPerPixelY2 + sglMarginBottom
          
          picTarget.Cls
          ClearLogArea picTarget, 0, 0, picLithoCache.Width, picLithoCache.Height - sglMarginBottom, vbWhite
          
          'redraw bottom line of logs, just to make sure that copied image does not erase the bottom line
          Dim dblBottomLineY As Double
          dblBottomLineY = sngBottom - sngTop - sTwipsPerPixelY
         
          picTarget.FillStyle = vbFSSolid
          picTarget.fillColor = oSketch.BitBackColor
          picTarget.Line (0, dblBottomLineY)-(picTarget.Width, dblBottomLineY), oSketch.SectionBorderColor 'F   '
         
          picTarget.Left = 100
          picTarget.Top = sngTop
          picTarget.Visible = False
   
      End If
    
    'DrawMaxValue
''    picWellGraphic.FontSize = 7.5 '8
''    picWellGraphic.FontBold = False
''    sTxt = Trim$(CInt(dblMaxCuttingInterval))
''    picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt)
''    picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
''    picWellGraphic.Print sTxt
   
   
    'DrawLogTitle()
    On Error Resume Next
    picWellGraphic.FontName = "Arial Narrow"
    If Err.Number <> 0 Then
       picWellGraphic.FontName = "Arial"
    End If
    On Error GoTo err_handler
    picWellGraphic.FontSize = 9
    picWellGraphic.FontBold = True
    DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Cutt. Lith"
    picWellGraphic.FontSize = 10
    
    If oSketch.Cuttings.Count > 0 Then
            
       'startPoint = calculateStartPoint(oSketch.SurveyPoints(0))
       sngX = sngLeft + (sTwipsPerPixelX)
       'sngY = (((oSketch.SurveyPoints(1).MeasuredDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY

       picTarget.DrawStyle = vbSolid
       picTarget.FillStyle = vbFSSolid
       picTarget.fillColor = lPlotCuttingColor
            
       For Each oCutting In oSketch.Cuttings
       
            LockWindowUpdate picWellGraphic.hwnd
            
            'startPoint Y
            sngY = (((oCutting.IntervalTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
            
            With oCutting
                lithoX = sngX
                lithoWidth = 1
                If dblMaxCuttingInterval > 0 Then
'                   If Not .NoReturn Then
'                      scaleX = .SampleInterval / dblMaxCuttingInterval
'                   Else
'                      scaleX = 1
'                   End If
                   ScaleX = 1   'always draw full from left to the right
                   lithoWidth = ((sngDstX - sngX) - (sTwipsPerPixelX)) * ScaleX - sTwipsPerPixelX
                Else
                   lithoWidth = 0
                End If
                lithoY = sngY
                lithoHeight = (.IntervalBottomDepth * sglFactorY) + sglOffsetY - sngY
                  
                 If Not isUseLithoGraph Then
                    'if loading dictionary was failed, so draw cutting-like log
                     If Not .NoReturn Then
                        picTarget.Line (sngX, sngY)-((sngX + lithoWidth), (sngY + lithoHeight)), lPlotCuttingColor, B 'F     'vbGreen, B
                     Else
                        picTarget.fillColor = lPlotCuttingNoReturnColor
                        picTarget.Line (lithoX, lithoY)-((lithoX + lithoWidth), (lithoY + lithoHeight)), lPlotCuttingNoReturnColor, B
                        picTarget.fillColor = lPlotCuttingColor
                     End If
                 Else
                     If Not oSketch.Lithologies Is Nothing Then
                        If oSketch.Lithologies.RecordCount > 0 Then
                           oSketch.Lithologies.Filter = "CDAuto='" & oCutting.CuttingID & "'"
                           oSketch.Lithologies.Sort = "Lithology_pc desc, seq asc"
                            
                           If Not oSketch.Lithologies.EOF Then
                              oSketch.Lithologies.MoveFirst

                              LockWindowUpdate picWellGraphic.hwnd
                              If picTarget Is picLithoCache Then
                                 lg.Tile CStr(oSketch.Lithologies("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
                              Else
                                 lg.Tile CStr(oSketch.Lithologies("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
                              End If
                            
                            End If
                        
                        End If
                        oSketch.Lithologies.Filter = adFilterNone
                      End If
             
                 End If
               
            End With

         DoEvents

       Next
      
      'ARS-20130712 Overlay lithology
      If bUseInterpretiveLithology And gInterpretiveLithoVisibility Then
         
         Set adrOverlay = GetLithoOverlayData(Current.Well.HoleID, gUserID)
         
         If Not adrOverlay Is Nothing Then
            If adrOverlay.RecordCount > 0 Then
            
               adrOverlay.MoveFirst
               Do While Not adrOverlay.EOF
               
                  If adrOverlay("Visible") Then
               
                     lithoY = (((adrOverlay("TopDepth") * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                     lithoHeight = (adrOverlay("BottomDepth") * sglFactorY) + sglOffsetY - lithoY
                     
                     If picTarget Is picLithoCache Then
                        lg.Tile CStr(adrOverlay("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
                     Else
                        lg.Tile CStr(adrOverlay("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
                     End If
               
                  End If
               
                  adrOverlay.MoveNext
               Loop
            
            
            End If
         End If
      
      End If
      'end of ARS-20130712 Overlay lithology
      
      'get available lithology from dictionary
      If Not gObjLithoDict Is Nothing Then
         Set adrLU_Litho = gObjLithoDict.Items
      End If
      
      If picTarget Is picLithoCache Then
         'copy image from cache picturebox to litho log area in wellsketch
         picWellGraphic.PaintPicture picTarget.Image, sngLeft + sTwipsPerPixelX, sngTop + sTwipsPerPixelY
      End If
    End If

exit_sub:
   LockWindowUpdate 0
'    DebugPrintTime "DrawLithology finish"
    ShowStatus ""
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, "DrawLithology", 1
   Resume exit_sub

End Sub


'EA 20150213   Procedure Drawing Litho New Grouping Method
Public Sub DrawLithologyEx(ByVal picWellGraphic As Object)
'ARS-20130405
'Lithology
    'to avoid flickering, we used picLithoCache hidden picturebox to draw lithology
    'and when drawing process finish, then copy image from picLithoCache to picWellGraphic
    
    If Not bIsVersion5_14 Then Exit Sub
    
    ShowStatus "Drawing lithology log, please wait..."
    
'    Debug.Print "********"
'    DebugPrintTime "DrawLithology start"
    
    Dim isUseLithoGraph As Boolean
    
'    DebugPrintTime "Load_Lithology start"
    isUseLithoGraph = gIsUseLithograph    'PrepareLithoDictionary()
'    DebugPrintTime "Load_Lithology finish"
    
    Dim sngX As Double
    Dim sngY As Double
    Dim sngDstX As Double
    Dim sngDstY As Double

    Dim sngTop As Double
    Dim sngLeft As Double
    Dim sngBottom As Double
    Dim sngRight As Double
    
    Dim lSectionBorderColor As Long
    Dim lPlotCuttingNoReturnColor As Long
    Dim lPlotCuttingColor As Long
   
    Dim dblAreaWidth As Double
    Dim ScaleX As Double
    Dim oCutting As CCutting
    Dim dblMaxCuttingInterval As Double
    Dim sTxt As String
    
    Dim lg As LithoGraph
    Dim lithoX As Single
    Dim lithoY As Single
    Dim lithoWidth As Single
    Dim lithoHeight As Single
    
    Dim blnFirst As Boolean
    Dim strLithoOld As String
    Dim strLithoNew As String
    Dim sngLithoHeightOld As Single
    Dim sngLithoYOld As Single
    
    Dim picTarget As PictureBox
    Set picTarget = picLithoCache   'picWellGraphic  '
    
    picWellGraphic.DrawStyle = vbSolid

    'InitializeColor
    lSectionBorderColor = oSketch.SectionBorderColor
    lPlotCuttingColor = oSketch.CuttingColor
    lPlotCuttingNoReturnColor = oSketch.CuttingNoReturnColor
    
    dblMaxCuttingInterval = oSketch.MaxCuttingInterval

    'CalculateTopLeft
    sngX = sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX
    sngY = sglOffsetY
    sngLeft = sngX
    sngTop = sngY

    'CalculateBottomRight
    'sngDstX = sglOffsetX + (sglOffsetDeviation + sTwipsPerPixelX32 - sglOffsetX) * sglFactorX
    'sngDstX = sngX + (sTwipsPerPixelX32 * sglFactorX)
    sngDstX = sglOffsetX + (sglOffsetLithology + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
    sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
    sngRight = sngDstX
    sngBottom = sngDstY
    
    'DrawLogAreaBox
    picWellGraphic.FillStyle = vbFSSolid
    picWellGraphic.fillColor = oSketch.BitBackColor
    picWellGraphic.Line (sngLeft, sngTop)-(sngRight, sngBottom), oSketch.SectionBorderColor, B  'F   'oSketch.SectionBorderColor
   
    'Clear Log Area  -> for partial redraw
    ClearLogArea picWellGraphic, sngLeft, sngTop, sngRight - sngLeft, sngBottom - sngTop, vbWhite
   
    Set lg = New LithoGraph
    Set lg.Dictionary = gObjLithoDict
   
      If picTarget Is picLithoCache Then
          
          'draw the cache Picturebox
          'cache's height is from top line of log area, until bottom line + sglMarginBottom
          'because some logs will be drawn exceed the bottom of log area
          picTarget.Width = sngRight - sngLeft '- sTwipsPerPixelX   '<--
          picTarget.Height = sngBottom - sngTop - sTwipsPerPixelY2 + sglMarginBottom
          
          picTarget.Cls
          ClearLogArea picTarget, 0, 0, picLithoCache.Width, picLithoCache.Height - sglMarginBottom, vbWhite
          
          'redraw bottom line of logs, just to make sure that copied image does not erase the bottom line
          Dim dblBottomLineY As Double
          dblBottomLineY = sngBottom - sngTop - sTwipsPerPixelY
         
          picTarget.FillStyle = vbFSSolid
          picTarget.fillColor = oSketch.BitBackColor
          picTarget.Line (0, dblBottomLineY)-(picTarget.Width, dblBottomLineY), oSketch.SectionBorderColor 'F   '
         
          picTarget.Left = 100
          picTarget.Top = sngTop
          picTarget.Visible = False
   
      End If
    
    'DrawMaxValue
''    picWellGraphic.FontSize = 7.5 '8
''    picWellGraphic.FontBold = False
''    sTxt = Trim$(CInt(dblMaxCuttingInterval))
''    picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt)
''    picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
''    picWellGraphic.Print sTxt
   
   
    'DrawLogTitle()
    On Error Resume Next
    picWellGraphic.FontName = "Arial Narrow"
    If Err.Number <> 0 Then
       picWellGraphic.FontName = "Arial"
    End If
    On Error GoTo err_handler
    picWellGraphic.FontSize = 10
    picWellGraphic.FontBold = True
    DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Cutt. Lith"
            
    If oSketch.Cuttings.Count > 0 Then
            
       'startPoint = calculateStartPoint(oSketch.SurveyPoints(0))
       sngX = sngLeft ''+ (sTwipsPerPixelX)
       'sngY = (((oSketch.SurveyPoints(1).MeasuredDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY

       picTarget.DrawStyle = vbSolid
       picTarget.FillStyle = vbFSSolid
       picTarget.fillColor = lPlotCuttingColor
       blnFirst = True
       sngLithoYOld = 0
       sngLithoHeightOld = 0
       For Each oCutting In oSketch.Cuttings
       
            LockWindowUpdate picWellGraphic.hwnd
            
            'startPoint Y
            sngY = (((oCutting.IntervalTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
            
            With oCutting
                lithoX = sngX
                lithoWidth = 1
                If dblMaxCuttingInterval > 0 Then
'                   If Not .NoReturn Then
'                      scaleX = .SampleInterval / dblMaxCuttingInterval
'                   Else
'                      scaleX = 1
'                   End If
                   ScaleX = 1   'always draw full from left to the right
                   'lithoWidth = ((sngDstX - sngX) - (sTwipsPerPixelX)) * ScaleX - sTwipsPerPixelX  '<--
                   lithoWidth = sngDstX - sngX ''((sngDstX - sngX)) * ScaleX - sTwipsPerPixelX
                   
                Else
                   lithoWidth = 0
                End If
                lithoY = sngY
                lithoHeight = (.IntervalBottomDepth * sglFactorY) + sglOffsetY - sngY
                  
                 If Not isUseLithoGraph Then
                    'if loading dictionary was failed, so draw cutting-like log
                     If Not .NoReturn Then
                        picTarget.Line (sngX, sngY)-((sngX + lithoWidth), (sngY + lithoHeight)), lPlotCuttingColor, B 'F     'vbGreen, B
                     Else
                        picTarget.fillColor = lPlotCuttingNoReturnColor
                        picTarget.Line (lithoX, lithoY)-((lithoX + lithoWidth), (lithoY + lithoHeight)), lPlotCuttingNoReturnColor, B
                        picTarget.fillColor = lPlotCuttingColor
                     End If
                 Else
                     If Not oSketch.Lithologies Is Nothing Then
                        If oSketch.Lithologies.RecordCount > 0 Then
                           oSketch.Lithologies.Filter = "CDAuto='" & oCutting.CuttingID & "'"
                           oSketch.Lithologies.Sort = "Lithology_pc desc, seq asc"
                            
                           If Not oSketch.Lithologies.EOF Then
                              strLithoNew = CStr(oSketch.Lithologies("Lithology"))
                              oSketch.Lithologies.MoveFirst

                              LockWindowUpdate picWellGraphic.hwnd
                              If blnFirst Then
                                 strLithoOld = strLithoNew
                                 blnFirst = False
                                 sngLithoHeightOld = lithoHeight
                                 sngLithoYOld = lithoY
                              Else
                                 If strLithoNew <> strLithoOld Then
                                    If picTarget Is picLithoCache Then
                                       'lg.Tile CStr(oSketch.Lithologies("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
                                       lg.Tile strLithoOld, picTarget, lithoX - sngLeft, sngLithoYOld - sngTop, lithoWidth, sngLithoHeightOld
                                    Else
                                       'lg.Tile CStr(oSketch.Lithologies("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
                                       lg.Tile strLithoOld, picTarget, lithoX, sngLithoYOld, lithoWidth, sngLithoHeightOld
                                    End If
                                    sngLithoHeightOld = lithoHeight
                                    sngLithoYOld = lithoY
                                    strLithoOld = strLithoNew
                                 Else
                                    'sngLithoHeightOld = sngLithoHeightOld + lithoHeight
                                    'sngLithoHeightOld = sngLithoHeightOld + lithoHeight - (sngPrevY + lithoHeight - sngY)
                                    sngLithoHeightOld = (lithoY + lithoHeight) - sngLithoYOld
                                 End If
                              End If
                            End If
                        
                        End If
                        oSketch.Lithologies.Filter = adFilterNone
                      End If
             
                 End If
               
            End With

         DoEvents

       Next
       
      If picTarget Is picLithoCache Then
         'lg.Tile CStr(oSketch.Lithologies("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
         lg.Tile strLithoOld, picTarget, lithoX - sngLeft, sngLithoYOld - sngTop, lithoWidth, sngLithoHeightOld
      Else
         'lg.Tile CStr(oSketch.Lithologies("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
         lg.Tile strLithoOld, picTarget, lithoX, sngLithoYOld, lithoWidth, sngLithoHeightOld
      End If
       
      
      'ARS-20130712 Overlay lithology
      If bUseInterpretiveLithology And gInterpretiveLithoVisibility Then
         
         Set adrOverlay = GetLithoOverlayData(Current.Well.HoleID, gUserID)
         
         If Not adrOverlay Is Nothing Then
            If adrOverlay.RecordCount > 0 Then
            
               adrOverlay.MoveFirst
               Do While Not adrOverlay.EOF
               
                  If adrOverlay("Visible") Then
               
                     lithoY = (((adrOverlay("TopDepth") * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                     lithoHeight = (adrOverlay("BottomDepth") * sglFactorY) + sglOffsetY - lithoY
                     
                     If picTarget Is picLithoCache Then
                        lg.Tile CStr(adrOverlay("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
                     Else
                        lg.Tile CStr(adrOverlay("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
                     End If
               
                  End If
               
                  adrOverlay.MoveNext
               Loop
            
            
            End If
         End If
      
      End If
      'end of ARS-20130712 Overlay lithology
      
      'get available lithology from dictionary
      If Not gObjLithoDict Is Nothing Then
         Set adrLU_Litho = gObjLithoDict.Items
      End If
      
      If picTarget Is picLithoCache Then
         'copy image from cache picturebox to litho log area in wellsketch
         'picWellGraphic.PaintPicture picTarget.Image, sngLeft + sTwipsPerPixelX, sngTop + sTwipsPerPixelY
         picWellGraphic.PaintPicture picTarget.Image, sngLeft + sTwipsPerPixelX, sngTop + sTwipsPerPixelY
      End If
    End If

   'AS-20150920
   'sometimes image width is a little wider than log border,
   'solution is drawing the border in the end of log drawing with transparent background
   'DrawLogAreaBox
    picWellGraphic.FillStyle = vbFSTransparent
    picWellGraphic.fillColor = oSketch.BitBackColor
    picWellGraphic.Line (sngLeft, sngTop)-(sngRight, sngBottom), oSketch.SectionBorderColor, B  'F   'oSketch.SectionBorderColor
    
exit_sub:
   LockWindowUpdate 0
'    DebugPrintTime "DrawLithology finish"
    ShowStatus ""
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, "DrawLithology", 1
   Resume exit_sub

End Sub

'Sub SetupFTIRLog(ByVal picWellGraphic As Object)
'   Dim oLogFTIR As New LogFTIR
'
'   With oLogFTIR
'      .Init picWellGraphic
'      .dblMaxCuttingInterval = oSketch.MaxCuttingInterval
'
'      .sngX = sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX
'      .sngY = sglOffsetY
'      .sngDstX = sglOffsetX + (sglOffsetFTIR + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
'      .sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
'
'      .sngLeft = .sngX
'      .sngTop = .sngY
'      .sngRight = .sngDstX
'      .sngBottom = .sngDstY
'
'      .lSectionBorderColor = oSketch.SectionBorderColor
'      .lPlotCuttingColor = oSketch.CuttingColor
'      .lPlotCuttingNoReturnColor = oSketch.CuttingNoReturnColor
'      .lBitBackColor = oSketch.BitBackColor
'
'   End With
'
'
'
'End Sub

Public Sub DrawFTIR(ByVal picWellGraphic As Object)
'ARS-20140514
'FTIR
    'to avoid flickering, we used picLithoCache hidden picturebox to draw lithology
    'and when drawing process finish, then copy image from picLithoCache to picWellGraphic
    
    If Not bIsVersion5_15 Or HIDE_QLITH_LOG Then Exit Sub
    
    ShowStatus "Drawing Quant Lithology log, please wait..."
    
    Dim isUseLithoGraph As Boolean
    
    isUseLithoGraph = gIsUseLithograph    'PrepareLithoDictionary()
    
    Dim sngX As Double
    Dim sngY As Double
    Dim sngDstX As Double
    Dim sngDstY As Double
    
    Dim sngTop As Double
    Dim sngLeft As Double
    Dim sngBottom As Double
    Dim sngRight As Double
    
    Dim lSectionBorderColor As Long
    Dim lPlotCuttingNoReturnColor As Long
    Dim lPlotCuttingColor As Long
   
    Dim dblAreaWidth As Double
    Dim ScaleX As Double
    Dim oCutting As CCutting
    Dim dblMaxCuttingInterval As Double
    Dim sTxt As String
    
    Dim lg As LithoGraph
    Dim lithoX As Single
    Dim lithoY As Single
    Dim lithoWidth As Single
    Dim lithoHeight As Single
    
    Dim picTarget As PictureBox
    Set picTarget = picLithoCache   'picWellGraphic  '
    
    picWellGraphic.DrawStyle = vbSolid

    'InitializeColor
    lSectionBorderColor = oSketch.SectionBorderColor
    lPlotCuttingColor = oSketch.CuttingColor
    lPlotCuttingNoReturnColor = oSketch.CuttingNoReturnColor
    
    dblMaxCuttingInterval = oSketch.MaxCuttingInterval

    'CalculateTopLeft
    sngX = sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX
    sngY = sglOffsetY
    sngLeft = sngX
    sngTop = sngY

    'CalculateBottomRight
    'sngDstX = sglOffsetX + (sglOffsetDeviation + sTwipsPerPixelX32 - sglOffsetX) * sglFactorX
    'sngDstX = sngX + (sTwipsPerPixelX32 * sglFactorX)
    sngDstX = sglOffsetX + (sglOffsetFTIR + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
    sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
    sngRight = sngDstX
    sngBottom = sngDstY
    
    'DrawLogAreaBox
    picWellGraphic.FillStyle = vbFSSolid
    picWellGraphic.fillColor = oSketch.BitBackColor
    picWellGraphic.Line (sngLeft, sngTop)-(sngRight, sngBottom), oSketch.SectionBorderColor, B  'F   'oSketch.SectionBorderColor
   
    'Clear Log Area  -> for partial redraw
    ClearLogArea picWellGraphic, sngLeft, sngTop, sngRight - sngLeft, sngBottom - sngTop, vbWhite
   
    Set lg = New LithoGraph
    Set lg.Dictionary = gObjLithoDict
   
      If picTarget Is picLithoCache Then
          
          'draw the cache Picturebox
          'cache's height is from top line of log area, until bottom line + sglMarginBottom
          'because some logs will be drawn exceed the bottom of log area
          picTarget.Width = sngRight - sngLeft - sTwipsPerPixelX2
          picTarget.Height = sngBottom - sngTop - sTwipsPerPixelY2 + sglMarginBottom
          
          picTarget.Cls
          ClearLogArea picTarget, 0, 0, picLithoCache.Width, picLithoCache.Height - sglMarginBottom, vbWhite
          
          'redraw bottom line of logs, just to make sure that copied image does not erase the bottom line
          Dim dblBottomLineY As Double
          dblBottomLineY = sngBottom - sngTop - sTwipsPerPixelY
         
          picTarget.FillStyle = vbFSSolid
          picTarget.fillColor = oSketch.BitBackColor
          picTarget.Line (0, dblBottomLineY)-(picTarget.Width, dblBottomLineY), oSketch.SectionBorderColor 'F   '
         
          picTarget.Left = 100
          picTarget.Top = sngTop
          picTarget.Visible = False
   
      End If
    
    'DrawMaxValue
''    picWellGraphic.FontSize = 7.5 '8
''    picWellGraphic.FontBold = False
''    sTxt = Trim$(CInt(dblMaxCuttingInterval))
''    picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt)
''    picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
''    picWellGraphic.Print sTxt
   
   
    'DrawLogTitle()
    On Error Resume Next
    picWellGraphic.FontName = "Arial Narrow"
    If Err.Number <> 0 Then
       picWellGraphic.FontName = "Arial"
    End If
    On Error GoTo err_handler
    picWellGraphic.FontSize = 10
    picWellGraphic.FontBold = True
    DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Q-Lith"
    
    If oSketch.Minerals.RecordCount > 0 Then
            
       'startPoint = calculateStartPoint(oSketch.SurveyPoints(0))
       sngX = sngLeft + (sTwipsPerPixelX)
       'sngY = (((oSketch.SurveyPoints(1).MeasuredDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
       ScaleX = 1

       picTarget.DrawStyle = vbSolid
       picTarget.FillStyle = vbFSSolid
       picTarget.fillColor = lPlotCuttingColor
            
            
       Dim dblDepthFrom As Double
       Dim dblDepthTo As Double
       Dim intLithoId As Integer
            
      '---
      If Not oSketch.Minerals Is Nothing Then
         If oSketch.Minerals.RecordCount > 0 Then
            
            oSketch.Minerals.MoveFirst
            
            Do While Not oSketch.Minerals.EOF
            
               LockWindowUpdate picWellGraphic.hwnd
               
               dblDepthFrom = oSketch.Minerals("Depth")
               dblDepthTo = oSketch.Minerals("DepthTo")
               
               If Not IsNull(oSketch.Minerals("Lithology")) Then  'AS-20150505 skip if has no lithology
               
                  intLithoId = oSketch.Minerals("Lithology")
                  
                  sngY = (((dblDepthFrom * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
                  
                  lithoX = sngX
                  lithoWidth = ((sngDstX - sngX) - (sTwipsPerPixelX)) * ScaleX - sTwipsPerPixelX
                  lithoY = sngY
                  lithoHeight = (dblDepthTo * sglFactorY) + sglOffsetY - sngY
                   
                  lg.Tile CStr(intLithoId), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
               
               End If
            
               oSketch.Minerals.MoveNext
               DoEvents
               
            Loop
            
      
         End If
      End If
      
      '---
      
            
''       For Each oCutting In oSketch.Cuttings
''
''            LockWindowUpdate picWellGraphic.hwnd
''
''            'startPoint Y
''            sngY = (((oCutting.IntervalTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
''
''            With oCutting
''                lithoX = sngX
''                lithoWidth = 1
''                If dblMaxCuttingInterval > 0 Then
'''                   If Not .NoReturn Then
'''                      scaleX = .SampleInterval / dblMaxCuttingInterval
'''                   Else
'''                      scaleX = 1
'''                   End If
''                   ScaleX = 1   'always draw full from left to the right
''                   lithoWidth = ((sngDstX - sngX) - (sTwipsPerPixelX)) * ScaleX - sTwipsPerPixelX
''                Else
''                   lithoWidth = 0
''                End If
''                lithoY = sngY
''                lithoHeight = (.IntervalBottomDepth * sglFactorY) + sglOffsetY - sngY
''
''                 If Not isUseLithoGraph Then
''                    'if loading dictionary was failed, so draw cutting-like log
''                     If Not .NoReturn Then
''                        picTarget.Line (sngX, sngY)-((sngX + lithoWidth), (sngY + lithoHeight)), lPlotCuttingColor, B 'F     'vbGreen, B
''                     Else
''                        picTarget.fillColor = lPlotCuttingNoReturnColor
''                        picTarget.Line (lithoX, lithoY)-((lithoX + lithoWidth), (lithoY + lithoHeight)), lPlotCuttingNoReturnColor, B
''                        picTarget.fillColor = lPlotCuttingColor
''                     End If
''                 Else
''                     If Not oSketch.Minerals Is Nothing Then
''                        If oSketch.Minerals.RecordCount > 0 Then
''                           oSketch.Minerals.Filter = "CDAuto='" & oCutting.CuttingID & "'"
''                           oSketch.Minerals.Sort = "Lithology_pc desc, seq asc"
''
''                           If Not oSketch.Minerals.EOF Then
''                              oSketch.Minerals.MoveFirst
''
''                              LockWindowUpdate picWellGraphic.hwnd
''                              If picTarget Is picLithoCache Then
''                                 lg.Tile CStr(oSketch.Minerals("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
''                              Else
''                                 lg.Tile CStr(oSketch.Minerals("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
''                              End If
''
''                            End If
''
''                        End If
''                        oSketch.Minerals.Filter = adFilterNone
''                      End If
''
''                 End If
''
''            End With
''
''         DoEvents
''
''       Next
      
      'get available lithology from dictionary
      If Not gObjLithoDict Is Nothing Then
         Set adrLU_Litho = gObjLithoDict.Items
      End If
      
      If picTarget Is picLithoCache Then
         'copy image from cache picturebox to litho log area in wellsketch
         picWellGraphic.PaintPicture picTarget.Image, sngLeft + sTwipsPerPixelX, sngTop + sTwipsPerPixelY
      End If
    End If

exit_sub:
   LockWindowUpdate 0
'    DebugPrintTime "DrawLithology finish"
    ShowStatus ""
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, "DrawLithology", 1
   Resume exit_sub

End Sub

Private Function getDepthFromY(Y As Double) As Double
'this function DOES NOT produce the exact value of Depth!!
'it's just to get a number near the depth value for a default value
'for Lithology Preferences entry
'DO NOT USE THIS FUNCTION IN CALCULATION FOR ANY DATA

   Dim Depth As Double
   
   Depth = (((Y - sglOffsetY) / sglFactorY) \ sTwipsPerPixelY) * sTwipsPerPixelY
   
   getDepthFromY = Depth
   
End Function

'Private Function getYFromDepth(depth As Double) As Double
''SEE THE NOTE IN getDepthFromY function!
'Dim y As Double
'
'   y = (((depth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
'   getYFromDepth = y
'
'End Function

Private Sub invokeTestingMethod()
Dim sngX As Single
Dim sngY As Single
Dim sngDstX As Single
Dim sngDstY As Single

   'CalculateTopLeft
   sngX = sglOffsetX + (sglOffsetLithology - sglOffsetX) * sglFactorX
   sngY = sglOffsetY
   
   'CalculateBottomRight
   sngDstX = sglOffsetX + (sglOffsetLithology + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
   sngDstY = picSketch.ScaleHeight - sglMarginBottom
   
   'litho log
   ClearLogArea picSketch, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
   
   
   'CalculateTopLeft
    sngX = sglOffsetX + (sglOffsetDeviation - sglOffsetX) * sglFactorX
    sngY = sglOffsetY

    'CalculateBottomRight
    sngDstX = sglOffsetX + (sglOffsetDeviation + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
    sngDstY = picSketch.ScaleHeight - sglMarginBottom
    
    'deviation log
    ClearLogArea picSketch, sngX, sngY, sngDstX - sngX, sngDstY - sngY, vbWhite
End Sub

'ARS-20140514
Private Function getLithologyNameByCode(pCode As Integer) As String
   Dim strResult As String
   strResult = vbNullString
   
   If Not adrLU_Litho Is Nothing Then
      If adrLU_Litho.RecordCount > 0 Then
         adrLU_Litho.MoveFirst
         adrLU_Litho.Find "Code=" & pCode
         If Not adrLU_Litho.EOF Then
            strResult = adrLU_Litho("Description")
         End If
      End If
   End If
   
   getLithologyNameByCode = strResult
End Function

'ARS-20130611
Private Sub ClearLogArea(ByVal picWellGraphic As PictureBox, _
   ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single, _
   Optional ByVal fillColor As Long = vbWhite)


   Dim startX As Single
   Dim startY As Single
   Dim endX As Single
   Dim endY As Single
   
   startX = X + sTwipsPerPixelX
   startY = Y + sTwipsPerPixelY
   endX = X + Width - sTwipsPerPixelX
   endY = Y + Height - sTwipsPerPixelY
   
   'log area box
   picWellGraphic.Line (startX, startY)-(endX, endY), fillColor, BF
   
   
   
   startY = endY + (2 * sTwipsPerPixelY)
   endY = endY + sglMarginBottom
   
   'empty space below log
   '&HEBF5FE
   picWellGraphic.Line (X, startY)-(endX, endY), &HEBF5FE, BF
   
End Sub
