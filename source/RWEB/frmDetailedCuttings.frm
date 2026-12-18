VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{38911DA0-E448-11D0-84A3-00DD01104159}#1.1#0"; "comct332.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDetailedCuttings 
   Caption         =   "Detailed Cuttings Description"
   ClientHeight    =   8070
   ClientLeft      =   165
   ClientTop       =   375
   ClientWidth     =   11715
   Icon            =   "frmDetailedCuttings.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8070
   ScaleWidth      =   11715
   StartUpPosition =   1  'CenterOwner
   Begin ComCtl3.CoolBar cbarDetail 
      Align           =   1  'Align Top
      Height          =   450
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   794
      BandCount       =   1
      _CBWidth        =   11715
      _CBHeight       =   450
      _Version        =   "6.7.8988"
      Child1          =   "tbrDetail"
      MinHeight1      =   390
      Width1          =   3135
      NewRow1         =   0   'False
      Begin MSComctlLib.Toolbar tbrDetail 
         Height          =   390
         Left            =   30
         TabIndex        =   18
         Top             =   30
         Width           =   11595
         _ExtentX        =   20452
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   18
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnHard"
               Object.ToolTipText     =   "Hardness - Induration"
               Object.Tag             =   "Hard"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnBreak"
               Object.ToolTipText     =   "Break - Fabric"
               Object.Tag             =   "Break"
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnCarb"
               Object.ToolTipText     =   "Carbonate"
               Object.Tag             =   "Carb"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnSilicic"
               Object.ToolTipText     =   "Silicic"
               Object.Tag             =   "Silicic"
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnGrainSize"
               Object.ToolTipText     =   "Grain Size"
               Object.Tag             =   "Size"
            EndProperty
            BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnSort"
               Object.ToolTipText     =   "Sorting"
               Object.Tag             =   "Sort"
            EndProperty
            BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnRound"
               Object.ToolTipText     =   "Roundness"
               Object.Tag             =   "Round"
            EndProperty
            BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnSphericity"
               Object.ToolTipText     =   "Sphericity"
               Object.Tag             =   "Sphere"
            EndProperty
            BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnGrainSurf"
               Object.ToolTipText     =   "Grain Surface"
               Object.Tag             =   "Surf"
            EndProperty
            BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnCrystal"
               Object.ToolTipText     =   "Crystal Shape"
               Object.Tag             =   "Crystal"
            EndProperty
            BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnCement"
               Object.ToolTipText     =   "Cementation"
               Object.Tag             =   "Cement"
            EndProperty
            BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnPyrite"
               Object.ToolTipText     =   "Pyrite"
               Object.Tag             =   "Pyrite"
            EndProperty
            BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnGlauc"
               Object.ToolTipText     =   "Glauc"
               Object.Tag             =   "Glauc"
            EndProperty
            BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnMica"
               Object.ToolTipText     =   "Mica"
               Object.Tag             =   "Mica"
            EndProperty
            BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnCarb2"
               Object.ToolTipText     =   "Carbonaceous"
               Object.Tag             =   "Carb"
            EndProperty
            BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnLithic"
               Object.ToolTipText     =   "Lithics"
               Object.Tag             =   "Lithic"
            EndProperty
            BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnFossil"
               Object.ToolTipText     =   "Fossil"
               Object.Tag             =   "Fossil"
            EndProperty
            BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnPorosity"
               Object.ToolTipText     =   "Porosity"
               Object.Tag             =   "Porosity"
            EndProperty
         EndProperty
      End
   End
   Begin MSComctlLib.ImageList imgLithology 
      Left            =   330
      Top             =   5460
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483635
      ImageWidth      =   11
      ImageHeight     =   63
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   15
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":000C
            Key             =   "imgHard"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":0296
            Key             =   "imgBreak"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":0520
            Key             =   "imgCarb"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":07AA
            Key             =   "imgSilicic"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":0A34
            Key             =   "imgGrainSize"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":0CBE
            Key             =   "imgSort"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":0F48
            Key             =   "imgRound"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":11D2
            Key             =   "imgSphericity"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":145C
            Key             =   "imgGrainSurf"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":16E6
            Key             =   "imgCrystal"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":1970
            Key             =   "imgCement"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":1C0A
            Key             =   "imgPyrite"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":1E94
            Key             =   "imgGlauc"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":211E
            Key             =   "imgFossil"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDetailedCuttings.frx":23A8
            Key             =   "imgPorosity"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Enabled         =   0   'False
      Height          =   375
      Left            =   3000
      TabIndex        =   19
      Top             =   7650
      Visible         =   0   'False
      Width           =   915
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4575
      Left            =   120
      TabIndex        =   11
      Top             =   840
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8070
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Detailed Lithology Description"
      TabPicture(0)   =   "frmDetailedCuttings.frx":2632
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "picDetailCutting"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Hydrocarbon Shows Description"
      TabPicture(1)   =   "frmDetailedCuttings.frx":264E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).ControlCount=   0
      Begin VB.PictureBox picDetailCutting 
         Height          =   4185
         Left            =   120
         ScaleHeight     =   4125
         ScaleWidth      =   11235
         TabIndex        =   13
         Top             =   330
         Width           =   11295
         Begin TrueDBGrid80.TDBGrid TdbgDetailedCuttings 
            Height          =   3285
            Left            =   0
            OleObjectBlob   =   "frmDetailedCuttings.frx":266A
            TabIndex        =   14
            Top             =   810
            Width           =   11175
         End
         Begin TrueDBGrid80.TDBGrid grdHead 
            Height          =   705
            Left            =   0
            OleObjectBlob   =   "frmDetailedCuttings.frx":3015C
            TabIndex        =   15
            Top             =   150
            Width           =   11175
         End
         Begin TrueDBGrid80.TDBGrid grdHeadX 
            Height          =   705
            Left            =   0
            OleObjectBlob   =   "frmDetailedCuttings.frx":38975
            TabIndex        =   16
            Top             =   0
            Visible         =   0   'False
            Width           =   11175
         End
      End
   End
   Begin VB.CheckBox chkShortDesc 
      Caption         =   "Abbreviate"
      Height          =   375
      Left            =   180
      TabIndex        =   12
      Top             =   7590
      Width           =   1335
   End
   Begin VB.TextBox txtDescription 
      Height          =   1695
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   10
      Text            =   "frmDetailedCuttings.frx":3B077
      Top             =   5760
      Width           =   11535
   End
   Begin VB.CheckBox chkHardness 
      Caption         =   "Hardness"
      Height          =   375
      Left            =   960
      TabIndex        =   9
      Top             =   570
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CheckBox chkComposition 
      Caption         =   "Composition"
      Height          =   375
      Left            =   2400
      TabIndex        =   8
      Top             =   570
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CheckBox chkGrainsize 
      Caption         =   "Grain Size"
      Height          =   375
      Left            =   3960
      TabIndex        =   7
      Top             =   570
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CheckBox chkTexture 
      Caption         =   "Texture"
      Height          =   375
      Left            =   5280
      TabIndex        =   6
      Top             =   570
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox chkCementing 
      Caption         =   "Cementing"
      Height          =   375
      Left            =   6480
      TabIndex        =   5
      Top             =   570
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CheckBox chkAccessories 
      Caption         =   "Accessories"
      Height          =   375
      Left            =   7920
      TabIndex        =   4
      Top             =   570
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CheckBox chkFossils 
      Caption         =   "Fossils"
      Height          =   375
      Left            =   9360
      TabIndex        =   3
      Top             =   570
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox chkAll 
      Caption         =   "All"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   570
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "Close"
      Height          =   375
      Left            =   10560
      TabIndex        =   0
      Top             =   7680
      Width           =   1095
   End
   Begin VB.CheckBox chkPorosity 
      Caption         =   "Porosity"
      Height          =   375
      Left            =   10560
      TabIndex        =   2
      Top             =   570
      Visible         =   0   'False
      Width           =   1215
   End
End
Attribute VB_Name = "frmDetailedCuttings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'''Option Explicit
'''
''''Dim Det_Lith As XArrayDB
'''Private XDetCut As XArrayDB
'''
'''Dim rsDetCut As ADODB.Recordset
'''Dim rsLitho_Dictionary As ADODB.Recordset
'''
'''Private ThisModule As String
'''Private bFirstTime As Boolean       ' = not(any existing cuttings)
'''Private bDataChanged As Boolean
'''
'''Private bAbbreviate As Boolean
'''
'''Dim colIntervalTopDepth As Long 'xx FixUp
'''
'''Private Enum SplitHeaderColumn
'''    colHdrLithology = 0
'''    colHdrHard
'''    colHdrBreak
'''    colHdrCarb
'''    colHdrSilicic
'''    colHdrGrnSize
'''    colHdrSort
'''    colHdrRound
'''    colHdrSphere
'''    colHdrGrnSurf
'''    colHdrCrystal
'''    colHdrCement1
'''    colHdrCement2
'''    colHdrPyrite
'''    colHdrGlauc
'''    colHdrMica
'''    colHdrCarbonaceous
'''    colHdrLithic
'''    colHdrFossil1
'''    colHdrFossil2
'''    colHdrFossil3
'''    colHdrPorosity1
'''    colHdrPorosity2
'''End Enum
'''
'''
'''Private Enum DetailLithoColumn
'''
'''    colCDChanged = 0
'''    colCDAuto
'''    colHoleID
'''    colDate
'''    colInterval
'''    colIntTopDepth
'''    colIntBottomDepth
'''    colCalcimetryCa
'''    colCalcimetryMg
'''    colQFT
'''    colComments
'''    colSummary
'''
'''    colCLChanged
'''    colCLAuto
'''    colLithologyQualifier
'''    colLithology
'''    colLithologyPC
'''    'colFluroPC
'''
'''    colDCChanged
'''    colDCAuto
'''
'''    'Hardness
'''    colHardFrom '= 8
'''    colHardTo
'''    colBreakFrom
'''    colBreakTo
'''
'''    'Composition
'''    colCarbClayPC '= 12
'''    colCarbSiltPC
'''    colCarbSandPC
'''    colSilicicClayPC
'''    colSilicicSiltPC
'''    colSilicicSandPC
'''
'''    'GrainSize
'''    colGS_vf_PC '= 18
'''    colGS_f_PC
'''    colGS_m_PC
'''    colGS_c_PC
'''    colGS_vc_PC
'''    colGS_g_PC
'''    colGS_p_PC
'''    colSortingFrom
'''    colSortingTo
'''    colRoundnessFrom
'''    colRoundnessTo
'''    colSphericityFrom
'''    colSphericityTo
'''
'''    'Texture
'''    colGrainSurfaceFrom '= 31
'''    colGrainSurfaceTo
'''    colCrystalShapeFrom
'''    colCrystalShapeTo
'''
'''    'Cementing
'''    colCement1Type '= 35
'''    colCement1PC
'''    colCement1Strength
'''    colCement2Type
'''    colCement2PC
'''    colCement2Strength
'''
'''    'Accessories
'''    colPyritePC '= 41
'''    colPyriteOccurance
'''    colGlaucPC
'''    colGlaucOccurance
'''    colMicaPC
'''    colMicaOccurance
'''    colCarbonaceousPC
'''    colCarbonaceousOccurance
'''    colLithicsPC
'''    colLithicsOccurance
'''
'''    'Fossils
'''    colFossil1Type '= 51
'''    colFossil1PC
'''    colFossil2Type
'''    colFossil2PC
'''    colFossil3Type
'''    colFossil3PC
'''
'''    'Porosity
'''    colPorosity1Type '= 57
'''    colPorosity1PC
'''    colPorosity2Type
'''    colPorosity2PC
'''
'''    'colshows
'''    colRemarks
'''
'''End Enum
'''
'''
'''Private Enum DictionaryType
'''    dictRockModifier = 38
'''    dictRockQualifier = 39
'''    dictRockType = 40
'''    dictInduration = 26         'Hardness from/to
'''    dictFabric = 16             'Break from/to
'''    dictSorting = 45            'Sorting from/to
'''    dictRounding = 41           'Roundness from/to
'''    dictSphericity = 46         'Sphericity from/to
'''    dictGrainSurface = 50       'Grain Surfce from/to
'''    dictCrystalShape = 49       'Crystal Shape from/to
'''    dictCementationType = 7     'Cement Type 1&2
'''    dictCementationDegree = 6   'Cement Strength 1&2
'''    dictFossils = 20            'Fossil Type 1,2&3
'''    dictPorosityType = 37       'Porosity Type 1&2
'''End Enum
'''
'''
'''Private snWidthPC As Single
'''Private snWidthListLong As Single
'''Private snWidthListShort As Single
'''
'''
'''Private Sub cbarDetail_HeightChanged(ByVal NewHeight As Single)
'''    Call PositionControls
'''End Sub
'''
'''
'''Private Sub chkAccessories_Click()
'''    If chkAccessories.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colPyritePC
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        ' chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkAll_Click()
'''    If chkAll.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colHardFrom
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkCementing_Click()
'''    If chkCementing.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colCement1Type
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        ' chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkComposition_Click()
'''    If chkComposition.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colCarbClayPC
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        ' chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkFossils_Click()
'''    If chkFossils.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colFossil1Type
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        ' chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkGrainsize_Click()
'''    If chkGrainsize.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colGS_vf_PC
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        ' chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkHardness_Click()
'''    If chkHardness.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colHardFrom
'''        chkAll.Value = 0
'''        ' chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkPorosity_Click()
'''    If chkPorosity.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colPorosity1Type
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        ' chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Sub chkShortDesc_Click()
'''Static bInHere As Boolean
'''
'''    Me.MousePointer = vbHourglass
'''
'''    bAbbreviate = chkShortDesc.Value
'''    Call SetupCombos
'''    'TdbgDetailedCuttings.Splits(0).LeftCol = TdbgDetailedCuttings.Splits(0).LeftCol
'''    'TdbgDetailedCuttings.Splits(1).LeftCol = TdbgDetailedCuttings.Splits(1).LeftCol
'''    Call TdbgDetailedCuttings_LeftColChange(0)
'''    Call TdbgDetailedCuttings_LeftColChange(1)
'''
'''    Me.MousePointer = vbDefault
'''
'''End Sub
'''
'''
'''Private Sub chkTexture_Click()
'''    If chkTexture.Value = 1 Then
'''        TdbgDetailedCuttings.Splits(1).LeftCol = colGrainSurfaceFrom
'''        chkAll.Value = 0
'''        chkHardness.Value = 0
'''        chkComposition.Value = 0
'''        chkGrainsize.Value = 0
'''        ' chkTexture.Value = 0
'''        chkCementing.Value = 0
'''        chkAccessories.Value = 0
'''        chkFossils.Value = 0
'''        chkPorosity.Value = 0
'''    End If
'''End Sub
'''
'''
'''Private Function IsNullEmpty(ByVal vVar) As Boolean
'''    IsNullEmpty = (IsNull(vVar) Or IsEmpty(vVar))
'''End Function
'''
'''
'''Private Sub cmdOK_Click()
'''Dim lRow As Long
'''Dim vVar As Variant
'''Dim sSQL As String
'''Dim bInsDetail As Boolean
'''
'''Dim bInsLithology As Boolean
'''Dim vCLChanged
'''Dim CLAuto As String
'''Dim vLithology, vLithPC, vLithQual
'''
'''Dim DCAuto As String
'''Dim vHardFrom, vHardTo, vBreakFrom, vBreakTo
'''Dim vCarbClayPC, vCarbSiltPC, vCarbSandPC, vSilicicClayPC, vSilicicSiltPC, vSilicicSandPC
'''Dim vGS_vf_PC, vGS_f_PC, vGS_m_PC, vGS_c_PC, vGS_vc_PC, vGS_g_PC, vGS_p_PC
'''Dim vSortFrom, vSortTo, vRoundFrom, vRoundTo, vSphereFrom, vSphereTo
'''Dim vGrainFrom, vGrainTo, vCrystalFrom, vCrystalTo
'''Dim vCement1Type, vCement1PC, vCement1Strength, vCement2Type, vCement2PC, vCement2Strength
'''Dim vPyritePC, vPyriteOccur, vGlaucPC, vGlaucOccur, vMicaPC, vMicaOccur
'''Dim vCarbonPC, vCarbonOccur, vLithicsPC, vLithicsOccur
'''Dim vFossil1Type, vFossil1PC, vFossil2Type, vFossil2PC, vFossil3Type, vFossil3PC
'''Dim vPorosity1Type, vPorosity1PC, vPorosity2Type, vPorosity2PC
'''Dim vDCChanged
''''
''''
'''Dim bInsCutting As Boolean
'''Dim vCDChanged
'''Dim CDAuto As String
'''Dim vHoleID, vDate, vInterval, vIntTop, vIntBot, vCalcCa, vCalcMg, vQFT, vComments, vSummary
'''
'''
'''    'Open database connection
'''    RWEB_Open
'''
'''    For lRow = 1 To XDetCut.UpperBound(1)
'''
'''        vCDChanged = XDetCut(lRow, colCDChanged)
'''        vCDChanged = IIf(IsNullEmpty(vCDChanged), "0", vCDChanged)
'''
'''        vVar = XDetCut(lRow, colCDAuto)
'''        If vVar = "" Or IsNullEmpty(vVar) Then
'''            bInsCutting = True
'''            CDAuto = CreateGUID
'''            vCDChanged = 1
'''        Else
'''            bInsCutting = False
'''            CDAuto = vVar
'''        End If
'''
'''        If vCDChanged <> 0 Then     'Cuttings Description
'''
'''            vHoleID = XDetCut(lRow, colHoleID)
'''            If vHoleID = "" Or IsNullEmpty(vHoleID) Then
'''                vHoleID = HoleId    'Use current Hole ID
'''            End If
'''
'''            vDate = XDetCut(lRow, colDate)
'''            vInterval = XDetCut(lRow, colInterval)
'''            vIntTop = XDetCut(lRow, colIntTopDepth)
'''            vIntBot = XDetCut(lRow, colIntBottomDepth)
'''            vCalcCa = XDetCut(lRow, colCalcimetryCa)
'''            vCalcMg = XDetCut(lRow, colCalcimetryMg)
'''            vQFT = XDetCut(lRow, colQFT)
'''            vComments = XDetCut(lRow, colComments)
'''            vSummary = XDetCut(lRow, colSummary)
'''
'''            If bInsCutting = True Then
'''                sSQL = "INSERT INTO Cuttings_Description_Header_Table " _
'''                    & "   (CDAuto,HoleID,Int_Date,Sample_Interval,Interval_Top_Depth,Interval_Bottom_Depth," _
'''                    & "    Calcimetry_Ca,Calcimetry_mg,QFT,Comments,Summary) " _
'''                    & " VALUES ( "
'''                sSQL = sSQL & " " & SqlGUID(CDAuto)
'''                sSQL = sSQL & "," & SqlChar(vHoleID)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vDate), Date, vDate)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vInterval), "NULL", vInterval)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vIntTop), "NULL", vIntTop)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vIntBot), "NULL", vIntBot)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCalcCa), "NULL", vCalcCa)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCalcMg), "NULL", vCalcMg)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vQFT), "NULL", vQFT)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vComments), "NULL", vComments)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vSummary), "NULL", vSummary)
'''                sSQL = sSQL & ")"
'''            Else
'''                sSQL = "UPDATE Cuttings_Description_Header_Table SET " _
'''                'sSQL = sSQL & ",HoleID=" & SqlChar(vHoleID)
'''                sSQL = sSQL & " Date=" & IIf(IsNullEmpty(vDate), Date, vDate)
'''                sSQL = sSQL & ",Interval=" & IIf(IsNullEmpty(vInterval), "NULL", vInterval)
'''                sSQL = sSQL & ",Interval_Top_Depth" & IIf(IsNullEmpty(vIntTop), "NULL", vIntTop)
'''                sSQL = sSQL & ",Interval_Bottom_Depth=" & IIf(IsNullEmpty(vIntBot), "NULL", vIntBot)
'''                sSQL = sSQL & ",Calcimetry_Ca=" & IIf(IsNullEmpty(vCalcCa), "NULL", vCalcCa)
'''                sSQL = sSQL & ",Calcimetry_mg=" & IIf(IsNullEmpty(vCalcMg), "NULL", vCalcMg)
'''                sSQL = sSQL & ",QFT=" & IIf(IsNullEmpty(vQFT), "NULL", vQFT)
'''                sSQL = sSQL & ",Comments=" & IIf(IsNullEmpty(vComments), "NULL", vComments)
'''                sSQL = sSQL & ",Summary=" & IIf(IsNullEmpty(vSummary), "NULL", vSummary)
'''                sSQL = sSQL & " WHERE CDAuto = " & SqlChar(CDAuto)
'''            End If
'''
'''            cnRweb.Execute sSQL
'''        End If
'''
'''
'''        'CLAuto = XDetCut(lRow, colCLAuto)
'''        vCLChanged = XDetCut(lRow, colCLChanged)
'''        vCLChanged = IIf(IsNullEmpty(vCLChanged), "0", vCLChanged)
'''
'''        vVar = XDetCut(lRow, colCLAuto)
'''        If vVar = "" Or IsNullEmpty(vVar) Then
'''            bInsLithology = True
'''            CLAuto = CreateGUID
'''            'vCLChanged = 1
'''        Else
'''            bInsLithology = False
'''            CLAuto = vVar
'''        End If
'''
'''        If vCLChanged <> 0 Then     'Cuttings Lithology
'''
'''            vLithology = XDetCut(lRow, colLithology)
'''            vLithPC = XDetCut(lRow, colLithologyPC)
'''            vLithQual = XDetCut(lRow, colLithologyQualifier)
'''
'''            If bInsLithology = True Then
'''                sSQL = "INSERT INTO Cuttings_Lithology_Table " _
'''                    & "   (CLAuto,CDAuto,Lithology,Lithology_PC,Lithology_Qualifier,Fluorescence_PC,Use_For_Report) " _
'''                    & " VALUES ( "
'''                sSQL = sSQL & " " & SqlGUID(CLAuto)
'''                sSQL = sSQL & "," & SqlGUID(CDAuto)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vLithology), "NULL", vLithology)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vLithPC), "0", vLithPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vLithQual), "NULL", vLithQual)
'''                sSQL = sSQL & ",0"  'Fluorescence_PC
'''                sSQL = sSQL & ",0"  'UseForReport
'''                sSQL = sSQL & ")"
'''            Else
'''                sSQL = "UPDATE Cuttings_Lithology_Table SET "
'''                sSQL = sSQL & "Lithology = " & IIf(IsNullEmpty(vLithology), "NULL", vLithology)
'''                sSQL = sSQL & ",Lithology_PC = " & IIf(IsNullEmpty(vLithPC), "0", vLithPC)
'''                sSQL = sSQL & ",Lithology_Qualifier = " & IIf(IsNullEmpty(vLithQual), "NULL", vLithQual)
'''                sSQL = sSQL & ",Fluorescence_PC=0"
'''                sSQL = sSQL & ",Use_For_Report=0"
'''                sSQL = sSQL & " WHERE CLAuto = " & SqlChar(CLAuto)
'''            End If
'''
'''            cnRweb.Execute sSQL
'''        End If  'If vCLChanged <> 0 Then
'''
'''        vDCChanged = XDetCut(lRow, colDCChanged)
'''        vDCChanged = IIf(IsNullEmpty(vDCChanged), "0", vDCChanged)
'''
'''
'''        If vDCChanged <> 0 Then     'Detailed Lithology
'''
'''            'DCAuto = XDetCut(lRow, colDCAuto)
'''            vVar = XDetCut(lRow, colDCAuto)
'''            If vVar = "" Or IsNullEmpty(vVar) Then
'''                bInsDetail = True
'''                DCAuto = CreateGUID
'''            Else
'''                bInsDetail = False
'''                DCAuto = vVar
'''            End If
'''            vHardFrom = XDetCut(lRow, colHardFrom)
'''            vHardTo = XDetCut(lRow, colHardTo)
'''            vBreakFrom = XDetCut(lRow, colBreakFrom)
'''            vBreakTo = XDetCut(lRow, colBreakTo)
'''            vCarbClayPC = XDetCut(lRow, colCarbClayPC)
'''            vCarbSiltPC = XDetCut(lRow, colCarbSiltPC)
'''            vCarbSandPC = XDetCut(lRow, colCarbSandPC)
'''            vSilicicClayPC = XDetCut(lRow, colSilicicClayPC)
'''            vSilicicSiltPC = XDetCut(lRow, colSilicicSiltPC)
'''            vSilicicSandPC = XDetCut(lRow, colSilicicSandPC)
'''
'''            vGS_vf_PC = XDetCut(lRow, colGS_vf_PC)
'''            vGS_f_PC = XDetCut(lRow, colGS_f_PC)
'''            vGS_m_PC = XDetCut(lRow, colGS_m_PC)
'''            vGS_c_PC = XDetCut(lRow, colGS_c_PC)
'''            vGS_vc_PC = XDetCut(lRow, colGS_vc_PC)
'''            vGS_g_PC = XDetCut(lRow, colGS_g_PC)
'''            vGS_p_PC = XDetCut(lRow, colGS_p_PC)
'''
'''            vSortFrom = XDetCut(lRow, colSortingFrom)
'''            vSortTo = XDetCut(lRow, colSortingTo)
'''            vRoundFrom = XDetCut(lRow, colRoundnessFrom)
'''            vRoundTo = XDetCut(lRow, colRoundnessTo)
'''            vSphereFrom = XDetCut(lRow, colSphericityFrom)
'''            vSphereTo = XDetCut(lRow, colSphericityTo)
'''            vGrainFrom = XDetCut(lRow, colGrainSurfaceFrom)
'''            vGrainTo = XDetCut(lRow, colGrainSurfaceTo)
'''            vCrystalFrom = XDetCut(lRow, colCrystalShapeFrom)
'''            vCrystalTo = XDetCut(lRow, colCrystalShapeTo)
'''
'''            vCement1Type = XDetCut(lRow, colCement1Type)
'''            vCement1PC = XDetCut(lRow, colCement1PC)
'''            vCement1Strength = XDetCut(lRow, colCement1Strength)
'''            vCement2Type = XDetCut(lRow, colCement2Type)
'''            vCement2PC = XDetCut(lRow, colCement2PC)
'''            vCement2Strength = XDetCut(lRow, colCement2Strength)
'''
'''            vPyritePC = XDetCut(lRow, colPyritePC)
'''            vPyriteOccur = XDetCut(lRow, colPyriteOccurance)
'''            vGlaucPC = XDetCut(lRow, colGlaucPC)
'''            vGlaucOccur = XDetCut(lRow, colGlaucOccurance)
'''            vMicaPC = XDetCut(lRow, colMicaPC)
'''            vMicaOccur = XDetCut(lRow, colMicaOccurance)
'''            vCarbonPC = XDetCut(lRow, colCarbonaceousPC)
'''            vCarbonOccur = XDetCut(lRow, colCarbonaceousOccurance)
'''            vLithicsPC = XDetCut(lRow, colLithicsPC)
'''            vLithicsOccur = XDetCut(lRow, colLithicsOccurance)
'''
'''            vFossil1Type = XDetCut(lRow, colFossil1Type)
'''            vFossil1PC = XDetCut(lRow, colFossil1PC)
'''            vFossil2Type = XDetCut(lRow, colFossil2Type)
'''            vFossil2PC = XDetCut(lRow, colFossil2PC)
'''            vFossil3Type = XDetCut(lRow, colFossil3Type)
'''            vFossil3PC = XDetCut(lRow, colFossil3PC)
'''
'''            vPorosity1Type = XDetCut(lRow, colPorosity1Type)
'''            vPorosity1PC = XDetCut(lRow, colPorosity1PC)
'''            vPorosity2Type = XDetCut(lRow, colPorosity2Type)
'''            vPorosity2PC = XDetCut(lRow, colPorosity2PC)
'''
'''            'DCAuto = Mid(DCAuto, 2)
'''            'CLAuto = Mid(CLAuto, 2)
'''            'DCAuto = Left(DCAuto, Len(DCAuto) - 1)
'''            'CLAuto = Left(CLAuto, Len(CLAuto) - 1)
'''
'''            If bInsDetail Then
'''                sSQL = "INSERT INTO tblDetailed_lithology (DCAuto,GenericID,hardness_from,hardness_to,break_from,break_to, " _
'''                    & "  carb_clay_pc,carb_silt_pc,carb_sand_pc,silicic_clay_pc,silicic_silt_pc,silicic_sand_pc, " _
'''                    & "  gs_vf_pc,gs_f_pc,gs_m_pc,gs_c_pc,gs_vc_pc,gs_g_pc,gs_p_pc,sorting_from,sorting_to, " _
'''                    & "  roundness_from,roundness_to,sphericity_from,sphericity_to, " _
'''                    & "  grain_surface_from,grain_surface_to,crystal_shape_from,crystal_shape_to, " _
'''                    & "  cement_1_type,cement_1_pc,cement_1_strength,cement_2_type,cement_2_pc,cement_2_strength, " _
'''                    & "  pyrite_pc,pyrite_occurance,glauc_pc,glauc_occurance,mica_pc,mica_occurance, " _
'''                    & "  carbonaceous_pc,carbonaceous_occurance,lithics_pc,lithics_occurance, " _
'''                    & "  fossil_1_type,fossil_1_pc,fossil_2_type,fossil_2_pc,fossil_3_type,fossil_3_pc, " _
'''                    & "  porosity_1_type,porosity_1_pc,porosity_2_type,porosity_2_pc " _
'''                    & ") VALUES ("
'''                sSQL = sSQL & SqlGUID(DCAuto) _
'''                    & "," & SqlGUID(CLAuto)          'DCAuto & GenericID
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vHardFrom), "NULL", vHardFrom)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vHardTo), "NULL", vHardTo)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vBreakFrom), "NULL", vBreakFrom)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vBreakTo), "NULL", vBreakTo)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCarbClayPC), "NULL", vCarbClayPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCarbSiltPC), "NULL", vCarbSiltPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCarbSandPC), "NULL", vCarbSandPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vSilicicClayPC), "NULL", vSilicicClayPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vSilicicSiltPC), "NULL", vSilicicSiltPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vSilicicSandPC), "NULL", vSilicicSandPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_vf_PC), "NULL", vGS_vf_PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_f_PC), "NULL", vGS_f_PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_m_PC), "NULL", vGS_m_PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_c_PC), "NULL", vGS_c_PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_vc_PC), "NULL", vGS_vc_PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_g_PC), "NULL", vGS_g_PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGS_p_PC), "NULL", vGS_p_PC)
'''
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vSortFrom), "NULL", vSortFrom)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vSortTo), "NULL", vSortTo)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vRoundFrom), "NULL", vRoundFrom)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vRoundTo), "NULL", vRoundTo)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGrainFrom), "NULL", vGrainFrom)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGrainTo), "NULL", vGrainTo)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCrystalFrom), "NULL", vCrystalFrom)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCrystalTo), "NULL", vCrystalTo)
'''
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCement1Type), "NULL", vCement1Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCement1PC), "NULL", vCement1PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCement1Strength), "NULL", vCement1Strength)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCement2Type), "NULL", vCement2Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCement2PC), "NULL", vCement2PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCement2Strength), "NULL", vCement2Strength)
'''
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vPyritePC), "NULL", vPyritePC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vPyriteOccur), "NULL", vPyriteOccur)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGlaucPC), "NULL", vCement1Strength)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vGlaucOccur), "NULL", vGlaucOccur)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vMicaPC), "NULL", vMicaPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vMicaOccur), "NULL", vMicaOccur)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCarbonPC), "NULL", vCarbonPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vCarbonOccur), "NULL", vCarbonOccur)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vLithicsPC), "NULL", vLithicsPC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vLithicsOccur), "NULL", vLithicsOccur)
'''
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vFossil1Type), "NULL", vFossil1Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vFossil1PC), "NULL", vFossil1PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vFossil2Type), "NULL", vFossil2Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vFossil2PC), "NULL", vFossil2PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vFossil3Type), "NULL", vFossil3Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vFossil3PC), "NULL", vFossil3PC)
'''
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vPorosity1Type), "NULL", vPorosity1Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vPorosity1PC), "NULL", vPorosity1PC)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vPorosity2Type), "NULL", vPorosity2Type)
'''                sSQL = sSQL & "," & IIf(IsNullEmpty(vPorosity2PC), "NULL", vPorosity2PC)
'''
'''                sSQL = sSQL & ")"
'''            Else
'''                sSQL = "UPDATE tblDetailed_lithology SET "
'''                'sSQL = sSQL & " DCAuto = " & SqlChar(DCAuto)
'''                sSQL = sSQL & " hardness_from = " & IIf(IsNullEmpty(vHardFrom), "NULL", vHardFrom)
'''                sSQL = sSQL & ",hardness_to = " & IIf(IsNullEmpty(vHardTo), "NULL", vHardTo)
'''                sSQL = sSQL & ",break_from = " & IIf(IsNullEmpty(vBreakFrom), "NULL", vBreakFrom)
'''                sSQL = sSQL & ",break_to = " & IIf(IsNullEmpty(vBreakTo), "NULL", vBreakTo)
'''                sSQL = sSQL & ",carb_clay_pc = " & IIf(IsNullEmpty(vCarbClayPC), "NULL", vCarbClayPC)
'''                sSQL = sSQL & ",carb_silt_pc = " & IIf(IsNullEmpty(vCarbSiltPC), "NULL", vCarbSiltPC)
'''                sSQL = sSQL & ",carb_sand_pc = " & IIf(IsNullEmpty(vCarbSandPC), "NULL", vCarbSandPC)
'''                sSQL = sSQL & ",silicic_clay_pc = " & IIf(IsNullEmpty(vSilicicClayPC), "NULL", vSilicicClayPC)
'''                sSQL = sSQL & ",silicic_silt_pc = " & IIf(IsNullEmpty(vSilicicSiltPC), "NULL", vSilicicSiltPC)
'''                sSQL = sSQL & ",silicic_sand_pc = " & IIf(IsNullEmpty(vSilicicSandPC), "NULL", vSilicicSandPC)
'''                sSQL = sSQL & ",gs_vf_pc = " & IIf(IsNullEmpty(vGS_vf_PC), "NULL", vGS_vf_PC)
'''                sSQL = sSQL & ",gs_f_pc = " & IIf(IsNullEmpty(vGS_f_PC), "NULL", vGS_f_PC)
'''                sSQL = sSQL & ",gs_m_pc = " & IIf(IsNullEmpty(vGS_m_PC), "NULL", vGS_m_PC)
'''                sSQL = sSQL & ",gs_c_pc = " & IIf(IsNullEmpty(vGS_c_PC), "NULL", vGS_c_PC)
'''                sSQL = sSQL & ",gs_vc_pc = " & IIf(IsNullEmpty(vGS_vc_PC), "NULL", vGS_vc_PC)
'''                sSQL = sSQL & ",gs_g_pc = " & IIf(IsNullEmpty(vGS_g_PC), "NULL", vGS_g_PC)
'''                sSQL = sSQL & ",gs_p_pc = " & IIf(IsNullEmpty(vGS_p_PC), "NULL", vGS_p_PC)
'''
'''                sSQL = sSQL & ",sorting_from = " & IIf(IsNullEmpty(vSortFrom), "NULL", vSortFrom)
'''                sSQL = sSQL & ",sorting_to = " & IIf(IsNullEmpty(vSortTo), "NULL", vSortTo)
'''                sSQL = sSQL & ",roundness_from = " & IIf(IsNullEmpty(vRoundFrom), "NULL", vRoundFrom)
'''                sSQL = sSQL & ",roundness_to = " & IIf(IsNullEmpty(vRoundTo), "NULL", vRoundTo)
'''                sSQL = sSQL & ",sphericity_from = " & IIf(IsNullEmpty(vGrainFrom), "NULL", vSphereFrom)
'''                sSQL = sSQL & ",sphericity_to = " & IIf(IsNullEmpty(vGrainTo), "NULL", vSphereTo)
'''                sSQL = sSQL & ",grain_surface_from = " & IIf(IsNullEmpty(vCrystalFrom), "NULL", vGrainFrom)
'''                sSQL = sSQL & ",grain_surface_to = " & IIf(IsNullEmpty(vCrystalTo), "NULL", vGrainTo)
'''                sSQL = sSQL & ",crystal_shape_from = " & IIf(IsNullEmpty(vCrystalFrom), "NULL", vCrystalFrom)
'''                sSQL = sSQL & ",crystal_shape_to = " & IIf(IsNullEmpty(vCrystalTo), "NULL", vCrystalTo)
'''
'''                sSQL = sSQL & ",cement_1_type = " & IIf(IsNullEmpty(vCement1Type), "NULL", vCement1Type)
'''                sSQL = sSQL & ",cement_1_pc = " & IIf(IsNullEmpty(vCement1PC), "NULL", vCement1PC)
'''                sSQL = sSQL & ",cement_1_strength = " & IIf(IsNullEmpty(vCement1Strength), "NULL", vCement1Strength)
'''                sSQL = sSQL & ",cement_2_type = " & IIf(IsNullEmpty(vCement2Type), "NULL", vCement2Type)
'''                sSQL = sSQL & ",cement_2_pc = " & IIf(IsNullEmpty(vCement2PC), "NULL", vCement2PC)
'''                sSQL = sSQL & ",cement_2_strength = " & IIf(IsNullEmpty(vCement2Strength), "NULL", vCement2Strength)
'''
'''                sSQL = sSQL & ",pyrite_pc = " & IIf(IsNullEmpty(vPyritePC), "NULL", vPyritePC)
'''                sSQL = sSQL & ",pyrite_occurance = " & IIf(IsNullEmpty(vPyriteOccur), "NULL", vPyriteOccur)
'''                sSQL = sSQL & ",glauc_pc = " & IIf(IsNullEmpty(vGlaucPC), "NULL", vCement1Strength)
'''                sSQL = sSQL & ",glauc_occurance = " & IIf(IsNullEmpty(vGlaucOccur), "NULL", vGlaucOccur)
'''                sSQL = sSQL & ",mica_pc = " & IIf(IsNullEmpty(vMicaPC), "NULL", vMicaPC)
'''                sSQL = sSQL & ",mica_occurance = " & IIf(IsNullEmpty(vMicaOccur), "NULL", vMicaOccur)
'''                sSQL = sSQL & ",carbonaceous_pc = " & IIf(IsNullEmpty(vCarbonPC), "NULL", vCarbonPC)
'''                sSQL = sSQL & ",carbonaceous_occurance = " & IIf(IsNullEmpty(vCarbonOccur), "NULL", vCarbonOccur)
'''                sSQL = sSQL & ",lithics_pc = " & IIf(IsNullEmpty(vLithicsPC), "NULL", vLithicsPC)
'''                sSQL = sSQL & ",lithics_occurance = " & IIf(IsNullEmpty(vLithicsOccur), "NULL", vLithicsOccur)
'''
'''                sSQL = sSQL & ",fossil_1_type = " & IIf(IsNullEmpty(vFossil1Type), "NULL", vFossil1Type)
'''                sSQL = sSQL & ",fossil_1_pc = " & IIf(IsNullEmpty(vFossil1PC), "NULL", vFossil1PC)
'''                sSQL = sSQL & ",fossil_2_type = " & IIf(IsNullEmpty(vFossil2Type), "NULL", vFossil2Type)
'''                sSQL = sSQL & ",fossil_2_pc = " & IIf(IsNullEmpty(vFossil2PC), "NULL", vFossil2PC)
'''                sSQL = sSQL & ",fossil_3_type = " & IIf(IsNullEmpty(vFossil3Type), "NULL", vFossil3Type)
'''                sSQL = sSQL & ",fossil_3_pc = " & IIf(IsNullEmpty(vFossil3PC), "NULL", vFossil3PC)
'''
'''                sSQL = sSQL & ",porosity_1_type = " & IIf(IsNullEmpty(vPorosity1Type), "NULL", vPorosity1Type)
'''                sSQL = sSQL & ",porosity_1_pc = " & IIf(IsNullEmpty(vPorosity1PC), "NULL", vPorosity1PC)
'''                sSQL = sSQL & ",porosity_2_type = " & IIf(IsNullEmpty(vPorosity2Type), "NULL", vPorosity2Type)
'''                sSQL = sSQL & ",porosity_2_pc = " & IIf(IsNullEmpty(vPorosity2PC), "NULL", vPorosity2PC)
'''
'''                sSQL = sSQL & " WHERE DCAuto = " & SqlChar(DCAuto) _
'''                    & " AND GenericID = " & SqlChar(CLAuto)
'''            End If
'''            'Debug.Print sSQL
'''            cnRweb.Execute sSQL
'''
'''        End If  'If vDCChanged <> 0 Then
'''    Next lRow
'''
''''    sBM = dbgAbbreviations.Bookmark
''''    frmAbbrAE.Show vbModal
''''
''''    If frmAbbrAE.RetVal = OK Then
'''    ' The return values have been validated, update the database
'''    ' sSQL = "Update ShortCut_Table Set " _
'''    '    & "[Shortcut] = " & sqlchar(frmAbbrAE.sShortcut) & ", " _
'''    '    & "[Expansion] = " & sqlchar(frmAbbrAE.sExpansion) & " " _
'''    '    & "Where [ID] = " & dbgAbbreviations.Columns(0)
'''    '
'''    ' Set db = OpenDatabase(sDBAutoText)
'''    ' DBEngine.BeginTrans
'''    ' db.Execute sSQL, dbFailOnError
'''    ' DBEngine.CommitTrans
'''    ' db.Close
'''    ' Set db = Nothing
'''
''''      frmCurLitho.rsFound.MoveFirst
''''      frmCurLitho.rsFound.Find "[ID] = " & dbgAbbreviations.Columns(0)
''''      If Not frmCurLitho.rsFound.EOF Then
''''        frmCurLitho.rsFound![Shortcut] = frmAbbrAE.sShortcut
''''        frmCurLitho.rsFound![Expansion] = frmAbbrAE.sExpansion
''''        frmCurLitho.rsFound.Update
''''      End If
''''
''''      Initialise
''''      dbgAbbreviations.Bookmark = sBM
'''
''''
''''
'''
'''    'Do the updates
'''    Set rsDetCut.ActiveConnection = cnRweb
'''    rsDetCut.UpdateBatch
'''
'''
'''exit_sub:
'''    'Close down
'''    If Not (rsDetCut Is Nothing) Then
'''        Set rsDetCut.ActiveConnection = Nothing
'''
'''        If rsDetCut.State <> adStateClosed Then
'''            rsDetCut.Close
'''        End If
'''
'''        Set rsDetCut = Nothing
'''    End If
'''
'''   RWEB_Close
'''
'''    Unload Me
'''    Exit Sub
'''
'''err_handler:
'''    LogError Err.Number, Err.Description, Me.Name & ".cmdOK_Click"
'''    Resume exit_sub
'''
'''End Sub
'''
'''
'''Private Sub InitialiseSplits()
'''Dim i As Integer
'''Dim j As Integer
'''Dim ASplit As TrueDBGrid80.Split
'''Dim aDividerStyle As TrueDBGrid80.DividerStyleConstants
'''
'''    aDividerStyle = dbgBlackLine 'dbgNoDividers 'dbgUseForeColor
'''    'Set S = TdbgDetailedCuttings.Splits.Add(0) ' Create a split with index 0
'''
'''    'Set ASplit = TdbgDetailedCuttings.Splits(0)
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .ScrollBars = dbgAutomatic
'''        .Caption = "Lithology"
'''        '.ScrollBars = dbgNone
'''        .SizeMode = dbgNumberOfColumns
'''        .DividerStyle = aDividerStyle
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''        .ScrollGroup = 1
'''    End With
'''    'TdbgDetailedCuttings.Splits(1).Caption = "Hardness"
'''    'TdbgDetailedCuttings.Splits(1).DividerStyle = dbgNoDividers
'''
'''    'TdbgDetailedCuttings.Splits.Remove 1
'''    'TdbgDetailedCuttings.Splits(2).VScrollWidth
'''
'''    'Hardness - 1
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Hardness"
'''        .LeftCol = colHardFrom
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''
'''    TdbgDetailedCuttings.Columns(colHardFrom).Caption = "From"  'Hardness From
'''    TdbgDetailedCuttings.Columns(colHardTo).Caption = "To"      'Hardness To
'''
'''    'Break - 2
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Break"
'''        .LeftCol = colBreakFrom
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''    TdbgDetailedCuttings.Columns(colBreakFrom).Caption = "From"   'Break From
'''    TdbgDetailedCuttings.Columns(colBreakTo).Caption = "To"       'Break To
'''
'''    'Carbonate - 3
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Carbonate"
'''        .LeftCol = colCarbClayPC
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''    TdbgDetailedCuttings.Columns(colCarbClayPC).Caption = "Clay %"   'Carbonate Clay %
'''    TdbgDetailedCuttings.Columns(colCarbSiltPC).Caption = "Silt %"    'Carbonate Silt %
'''    TdbgDetailedCuttings.Columns(colCarbSandPC).Caption = "Sand %"     'Carbonate Sand %
'''
'''    'Silicic - 4
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Silicic"
'''        .LeftCol = colSilicicClayPC
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''    TdbgDetailedCuttings.Columns(colSilicicClayPC).Caption = "Clay %"    'Silicic Clay %
'''    TdbgDetailedCuttings.Columns(colSilicicSiltPC).Caption = "Silt %"    'Silicic Silt %
'''    TdbgDetailedCuttings.Columns(colSilicicSandPC).Caption = "Sand %"     'Silicic Sand %
'''
'''    'Grain Size - 5
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Grain Size"
'''        .LeftCol = colGS_vf_PC
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''    TdbgDetailedCuttings.Columns(colGS_vf_PC).Caption = "V. Fine %"     'Very Fine %
'''    TdbgDetailedCuttings.Columns(colGS_f_PC).Caption = "Fine %"         'Fine %
'''    TdbgDetailedCuttings.Columns(colGS_m_PC).Caption = "Medium %"       'Medium %
'''    TdbgDetailedCuttings.Columns(colGS_c_PC).Caption = "Coarse %"       'Coarse %
'''    TdbgDetailedCuttings.Columns(colGS_vc_PC).Caption = "V. Coarse %"   'Very Coarse %
'''    TdbgDetailedCuttings.Columns(colGS_g_PC).Caption = "Granules %"     'Granules %
'''    TdbgDetailedCuttings.Columns(colGS_p_PC).Caption = "Pebbles %"      'Pebbles %
'''
'''    'Sorting - 6
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Sorting"
'''        .LeftCol = colSortingFrom
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
''''    TdbgDetailedCuttings.Columns(colSortingFrom).Caption = "From"      'Sorting From
''''    TdbgDetailedCuttings.Columns(colSortingTo).Caption = "To"          'Sorting To
'''
'''    'Roundness - 7
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        .Caption = "Roundness"
'''        .LeftCol = colRoundnessFrom
'''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        '.ScrollBars = dbgNone
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
'''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
''''    TdbgDetailedCuttings.Columns(colSortingFrom).Caption = "From"      'Roundness From
''''    TdbgDetailedCuttings.Columns(colSortingTo).Caption = "To"          'Roundness To
'''
'''
'''    For i = 0 To TdbgDetailedCuttings.Columns.Count - 2
'''        TdbgDetailedCuttings.Columns(i).HeadAlignment = dbgCenter
'''        For j = 0 To TdbgDetailedCuttings.Splits.Count
'''            Select Case j
'''            'If i <= 5 Then
'''            '    If i <> 0 Then
'''            '        TdbgDetailedCuttings.Splits(0).Columns(i).Visible = True
'''            '    Else
'''            '        TdbgDetailedCuttings.Splits(0).Columns(i).Visible = False
'''            '    End If
'''            '    TdbgDetailedCuttings.Splits(1).Columns(i).Visible = False
'''            'Else
'''            '    TdbgDetailedCuttings.Splits(0).Columns(i).Visible = False
'''            '    TdbgDetailedCuttings.Splits(1).Columns(i).Visible = True
'''            'End If
'''                Case 0: 'Hardness
'''                    If i < colIntervalTopDepth Or i > colLithologyPC Or i = colCLAuto Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                    End If
'''
'''                Case 1: 'Hardness
'''                    If i < colHardFrom Or i > colHardTo Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''                Case 2: 'Break
'''                    If i < colBreakFrom Or i > colBreakTo Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''                Case 3: 'Carbonate
'''                    If i < colCarbClayPC Or i > colCarbSandPC Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''                Case 4: 'Silicic
'''                    If i < colSilicicClayPC Or i > colSilicicSandPC Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''                Case 5: 'Grain Size
'''                    If i < colGS_vf_PC Or i > colGS_p_PC Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''                Case 6: 'Sorting
'''                    If i < colSortingFrom Or i > colSortingTo Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''                Case 7: 'Roundness
'''                    If i < colRoundnessFrom Or i > colRoundnessTo Then
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = False
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).AllowSizing = False
'''                    Else
'''                        TdbgDetailedCuttings.Splits(j).Columns(i).Visible = True
'''                        'TdbgDetailedCuttings.Splits(j).Columns(i).AutoSize
'''                    End If
'''            End Select
'''        Next j
'''    Next
'''
'''    TdbgDetailedCuttings.Splits(1).RecordSelectors = False
'''End Sub
'''
'''
'''Private Sub InitialiseSplits2()
'''Dim i As Integer
'''Dim j As Integer
'''Dim ASplit As TrueDBGrid80.Split
'''Dim aDividerStyle As TrueDBGrid80.DividerStyleConstants
'''
'''    'Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    Set ASplit = TdbgDetailedCuttings.Splits(TdbgDetailedCuttings.Splits.Count - 1)
'''    With ASplit
'''        .ScrollBars = dbgAutomatic
'''        '.Caption = "Lithology"
'''        '.ScrollBars = dbgNone
''''        .SizeMode = dbgNumberOfColumns
''''        .DividerStyle = aDividerStyle
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''        .ScrollGroup = 1
'''    End With
'''    'TdbgDetailedCuttings.Splits(1).Caption = "Hardness"
'''    'TdbgDetailedCuttings.Splits(1).DividerStyle = dbgNoDividers
'''
'''    'Hardness - 1
'''    Set ASplit = TdbgDetailedCuttings.Splits.Add(TdbgDetailedCuttings.Splits.Count)
'''    With ASplit
'''        '.Caption = "Hardness"
'''        .LeftCol = colHardFrom
''''        .DividerStyle = aDividerStyle
''''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        .ScrollBars = dbgAutomatic
'''        .ScrollGroup = 1
''''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''
'''    TdbgDetailedCuttings.Splits(0).SizeMode = dbgNumberOfColumns
'''    TdbgDetailedCuttings.Splits(1).SizeMode = dbgNumberOfColumns
'''
'''
'''    For i = 0 To TdbgDetailedCuttings.Columns.Count - 1 '2
'''        TdbgDetailedCuttings.Columns(i).HeadAlignment = dbgCenter
'''        'For j = 0 To TdbgDetailedCuttings.Splits.Count
'''        '    Select Case j
'''            Select Case i
'''                Case Is < colHardFrom
'''                    Select Case i
'''                        Case colCDChanged, colCDAuto, colHoleID, colDate, colInterval, _
'''                            colCalcimetryCa, colCalcimetryMg, colQFT, colComments, colSummary, _
'''                            colCLChanged, colCLAuto, colDCChanged, colDCAuto
'''
'''                            TdbgDetailedCuttings.Splits(0).Columns(i).Visible = False
'''                            TdbgDetailedCuttings.Splits(0).Columns(i).AllowSizing = False
'''                        Case Else
'''                            TdbgDetailedCuttings.Splits(0).Columns(i).Visible = True
'''                            TdbgDetailedCuttings.Splits(0).Columns(i).AllowSizing = True
'''                    End Select
'''
'''                    TdbgDetailedCuttings.Splits(1).Columns(i).Visible = False
'''                    TdbgDetailedCuttings.Splits(1).Columns(i).AllowSizing = False
'''
'''                Case Else
'''                    TdbgDetailedCuttings.Splits(0).Columns(i).Visible = False
'''                    TdbgDetailedCuttings.Splits(0).Columns(i).AllowSizing = False
'''                    TdbgDetailedCuttings.Splits(1).Columns(i).Visible = True
'''                    TdbgDetailedCuttings.Splits(1).Columns(i).AllowSizing = True
'''            End Select
'''        'Next j
'''    Next i
'''
'''    TdbgDetailedCuttings.Splits(1).RecordSelectors = False
'''
'''
'''
'''    'Set ASplit = grdHead.Splits.Add(grdHead.Splits.Count)
'''    Set ASplit = grdHead.Splits(grdHead.Splits.Count - 1)
'''    With ASplit
'''        .ScrollBars = dbgAutomatic
'''        '.Caption = "Lithology"
'''        .ScrollBars = dbgNone
''''        .SizeMode = dbgNumberOfColumns
''''        .DividerStyle = aDividerStyle
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''        .ScrollGroup = 1
'''    End With
'''    'TdbgDetailedCuttings.Splits(1).Caption = "Hardness"
'''    'TdbgDetailedCuttings.Splits(1).DividerStyle = dbgNoDividers
'''
'''    'Hardness - 1
'''    Set ASplit = grdHead.Splits.Add(grdHead.Splits.Count)
'''    With ASplit
'''        '.Caption = "Hardness"
'''        .LeftCol = colHardFrom
''''        .DividerStyle = aDividerStyle
'''        .AnchorRightColumn = True
'''        .RecordSelectors = False
'''        .ScrollBars = dbgNone
'''        .ScrollGroup = 1
''''        .SizeMode = dbgNumberOfColumns
'''        .AllowSizing = False
'''        .AllowColSelect = False
'''    End With
'''
'''    With grdHead
'''        .Splits(0).SizeMode = dbgNumberOfColumns
'''        .Splits(1).SizeMode = dbgNumberOfColumns
'''
'''        For i = 0 To .Columns.Count - 1
'''            .Columns(i).HeadAlignment = dbgCenter
'''            If i > colHdrLithology Then
'''                .Splits(0).Columns(i).Visible = False
'''                .Splits(0).Columns(i).AllowSizing = False
'''                .Splits(1).Columns(i).Visible = True
'''                .Splits(1).Columns(i).AllowSizing = True
'''            Else
'''                .Splits(0).Columns(i).Visible = True
'''                .Splits(0).Columns(i).AllowSizing = True
'''                .Splits(1).Columns(i).Visible = False
'''                .Splits(1).Columns(i).AllowSizing = False
'''            End If
'''        Next i
'''    End With
'''
'''End Sub
'''
'''
'''Private Sub Command1_Click()
'''    XDetCut.AppendRows 1
'''    TdbgDetailedCuttings.Array = XDetCut
'''
'''    TdbgDetailedCuttings.Refresh
'''    TdbgDetailedCuttings.Rebind
'''    TdbgDetailedCuttings.Update
'''End Sub
'''
'''
'''Private Sub Form_Load()
'''
'''Dim sSQL As String
'''Dim i As Long
'''Dim j As Long
'''Dim aColumn As TrueDBGrid80.Column
'''Dim ASplit As TrueDBGrid80.Split
'''Dim icol As Integer
'''
'''    Me.Width = Screen.Width - (Screen.TwipsPerPixelX * 10)
'''
'''    With tbrDetail
'''        '.Style = tbrStandard
'''        .Style = tbrFlat
'''        .ImageList = imgLithology
'''        .BorderStyle = ccNone
'''        .Appearance = ccFlat
'''
'''        .Buttons("btnHard").Image = "imgHard"
'''        .Buttons("btnBreak").Image = "imgBreak"
'''        .Buttons("btnCarb").Image = "imgCarb": '.Buttons("btnCarb").Enabled = False
'''
'''        .Buttons("btnSilicic").Image = "imgSilicic"
'''        .Buttons("btnGrainSize").Image = "imgGrainSize"
'''        .Buttons("btnSort").Image = "imgSort"
'''        .Buttons("btnRound").Image = "imgRound"
'''        .Buttons("btnSphericity").Image = "imgSphericity"
'''        .Buttons("btnGrainSurf").Image = "imgGrainSurf"
'''        .Buttons("btnCrystal").Image = "imgCrystal"
'''        .Buttons("btnCement").Image = "imgCement"
'''        .Buttons("btnPyrite").Image = "imgPyrite"
'''        .Buttons("btnGlauc").Image = "imgGlauc"
'''        '.Buttons("btnMica").Image = "btnMica"
'''        '.Buttons("btnCarb2").Image = "btnCarb2"
'''        '.Buttons("btnLithic").Image = "btnLithic"
'''        .Buttons("btnFossil").Image = "imgFossil"
'''        .Buttons("btnPorosity").Image = "imgPorosity"
'''        '.Buttons("").Image = ""
'''        '.Buttons("").Image = ""
'''        '.Buttons("").Image = ""
'''
'''    End With
'''
'''    On Error Resume Next
'''    TdbgDetailedCuttings.Splits.Remove 0
'''    TdbgDetailedCuttings.Splits.Remove 0
'''
'''
'''    With TdbgDetailedCuttings
'''        .BorderStyle = dbgNoBorder
'''        '.HeadBackColor = &HFFFFCA
'''        '.HeadingStyle.Font.Bold = True
'''        .HeadLines = 1
'''        .HeadingStyle.BackColor = vb3DFace
'''        .HeadingStyle.Font.Bold = False
'''    End With
'''
'''    'grdHead.Splits.Remove 0
'''    'grdHead.Splits.Remove 0
'''
'''    'Do While grdHead.Columns.Count > 0
'''    '    grdHead.Columns.Remove 0
'''    'Loop
'''    'grdHead.Columns.Remove 0
'''    'grdHead.Columns.Remove 0
'''    'grdHead.Columns.Remove 0
'''
'''    With grdHead
'''        .BorderStyle = dbgNoBorder
'''        .ScrollBars = 1
'''        .ScrollBars = dbgNone
'''        .AllowAddNew = False
'''        .AllowDelete = False
'''        .AllowUpdate = False
'''        .RecordSelectors = True 'False
'''        .HeadLines = 1
'''        '.HeadBackColor = &HFFFFCA
'''        '.HeadingStyle.Font.Bold = True
'''        .HeadingStyle.BackColor = vb3DFace
'''        .HeadingStyle.Font.Bold = False
'''    End With
'''
'''
'''    'colHdrLithology
'''    'Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count - 1)
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Lithology"
'''    aColumn.Visible = True
'''    aColumn.AllowFocus = True
'''
'''    'colHdrHard
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Hardness"
'''    aColumn.Visible = True
'''    'colHdrBreak
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Break"
'''    aColumn.Visible = True
'''    'colHdrCarb
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Carbonate %"
'''    aColumn.Visible = True
'''    'colHdrSilicic
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Silicic %"
'''    aColumn.Visible = True
'''    'colHdrGrnSize
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Grain Size %"
'''    aColumn.Visible = True
'''    'colHdrSort
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Sorting"
'''    aColumn.Visible = True
'''    'colHdrRound
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Roundness"
'''    aColumn.Visible = True
'''    'colHdrSphere
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Sphericity"
'''    aColumn.Visible = True
'''    'colHdrGrnSurf
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Grain Surface"
'''    aColumn.Visible = True
'''    'colHdrCrystal
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Crystal Shape"
'''    aColumn.Visible = True
'''    'colHdrCement1
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Cementation 1"
'''    aColumn.Visible = True
'''    'colHdrCement2
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Cementation 2"
'''    aColumn.Visible = True
'''    'colHdrPyrite
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Pyrite"
'''    aColumn.Visible = True
'''    'colHdrGlauconite
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Glauconite"
'''    aColumn.Visible = True
'''    'colHdrMica
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Mica"
'''    aColumn.Visible = True
'''    'colHdrCarbonaceous
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Carbonaceous"
'''    aColumn.Visible = True
'''    'colHdrLithic
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Lithics"
'''    aColumn.Visible = True
'''    'colHdrFossil1
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Fossil 1"
'''    aColumn.Visible = True
'''    'colHdrFossil2
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Fossil 2"
'''    aColumn.Visible = True
'''    'colHdrFossil3
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Fossil 3"
'''    aColumn.Visible = True
'''    'colHdrPorosity1
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Porosity 1"
'''    aColumn.Visible = True
'''    'colHdrPorosity2
'''    Set aColumn = grdHead.Columns.Add(grdHead.Columns.Count)
'''    aColumn.Caption = "Porosity 2"
'''    aColumn.Visible = True
'''
'''    On Error GoTo 0
'''
'''    'Open database connection
'''    '=========================
'''    RWEB_Open
'''
'''
'''    'Fetch lithology and Lithology_Qualifiers, to populate combo boxes
'''    '   Note:-  combo lists hold descriptions;  itemvalues hold Litho_Id codes
'''    '           The database stores codes
'''    '
'''    '   Litho_Type_Id:  38 = rock qualifier;  40 = rock type
'''    '
'''    sSQL = "SELECT ld.Long_Desc, ld.Short_Desc, ld.Litho_Id, ld.Litho_Type_Id " _
'''        & " FROM (LU_Litho_Dictionary ld INNER JOIN LU_LithoType lt " _
'''            & " ON ld.Litho_Type_Id = lt.Litho_Type_Id) " _
'''        & " WHERE ld.Litho_Type_Id IN (" & dictRockModifier & "," & dictRockType & "," _
'''        & "     " & dictInduration & "," & dictFabric & "," & dictSorting & "," _
'''        & "     " & dictRounding & "," & dictSphericity & "," & dictGrainSurface & "," _
'''        & "     " & dictCrystalShape & "," & dictCementationType & "," & dictCementationDegree & "," _
'''        & "     " & dictFossils & "," & dictPorosityType _
'''        & "     ) " _
'''        & " ORDER BY ld.Litho_Type_Id, ld.Long_Desc"
'''
'''    Set rsLitho_Dictionary = New ADODB.Recordset
'''    rsLitho_Dictionary.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'''    Set rsLitho_Dictionary.ActiveConnection = Nothing
'''
'''
'''    'get data for detailed description grid
'''    'sSQL = "SELECT CutDescHdr.Interval_Top_Depth, CutDescHdr.Interval_Bottom_Depth, " _
'''        & " CutLith.Lithology_Qualifier, CutLith.Lithology, CutLith.Lithology_PC, " _
'''        & " CutLith.Description " _
'''        & " FROM Cuttings_Description_Header_Table CutDescHdr " _
'''        & " INNER JOIN Cuttings_Lithology_Table CutLith " _
'''        & " ON CutDescHdr.CDAuto = CutLith.CDAuto " _
'''        & " WHERE  (((CutDescHdr.[Well Sequence]) = " & sqlchar(WellID) & ")) " _
'''        & " ORDER BY CutDescHdr.Interval_Top_Depth"
'''
'''    sSQL = "SELECT CD.CDAuto,CD.HoleID,CD.Int_Date,CD.Sample_Interval,CD.Interval_Top_Depth, CD.Interval_Bottom_Depth, " _
'''        & "   CD.Calcimetry_Ca,CD.Calcimetry_mg,QFT,Comments,Summary, " _
'''        & "   CutLith.CLAuto,CutLith.Lithology_Qualifier, CutLith.Lithology, CutLith.Lithology_PC, "
'''        '& "   CutLith.Description, "
'''    sSQL = sSQL & "   DL.DCAuto,DL.hardness_from, DL.hardness_to, DL.break_from, DL.break_to, " _
'''        & "   DL.carb_clay_pc, DL.carb_silt_pc, DL.carb_sand_pc, " _
'''        & "   DL.silicic_clay_pc, DL.silicic_silt_pc, DL.silicic_sand_pc, " _
'''        & "   DL.gs_vf_pc, DL.gs_f_pc, DL.gs_m_pc, DL.gs_c_pc, DL.gs_vc_pc, DL.gs_g_pc, DL.gs_p_pc, " _
'''        & "   DL.sorting_from, DL.sorting_to, DL.roundness_from, DL.roundness_to, " _
'''        & "   DL.sphericity_from, DL.sphericity_to, DL.grain_surface_from, DL.grain_surface_to, " _
'''        & "   DL.crystal_shape_from, DL.crystal_shape_to, " _
'''        & "   DL.cement_1_type, DL.cement_1_pc, DL.cement_1_strength, " _
'''        & "   DL.cement_2_type, DL.cement_2_pc, DL.cement_2_strength, " _
'''        & "   DL.pyrite_pc, DL.pyrite_occurance, DL.glauc_pc, DL.glauc_occurance, " _
'''        & "   DL.mica_pc, DL.mica_occurance, DL.carbonaceous_pc, DL.carbonaceous_occurance, " _
'''        & "   DL.lithics_pc, DL.lithics_occurance, " _
'''        & "   DL.fossil_1_type, DL.fossil_1_pc, DL.fossil_2_type, DL.fossil_2_pc, DL.fossil_3_type, DL.fossil_3_pc, " _
'''        & "   DL.porosity_1_type, DL.porosity_1_pc, DL.porosity_2_type, DL.porosity_2_pc, " _
'''        & "   DL.remarks "
'''    sSQL = sSQL & " "
'''    sSQL = sSQL & " FROM ((Cuttings_Description_Header_Table CD " _
'''        & "   LEFT JOIN Cuttings_Lithology_Table CutLith " _
'''        & "     ON CD.CDAuto = CutLith.CDAuto) "
'''    sSQL = sSQL & "   LEFT JOIN tblDetailed_Lithology DL " _
'''        & "     ON CutLith.CLAuto = DL.GenericID) "
'''    sSQL = sSQL & " WHERE CD.HoleID = " & SqlChar(HoleId) _
'''        & " ORDER BY CD.Interval_Top_Depth"
'''
'''    Set rsDetCut = New ADODB.Recordset
'''    rsDetCut.CursorLocation = adUseClient
'''    rsDetCut.Properties("Update Criteria") = adCriteriaKey
'''    Set rsDetCut.ActiveConnection = cnRweb
'''    rsDetCut.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'''    Set rsDetCut.ActiveConnection = Nothing
'''    'rsDL("Interval_Top_Depth").Properties("Optimize") = True
'''
'''
'''    Set XDetCut = New XArrayDB   'will populate grid
'''    XDetCut.ReDim 1, rsDetCut.RecordCount, colCDChanged, colRemarks   '10
'''
'''
'''    If rsDetCut.RecordCount > 0 Then
'''        rsDetCut.MoveFirst
'''
'''        i = 0
'''        Do While Not rsDetCut.EOF
'''            i = i + 1
'''            icol = 0
'''            For j = colCDChanged To colRemarks   '10
'''                If (j <> colCDChanged) And (j <> colCLChanged) And (j <> colDCChanged) Then
'''                    XDetCut(i, j) = Trim(rsDetCut.Fields(icol).Value)
'''                    icol = icol + 1
'''                'Else
'''                '    iCol = iCol
'''                End If
'''            Next j
'''            rsDetCut.MoveNext
'''        Loop
'''        rsDetCut.MoveFirst
'''    End If
'''
'''
'''    TdbgDetailedCuttings.Array = XDetCut
'''    TdbgDetailedCuttings.Refresh
'''
'''    TdbgDetailedCuttings.Columns(colCDAuto).Merge = True            'CDAuto
'''    TdbgDetailedCuttings.Columns(colHoleID).Merge = True            'HoleID
'''    TdbgDetailedCuttings.Columns(colInterval).Merge = True          'Depth From
'''    TdbgDetailedCuttings.Columns(colIntTopDepth).Merge = True       'Depth From
'''    TdbgDetailedCuttings.Columns(colIntBottomDepth).Merge = True    'DepthTo
'''    TdbgDetailedCuttings.Columns(colCalcimetryCa).Merge = True      'CalcimetryCa
'''    TdbgDetailedCuttings.Columns(colCalcimetryMg).Merge = True      'CalcimetryMg
'''    TdbgDetailedCuttings.Columns(colQFT).Merge = True               'QFT
'''    TdbgDetailedCuttings.Columns(colComments).Merge = True          'Comments
'''    TdbgDetailedCuttings.Columns(colSummary).Merge = True           'Summary
'''
'''    TdbgDetailedCuttings.MoveFirst
'''
'''    TdbgDetailedCuttings.Columns(colCDChanged).Visible = False
'''    TdbgDetailedCuttings.Columns(colCDAuto).Visible = False
'''    TdbgDetailedCuttings.Columns(colHoleID).Visible = False
'''    TdbgDetailedCuttings.Columns(colDate).Visible = False
'''    TdbgDetailedCuttings.Columns(colInterval).Visible = False
'''    TdbgDetailedCuttings.Columns(colCalcimetryCa).Visible = False
'''    TdbgDetailedCuttings.Columns(colCalcimetryMg).Visible = False
'''    TdbgDetailedCuttings.Columns(colQFT).Visible = False
'''    TdbgDetailedCuttings.Columns(colComments).Visible = False
'''    TdbgDetailedCuttings.Columns(colSummary).Visible = False
'''
'''    TdbgDetailedCuttings.Columns(colCLChanged).Visible = False
'''    TdbgDetailedCuttings.Columns(colCLAuto).Visible = False
'''    TdbgDetailedCuttings.Columns(colDCChanged).Visible = False
'''    TdbgDetailedCuttings.Columns(colDCAuto).Visible = False
'''
'''
'''
'''    txtDescription.Text = TdbgDetailedCuttings.Columns(59)
'''
'''    RWEB_Close
'''
'''
'''    'Call InitialiseSplits
'''
'''    With TdbgDetailedCuttings
'''        For i = 1 To 10
'''            'Graphics
'''            Set aColumn = .Columns.Add(.Columns.Count)
'''            If i <> 10 Then
'''                aColumn.DividerStyle = dbgNone
'''            End If
'''            'aColumn.HeaderDivider = False
'''            aColumn.Width = Screen.TwipsPerPixelX * 7
'''            aColumn.Locked = True
'''            aColumn.Visible = True
'''        Next i
'''    End With
'''
'''    Call InitialiseSplits2
'''
'''    SetupCombos
'''
'''    With TdbgDetailedCuttings.Splits(0)
'''        grdHead.Splits(0).Columns(colHdrLithology).Width = .Columns(colIntTopDepth).Width + .Columns(colIntBottomDepth).Width + .Columns(colLithologyQualifier).Width + .Columns(colLithology).Width + .Columns(colLithologyPC).Width
'''    End With
'''
'''    With TdbgDetailedCuttings.Splits(1)
'''        grdHead.Splits(1).Columns(colHdrHard).Width = .Columns(colHardFrom).Width + .Columns(colHardTo).Width       'Hard
'''        grdHead.Splits(1).Columns(colHdrBreak).Width = .Columns(colBreakFrom).Width + .Columns(colBreakTo).Width    'Break
'''        grdHead.Splits(1).Columns(colHdrCarb).Width = .Columns(colCarbClayPC).Width + .Columns(colCarbSiltPC).Width + .Columns(colCarbSandPC).Width     'Carbonate
'''        grdHead.Splits(1).Columns(colHdrSilicic).Width = .Columns(colSilicicClayPC).Width + .Columns(colSilicicSiltPC).Width + .Columns(colSilicicSandPC).Width     'Silicic
'''        grdHead.Splits(1).Columns(colHdrGrnSize).Width = .Columns(colGS_vf_PC).Width + .Columns(colGS_f_PC).Width + .Columns(colGS_m_PC).Width + .Columns(colGS_c_PC).Width + .Columns(colGS_vc_PC).Width + .Columns(colGS_g_PC).Width + .Columns(colGS_p_PC).Width       'GrainSize
'''        grdHead.Splits(1).Columns(colHdrSort).Width = .Columns(colSortingFrom).Width + .Columns(colSortingTo).Width         'Sorting
'''        grdHead.Splits(1).Columns(colHdrRound).Width = .Columns(colRoundnessFrom).Width + .Columns(colRoundnessTo).Width    'Roundness
'''        grdHead.Splits(1).Columns(colHdrSphere).Width = .Columns(colSphericityFrom).Width + .Columns(colSphericityTo).Width   'Sphericity
'''        grdHead.Splits(1).Columns(colHdrGrnSurf).Width = .Columns(colGrainSurfaceFrom).Width + .Columns(colGrainSurfaceTo).Width   'GrainSurface
'''        grdHead.Splits(1).Columns(colHdrCrystal).Width = .Columns(colCrystalShapeFrom).Width + .Columns(colCrystalShapeTo).Width     'CrystalShape
'''        grdHead.Splits(1).Columns(colHdrCement1).Width = .Columns(colCement1Type).Width + .Columns(colCement1PC).Width + .Columns(colCement1Strength).Width 'Cementation 1
'''        grdHead.Splits(1).Columns(colHdrCement2).Width = .Columns(colCement2Type).Width + .Columns(colCement2PC).Width + .Columns(colCement2Strength).Width 'Cementation 2
'''        grdHead.Splits(1).Columns(colHdrPyrite).Width = .Columns(colPyritePC).Width + .Columns(colPyriteOccurance).Width    'Pyrite
'''        grdHead.Splits(1).Columns(colHdrGlauc).Width = .Columns(colGlaucPC).Width + .Columns(colGlaucOccurance).Width       'Glauconite
'''        grdHead.Splits(1).Columns(colHdrMica).Width = .Columns(colMicaPC).Width + .Columns(colMicaOccurance).Width          'Mica
'''        grdHead.Splits(1).Columns(colHdrCarbonaceous).Width = .Columns(colCarbonaceousPC).Width + .Columns(colCarbonaceousOccurance).Width     'Carbonaceous
'''        grdHead.Splits(1).Columns(colHdrLithic).Width = .Columns(colLithicsPC).Width + .Columns(colLithicsOccurance).Width   'Lithics
'''        grdHead.Splits(1).Columns(colHdrFossil1).Width = .Columns(colFossil1Type).Width + .Columns(colFossil1PC).Width  'Fossil 1
'''        grdHead.Splits(1).Columns(colHdrFossil2).Width = .Columns(colFossil2Type).Width + .Columns(colFossil2PC).Width  'Fossil 2
'''        grdHead.Splits(1).Columns(colHdrFossil3).Width = .Columns(colFossil3Type).Width + .Columns(colFossil3PC).Width  'Fossil 3
'''        grdHead.Splits(1).Columns(colHdrPorosity1).Width = .Columns(colPorosity1Type).Width + .Columns(colPorosity1PC).Width    'Porosity 1
'''        grdHead.Splits(1).Columns(colHdrPorosity2).Width = .Columns(colPorosity2Type).Width + .Columns(colPorosity2PC).Width    'Porosity 2
'''    End With
'''
'''
'''    With TdbgDetailedCuttings
'''        .Columns(colHardFrom).Caption = "From"          'Hardness From
'''        .Columns(colHardTo).Caption = "To"              'Hardness To
'''        .Columns(colBreakFrom).Caption = "From"         'Break From
'''        .Columns(colBreakTo).Caption = "To"             'Break To
'''        .Columns(colCarbClayPC).Caption = "Clay"      'Carbonate Clay %
'''        .Columns(colCarbSiltPC).Caption = "Silt"      'Carbonate Silt %
'''        .Columns(colCarbSandPC).Caption = "Sand"      'Carbonate Sand %
'''        .Columns(colSilicicClayPC).Caption = "Clay"   'Silicic Clay %
'''        .Columns(colSilicicSiltPC).Caption = "Silt"   'Silicic Silt %
'''        .Columns(colSilicicSandPC).Caption = "Sand"   'Silicic Sand %
'''
'''        .Columns(colGS_vf_PC).Caption = "V.Fine"        'Very Fine %
'''        .Columns(colGS_f_PC).Caption = "Fine"           'Fine %
'''        .Columns(colGS_m_PC).Caption = "Medium"         'Medium %
'''        .Columns(colGS_c_PC).Caption = "Coarse"         'Coarse %
'''        .Columns(colGS_vc_PC).Caption = "V.Coarse"      'Very Coarse %
'''        .Columns(colGS_g_PC).Caption = "Granules"       'Granules %
'''        .Columns(colGS_p_PC).Caption = "Pebbles"        'Pebbles %
'''        .Columns(colSortingFrom).Caption = "From"       'Sorting From
'''        .Columns(colSortingTo).Caption = "To"           'Sorting To
'''        .Columns(colRoundnessFrom).Caption = "From"     'Roundness From
'''        .Columns(colRoundnessTo).Caption = "To"         'Roundness To
'''        .Columns(colSphericityFrom).Caption = "From"    'Sphericity From
'''        .Columns(colSphericityTo).Caption = "To"        'Sphericity To
'''        .Columns(colGrainSurfaceFrom).Caption = "From"  'Grain Surface From
'''        .Columns(colGrainSurfaceTo).Caption = "To"      'Grain Surface To
'''        .Columns(colCrystalShapeFrom).Caption = "From"  'Crystal Shape From
'''        .Columns(colCrystalShapeTo).Caption = "To"      'Crystal Shape To
'''
'''        .Columns(colCement1Type).Caption = "Type"           'Cement 1 Type
'''        .Columns(colCement1PC).Caption = "%"                'Cement 1 %
'''        .Columns(colCement1Strength).Caption = "Strength"   'Cement 1 Strength
'''        .Columns(colCement2Type).Caption = "Type"           'Cement 2 Type
'''        .Columns(colCement2PC).Caption = "%"                'Cement 2 %
'''        .Columns(colCement2Strength).Caption = "Strength"   'Cement 2 Strength
'''        .Columns(colPyritePC).Caption = "%"                 'Pyrite %
'''        .Columns(colPyriteOccurance).Caption = "Occur."     'Pyrite Occurance
'''        .Columns(colGlaucPC).Caption = "%"                  'Glauconite %
'''        .Columns(colGlaucOccurance).Caption = "Occur."      'Glauconite Occurance
'''        .Columns(colMicaPC).Caption = "%"                   'Mica %
'''        .Columns(colMicaOccurance).Caption = "Occur."       'Mica Occurance
'''        .Columns(colCarbonaceousPC).Caption = "%"           'Carbonaceous %
'''        .Columns(colCarbonaceousOccurance).Caption = "Occur." 'Carbonaceous Occurance
'''        .Columns(colLithicsPC).Caption = "%"                'Lithics %
'''        .Columns(colLithicsOccurance).Caption = "Occur."    'Lithics Occurance
'''        .Columns(colFossil1Type).Caption = "Type"           'Fossil 1 Type
'''        .Columns(colFossil1PC).Caption = "%"                'Fossil 1 %
'''        .Columns(colFossil2Type).Caption = "Type"           'Fossil 2 Type
'''        .Columns(colFossil2PC).Caption = "%"                'Fossil 2 %
'''        .Columns(colFossil3Type).Caption = "Type"           'Fossil 3 Type
'''        .Columns(colFossil3PC).Caption = "%"                'Fossil 3 %
'''        .Columns(colPorosity1Type).Caption = "Type"         'Porosity 1 Type
'''        .Columns(colPorosity1PC).Caption = "%"              'Porosity 1 %
'''        .Columns(colPorosity2Type).Caption = "Type"         'Porosity 2 Type
'''        .Columns(colPorosity2PC).Caption = "%"              'Porosity 2 %
'''
'''    End With
'''
'''    'Call Initialise(True, True)
'''
'''    'xCentre Me
'''End Sub
'''
'''
'''Private Sub SetupCombos()
'''
'''    'SetupLithQualCombo
'''    'SetupLithologyCombo
'''    snWidthPC = Screen.TwipsPerPixelX * 50
'''    snWidthListLong = Screen.TwipsPerPixelX * 85
'''    snWidthListShort = Screen.TwipsPerPixelX * 45
'''
'''    Call SetupGridDataCombo(dictRockModifier, colLithologyQualifier)                    'Lith Qualifier - Rock Modifier
'''    Call SetupGridDataCombo(dictRockType, colLithology)                                 'Lithology - Rock Type
''''x    SetupFluorescencePC
'''    'SetupHardnessFromToCombo        'Induration
'''
'''    Call SetupGridDataCombo(dictInduration, colHardFrom, colHardTo)                     'Induration
'''    Call SetupGridDataCombo(dictFabric, colBreakFrom, colBreakTo)                       'Fabric
'''    Call SetupGridDataCombo(dictSorting, colSortingFrom, colSortingTo)                  'Sorting
'''    Call SetupGridDataCombo(dictRounding, colRoundnessFrom, colRoundnessTo)             'Rounding
'''    Call SetupGridDataCombo(dictSphericity, colSphericityFrom, colSphericityTo)         'Sphericity
'''    Call SetupGridDataCombo(dictGrainSurface, colGrainSurfaceFrom, colGrainSurfaceTo)   'Grain Surface
'''    Call SetupGridDataCombo(dictCrystalShape, colCrystalShapeFrom, colCrystalShapeTo)   'Crystal Shape
'''    Call SetupGridDataCombo(dictCementationType, colCement1Type, colCement2Type)        'Cementation Type
'''    Call SetupGridDataCombo(dictCementationDegree, colCement1Strength, colCement2Strength)  'Cementation Degree
'''    Call SetupGridDataCombo(dictFossils, colFossil1Type, colFossil2Type, colFossil3Type)    'Fossils
'''    Call SetupGridDataCombo(dictPorosityType, colPorosity1Type, colPorosity2Type)       'Porosity
'''
'''    Call SetupPercentCombo(colLithologyPC)
'''    Call SetupPercentCombo(colCarbClayPC)
'''    Call SetupPercentCombo(colCarbSiltPC)
'''    Call SetupPercentCombo(colCarbSandPC)
'''    Call SetupPercentCombo(colSilicicClayPC)
'''    Call SetupPercentCombo(colSilicicSiltPC)
'''    Call SetupPercentCombo(colSilicicSandPC)
'''    Call SetupPercentCombo(colGS_vf_PC)
'''    Call SetupPercentCombo(colGS_f_PC)
'''    Call SetupPercentCombo(colGS_m_PC)
'''    Call SetupPercentCombo(colGS_c_PC)
'''    Call SetupPercentCombo(colGS_vc_PC)
'''    Call SetupPercentCombo(colGS_g_PC)
'''    Call SetupPercentCombo(colGS_p_PC)
'''    Call SetupPercentCombo(colCement1PC)
'''    Call SetupPercentCombo(colCement2PC)
'''    Call SetupPercentCombo(colPyritePC)
'''    Call SetupPercentCombo(colGlaucPC)
'''    Call SetupPercentCombo(colMicaPC)
'''    Call SetupPercentCombo(colCarbonaceousPC)
'''    Call SetupPercentCombo(colLithicsPC)
'''    Call SetupPercentCombo(colFossil1PC)
'''    Call SetupPercentCombo(colFossil2PC)
'''    Call SetupPercentCombo(colFossil3PC)
'''    Call SetupPercentCombo(colPorosity1PC)
'''    Call SetupPercentCombo(colPorosity2PC)
'''End Sub
'''
'''
'''Private Sub SetupFluorescencePC()
'''Dim valItem As New ValueItem
'''Dim viColumn As TrueDBGrid80.ValueItems
'''
'''    Set viColumn = TdbgDetailedCuttings.Columns(colLithologyPC).ValueItems
'''    With viColumn
'''        .Presentation = dbgComboBox
'''        .Translate = True
'''        .Clear
'''    End With
'''
'''
'''    With TdbgDetailedCuttings.Columns(colLithologyPC).ValueItems
'''        .Presentation = dbgComboBox
'''        .Translate = True
'''
'''        .Clear
'''        valItem.Value = "0"
'''        valItem.DisplayValue = "0"
'''        .Add valItem
'''        valItem.Value = "0.1"
'''        valItem.DisplayValue = "Trace"
'''        .Add valItem
'''        valItem.Value = "10"
'''        valItem.DisplayValue = "10"
'''        .Add valItem
'''        valItem.Value = "20"
'''        valItem.DisplayValue = "20"
'''        .Add valItem
'''        valItem.Value = "30"
'''        valItem.DisplayValue = "30"
'''        .Add valItem
'''        valItem.Value = "40"
'''        valItem.DisplayValue = "40"
'''        .Add valItem
'''        valItem.Value = "50"
'''        valItem.DisplayValue = "50"
'''        .Add valItem
'''        valItem.Value = "60"
'''        valItem.DisplayValue = "60"
'''        .Add valItem
'''        valItem.Value = "70"
'''        valItem.DisplayValue = "70"
'''        .Add valItem
'''        valItem.Value = "80"
'''        valItem.DisplayValue = "80"
'''        .Add valItem
'''        valItem.Value = "90"
'''        valItem.DisplayValue = "90"
'''        .Add valItem
'''        valItem.Value = "100"
'''        valItem.DisplayValue = "100"
'''        .Add valItem
'''    End With
'''End Sub
'''
'''
'''Private Sub SetupPercentCombo(ByVal nColumn As DetailLithoColumn)
'''Dim valItem As New ValueItem
'''Dim viColumn As TrueDBGrid80.ValueItems
'''Dim iSplit As Integer
'''
'''    On Error GoTo err_handler
'''
'''    iSplit = IIf((nColumn <= colLithologyPC), 0, 1)
'''
'''    Set viColumn = TdbgDetailedCuttings.Columns(nColumn).ValueItems
'''    TdbgDetailedCuttings.Splits(iSplit).Columns(nColumn).Width = snWidthPC
'''    With viColumn
'''        .Presentation = dbgComboBox
'''        .Translate = True
'''        .Clear
'''
'''        valItem.Value = "0":   valItem.DisplayValue = "0":     .Add valItem
'''        valItem.Value = "0.1": valItem.DisplayValue = "Trace": .Add valItem
'''        valItem.Value = "10":  valItem.DisplayValue = "10":    .Add valItem
'''        valItem.Value = "20":  valItem.DisplayValue = "20":    .Add valItem
'''        valItem.Value = "30":  valItem.DisplayValue = "30":    .Add valItem
'''        valItem.Value = "40":  valItem.DisplayValue = "40":    .Add valItem
'''        valItem.Value = "50":  valItem.DisplayValue = "50":    .Add valItem
'''        valItem.Value = "60":  valItem.DisplayValue = "60":    .Add valItem
'''        valItem.Value = "70":  valItem.DisplayValue = "70":    .Add valItem
'''        valItem.Value = "80":  valItem.DisplayValue = "80":    .Add valItem
'''        valItem.Value = "90":  valItem.DisplayValue = "90":    .Add valItem
'''        valItem.Value = "100": valItem.DisplayValue = "100":   .Add valItem
'''    End With
'''
'''exit_sub:
''''    If Not (cItem Is Nothing) Then
''''        Set cItem = Nothing
''''    End If
'''    If Not (viColumn Is Nothing) Then
'''        Set viColumn = Nothing
'''    End If
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".SetupPercentCombo"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''
'''End Sub
'''
'''
'''Private Sub Form_Resize()
'''
'''    If Me.WindowState <> vbMinimized Then
'''        Call PositionControls
'''
'''    End If
'''
'''End Sub
'''
'''
'''Private Sub Form_Unload(Cancel As Integer)
'''
'''    On Error Resume Next
'''
'''    If Not (rsLitho_Dictionary Is Nothing) Then
'''        If rsLitho_Dictionary.State <> adStateClosed Then
'''            rsLitho_Dictionary.Close
'''        End If
'''        Set rsLitho_Dictionary = Nothing
'''    End If
'''
'''    If Not (rsDetCut Is Nothing) Then
'''        If rsDetCut.State <> adStateClosed Then
'''            rsDetCut.Close
'''        End If
'''        Set rsDetCut = Nothing
'''    End If
'''
'''    RWEB_Close
'''
'''End Sub
'''
'''
'''Private Sub ShowSplit(ByVal nSplit As Integer, ByVal bShow As Boolean)
'''
'''    Select Case nSplit
'''        Case 1  'Hardness
'''            With TdbgDetailedCuttings.Splits(1)
'''                .Columns(colHardFrom).Visible = bShow
'''                .Columns(colHardTo).Visible = bShow
'''            End With
'''
'''        Case 2  'Break
'''            With TdbgDetailedCuttings.Splits(2)
'''                .Columns(colBreakFrom).Visible = bShow
'''                .Columns(colBreakTo).Visible = bShow
'''            End With
'''
'''        Case 3  'Carbonate
'''            With TdbgDetailedCuttings.Splits(3)
'''                .Columns(colCarbClayPC).Visible = bShow
'''                .Columns(colCarbSiltPC).Visible = bShow
'''                .Columns(colCarbSandPC).Visible = bShow
'''            End With
'''
'''        Case 4  'Silicic
'''            With TdbgDetailedCuttings.Splits(4)
'''                .Columns(colSilicicClayPC).Visible = bShow
'''                .Columns(colSilicicSiltPC).Visible = bShow
'''                .Columns(colSilicicSandPC).Visible = bShow
'''            End With
'''
'''        Case 5  'Grain Size
'''            With TdbgDetailedCuttings.Splits(5)
'''                .Columns(colGS_vf_PC).Visible = bShow
'''                .Columns(colGS_f_PC).Visible = bShow
'''                .Columns(colGS_m_PC).Visible = bShow
'''                .Columns(colGS_c_PC).Visible = bShow
'''                .Columns(colGS_vc_PC).Visible = bShow
'''                .Columns(colGS_g_PC).Visible = bShow
'''                .Columns(colGS_p_PC).Visible = bShow
'''            End With
'''
'''        Case 6  'Sorting
'''            With TdbgDetailedCuttings.Splits(6)
'''                .Columns(colSortingFrom).Visible = bShow
'''                .Columns(colSortingTo).Visible = bShow
'''            End With
'''
'''        Case 7  'Roundness
'''            With TdbgDetailedCuttings.Splits(7)
'''                .Columns(colRoundnessFrom).Visible = bShow
'''                .Columns(colRoundnessTo).Visible = bShow
'''            End With
'''
'''    End Select
'''
'''End Sub
'''
'''
'''Private Sub tbrDetail_ButtonClick(ByVal Button As MSComctlLib.Button)
'''
'''    Select Case Button.Key
'''        Case "btnHard":         TdbgDetailedCuttings.Splits(1).LeftCol = colHardFrom
'''        Case "btnBreak":        TdbgDetailedCuttings.Splits(1).LeftCol = colBreakFrom
'''        Case "btnCarb":         TdbgDetailedCuttings.Splits(1).LeftCol = colCarbClayPC
'''        Case "btnSilicic":      TdbgDetailedCuttings.Splits(1).LeftCol = colSilicicClayPC
'''        Case "btnGrainSize":    TdbgDetailedCuttings.Splits(1).LeftCol = colGS_vf_PC
'''        Case "btnSort":         TdbgDetailedCuttings.Splits(1).LeftCol = colSortingFrom
'''        Case "btnRound":        TdbgDetailedCuttings.Splits(1).LeftCol = colRoundnessFrom
'''
'''        Case "btnSphericity":   TdbgDetailedCuttings.Splits(1).LeftCol = colSphericityFrom
'''        Case "btnGrainSurf":    TdbgDetailedCuttings.Splits(1).LeftCol = colGrainSurfaceFrom
'''        Case "btnCrystal":      TdbgDetailedCuttings.Splits(1).LeftCol = colCrystalShapeFrom
'''        Case "btnCement":       TdbgDetailedCuttings.Splits(1).LeftCol = colCement1Type
'''        Case "btnPyrite":       TdbgDetailedCuttings.Splits(1).LeftCol = colPyritePC
'''        Case "btnGlauc":        TdbgDetailedCuttings.Splits(1).LeftCol = colGlaucPC
'''        Case "btnMica":         TdbgDetailedCuttings.Splits(1).LeftCol = colMicaPC
'''        Case "btnCarb2":        TdbgDetailedCuttings.Splits(1).LeftCol = colCarbonaceousPC
'''        Case "btnLithic":       TdbgDetailedCuttings.Splits(1).LeftCol = colLithicsPC
'''        Case "btnFossil":       TdbgDetailedCuttings.Splits(1).LeftCol = colFossil1Type
'''        Case "btnPorosity":     TdbgDetailedCuttings.Splits(1).LeftCol = colPorosity1Type
'''
'''        Case Else
'''            MsgBox "Key = " & Button.Key
'''    End Select
'''
'''
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_AfterColEdit(ByVal ColIndex As Integer)
'''Dim lRow As Long
'''Dim vVar As Variant
'''
'''    DoEvents
'''
'''    lRow = TdbgDetailedCuttings.Bookmark
'''
'''    If ColIndex >= colCLAuto And ColIndex <= colLithologyPC Then
'''        TdbgDetailedCuttings.Columns(colCLChanged).Value = "1"
'''        If TdbgDetailedCuttings.AddNewMode = dbgAddNewPending Then
'''
'''            vVar = TdbgDetailedCuttings.Columns(colCDAuto).Value
'''            If vVar = "" Or IsNullEmpty(vVar) Then  'Cuttings Description
'''                lRow = XDetCut.UpperBound(1)
'''                TdbgDetailedCuttings.Columns(colCDAuto) = XDetCut(lRow, colCDAuto)
'''                TdbgDetailedCuttings.Columns(colHoleID) = XDetCut(lRow, colHoleID)
'''                'If vHoleID = "" Or IsNullEmpty(vHoleID) Then
'''                '    vHoleID = HoleId    'Use current Hole ID
'''                'End If
'''
'''                TdbgDetailedCuttings.Columns(colDate) = XDetCut(lRow, colDate)
'''                TdbgDetailedCuttings.Columns(colInterval) = XDetCut(lRow, colInterval)
'''                TdbgDetailedCuttings.Columns(colIntTopDepth) = XDetCut(lRow, colIntTopDepth)
'''                TdbgDetailedCuttings.Columns(colIntBottomDepth) = XDetCut(lRow, colIntBottomDepth)
'''                TdbgDetailedCuttings.Columns(colCalcimetryCa) = XDetCut(lRow, colCalcimetryCa)
'''                TdbgDetailedCuttings.Columns(colCalcimetryMg) = XDetCut(lRow, colCalcimetryMg)
'''                TdbgDetailedCuttings.Columns(colQFT) = XDetCut(lRow, colQFT)
'''                TdbgDetailedCuttings.Columns(colComments) = XDetCut(lRow, colComments)
'''                TdbgDetailedCuttings.Columns(colSummary) = XDetCut(lRow, colSummary)
'''            End If
'''        End If
'''    End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_AfterInsert()
''''MsgBox "after insert"
'''Dim vVar As Variant
'''Dim lRow As Long
'''
'''    'If TdbgDetailedCuttings.Bookmark <> LastRow Then
'''    '    txtDescription = TdbgDetailedCuttings.Columns(59)
'''    'End If
'''    'If TdbgDetailedCuttings.AddNewMode <> dbgAddNewPending Then
'''        lRow = XDetCut.UpperBound(1)
'''
'''            'If XDetCut(LastRow, colCLChanged) <> 1 Then
'''            'TdbgDetailedCuttings.Bookmark = LastRow
'''             vVar = XDetCut(lRow, colCLChanged)
'''            If CStr(vVar) = "1" Then
'''            'If TdbgDetailedCuttings.Columns(colCLChanged) <> 1 Then
'''                vVar = XDetCut(lRow, colLithology)
'''
'''                If vVar = "" Or IsNullEmpty(vVar) Then
'''                    DoEvents
'''                    MsgBox "Lithology cannot be left blank.", vbExclamation
'''                    TdbgDetailedCuttings.Rebind
'''                    DoEvents
'''                    TdbgDetailedCuttings.Bookmark = lRow
'''                    TdbgDetailedCuttings.Split = 0
'''                    TdbgDetailedCuttings.Col = colLithology
'''                    'TdbgDetailedCuttings.row = 1
'''                    TdbgDetailedCuttings.SetFocus
'''                    Exit Sub
'''                End If
'''            End If
'''            'TdbgDetailedCuttings.Bookmark = lRow
'''        'End If
'''    'End If
'''
'''End Sub
'''
'''Private Sub TdbgDetailedCuttings_BeforeDelete(Cancel As Integer)
'''Dim sMsg As String
'''
'''    MsgBox "Deletion not yet supported", vbInformation
'''    Cancel = -1
'''    Exit Sub
'''
'''    sMsg = "Delete Sidetrack # " & TdbgDetailedCuttings.Columns(0) & "?"
'''    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
'''        Cancel = -1
'''    End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_BeforeUpdate(Cancel As Integer)
'''Dim vVar As Variant
'''
'''    DoEvents
'''
'''    'lRow = TdbgDetailedCuttings.Bookmark
'''
'''    'If ColIndex >= colCLAuto And ColIndex <= colLithologyPC Then
'''    vVar = TdbgDetailedCuttings.Columns(colCLChanged)
'''    If CStr(vVar) = "1" Then
'''        'If TdbgDetailedCuttings.AddNewMode = dbgAddNewPending Then
'''
'''            'If XDetCut(lRow, colCLChanged) <> 1 Then
'''                'vVar = XDetCut(lRow, colLithology)
'''                vVar = TdbgDetailedCuttings.Columns(colLithology)
'''                If vVar = "" Or IsNullEmpty(vVar) Then
'''                    MsgBox "Lithology cannot be left blank.", vbExclamation
'''                    'TdbgDetailedCuttings.Bookmark = lRow
'''                    TdbgDetailedCuttings.Split = 0
'''                    TdbgDetailedCuttings.Col = colLithology
'''                    'TdbgDetailedCuttings.row = 1
'''                    TdbgDetailedCuttings.SetFocus
'''                    Cancel = True
'''                    Exit Sub
'''                End If
'''            'End If
'''    End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_ColEdit(ByVal ColIndex As Integer)
'''Dim vVar As Variant
'''Dim vCDAuto As Variant
'''Dim lRow As Long
'''
''''Exit Sub
'''
'''    'If TdbgDetailedCuttings.Bookmark <> LastRow Then
'''        Select Case ColIndex
'''            Case colCDAuto To colSummary
'''                TdbgDetailedCuttings.Columns(colCDChanged).Value = "1"
'''
'''            Case colCLAuto To colLithologyPC
'''                TdbgDetailedCuttings.Columns(colCLChanged).Value = "1"
'''
'''                'If Not colCDAuto Then
'''                    'get from previous line
'''                'End If
'''           '     lRow = TdbgDetailedCuttings.Bookmark
'''           '
'''           '     vVar = XDetCut(lRow, colCDAuto)
'''           '     If vVar = "" Or IsNullEmpty(vVar) Then  'Cuttings Description
'''           '
'''           '         XDetCut(lRow, colCDAuto) = XDetCut(lRow - 1, colCDAuto)
'''           '         XDetCut(lRow, colHoleID) = XDetCut(lRow - 1, colHoleID)
'''           '         'If vHoleID = "" Or IsNullEmpty(vHoleID) Then
'''           '         '    vHoleID = HoleId    'Use current Hole ID
'''           '         'End If
'''           '
'''           '         XDetCut(lRow, colDate) = XDetCut(lRow - 1, colDate)
'''           '         XDetCut(lRow, colInterval) = XDetCut(lRow - 1, colInterval)
'''           '         XDetCut(lRow, colIntTopDepth) = XDetCut(lRow - 1, colIntTopDepth)
'''           '         XDetCut(lRow, colIntBottomDepth) = XDetCut(lRow - 1, colIntBottomDepth)
'''           '         XDetCut(lRow, colCalcimetryCa) = XDetCut(lRow - 1, colCalcimetryCa)
'''           '         XDetCut(lRow, colCalcimetryMg) = XDetCut(lRow - 1, colCalcimetryMg)
'''           '         XDetCut(lRow, colQFT) = XDetCut(lRow - 1, colQFT)
'''           '         XDetCut(lRow, colComments) = XDetCut(lRow - 1, colComments)
'''           '         XDetCut(lRow, colSummary) = XDetCut(lRow - 1, colSummary)
'''           '     End If
'''
'''            Case Is >= colHardFrom
'''                TdbgDetailedCuttings.Columns(colDCChanged).Value = "1"
'''
'''        End Select
'''    'End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
'''Dim icol As Integer
'''Dim snWidth As Single
'''Dim iLeftCol As Integer
'''Dim iSplit As Integer
'''
'''Dim iColHdr As Integer
'''Dim iColStart As Integer, iColEnd As Integer
'''
'''    iSplit = 1
'''    iColHdr = -1
'''
'''
'''    Select Case ColIndex
'''
'''        Case colHoleID To colLithologyPC
'''            iSplit = 0
'''            iColHdr = colHdrLithology: iColStart = colHoleID: iColEnd = colLithologyPC
'''
'''        Case colHardFrom To colHardTo
'''            iColHdr = colHdrHard: iColStart = colHardFrom: iColEnd = colHardTo
'''
'''        Case colBreakFrom To colBreakTo
'''            iColHdr = colHdrBreak: iColStart = colBreakFrom: iColEnd = colBreakTo
'''
'''        Case colCarbClayPC To colCarbSandPC
'''            iColHdr = colHdrCarb: iColStart = colCarbClayPC: iColEnd = colCarbSandPC
'''
'''        Case colSilicicClayPC To colSilicicSandPC
'''            iColHdr = colHdrSilicic: iColStart = colSilicicClayPC: iColEnd = colSilicicSandPC
'''
'''        Case colGS_vf_PC To colGS_p_PC
'''            iColHdr = colHdrGrnSize: iColStart = colGS_vf_PC: iColEnd = colGS_p_PC
'''
'''        Case colSortingFrom To colSortingTo
'''            iColHdr = colHdrSort: iColStart = colSortingFrom: iColEnd = colSortingTo
'''
'''        Case colRoundnessFrom To colRoundnessTo
'''            iColHdr = colHdrRound: iColStart = colRoundnessFrom: iColEnd = colRoundnessTo
'''
'''        Case colSphericityFrom To colSphericityTo
'''            iColHdr = colHdrSphere: iColStart = colSphericityFrom: iColEnd = colSphericityTo
'''
'''        Case colGrainSurfaceFrom To colGrainSurfaceTo
'''            iColHdr = colHdrGrnSurf: iColStart = colGrainSurfaceFrom: iColEnd = colGrainSurfaceTo
'''
'''        Case colCrystalShapeFrom To colCrystalShapeTo
'''            iColHdr = colHdrCrystal: iColStart = colCrystalShapeFrom: iColEnd = colCrystalShapeTo
'''
'''        Case colCement1Type To colCement1Strength
'''            iColHdr = colHdrCement1: iColStart = colCement1Type: iColEnd = colCement1Strength
'''
'''        Case colCement2Type To colCement2Strength
'''            iColHdr = colHdrCement2: iColStart = colCement2Type: iColEnd = colCement2Strength
'''
'''        Case colPyritePC To colPyriteOccurance
'''            iColHdr = colHdrPyrite: iColStart = colPyritePC: iColEnd = colPyriteOccurance
'''
'''        Case colGlaucPC To colGlaucOccurance
'''            iColHdr = colHdrGlauc: iColStart = colGlaucPC: iColEnd = colGlaucOccurance
'''
'''        Case colMicaPC To colMicaOccurance
'''            iColHdr = colHdrMica: iColStart = colMicaPC: iColEnd = colMicaOccurance
'''
'''        Case colCarbonaceousPC To colCarbonaceousOccurance
'''            iColHdr = colHdrCarbonaceous: iColStart = colCarbonaceousPC: iColEnd = colCarbonaceousOccurance
'''
'''        Case colLithicsPC To colLithicsOccurance
'''            iColHdr = colHdrLithic: iColStart = colLithicsPC: iColEnd = colLithicsOccurance
'''
'''        Case colFossil1Type To colFossil1PC
'''            iColHdr = colHdrFossil1: iColStart = colFossil1Type: iColEnd = colFossil1PC
'''
'''        Case colFossil2Type To colFossil2PC
'''            iColHdr = colHdrFossil2: iColStart = colFossil2Type: iColEnd = colFossil2PC
'''
'''        Case colFossil3Type To colFossil3PC
'''            iColHdr = colHdrFossil3: iColStart = colFossil3Type: iColEnd = colFossil3PC
'''
'''        Case colPorosity1Type To colPorosity1PC
'''            iColHdr = colHdrPorosity1: iColStart = colPorosity1Type: iColEnd = colPorosity1PC
'''
'''        Case colPorosity2Type To colPorosity2PC
'''            iColHdr = colHdrPorosity2: iColStart = colPorosity2Type: iColEnd = colPorosity2PC
'''    End Select
'''
'''
'''    With TdbgDetailedCuttings
'''
'''        If iColHdr <> -1 Then
'''            iLeftCol = .Splits(iSplit).LeftCol
'''            snWidth = 0
'''            For icol = iColStart To iColEnd
'''                If iLeftCol <= icol And (.Splits(iSplit).Columns(icol).Visible = True) Then
'''                    snWidth = snWidth + .Splits(iSplit).Columns(icol).Width
'''                End If
'''            Next
'''            grdHead.Splits(iSplit).Columns(iColHdr).Width = snWidth
'''        End If
'''
'''    End With    'TdbgDetailedCuttings
'''
'''End Sub
'''
'''Private Sub TdbgDetailedCuttings_Error(ByVal DataError As Integer, response As Integer)
'''    response = 0
'''    'MsgBox "Error from True DBGrid: " & TdbgDetailedCuttings.ErrorText
'''
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_LeftColChange(ByVal SplitIndex As Integer)
'''Dim icol As Integer
'''Dim snWidth As Single
'''Dim iLeftCol As Integer
'''
'''
'''    If SplitIndex = 0 Then
'''        With TdbgDetailedCuttings
'''            iLeftCol = .Splits(SplitIndex).LeftCol
'''            If iLeftCol <= colLithologyPC Then
'''                snWidth = 0
'''                For icol = colHoleID To colLithologyPC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrLithology).Width = snWidth
'''            End If
'''        End With
'''    End If
'''
'''    If SplitIndex = 1 Then
'''        With TdbgDetailedCuttings
'''
'''            iLeftCol = .Splits(SplitIndex).LeftCol
'''
'''            If iLeftCol <= colHardTo Then
'''                snWidth = 0
'''                For icol = colHardFrom To colHardTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrHard).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colBreakTo Then
'''                snWidth = 0
'''                For icol = colBreakFrom To colBreakTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrBreak).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colCarbSandPC Then
'''                snWidth = 0
'''                For icol = colCarbClayPC To colCarbSandPC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrCarb).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colSilicicSandPC Then
'''                snWidth = 0
'''                For icol = colSilicicClayPC To colSilicicSandPC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrSilicic).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colGS_p_PC Then
'''                snWidth = 0
'''                For icol = colGS_vf_PC To colGS_p_PC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrGrnSize).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colSortingTo Then
'''                snWidth = 0
'''                For icol = colSortingFrom To colSortingTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrSort).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colRoundnessTo Then
'''                snWidth = 0
'''                For icol = colRoundnessFrom To colRoundnessTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrRound).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colSphericityTo Then
'''                snWidth = 0
'''                For icol = colSphericityFrom To colSphericityTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrSphere).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colGrainSurfaceTo Then
'''                snWidth = 0
'''                For icol = colGrainSurfaceFrom To colGrainSurfaceTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrGrnSurf).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colCrystalShapeTo Then
'''                snWidth = 0
'''                For icol = colCrystalShapeFrom To colCrystalShapeTo
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrCrystal).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colCement1Strength Then
'''                snWidth = 0
'''                For icol = colCement1Type To colCement1Strength
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrCement1).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colCement2Strength Then
'''                snWidth = 0
'''                For icol = colCement2Type To colCement2Strength
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrCement2).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colPyriteOccurance Then
'''                snWidth = 0
'''                For icol = colPyritePC To colPyriteOccurance
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrPyrite).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colGlaucOccurance Then
'''                snWidth = 0
'''                For icol = colGlaucPC To colGlaucOccurance
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrGlauc).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colMicaOccurance Then
'''                snWidth = 0
'''                For icol = colMicaPC To colMicaOccurance
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrMica).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colCarbonaceousOccurance Then
'''                snWidth = 0
'''                For icol = colCarbonaceousPC To colCarbonaceousOccurance
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrCarbonaceous).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colLithicsOccurance Then
'''                snWidth = 0
'''                For icol = colLithicsPC To colLithicsOccurance
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrLithic).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colFossil1PC Then
'''                snWidth = 0
'''                For icol = colFossil1Type To colFossil1PC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrFossil1).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colFossil2PC Then
'''                snWidth = 0
'''                For icol = colFossil2Type To colFossil2PC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrFossil2).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colFossil3PC Then
'''                snWidth = 0
'''                For icol = colFossil3Type To colFossil3PC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrFossil3).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colPorosity1PC Then
'''                snWidth = 0
'''                For icol = colPorosity1Type To colPorosity1PC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrPorosity1).Width = snWidth
'''            End If
'''
'''            If iLeftCol <= colPorosity2PC Then
'''                snWidth = 0
'''                For icol = colPorosity2Type To colPorosity2PC
'''                    If iLeftCol <= icol And (.Splits(SplitIndex).Columns(icol).Visible = True) Then
'''                        snWidth = snWidth + .Splits(SplitIndex).Columns(icol).Width
'''                    End If
'''                Next
'''                grdHead.Splits(SplitIndex).Columns(colHdrPorosity2).Width = snWidth
'''            End If
'''
'''            Select Case iLeftCol
'''                Case colHardFrom, colHardTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrHard
'''                    'tbrDetail.Buttons("btnHard").Value = tbrPressed
'''
'''                Case colBreakFrom, colBreakTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrBreak
'''                    'tbrDetail.Buttons("btnBreak").Value = tbrPressed
'''
'''                Case colCarbClayPC, colCarbSiltPC, colCarbSandPC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrCarb
'''                    'tbrDetail.Buttons("btnCarb").Value = tbrPressed
'''
'''                Case colSilicicClayPC, colSilicicSiltPC, colSilicicSandPC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrSilicic
'''                    'tbrDetail.Buttons("btnSilicic").Value = tbrPressed
'''
'''                Case colGS_vf_PC, colGS_f_PC, colGS_m_PC, colGS_c_PC, colGS_vc_PC, colGS_g_PC, colGS_p_PC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrGrnSize
'''                    'tbrDetail.Buttons("btnGrainSize").Value = tbrPressed
'''
'''                Case colSortingFrom, colSortingTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrSort
'''                    'tbrDetail.Buttons("btnSort").Value = tbrPressed
'''
'''                Case colRoundnessFrom, colRoundnessTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrRound
'''                    'tbrDetail.Buttons("btnRound").Value = tbrPressed
'''
'''                Case colSphericityFrom, colSphericityTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrSphere
'''                    'tbrDetail.Buttons("btnSphericity").Value = tbrPressed
'''
'''                Case colGrainSurfaceFrom, colGrainSurfaceTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrGrnSurf
'''                    'tbrDetail.Buttons("btnGrainSurf").Value = tbrPressed
'''
'''                Case colCrystalShapeFrom, colCrystalShapeTo
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrCrystal
'''                    'tbrDetail.Buttons("btnCrystal").Value = tbrPressed
'''
'''                Case colCement1Type, colCement1PC, colCement1Strength
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrCement1
'''                    'tbrDetail.Buttons("btnCement").Value = tbrPressed
'''
'''                Case colCement2Type, colCement2PC, colCement2Strength
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrCement2
'''                    'tbrDetail.Buttons("btnCement").Value = tbrPressed
'''
'''                Case colPyritePC, colPyriteOccurance
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrPyrite
'''                    'tbrDetail.Buttons("btnPyrite").Value = tbrPressed
'''
'''                Case colGlaucPC, colGlaucOccurance
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrGlauc
'''                    'tbrDetail.Buttons("btnGlauc").Value = tbrPressed
'''
'''                Case colMicaPC, colMicaOccurance
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrMica
'''                    'tbrDetail.Buttons("btnMica").Value = tbrPressed
'''
'''                Case colCarbonaceousPC, colCarbonaceousOccurance
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrCarbonaceous
'''                    'tbrDetail.Buttons("btnCarb2").Value = tbrPressed
'''
'''                Case colLithicsPC, colLithicsOccurance
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrLithic
'''                    'tbrDetail.Buttons("btnLithic").Value = tbrPressed
'''
'''                Case colFossil1Type, colFossil1PC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrFossil1
'''                    'tbrDetail.Buttons("btnFossil").Value = tbrPressed
'''
'''                Case colFossil2Type, colFossil2PC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrFossil2
'''                    'tbrDetail.Buttons("btnFossil").Value = tbrPressed
'''
'''                Case colFossil3Type, colFossil3PC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrFossil3
'''                    'tbrDetail.Buttons("btnFossil").Value = tbrPressed
'''
'''                Case colPorosity1Type, colPorosity1PC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrPorosity1
'''                    'tbrDetail.Buttons("btnPorosity").Value = tbrPressed
'''
'''                Case colPorosity2Type, colPorosity2PC
'''                    grdHead.Splits(SplitIndex).LeftCol = colHdrPorosity2
'''                    'tbrDetail.Buttons("btnPorosity").Value = tbrPressed
'''            End Select
'''
'''        End With
'''    End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_LostFocus()
''''Exit Sub
'''    'MsgBox "TdbgDetailedCuttings_LostFocus()"
'''    If TdbgDetailedCuttings.DataChanged Then
'''        TdbgDetailedCuttings.Update
'''    End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'''Dim vVar As Variant
'''Dim lRow As Long
'''
'''    'If TdbgDetailedCuttings.Bookmark <> LastRow Then
'''    '    txtDescription = TdbgDetailedCuttings.Columns(59)
'''    'End If
'''    If TdbgDetailedCuttings.AddNewMode <> dbgAddNewPending Then
'''        lRow = TdbgDetailedCuttings.Bookmark
'''        If lRow <> LastRow Then
'''
'''            'If XDetCut(LastRow, colCLChanged) <> 1 Then
'''            TdbgDetailedCuttings.Bookmark = LastRow
'''            vVar = TdbgDetailedCuttings.Columns(colCLChanged)
'''            If CStr(vVar) = "1" Then
'''            'If TdbgDetailedCuttings.Columns(colCLChanged) <> 1 Then
'''                vVar = XDetCut(LastRow, colLithology)
'''                If vVar = "" Or IsNullEmpty(vVar) Then
'''                    MsgBox "Lithology cannot be left blank.", vbExclamation
'''                    TdbgDetailedCuttings.Bookmark = LastRow
'''                    TdbgDetailedCuttings.Split = 0
'''                    TdbgDetailedCuttings.Col = colLithology
'''                    'TdbgDetailedCuttings.row = 1
'''                    TdbgDetailedCuttings.SetFocus
'''                    Exit Sub
'''                End If
'''            End If
'''            TdbgDetailedCuttings.Bookmark = lRow
'''        End If
'''    End If
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_SelChange(Cancel As Integer)
'''    TdbgDetailedCuttings.SetFocus
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
'''    MsgBox Me.Name & ".TdbgDetailedCuttings_UnboundAddData"
'''End Sub
'''
'''
'''' UnboundDeleteRow is fired when the user deletes an
'''' existing row in the Unbound grid.  This event alerts
'''' the user that the program must delete the row
'''' specified by the Bookmark parameter from the dataset.
'''' Here, an auxiliary function (DeleteRow) is used to do
'''' this.
'''Private Sub TdbgDetailedCuttings_UnboundDeleteRow(Bookmark As Variant)
''''    If Not DeleteRow(Bookmark) Then Bookmark = Null
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
'''Dim ColIndex As Integer, j As Integer
'''Dim RowsFetched As Integer, i As Long
'''Dim NewPosition As Long, Bookmark As Variant
'''
'''    On Error GoTo err_handler
'''
'''    RowsFetched = 0
'''
'''    For i = 0 To RowBuf.RowCount - 1
'''        'Get the bookmark of the next available row
'''        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
'''
'''        'If the next row is BOF or EOF, then stop fetching
'''        'and return any rows fetched up to this point.
'''        If IsNull(Bookmark) Then Exit For
'''
'''        'Place the record data into the row buffer
'''        For j = 0 To RowBuf.ColumnCount - 1
'''            ColIndex = RowBuf.ColumnIndex(i, j)
'''            RowBuf.Value(i, j) = GetUserData(Bookmark, ColIndex)
'''        Next j
'''
'''        'Set the bookmark for the row
'''        RowBuf.Bookmark(i) = Bookmark
'''
'''        'Increment the count of fetched rows
'''        RowsFetched = RowsFetched + 1
'''    Next i
'''
'''    'Tell the grid how many rows were fetched
'''    RowBuf.RowCount = RowsFetched
'''
'''    'Set the approximate scroll bar position. Only
'''    'nonnegative values of IndexFromBookmark() are valid.
'''    NewPosition = IndexFromBookmark(StartLocation, OffSet)
'''    If NewPosition >= 0 Then
'''        ApproximatePosition = NewPosition
'''    End If
'''    TdbgDetailedCuttings.ApproxCount = MaxRow
'''
'''exit_sub:
'''  Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".TdbgDetailedCuttings_UnboundReadDataEx"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''
'''End Sub
'''
'''
'''Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
'''Dim Index As Long
'''Dim bm As Variant
'''
'''    On Error GoTo err_handler
'''
'''    'Figure out which recordset row the bookmark refers to
'''    Index = IndexFromBookmark(Bookmark, 0)
'''
'''    If Index < abs_Start Or Index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
'''        ' Cell position is invalid, so just return null to
'''        ' indicate failure
'''        GetUserData = Null
'''    Else
'''        On Error Resume Next
'''        bm = rsDetCut.Bookmark
'''        On Error GoTo err_handler
'''
'''        rsDetCut.AbsolutePosition = Index
'''
'''        Select Case Col
'''            Case colHoleID:             GetUserData = rsDetCut![HoleId]
'''            Case colIntervalTopDepth:   GetUserData = rsDetCut!Interval_Top_Depth
'''            Case colIntBottomDepth: GetUserData = rsDetCut!Interval_Bottom_Depth
'''            Case colLithologyQualifier: GetUserData = rsDetCut!Lithology_Qualifier
'''            Case colLithology:          GetUserData = rsDetCut![Lithology]
'''            Case colLithologyPC:        GetUserData = rsDetCut!Lithology_PC
'''
'''            Case colDCAuto:
'''                If IsNull(rsDetCut![DCAuto]) Then
'''                    GetUserData = CreateGUID
'''                Else
'''                    GetUserData = rsDetCut![DCAuto]
'''                End If
'''
'''            Case colHardFrom:           GetUserData = rsDetCut![hardness_from]
'''            Case colHardTo:             GetUserData = rsDetCut![hardness_to]
'''            'Case colBreakFrom:          GetUserData = rsDetCut![break_from]
'''            'Case colBreakTo:            GetUserData = rsDetCut![break_to]
'''
'''            'Case colCarbClayPC:         GetUserData = rsDetCut![carb_clay_pc]
'''            'Case colCarbSiltPC:         GetUserData = rsDetCut![carb_silt_pc]
'''            'Case colCarbSandPC:         GetUserData = rsDetCut![carb_sand_pc]
'''            'Case colSilicicClayPC:      GetUserData = rsDetCut![silicic_clay_pc]
'''            'Case colSilicicSiltPC:      GetUserData = rsDetCut![silicic_silt_pc]
'''            'Case colSilicicSandPC:      GetUserData = rsDetCut![silicic_sand_pc]
'''            'Case colGS_vf_PC:           GetUserData = rsDetCut![gs_vf_pc]
'''            'Case colGS_f_PC:            GetUserData = rsDetCut![gs_f_pc]
'''            'Case colGS_m_PC:            GetUserData = rsDetCut![gs_m_pc]
'''            'Case colGS_c_PC:            GetUserData = rsDetCut![gs_c_pc]
'''            'Case colGS_vc_PC:           GetUserData = rsDetCut![gs_vc_pc]
'''            'Case colGS_g_PC:            GetUserData = rsDetCut![gs_g_pc]
'''            'Case colGS_p_PC:            GetUserData = rsDetCut![gs_p_pc]
'''            'Case colSortingFrom:        GetUserData = rsDetCut![sorting_from]
'''            'Case colSortingTo:          GetUserData = rsDetCut![sorting_to]
'''            'Case colRoundnessFrom:      GetUserData = rsDetCut![roundness_from]
'''            'Case colRoundnessTo:        GetUserData = rsDetCut![roundness_to]
'''            'Case colSphericityFrom:     GetUserData = rsDetCut![sphericity_from]
'''            'Case colSphericityTo:       GetUserData = rsDetCut![sphericity_to]
'''            'Case colGrainSurfaceFrom:   GetUserData = rsDetCut![grain_surface_from]
'''            'Case colGrainSurfaceTo:     GetUserData = rsDetCut![grain_surface_to]
'''            'Case colCrystalShapeFrom:   GetUserData = rsDetCut![crystal_shape_from]
'''            'Case colCrystalShapeTo:     GetUserData = rsDetCut![crystal_shape_to]
'''            'Case colCement1Type:        GetUserData = rsDetCut![cement_1_type]
'''            'Case colCement1PC:          GetUserData = rsDetCut![cement_1_pc]
'''            'Case colCement1Strength:    GetUserData = rsDetCut![cement_1_strength]
'''            'Case colCement2Type:        GetUserData = rsDetCut![cement_2_type]
'''            'Case colCement2PC:          GetUserData = rsDetCut![cement_2_pc]
'''            'Case colCement2Strength:    GetUserData = rsDetCut![cement_2_strength]
'''            'Case colPyritePC:           GetUserData = rsDetCut![pyrite_pc]
'''            'Case colPyriteOccurance:    GetUserData = rsDetCut![pyrite_occurance]
'''            'Case colGlaucPC:            GetUserData = rsDetCut![glauc_pc]
'''            'Case colGlaucOccurance:     GetUserData = rsDetCut![glauc_occurance]
'''            'Case colMicaPC:             GetUserData = rsDetCut![mica_pc]
'''            'Case colMicaOccurance:      GetUserData = rsDetCut![mica_occurance]
'''            'Case colCarbonaceousPC:     GetUserData = rsDetCut![carbonaceous_pc]
'''            'Case colCarbonaceousOccurance: GetUserData = rsDetCut![carbonaceous_occurance]
'''            'Case colLithicsPC:          GetUserData = rsDetCut![lithics_pc]
'''            'Case colLithicsOccurance:   GetUserData = rsDetCut![lithics_occurance]
'''            'Case colFossil1Type:        GetUserData = rsDetCut![fossil_1_type]
'''            'Case colFossil1PC:          GetUserData = rsDetCut![fossil_1_pc]
'''            'Case colFossil2Type:        GetUserData = rsDetCut![fossil_2_type]
'''            'Case colFossil2PC:          GetUserData = rsDetCut![fossil_2_pc]
'''            'Case colFossil3Type:        GetUserData = rsDetCut![fossil_3_type]
'''            'Case colFossil3PC:          GetUserData = rsDetCut![fossil_3_pc]
'''            'Case colPorosity1Type:      GetUserData = rsDetCut![porosity_1_type]
'''            'Case colPorosity1PC:        GetUserData = rsDetCut![porosity_1_pc]
'''            'Case colPorosity2Type:      GetUserData = rsDetCut![porosity_2_type]
'''            'Case colPorosity2PC:        GetUserData = rsDetCut![porosity_2_pc]
'''            'Case colShows:              GetUserData = rsDetCut![Shows]
'''            'Case colRemarks:            GetUserData = rsDetCut![remarks]
'''
'''            Case Else
'''              'this should not have happened!
'''        End Select
'''
'''        On Error Resume Next
'''        rsDetCut.Bookmark = bm
'''
'''    End If
'''
'''exit_function:
'''    Exit Function
'''
'''err_handler:
'''    ThisModule = Me.Name & ".GetUserData"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume Next
'''
'''End Function
'''
'''
'''Public Sub Initialise(bEdit As Boolean, bShows As Boolean)
'''    ' bEdit = TRUE ;    Allow cuttings/liths to be edited
'''    ' bEdit = FALSE;    Don't allow cuttings/liths to be edited
'''    '                   (when adding to reports, for instance)
'''    ' bShows = TRUE if being called by the ShowsAE form.
'''
''' Dim sSQL As String
'''
''' Dim iWidth As Integer
''' Dim i As Integer
''' Dim icount As Integer
''' Dim sTopDepth As String, sBottomDepth As String
'''Dim sMsg As String
'''Dim X As Long
'''
'''
'''    On Error GoTo err_handler
'''
''' '  initialise tdbgrid settings
'''    MaxRow = 0
'''    MaxCol = 61
'''
'''  ' Set Cuttings Frame properties
''''z    frameCuttings.Caption = "Cuttings Lithology"
'''
'''    If bEdit Then
''''z        frameCuttings.ForeColor = &H12&
'''    '   sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
'''    '     & "WHERE [Well Sequence]=" & Str$(WellID) _
'''    '     & " ORDER BY Interval_Top_Depth"
''''z        rs_Cuttings.Filter = ""
'''
'''    Else                            'bEdit false
'''        If Not bShows Then          'bshows false
''''z            frameCuttings.ForeColor = &HFF&
''''z            sTopDepth = Str(frmIntervalAE.txtInt(1).Text)
''''z            sBottomDepth = Str(frmIntervalAE.txtInt(2).Text)
''''z           'sSql = "SELECT Cuttings_Description_Header_Table.* " _
''''z           '         & " From Cuttings_Description_Header_Table" _
''''z           '         & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ") AND " _
''''z           '         & " ((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ") AND " _
''''z           '         & " ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & "))" _
''''z           '         & " ORDER BY Cuttings_Description_Header_Table.Interval_Top_Depth," _
''''z           '         & " Cuttings_Description_Header_Table.Interval_Bottom_Depth"
''''z           'sOldSql = sSql
''''z           'Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
''''z           'On Error Resume Next
''''z           'rs_Cuttings.MoveLast
''''z
''''z            rs_Cuttings.Filter = "Cuttings_Description_Header_Table.Interval_Top_Depth >= " _
''''z              & sTopDepth & " AND Cuttings_Description_Header_Table.Interval_Bottom_Depth <= " _
''''z              & sBottomDepth
''''z
''''z
''''z           'On Error GoTo err_handler
''''z            If rs_Cuttings.RecordCount = 0 Then
''''z                sMsg = MsgBox("No records between " & frmIntervalAE.txtInt(1).Text & _
''''z                        " and " & frmIntervalAE.txtInt(2).Text & (Chr(13) & Chr(10)) _
''''z                        & " Use All Records and continue? ", vbInformation + vbYesNo, "No Data")
''''z                If vbYes Then
''''z                  ' sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
''''z                   '         & "WHERE [Well Sequence]=" & Str$(WellID) _
''''z                   '         & " ORDER BY Interval_Top_Depth"
''''z                   ' Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
''''z                   rs_Cuttings.Filter = ""
''''z                Else
''''z                    Exit Sub
''''z                End If
''''z            End If
''''z          ' Debug.Print sSQL
'''            'X = rsDetCut.RecordCount
''''z
'''        Else                    'bshows = true
''''z            frameCuttings.ForeColor = &HFF&
''''z            bShows = True
''''z            sTopDepth = frmShowsAE.txtTopDepth.Text
''''z            sBottomDepth = frmShowsAE.txtBottomDepth.Text
''''z          ' sSql = "SELECT Cuttings_Description_Header_Table.* " _
''''z          '         & "From Cuttings_Description_Header_Table" _
''''z          '         & "WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ") AND " _
''''z          '         & "((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ") AND " _
''''z          '         & "((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & "))" _
''''z          '         & "ORDER BY Cuttings_Description_Header_Table.Interval_Top_Depth," _
''''z          '         & "Cuttings_Description_Header_Table.Interval_Bottom_Depth"
''''z          ' sOldSql = sSql
''''z            rs_Cuttings.Filter = "Cuttings_Description_Header_Table.Interval_Top_Depth >= " _
''''z              & sTopDepth & " AND Cuttings_Description_Header_Table.Interval_Bottom_Depth <= " _
''''z              & sBottomDepth
''''z            sOldSql = rs_Cuttings.Filter
'''         '  Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
'''         '  On Error Resume Next
'''         '  rs_Cuttings.MoveLast
'''         '  On Error GoTo err_handler
'''            If rsDetCut.RecordCount = 0 Then
'''                sMsg = MsgBox("No records between " & sTopDepth & _
'''                        " and " & sBottomDepth & vbCrLf _
'''                        & " Use All Records and continue? ", vbInformation + vbYesNo, "No Data")
'''                If vbYes Then
'''                   ' sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
'''                   '         & "WHERE [Well Sequence]=" & Str$(WellID) _
'''                   '         & " ORDER BY Interval_Top_Depth"
'''                   ' sOldSql = sSql
'''                   ' Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
'''                   rsDetCut.Filter = ""
'''                Else
'''                    Exit Sub
'''                End If
'''            End If
'''
'''        End If
'''
'''    End If
'''
''' '  On Error Resume Next
''' '  rs_Cuttings.MoveLast
''' '  On Error GoTo err_handler
'''    MaxRow = rsDetCut.RecordCount
'''    TdbgDetailedCuttings.Rebind
'''    If MaxRow > 0 Then
'''        rsDetCut.MoveLast
'''        'Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").Value
'''        TdbgDetailedCuttings.Bookmark = MakeBookmark(rsDetCut.AbsolutePosition)
'''    End If
'''
'''
'''    If rsDetCut.RecordCount = 0 And bShows Then
'''        i = MsgBox("No Data for Selected Interval.", vbOKOnly + vbInformation, "No Data")
'''        Exit Sub
'''    End If
'''
'''    If (rsDetCut.RecordCount = 0) Then
'''        bFirstTime = True
'''    Else
'''        ' Move to deepest cutting
'''        ' rs_Cuttings.MoveLast
'''        icount = rsDetCut.RecordCount
''''z        If bEdit Or bShows Then
''''z            frameCuttings.Caption = "Cuttings Lithology - " & iCount & " Record(s)"
''''z        Else
''''z            frameCuttings.Caption = "Filtered Cuttings Lithology - " & iCount & " Record(s)"
''''z        End If
'''      ' HighLightCurrentGridRow
'''    End If
''''z    SetupCuttingsButtons
'''
''''z    tabLithology.Tabs = 6
'''
'''   ' dbgCuttings.Rebind
'''   ' dbgCuttings.Refresh
'''
'''    ' Setup all lithology tabs
''''z    For i = 0 To MAXTABS - 1
''''z        cmbLith(i).Clear
''''z        cmbLithQual(i).Clear
''''z        cmbPC(i).Clear
''''z        cmbFluorescencePc(i).Clear                      ' Added By PB on the 23/7/97
''''z        Call SetupLithologyCombo(cmbLith(i))
''''z        Call SetupLithQualCombo(cmbLithQual(i))
''''z
''''z        'cmbPC(i).AddItem "Total"
''''z        Call SetupPCCombo(cmbPC(i))
''''z        Call SetupFluorescencePC(cmbFluorescencePc(i))  ' Added By PB on the 23/7/97
''''z
''''z        ' ** BUGFIX **
''''z        ' Ensure that all tabs aren't invisible
''''z        If i = 0 Then
''''z            tabLithology.TabVisible(0) = True
''''z        Else
''''z            tabLithology.TabVisible(i) = False
''''z        End If
''''z    Next i
'''
''''z    ' Setup the Query frame
''''z    cmbQLith.Clear
''''z    cmbQQual.Clear
''''z    cmbQPC.Clear
''''z    cmbQLith.AddItem ANYLITHTEXT
''''z    cmbQLith.Text = ANYLITHTEXT
''''z
''''z    cmbQQual.AddItem ANYQUALTEXT
''''z    cmbQQual.Text = ANYQUALTEXT
''''z    cmbQPC.Text = "0"
''''z    cmbQpc2.Text = "0"
''''z    Call SetupLithologyCombo(cmbQLith)
''''z    Call SetupLithQualCombo(cmbQQual)
''''z    Call SetupPCCombo(cmbQPC)
''''z    Call SetupPCCombo(cmbQpc2)
''''z    cmbQPCOperator.Clear
''''z    cmbQPCOperator2.Clear
''''z    cmbSelectFlag.Clear
''''z    cmbSelectFlag.AddItem "Yes"
''''z    cmbSelectFlag.AddItem "No"
''''z    cmbSelectFlag.Text = "No"
''''z    cmbQPCOperator.AddItem "greater than"
''''z    cmbQPCOperator.AddItem "equal to"
''''z    cmbQPCOperator.AddItem "less than"
''''z    cmbQPCOperator.Text = "greater than"
''''z    cmbQPCOperator2.AddItem "greater than"
''''z    cmbQPCOperator2.AddItem "equal to"
''''z    cmbQPCOperator2.AddItem "less than"
''''z    cmbQPCOperator2.Text = "greater than"
''''z    txtQTop.Text = "0"
''''z    txtQBottom.Text = ""
''''z    bNewQuery = False
''''z    btnQuery.Enabled = bNewQuery
''''z    Q1 = txtQTop.Text
''''z    Q2 = txtQBottom.Text
''''z    Q3 = cmbQQual.Text
''''z    Q4 = cmbQLith.Text
''''z    Q5 = cmbQPCOperator.Text
''''z    Q6 = cmbQPC.Text
''''z    Q7 = cmbQPCOperator2.Text
''''z    Q8 = cmbQpc2.Text
''''z    Q9 = cmbSelectFlag.Text
'''
''''z    ' Initialise Booleans
''''z    bAllowEditing = bEdit
''''z    bEditTab = False
''''z    bLithologyNeedsValidation = False
''''z    bCurrentlyValidating = False
''''z    bIgnoreRowChange = False
''''z    bIgnoreAutoTextClick = False
''''z    bIgnoreUpdates = False
''''z    bFirstGotFocus = False
''''z    bForcingAddCutting = False
'''
''''z    AddTabDisableControls (False)
''''z    btnClearFlags.Enabled = True
''''z    If Not bEdit Then
''''z        btnAutoAdd.Visible = True
''''z        btnViewAbbs.Visible = False
''''z    Else
''''z        btnAutoAdd.Visible = False
''''z        btnViewAbbs.Visible = True
''''z    End If
'''
''''z    rsLitho_Dictionary.Close
''''z    Set rsLitho_Dictionary = Nothing
'''
'''
''''z    UpdateLithologies
''''z
''''z    frmMorning.sReportText = ""
'''
'''exit_sub:
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".Initialise"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''
'''End Sub
'''
'''
'''
'''Private Sub SetupLithQualCombo()
'''Dim cItem As ValueItem
'''
'''    On Error GoTo err_handler
'''
'''    'Filter on litho qualifiers
'''    rsLitho_Dictionary.Filter = "Litho_Type_Id = " & dictRockModifier
'''
'''    Set cItem = New TrueDBGrid80.ValueItem
'''    TdbgDetailedCuttings.Columns(colLithologyQualifier).ValueItems.Translate = True
'''
'''    With TdbgDetailedCuttings.Columns(colLithologyQualifier).ValueItems
'''
'''        .Clear
'''        Do While Not rsLitho_Dictionary.EOF
'''            cItem.Value = rsLitho_Dictionary!Litho_ID
'''            cItem.DisplayValue = IIf(Not bAbbreviate, rsLitho_Dictionary!Long_Desc, rsLitho_Dictionary!Short_Desc)
'''            .Add cItem
'''            rsLitho_Dictionary.MoveNext
'''        Loop
'''    End With
'''
'''
'''exit_sub:
'''    If Not (cItem Is Nothing) Then
'''        Set cItem = Nothing
'''    End If
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".SetupLithQualCombo"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
'''
'''
'''Private Sub SetupLithologyCombo()
'''Dim cItem As ValueItem
'''
'''    On Error GoTo err_handler
'''
'''    'Filter on lithology - Rock Type
'''    rsLitho_Dictionary.Filter = "Litho_Type_Id = " & dictRockType
'''
'''    Set cItem = New TrueDBGrid80.ValueItem
'''    TdbgDetailedCuttings.Columns(colLithology).ValueItems.Translate = True
'''
'''    With TdbgDetailedCuttings.Columns(colLithology).ValueItems
'''
'''        .Clear
'''        Do While Not rsLitho_Dictionary.EOF
'''            cItem.Value = rsLitho_Dictionary!Litho_ID
'''            cItem.DisplayValue = IIf(Not bAbbreviate, rsLitho_Dictionary!Long_Desc, rsLitho_Dictionary!Short_Desc)
'''            .Add cItem
'''            rsLitho_Dictionary.MoveNext
'''        Loop
'''    End With
'''
'''
'''exit_sub:
'''    If Not (cItem Is Nothing) Then
'''        Set cItem = Nothing
'''    End If
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".SetupLithologyCombo"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
'''
'''
'''Private Sub SetupHardnessFromToCombo()
'''Dim cItem As ValueItem
'''Dim viFrom As TrueDBGrid80.ValueItems
'''Dim viTo As TrueDBGrid80.ValueItems
'''
'''    On Error GoTo err_handler
'''
'''    'Filter on hardness (induration)
'''    rsLitho_Dictionary.Filter = "Litho_Type_Id = " & dictInduration
'''
'''    Set cItem = New TrueDBGrid80.ValueItem
'''
'''    Set viFrom = TdbgDetailedCuttings.Columns(colHardFrom).ValueItems
'''    Set viTo = TdbgDetailedCuttings.Columns(colHardTo).ValueItems
'''
'''    With viFrom
'''        .Presentation = dbgComboBox
'''        .Translate = True
'''        .Clear
'''    End With
'''
'''    With viTo
'''        .Presentation = dbgComboBox
'''        .Translate = True
'''        .Clear
'''    End With
'''
'''    Do While Not rsLitho_Dictionary.EOF
'''        cItem.Value = rsLitho_Dictionary!Litho_ID
'''        cItem.DisplayValue = IIf(Not bAbbreviate, rsLitho_Dictionary!Long_Desc, rsLitho_Dictionary!Short_Desc)
'''        viFrom.Add cItem
'''        viTo.Add cItem
'''        rsLitho_Dictionary.MoveNext
'''    Loop
'''
'''exit_sub:
'''    If Not (cItem Is Nothing) Then
'''        Set cItem = Nothing
'''    End If
'''    If Not (viFrom Is Nothing) Then
'''        Set viFrom = Nothing
'''    End If
'''    If Not (viTo Is Nothing) Then
'''        Set viTo = Nothing
'''    End If
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".SetupHardnessFromToCombo"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
'''
'''
'''
'''Private Sub SetupGridDataCombo(ByVal DictFilter As DictionaryType, ByVal nColumn1 As DetailLithoColumn, Optional nColumn2 As Variant, Optional nColumn3 As Variant)
'''Dim cItem As ValueItem
'''Dim viColumn1 As TrueDBGrid80.ValueItems
'''Dim viColumn2 As TrueDBGrid80.ValueItems
'''Dim viColumn3 As TrueDBGrid80.ValueItems
'''Dim snColWidth As Single
'''Dim iSplit As Integer
'''
'''    On Error GoTo err_handler
'''
'''    iSplit = IIf((nColumn1 <= colLithologyPC), 0, 1)
'''
'''    'Filter on Cement Strength (Cementation Degree)
'''    rsLitho_Dictionary.Filter = "Litho_Type_Id = " & DictFilter
'''
'''    Set cItem = New TrueDBGrid80.ValueItem
'''
'''    If chkShortDesc.Value <> vbChecked Then
'''        snColWidth = snWidthListLong
'''    Else
'''        snColWidth = snWidthListShort
'''    End If
'''
'''    TdbgDetailedCuttings.Splits(iSplit).Columns(nColumn1).Width = snColWidth
'''    Set viColumn1 = TdbgDetailedCuttings.Columns(nColumn1).ValueItems
'''    With viColumn1
'''        .Presentation = dbgComboBox
'''        .Translate = True
'''        .Clear
'''    End With
'''
'''    If Not IsMissing(nColumn2) Then
'''        TdbgDetailedCuttings.Splits(iSplit).Columns(nColumn2).Width = snColWidth
'''        Set viColumn2 = TdbgDetailedCuttings.Columns(nColumn2).ValueItems
'''        With viColumn2
'''            .Presentation = dbgComboBox
'''            .Translate = True
'''            .Clear
'''        End With
'''    End If
'''
'''    If Not IsMissing(nColumn3) Then
'''        TdbgDetailedCuttings.Splits(iSplit).Columns(nColumn3).Width = snColWidth
'''        Set viColumn3 = TdbgDetailedCuttings.Columns(nColumn3).ValueItems
'''        With viColumn3
'''            .Presentation = dbgComboBox
'''            .Translate = True
'''            .Clear
'''        End With
'''    End If
'''
'''    Do While Not rsLitho_Dictionary.EOF
'''        cItem.Value = rsLitho_Dictionary!Litho_ID
'''        cItem.DisplayValue = IIf(Not bAbbreviate, rsLitho_Dictionary!Long_Desc, rsLitho_Dictionary!Short_Desc)
'''        viColumn1.Add cItem
'''        If Not (viColumn2 Is Nothing) Then
'''            viColumn2.Add cItem
'''        End If
'''        If Not (viColumn3 Is Nothing) Then
'''            viColumn3.Add cItem
'''        End If
'''        rsLitho_Dictionary.MoveNext
'''    Loop
'''
'''exit_sub:
'''    If Not (cItem Is Nothing) Then
'''        Set cItem = Nothing
'''    End If
'''    If Not (viColumn1 Is Nothing) Then
'''        Set viColumn1 = Nothing
'''    End If
'''    If Not (viColumn2 Is Nothing) Then
'''        Set viColumn2 = Nothing
'''    End If
'''    If Not (viColumn3 Is Nothing) Then
'''        Set viColumn3 = Nothing
'''    End If
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".SetupGridDataCombo"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
'''Dim i As Integer
'''
'''    On Error GoTo err_handler
'''
'''    'Loop over all the columns of the row, storing all values
'''    For i = 0 To RowBuf.ColumnCount - 1
'''        If Not IsNull(RowBuf.Value(0, i)) Then
'''            If Not StoreUserData(WriteLocation, i, _
'''                RowBuf.Value(0, i)) Then
'''                RowBuf.RowCount = 0 'Tell the grid the
'''                                    'update failed, so
'''            End If                  'exit the event.
'''        End If
'''    Next i
'''
'''exit_sub:
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".tdbgSideTrack_UnboundWriteData"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''
'''End Sub
'''
'''
'''' StoreUserData is called from UnboundWriteData to
'''' write the newly changed information in the grid to
'''' the array.  This function is called once for each
'''' field that needs to be stored.  The grid cell that
'''' this function is called to store is referenced in
'''' the same way as in GetUserData.
'''Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
'''Dim Index As Long
'''
'''    MsgBox "StoreUserData"
'''    On Error GoTo err_handler
'''
'''    'Figure out which row the bookmark refers to
'''    Index = IndexFromBookmark(Bookmark, 0)
'''
'''    If Index < abs_Start Or Index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
'''        ' Cell position is invalid, so just return null
'''        ' to indicate failure
'''        StoreUserData = False
'''    Else
'''
'''        rsDetCut.AbsolutePosition = Index
'''        'rsSideTrack.Edit
''''z        datachanged = True
'''        Select Case Col
'''            Case colHoleID
'''                rsDetCut![HoleId] = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colIntervalTopDepth
'''                rsDetCut!Interval_Top_Depth = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colIntBottomDepth
'''                rsDetCut!Interval_Bottom_Depth = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colLithologyQualifier
'''                rsDetCut!Lithology_Qualifier = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colLithology
'''                rsDetCut![Lithology] = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colLithologyPC
'''                rsDetCut!Lithology_PC = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colHardFrom
'''                rsDetCut![hardness_from] = IIf(Len(Userval) = 0, Null, Userval)
'''            Case colHardTo
'''                rsDetCut![hardness_to] = IIf(Len(Userval) = 0, Null, Userval)
'''            Case Else
'''                ' this should not have happened!
'''        End Select
'''
'''        rsDetCut.Update
'''        StoreUserData = True
'''
'''        'If Col = 1 Then
'''        '    SetParentHoleCombo
'''        'End If
'''
'''    End If
'''
'''exit_function:
'''    Exit Function
'''
'''err_handler:
'''    ThisModule = Me.Name & ".StoreUserData"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume Next 'exit_function
'''
'''End Function
'''
'''
'''Private Sub PositionControls()
'''Dim snLeft As Single, snTop As Single, snWidth As Single, snHeight As Single
'''
'''    cmdOK.Move Me.ScaleWidth - cmdOK.Width - (Screen.TwipsPerPixelX * 5), Me.ScaleHeight - cmdOK.Height - (Screen.TwipsPerPixelY * 5)
'''    chkShortDesc.Top = Me.ScaleHeight - chkShortDesc.Height - (Screen.TwipsPerPixelY * 5)
'''
'''    snLeft = Me.ScaleLeft + (Screen.TwipsPerPixelX * 5)
'''    snTop = cmdOK.Top - txtDescription.Height - (Screen.TwipsPerPixelY * 5)
'''    snWidth = Me.ScaleWidth - (Screen.TwipsPerPixelX * 10)
'''    txtDescription.Move snLeft, snTop, snWidth
'''
'''    snTop = cbarDetail.Top + cbarDetail.Height + (Screen.TwipsPerPixelY * 5)
'''    Debug.Print Me.ScaleTop
'''    snLeft = Me.ScaleLeft + (Screen.TwipsPerPixelX * 5)
'''    'snTop = SSTab1.Top
'''    snWidth = Me.ScaleWidth - (Screen.TwipsPerPixelX * 10)
'''    snHeight = txtDescription.Top - snTop - (Screen.TwipsPerPixelX * 10)
'''    SSTab1.Move snLeft, snTop, snWidth, snHeight
'''
'''    snLeft = Screen.TwipsPerPixelX * 5
'''    snTop = SSTab1.TabHeight + (Screen.TwipsPerPixelY * 5)
'''    snWidth = SSTab1.Width - (Screen.TwipsPerPixelX * 10)
'''    snHeight = SSTab1.Height - SSTab1.TabHeight - (Screen.TwipsPerPixelY * 10)
'''    'picDetailCutting.Left = Screen.TwipsPerPixelX * 5
'''    'picDetailCutting.Top = SSTab1.TabHeight + (Screen.TwipsPerPixelY * 5)
'''    'picDetailCutting.Width = SSTab1.Width - (Screen.TwipsPerPixelX * 10)
'''    'picDetailCutting.Height = SSTab1.Height - SSTab1.TabHeight - (Screen.TwipsPerPixelY * 10)
'''    picDetailCutting.Move snLeft, snTop, snWidth, snHeight
'''
'''
'''    snLeft = picDetailCutting.ScaleLeft
'''    snTop = picDetailCutting.ScaleTop
'''    snWidth = picDetailCutting.ScaleWidth
'''    snHeight = grdHead.RowHeight + (Screen.TwipsPerPixelY * 2)
'''    'grdHead.Left = picDetailCutting.ScaleLeft
'''    'grdHead.Top = picDetailCutting.ScaleTop
'''    'grdHead.Width = picDetailCutting.ScaleWidth
'''    'grdHead.Height = grdHead.RowHeight + (Screen.TwipsPerPixelY * 2)
'''    grdHead.Move snLeft, snTop, snWidth, snHeight
'''
'''    snLeft = picDetailCutting.ScaleLeft
'''    snTop = grdHead.Top + grdHead.Height
'''    snWidth = picDetailCutting.ScaleWidth
'''    snHeight = picDetailCutting.ScaleHeight - snTop 'TdbgDetailedCuttings.Top
'''    'TdbgDetailedCuttings.Left = picDetailCutting.ScaleLeft
'''    'TdbgDetailedCuttings.Top = grdHead.Top + grdHead.Height
'''    'TdbgDetailedCuttings.Width = picDetailCutting.ScaleWidth
'''    'TdbgDetailedCuttings.Height = picDetailCutting.ScaleHeight - TdbgDetailedCuttings.Top
'''    TdbgDetailedCuttings.Move snLeft, snTop, snWidth, snHeight
'''End Sub
'''
'''
'''Private Sub TdbgDetailedCuttings_Validate(Cancel As Boolean)
'''Dim lRow As Long
'''Dim vVar As Variant
''''    MsgBox "Validate"
''''    Exit Sub
''''    DoEvents
'''
''''    lRow = TdbgDetailedCuttings.Bookmark
'''
'''    'If ColIndex >= colCLAuto And ColIndex <= colLithologyPC Then
'''        vVar = TdbgDetailedCuttings.Columns(colCLChanged) '.Value = "1"
'''        If CStr(vVar) = "1" Then
'''        'If TdbgDetailedCuttings.AddNewMode = dbgAddNewPending Then
'''
'''            'If XDetCut(lRow, colCLChanged) <> 1 Then
'''                vVar = TdbgDetailedCuttings.Columns(colLithology)
'''                If vVar = "" Or IsNullEmpty(vVar) Then
'''                    MsgBox "Lithology cannot be left blank.", vbExclamation
'''                    'TdbgDetailedCuttings.Bookmark = lRow
'''                    TdbgDetailedCuttings.Split = 0
'''                    TdbgDetailedCuttings.Col = colLithology
'''                    'TdbgDetailedCuttings.row = 1
'''                    TdbgDetailedCuttings.SetFocus
'''                    Cancel = True
'''                    Exit Sub
'''                End If
'''            'End If
'''        End If
'''
''''            vVar = TdbgDetailedCuttings.Columns(colCDAuto).Value
''''            If vVar = "" Or IsNullEmpty(vVar) Then  'Cuttings Description
''''                lRow = XDetCut.UpperBound(1)
''''                TdbgDetailedCuttings.Columns(colCDAuto) = XDetCut(lRow, colCDAuto)
''''                TdbgDetailedCuttings.Columns(colHoleID) = XDetCut(lRow, colHoleID)
''''                'If vHoleID = "" Or IsNullEmpty(vHoleID) Then
''''                '    vHoleID = HoleId    'Use current Hole ID
''''                'End If
''''
''''                TdbgDetailedCuttings.Columns(colDate) = XDetCut(lRow, colDate)
''''                TdbgDetailedCuttings.Columns(colInterval) = XDetCut(lRow, colInterval)
''''                TdbgDetailedCuttings.Columns(colIntTopDepth) = XDetCut(lRow, colIntTopDepth)
''''                TdbgDetailedCuttings.Columns(colIntBottomDepth) = XDetCut(lRow, colIntBottomDepth)
''''                TdbgDetailedCuttings.Columns(colCalcimetryCa) = XDetCut(lRow, colCalcimetryCa)
''''                TdbgDetailedCuttings.Columns(colCalcimetryMg) = XDetCut(lRow, colCalcimetryMg)
''''                TdbgDetailedCuttings.Columns(colQFT) = XDetCut(lRow, colQFT)
''''                TdbgDetailedCuttings.Columns(colComments) = XDetCut(lRow, colComments)
''''                TdbgDetailedCuttings.Columns(colSummary) = XDetCut(lRow, colSummary)
''''            End If
''''        'End If
''''    'End If
'''End Sub
