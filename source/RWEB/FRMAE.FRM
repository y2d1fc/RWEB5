VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmFormationAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Formation Tops"
   ClientHeight    =   4830
   ClientLeft      =   870
   ClientTop       =   1230
   ClientWidth     =   12570
   ControlBox      =   0   'False
   HelpContextID   =   45
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4830
   ScaleWidth      =   12570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6090
      TabIndex        =   23
      Top             =   4380
      Width           =   1215
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "Add"
      Height          =   375
      Left            =   4770
      TabIndex        =   22
      Top             =   4380
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Formation Tops Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   12315
      Begin MSComctlLib.Toolbar tbrInterpolateActual 
         Height          =   390
         Left            =   7260
         TabIndex        =   28
         Top             =   1140
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin VB.Frame frmWellSketch 
         Caption         =   "Well Sketch"
         Height          =   870
         Left            =   270
         TabIndex        =   18
         Top             =   3090
         Width           =   4215
         Begin VB.CheckBox chkShowFormationLabel 
            Caption         =   "Show Formation Label"
            Height          =   255
            Left            =   2010
            TabIndex        =   20
            Top             =   360
            Width           =   1965
         End
         Begin VB.CheckBox chkShowDepthLine 
            Caption         =   "Show Depth Line"
            Height          =   255
            Left            =   150
            TabIndex        =   19
            Top             =   360
            Width           =   1665
         End
      End
      Begin VB.CommandButton btnCalculateThickness 
         Caption         =   "Calculate"
         Height          =   375
         Left            =   11160
         TabIndex        =   13
         Top             =   780
         Width           =   1005
      End
      Begin VB.TextBox txtThicknessMD 
         Height          =   315
         Left            =   9840
         MaxLength       =   10
         TabIndex        =   12
         Top             =   810
         Width           =   1215
      End
      Begin VB.TextBox txtThicknessTVT 
         Height          =   315
         Left            =   9840
         MaxLength       =   10
         TabIndex        =   15
         Top             =   1170
         Width           =   1215
      End
      Begin VB.TextBox txtComments 
         Height          =   735
         Left            =   2280
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         Top             =   2310
         Width           =   8775
      End
      Begin VB.TextBox txtPicks 
         Height          =   735
         Left            =   2280
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   16
         Top             =   1530
         Width           =   8775
      End
      Begin VB.TextBox txtActualTVD 
         Height          =   315
         Left            =   6000
         MaxLength       =   10
         TabIndex        =   10
         Top             =   1170
         Width           =   1215
      End
      Begin VB.TextBox txtActualMD 
         Height          =   315
         Left            =   6000
         MaxLength       =   10
         TabIndex        =   8
         Top             =   810
         Width           =   1215
      End
      Begin VB.TextBox txtDepthTVD 
         Height          =   315
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1170
         Width           =   1215
      End
      Begin VB.TextBox txtDepthMD 
         Height          =   315
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   4
         Top             =   810
         Width           =   1215
      End
      Begin TrueDBGrid80.TDBGrid dbFormation 
         Height          =   315
         Left            =   2280
         TabIndex        =   25
         Top             =   450
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   17
         Columns(0)._MaxComboItems=   10
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).AllowSizing=   -1  'True
         Splits(0).Size  =   463
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
         Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         TabAcrossSplits =   -1  'True
         TabAction       =   1
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
         _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
         _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
         _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
         _StyleDefs(36)  =   "Named:id=29:Normal"
         _StyleDefs(37)  =   ":id=29,.parent=0"
         _StyleDefs(38)  =   "Named:id=30:Heading"
         _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(40)  =   ":id=30,.wraptext=-1"
         _StyleDefs(41)  =   "Named:id=31:Footing"
         _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(43)  =   "Named:id=32:Selected"
         _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(45)  =   "Named:id=33:Caption"
         _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(47)  =   "Named:id=34:HighlightRow"
         _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(49)  =   "Named:id=35:EvenRow"
         _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(51)  =   "Named:id=36:OddRow"
         _StyleDefs(52)  =   ":id=36,.parent=29"
         _StyleDefs(53)  =   "Named:id=309:RecordSelector"
         _StyleDefs(54)  =   ":id=309,.parent=30"
         _StyleDefs(55)  =   "Named:id=316:FilterBar"
         _StyleDefs(56)  =   ":id=316,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid dbBasin 
         Height          =   315
         Left            =   6000
         TabIndex        =   26
         Top             =   450
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   17
         Columns(0)._MaxComboItems=   10
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).AllowSizing=   -1  'True
         Splits(0).Size  =   463
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
         Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         TabAcrossSplits =   -1  'True
         TabAction       =   1
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
         _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
         _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
         _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
         _StyleDefs(36)  =   "Named:id=29:Normal"
         _StyleDefs(37)  =   ":id=29,.parent=0"
         _StyleDefs(38)  =   "Named:id=30:Heading"
         _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(40)  =   ":id=30,.wraptext=-1"
         _StyleDefs(41)  =   "Named:id=31:Footing"
         _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(43)  =   "Named:id=32:Selected"
         _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(45)  =   "Named:id=33:Caption"
         _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(47)  =   "Named:id=34:HighlightRow"
         _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(49)  =   "Named:id=35:EvenRow"
         _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(51)  =   "Named:id=36:OddRow"
         _StyleDefs(52)  =   ":id=36,.parent=29"
         _StyleDefs(53)  =   "Named:id=309:RecordSelector"
         _StyleDefs(54)  =   ":id=309,.parent=30"
         _StyleDefs(55)  =   "Named:id=316:FilterBar"
         _StyleDefs(56)  =   ":id=316,.parent=29"
      End
      Begin MSComctlLib.Toolbar tbrInterpolatePrognosed 
         Height          =   390
         Left            =   3540
         TabIndex        =   29
         Top             =   1140
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin VB.Label lblThicknessMD 
         Alignment       =   1  'Right Justify
         Caption         =   "Thickness (x MD)"
         Height          =   375
         Left            =   7950
         TabIndex        =   11
         Top             =   870
         Width           =   1845
      End
      Begin VB.Label lblThicknessTVT 
         Alignment       =   1  'Right Justify
         Caption         =   "Thickness (x TVT)"
         Height          =   375
         Left            =   7950
         TabIndex        =   14
         Top             =   1230
         Width           =   1845
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Basin"
         Height          =   375
         Left            =   5010
         TabIndex        =   27
         Top             =   510
         Width           =   855
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   195
         Left            =   690
         TabIndex        =   24
         Top             =   2370
         Width           =   1575
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Picks Based On"
         Height          =   375
         Left            =   660
         TabIndex        =   21
         Top             =   1590
         Width           =   1575
      End
      Begin VB.Label lblActualTVD 
         Alignment       =   1  'Right Justify
         Caption         =   "Actual (x TVDRT)"
         Height          =   375
         Left            =   4110
         TabIndex        =   9
         Top             =   1230
         Width           =   1845
      End
      Begin VB.Label lblActualMD 
         Alignment       =   1  'Right Justify
         Caption         =   "Actual (x MDRT)"
         Height          =   375
         Left            =   4110
         TabIndex        =   7
         Top             =   870
         Width           =   1845
      End
      Begin VB.Label lblDepthTVD 
         Alignment       =   1  'Right Justify
         Caption         =   "Depth Prediction (x TVDRT)"
         Height          =   375
         Left            =   30
         TabIndex        =   5
         Top             =   1230
         Width           =   2205
      End
      Begin VB.Label lblDepthMD 
         Alignment       =   1  'Right Justify
         Caption         =   "Depth Prediction (x MDRT)"
         Height          =   375
         Left            =   150
         TabIndex        =   3
         Top             =   870
         Width           =   2085
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Formation Name"
         Height          =   375
         Left            =   720
         TabIndex        =   2
         Top             =   510
         Width           =   1485
      End
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Well :"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   495
   End
End
Attribute VB_Name = "frmFormationAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 45
Option Explicit

'AS-20151116
'- change Pick based on from 50 into 250 chars and change textbox become multilines

' Private
Dim isAdd As Boolean

' Public
' Return value = {OK,CANCEL}
Public Retval As Integer

' Formation information
Public lFormationID As Long
Public lBasinID As Long
Public sDSAuto As String
Public fDepthMD As Variant
Public fDepthTVD As Variant
Public fActualMD As Variant
Public fActualTVD As Variant
Public sPicks As String
Public sComments As String
Public fThicknessMD As Variant
Public fThicknessTVT As Variant
Public bShowFormationLabel As Boolean
Public bShowDepthLine As Boolean

Public lNextSeq As Long
Public lMode As Long       '0-Add, 1-Insert, 2-Edit

Dim rs_frmcbo As ADODB.Recordset

Dim Xformation As XArrayDB
Dim xBasin As XArrayDB


Private Sub LoadFormationsCombo(ByVal ABasinID As Long)
Dim cItem As TrueDBGrid80.ValueItem

    dbFormation.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs_frmcbo.Filter = "BasinID = " & ABasinID
    If Not rs_frmcbo.EOF Then
        Do While Not rs_frmcbo.EOF
            cItem.value = rs_frmcbo.fields("FormationID").value
            If Not IsNull(rs_frmcbo.fields("Formation_Name").value) Then
               cItem.DisplayValue = rs_frmcbo.fields("Formation_Name").value
            End If
            dbFormation.Columns(0).ValueItems.Add cItem
            rs_frmcbo.MoveNext
        Loop
    End If

End Sub


Private Sub CheckFields()
Dim lBackColour As Long


  lBackColour = IIf(lBasinID > 0, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
  
   'dbFormation.BackColor = lBackColour
   If dbFormation.Columns(0).ValueItems.Count = 0 Then
      dbFormation.Enabled = False
      dbFormation.BackColor = NOEDIT_BACKCOLOUR
   Else
      dbFormation.Enabled = True
      dbFormation.BackColor = EDIT_BACKCOLOUR
   End If
  
  txtDepthMD.BackColor = lBackColour
  txtDepthTVD.BackColor = lBackColour
  txtActualMD.BackColor = lBackColour
  txtActualTVD.BackColor = lBackColour
  txtThicknessMD.BackColor = lBackColour
  txtThicknessTVT.BackColor = lBackColour
  txtPicks.BackColor = lBackColour
  txtComments.BackColor = lBackColour
  
  txtDepthMD.Enabled = (lBasinID > 0)
  txtDepthTVD.Enabled = (lBasinID > 0)
  txtActualMD.Enabled = (lBasinID > 0)
  txtActualTVD.Enabled = (lBasinID > 0)
  txtThicknessMD.Enabled = (lBasinID > 0)
  txtThicknessTVT.Enabled = (lBasinID > 0)
  txtPicks.Enabled = (lBasinID > 0)
  txtComments.Enabled = (lBasinID > 0)
  'chkShowFormationLabel.Enabled = (lBasinID > 0)
  chkShowDepthLine.Enabled = (lBasinID > 0)
   
   If chkShowDepthLine.value = vbUnchecked Then
      chkShowFormationLabel.Enabled = False
   Else
      chkShowFormationLabel.Enabled = True
   End If
  
  If chkShowDepthLine.Enabled = False Then
      chkShowFormationLabel.Enabled = False
  End If
  btnAction.Enabled = (lBasinID > 0)
  
   On Error Resume Next '  <-- ignore error for set focus if form not loaded or controls disabled
   
   If (lBasinID > 0) Then
      If dbFormation.Enabled Then
         dbFormation.SetFocus
      Else
         dbBasin.SetFocus
      End If
   Else
      dbBasin.SetFocus
   End If
End Sub


Public Sub InitialiseAdd()
    
    On Error Resume Next
    
  ' We're adding a new Formation
    Retval = ok
    isAdd = True
    btnAction.Caption = "Add"
    frmFormationAddEdit.Caption = "Add Formation"
    
    
   'Display the initial information on the form
    'cboFormation.ListIndex = -1
    'cboBasin.ListIndex = 0
    txtDepthMD.Text = ""
    txtDepthTVD.Text = ""
    txtActualMD.Text = ""
    txtActualTVD.Text = ""
    txtThicknessMD.Text = ""
    txtThicknessTVT.Text = ""
    txtPicks.Text = ""
    txtComments.Text = ""
    chkShowDepthLine.value = vbChecked
    chkShowFormationLabel.value = vbChecked

   If chkShowDepthLine.value = vbUnchecked Then
      chkShowFormationLabel.Enabled = False
   Else
      chkShowFormationLabel.Enabled = True
   End If

    Xformation(0, 0) = ""
    dbFormation.ReBind 'fresh
    
'   adopt default basin, if set
    If lBasinID > 0 Then
      xBasin(0, 0) = lBasinID
      LoadFormationsCombo lBasinID
    Else
      xBasin(0, 0) = ""
    End If
    
    dbBasin.ReBind 'fresh
    dbBasin.Columns(0).value = dbBasin.Columns(0).value '==>Force DataChanged = True
    

    'xCentre Me
    'InitControls Me
    ControlsChanged Me, True
    'dbBasin.DataChanged = True
End Sub


Public Sub InitialiseEdit()
Dim i As Long
Dim cItem As TrueDBGrid80.ValueItem

    On Error Resume Next
    
    ' We're editing an existing Formation
    Retval = ok
    isAdd = False
    btnAction.Caption = "OK"
    frmFormationAddEdit.Caption = "Edit Existing Formation"
    
 
'   Display the formation tops record on the form

'   setup basin combo - this sets the choices available in the formations combo
    'For i = 0 To cboBasin.ListCount - 1
    '    If cboBasin.Column(0, i) = lBasinID Then
    '        cboBasin.ListIndex = i
    '        rs_frmcbo.Filter = "BasinID = " & cboBasin.Column(0)
    '        cboFormation.Clear
    '        If rs_frmcbo.RecordCount > 0 Then
    '            cboFormation.Column() = rs_frmcbo.GetRows
    '        End If
    '        Exit For
    '    End If
    'Next
    
    xBasin(0, 0) = lBasinID
    dbBasin.ReBind 'fresh
    
    
'   set up formations combo
    'For i = 0 To cboFormation.ListCount - 1
    '  If cboFormation.Column(0, i) = lFormationID Then
    '    cboFormation.ListIndex = i
    '    Exit For
    '  End If
    'Next
    
    LoadFormationsCombo lBasinID
    
    Xformation(0, 0) = lFormationID
    dbFormation.ReBind 'fresh
    
    
    txtDepthMD.Text = IIf(IsNull(fDepthMD), "", Format(fDepthMD, "#.00"))
    txtDepthTVD.Text = IIf(IsNull(fDepthTVD), "", Format(fDepthTVD, "#.00"))
    txtActualMD.Text = IIf(IsNull(fActualMD), "", Format(fActualMD, "#.00"))
    txtActualTVD.Text = IIf(IsNull(fActualTVD), "", Format(fActualTVD, "#.00"))
    txtThicknessMD.Text = IIf(IsNull(fThicknessMD), "", Format(fThicknessMD, "#.00"))
    txtThicknessTVT.Text = IIf(IsNull(fThicknessTVT), "", Format(fThicknessTVT, "#.00"))
    txtPicks.Text = sPicks
    txtComments.Text = sComments
   
   If bShowDepthLine Then
      chkShowDepthLine.value = vbChecked
   Else
      chkShowDepthLine.value = vbUnchecked
   End If
   
   If bShowFormationLabel Then
      chkShowFormationLabel.value = vbChecked
   Else
      chkShowFormationLabel.value = vbUnchecked
   End If
   
   If chkShowDepthLine.value = vbUnchecked Then
      chkShowFormationLabel.Enabled = False
   Else
      chkShowFormationLabel.Enabled = True
   End If
   
    'InitControls Me
    ControlsChanged Me, False
    
   LockFormControls Me, "EDITWELL"
   btnCancel.Enabled = True   'Always enable cancel button
End Sub


Private Function ValidateFormation() As String

Dim i As Long
    
    
  ' Formation Validation goes here
    ValidateFormation = ""
    
    ' Mandatory fields
    'If Not cboFormation.ListIndex >= 0 Then
    If dbFormation.Columns(0).value = "" Then
        ValidateFormation = "Formation Name" & VMANDATORY
        Call MoveToTextBox(dbFormation)
        
    'ElseIf Not cboBasin.ListIndex >= 0 Then
    ElseIf dbBasin.Columns(0).value = "" Then
        ValidateFormation = "Basin Name" & VMANDATORY
        Call MoveToTextBox(dbBasin)
        
'    ElseIf Not (Len(txtDepthMD.Text) > 0) Then
'        ValidateFormation = "Depth_Prognosis_MD" & VMANDATORY
'        Call MoveToTextBox(txtDepthMD)
        
'    ElseIf Not (Len(txtDepthTVD.Text) > 0) Then
'        ValidateFormation = "Depth_Prognosis_TVD" & VMANDATORY
'        Call MoveToTextBox(txtDepthTVD)
        
'    ElseIf Not (Len(txtActualMD.Text) > 0) Then
'        ValidateFormation = "Actual MD" & VMANDATORY
'        Call MoveToTextBox(txtActualMD)
        
'    ElseIf Not (Len(txtActualTVD.Text) > 0) Then
'        ValidateFormation = "Actual TVDRT" & VMANDATORY
'        Call MoveToTextBox(txtActualTVD)
        
'    ElseIf Not (Len(txtPicks.Text) > 0) Then
'        ValidateFormation = "Picks_Based_On" & VMANDATORY
'        Call MoveToTextBox(txtPicks)
        
        
    ' Double fields contain numeric info only
    ElseIf Not (IsValidDouble(txtDepthMD.Text)) Then
        ValidateFormation = "Depth_Prognosis_MD" & VNOTDOUBLE
        Call MoveToTextBox(txtDepthMD)

    ElseIf Not (IsValidDouble(txtDepthTVD.Text)) Then
        ValidateFormation = "Depth_Prognosis_TVD" & VNOTDOUBLE
        Call MoveToTextBox(txtDepthTVD)

    ElseIf Not (IsValidDouble(txtActualMD.Text)) Then
        ValidateFormation = "Actual MD" & VNOTDOUBLE
        Call MoveToTextBox(txtActualMD)
    
    ElseIf IsValidDouble(txtActualMD.Text) Then
    '
    '   Test formation Depth is not above kick-off depth
'        If UBound(ParentHoles, 2) > 0 Then
'          For i = 1 To UBound(ParentHoles, 2)
'            If HoleId = ParentHoles(3, i) Then
'              If Val(txtActualMD.Text) < ParentHoles(2, i) And (Len(txtActualMD.Text) > 0) Then
'                ValidateFormation = "Formation Depth cannot be above kick-off depth, of " _
'                  & Trim(Str(ParentHoles(2, i)))
'                Call MoveToTextBox(txtActualMD)
'                Exit For
'              End If
'            End If
'          Next
'        End If
         
    ElseIf Not (IsValidDouble(txtActualTVD.Text)) Then
        ValidateFormation = "Actual TVDRT" & VNOTDOUBLE
        Call MoveToTextBox(txtActualTVD)
        
    ElseIf Not (IsValidDouble(txtThicknessMD.Text)) Then
        ValidateFormation = "Thickness MD" & VNOTDOUBLE
        Call MoveToTextBox(txtThicknessMD)
    
    ElseIf Not (IsValidDouble(txtThicknessTVT.Text)) Then
        ValidateFormation = "Thickness TVT" & VNOTDOUBLE
        Call MoveToTextBox(txtThicknessTVT)
    
    End If

End Function


Private Sub btnAction_Click()
    
Dim sError As String
    Screen.MousePointer = vbHourglass
    ShowStatus ("Saving Data")
    ' Validate this information
    sError = ValidateFormation()
    
    If Len(sError) = 0 Then
        ' No validation errors
        
        fDepthMD = IIf(Len(Trim(txtDepthMD)) = 0, Null, val(txtDepthMD.Text))
        fDepthTVD = IIf(Len(Trim(txtDepthTVD.Text)) = 0, Null, val(txtDepthTVD.Text))
        fActualMD = IIf(Len(Trim(txtActualMD.Text)) = 0, Null, val(txtActualMD.Text))
        fActualTVD = IIf(Len(Trim(txtActualTVD.Text)) = 0, Null, val(txtActualTVD.Text))
        
        fThicknessMD = IIf(Len(Trim(txtThicknessMD.Text)) = 0, Null, val(txtThicknessMD.Text))
        fThicknessTVT = IIf(Len(Trim(txtThicknessTVT.Text)) = 0, Null, val(txtThicknessTVT.Text))
        
        bShowDepthLine = (chkShowDepthLine.value = vbChecked)
        bShowFormationLabel = (chkShowFormationLabel.value = vbChecked)
        
        sPicks = txtPicks.Text
        sComments = txtComments.Text
        If Len(sComments) = 0 Then
            sComments = sEmptyMemo
        End If
        
        ' Tell the calling function everything is hunky dory
        Retval = ok
    
      ' Hide the form
        Hide
    Else
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        MsgBox (VERRORMSG & sError)
    End If
Screen.MousePointer = vbDefault
ShowStatus ("Ready")
End Sub


Private Sub btnCalculateThickness_Click()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sngActualMD As Double
Dim sngActualTVD As Double
Dim cu As PDSIUOM.UOM
Dim sParentFilter As String
Dim i As Long

   Screen.MousePointer = vbHourglass
   
   On Error GoTo err_handler
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   Set rs = New ADODB.Recordset
   sSql = "SELECT * FROM Well_Formation_Tops_Table"
   sSql = sSql & " WHERE HoleID=" & SqlChar(Current.Well.HoleID)
   sSql = sSql & " AND UserSetID = " & Cur_UserSet
   If lMode = 1 Then
      sSql = sSql & " AND Seq >= " & lNextSeq
   ElseIf lMode = 2 Then
      sSql = sSql & " AND Seq > " & lNextSeq
   End If
   
   sParentFilter = ""
   'If UBound(ParentHoles, 2) > 0 Then
   '   For i = 1 To UBound(ParentHoles, 2)
   '      If Not IsNull(ParentHoles(2, i)) Then
   '         sParentFilter = sParentFilter _
   '            & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
   '            & " AND (Well_Formation_Tops_Table.Actual_Prognosis_MD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_MD", ParentHoles(2, i)) _
   '            & "    OR Well_Formation_Tops_Table.Actual_Prognosis_TVD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", ParentHoles(2, i)) _
   '            & " ) AND UserSetID = " & Cur_UserSet
   '         If lMode = 1 Then
   '            sParentFilter = sParentFilter & " AND Seq >= " & lNextSeq
   '         ElseIf lMode = 2 Then
   '            sParentFilter = sParentFilter & " AND Seq > " & lNextSeq
   '         End If
   '         sParentFilter = sParentFilter & ") "
   '      End If
   '   Next
   'End If
   
   sSql = sSql & sParentFilter
   
   sSql = sSql & " ORDER BY Seq"
   
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close

   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.fields("Actual_Prognosis_MD").value) Then
            sngActualMD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs.fields("Actual_Prognosis_MD").value)
            If IsNumeric(txtActualMD.Text) Then
               If sngActualMD > CDbl(txtActualMD.Text) Then
                  txtThicknessMD = Format(sngActualMD - CDbl(txtActualMD.Text), "0.00")
               End If
            End If
         End If
         If Not IsNull(rs.fields("Actual_Prognosis_TVD").value) Then
            sngActualTVD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.fields("Actual_Prognosis_TVD").value)
            If IsNumeric(txtActualTVD.Text) Then
               If sngActualTVD > CDbl(txtActualTVD.Text) Then
                  txtThicknessTVT = Format(sngActualTVD - CDbl(txtActualTVD.Text), "0.00")
               End If
            End If
         End If
      End If
   End If
   
exit_sub:
   ReleaseObject rs
   Screen.MousePointer = vbDefault
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnCalculateThickness_Click"
   
   Resume exit_sub

End Sub


Private Sub btnCancel_Click()
    Retval = Cancel
    Hide
End Sub


Private Sub Check1_Click()

End Sub

Private Sub btnInterpolateActual_Click()
   
End Sub


Private Sub chkShowDepthLine_Click()
   If chkShowDepthLine.value = vbUnchecked Then
      chkShowFormationLabel.Enabled = False
   Else
      chkShowFormationLabel.Enabled = True
   End If
End Sub

Private Sub dbBasin_AfterColUpdate(ByVal ColIndex As Integer)
'MsgBox "Aft_ColUpdate"
   GetBasinFormations
End Sub

'Private Sub cboBasin_Click()
'
'  rs_frmcbo.Filter = "BasinID = " & cboBasin.Column(0)
'  cboFormation.Clear
'  If rs_frmcbo.RecordCount > 0 Then cboFormation.Column() = rs_frmcbo.GetRows
'
'End Sub

Private Sub GetBasinFormations()
   lBasinID = dbBasin.Columns(0).value
   LoadFormationsCombo lBasinID
   
   Xformation(0, 0) = ""
   dbFormation.ReBind
   
   CheckFields
End Sub

Private Sub dbBasin_ComboSelect(ByVal ColIndex As Integer)
'   GetBasinFormations
dbBasin.Update
End Sub


Private Sub dbFormation_ComboSelect(ByVal ColIndex As Integer)
  lFormationID = dbFormation.Columns(0).value
End Sub

Private Sub Form_Activate()
   If bWriteOK And modMain.blnWriteWellMaint Then
      CheckFields   'sets focus to basin when no default, and disables the other controls
   End If
End Sub



Private Sub Form_Load()
Dim sSql As String
Dim i As Long
Dim rs_bsncbo As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem

   FontFormControls Me
 
   On Error Resume Next
   tbrInterpolateActual.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateActual.Buttons(1).Image = 1
   'tbrInterpolateActual.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   tbrInterpolatePrognosed.ImageList = mdiGeois.imlInterpolate
   tbrInterpolatePrognosed.Buttons(1).Image = 1
   'tbrInterpolatePrognosed.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
  On Error GoTo err_handler
   
    InitGridCombo dbFormation
    InitGridCombo dbBasin
   
    Set xBasin = New XArrayDB
    xBasin.ReDim 0, 0, 0, 0
    Set dbBasin.Array = xBasin
    dbBasin.ReBind 'fresh
   
    Set Xformation = New XArrayDB
    Xformation.ReDim 0, 0, 0, 0
    Set dbFormation.Array = Xformation
    dbFormation.ReBind 'fresh
   
    ' populate formations combo box
    sSql = "SELECT FormationID, Formation_Name, BasinID " _
        & " FROM LU_Formations " _
        & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY BasinID, Formation_Name"
    
    Set rs_frmcbo = New ADODB.Recordset
    rs_frmcbo.CursorLocation = adUseClient
    RWEB_Open
    rs_frmcbo.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_frmcbo.ActiveConnection = Nothing
    RWEB_Close
  
    ' populate basins combo box
    sSql = "SELECT BasinID, Basin_Name From LU_Basins " _
        & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY Basin_Name " 'BasinID, Basin_Name"
    Set rs_bsncbo = New ADODB.Recordset
    rs_bsncbo.CursorLocation = adUseClient
    RWEB_Open
    rs_bsncbo.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_bsncbo.ActiveConnection = Nothing
    RWEB_Close
  
    'cboBasin.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs_bsncbo.RecordCount > 0 Then
        'cboBasin.Column() = rs_bsncbo.GetRows
        
        rs_bsncbo.MoveFirst
        Do While Not rs_bsncbo.EOF
            cItem.value = rs_bsncbo!BasinId
            cItem.DisplayValue = rs_bsncbo!Basin_Name
            dbBasin.Columns(0).ValueItems.Add cItem
            rs_bsncbo.MoveNext
        Loop
    End If
  
 
  
exit_sub:
   If lMode = 0 Or (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnAction.Enabled = False
   End If
   RWEB_Close
   Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
  

End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    On Error Resume Next
    ' Block the user's cancel
    
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If

End Sub


Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)

End Sub

Private Sub tbrInterpolateActual_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtActualMD.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtActualMD.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtActualTVD.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub


Private Sub tbrInterpolatePrognosed_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtDepthMD.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtDepthMD.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtDepthTVD.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub txtActualMD_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtActualMD, 10)
    End If
    
End Sub


Private Sub txtActualMD_Validate(Cancel As Boolean)
'PB 30 May 2006 - Removed behaviour of populating the prognosed depths is they were empty or zero

'    If IsNumeric(txtActualMD) Then
'        If Len(txtDepthMD) = 0 Then
'            txtDepthMD = txtActualMD
'        ElseIf txtDepthMD = 0 Then
'            txtDepthMD = txtActualMD
'        End If
'    End If
End Sub


Private Sub txtActualTVD_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtActualTVD, 10)
    End If

End Sub


Private Sub txtActualTVD_Validate(Cancel As Boolean)
'PB 30 May 2006 - Removed behaviour of populating the prognosed depths is they were empty or zero
    
'    If IsNumeric(txtActualTVD) Then
'        If Len(txtDepthTVD) = 0 Then
'            txtDepthTVD = txtActualTVD
'        ElseIf txtDepthTVD = 0 Then
'            txtDepthTVD = txtActualTVD
'        End If
'    End If
End Sub


Private Sub txtDepthMD_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtDepthMD, 10)
    End If
End Sub


Private Sub txtDepthTVD_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtDepthTVD, 10)
    End If
End Sub


Private Sub txtName_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtName, 50)        'FixMe *******
    End If
End Sub

Private Sub txtPicks_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtPicks, 250)
    End If
End Sub


Private Sub txtThicknessMD_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtThicknessMD, 10)
    End If
End Sub

Private Sub txtThicknessTVT_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtThicknessTVT, 10)
    End If
End Sub
