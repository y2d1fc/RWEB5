VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGR~1.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmPlatform 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Platform / Slot Details"
   ClientHeight    =   7905
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12105
   ControlBox      =   0   'False
   HelpContextID   =   14
   Icon            =   "frmPlatform.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7905
   ScaleWidth      =   12105
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnProjects 
      Caption         =   "Projects"
      Height          =   375
      Left            =   10485
      TabIndex        =   74
      Top             =   2280
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.CommandButton cmdSpider 
      Caption         =   "Spider Plot"
      Enabled         =   0   'False
      Height          =   375
      Left            =   7170
      TabIndex        =   65
      Top             =   7395
      Width           =   1305
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print"
      Enabled         =   0   'False
      Height          =   375
      Left            =   7710
      TabIndex        =   66
      Top             =   7395
      Width           =   1305
   End
   Begin MSComctlLib.ListView lstLegend 
      Height          =   930
      Left            =   300
      TabIndex        =   71
      TabStop         =   0   'False
      Top             =   6840
      Width           =   4155
      _ExtentX        =   7329
      _ExtentY        =   1640
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483633
      Appearance      =   1
      Enabled         =   0   'False
      NumItems        =   0
   End
   Begin VB.CommandButton cmdLayout 
      Caption         =   "Slot Layout"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6420
      TabIndex        =   64
      Top             =   7395
      Width           =   1305
   End
   Begin VB.Frame FrameSlot 
      Caption         =   "Slot Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3870
      Left            =   -1395
      TabIndex        =   1
      Top             =   1590
      Width           =   5685
      Begin VB.CheckBox chkReference 
         Alignment       =   1  'Right Justify
         Caption         =   "Reference"
         Height          =   195
         Left            =   1350
         TabIndex        =   73
         Top             =   315
         Width           =   1245
      End
      Begin VB.Frame fraSlotType 
         Caption         =   "Slot Type"
         Height          =   735
         Left            =   2400
         TabIndex        =   11
         Top             =   2085
         Width           =   2535
         Begin VB.OptionButton OptSlotType 
            Caption         =   "Absolute"
            Height          =   525
            Index           =   0
            Left            =   210
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
         End
         Begin VB.OptionButton OptSlotType 
            Caption         =   "Offset"
            Height          =   525
            Index           =   1
            Left            =   1590
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   180
            Width           =   885
         End
      End
      Begin VB.CheckBox chkPrimarySlot 
         Alignment       =   1  'Right Justify
         Caption         =   "Primary Slot"
         Height          =   195
         Left            =   810
         TabIndex        =   10
         Top             =   2325
         Width           =   1245
      End
      Begin VB.TextBox txtSlot 
         Height          =   315
         Index           =   0
         Left            =   2400
         MaxLength       =   50
         TabIndex        =   3
         Top             =   585
         Width           =   2505
      End
      Begin VB.TextBox txtSlot 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   5
         Top             =   945
         Width           =   2505
      End
      Begin VB.TextBox txtSlot 
         Height          =   315
         Index           =   3
         Left            =   2400
         TabIndex        =   9
         Top             =   1665
         Width           =   2505
      End
      Begin VB.TextBox txtSlot 
         Height          =   315
         Index           =   2
         Left            =   2400
         TabIndex        =   7
         Top             =   1305
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Slot Name"
         Height          =   195
         Index           =   14
         Left            =   1500
         TabIndex        =   2
         Top             =   630
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Slot Number"
         Height          =   195
         Index           =   13
         Left            =   1365
         TabIndex        =   4
         Top             =   990
         Width           =   870
      End
      Begin VB.Label lblOffsetX 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Slot Offset X (units)"
         Height          =   195
         Left            =   885
         TabIndex        =   6
         Top             =   1350
         Width           =   1350
      End
      Begin VB.Label lblOffsetY 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Slot Offset Y (units)"
         Height          =   195
         Left            =   885
         TabIndex        =   8
         Top             =   1710
         Width           =   1350
      End
   End
   Begin VB.Frame FrameUTM 
      Caption         =   "UTM Coordinates"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2925
      Left            =   4590
      TabIndex        =   32
      Top             =   4185
      Width           =   7185
      Begin VB.ComboBox cboCMeri 
         BackColor       =   &H00C0E0FF&
         Enabled         =   0   'False
         Height          =   315
         Left            =   1950
         TabIndex        =   52
         Top             =   1140
         Width           =   555
      End
      Begin VB.TextBox txtGeo 
         DataField       =   "Rig Name"
         Height          =   315
         HelpContextID   =   600
         Index           =   12
         Left            =   5460
         MaxLength       =   50
         TabIndex        =   56
         Tag             =   "Name of Rig"
         Top             =   1140
         Width           =   555
      End
      Begin VB.ComboBox cboNHemi 
         Height          =   315
         Left            =   3540
         TabIndex        =   54
         Top             =   1140
         Width           =   555
      End
      Begin VB.TextBox txtCentralMeridian 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         DataField       =   "Rig Name"
         Enabled         =   0   'False
         Height          =   315
         HelpContextID   =   600
         Left            =   1350
         MaxLength       =   50
         TabIndex        =   51
         Tag             =   "Name of Rig"
         Top             =   1140
         Width           =   555
      End
      Begin VB.ComboBox cboHemi 
         Height          =   315
         Left            =   3540
         TabIndex        =   40
         Text            =   " "
         Top             =   420
         Width           =   555
      End
      Begin VB.ComboBox cboMeri 
         Height          =   315
         Left            =   3540
         TabIndex        =   47
         Top             =   780
         Width           =   555
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Latitude"
         Height          =   315
         HelpContextID   =   640
         Index           =   17
         Left            =   2580
         MaxLength       =   25
         TabIndex        =   39
         Tag             =   "Well's Latitude Location"
         Top             =   420
         Width           =   915
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Latitude"
         Height          =   315
         HelpContextID   =   640
         Index           =   0
         Left            =   1350
         MaxLength       =   25
         TabIndex        =   37
         Tag             =   "Well's Latitude Location"
         Top             =   420
         Width           =   555
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Longitude"
         Height          =   315
         HelpContextID   =   630
         Index           =   1
         Left            =   1350
         MaxLength       =   25
         TabIndex        =   44
         Tag             =   "Well's Longitude Location"
         Top             =   780
         Width           =   555
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Longitude"
         Height          =   315
         HelpContextID   =   630
         Index           =   14
         Left            =   1980
         MaxLength       =   25
         TabIndex        =   45
         Tag             =   "Well's Longitude Location"
         Top             =   780
         Width           =   555
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Latitude"
         Height          =   315
         HelpContextID   =   640
         Index           =   15
         Left            =   1980
         MaxLength       =   25
         TabIndex        =   38
         Tag             =   "Well's Latitude Location"
         Top             =   420
         Width           =   555
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Longitude"
         Height          =   315
         HelpContextID   =   630
         Index           =   16
         Left            =   2580
         MaxLength       =   25
         TabIndex        =   46
         Tag             =   "Well's Longitude Location"
         Top             =   780
         Width           =   915
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Northing"
         Height          =   315
         HelpContextID   =   610
         Index           =   3
         Left            =   5460
         TabIndex        =   49
         Tag             =   "Wells Northing Location"
         Text            =   "12345678901.123"
         Top             =   780
         Width           =   1425
      End
      Begin VB.TextBox txtGeo 
         Alignment       =   1  'Right Justify
         DataField       =   "Easting"
         Height          =   315
         HelpContextID   =   620
         Index           =   2
         Left            =   5460
         TabIndex        =   42
         Tag             =   "Well's Easting Location "
         Text            =   "1234567890.123"
         Top             =   420
         Width           =   1425
      End
      Begin VB.PictureBox Frame3Pic 
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   840
         ScaleHeight     =   405
         ScaleWidth      =   5775
         TabIndex        =   69
         TabStop         =   0   'False
         Top             =   2250
         Width           =   5775
         Begin VB.CommandButton cmdUtm2Geo 
            Caption         =   "Convert EN to LL"
            Height          =   345
            Left            =   3750
            TabIndex        =   59
            Top             =   0
            Width           =   1485
         End
         Begin VB.CommandButton cmdGeo2Utm 
            Caption         =   "Convert LL to EN"
            Height          =   345
            Left            =   540
            TabIndex        =   58
            Top             =   0
            Width           =   1485
         End
      End
      Begin TrueDBGrid80.TDBGrid tdbgEllipsoid 
         Height          =   525
         Left            =   660
         TabIndex        =   57
         Top             =   1620
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   926
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Geodetic Ellipsoid"
         Columns(0).DataField=   ""
         Columns(0).DropDown=   "tddEllipsoid"
         Columns(0).DropDown.vt=   8
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Geodetic Datum"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "MajorSemi_Axis"
         Columns(2).DataField=   "MajorSemi_Axis"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Ellipsoid_Id"
         Columns(4).DataField=   "Ellipsoid_Id"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Datum_Id"
         Columns(5).DataField=   "Datum_Id"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   688
         Splits(0).DividerColor=   14215660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=5768"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5689"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=516"
         Splits(0)._ColumnProps(5)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AutoDropDown=1"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=2858"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2778"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8708"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(2).Visible=0"
         Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(18)=   "Column(2).DropDownList=1"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(22)=   "Column(3).Visible=0"
         Splits(0)._ColumnProps(23)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(24)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(27)=   "Column(4).Visible=0"
         Splits(0)._ColumnProps(28)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(29)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(30)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(32)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(33)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   13160660
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
         _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11,.alignment=3,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12,.alignment=2"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=44,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=41,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=42,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=43,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=48,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=45,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=46,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=47,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=52,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=49,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=50,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=51,.parent=15"
         _StyleDefs(54)  =   "Named:id=29:Normal"
         _StyleDefs(55)  =   ":id=29,.parent=0"
         _StyleDefs(56)  =   "Named:id=30:Heading"
         _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(58)  =   ":id=30,.wraptext=-1"
         _StyleDefs(59)  =   "Named:id=31:Footing"
         _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(61)  =   "Named:id=32:Selected"
         _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=33:Caption"
         _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(65)  =   "Named:id=34:HighlightRow"
         _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(67)  =   "Named:id=35:EvenRow"
         _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(69)  =   "Named:id=36:OddRow"
         _StyleDefs(70)  =   ":id=36,.parent=29"
         _StyleDefs(71)  =   "Named:id=55:RecordSelector"
         _StyleDefs(72)  =   ":id=55,.parent=30"
         _StyleDefs(73)  =   "Named:id=58:FilterBar"
         _StyleDefs(74)  =   ":id=58,.parent=29"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Central Meridian"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   90
         TabIndex        =   50
         Top             =   1200
         Width           =   1185
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         Caption         =   "Latitude"
         Height          =   345
         Left            =   660
         TabIndex        =   36
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Caption         =   "Longitude"
         Height          =   345
         Left            =   480
         TabIndex        =   43
         Top             =   840
         Width           =   795
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         Caption         =   "Easting (x)"
         Height          =   255
         Left            =   4170
         TabIndex        =   41
         Top             =   480
         Width           =   1185
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         Caption         =   "Northing (x)"
         Height          =   255
         Left            =   4125
         TabIndex        =   48
         Top             =   840
         Width           =   1230
      End
      Begin VB.Label Label36 
         Caption         =   "Deg"
         Height          =   195
         Left            =   1350
         TabIndex        =   33
         Top             =   180
         Width           =   375
      End
      Begin VB.Label Label37 
         Caption         =   "Min"
         Height          =   195
         Left            =   1980
         TabIndex        =   34
         Top             =   180
         Width           =   375
      End
      Begin VB.Label Label38 
         Caption         =   "Seconds"
         Height          =   195
         Left            =   2580
         TabIndex        =   35
         Top             =   180
         Width           =   765
      End
      Begin VB.Label Label40 
         Alignment       =   1  'Right Justify
         Caption         =   "UTM Zone"
         Height          =   255
         Left            =   4440
         TabIndex        =   55
         Top             =   1170
         Width           =   915
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Hemisphere"
         Height          =   255
         Left            =   2550
         TabIndex        =   53
         Top             =   1230
         Width           =   885
      End
   End
   Begin VB.CommandButton btnDeleteSlot 
      Caption         =   "Delete Slot"
      Height          =   375
      Left            =   10470
      TabIndex        =   63
      Top             =   1770
      Width           =   1305
   End
   Begin VB.CommandButton btnAddSlot 
      Caption         =   "Add Slot"
      Height          =   375
      Left            =   10470
      TabIndex        =   62
      Top             =   1290
      Width           =   1305
   End
   Begin VB.CommandButton btnAddPlatform 
      Caption         =   "Add Platform"
      Height          =   375
      Left            =   10470
      TabIndex        =   60
      Top             =   330
      Width           =   1305
   End
   Begin VB.CommandButton btnDeletePlatform 
      Caption         =   "Delete Platform"
      Height          =   375
      Left            =   10500
      TabIndex        =   61
      Top             =   810
      Width           =   1305
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Close"
      Height          =   375
      Left            =   9150
      TabIndex        =   67
      Top             =   7365
      Width           =   1305
   End
   Begin VB.Frame FramePlatform 
      Caption         =   "Plaform Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3870
      Left            =   4590
      TabIndex        =   14
      Top             =   240
      Width           =   5685
      Begin VB.ComboBox cboSlot 
         Height          =   315
         Left            =   2760
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   31
         Top             =   3180
         Width           =   2520
      End
      Begin VB.TextBox txtPlatform 
         Height          =   315
         Index           =   0
         Left            =   2760
         MaxLength       =   100
         TabIndex        =   16
         Top             =   270
         Width           =   2505
      End
      Begin VB.TextBox txtPlatform 
         Height          =   315
         Index           =   1
         Left            =   2760
         MaxLength       =   20
         TabIndex        =   18
         Top             =   630
         Width           =   2505
      End
      Begin VB.TextBox txtPlatform 
         Height          =   315
         Index           =   4
         Left            =   2760
         TabIndex        =   27
         Top             =   2460
         Width           =   2505
      End
      Begin VB.TextBox txtPlatform 
         Height          =   315
         Index           =   3
         Left            =   2760
         MaxLength       =   50
         TabIndex        =   22
         Top             =   1350
         Width           =   2505
      End
      Begin VB.TextBox txtPlatform 
         Height          =   315
         Index           =   2
         Left            =   2760
         MaxLength       =   50
         TabIndex        =   20
         Top             =   990
         Width           =   2505
      End
      Begin VB.TextBox txtPlatform 
         BackColor       =   &H00C0E0FF&
         Height          =   315
         Index           =   5
         Left            =   2760
         Locked          =   -1  'True
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   2820
         Width           =   2505
      End
      Begin TrueDBGrid80.TDBGrid dbCountry 
         Height          =   315
         Left            =   2760
         TabIndex        =   25
         Top             =   2100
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
         Splits(0).RecordSelectorWidth=   688
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   14215660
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
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
      Begin TrueDBGrid80.TDBGrid dbProjects 
         Height          =   315
         Left            =   2760
         TabIndex        =   23
         Top             =   1725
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
         Splits(0).RecordSelectorWidth=   688
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   14215660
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
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Projects"
         Height          =   285
         Index           =   0
         Left            =   30
         TabIndex        =   75
         Top             =   1770
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Platform Name"
         Height          =   285
         Index           =   2
         Left            =   30
         TabIndex        =   15
         Top             =   315
         Width           =   2505
      End
      Begin VB.Label lblPrimarySlot 
         Alignment       =   1  'Right Justify
         Caption         =   "Primary Slot"
         Height          =   285
         Left            =   30
         TabIndex        =   30
         Top             =   3225
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Number of Slots"
         Height          =   285
         Index           =   9
         Left            =   30
         TabIndex        =   28
         Top             =   2865
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Country"
         Height          =   285
         Index           =   8
         Left            =   30
         TabIndex        =   24
         Top             =   2145
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Platform Block Number"
         Height          =   285
         Index           =   7
         Left            =   30
         TabIndex        =   21
         Top             =   1395
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Platform Size"
         Height          =   285
         Index           =   6
         Left            =   30
         TabIndex        =   19
         Top             =   1035
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Platform Code"
         Height          =   285
         Index           =   5
         Left            =   30
         TabIndex        =   17
         Top             =   675
         Width           =   2505
      End
      Begin VB.Label lblWaterDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Platform Water Depth (units)"
         Height          =   285
         Left            =   30
         TabIndex        =   26
         Top             =   2505
         Width           =   2505
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Enabled         =   0   'False
      Height          =   375
      Left            =   10530
      TabIndex        =   68
      Top             =   7365
      Width           =   1305
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4680
      Top             =   7125
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   17
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":000C
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":011E
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0470
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0582
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0694
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":07A6
            Key             =   "primary"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0AF8
            Key             =   "platform"
            Object.Tag             =   "platform"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0C0A
            Key             =   "used"
            Object.Tag             =   "xopen"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0D1C
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0E2E
            Key             =   "slot"
            Object.Tag             =   "slot"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":0F40
            Key             =   "slot_in_use"
            Object.Tag             =   "slot_in_use"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":1052
            Key             =   "slot_primary"
            Object.Tag             =   "slot_primary"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":1164
            Key             =   "slot_primary_in_use"
            Object.Tag             =   "slot_primary_in_use"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":1276
            Key             =   "slot_reference_primary"
            Object.Tag             =   "slot_reference_primary"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":1388
            Key             =   "slot_reference_primary_in_use"
            Object.Tag             =   "slot_reference_primary_in_use"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":149A
            Key             =   "slot_reference"
            Object.Tag             =   "slot_reference"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatform.frx":15AC
            Key             =   "slot_reference_in_use"
            Object.Tag             =   "slot_reference_in_use"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView tvwPlatforms 
      Height          =   7545
      Left            =   300
      TabIndex        =   0
      Top             =   210
      Width           =   4155
      _ExtentX        =   7329
      _ExtentY        =   13309
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   353
      LabelEdit       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin TrueDBGrid80.TDBDropDown tddEllipsoid 
      Height          =   2265
      Left            =   4830
      TabIndex        =   70
      TabStop         =   0   'False
      Top             =   4785
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   3995
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Ellipsoid_id"
      Columns(0).DataField=   "ub_grid1"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Datum_Id"
      Columns(1).DataField=   "ub_grid2"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Major Axis"
      Columns(2).DataField=   "ub_grid3"
      Columns(2).NumberFormat=   "0.0"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Minor Axis"
      Columns(3).DataField=   "ub_grid4"
      Columns(3).NumberFormat=   "0.0"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Ellipsoid"
      Columns(4).DataField=   "ub_grid5"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Datum"
      Columns(5).DataField=   "ub_grid6"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   6
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   688
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   14215660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=6"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Visible=0"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1879"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1799"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(19)=   "Column(3).Width=1693"
      Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1614"
      Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(3).Visible=0"
      Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(25)=   "Column(4).Width=5768"
      Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=5689"
      Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(30)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(31)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(33)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(5).Order=6"
      Splits.Count    =   1
      AllowRowSizing  =   0   'False
      Appearance      =   1
      BorderStyle     =   1
      ColumnHeaders   =   0   'False
      DataMode        =   4
      DefColWidth     =   0
      Enabled         =   -1  'True
      HeadLines       =   1
      RowDividerStyle =   2
      LayoutName      =   ""
      LayoutFileName  =   ""
      LayoutURL       =   ""
      EmptyRows       =   0   'False
      ListField       =   "Ellipsoid"
      DataField       =   "Ellipsoid"
      IntegralHeight  =   0   'False
      FetchRowStyle   =   0   'False
      AlternatingRowStyle=   0   'False
      ColumnFooters   =   0   'False
      FootLines       =   1
      DeadAreaBackColor=   13160660
      ValueTranslate  =   0   'False
      RowDividerColor =   14215660
      RowSubDividerColor=   14215660
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
      _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
      _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=40,.parent=11"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=37,.parent=12"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=38,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=39,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=24,.parent=11"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=12"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=15"
      _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=28,.parent=11"
      _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=12"
      _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=15"
      _StyleDefs(54)  =   "Named:id=29:Normal"
      _StyleDefs(55)  =   ":id=29,.parent=0"
      _StyleDefs(56)  =   "Named:id=30:Heading"
      _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(58)  =   ":id=30,.wraptext=-1"
      _StyleDefs(59)  =   "Named:id=31:Footing"
      _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(61)  =   "Named:id=32:Selected"
      _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(63)  =   "Named:id=33:Caption"
      _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(65)  =   "Named:id=34:HighlightRow"
      _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(67)  =   "Named:id=35:EvenRow"
      _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(69)  =   "Named:id=36:OddRow"
      _StyleDefs(70)  =   ":id=36,.parent=29"
      _StyleDefs(71)  =   "Named:id=55:RecordSelector"
      _StyleDefs(72)  =   ":id=55,.parent=30"
      _StyleDefs(73)  =   "Named:id=58:FilterBar"
      _StyleDefs(74)  =   ":id=58,.parent=29"
   End
   Begin PDSIGraphing.PDSIGraph graSlots 
      Height          =   1455
      Left            =   4500
      TabIndex        =   72
      Top             =   6525
      Visible         =   0   'False
      Width           =   1875
      _ExtentX        =   3307
      _ExtentY        =   2566
      Appearance      =   0
      BorderStyle     =   0
   End
End
Attribute VB_Name = "frmPlatform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 14
Option Explicit

#If False Then
   Dim strSQL
#End If

'Modification note:
'
'AS-20140429: skip conversion validation. testing
'AS-20140526: add Slot Reference in Platform/Slot form.

'ER-20141002-01   Change Legend Slot
'ER-20141002-02  Remark by Erwin
'ER-20141002-03 Erwin remark
'ER-20141002-04  Add variable
'ER-20141002-05  remark
'ER-20141002-06  Add variable and nested if condition
'ER-20141002-07  remark
'ER-20141002-08  remark
'ER-20141002-09  Add variable and nested if condition
'ER-20141002-10  remark
'ER-20141002-11  remark
'ER-20141002-12  modify
'ER-20141002-13  modify
'ER-20141002-14  remark
'ER-20141002-15  remark
'ER-20141002-16  remark
'ER-20141002-17  add variable
'ER-20141002-18  get old data
'ER-20141002-19  add if
'ER-20141002-20  Add get new data, update data X Y
'ER-20141002-21  Update data
'ER-20141002-22  remark
'ER-20141002-23  modify


#If False Then
   Dim value
   Dim fields
   Dim strSQL
#End If

Dim mrs_Main As ADODB.Recordset
Dim mnod_Current As MSComctlLib.Node

Public cu As UOM

Dim xCountry As XArrayDB
Dim xProject As XArrayDB 'AS-20151228

Dim mblnAddPlatform As Boolean
Dim mblnAddSlot As Boolean
Dim mblnDataChanged As Boolean
Dim mblnPrimarySlotChanged As Boolean

Dim mblnFirstEnterOffset As Boolean
Dim mblnGeoToUTM As Boolean
Dim mblnUTMToGeo As Boolean
Dim mblnEllipsoidSelectionChanged As Boolean

Dim mi_AbsPosMain As Integer
Dim mi_TotalSlots As Integer

Dim ms_PlatformID As String
Dim ms_PlatformName As String
Dim ms_SlotID As String
Dim ms_SlotName As String
Dim ms_Tag As String
Dim ms_PrimarySlotID As String
Dim ms_SlotNumber As String

Dim bSavingData As Boolean
Dim sMouseX As Single
Dim sMouseY As Single
Dim bInNodeClick As Boolean

Dim bClosePressed As Boolean
Dim bCloseMeNow As Boolean
Public bUpdateSketch As Boolean
Dim colSlots As Collection
Dim bLoadingSlotData As Boolean

Dim bHasError As Boolean

Const SlotType_1 = "Offset"
Const SlotType_2 = "Absolute"

'==================================================================================================

Dim xDatum As XArrayDB
Dim xSpheroid As XArrayDB
'Dim xServ As XArrayDB

Const dflt_Datum_Id = 65
Const dflt_Ellipsoid_Id = 12

Dim blnIsDirty As Boolean
'

'ER-20141002-04  Add variable
Dim mblnExistPrimary As Boolean
Dim mblnExistReference As Boolean


Private Property Get IsValidToSave()
'AS-20140429
Dim bIsValidToSave As Boolean

   bIsValidToSave = False
   
   If OptSlotType(0).value Then
      If Trim(txtGeo(0).Text) <> "" And Trim(txtGeo(15).Text) <> "" And Trim(txtGeo(17).Text) <> "" And Trim(cboHemi.Text) <> "" And _
            Trim(txtGeo(1).Text) <> "" And Trim(txtGeo(14).Text) <> "" And Trim(txtGeo(16).Text) <> "" And Trim(cboMeri.Text) <> "" And _
            Trim(txtGeo(2).Text) <> "" And Trim(txtGeo(3).Text) <> "" Then
         bIsValidToSave = True
      Else
         bIsValidToSave = False
      End If
      
   Else
      bIsValidToSave = False
   End If
   
   IsValidToSave = bIsValidToSave
End Property

Private Sub btnAddPlatform_Click()

Dim li_Index As Integer

   'clear project details
   Me.Caption = "Add Platform"
   
   For li_Index = 0 To txtPlatform.Count - 1
      txtPlatform(li_Index).Text = ""
   Next
   
   txtPlatform(5).Text = "0"
   dbCountry.Text = ""
   dbProjects.Text = ""
   'cboSlot.ListIndex = -1
   'cboSlot.Visible = False
   
   lblPrimarySlot.Visible = False
   
   ms_PlatformName = ""
   
   
   
   mblnAddPlatform = True
   btnAddPlatform.Enabled = False
   btnDeletePlatform.Enabled = False
   btnAddSlot.Enabled = True
   btnDeleteSlot.Enabled = False
   
'   tvwPlatforms.Enabled = False
   FramePlatform.Visible = True
   FrameSlot.Visible = False
   FrameUTM.Visible = False
   txtPlatform(0).SetFocus

End Sub


Private Sub btnAddSlot_Click()
Dim lrs_Recordset As ADODB.Recordset
Dim li_Index As Integer
   
   tvwPlatforms_NodeClick Nothing
   If bHasError Then
      Exit Sub
   End If
   
   'clear project details
   Me.Caption = "Add Slot"
   
   For li_Index = 0 To txtSlot.Count - 1
      txtSlot(li_Index).Text = ""
   Next
   
   If bUseSlotReference Then
      chkReference.value = vbUnchecked
      Call setSlotReferenceVisual
   End If
   
   txtGeo(0).Text = ""
   txtGeo(1).Text = ""
   txtGeo(15).Text = ""
   txtGeo(14).Text = ""
   txtGeo(17).Text = ""
   txtGeo(16).Text = ""
   txtGeo(2).Text = ""
   txtGeo(3).Text = ""
   txtGeo(12).Text = ""
   txtCentralMeridian.Text = ""
   cboHemi.ListIndex = -1
   cboMeri.ListIndex = -1
   cboCMeri.ListIndex = -1
   cboNHemi.ListIndex = -1
            
   
     
   Set lrs_Recordset = mrs_Main.Clone
   
   lrs_Recordset.Filter = adFilterNone
   lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID)
   
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      If IsNull(lrs_Recordset.fields("Slot_ID").value) Then
         'make first slot primary slot
         txtSlot(2).Text = "0"
         txtSlot(3).Text = "0"
         
         chkPrimarySlot.value = 1
         OptSlotType(0).value = True
         'OptSlotType(1).Value = False
         FrameUTM.Enabled = True

         GetGeodeticDatum dflt_Ellipsoid_Id, dflt_Datum_Id
         
      Else
         'make offset slot
         txtSlot(2).Text = ""
         txtSlot(3).Text = ""
         
         
         chkPrimarySlot.value = 0
         'OptSlotType(0).Value = False
         OptSlotType(1).value = True
         'chkPrimarySlot.Enabled = False
         
'ER-20141002-03 Erwin remark
         'If bUseSlotReference Then
         '   chkReference.Enabled = False
         'End If
         
         FrameUTM.Enabled = True
         
         GetGeodeticDatum dflt_Ellipsoid_Id, dflt_Datum_Id
         
         lrs_Recordset.Filter = adFilterNone
         lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID) & " AND Primary_Slot = 1"
         'lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID) '& " AND Primary_Slot = <> 0"
         On Error Resume Next
         lrs_Recordset.MoveFirst
         On Error GoTo 0
         Do While Not lrs_Recordset.EOF
            If lrs_Recordset.fields("Primary_Slot").value <> 0 Then
               GetGeodeticDatum lrs_Recordset.fields("Ref_Speroid_ID").value, lrs_Recordset.fields("Ref_Geoid_ID").value
               Exit Do
            End If
            lrs_Recordset.MoveNext
         Loop
      End If
   End If
   lrs_Recordset.Filter = adFilterNone
   ms_SlotNumber = ""
   
   cmdUtm2Geo.Enabled = IsNumeric(txtGeo(2)) And _
    IsNumeric(txtGeo(3)) And IsNumeric(txtGeo(12)) And _
    Len(Trim(cboNHemi)) > 0
  
  cmdGeo2Utm.Enabled = _
    IsNumeric(txtGeo(0)) And IsNumeric(txtGeo(15)) And _
    IsNumeric(txtGeo(17)) And IsNumeric(txtGeo(1)) And _
    IsNumeric(txtGeo(14)) And IsNumeric(txtGeo(16)) And _
    Len(Trim(cboHemi)) > 0 And Len(Trim(cboMeri)) > 0
    
   mblnAddSlot = True
   btnAddPlatform.Enabled = False
   btnDeletePlatform.Enabled = False
   btnAddSlot.Enabled = False
   btnDeleteSlot.Enabled = False
   If getNumberSlotPlatform <= 0 Then
      chkReference.Enabled = False
      chkReference.value = vbUnchecked
   Else
      chkReference.Enabled = True
      chkReference.value = vbUnchecked
   End If
   
   'tvwPlatforms.Enabled = False
   FrameSlot.Visible = True
   FrameUTM.Visible = True
   FramePlatform.Visible = False
   If txtSlot(0).Enabled Then
      txtSlot(0).SetFocus
   End If

End Sub


Private Sub btnCancel_Click()

    Dim sMsg As String
    Dim iReturn As Integer
    
    On Error GoTo ErrorHandler
    
    'If changes not possible, just unload this form
    If Not (bWriteOK Or Sec_Level = 1) Then
        GoTo Unload
    End If
    
    'Create confirmation message
    If mblnAddPlatform Then
        sMsg = "This Platform will not be added." & vbCrLf & "Proceed?"
    ElseIf mblnAddSlot Then
        sMsg = "This slot will not be added." & vbCrLf & "Proceed?"
    ElseIf mblnDataChanged Or mblnPrimarySlotChanged Then
        sMsg = "Current changes made will be lost." & vbCrLf & "Proceed?"
    End If
    
    'Ask user confirmation
    If sMsg <> "" Then
        Dim intResponse As VbMsgBoxResult
        intResponse = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel")
        If intResponse <> vbYes Then
            Exit Sub
        End If
    End If
    
Unload:
    
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, "Error"
    Unload Me
    
    
'      If bWriteOK Or Sec_Level = 1 Then
'         If mblnAddPlatform = True Then
'            sMsg = "This Platform will not be added" & vbCrLf & "Proceed?"
'            iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel?")
'            If (iReturn = vbYes) Then
'
'               BeforeWhichNode
'
'               mblnAddPlatform = False
'               btnAddPlatform.Enabled = True
'               btnDeletePlatform.Enabled = True
'               tvwPlatforms.Enabled = True
'               btnAddSlot.Enabled = True
'               btnDeleteSlot.Enabled = True
'               Me.Caption = "Platform / Slot Details"
'               cboSlot.Visible = True
'            End If
'         ElseIf mblnAddSlot = True Then
'            sMsg = "This slot will not be added" & vbCrLf & "Proceed?"
'            iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel?")
'            If (iReturn = vbYes) Then
'
'               BeforeWhichNode
'
'               mblnAddSlot = False
'               btnAddPlatform.Enabled = True
'               btnDeletePlatform.Enabled = True
'               tvwPlatforms.Enabled = True
'               btnAddSlot.Enabled = True
'               btnDeleteSlot.Enabled = True
'               Me.Caption = "Platform / Slot Details"
'            End If
'         Else
'            'Cancel from edit mode form
'            If mblnDataChanged = True Then
'               sMsg = "Current changes made will be lost" & vbCrLf & "Proceed?"
'               iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel?")
'               If (iReturn = vbYes) Then
'                 Unload Me
'               Else
'                  BeforeWhichNode
'               End If
'            End If
'         End If
'      End If

End Sub
Private Sub ChangeSelectedNode(newnode As Node)
'==============================================================================
'Description: Load Platforms from the database
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================
   
On Error GoTo err_handler

   newnode.Selected = True
   If newnode.Tag = "root" Or newnode.Tag = "P" Then
      newnode.Image = "platform"
      'If newnode.Image = "PClosed" Then
      '   newnode.Image = "POpen"
      'Else
      '   newnode.Image = "PClosed"
      'End If
   End If

exit_sub:
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ChangeSelectedNode"
   Resume exit_sub
   
End Sub

Private Sub db_Load_Main()
'==============================================================================
'Description: Load Platforms from the database
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================


Dim sSql As String
Dim lrs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set lrs_Recordset = Nothing
  
   sSql = "Select a.Platform_ID, a.Platform_Name, a.Platform_Code, " _
         & "a.Platform_Size, a.Block_No, a.Country_ID, a.Water_Depth, " _
         & "a.Total_Slots, a.Primary_Slot_ID, a.Project_ID, " _
         & "b.slot_ID, b.Slot_Name, b.Slot_Number, b.Offset_X, b.Offset_Y, " _
         & "b.Primary_Slot , b.Slot_Type, " _
         & "b.Northing, b.Easting, " _
         & "b.Lat_Deg, b.Lat_Min, b.Lat_Sec, b.Long_Deg, b.Long_Min, b.Long_Sec, " _
         & "b.Ref_Geoid_ID, b.Ref_Speroid_ID, b.Central_Meridian, b.UTM_Zone " _
         & "from Platforms a left join Platform_Slots b on a.Platform_ID = b.Platform_ID " _
         & "order by a.Platform_Name, b.Slot_Number"
  
   RWEB_Open
   Set lrs_Recordset = Nothing
   Set lrs_Recordset = New ADODB.Recordset
   lrs_Recordset.CursorLocation = adUseClient
   'lrs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   lrs_Recordset.open sSql, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   'lrs_Recordset.Open sSQL, cnRweb, adOpenDynamic, adLockBatchOptimistic, adCmdText
   Set lrs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   Set mrs_Main = lrs_Recordset.Clone
   Set lrs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Platform"
    Resume exit_sub

End Sub

Private Function Find_Platform_Slots(psPlatformID As String) As ADODB.Recordset
'==============================================================================
'Description: Pass in the Platform ID and return all its slots
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================


Dim sSql As String
Dim lrs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set lrs_Recordset = Nothing
  
   sSql = "Select Platform_ID, slot_ID " _
         & "from Platform_Slots " _
         & "Where Platform_ID = " & SqlChar(psPlatformID)
         
  
   RWEB_Open
   Set lrs_Recordset = Nothing
   Set lrs_Recordset = New ADODB.Recordset
   lrs_Recordset.CursorLocation = adUseClient
   'lrs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   lrs_Recordset.open sSql, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set lrs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   
   Set Find_Platform_Slots = lrs_Recordset.Clone
   
exit_function:
    RWEB_Close
    Set lrs_Recordset = Nothing
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Find_Platform_Slots"
    Set Find_Platform_Slots = Nothing
    Resume exit_function

End Function

Private Sub btnDeletePlatform_Click()
'==============================================================================
'Description: Deletes the current selected record.
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim lbln_PlatformSlots As Boolean
Dim li_Return As Integer
Dim sSql As String
Dim ls_Msg As String

    
On Error GoTo err_handler
    
   sSql = " SELECT COUNT(*)"
   sSql = sSql & " FROM Platform_Slots, Well_Table"
   sSql = sSql & " WHERE Platform_Slots.Platform_ID=" & SqlChar(ms_PlatformID)
   sSql = sSql & " AND Well_Table.Slot_ID = Platform_Slots.Slot_ID"
   RWEB_Open
   Set lrs_Recordset = New ADODB.Recordset
   lrs_Recordset.CursorLocation = adUseClient
   lrs_Recordset.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set lrs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If lrs_Recordset.State = adStateOpen Then
      If Not lrs_Recordset.EOF Then
         If Not IsNull(lrs_Recordset.fields(0).value) Then
            If lrs_Recordset.fields(0).value <> 0 Then
               MsgBox "You are unable to delete this Platform record as it is referenced elsewhere in the system.", vbExclamation, "Delete"
               GoTo exit_sub
            End If
         End If
      End If
   End If
   
   ReleaseObject lrs_Recordset
   
   'check project has slots then prompt to delete.
   Set lrs_Recordset = Find_Platform_Slots(ms_PlatformID)

   lbln_PlatformSlots = False
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
     'has child records delete them too.
     ls_Msg = "All Slots on this Platform will be deleted too!" + vbNewLine
     lbln_PlatformSlots = True
   Else
     ls_Msg = "Delete this Platform?" + vbCrLf + ms_PlatformName
   End If
    
   If (MsgBox(ls_Msg, vbYesNo + vbExclamation, "Delete Platform") = vbYes) Then
      If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, "Delete Platform") = vbYes) Then
          
         Screen.MousePointer = vbHourglass
         ShowStatus ("Deleting Platform...")
          
         bSavingData = True

          
'          'check project has no slots then delete.
'          Set lrs_Recordset = Find_Platform_Slots(ms_PlatformID)

'          If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
'            'has child records can not delete!
'            MsgBox "There are slots linked to this platform, this platform cannot be deleted.", vbOKOnly + vbExclamation, "Delete Platform"
'          Else
                
         If lbln_PlatformSlots = True Then
            sSql = "DELETE FROM Platform_Slots WHERE Platform_ID = " & SqlChar(ms_PlatformID)
            RWEB_Open
            cnRweb.Execute sSql
            RWEB_Close
         End If
            
            sSql = "DELETE FROM Platforms WHERE Platform_ID = " & SqlChar(ms_PlatformID)
               
            RWEB_Open
            cnRweb.Execute sSql
            RWEB_Close
             
            'refresh treeview
            db_Load_Main
            SetupTreeView
            If Not (mrs_Main.EOF And mrs_Main.BOF) Then
               If mi_AbsPosMain = 1 Then
                 'goto to first
                 mrs_Main.AbsolutePosition = mi_AbsPosMain
                 WhichNode (mrs_Main.fields("Platform_ID").value)
               Else
                 mrs_Main.AbsolutePosition = mi_AbsPosMain - 1
                 WhichNode (mrs_Main.fields("Platform_ID").value)
               End If
            Else
               ls_Msg = "There are no Platforms in the database, would you like to create one?"
                   li_Return = MsgBox(ls_Msg, vbInformation + vbYesNo, "Create Plaform?")
               If (li_Return = vbYes) Then
                  'create a platform and default to that node.
                  ms_Tag = "root"
                  btnAddPlatform_Click
               Else
                   Unload Me
               End If
            End If
               
            
'          End If
          
      
      Else
         WhichNode ms_PlatformID
      End If
   Else
      WhichNode ms_PlatformID
   End If
    
exit_sub:
   bSavingData = False
   ReleaseObject lrs_Recordset
   RWEB_Close
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDeletePlatform_Click"
   Resume exit_sub
End Sub


Private Sub btnDeleteSlot_Click()
'==============================================================================
'Description: Deletes the current selected record.
'
'Date             Programmer     Comments
'15/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim li_TotalSlot As Integer
Dim li_Return As Integer
Dim sSql As String
Dim ls_Msg As String
Dim ls_Values As String
    
   
   Dim strOldReferenceID As String
   Dim strOldPrimaryID As String
   Dim blnOldReference As Boolean
   Dim blnOldPrimary As Boolean
   Dim intOldReference As Integer
   Dim intOldPrimary As Integer
   Dim intCountRecord As Integer
   Dim ldbl_OffsetX_PS As Double
   Dim ldbl_OffsetY_PS As Double
   Dim ldbl_OffsetX_Ref As Double
   Dim ldbl_OffsetY_Ref As Double
   Dim intCounter As Integer
    
    
On Error GoTo err_handler
    
   With mrs_Main
      '.AbsolutePosition = mi_AbsPosMain
      '.ActiveConnection = cnRweb
   End With
   mrs_Main.Filter = "Platform_ID=" & SqlChar(ms_PlatformID)
   mrs_Main.MoveFirst
   intCountRecord = 0
   While Not mrs_Main.EOF
      intCountRecord = intCountRecord + 1
      If mrs_Main.fields("Slot_Number") = -1 Then
         ldbl_OffsetX_Ref = IIf(IsNull(mrs_Main.fields("Offset_X")), 0, mrs_Main.fields("Offset_X"))
         ldbl_OffsetY_Ref = IIf(IsNull(mrs_Main.fields("Offset_Y")), 0, mrs_Main.fields("Offset_Y"))
         intOldReference = intCountRecord
         blnOldReference = True
         strOldReferenceID = mrs_Main.fields("Slot_ID")
      End If
      If mrs_Main.fields("Primary_Slot") = True Then
         ldbl_OffsetX_PS = IIf(IsNull(mrs_Main.fields("Offset_X")), 0, mrs_Main.fields("Offset_X"))
         ldbl_OffsetY_PS = IIf(IsNull(mrs_Main.fields("Offset_Y")), 0, mrs_Main.fields("Offset_Y"))
         intOldPrimary = intCountRecord
         blnOldPrimary = True
         strOldPrimaryID = mrs_Main.fields("Slot_ID")
      End If
      mrs_Main.MoveNext
   Wend
   mrs_Main.Filter = adFilterNone

    
   Set lrs_Recordset = mrs_Main.Clone
         
   lrs_Recordset.Filter = adFilterNone
   lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID)
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      li_TotalSlot = lrs_Recordset.RecordCount
   End If
   lrs_Recordset.Filter = adFilterNone
   Set lrs_Recordset = Nothing
   If chkPrimarySlot.value = 1 And li_TotalSlot > 1 And blnOldReference = False Then
      ls_Msg = "Cannot delete the primary slot, must have at least one reference or primary slot."
      MsgBox ls_Msg, vbExclamation + vbOKOnly, "Delete Slot"
      Exit Sub
   End If
   
   If chkReference.value = 1 And li_TotalSlot > 1 And blnOldPrimary = False Then
      ls_Msg = "Cannot delete the reference slot, must have at least one reference or primary slot."
      MsgBox ls_Msg, vbExclamation + vbOKOnly, "Delete Slot"
      Exit Sub
   End If
   
   '
   If ReferenceMe("Platform_Slots", ms_SlotID) Then
      MsgBox "You are unable to delete this Slot record as it is referenced elsewhere in the system.", vbExclamation, "Delete"
      GoTo exit_sub
   End If
   
   ls_Msg = "Platform: " & ms_PlatformName & vbCrLf & mnod_Current.Text
   If (MsgBox("Delete this Slot?" + vbCrLf + ls_Msg, vbYesNo + vbExclamation, "Delete Slot") = vbYes) Then
      If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, "Delete Slot") = vbYes) Then
          
         Screen.MousePointer = vbHourglass
         ShowStatus ("Deleting Slot...")
         
         bSavingData = True
                
On Error GoTo rollback
         
         RWEB_Open
         cnRweb.BeginTrans
         sSql = "DELETE FROM Platform_Slots WHERE Slot_ID = " & SqlChar(ms_SlotID)

         cnRweb.Execute sSql
         
         'decrement slot count
         Set lrs_Recordset = mrs_Main.Clone
         
         lrs_Recordset.Filter = adFilterNone
         lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID)
         
         li_TotalSlot = 0
         If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
            li_TotalSlot = lrs_Recordset.RecordCount
         End If
         lrs_Recordset.Filter = adFilterNone
         Set lrs_Recordset = Nothing
         
         li_TotalSlot = li_TotalSlot - 1
         
         ls_Values = ""
         If chkPrimarySlot.value = 1 Then
                ls_Values = ", Primary_Slot_ID = null"
         End If
         
         sSql = "Update Platforms" _
                   & " Set Total_Slots =" & li_TotalSlot _
                   & ls_Values _
                   & " Where Platform_ID = " & SqlChar(ms_PlatformID)
                   
         cnRweb.Execute sSql
         'cnRweb.CommitTrans

         'RWEB_Open
         
         'cnRweb.BeginTrans
      
         With mrs_Main
            '.LockType = adLockOptimistic
            .AbsolutePosition = mi_AbsPosMain
            .ActiveConnection = cnRweb
            .Requery
         End With
         mrs_Main.Filter = "Platform_ID=" & SqlChar(ms_PlatformID)

         If ms_SlotID = strOldReferenceID Then
            If Not (ldbl_OffsetX_PS = 0 And ldbl_OffsetX_PS = 0) Then
               intCounter = 0
               mrs_Main.MoveFirst
               intCountRecord = mrs_Main.RecordCount
               Do While (intCounter < intCountRecord)
                  intCounter = intCounter + 1
                  sSql = "Update Platform_Slots set Offset_X = Offset_X - " & ldbl_OffsetX_PS & " where Slot_ID=" & SqlChar(mrs_Main.fields("Slot_ID"))
                  cnRweb.Execute sSql
                  sSql = "Update Platform_Slots set Offset_Y = Offset_Y - " & ldbl_OffsetY_PS & " where Slot_ID=" & SqlChar(mrs_Main.fields("Slot_ID"))
                  cnRweb.Execute sSql
                  'mrs_Main.fields("Offset_X") = mrs_Main.fields("Offset_X") - ldbl_OffsetX_PS
                  'mrs_Main.fields("Offset_Y") = mrs_Main.fields("Offset_Y") - ldbl_OffsetY_PS
                  If intCounter < intCountRecord Then mrs_Main.MoveNext
               Loop
            End If
         End If
         mrs_Main.Filter = adFilterNone
         'mrs_Main.Update
         cnRweb.CommitTrans


rollback:
   If Err.Number <> 0 Then
      cnRweb.RollbackTrans
      Err.Raise Err.Number, , Err.Description
   End If
         
         
On Error GoTo err_handler
         RWEB_Close
         'refresh treeview
         db_Load_Main
         SetupTreeView
         If Not (mrs_Main.EOF And mrs_Main.BOF) Then
            If mi_AbsPosMain = 1 Then
              'goto to first
              mrs_Main.AbsolutePosition = mi_AbsPosMain
              If Not IsNull(mrs_Main.fields("Slot_ID").value) Then
                  WhichNode (mrs_Main.fields("Slot_ID").value)
              Else
                  WhichNode (mrs_Main.fields("Platform_ID").value)
              End If
            Else
               If mrs_Main.RecordCount >= mi_AbsPosMain Then
                  mrs_Main.AbsolutePosition = mi_AbsPosMain
               Else
                  mrs_Main.AbsolutePosition = mrs_Main.RecordCount
               End If
               
               If Not IsNull(mrs_Main.fields("Slot_ID").value) Then
                   WhichNode (mrs_Main.fields("Slot_ID").value)
               Else
                   WhichNode (mrs_Main.fields("Platform_ID").value)
               End If
               
            End If
         Else
            ls_Msg = "There are no Platforms in the database, would you like to create one?"
                li_Return = MsgBox(ls_Msg, vbInformation + vbYesNo, "Create Plaform?")
            If (li_Return = vbYes) Then
               'create a platform and default to that node.
               ms_Tag = "root"
               btnAddPlatform_Click
               
            Else
                Unload Me
            End If
         End If
            
         Screen.MousePointer = vbDefault
         ShowStatus ("Ready")
      Else
         WhichNode ms_SlotID
      End If
   Else
      WhichNode ms_SlotID
   End If
    
exit_sub:
   bSavingData = False
   RWEB_Close
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDeletePlatform_Click"
   Resume exit_sub

End Sub

Private Sub btnOK_Click()
'==============================================================================
'Description: Calls validate data and update record if changes was made
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================
   
Dim lbln_Unload As Boolean
'Dim li_Index As Integer

   On Error GoTo err_handler

   bClosePressed = True
   bCloseMeNow = False
   
   'Platforms

      'If bWriteOK Or Sec_Level = 1 Then
      If (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) Then
         If mblnAddPlatform = True Then
            If ValidationPlatform = True Then
               'Saving new record
               lbln_Unload = InsertPlatform
            End If
         ElseIf mblnAddSlot = True Then
            If ValidationSlot = True Then
            'If ValidationSlot = True And ValidationGeodeticDatum = True Then
               'Saving new record
               lbln_Unload = InsertSlot
            End If
         Else
            'Update existing record
            'lbln_Unload = False
            Select Case ms_Tag
               Case "P"
                  If ValidationPlatform = True Then
                     'Save Record
                     lbln_Unload = UpdateRecordPlatform
                  End If
               Case "S"
                  If ValidationSlot = True Then
                  'If ValidationSlot = True And ValidationGeodeticDatum = True Then
                     'Save Record
                     lbln_Unload = UpdateRecordSlot
                  End If
               Case Else
                  lbln_Unload = True
            End Select
            
            'If lbln_Unload = True Then
            '   Unload Me
            'End If
         
         End If
      Else
         bCloseMeNow = True
      End If
   
   If bCloseMeNow Or lbln_Unload Then
      Unload Me
   End If

exit_sub:
   bClosePressed = False
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnOk_Click"
   Resume exit_sub

End Sub


Private Sub btnProjects_Click()
Dim frm As frmProjectPlatform

   Set frm = New frmProjectPlatform
   frm.Show vbModal

End Sub

Private Sub cboCMeri_Change()
    DataIsChanged = True
End Sub

Private Sub cboCMeri_Click()
    DataIsChanged = True
End Sub

Private Sub cboSlot_Click()
Dim li_Return As Integer
Dim ls_Msg As String
Dim tmpPrimaryChanged As Boolean
Dim tmpDataChanged As Boolean
Dim sOldPrimary As String
Dim lVar As Long

   If bLoadingSlotData Then
      Exit Sub
   End If
   
   tmpPrimaryChanged = mblnPrimarySlotChanged
   
   
   mblnPrimarySlotChanged = False
   
   If cboSlot.DataChanged = True Then
      If Not Len(ms_PrimarySlotID) = 0 Then
         ls_Msg = "Changing the Primary slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
            & "Do you want to proceed with this change?"
         li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Primary Slot Validation")
         'li_Return = vbYes
         If (li_Return = vbYes) Then
            'set up flag to recalculate UTM for all slots.
            mblnPrimarySlotChanged = True
         Else
            'Cancel = True
            mrs_Main.Filter = "Platform_ID=" & SqlChar(mnod_Current.Key)
            sOldPrimary = mrs_Main.fields("Primary_Slot_ID").value
            mrs_Main.Filter = ""
            For lVar = 1 To colSlots.Count
               If colSlots(lVar) = sOldPrimary Then
                  Exit For
               End If
            Next
            bLoadingSlotData = True
            cboSlot.ListIndex = lVar - 1
            bLoadingSlotData = False
            mblnPrimarySlotChanged = False
            cboSlot.DataChanged = False
         End If
      End If
   End If
   
   DataIsChanged = True
   
End Sub


Private Sub ChkPrimarySlot_Click()
'Erwin Modify
   If chkPrimarySlot.value = vbChecked Then
      txtSlot(2).Enabled = False
      txtSlot(3).Enabled = False
'      OptSlotType(0).value = True
      'OptSlotType(1).Value = False

'ER-20141002-05  remark
      'chkPrimarySlot.Enabled = False
      
      OptSlotType(0).Enabled = False
      OptSlotType(1).Enabled = False
      fraSlotType.Enabled = False
      OptSlotType(0).value = True
   Else
      txtSlot(2).Enabled = True
      txtSlot(3).Enabled = True
      'OptSlotType(0).Value = False
      OptSlotType(1).value = True
'ER-20141002-05  remark
      'chkPrimarySlot.Enabled = True
   
      OptSlotType(0).Enabled = True
      OptSlotType(1).Enabled = True
      fraSlotType.Enabled = True
   End If

   DataIsChanged = True
   
End Sub

Private Sub ChkPrimarySlot_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   
Dim lrs_Recordset As ADODB.Recordset
   
'ER-20141002-06  Add variable and nested if condition

Dim ls_Msg As String
Dim li_Return As Integer
Dim intCounter As Integer
   If Button = 1 Then
      'Jika Check Primary
      If chkPrimarySlot.value = vbChecked Then
         'Cek apakah ada Primary yg sudah terdaftar
         mblnExistPrimary = IsPrimaryExist
         'Jika sudah ada Primary
         If mblnExistPrimary Then
            'Cek apakah ada Reference yg terdaftar
            mblnExistReference = IsReferenceExist
            'Jika ada Reference
            If mblnExistReference Then
               'Konfirmasi untuk ganti Primary
               ls_Msg = "Primary slot is already selected." + vbNewLine _
                         & "Do you want to proceed with this change?"
               li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Slot Primary Validation")
               'Ya aktifkan Primary baru
               If (li_Return = vbYes) Then
                  mblnPrimarySlotChanged = True
                  Call setSlotReferenceVisual
                  chkPrimarySlot.DataChanged = True
                  mblnDataChanged = True
                  'Uncheck Primary lama dan ubah namanya , ganti icon
                  For intCounter = 3 To tvwPlatforms.Nodes.Count
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_primary" And tvwPlatforms.Nodes(intCounter).Tag = "S" And tvwPlatforms.Nodes(intCounter).parent.Key = ms_PlatformID Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot"
                     End If
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_primary_in_use" And tvwPlatforms.Nodes(intCounter).Tag = "S" And tvwPlatforms.Nodes(intCounter).parent.Key = ms_PlatformID Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot_in_use"
                     End If
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_primary" And tvwPlatforms.Nodes(intCounter).Tag = "S" And tvwPlatforms.Nodes(intCounter).parent.Key = ms_PlatformID Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot_reference"
                     End If
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_primary_in_use" And tvwPlatforms.Nodes(intCounter).Tag = "S" And tvwPlatforms.Nodes(intCounter).parent.Key = ms_PlatformID Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot_reference_in_use"
                     End If
                  Next
                  'Ganti icon jadi Primary
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary"
                  End If
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use"
                  End If
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary"
                  End If
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use"
                  End If
               'Tidak , batalkan
               ElseIf (li_Return = vbNo) Then
                  chkPrimarySlot.value = vbUnchecked
                  chkPrimarySlot.DataChanged = False
                  mblnDataChanged = False
               End If
            'Jika tidak ada Reference
            ElseIf Not mblnExistReference Then
               'Konfirmasi untuk aktifkan Primary
               ls_Msg = "Changing the Reference slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
                         & "Do you want to proceed with this change?"
               li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Slot Reference Validation")
               'Ya aktifkan Primary baru
               If (li_Return = vbYes) Then
                  mblnPrimarySlotChanged = True
                  Call setSlotReferenceVisual
                  chkPrimarySlot.DataChanged = True
                  mblnDataChanged = True
                  'Uncheck Primary lama dan ubah namanya , ganti icon
                  For intCounter = 3 To tvwPlatforms.Nodes.Count
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_primary" Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot"
                     End If
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_primary_in_use" Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot_in_use"
                     End If
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_primary" Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot_reference"
                     End If
                     If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_primary_in_use" Then
                        tvwPlatforms.Nodes(intCounter).Image = "slot_reference_in_use"
                     End If
                  Next
                  'Ganti icon jadi Primary
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary"
                  End If
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use"
                  End If
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary"
                  End If
                  If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use" Then
                     tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use"
                  End If
               'Tidak , batalkan
               ElseIf (li_Return = vbNo) Then
                  chkPrimarySlot.value = vbUnchecked
                  chkPrimarySlot.DataChanged = False
                  mblnDataChanged = False
               End If
            End If
         ElseIf Not mblnExistPrimary Then
            mblnPrimarySlotChanged = True
            Call setSlotReferenceVisual
            chkPrimarySlot.DataChanged = True
            mblnDataChanged = True
            'Ganti icon jadi Primary
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use"
            End If
         End If
      ElseIf chkPrimarySlot.value = vbUnchecked Then
            mblnExistReference = IsReferenceExist
            If mblnExistReference Then
               mblnPrimarySlotChanged = True
               Call setSlotReferenceVisual
               chkPrimarySlot.DataChanged = True
               mblnDataChanged = True
               'Ganti icon jadi Primary
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot"
               End If
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use"
               End If
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference"
               End If
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use"
               End If
            ElseIf Not mblnExistReference Then
               chkPrimarySlot.value = vbChecked
               MsgBox "There is no Reference slot registered. Could not remove Primary slot."
               Exit Sub
            End If
      End If
   End If
   
End Sub

Private Sub ChkPrimarySlot_Validate(Cancel As Boolean)
Dim li_Return As Integer
Dim ls_Msg As String

   mblnPrimarySlotChanged = False
   If chkPrimarySlot.DataChanged = True Then
      If Not Len(ms_PrimarySlotID) = 0 Then
'         ls_Msg = "Changing the Primary slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
'                & "Do you want to proceed with this change?"
'         li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Primary Slot Validation")
'         If (li_Return = vbYes) Then
'           'set up flag to recalculate UTM for all slots.
'           mblnPrimarySlotChanged = True
'
'           chkReference.value = vbUnchecked     'AS-20140526
'           Call setSlotReferenceVisual
'
'         Else
'            'as primary slot already exist
'            Cancel = True
'            chkPrimarySlot.DataChanged = False
'            mblnPrimarySlotChanged = False
'         End If
      
      Else  'AS-20140526
         mblnPrimarySlotChanged = True
      
      
      End If
   End If
   
End Sub

Sub setSlotReferenceVisual()
'AS-20140526
   
   If Not bUseSlotReference Then Exit Sub

Dim lBackColor As SystemColorConstants

'   If chkReference.value = vbChecked Then
'      chkReference.Enabled = False
'
'      chkPrimarySlot.value = vbUnchecked
'      chkPrimarySlot.Enabled = True
'
'      txtSlot(0).Text = "REFERENCE"
'      txtSlot(1).Text = "-1"
'      txtSlot(2).Text = "0.00000"
'      txtSlot(3).Text = "0.00000"
'      OptSlotType(0).value = True
'
'      lBackColor = vb3DFace
'
'   Else
'      chkReference.Enabled = True
'
'      If (txtSlot(0).Text = "REFERENCE" And txtSlot(1).Text = "-1") Then
'         Dim intNewRegularSlotNumber As Integer
'         Dim strNewRegularSlotName As String
'
'         Dim rsOldPrimarySlot As ADODB.Recordset
'         Set rsOldPrimarySlot = mrs_Main.Clone
'         rsOldPrimarySlot.Filter = "Slot_ID = '" & ms_PrimarySlotID & "'"
'
'         intNewRegularSlotNumber = getLargestSlotNumber() + 1
'         strNewRegularSlotName = rsOldPrimarySlot("Slot_Name") '"New Slot #" & CStr(intNewRegularSlotNumber)
'
'         txtSlot(0).Text = strNewRegularSlotName            'get new slot name
'         txtSlot(1).Text = CStr(intNewRegularSlotNumber)    'get new slot number
'
'
'      End If
'      lBackColor = vbWindowBackground
'   End If
   
   If chkReference.value = vbChecked Then
'ER-20141002-08  remark
      'chkReference.Enabled = False
      'chkPrimarySlot.value = vbUnchecked
      'chkPrimarySlot.Enabled = True
      txtSlot(0).Text = "REFERENCE"
      txtSlot(1).Text = "-1"
      txtSlot(2).Text = "0.00000"
      txtSlot(3).Text = "0.00000"
      OptSlotType(0).value = True
      lBackColor = vb3DFace
   Else
'ER-20141002-08  remark
      'chkReference.Enabled = True
      If (txtSlot(0).Text = "REFERENCE" And txtSlot(1).Text = "-1") Then
         Dim intNewRegularSlotNumber As Integer
         Dim strNewRegularSlotName As String
         Dim rsOldPrimarySlot As ADODB.Recordset
         Set rsOldPrimarySlot = mrs_Main.Clone
         rsOldPrimarySlot.Filter = "Slot_ID = '" & ms_PrimarySlotID & "'"
         intNewRegularSlotNumber = getLargestSlotNumber() + 1
         strNewRegularSlotName = rsOldPrimarySlot("Slot_Name") '"New Slot #" & CStr(intNewRegularSlotNumber)
         txtSlot(0).Text = strNewRegularSlotName            'get new slot name
         txtSlot(1).Text = CStr(intNewRegularSlotNumber)    'get new slot number
      End If
      lBackColor = vbWindowBackground
   End If
   
   txtSlot(0).Enabled = chkReference.value = vbUnchecked
   txtSlot(1).Enabled = chkReference.value = vbUnchecked
   
   'AS-20160424 -- optSlotType only enabled for regular slot. Reference or Primary slot ALWAYS ABSOLUTE.
   'NEED TO CONFIRM OR DISCUSS!!
   'OptSlotType(0).Enabled = chkReference.Value = vbUnchecked
   'OptSlotType(1).Enabled = chkReference.Value = vbUnchecked
   'fraSlotType.Enabled = chkReference.Value = vbUnchecked
   
   fraSlotType.Enabled = (chkReference.value = vbUnchecked) And (chkPrimarySlot.value = vbUnchecked)
   OptSlotType(0).Enabled = fraSlotType.Enabled
   OptSlotType(1).Enabled = fraSlotType.Enabled
   
   txtSlot(0).BackColor = lBackColor
   txtSlot(1).BackColor = lBackColor
End Sub

Private Sub chkReference_Click()
'AS-20140526
   If Not bUseSlotReference Then Exit Sub
   
'   Call setSlotReferenceVisual
End Sub

Private Function getLargestSlotNumber() As Integer
'AS-20140526
If mrs_Main.Clone Is Nothing Then
   getLargestSlotNumber = 0
   Exit Function
End If

Dim result As Integer
result = 0

Dim lrs_Recordset As ADODB.Recordset
Set lrs_Recordset = mrs_Main.Clone
lrs_Recordset.Filter = adFilterNone
lrs_Recordset.Filter = "Platform_ID = '" & ms_PlatformID & "'"
lrs_Recordset.Sort = "Slot_Number desc"

result = lrs_Recordset("Slot_Number")
If result <= 0 Then
   result = 0
End If
getLargestSlotNumber = result
                       
End Function

Private Function getNumberSlotPlatform() As Integer
If mrs_Main.Clone Is Nothing Then
   getNumberSlotPlatform = 0
   Exit Function
End If

Dim result As Integer
result = 0

Dim lrs_Recordset As ADODB.Recordset
Set lrs_Recordset = mrs_Main.Clone
lrs_Recordset.Filter = adFilterNone
lrs_Recordset.Filter = "Platform_ID = '" & ms_PlatformID & "' and Slot_ID <> null"

result = lrs_Recordset.RecordCount
If result <= 0 Then
   result = 0
End If
getNumberSlotPlatform = result
                       
End Function

Private Function IsPrimaryOrReferenceExist() As Boolean
'AS-20140526
If mrs_Main.Clone Is Nothing Then
   IsPrimaryOrReferenceExist = False
   Exit Function
End If

Dim lrs_Recordset As ADODB.Recordset
Set lrs_Recordset = mrs_Main.Clone
lrs_Recordset.Filter = adFilterNone
lrs_Recordset.Filter = "(Platform_ID = '" & ms_PlatformID & "' And Primary_Slot <> 0) Or " & _
                       "(Platform_ID = '" & ms_PlatformID & "' And Slot_Number = -1)"

If lrs_Recordset.RecordCount > 0 Then
   IsPrimaryOrReferenceExist = True
End If

Set lrs_Recordset = Nothing
End Function

'Erwin
Private Function IsPrimaryExist() As Boolean
Dim lrs_Recordset As ADODB.Recordset
   If mrs_Main.Clone Is Nothing Then
      IsPrimaryExist = False
      Exit Function
   End If
   Set lrs_Recordset = mrs_Main.Clone
   lrs_Recordset.Filter = adFilterNone
   lrs_Recordset.Filter = "(Platform_ID = '" & ms_PlatformID & "' And Primary_Slot <> 0) "
   If lrs_Recordset.RecordCount > 0 Then
      IsPrimaryExist = True
   End If
   Set lrs_Recordset = Nothing
End Function

'Erwin
Private Function IsReferenceExist() As Boolean
Dim lrs_Recordset As ADODB.Recordset
   If mrs_Main.Clone Is Nothing Then
      IsReferenceExist = False
      Exit Function
   End If
   Set lrs_Recordset = mrs_Main.Clone
   lrs_Recordset.Filter = adFilterNone
   lrs_Recordset.Filter = "(Platform_ID = '" & ms_PlatformID & "' And Slot_Number = -1)"
   If lrs_Recordset.RecordCount > 0 Then
      IsReferenceExist = True
   End If
   Set lrs_Recordset = Nothing
End Function


Private Sub chkReference_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'AS-20140526
If Not bUseSlotReference Then Exit Sub

Dim blnExist As Boolean
   blnExist = IsPrimaryOrReferenceExist()
   
Dim strCurrentSlotID As String
Dim strPrimarySlotID As String

   strCurrentSlotID = tvwPlatforms.SelectedItem.Key   '"" & mrs_Main("Slot_ID")
   strPrimarySlotID = "" & mrs_Main("Primary_Slot_ID")

'ER-20141002-09  Add variable and nested if condition

Dim ls_Msg As String
Dim li_Return As Integer
Dim adrdummy As Recordset
Dim intLastSlotNumber As Integer
   'Erwin Add
Dim intCounter As Integer
   'Jika Check Reference
   If chkReference.value = vbChecked Then
      'Periksa apakah ada Reference yg sudah terdaftar
      mblnExistReference = IsReferenceExist
      'Jika ada Reference terdaftar
      If mblnExistReference Then
         'Konfirmasi untuk pindah Reference baru
         ls_Msg = "Changing the Reference slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
                   & "Do you want to proceed with this change?"
         li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Slot Reference Validation")
         'Ya pindah ke Reference baru
         If (li_Return = vbYes) Then
            Call setSlotReferenceVisual
            'chkPrimarySlot.value = vbUnchecked
            chkReference.DataChanged = True
            mblnDataChanged = True
            'Uncheck Reference lama dan ubah namanya , ganti icon
            intLastSlotNumber = GetMaxSlotNumberPlatformbyTree(ms_PlatformID)
'            Set adrdummy = mrs_Main.Clone
'            adrdummy.MoveFirst
'            While Not adrdummy.EOF
'               If intLastSlotNumber < adrdummy("Slot_Number") Then
'                  intLastSlotNumber = adrdummy("Slot_Number")
'               End If
'               adrdummy.MoveNext
'            Wend
'            Set adrdummy = Nothing
            intLastSlotNumber = intLastSlotNumber + 1
            For intCounter = 3 To tvwPlatforms.Nodes.Count
               If tvwPlatforms.Nodes(intCounter).Image = "slot_reference" Then
                  tvwPlatforms.Nodes(intCounter).Image = "slot"
                  tvwPlatforms.Nodes(intCounter).Text = "Slot-" & Trim(CStr(intLastSlotNumber)) & " - REFERENCE"
               End If
               If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_in_use" Then
                  tvwPlatforms.Nodes(intCounter).Image = "slot_in_use"
                  tvwPlatforms.Nodes(intCounter).Text = "Slot-" & Trim(CStr(intLastSlotNumber)) & " - REFERENCE"
               End If
               If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_primary" Then
                  tvwPlatforms.Nodes(intCounter).Image = "slot_primary"
                  tvwPlatforms.Nodes(intCounter).Text = "Slot-" & Trim(CStr(intLastSlotNumber)) & " - REFERENCE"
               End If
               If tvwPlatforms.Nodes(intCounter).Image = "slot_reference_primary_in_use" Then
                  tvwPlatforms.Nodes(intCounter).Image = "slot_primary_in_use"
                  tvwPlatforms.Nodes(intCounter).Text = "Slot-" & Trim(CStr(intLastSlotNumber)) & " - REFERENCE"
               End If
            Next
            'Ganti icon jadi Reference
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use"
            End If
            tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Text = "Reference"
         'Tidak , batalkan
         ElseIf (li_Return = vbNo) Then
            chkReference.value = vbUnchecked
            chkReference.DataChanged = False
            mblnDataChanged = False
         End If
      'Belum ada Reference terdaftar
      ElseIf Not mblnExistReference Then
         'Periksa apakah ada Primary yg sudah terdaftar
         mblnExistPrimary = IsPrimaryExist
         'Jika ada Primary terdaftar
         If mblnExistPrimary Then
            'Konfirmasi untuk aktifkan Reference
            ls_Msg = "Changing the Reference slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
                      & "Do you want to proceed with this change?"
            li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Slot Reference Validation")
            'Ya aktifkan Reference baru
            If (li_Return = vbYes) Then
               Call setSlotReferenceVisual
               'chkPrimarySlot.value = vbUnchecked
               chkReference.DataChanged = True
               mblnDataChanged = True
               'Ganti icon jadi Reference
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference"
               End If
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use"
               End If
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary"
               End If
               If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use" Then
                  tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use"
               End If
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Text = "Reference"
            'Tidak , batalkan
            ElseIf (li_Return = vbNo) Then
               chkReference.value = vbUnchecked
               chkReference.DataChanged = False
               mblnDataChanged = False
            End If
         'Jika tak ada Primary terdaftar
         ElseIf Not mblnExistPrimary Then
            chkReference.DataChanged = True
            mblnDataChanged = True
            'Ganti icon jadi Reference
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use"
            End If
            tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Text = "Reference"
         End If
      End If
   'Jika UnCheck Reference
   ElseIf chkReference.value = vbUnchecked Then
      'Periksa apakah ada Primary yg sudah terdaftar
      mblnExistPrimary = IsPrimaryExist
      'Jika ada Primary terdaftar
      If mblnExistPrimary Then
         'Konfirmasi untuk non aktifkan Reference
         ls_Msg = "Changing the Reference slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
                   & "Do you want to proceed with this change?"
         li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Slot Reference Validation")
         'Ya non aktifkan Reference baru
         If (li_Return = vbYes) Then
            Call setSlotReferenceVisual
            'chkPrimarySlot.value = vbUnchecked
            chkReference.DataChanged = True
            mblnDataChanged = True
            Set adrdummy = mrs_Main.Clone
            adrdummy.MoveFirst
            While Not adrdummy.EOF
               If intLastSlotNumber < adrdummy("Slot_Number") Then
                  intLastSlotNumber = adrdummy("Slot_Number")
               End If
               adrdummy.MoveNext
            Wend
            Set adrdummy = Nothing
            intLastSlotNumber = intLastSlotNumber + 1
            'Ganti icon jadi Non Reference
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_in_use"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary"
            End If
            If tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_reference_primary_in_use" Then
               tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Image = "slot_primary_in_use"
            End If
            tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).Text = "Slot-" & Trim(CStr(intLastSlotNumber)) & " - REFERENCE"
         'Tidak , batalkan non aktif
         ElseIf (li_Return = vbNo) Then
            chkReference.value = vbChecked
            chkReference.DataChanged = False
            mblnDataChanged = False
         End If
      'Jika tidak ada Primary terdaftar
      ElseIf Not mblnExistPrimary Then
         'Message tidak boleh non aktifkan Reference
         chkReference.value = vbChecked
         MsgBox "There is no Primary slot registered. Could not remove Reference."
         Exit Sub
      End If
   End If
   
'ER-20141002-10  remark
'   If (blnExist And strCurrentSlotID <> ms_PrimarySlotID) Then
'      ls_Msg = "Changing the Reference slot will recalculate the X & Y offsets for all the slots on the current platform." + vbNewLine _
'                & "Do you want to proceed with this change?"
'         li_Return = MsgBox(ls_Msg, vbExclamation + vbYesNo, "Slot Reference Validation")
'
'      If (li_Return = vbYes) Then
'         Call setSlotReferenceVisual
'         chkPrimarySlot.value = vbUnchecked
'         mblnDataChanged = True
'      Else
'         chkReference.value = vbUnchecked
'         chkReference.DataChanged = False
'      End If
'   Else
'      Call setSlotReferenceVisual
'      mblnDataChanged = True
'   End If

End Sub

Private Sub cmdLayout_Click()
Dim oForm As frmPlatformLayout

   tvwPlatforms_NodeClick Nothing
   If bHasError Then
      Exit Sub
   End If

   Set oForm = New frmPlatformLayout
   oForm.sPlatformID = ms_PlatformID
   mrs_Main.Filter = "Platform_ID=" & SqlChar(ms_PlatformID)
   oForm.sPlatformName = ms_PlatformName & " " & mrs_Main.fields("Platform_Code").value
   mrs_Main.Filter = ""
   oForm.InitForm
   oForm.Show vbModal, Me
   
   ReleaseObject oForm
End Sub

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub cmdPrint_Click()
On Error GoTo err_handler
   
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""PlatformId=" & LCase(Replace(SqlReportChar(ms_PlatformID), "'", "")) & """ ""DefaultReport=Default_Platform_Slot_Location_Detail.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=PlatformSlot"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   
exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuReportDailyOps_Click"
   Resume exit_sub
Resume


'Dim sMsg As String
'Dim sSql As String
'
'   tvwPlatforms_NodeClick Nothing
'   If bHasError Then
'      Exit Sub
'   End If
'   LoadGraph
'   Dim i As Integer
'
'
'        ShowStatus ("Loading Platform Slot Report...")
'        Screen.MousePointer = vbHourglass
'        sSql = ""
'        sSql = "({Platforms.Platform_ID}=" & SqlReportChar(ms_PlatformID) & ")"
'        frmCRViewer.ReportName = "Platforms_Slots.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
''        prgBar.Value = 50
'        Load frmCRViewer
'        frmCRViewer.Caption = "Crystal Reports - Platform Slots Report"
'
''      Set frmCRViewer.oPicHorner = New stdole.StdPicture ' Public oPicHorner As stdole.StdPicture
''      Set frmCRViewer.oPicHorner = picPrint.Picture
'
''        prgBar.Value = 90
'        If frmCRViewer.Retval = ok Then
''            prgBar.Value = 100
'            frmCRViewer.Show vbModal
'        End If
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'
'        'Unload graSlots
'
'        Unload frmCRViewer
'
'        ReleaseObject frmCRViewer
'
''        frmLQCSelect.Enabled = True
''        prgBar.Visible = False
''    End If

End Sub

Private Sub cmdSpider_Click()
Dim oForm As frmPlatformSpider

   tvwPlatforms_NodeClick Nothing
   If bHasError Then
      Exit Sub
   End If

   Set oForm = New frmPlatformSpider
   oForm.sPlatformID = ms_PlatformID
   mrs_Main.Filter = "Platform_ID=" & SqlChar(ms_PlatformID)
   oForm.sPlatformName = ms_PlatformName & " " & mrs_Main.fields("Platform_Code").value
   mrs_Main.Filter = ""
   oForm.InitForm
   oForm.Show vbModal, Me
   
   ReleaseObject oForm

End Sub

Private Sub dbCountry_Change()
    DataIsChanged = True
End Sub

Private Sub dbCountry_Click()
    DataIsChanged = True
End Sub

Private Sub dbProjects_Change()
   DataIsChanged = True
End Sub

Private Sub dbProjects_Click()
   DataIsChanged = True
End Sub

Private Sub Form_Activate()
Dim li_Return As Integer
Dim ls_Msg As String
Dim ls_UOM As String
Static bBeenHere As Boolean

   If bBeenHere Then
      Exit Sub
   End If
   bBeenHere = True
   
   SetupTreeView
   
   lstLegend.View = lvwSmallIcon
   lstLegend.SmallIcons = ImageList1
'ER-20141002-11  remark
'Erwin remark
'   lstLegend.ListItems.Add , , "Primary slot in use", , "slot_primary_in_use"
'   lstLegend.ListItems.Add , , "Slot in use", , "slot_in_use"
'   lstLegend.ListItems.Add , , "Primary slot", , "slot_primary"
'   lstLegend.ListItems.Add , , "Unused slot", , "slot"
   
'ER-20141002-12  modify
'Erwin modify
   lstLegend.ListItems.Add , , "Unused slot", , "slot"
   lstLegend.ListItems.Add , , "Slot in use", , "slot_in_use"
   lstLegend.ListItems.Add , , "Primary slot", , "slot_primary"
   lstLegend.ListItems.Add , , "Primary slot in use", , "slot_primary_in_use"
   lstLegend.ListItems.Add , , "Ref slot", , "slot_reference"
   lstLegend.ListItems.Add , , "Ref slot in use", , "slot_reference_in_use"
'   lstLegend.ListItems.Add , , "Ref Primary slot", , "slot_reference_primary"
'   lstLegend.ListItems.Add , , "Ref Primary slot in use", , "slot_reference_primary_in_use"
'End modify
   
   'no records in the database, create one?
   If (mrs_Main.EOF And mrs_Main.BOF) Then
      If Not ((Sec_Level = Admin_User) Or (Sec_Level = Ops_User)) Then  'Check security
         ls_Msg = "There are no Platforms in the database."
         MsgBox ls_Msg, vbInformation, "Platforms"
         Unload Me
      Else
         ls_Msg = "There are no Platforms in the database, would you like to create one?"
         li_Return = MsgBox(ls_Msg, vbInformation + vbYesNo, "Create Plaform?")
         If (li_Return = vbYes) Then
            'create a platform and default to that node.
            ms_Tag = "root"
            btnAddPlatform_Click
         Else
            Unload Me
         End If
      End If
   Else
      If mblnAddPlatform = True Then
         ms_Tag = "root"
         btnAddPlatform_Click
      Else
        Dim strSlotId As String
        strSlotId = GetCurrentPlatformSlotId()
        If strSlotId <> "" Then
            WhichNode strSlotId
        Else
            WhichNode "FIRST"
        End If
        
        If Not tvwPlatforms.SelectedItem Is Nothing Then
            tvwPlatforms.SelectedItem.EnsureVisible
        End If
      End If
   End If
   
   Select Case UCase(Cur_DisplayUnit)
      Case "METRICUNITS_ID"
         ls_UOM = "m"
      Case "IMPERIALUNITS_ID"
      
      Case "API_UNITS_ID"
      
      Case "CUSTOMUNITS_ID"
      
   End Select
   
End Sub


Private Sub Form_Initialize()
   
   
   db_Load_Main
   db_Load_Country
   db_Load_Projects  'AS-20151228
   Initialise_GeodeticDatum
   
   
   'LoadGraph
End Sub


Private Function InsertPlatform() As Boolean
'==============================================================================
'Description: Insert / Save a new record for Platforms
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================

'Dim bValidation As Boolean
'Dim iPos As Integer

Dim sGUID As String
'Dim sLogoID As String
Dim sSql As String
Dim ls_Country As String
Dim ls_Slot As String
Dim ls_Platform(6) As String
Dim ls_Project As String   'AS-20151228

On Error GoTo err_handler

   Screen.MousePointer = vbHourglass
   ShowStatus ("Saving Platform ...")
   
   bSavingData = True
   
   'mbDataChanged = False
   'initialize units conversion
'   Set cu = New UOM
'   cu.Load
   
   If Len(Trim(dbCountry.Text)) = 0 Then
      ls_Country = "null"
   Else
      ls_Country = SqlChar(dbCountry.Columns(0).value)
   End If
   
   'AS-20151228
   If Len(Trim(dbProjects.Text)) = 0 Then
      ls_Project = "null"
   Else
      ls_Project = SqlChar(dbProjects.Columns(0).value)
   End If
   
   ls_Platform(4) = cu.storeY("Platforms", "Water_Depth", txtPlatform(4))
   
   'Get new key for platform
   sGUID = CreateGUID
         
   sSql = "Insert into Platforms " _
      & "(Platform_ID, Platform_Name, Platform_Code, Platform_Size, " _
      & "Block_No, Project_ID, Country_ID, Water_Depth, Total_Slots, " _
      & "Primary_Slot_ID) " _
      & "Values (" _
      & SqlChar(sGUID) & ", " _
      & SqlChar(txtPlatform(0).Text) & ", " _
      & SqlChar(txtPlatform(1).Text) & ", " _
      & SqlChar(txtPlatform(2).Text) & ", " _
      & SqlChar(txtPlatform(3).Text) & ", " _
      & ls_Project & ", " _
      & ls_Country & ", " _
      & SqlChar(ls_Platform(4)) & ", " _
      & 0 & ", " _
      & " null)"
      
      
   RWEB_Open
   cnRweb.Execute sSql
   bUpdateSketch = True
   RWEB_Close
                
   'refresh treeview
   mblnAddPlatform = False
   db_Load_Main
   SetupTreeView
   WhichNode sGUID
   Me.Caption = "Platform / Slot Details"
   
   mblnAddPlatform = False
   btnAddPlatform.Enabled = True
   btnDeletePlatform.Enabled = True
   tvwPlatforms.Enabled = True
   btnAddSlot.Enabled = True
   btnDeleteSlot.Enabled = True
   
   lblPrimarySlot.Visible = True
   
   'AS-20140526
   If bUseSlotReference Then
      lblPrimarySlot.Visible = False
      cboSlot.Visible = False
   End If
   
   'mbDataChanged = True
   
   InsertPlatform = True

exit_function:
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
    
   RWEB_Close
   bSavingData = False
   Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InsertPlatform"
    Resume exit_function

End Function


Private Function InsertSlot() As Boolean
'==============================================================================
'Description: Insert / Save a new record for Slots
'
'Date             Programmer     Comments
'15/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim li_Count As Long
Dim li_TotalSlot As Long


Dim ls_Fields As String
Dim ls_OffsetX As String
Dim ls_OffsetY As String
Dim ls_PrimarySlotID As String
Dim ls_SlotType As String
Dim sGUID As String

Dim sSql As String

Dim ls_Geo(20) As String
Dim ls_CentralMeridian As String
Dim ls_Ref_Geoid_ID As String
Dim ls_Ref_Speroid_ID As String

On Error GoTo err_handler

   Screen.MousePointer = vbHourglass
   ShowStatus ("Saving Slot ...")
   
   bSavingData = True
   
   'initialize units conversion
'   Set cu = New UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load
   
   'mbDataChanged = False
   
   If chkPrimarySlot.value = 0 Then
      'offset
      If OptSlotType(0).value Then  'Absolute
         ls_SlotType = SlotType_2
      Else
         ls_SlotType = SlotType_1
      End If
      'ls_SlotType = SlotType_1
      'ls_OffsetX = IIf(Len(Trim(txtSlot(2).Text)) = 0, "null", SqlChar(Trim(txtSlot(2).Text)))
      'ls_OffsetY = IIf(Len(Trim(txtSlot(3).Text)) = 0, "null", SqlChar(Trim(txtSlot(3).Text)))
      If IsNull(cu.storeY("Platform_Slots", "Offset_X", txtSlot(2).Text)) Then
         ls_OffsetX = "Null"
      Else
         ls_OffsetX = SqlChar(cu.storeY("Platform_Slots", "Offset_X", txtSlot(2).Text))
      End If
      
      If IsNull(cu.storeY("Platform_Slots", "Offset_Y", txtSlot(3).Text)) Then
         ls_OffsetY = "Null"
      Else
         ls_OffsetY = SqlChar(cu.storeY("Platform_Slots", "Offset_Y", txtSlot(3).Text))
      End If
      
   Else
      'absolute
      ls_SlotType = SlotType_2
      ls_OffsetX = cu.storeY("Platform_Slots", "Offset_X", txtSlot(2).Text)
      ls_OffsetY = cu.storeY("Platform_Slots", "Offset_Y", txtSlot(3).Text)
   End If
   
    If Len(txtGeo(0).Text) > 0 Then
       ls_Geo(0) = IIf(cboHemi.ListIndex = 1, -txtGeo(0), txtGeo(0).Text)
    Else
       ls_Geo(0) = "Null"
    End If
   
    If Len(txtGeo(15).Text) > 0 Then
        ls_Geo(15) = Abs(txtGeo(15).Text)
    Else
        ls_Geo(15) = "Null"
    End If
    
    If Len(txtGeo(17).Text) > 0 Then
        ls_Geo(17) = Abs(txtGeo(17).Text)
    Else
        ls_Geo(17) = "Null"
    End If
    
    If Len(txtGeo(1).Text) > 0 Then
       ls_Geo(1) = IIf(cboMeri.ListIndex = 1, -txtGeo(1).Text, txtGeo(1).Text)
    Else
       ls_Geo(1) = "Null"
    End If

    If Len(txtGeo(14).Text) > 0 Then
       ls_Geo(14) = Abs(txtGeo(14).Text)
    Else
       ls_Geo(14) = "Null"
    End If
    If Len(txtGeo(16).Text) > 0 Then
       ls_Geo(16) = Abs(txtGeo(16).Text)
    Else
       ls_Geo(16) = "Null"
    End If
   
    If Len(txtCentralMeridian.Text) > 0 Then
       ls_CentralMeridian = IIf(cboMeri.ListIndex = 1, -txtCentralMeridian.Text, txtCentralMeridian.Text)
    Else
       ls_CentralMeridian = "Null"
    End If
    
    If Len(txtGeo(2).Text) > 0 Then
       ls_Geo(2) = txtGeo(2).Text
    Else
       ls_Geo(2) = "Null"
    End If
    
    If Len(txtGeo(3).Text) > 0 Then
       ls_Geo(3) = txtGeo(3).Text
    Else
       ls_Geo(3) = "Null"
    End If
    
    If Len(txtGeo(12).Text) > 0 Then
       ls_Geo(12) = txtGeo(12).Text
    Else
       ls_Geo(12) = "Null"
    End If
         
   If Len(Trim(txtSlot(2).Text)) = 0 And Len(Trim(txtSlot(3).Text) = 0) Then
      ls_Ref_Geoid_ID = dflt_Datum_Id
      ls_Ref_Speroid_ID = dflt_Ellipsoid_Id
   Else
      ls_Ref_Geoid_ID = IIf(Len(tdbgEllipsoid.Columns(5).value) = 0, "Null", tdbgEllipsoid.Columns(5).value)
      ls_Ref_Speroid_ID = IIf(Len(tdbgEllipsoid.Columns(4).value) = 0, "Null", tdbgEllipsoid.Columns(4).value)
   End If
   
On Error GoTo rollback
   chkReference.Enabled = True
   RWEB_Open
   
   cnRweb.BeginTrans
   
   'YFC 20260209 Add Calculate Northing (Hemisphere)
   Dim dblNorthing As Double
   dblNorthing = 0
   If Not ls_Geo(3) = Null Or ls_Geo(3) <> "" Then
      If cboNHemi.Text = "S" Then
         dblNorthing = -1 * CDbl(ls_Geo(3))
      Else
         dblNorthing = CDbl(ls_Geo(3))
      End If
   End If
   
   
   'Get new key for platform
   sGUID = CreateGUID
   
   sSql = "Insert into Platform_Slots " _
         & "(Slot_ID, Platform_ID, Slot_Name, Slot_Number, Primary_Slot, " _
         & "Offset_X, Offset_Y, Slot_Type, " _
         & "Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, " _
         & "Easting, Northing, UTM_Zone, Central_Meridian, " _
         & "Ref_Geoid_ID, Ref_Speroid_ID) " _
         & "Values (" _
         & SqlChar(sGUID) & ", " _
         & SqlChar(Trim(ms_PlatformID)) & ", " _
         & SqlChar(Trim(txtSlot(0).Text)) & ", " _
         & SqlChar(Trim(txtSlot(1).Text)) & ", " _
         & chkPrimarySlot.value & ", " & ls_OffsetX & ", " & ls_OffsetY & ", " & SqlChar(ls_SlotType) & ", " _
         & ls_Geo(0) & ", " & ls_Geo(15) & ", " & ls_Geo(17) & ", " & ls_Geo(1) & ", " & ls_Geo(14) & ", " & ls_Geo(16) & ", " & ls_Geo(2) & ", " & dblNorthing & ", " & ls_Geo(12) & ", " _
         & ls_CentralMeridian & ", " & ls_Ref_Geoid_ID & ", " & ls_Ref_Speroid_ID & ")"
         
   cnRweb.Execute sSql
   'Increment slot count
   Set lrs_Recordset = mrs_Main.Clone
   
   lrs_Recordset.Filter = adFilterNone
   lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID)
   
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      If IsNull(lrs_Recordset.fields("Slot_ID").value) Then
         li_TotalSlot = 0
      Else
         li_TotalSlot = lrs_Recordset.RecordCount
      End If
   End If
   
   li_TotalSlot = li_TotalSlot + 1
   
   'update slot_ID in Platform table for Primary slot
   If IsNull(lrs_Recordset.fields("Primary_Slot_ID").value) Then
      If chkPrimarySlot.value = vbChecked Then
         ls_Fields = ", Primary_Slot_ID = " & SqlChar(sGUID)
      'Else
      '   ls_Fields = ", Primary_Slot_ID = null"
      End If
   Else
      'warning msg as primary slot already exist
      If mblnPrimarySlotChanged = True Then
         ls_Fields = ", Primary_Slot_ID = " & SqlChar(sGUID)
      Else
         ls_Fields = ""
      End If
   End If

   sSql = "Update Platforms" _
          & " Set Total_Slots =" & li_TotalSlot _
          & ls_Fields _
          & " Where Platform_ID = " & SqlChar(ms_PlatformID)
   
   cnRweb.Execute sSql
   
   
   If mblnPrimarySlotChanged = True Then
      'remove/change to offset.
      sSql = "Update Platform_slots" _
            & " Set Primary_Slot = 0" _
            & ", Offset_X = null" _
            & ", Offset_Y = null" _
            & ", Slot_type =" & SqlChar(SlotType_1) _
            & " Where Slot_ID = " & SqlChar(ms_PrimarySlotID)
            
      cnRweb.Execute sSql
   End If
   
   cnRweb.CommitTrans
   mblnPrimarySlotChanged = False
   bUpdateSketch = True
   
   lrs_Recordset.Filter = adFilterNone
   Set lrs_Recordset = Nothing
   
   'ms_SlotID = sGUID
   tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).EnsureVisible
   
rollback:
   If Err.Number > 0 Then
      cnRweb.RollbackTrans
      'RWEB_Close
      Err.Raise Err.Number, , Err.Description
   End If
   
On Error GoTo err_handler

   RWEB_Close
   
   'refresh treeview
   mblnAddSlot = False
   db_Load_Main
   SetupTreeView
   WhichNode sGUID
   Me.Caption = "Platform / Slot Details"
   
   mblnAddSlot = False
   btnAddPlatform.Enabled = True
   btnDeletePlatform.Enabled = True
   tvwPlatforms.Enabled = True
   btnAddSlot.Enabled = True
   btnDeleteSlot.Enabled = True
   
   
   'mbDataChanged = True
   
   InsertSlot = True

exit_function:
   RWEB_Close
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   bSavingData = False
   Exit Function
   
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InsertSlot"
    Resume exit_function

End Function


Private Function getSlotNodeText(slot_number As String, slot_name As String) As String
'AS-20140526
'centralized naming for slot node text
   getSlotNodeText = "Slot-" & slot_number & " - " & slot_name
End Function

Private Sub SetupTreeView()
'==============================================================================
'Description: Sets up the tree view with platform and slots
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lnod_X As Node
Dim ls_PlatformNodeKey As String
Dim ls_PlatformName As String
Dim ls_PrevPlatformName As String

Dim ls_SlotNodeKey As String
Dim ls_SlotName As String
Dim ls_SlotNumber As String
Dim ls_SlotNodeLabel As String
Dim sImage As String

Dim lrs_Recordset As ADODB.Recordset
  
On Error GoTo err_handler
   
   'Setup tree
   Set tvwPlatforms.ImageList = ImageList1
   tvwPlatforms.Nodes.Clear
   'Set mnod_Current = Nothing
   
   'Add a Root Node
   Set lnod_X = tvwPlatforms.Nodes.Add(, , "root", "Platforms", "platform") '"POpen")
   lnod_X.Tag = "root"
   lnod_X.Expanded = True
   
   'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
         
   Set lrs_Recordset = mrs_Main
   cmdLayout.Enabled = False
   cmdSpider.Enabled = False
   cmdPrint.Enabled = False

   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      cmdLayout.Enabled = True
      cmdSpider.Enabled = True
      cmdPrint.Enabled = True
      'Add nodes to tree
      lrs_Recordset.MoveFirst
      ls_PlatformNodeKey = lrs_Recordset.fields("Platform_ID").value
      ls_PlatformName = lrs_Recordset.fields("Platform_Name").value
      ls_PrevPlatformName = ""
      
      While Not lrs_Recordset.EOF
         If StrComp(UCase(ls_PrevPlatformName), UCase(ls_PlatformName)) <> 0 Then
            '====================
            'Add Platforms to root
            '====================
            If Not IsNull(lrs_Recordset.fields("Slot_ID").value) Then
              Set lnod_X = tvwPlatforms.Nodes.Add("root", tvwChild, ls_PlatformNodeKey, ls_PlatformName, "platform") '"POpen")
              ls_SlotNodeKey = lrs_Recordset.fields("Slot_ID").value
              ls_SlotName = lrs_Recordset.fields("Slot_Name").value
              ls_SlotNumber = lrs_Recordset.fields("Slot_Number").value
              'ls_SlotNodeLabel = "Slot-" & ls_SlotNumber & " - " & ls_SlotName
              ls_SlotNodeLabel = getSlotNodeText(ls_SlotNumber, ls_SlotName)
              
              'AS-20140526
              If bUseSlotReference Then
                  If ls_SlotNumber = -1 Then
                     ls_SlotNodeLabel = "Reference"
                  End If
              End If
              
              lnod_X.Tag = "P"
              lnod_X.Expanded = True
              'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
              
              'ER-20141002-01   Change Legend Slot
              '====================
              'Add first slot to Platform
              '====================
              sImage = "slot"
              If (bUseSlotReference And lrs_Recordset.fields("Slot_Number").value = -1) Then
                  sImage = sImage & "_reference"
              End If
              If lrs_Recordset.fields("Primary_Slot").value = True Then
                  sImage = sImage & "_primary"
              End If
              If SlotInUse(lrs_Recordset.fields("Slot_ID").value) Then
                  sImage = sImage & "_in_use"
              End If
              
              
'ER-20141002-02  Remark by Erwin
              '====================
              'Add first slot to Platform
              '====================
'              If lrs_Recordset.fields("Primary_Slot").value <> 0 Or (bUseSlotReference And lrs_Recordset.fields("Slot_Number").value = -1) Then      'AS-20140526
'              'If lrs_Recordset.fields("Primary_Slot").value <> 0 Then
'                  sImage = "slot_primary"
'              Else
'                  sImage = "slot"
'              End If
'              If SlotInUse(lrs_Recordset.fields("Slot_ID").value) Then
'                  sImage = sImage & "_in_use"
'              End If
              Set lnod_X = tvwPlatforms.Nodes.Add(ls_PlatformNodeKey, tvwChild, ls_SlotNodeKey, ls_SlotNodeLabel, sImage)
              lnod_X.Tag = "S"
              'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
            Else
              Set lnod_X = tvwPlatforms.Nodes.Add("root", tvwChild, ls_PlatformNodeKey, ls_PlatformName, "platform")  '"PClosed")
              lnod_X.Tag = "P"
              'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
            End If
            
         Else

'ER-20141002-13  modify
            '====================
            'Add subsequent slots to Platform
            '====================
              sImage = "slot"
              If (bUseSlotReference And lrs_Recordset.fields("Slot_Number").value = -1) Then
                  sImage = sImage & "_reference"
              End If
              If lrs_Recordset.fields("Primary_Slot").value = True Then
                  sImage = sImage & "_primary"
              End If
              If SlotInUse(lrs_Recordset.fields("Slot_ID").value) Then
                  sImage = sImage & "_in_use"
              End If
              
'ER-20141002-14  remark
'            If lrs_Recordset.fields("Primary_Slot").value <> 0 Or (bUseSlotReference And lrs_Recordset.fields("Slot_Number").value = -1) Then      'AS-20140526
'            'If lrs_Recordset.fields("Primary_Slot").value <> 0 Then
'               sImage = "slot_primary"
'            Else
'               sImage = "slot"
'            End If
'            If SlotInUse(lrs_Recordset.fields("Slot_ID").value) Then
'               sImage = sImage & "_in_use"
'            End If
            
            Set lnod_X = tvwPlatforms.Nodes.Add(ls_PlatformNodeKey, tvwChild, ls_SlotNodeKey, ls_SlotNodeLabel, sImage)
            lnod_X.Tag = "S"
            'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
         End If
         
         ls_PrevPlatformName = lrs_Recordset.fields("Platform_Name").value
         lrs_Recordset.MoveNext
         If Not (lrs_Recordset.EOF) Then
            ls_PlatformNodeKey = lrs_Recordset.fields("Platform_ID").value
            ls_PlatformName = lrs_Recordset.fields("Platform_Name").value
            If Not IsNull(lrs_Recordset.fields("Slot_ID").value) Then
               ls_SlotNodeKey = lrs_Recordset.fields("Slot_ID").value
               ls_SlotName = lrs_Recordset.fields("Slot_Name").value
               ls_SlotNumber = lrs_Recordset.fields("Slot_Number").value
               'ls_SlotNodeLabel = "Slot-" & ls_SlotNumber & " - " & ls_SlotName
               ls_SlotNodeLabel = getSlotNodeText(ls_SlotNumber, ls_SlotName)
               
               'AS-20140526
              If bUseSlotReference Then
                  If ls_SlotNumber = -1 Then
                     ls_SlotNodeLabel = "Reference"
                  End If
              End If
            End If
         End If
      Wend
      
   End If
   
exit_sub:
    RWEB_Close
    
    Set lnod_X = Nothing
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupTreeView"
    Resume exit_sub

End Sub


Public Function InitForm(Optional psMode As String) As Boolean
'==============================================================================
'Description: Sets up and initialises the form.
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================


Dim bAllOK As Boolean
Dim X As Variant

   On Error GoTo err_handler
   bUpdateSketch = False
   
   psMode = UCase(psMode)
    
   If psMode = "NEW" Then
      mblnAddPlatform = True
   Else
      mblnAddPlatform = False
   End If
    
   'Initialize units conversion
   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
  
    
   X = cu.getX("Platforms", "Water_Depth", 0)
   'lblWaterDepth.Caption = lblWaterDepth.Caption & " (" & cu.Label & ")"
   lblWaterDepth.Caption = Replace(lblWaterDepth.Caption, "(units)", "(" & cu.Label & ")", 1)
    
   X = cu.getX("Platform_Slots", "Offset_X", 0)
   lblOffsetX.Caption = Replace(lblOffsetX.Caption, "(units)", "(" & cu.Label & ")", 1)
    
   X = cu.getX("Platform_Slots", "Offset_Y", 0)
   lblOffsetY.Caption = Replace(lblOffsetY.Caption, "(units)", "(" & cu.Label & ")", 1)
    
   bAllOK = True

exit_sub:
   'Set cu = Nothing
   InitForm = bAllOK
   
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitForm"
   bAllOK = False
   Resume exit_sub

End Function


Private Sub Form_Load()
Dim oBWriteOK As Boolean

   'AS-20140526
   If bUseSlotReference Then
      lblPrimarySlot.Visible = False
      cboSlot.Visible = False
   End If
   
   FontFormControls Me
   
   Me.Width = (Me.Width - Me.ScaleWidth) + tvwPlatforms.Width + FrameUTM.Width + (Screen.TwipsPerPixelX * (8 * 3))
   
   'Backup security
   oBWriteOK = bWriteOK
   bWriteOK = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
   
   LockFormControls Me
   
   'Restore security
   bWriteOK = oBWriteOK
   
   'btnCancel.Enabled = True
   btnOk.Enabled = True
   tvwPlatforms.Enabled = True
   
   On Error GoTo errhandler
   'Add YFC 20241123 (Update Satuan di Nothing (Offset X) dan Easting (Offset Y) sesuai setting field units)
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
'   Label15.Caption = Replace(Label15.Caption, "(x)", "(" & cu.Label("Platform_Slots", "Offset_Y") & ")") 'For Easting Offset Y Assumsi
'   label16.Caption = Replace(label16.Caption, "(x)", "(" & cu.Label("Platform_Slots", "Offset_X") & ")") 'For Northing Offset X Assumsi
   
   Label15.Caption = Replace(Label15.Caption, "(x)", "(m)") 'Update Hardcode
   Label16.Caption = Replace(Label16.Caption, "(x)", "(m)") 'Update Hardcode
   
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   
errhandler:
   Label15.Caption = Replace(Label15.Caption, "(x)", "(m)") 'For Easting Offset Y Assumsi
   Label16.Caption = Replace(Label16.Caption, "(x)", "(m)") 'For Northing Offset X Assumsi
   
   Exit Sub
End Sub


Private Sub Form_Resize()
   btnCancel.Enabled = True 'DI (force showing the cancel button)
   
   lstLegend.Left = (Screen.TwipsPerPixelX * 8)
   lstLegend.Width = tvwPlatforms.Width
   lstLegend.Top = Me.ScaleHeight - lstLegend.Height - (Screen.TwipsPerPixelY * 8)
   
   tvwPlatforms.Left = (Screen.TwipsPerPixelX * 8)
   tvwPlatforms.Top = (Screen.TwipsPerPixelY * 11)
   'tvwPlatforms.Height = Me.ScaleHeight - (Screen.TwipsPerPixelY * 19)
   tvwPlatforms.Height = lstLegend.Top - tvwPlatforms.Top - (Screen.TwipsPerPixelY * 2)
   
   If btnCancel.Enabled Then
      btnCancel.Top = Me.ScaleHeight - btnCancel.Height - (Screen.TwipsPerPixelY * 8)
      btnCancel.Left = Me.ScaleWidth - btnCancel.Width - (Screen.TwipsPerPixelX * 8)
   Else
      btnCancel.Visible = False
   End If
   
   btnOk.Top = Me.ScaleHeight - btnOk.Height - (Screen.TwipsPerPixelY * 8)
   If btnCancel.Visible Then
      btnOk.Left = btnCancel.Left - btnOk.Width - (Screen.TwipsPerPixelX * 8)
   Else
      btnOk.Left = Me.ScaleWidth - btnOk.Width - (Screen.TwipsPerPixelX * 8)
   End If
   
   cmdLayout.Top = btnOk.Top
   cmdLayout.Left = FramePlatform.Left
    
   cmdSpider.Top = btnOk.Top
   cmdSpider.Left = cmdLayout.Left + cmdLayout.Width + (Screen.TwipsPerPixelX * 8)
    
   cmdPrint.Top = btnOk.Top
   cmdPrint.Left = cmdSpider.Left + cmdSpider.Width + (Screen.TwipsPerPixelX * 8)

   FramePlatform.Top = (Screen.TwipsPerPixelY * 5)
   FramePlatform.Left = tvwPlatforms.Left + tvwPlatforms.Width + (Screen.TwipsPerPixelX * 8)
   
   FrameSlot.Move FramePlatform.Left, FramePlatform.Top
   
   FrameUTM.Left = FrameSlot.Left
   FrameUTM.Top = FrameSlot.Top + FrameSlot.Height + (Screen.TwipsPerPixelY * 8)
   
   btnAddPlatform.Left = Me.ScaleWidth - btnAddPlatform.Width - (Screen.TwipsPerPixelX * 8)
   btnAddPlatform.Top = (Screen.TwipsPerPixelY * 11)
   
   btnDeletePlatform.Move btnAddPlatform.Left, btnAddPlatform.Top + btnAddPlatform.Height + (Screen.TwipsPerPixelY * 8)
   btnAddSlot.Move btnAddPlatform.Left, btnDeletePlatform.Top + btnDeletePlatform.Height + (Screen.TwipsPerPixelY * 8)
   btnDeleteSlot.Move btnAddPlatform.Left, btnAddSlot.Top + btnAddSlot.Height + (Screen.TwipsPerPixelY * 8)
   btnProjects.Move btnAddPlatform.Left, btnDeleteSlot.Top + btnDeleteSlot.Height + (Screen.TwipsPerPixelY * 8)

    'btnCancel.Enabled = False
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
   ReleaseObject cu
   ReleaseObject colSlots
End Sub


Private Sub OptSlotType_Click(index As Integer)
Dim bEnableXY As Boolean
Dim bEnableUTM As Boolean
Dim lXYBackColor As SystemColorConstants
Dim lUTMBackColor As SystemColorConstants

   Select Case index
      Case 0   'Primary slot &  Absolute
         bEnableXY = False
         lXYBackColor = vb3DFace
      
         'Enable UTM
         bEnableUTM = True
         lUTMBackColor = vbWindowBackground
         
      Case 1   'Offset
         bEnableXY = True
         lXYBackColor = vbWindowBackground
         
         'Disable UTM
         bEnableUTM = False
         lUTMBackColor = vb3DFace
   End Select
   
   'Override for Security
   If Not ((Sec_Level = Admin_User) Or (Sec_Level = Ops_User)) Then
      bEnableXY = False
      lXYBackColor = vb3DFace
      bEnableUTM = False
      lUTMBackColor = vb3DFace
   End If

   'Slot X/Y
   txtSlot(2).Enabled = bEnableXY
   txtSlot(3).Enabled = bEnableXY
   txtSlot(2).BackColor = lXYBackColor
   txtSlot(3).BackColor = lXYBackColor
   
   'UTM
   FrameUTM.Enabled = bEnableUTM
   
   Label36.Enabled = bEnableUTM
   Label37.Enabled = bEnableUTM
   Label38.Enabled = bEnableUTM
   Label13.Enabled = bEnableUTM
   Label14.Enabled = bEnableUTM
   Label15.Enabled = bEnableUTM
   Label16.Enabled = bEnableUTM
   Label2.Enabled = bEnableUTM
   Label5.Enabled = bEnableUTM
   Label40.Enabled = bEnableUTM
   
   txtGeo(0).Enabled = bEnableUTM
   txtGeo(1).Enabled = bEnableUTM
   txtGeo(15).Enabled = bEnableUTM
   txtGeo(14).Enabled = bEnableUTM
   txtGeo(17).Enabled = bEnableUTM
   txtGeo(16).Enabled = bEnableUTM
   
   txtGeo(2).Enabled = bEnableUTM
   txtGeo(3).Enabled = bEnableUTM
   txtGeo(12).Enabled = bEnableUTM
   
   txtGeo(0).BackColor = lUTMBackColor
   txtGeo(1).BackColor = lUTMBackColor
   txtGeo(15).BackColor = lUTMBackColor
   txtGeo(14).BackColor = lUTMBackColor
   txtGeo(17).BackColor = lUTMBackColor
   txtGeo(16).BackColor = lUTMBackColor
   
   txtGeo(2).BackColor = lUTMBackColor
   txtGeo(3).BackColor = lUTMBackColor
   txtGeo(12).BackColor = lUTMBackColor
   
   cboHemi.Enabled = bEnableUTM
   cboMeri.Enabled = bEnableUTM
   cboNHemi.Enabled = bEnableUTM
   
   cboHemi.BackColor = lUTMBackColor
   cboMeri.BackColor = lUTMBackColor
   cboNHemi.BackColor = lUTMBackColor
   
   
   tdbgEllipsoid.Enabled = bEnableUTM
   tdbgEllipsoid.BackColor = lUTMBackColor
   tdbgEllipsoid.ForeColor = IIf(tdbgEllipsoid.Enabled, vbWindowText, vbGrayText)
   tdbgEllipsoid.HeadForeColor = IIf(tdbgEllipsoid.Enabled, vbButtonText, vbGrayText)
   
   cmdGeo2Utm.Enabled = bEnableUTM
   cmdUtm2Geo.Enabled = bEnableUTM
   
   DataIsChanged = True
   
End Sub


Private Sub tvwPlatforms_Click()
Dim oNode As MSComctlLib.Node
Dim lnod_X As Node
'Dim li_ChildCount As Integer
Dim li_Index As Integer
Dim ls_Nodekey As String
Dim lvar_Ellipsoid_Id As VariantTypeConstants
Dim lvar_Datum_Id As VariantTypeConstants

Dim ls_PrimarySlotID As String

Dim X As Variant

   If bInNodeClick Then
      bInNodeClick = False
      Exit Sub
   End If
   
   On Error GoTo err_handler
   Set oNode = tvwPlatforms.HitTest(sMouseX, sMouseY)
   
   tvwPlatforms_NodeClick oNode
'   If Not (mblnAddPlatform = True Or mblnAddSlot = True) Then
'      If tvwPlatform_BeforeNodeClick = False Then
'         'User has not made a conversion after changes to fields
'         tvwPlatforms.SelectedItem = mnod_Current
'         Exit Sub
'      End If
'   End If
'
'   If mblnAddPlatform = True Then
'      If ValidationPlatform = True Then
'         'Saving new record
'         InsertPlatform
'         'Set Node = tvwPlatforms.SelectedItem
'      Else
'         GoTo exit_sub
'      End If
'   End If
'
'   If mblnAddSlot = True Then
'      If ValidationSlot = True Then
'         'If ValidationSlot = True And ValidationGeodeticDatum = True Then
'         'Saving new record
'         InsertSlot
'      Else
'         GoTo exit_sub
'      End If
'   End If
'
'   'initialize units conversion
'   Set cu = New UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load
'
'   mblnUTMToGeo = False
'   mblnGeoToUTM = False
'   mblnEllipsoidSelectionChanged = False
'   mblnFirstEnterOffset = False
'   mblnDataChanged = False
'   'If Not mnod_Current Is Nothing Then
'   '   mnod_Current.BackColor = &H80000005
'   'End If
'
'   If Not oNode Is Nothing Then
'      Set lnod_X = oNode
'   Else
'      GoTo exit_sub
'   End If
'
'   'lnod_X.Selected = True
'   'Set tvwPlatforms.SelectedItem = lnod_X
'   tvwPlatforms.Nodes(lnod_X.Key).Selected = True
'   ls_Nodekey = lnod_X.Key
'   ms_Tag = lnod_X.Tag
'   'lnod_X.BackColor = &H8000000F
'   Set mnod_Current = lnod_X
'
'   TabOrder
'
'   Select Case lnod_X.Tag
'
'      Case "root"
'         'set current display record inactive.
'         FramePlatform.Visible = False
'         FrameSlot.Visible = False
'         FrameUTM.Visible = False
'         btnAddPlatform.Enabled = True
'         btnAddSlot.Enabled = False
'         btnDeletePlatform.Enabled = False
'         btnDeleteSlot.Enabled = False
'
'      Case "P"
'         FramePlatform.Visible = True
'         btnDeleteSlot.Enabled = False
'         btnAddSlot.Enabled = True
'         'btnDeletePlatform.Enabled = True
'         btnAddPlatform.Enabled = True
'         FrameSlot.Visible = False
'         FrameUTM.Visible = False
''         If lnod_X.Children > 0 Then
''            btnDeletePlatform.Enabled = False
''         Else
'            btnDeletePlatform.Enabled = True
''         End If
'
'         mrs_Main.MoveFirst
'         mrs_Main.Find "Platform_ID =" & SqlChar(ls_Nodekey), , , 0
'         mi_AbsPosMain = mrs_Main.AbsolutePosition
'         mrs_Main.MoveFirst
'         mrs_Main.Filter = adFilterNone
'         mrs_Main.Filter = "Platform_ID =" & SqlChar(ls_Nodekey)
'         If Not (mrs_Main.EOF And mrs_Main.BOF) Then
'            'should always have a record.
'            txtPlatform(0).Text = mrs_Main.Fields("Platform_Name").Value
'            txtPlatform(1).Text = mrs_Main.Fields("Platform_Code").Value
'            txtPlatform(2).Text = mrs_Main.Fields("Platform_Size").Value
'            txtPlatform(3).Text = mrs_Main.Fields("Block_No").Value
'            'txtPlatform(4).Text = mrs_Main.Fields("Water_Depth").Value
'
'            x = cu.getX("Platforms", "Water_Depth", mrs_Main.Fields("Water_Depth").Value)
'            'lblWaterDepth.Caption = Replace(lblWaterDepth.Caption, "(units)", "(" & cu.Label & ")", 1)
'            txtPlatform(4) = IIf(IsNull(x), "", Format(x, "#0.00"))
'            txtPlatform(4).Tag = txtPlatform(4).Text
'
'            txtPlatform(5).Text = mrs_Main.Fields("Total_Slots").Value
'            ls_PrimarySlotID = IIf(IsNull(mrs_Main.Fields("Primary_Slot_ID").Value), "", mrs_Main.Fields("Primary_Slot_ID").Value)
'
'            For li_Index = 0 To txtPlatform.Count - 1
'               txtPlatform(li_Index).DataChanged = False
'            Next
'
'            xCountry(0, 0) = IIf(IsNull(mrs_Main.Fields("Country_ID").Value), "", mrs_Main.Fields("Country_ID").Value)
'            Set dbCountry.Array = xCountry
'            dbCountry.Rebind
'
'            dbCountry.DataChanged = False
'
'            ms_PlatformName = mrs_Main.Fields("Platform_Name").Value
'            ms_PlatformID = mrs_Main.Fields("Platform_ID").Value
'            mi_TotalSlots = CInt(mrs_Main.Fields("Total_Slots").Value)
'            ms_PrimarySlotID = ls_PrimarySlotID
'         End If
'
'         mrs_Main.Filter = adFilterNone
'
'         db_Load_Slot ms_PlatformID, ls_PrimarySlotID
'
'         dbSlot.DataChanged = False
'
'      Case "S"
'         FramePlatform.Visible = False
'         FrameSlot.Visible = True
'         FrameUTM.Visible = True
'         btnDeleteSlot.Enabled = True
'         btnDeletePlatform.Enabled = False
'         btnAddPlatform.Enabled = False
'         'determine current platform ID
'         'ms_PlatformID = lnod_X.parent.Key
'         mrs_Main.MoveFirst
'         mrs_Main.Find "Slot_ID =" & SqlChar(ls_Nodekey), , , 0
'         mi_AbsPosMain = mrs_Main.AbsolutePosition
'         mrs_Main.MoveFirst
'         mrs_Main.Filter = adFilterNone
'         mrs_Main.Filter = "Slot_ID =" & SqlChar(ls_Nodekey)
'         If Not (mrs_Main.EOF And mrs_Main.BOF) Then
'            'should always have a record.
'
'            If mrs_Main.Fields("Primary_Slot").Value = 0 Then
'               ChkPrimarySlot.Value = 0
'               'OptSlotType(0).Value = False
'               OptSlotType(1).Value = True
'
'               FrameUTM.Enabled = True
'            Else
'               ChkPrimarySlot.Value = 1
'               OptSlotType(0).Value = True
'               'OptSlotType(1).Value = False
'
'               'only allow to enter UTM offset are zeros
'               FrameUTM.Enabled = True
'            End If
'
'            txtSlot(0).Text = mrs_Main.Fields("Slot_Name").Value
'            txtSlot(1).Text = mrs_Main.Fields("Slot_Number").Value
'            'txtSlot(2).Text = IIf(IsNull(mrs_Main.Fields("Offset_X").Value), "", mrs_Main.Fields("Offset_X").Value)
'            'txtSlot(3).Text = IIf(IsNull(mrs_Main.Fields("Offset_Y").Value), "", mrs_Main.Fields("Offset_Y").Value)
'
'            x = cu.getX("Platform_Slots", "Offset_X", mrs_Main.Fields("Offset_X").Value)
'            txtSlot(2) = IIf(IsNull(x), "", Format(x, "#0.000"))
'            txtSlot(2).Tag = txtSlot(2).Text
'
'            x = cu.getX("Platform_Slots", "Offset_Y", mrs_Main.Fields("Offset_Y").Value)
'            txtSlot(3) = IIf(IsNull(x), "", Format(x, "#0.000"))
'            txtSlot(3).Tag = txtSlot(3).Text
'
'            For li_Index = 0 To txtSlot.Count - 1
'               txtSlot(li_Index).DataChanged = False
'            Next
'
'            If Len(Trim(txtSlot(2).Text)) <> 0 And Len(Trim(txtSlot(3).Text)) <> 0 Then
'               ChkPrimarySlot.Enabled = True
'            ElseIf Len(Trim(txtSlot(2).Text)) = 0 Or Len(Trim(txtSlot(3).Text)) = 0 Then
'               mblnFirstEnterOffset = True
'               ChkPrimarySlot.Enabled = False
'            End If
'
'            ChkPrimarySlot.DataChanged = False
'
'            If IsNull(mrs_Main.Fields("Ref_Speroid_ID")) Then
'               lvar_Ellipsoid_Id = dflt_Ellipsoid_Id
'            Else
'               lvar_Ellipsoid_Id = mrs_Main.Fields("Ref_Speroid_ID")
'            End If
'
'            If IsNull(mrs_Main.Fields("Ref_Geoid_ID")) Then
'               lvar_Datum_Id = dflt_Datum_Id
'            Else
'               lvar_Datum_Id = mrs_Main.Fields("Ref_Geoid_ID")
'            End If
'
'            GetGeodeticDatum lvar_Ellipsoid_Id, lvar_Datum_Id
'
''            txtGeo(0).Text = IIf(IsNull(mrs_Main.Fields("Lat_Deg").Value), "", mrs_Main.Fields("Lat_Deg").Value)
''            txtGeo(1).Text = IIf(IsNull(mrs_Main.Fields("Long_Deg").Value), "", mrs_Main.Fields("Long_Deg").Value)
''            txtGeo(15).Text = IIf(IsNull(mrs_Main.Fields("Lat_Min").Value), "", mrs_Main.Fields("Lat_Min").Value)
''            txtGeo(14).Text = IIf(IsNull(mrs_Main.Fields("Long_Min").Value), "", mrs_Main.Fields("Long_Min").Value)
''            txtGeo(17).Text = IIf(IsNull(mrs_Main.Fields("Lat_Sec").Value), "", mrs_Main.Fields("Lat_Sec").Value)
''            txtGeo(16).Text = IIf(IsNull(mrs_Main.Fields("Long_Sec").Value), "", mrs_Main.Fields("Long_Sec").Value)
'            'recalculating these three values on the fly
'            'txtGeo(2).Text = IIf(IsNull(mrs_Main.Fields("Easting").Value), "", mrs_Main.Fields("Easting").Value)
'            'txtGeo(3).Text = IIf(IsNull(mrs_Main.Fields("Northing").Value), "", mrs_Main.Fields("Northing").Value)
'            'txtGeo(12).Text = IIf(IsNull(mrs_Main.Fields("UTM_Zone").Value), "", mrs_Main.Fields("UTM_Zone").Value)
'
'            txtGeo(0) = IIf(IsNull(mrs_Main.Fields("Lat_Deg")), "", Abs(mrs_Main.Fields("Lat_Deg")))
'            If Not IsNull(mrs_Main.Fields("Lat_Deg")) Then
'              If mrs_Main.Fields("Lat_Deg") < 0 Then
'                cboHemi.ListIndex = 1
'              Else
'                cboHemi.ListIndex = 0
'              End If
'            End If
'
'            txtGeo(1) = IIf(IsNull(mrs_Main.Fields("Long_Deg")), "", Abs(mrs_Main.Fields("Long_Deg")))
'            If Not IsNull(mrs_Main.Fields("Long_Deg")) Then
'              If mrs_Main.Fields("Long_Deg") < 0 Then
'                cboMeri.ListIndex = 1
'              Else
'                cboMeri.ListIndex = 0
'              End If
'            End If
'
'            txtCentralMeridian = IIf(IsNull(mrs_Main.Fields("Central_Meridian")), "", Abs(mrs_Main.Fields("Central_Meridian")))
'            If Not IsNull(mrs_Main.Fields("Central_Meridian")) Then
'              If mrs_Main.Fields("Central_Meridian") < 0 Then
'                cboCMeri.ListIndex = 1
'              Else
'                cboCMeri.ListIndex = 0
'              End If
'            End If
'
''            txtGeo(3) = IIf(IsNull(mrs_Main.Fields("Northing")), "", _
''              Format(Abs(mrs_Main.Fields("Northing")), "#.000"))
''            If Not IsNull(mrs_Main.Fields("Northing")) Then
''              If mrs_Main.Fields("Northing") < 0 Then
''                cboNHemi.ListIndex = 1
''              Else
''                cboNHemi.ListIndex = 0
''              End If
''            End If
'
'            txtGeo(15) = IIf(IsNull(mrs_Main.Fields("Lat_Min")), "", mrs_Main.Fields("Lat_Min"))
'            txtGeo(17) = IIf(IsNull(mrs_Main.Fields("Lat_Sec")), "", Format(mrs_Main.Fields("Lat_Sec"), "#.00000"))
'
'            txtGeo(14) = IIf(IsNull(mrs_Main.Fields("Long_Min")), "", mrs_Main.Fields("Long_Min"))
'            txtGeo(16) = IIf(IsNull(mrs_Main.Fields("Long_Sec")), "", Format(mrs_Main.Fields("Long_Sec"), "#.00000"))
'
'            If Not (IsNull(mrs_Main.Fields("Lat_Deg")) And IsNull(mrs_Main.Fields("Long_Deg"))) Then
'               cmdGeo2Utm_Click
'               mblnGeoToUTM = False
'            Else
'               txtGeo(2).Text = ""
'               txtGeo(3).Text = ""
'               txtGeo(12).Text = ""
'               txtCentralMeridian.Text = ""
'               cboHemi.ListIndex = -1
'               cboMeri.ListIndex = -1
'               cboCMeri.ListIndex = -1
'               cboNHemi.ListIndex = -1
'            End If
'
'            txtGeo(0).DataChanged = False
'            txtGeo(1).DataChanged = False
'            txtGeo(15).DataChanged = False
'            txtGeo(14).DataChanged = False
'            txtGeo(17).DataChanged = False
'            txtGeo(16).DataChanged = False
'            txtGeo(2).DataChanged = False
'            txtGeo(3).DataChanged = False
'            txtGeo(12).DataChanged = False
'
'            cboHemi.DataChanged = False
'            cboMeri.DataChanged = False
'            cboCMeri.DataChanged = False
'            cboNHemi.DataChanged = False
'
'            tdbgEllipsoid.DataChanged = False
'
'            ms_SlotID = mrs_Main.Fields("Slot_ID").Value
'            ms_SlotName = mrs_Main.Fields("Slot_Name").Value
'            ms_PlatformID = mrs_Main.Fields("Platform_ID").Value
'            ms_PlatformName = mrs_Main.Fields("Platform_Name").Value
'            mi_TotalSlots = CInt(mrs_Main.Fields("Total_Slots").Value)
'            ms_PrimarySlotID = IIf(IsNull(mrs_Main.Fields("Primary_Slot_ID").Value), "", mrs_Main.Fields("Primary_Slot_ID").Value)
'            ms_SlotNumber = mrs_Main.Fields("Slot_Number").Value
'
'         End If
'         mrs_Main.Filter = adFilterNone
'
'      Case Else
'            'set current display record inactive.
'            FramePlatform.Visible = False
'            FrameSlot.Visible = False
'            FrameUTM.Visible = False
'            btnDeleteSlot.Enabled = False
'   End Select
'
'   If tvwPlatforms.Enabled = True Then
'      tvwPlatforms.SetFocus
'   End If
'

exit_sub:
   ReleaseObject oNode
   mrs_Main.Filter = adFilterNone
   ReleaseObject lnod_X
'   ReleaseObject cu
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".tvwPlatforms_Click()"
   Resume exit_sub
End Sub

Private Sub tvwPlatforms_Collapse(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   ChangeSelectedNode Node
   tvwPlatforms_NodeClick Node
End Sub


Private Sub tvwPlatforms_Expand(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   ChangeSelectedNode Node
   tvwPlatforms_NodeClick Node
End Sub


Private Sub tvwPlatforms_KeyUp(KeyCode As Integer, Shift As Integer)
   If KeyCode = 46 Then
      'Delete node
      If ms_Tag = "P" Then
         btnDeletePlatform_Click
      ElseIf ms_Tag = "S" Then
         btnDeleteSlot_Click
      End If
   End If
End Sub


Private Sub tvwPlatforms_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   sMouseX = X
   sMouseY = Y
End Sub


Private Sub tvwPlatforms_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   sMouseX = X
   sMouseY = Y
End Sub


Private Sub tvwPlatforms_NodeClick(ByVal Node As MSComctlLib.Node)
'==============================================================================
'Description: Loads up the current record everytime a node is clicked.
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

'Dim lrs_Recordset As ADODB.Recordset
Dim lnod_X As Node
'Dim li_ChildCount As Integer
Dim li_Index As Integer
Dim ls_Nodekey As String
Dim lvar_Ellipsoid_Id As VariantTypeConstants
Dim lvar_Datum_Id As VariantTypeConstants

Dim ls_PrimarySlotID As String

Dim X As Variant
Dim lZone As Long
Dim lCentralMeridian As Long

On Error GoTo err_handler

   bInNodeClick = True

   If Not bSavingData Then
      If Not (mblnAddPlatform = True Or mblnAddSlot = True) Then
         If tvwPlatform_BeforeNodeClick = False Then
            'User has not made a conversion after changes to fields
            tvwPlatforms.SelectedItem = mnod_Current
            
            Exit Sub
         End If
      End If
      
      If mblnAddPlatform = True Then
         If ValidationPlatform = True Then
            'Saving new record
            InsertPlatform
            'Set Node = tvwPlatforms.SelectedItem
         Else
            GoTo exit_sub
         End If
      End If
      
      If mblnAddSlot = True Then
         If ValidationSlot = True Then
            'If ValidationSlot = True And ValidationGeodeticDatum = True Then
            'Saving new record
            InsertSlot
         Else
            GoTo exit_sub
         End If
      End If
      
   End If
   
   'initialize units conversion
'   Set cu = New UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load

   mblnUTMToGeo = False
   mblnGeoToUTM = False
   mblnEllipsoidSelectionChanged = False
   mblnFirstEnterOffset = False
   
   'If Not mnod_Current Is Nothing Then
   '   mnod_Current.BackColor = &H80000005
   'End If
   
   If Node Is Nothing Then
      GoTo exit_sub
   End If
   
   Set lnod_X = Node
   'lnod_X.Selected = True
   'Set tvwPlatforms.SelectedItem = lnod_X
   tvwPlatforms.Nodes(lnod_X.Key).Selected = True
   ls_Nodekey = lnod_X.Key
   ms_Tag = lnod_X.Tag
   'lnod_X.BackColor = &H8000000F
   Set mnod_Current = lnod_X
   
   TabOrder
   
   Select Case lnod_X.Tag
   
      Case "root"
         'set current display record inactive.
         FramePlatform.Visible = False
         FrameSlot.Visible = False
         FrameUTM.Visible = False
         btnAddPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
         btnAddSlot.Enabled = False
         btnDeletePlatform.Enabled = False
         btnDeleteSlot.Enabled = False
         cmdLayout.Enabled = False
         cmdSpider.Enabled = False
         cmdPrint.Enabled = False
         
      Case "P"
         cmdLayout.Enabled = True
         cmdSpider.Enabled = True
         cmdPrint.Enabled = True
         FramePlatform.Visible = True
         
         btnDeleteSlot.Enabled = False
         btnAddSlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
         'btnDeletePlatform.Enabled = True
         btnAddPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
         FrameSlot.Visible = False
         FrameUTM.Visible = False
'         If lnod_X.Children > 0 Then
'            btnDeletePlatform.Enabled = False
'         Else
            btnDeletePlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
'         End If
         
         mrs_Main.MoveFirst
         mrs_Main.Find "Platform_ID =" & SqlChar(ls_Nodekey), , , 0
         mi_AbsPosMain = mrs_Main.AbsolutePosition
         mrs_Main.MoveFirst
         mrs_Main.Filter = adFilterNone
         mrs_Main.Filter = "Platform_ID =" & SqlChar(ls_Nodekey)
         If Not (mrs_Main.EOF And mrs_Main.BOF) Then
            'should always have a record.
            txtPlatform(0).Text = mrs_Main.fields("Platform_Name").value
            txtPlatform(1).Text = mrs_Main.fields("Platform_Code").value
            txtPlatform(2).Text = "" & mrs_Main.fields("Platform_Size").value    'AS-20160314 avoid null
            txtPlatform(3).Text = "" & mrs_Main.fields("Block_No").value         'AS-20160314 avoid null
            'txtPlatform(4).Text = mrs_Main.Fields("Water_Depth").Value
             
            X = cu.getX("Platforms", "Water_Depth", mrs_Main.fields("Water_Depth").value)
            'lblWaterDepth.Caption = Replace(lblWaterDepth.Caption, "(units)", "(" & cu.Label & ")", 1)
            txtPlatform(4) = IIf(IsNull(X), "", Format(X, "#0.00"))
            txtPlatform(4).Tag = txtPlatform(4).Text

            txtPlatform(5).Text = mrs_Main.fields("Total_Slots").value
            ls_PrimarySlotID = IIf(IsNull(mrs_Main.fields("Primary_Slot_ID").value), "", mrs_Main.fields("Primary_Slot_ID").value)
            
            For li_Index = 0 To txtPlatform.Count - 1
               txtPlatform(li_Index).DataChanged = False
            Next
            
            xCountry(0, 0) = IIf(IsNull(mrs_Main.fields("Country_ID").value), "", mrs_Main.fields("Country_ID").value)
            Set dbCountry.Array = xCountry
            dbCountry.ReBind

            dbCountry.DataChanged = False
            
            
            'AS-20151228
            xProject(0, 0) = IIf(IsNull(mrs_Main.fields("Project_ID").value), "", mrs_Main.fields("Project_ID").value)
            Set dbProjects.Array = xProject
            dbProjects.ReBind
            dbProjects.DataChanged = False
            
            
            
            ms_PlatformName = mrs_Main.fields("Platform_Name").value
            ms_PlatformID = mrs_Main.fields("Platform_ID").value
            mi_TotalSlots = CInt(mrs_Main.fields("Total_Slots").value)
            ms_PrimarySlotID = ls_PrimarySlotID
         End If
         
         mrs_Main.Filter = adFilterNone
         
         db_Load_Slot ms_PlatformID, ls_PrimarySlotID
         
         cboSlot.DataChanged = False
         
      Case "S"
         cmdLayout.Enabled = True
         cmdSpider.Enabled = True
         cmdPrint.Enabled = True
         FramePlatform.Visible = False
         FrameSlot.Visible = True
         FrameUTM.Visible = True
         btnDeleteSlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
         btnDeletePlatform.Enabled = False
         btnAddPlatform.Enabled = False
         'determine current platform ID
         'ms_PlatformID = lnod_X.parent.Key
         mrs_Main.MoveFirst
         mrs_Main.Find "Slot_ID =" & SqlChar(ls_Nodekey), , , 0
         mi_AbsPosMain = mrs_Main.AbsolutePosition
         mrs_Main.MoveFirst
         mrs_Main.Filter = adFilterNone
         mrs_Main.Filter = "Slot_ID =" & SqlChar(ls_Nodekey)
         If Not (mrs_Main.EOF And mrs_Main.BOF) Then
            'should always have a record.
            
'            If mrs_Main.Fields("Primary_Slot").Value = 0 Then
'               ChkPrimarySlot.Value = vbUnchecked
               'OptSlotType(0).Value = False
               'OptSlotType(1).Value = True
'               If mrs_Main.Fields("Slot_Type").Value = SlotType_2 Then  'Absolute
'                  OptSlotType(0).Value = True
'               Else
'                  OptSlotType(1).Value = True
'               End If
               
'x               FrameUTM.Enabled = True
'            Else
'               ChkPrimarySlot.Value = vbChecked
               'OptSlotType(0).Value = True
               ''OptSlotType(1).Value = False
'               If mrs_Main.Fields("Slot_Type").Value = SlotType_2 Then  'Absolute
'                  OptSlotType(0).Value = True
'               Else
'                  OptSlotType(1).Value = True
'               End If
               
               'only allow to enter UTM offset are zeros
'x               FrameUTM.Enabled = True
'            End If
            
'ER-20141002-15  remark
'Erwin remark
'            chkPrimarySlot.value = IIf(mrs_Main.fields("Primary_Slot").value <> 0, vbChecked, vbUnchecked)
            
            If mrs_Main.fields("Primary_Slot") = True Then
               chkPrimarySlot.value = vbChecked
            ElseIf mrs_Main.fields("Primary_Slot") = False Then
               chkPrimarySlot.value = vbUnchecked
            End If
            If mrs_Main.fields("Slot_number") = -1 Then
               chkReference.value = vbChecked
            Else
               chkReference.value = vbUnchecked
            End If
            If mrs_Main.fields("Slot_Type").value = SlotType_2 Then  'Absolute
               OptSlotType(0).value = True
            Else
               OptSlotType(1).value = True
            End If
            
            txtSlot(0).Text = mrs_Main.fields("Slot_Name").value
            txtSlot(1).Text = mrs_Main.fields("Slot_Number").value
            'txtSlot(2).Text = IIf(IsNull(mrs_Main.Fields("Offset_X").Value), "", mrs_Main.Fields("Offset_X").Value)
            'txtSlot(3).Text = IIf(IsNull(mrs_Main.Fields("Offset_Y").Value), "", mrs_Main.Fields("Offset_Y").Value)
            
            X = cu.getX("Platform_Slots", "Offset_X", mrs_Main.fields("Offset_X").value)
            txtSlot(2) = IIf(IsNull(X), "", Format(X, "#0.00000"))
            txtSlot(2).Tag = txtSlot(2).Text
            
            X = cu.getX("Platform_Slots", "Offset_Y", mrs_Main.fields("Offset_Y").value)
            txtSlot(3) = IIf(IsNull(X), "", Format(X, "#0.00000"))
            txtSlot(3).Tag = txtSlot(3).Text
            
            For li_Index = 0 To txtSlot.Count - 1
               txtSlot(li_Index).DataChanged = False
            Next
            
            If Len(Trim(txtSlot(2).Text)) <> 0 And Len(Trim(txtSlot(3).Text)) <> 0 Then
               chkPrimarySlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
            ElseIf Len(Trim(txtSlot(2).Text)) = 0 Or Len(Trim(txtSlot(3).Text)) = 0 Then
               mblnFirstEnterOffset = True
'ER-20141002-16  remark
               'Erwin remark
               'chkPrimarySlot.Enabled = False
            End If
         
            If chkPrimarySlot.value = vbChecked Then
'ER-20141002-16  remark
               'Erwin remark
               'chkPrimarySlot.Enabled = False
               fraSlotType.Enabled = False
               OptSlotType(0).Enabled = False
               OptSlotType(1).Enabled = False
            Else
               chkPrimarySlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
               fraSlotType.Enabled = True
               OptSlotType(0).Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
               OptSlotType(1).Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
            End If
            
            chkPrimarySlot.DataChanged = False
            
            If IsNull(mrs_Main.fields("Ref_Speroid_ID").value) Then
               lvar_Ellipsoid_Id = dflt_Ellipsoid_Id
            Else
               lvar_Ellipsoid_Id = mrs_Main.fields("Ref_Speroid_ID").value
            End If
            
            If IsNull(mrs_Main.fields("Ref_Geoid_ID").value) Then
               lvar_Datum_Id = dflt_Datum_Id
            Else
               lvar_Datum_Id = mrs_Main.fields("Ref_Geoid_ID").value
            End If

            GetGeodeticDatum lvar_Ellipsoid_Id, lvar_Datum_Id
            
'            txtGeo(0).Text = IIf(IsNull(mrs_Main.Fields("Lat_Deg").Value), "", mrs_Main.Fields("Lat_Deg").Value)
'            txtGeo(1).Text = IIf(IsNull(mrs_Main.Fields("Long_Deg").Value), "", mrs_Main.Fields("Long_Deg").Value)
'            txtGeo(15).Text = IIf(IsNull(mrs_Main.Fields("Lat_Min").Value), "", mrs_Main.Fields("Lat_Min").Value)
'            txtGeo(14).Text = IIf(IsNull(mrs_Main.Fields("Long_Min").Value), "", mrs_Main.Fields("Long_Min").Value)
'            txtGeo(17).Text = IIf(IsNull(mrs_Main.Fields("Lat_Sec").Value), "", mrs_Main.Fields("Lat_Sec").Value)
'            txtGeo(16).Text = IIf(IsNull(mrs_Main.Fields("Long_Sec").Value), "", mrs_Main.Fields("Long_Sec").Value)
            'recalculating these three values on the fly
            'txtGeo(2).Text = IIf(IsNull(mrs_Main.Fields("Easting").Value), "", mrs_Main.Fields("Easting").Value)
            'txtGeo(3).Text = IIf(IsNull(mrs_Main.Fields("Northing").Value), "", mrs_Main.Fields("Northing").Value)
            'txtGeo(12).Text = IIf(IsNull(mrs_Main.Fields("UTM_Zone").Value), "", mrs_Main.Fields("UTM_Zone").Value)
            
            txtGeo(0).Text = IIf(IsNull(mrs_Main.fields("Lat_Deg")), "", Abs(mrs_Main.fields("Lat_Deg")))
            If Not IsNull(mrs_Main.fields("Lat_Deg")) Then
              If mrs_Main.fields("Lat_Deg") < 0 Then
                cboHemi.ListIndex = 1
              Else
                cboHemi.ListIndex = 0
              End If
            End If
    
            txtGeo(1).Text = IIf(IsNull(mrs_Main.fields("Long_Deg")), "", Abs(mrs_Main.fields("Long_Deg")))
            If Not IsNull(mrs_Main.fields("Long_Deg")) Then
              If mrs_Main.fields("Long_Deg") < 0 Then
                cboMeri.ListIndex = 1
              Else
                cboMeri.ListIndex = 0
              End If
            End If
            
            txtCentralMeridian.Text = IIf(IsNull(mrs_Main.fields("Central_Meridian")), "", Abs(mrs_Main.fields("Central_Meridian")))
            If Not IsNull(mrs_Main.fields("Central_Meridian")) Then
              If mrs_Main.fields("Central_Meridian") < 0 Then
                cboCMeri.ListIndex = 1
              Else
                cboCMeri.ListIndex = 0
              End If
            End If
            
            'YFC 20251224 UNREMARK DISAMAKAN PERHITUNGAN DENGAN YANG DI EDIT WELL===============
            txtGeo(3) = IIf(IsNull(mrs_Main.fields("Northing")), "", _
              Format(Abs(mrs_Main.fields("Northing")), "#.000"))
            If Not IsNull(mrs_Main.fields("Northing")) Then
              If mrs_Main.fields("Northing") < 0 Then
                cboNHemi.ListIndex = 1
              Else
                cboNHemi.ListIndex = 0
              End If
            End If
            'YFC 20251224 UNREMARK DISAMAKAN PERHITUNGAN DENGAN YANG DI EDIT WELL===============
            
            txtGeo(15).Text = IIf(IsNull(mrs_Main.fields("Lat_Min")), "", mrs_Main.fields("Lat_Min"))
            txtGeo(17).Text = IIf(IsNull(mrs_Main.fields("Lat_Sec")), "", Format$(mrs_Main.fields("Lat_Sec"), "#.00000"))
                
            txtGeo(14).Text = IIf(IsNull(mrs_Main.fields("Long_Min")), "", mrs_Main.fields("Long_Min"))
            txtGeo(16).Text = IIf(IsNull(mrs_Main.fields("Long_Sec")), "", Format$(mrs_Main.fields("Long_Sec"), "#.00000"))
  
            txtGeo(2).Text = IIf(IsNull(mrs_Main.fields("Easting")), "", Format$(mrs_Main.fields("Easting"), "0.000"))
            txtGeo(3).Text = IIf(IsNull(mrs_Main.fields("Northing")), "", Format$(Abs(mrs_Main.fields("Northing")), "0.000"))

            
            If IsNull(mrs_Main.fields("UTM_Zone").value) Then
               txtGeo(12).Text = ""
               'cboCMeri.ListIndex = -1
               'cboNHemi.ListIndex = -1
            Else
               lZone = mrs_Main.fields("UTM_Zone").value
               txtGeo(12).Text = Format$(lZone, "0")
               'lCentralMeridian = lZone * 6 - 183
               'txtCentralMeridian.Text = Abs(lCentralMeridian)
               'If lCentralMeridian < 0 Then
               '  cboCMeri = "W"
               'Else
               '  cboCMeri = "E"
               'End If
            End If
            
            'If IsNull(mrs_Main.Fields("Central_Meridian").Value) Then
            '   txtCentralMeridian.Text = ""
            '   cboCMeri.ListIndex = -1
            'Else
            'End If
            
'            'YFC 20251224 REMARK TIDAK TERGANTUNG LAGI DENGAN LATITUTE===============
'            If cboHemi = "S" Then
'               cboNHemi.ListIndex = 1
'            Else
'               cboNHemi.ListIndex = 0
'            End If
'            'YFC 20251224 REMARK TIDAK TERGANTUNG LAGI DENGAN LATITUTE===============
            
'            If Not (IsNull(mrs_Main.Fields("Lat_Deg")) And IsNull(mrs_Main.Fields("Long_Deg"))) Then
'               'cmdGeo2Utm_Click
'               mblnGeoToUTM = False
'            Else
'               txtGeo(2).Text = ""
'               txtGeo(3).Text = ""
'               txtGeo(12).Text = ""
'               txtCentralMeridian.Text = ""
'               cboHemi.ListIndex = -1
'               cboMeri.ListIndex = -1
'               cboCMeri.ListIndex = -1
'               cboNHemi.ListIndex = -1
'            End If
            
            txtGeo(0).DataChanged = False
            txtGeo(1).DataChanged = False
            txtGeo(15).DataChanged = False
            txtGeo(14).DataChanged = False
            txtGeo(17).DataChanged = False
            txtGeo(16).DataChanged = False
            txtGeo(2).DataChanged = False
            txtGeo(3).DataChanged = False
            txtGeo(12).DataChanged = False
            
            cboHemi.DataChanged = False
            cboMeri.DataChanged = False
            cboCMeri.DataChanged = False
            cboNHemi.DataChanged = False
            
            tdbgEllipsoid.DataChanged = False
            
            ms_SlotID = mrs_Main.fields("Slot_ID").value
            ms_SlotName = mrs_Main.fields("Slot_Name").value
            ms_PlatformID = mrs_Main.fields("Platform_ID").value
            ms_PlatformName = mrs_Main.fields("Platform_Name").value
            mi_TotalSlots = CInt(mrs_Main.fields("Total_Slots").value)
            ms_PrimarySlotID = IIf(IsNull(mrs_Main.fields("Primary_Slot_ID").value), "", mrs_Main.fields("Primary_Slot_ID").value)
            ms_SlotNumber = mrs_Main.fields("Slot_Number").value
            
         End If
         mrs_Main.Filter = adFilterNone
         
         'AS-20140526
         If bUseSlotReference Then
            'If ms_SlotNumber = -1 Then
            '   If (chkReference.value = vbUnchecked) Then
            '      chkReference.value = vbChecked
            '   End If
            'Else
            '   chkReference.value = vbUnchecked
            'End If
            Call setSlotReferenceVisual
            chkReference.DataChanged = False
         End If
         
      Case Else
            'set current display record inactive.
            FramePlatform.Visible = False
            FrameSlot.Visible = False
            FrameUTM.Visible = False
            btnDeleteSlot.Enabled = False
   End Select
    
    
    
   If tvwPlatforms.Enabled = True Then
      tvwPlatforms.SetFocus
   End If
   
exit_sub:
    'RWEB_Close
    DataIsChanged = False
    mrs_Main.Filter = adFilterNone
    ReleaseObject lnod_X
'    ReleaseObject cu
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tvwPlatforms_NodeClick"
    Resume exit_sub
Resume
End Sub


Private Function UpdateRecordPlatform() As Boolean
'==============================================================================
'Description: Updates the current record
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim ldbl_OffsetX As Double
Dim ldbl_OffsetY As Double
Dim ls_SlotID As String
Dim bUpdateWaterDepth As Boolean
Dim sPrevPrimarySlotID As String
Dim sSQLWater As String
Dim lblnReloadImage As Boolean

   On Error GoTo err_handler

   If mi_AbsPosMain <= 0 Then
      UpdateRecordPlatform = True
      Exit Function
   End If

   mblnDataChanged = False
   bUpdateWaterDepth = False
   
   RWEB_Open
   
   'Initialize units conversion
'   Set cu = New UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load
   
   With mrs_Main
      .AbsolutePosition = mi_AbsPosMain
      .ActiveConnection = cnRweb
      
      If txtPlatform(0).DataChanged = True Then
         .fields("Platform_Name").value = txtPlatform(0).Text
         mblnDataChanged = True
         mnod_Current.Text = txtPlatform(0).Text
      End If
      
      If txtPlatform(1).DataChanged = True Then
         .fields("Platform_Code").value = txtPlatform(1).Text
         mblnDataChanged = True
      End If
      
      If txtPlatform(2).DataChanged = True Then
         .fields("Platform_Size").value = txtPlatform(2).Text
         mblnDataChanged = True
      End If
      
      If txtPlatform(3).DataChanged = True Then
         .fields("Block_No").value = txtPlatform(3).Text
         mblnDataChanged = True
      End If
      
      If txtPlatform(4).DataChanged = True Then
         '.Fields("Water_Depth") = txtPlatform(4)
         .fields("Water_Depth").value = cu.storeY("Platforms", "Water_Depth", txtPlatform(4).Text)
         bUpdateWaterDepth = True
         
         sSQLWater = "UPDATE Well_Table"
         sSQLWater = sSQLWater & " SET Water_Depth=" & .fields("Water_Depth").value
         sSQLWater = sSQLWater & " FROM Well_Table"
         sSQLWater = sSQLWater & " INNER JOIN Platform_Slots"
         sSQLWater = sSQLWater & " ON Well_Table.Slot_ID=Platform_Slots.Slot_ID"
         sSQLWater = sSQLWater & " WHERE Platform_ID=" & SqlChar(.fields("Platform_ID").value)
         
         mblnDataChanged = True
      End If
      
      If txtPlatform(5).DataChanged = True Then
         .fields("Total_Slots").value = txtPlatform(5).Text
         mblnDataChanged = True
      End If
      
      If dbCountry.DataChanged = True Then
         .fields("Country_ID").value = dbCountry.Columns(0).value
         mblnDataChanged = True
      End If
      
      
      'AS-20151228
      If dbProjects.DataChanged = True Then
         .fields("Project_ID").value = dbProjects.Columns(0).value
         mblnDataChanged = True
      End If
      
      'If dbSlot.DataChanged = True Then
      If cboSlot.DataChanged = True Then
         'If mblnPrimarySlotChanged = True Then
         If Not IsNull(.fields("Primary_Slot_ID").value) Then
            If mblnPrimarySlotChanged = True Then
               lblnReloadImage = True
               
               'clear current primary slot Platform_slots
               'ls_SlotID = .Fields("Slot_ID")
               sPrevPrimarySlotID = .fields("Primary_Slot_ID").value
               ls_SlotID = colSlots(cboSlot.ListIndex + 1)
               
               mrs_Main.Filter = adFilterNone
               mrs_Main.Filter = "Slot_ID =" & SqlChar(ls_SlotID)
               If Not (mrs_Main.EOF And mrs_Main.BOF) Then
                  'should always have a record.
                  'retrieve previous Offsets for calculation of new primary slot.
                  ldbl_OffsetX = IIf(IsNull(.fields("Offset_X").value), 0, .fields("Offset_X").value)
                  ldbl_OffsetY = IIf(IsNull(.fields("Offset_Y").value), 0, .fields("Offset_Y").value)
               End If
               mrs_Main.Filter = adFilterNone
               
               mrs_Main.Filter = "Platform_ID =" & SqlChar(ms_PlatformID)
               If Not (mrs_Main.EOF And mrs_Main.BOF) Then
                  'should always have a record.
                  'offset
                  mrs_Main.MoveFirst
                  Do While Not mrs_Main.EOF
                     If ls_SlotID = .fields("Slot_ID").value Then
                        .fields("Primary_Slot").value = 1
                        .fields("Offset_X").value = 0
                        .fields("Offset_Y").value = 0
                        .fields("Slot_Type").value = SlotType_2
                     Else
                        If .fields("Primary_Slot").value <> 0 Then
                           .fields("Primary_Slot").value = 0
                        End If
                        If .fields("Slot_ID").value = sPrevPrimarySlotID Then
                           .fields("Slot_Type").value = SlotType_1
                        End If
                        'If .Fields("Slot_Type").Value = SlotType_1 Then
                           .fields("Offset_X").value = .fields("Offset_X") - ldbl_OffsetX
                           .fields("Offset_Y").value = .fields("Offset_Y") - ldbl_OffsetY
                        'End If
                     End If
                     mrs_Main.MoveNext
                     
                  Loop
                  
               End If
'               'clear current primary slot Platform_slots
'               ls_SlotID = .Fields("Primary_Slot_ID")
'               mrs_Main.Filter = adFilterNone
'               mrs_Main.Filter = "Slot_ID =" & SqlChar(ls_SlotID)
'               If Not (mrs_Main.EOF And mrs_Main.BOF) Then
'                  'should always have a record.
'                  'offset
'                  .Fields("Primary_Slot") = 0
'                  .Fields("Offset_X") = Null
'                  .Fields("Offset_Y") = Null
'                  .Fields("Slot_Type") = SlotType_1
'               End If
'               mrs_Main.Filter = adFilterNone
'               ls_SlotID = dbSlot.Columns(0).Value
'               If Len(ls_SlotID) <> 0 Then
'                  mrs_Main.Filter = "Slot_ID =" & SqlChar(ls_SlotID)
'                  If Not (mrs_Main.EOF And mrs_Main.BOF) Then
'                     'should always have a record.
'                     'Absolute
'                     .Fields("Primary_Slot") = 1
'                     .Fields("Offset_X") = 0
'                     .Fields("Offset_Y") = 0
'                     .Fields("Slot_Type") = SlotType_2
'                  End If
'                  mrs_Main.Filter = adFilterNone
'               End If
               mrs_Main.Filter = adFilterNone
               
               .AbsolutePosition = mi_AbsPosMain
            End If
'         Else
'            'set new primary slot in Platform_slots
'            ls_SlotID = dbSlot.Columns(0).Value
'            mrs_Main.Filter = adFilterNone
'            mrs_Main.Filter = "Slot_ID =" & SqlChar(ls_SlotID)
'            If Not (mrs_Main.EOF And mrs_Main.BOF) Then
'               should always have a record.
'               .Fields("Primary_Slot") = 1
'               .Fields("Offset_X") = 0
'               .Fields("Offset_Y") = 0
'            End If
'            mrs_Main.Filter = adFilterNone
'            .AbsolutePosition = mi_AbsPosMain
            mblnPrimarySlotChanged = False

         End If
         
         'set new primary slot in Platforms
         If cboSlot.ListIndex = -1 Then
            .fields("Primary_Slot_ID").value = Null
         Else
            .fields("Primary_Slot_ID").value = colSlots(cboSlot.ListIndex + 1)
         End If
         
         'recalculate UTM coordinates
         
         mblnDataChanged = True
      End If
      
      If mblnDataChanged Then
         '.UpdateBatch
         .Update
         
         bUpdateSketch = True
         
         If bUpdateWaterDepth Then
            cnRweb.Execute sSQLWater
         End If
      End If
      
      .ActiveConnection = Nothing
   
   End With
   
   If mblnDataChanged Then
      db_Load_Main
Dim lrs As ADODB.Recordset
Dim sImageName As String

      If lblnReloadImage Then
         Set lrs = mrs_Main
         lrs.Filter = "Slot_ID=" & SqlChar(ls_SlotID)
         If lrs.fields("Primary_Slot").value <> 0 Then
             sImageName = "slot_primary"
         Else
             sImageName = "slot"
         End If
         If SlotInUse(lrs.fields("Slot_ID").value) Then
             sImageName = sImageName & "_in_use"
         End If
         tvwPlatforms.Nodes(ls_SlotID).Image = sImageName
         'mnod_Current.Image = sImageName
         
         lrs.Filter = "Slot_ID=" & SqlChar(sPrevPrimarySlotID)
         If lrs.fields("Primary_Slot").value <> 0 Then
             sImageName = "slot_primary"
         Else
             sImageName = "slot"
         End If
         If SlotInUse(lrs.fields("Slot_ID").value) Then
             sImageName = sImageName & "_in_use"
         End If
         tvwPlatforms.Nodes(sPrevPrimarySlotID).Image = sImageName
         
         'mblnPrimarySlotChanged = False
      End If
   End If

   cboSlot.DataChanged = False
   
   UpdateRecordPlatform = True
   
exit_function:
    RWEB_Close
'    ReleaseObject cu
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".UpdateRecordPlatform"
    UpdateRecordPlatform = False
    Resume exit_function
Resume
End Function

Private Function IsPrimarybyTree(ByVal intIndex As Integer) As Boolean
   If (tvwPlatforms.Nodes(intIndex).Image = "slot_primary") Or (tvwPlatforms.Nodes(intIndex).Image = "slot_primary_in_use") Or (tvwPlatforms.Nodes(intIndex).Image = "slot_reference_primary") Or (tvwPlatforms.Nodes(intIndex).Image = "slot_reference_primary_in_use") Then
      IsPrimarybyTree = True
   Else
      IsPrimarybyTree = False
   End If
End Function

Private Function IsReferencebyTree(ByVal intIndex As Integer) As Boolean
   If (tvwPlatforms.Nodes(intIndex).Image = "slot_reference") Or (tvwPlatforms.Nodes(intIndex).Image = "slot_reference_in_use") Or (tvwPlatforms.Nodes(intIndex).Image = "slot_reference_primary") Or (tvwPlatforms.Nodes(intIndex).Image = "slot_reference_primary_in_use") Then
      IsReferencebyTree = True
   Else
      IsReferencebyTree = False
   End If
End Function

Private Function IsSlotPlatformbyTree(ByVal intIndex As Integer, ByVal strPlatformId As String) As Boolean
   If (tvwPlatforms.Nodes(intIndex).Tag = "S") Then
      If (tvwPlatforms.Nodes(intIndex).parent.Key = strPlatformId) Then
         IsSlotPlatformbyTree = True
      Else
         IsSlotPlatformbyTree = False
      End If
   Else
      IsSlotPlatformbyTree = False
   End If
End Function

Private Function GetMaxSlotNumberPlatformbyTree(ByVal strPlatformId As String) As Integer
   Dim intCounter As Integer
   Dim intMaxSlotNum As Integer
   Dim intCurSlotNum As Integer
   intCounter = 0
   intMaxSlotNum = 0
   Do While (intCounter < tvwPlatforms.Nodes.Count)
      intCounter = intCounter + 1
      If tvwPlatforms.Nodes(intCounter).Tag = "S" Then
         If tvwPlatforms.Nodes(intCounter).parent.Key = strPlatformId Then
            If Right(Left(tvwPlatforms.Nodes(intCounter).Text, 7), 1) = " " Then
               intCurSlotNum = CInt(Right(Left(tvwPlatforms.Nodes(intCounter).Text, 6), 1))
            ElseIf Right(Left(tvwPlatforms.Nodes(intCounter).Text, 8), 1) = " " Then
               intCurSlotNum = CInt(Right(Left(tvwPlatforms.Nodes(intCounter).Text, 7), 2))
            ElseIf Right(Left(tvwPlatforms.Nodes(intCounter).Text, 9), 1) = " " Then
               intCurSlotNum = CInt(Right(Left(tvwPlatforms.Nodes(intCounter).Text, 8), 3))
            End If
            If intCurSlotNum > intMaxSlotNum Then
               intMaxSlotNum = intCurSlotNum
            End If
         End If
      End If
   Loop
   GetMaxSlotNumberPlatformbyTree = intMaxSlotNum
End Function

Private Function UpdateRecordSlot() As Boolean
'==============================================================================
'Description: Updates the current record
'
'Date             Programmer     Comments
'15/08/2003        Wei Nang       Initial Creation
'==============================================================================
Dim ldblEasting As Double
Dim ldblNorthing As Double
Dim lintZone As Integer
Dim ldbl_OffsetX As Double
Dim ldbl_OffsetY As Double
'Dim lblnCancel As Boolean
Dim lblnOk As Boolean
Dim lblnReloadLabel As Boolean
Dim lblnReloadImage As Boolean

Dim ls_PrimarySlotID As String
Dim ls_SlotID As String
Dim ls_SlotName As String
Dim ls_SlotNumber As String
Dim ls_SlotNodeLabel As String
Dim ls_Msg As String

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
'Dim Easting As Double
'Dim Northing As Double
Dim zone As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double
Dim sSQLWell As String
Dim colWell As Collection
Dim bInTrans As Boolean
Dim lVar As Long

'ER-20141002-17  add variable
'Erwin add declare
Dim intCountRecord As Integer
Dim intCountTree As Integer
Dim intCounter As Integer
Dim adrOlddummy As Recordset
Dim ldbl_OffsetX_Ref As Double
Dim ldbl_OffsetY_Ref As Double
Dim ldbl_OffsetX_PS As Double
Dim ldbl_OffsetY_PS As Double
Dim intOldReference As Integer
Dim strOldReferenceID As String
Dim intOldPrimary As Integer
Dim strOldPrimaryID As String
Dim blnOldReference As Boolean
Dim blnOldPrimary As Boolean
Dim blnNewReference As Boolean
Dim blnNewPrimary As Boolean
Dim intNewReference As Integer
Dim strNewReferenceID As String
Dim intNewPrimary As Integer
Dim strNewPrimaryID As String
Dim bRecalculate As Boolean

   If mi_AbsPosMain <= 0 Then
      UpdateRecordSlot = True
      Exit Function
   End If
   
   On Error GoTo err_handler

   chkReference.Enabled = True
   Set colWell = New Collection
   
   mblnDataChanged = False
   bInTrans = False
   
   RWEB_Open
   
   bInTrans = True
   cnRweb.BeginTrans
   
   'initialize units conversion
'   Set cu = New UOM
'   cu.Load
    
   'goto the current record.

'ER-20141002-18  get old data
   intCountRecord = 0
   intOldReference = 0
   intOldPrimary = 0
   blnOldReference = False
   blnOldPrimary = False
  
   With mrs_Main
      .AbsolutePosition = mi_AbsPosMain
      .ActiveConnection = cnRweb
   End With
   
   mrs_Main.Filter = "Platform_ID=" & SqlChar(ms_PlatformID)
   mrs_Main.MoveFirst
   While Not mrs_Main.EOF
      intCountRecord = intCountRecord + 1
      If mrs_Main.fields("Slot_Number") = -1 Then
         ldbl_OffsetX_Ref = IIf(IsNull(mrs_Main.fields("Offset_X")), 0, mrs_Main.fields("Offset_X"))
         ldbl_OffsetY_Ref = IIf(IsNull(mrs_Main.fields("Offset_Y")), 0, mrs_Main.fields("Offset_Y"))
         intOldReference = intCountRecord
         blnOldReference = True
         strOldReferenceID = mrs_Main.fields("Slot_ID")
      End If
      If mrs_Main.fields("Primary_Slot") = True Then
         ldbl_OffsetX_PS = IIf(IsNull(mrs_Main.fields("Offset_X")), 0, mrs_Main.fields("Offset_X"))
         ldbl_OffsetY_PS = IIf(IsNull(mrs_Main.fields("Offset_Y")), 0, mrs_Main.fields("Offset_Y"))
         intOldPrimary = intCountRecord
         blnOldPrimary = True
         strOldPrimaryID = mrs_Main.fields("Slot_ID")
      End If
      mrs_Main.MoveNext
   Wend
   
'-------------


   'If chkPrimarySlot.value = vbChecked Then
   intCountTree = tvwPlatforms.Nodes.Count
   ldbl_OffsetX = 0
   ldbl_OffsetY = 0
   blnNewReference = False
   intCounter = 0
   Do While (intCounter < intCountTree)
      intCounter = intCounter + 1
      If IsSlotPlatformbyTree(intCounter, ms_PlatformID) = True Then
         If IsReferencebyTree(intCounter) = True Then
            blnNewReference = True
            If strOldReferenceID <> tvwPlatforms.Nodes(intCounter).Key Then
               If strOldReferenceID <> "" Then
                  mrs_Main.MoveFirst
                  mrs_Main.Find "Slot_ID='" & strOldReferenceID & "'"
                  If Not mrs_Main.EOF Then
                     mrs_Main.fields("Slot_Number") = GetMaxSlotNumberPlatformbyTree(ms_PlatformID)
                     'AS-20160424 keep Primary slot Absolute.
                     If mrs_Main.fields("Primary_Slot") = True Then
                        mrs_Main.fields("Slot_Type") = "Absolute"
                     Else
                        mrs_Main.fields("Slot_Type") = "Offset"
                     End If
                  End If
               End If
               strNewReferenceID = tvwPlatforms.Nodes(intCounter).Key
               mrs_Main.MoveFirst
               mrs_Main.Find "Slot_ID='" & tvwPlatforms.Nodes(intCounter).Key & "'"
               If Not mrs_Main.EOF Then
                  ldbl_OffsetX = IIf(IsNull(mrs_Main("Offset_X")), 0, mrs_Main("Offset_X"))
                  ldbl_OffsetY = IIf(IsNull(mrs_Main("Offset_Y")), 0, mrs_Main("Offset_Y"))
                  mrs_Main.fields("Slot_Number") = -1
                  mrs_Main.fields("Slot_Type") = "Absolute"
               End If
            Else
               strNewReferenceID = strOldReferenceID
            End If
         End If
      End If
   Loop
   
   If blnNewReference = False And blnOldReference = True Then
      mrs_Main.MoveFirst
      mrs_Main.Find "Slot_ID='" & strOldReferenceID & "'"
      If Not mrs_Main.EOF Then
         mrs_Main.fields("Slot_Number") = GetMaxSlotNumberPlatformbyTree(ms_PlatformID)
         mrs_Main.fields("Slot_Type") = "Offset"
      End If
   End If
   
   blnNewPrimary = False
   intCounter = 0
   Do While (intCounter < intCountTree)
      intCounter = intCounter + 1
      If IsSlotPlatformbyTree(intCounter, ms_PlatformID) = True Then
         If IsPrimarybyTree(intCounter) = True Then
            blnNewPrimary = True
            If strOldPrimaryID <> tvwPlatforms.Nodes(intCounter).Key Then
               If strOldPrimaryID <> "" Then
                  mrs_Main.MoveFirst
                  mrs_Main.Find "Slot_ID='" & strOldPrimaryID & "'"
                  If Not mrs_Main.EOF Then
                     mrs_Main.fields("Primary_Slot") = 0
                     mrs_Main.fields("Slot_Type") = "Offset"
                  End If
               End If
               strNewPrimaryID = tvwPlatforms.Nodes(intCounter).Key
               mrs_Main.MoveFirst
               mrs_Main.Find "Slot_ID='" & tvwPlatforms.Nodes(intCounter).Key & "'"
               If Not mrs_Main.EOF Then
                  If ldbl_OffsetX = 0 And ldbl_OffsetY = 0 Then
                     ldbl_OffsetX = IIf(IsNull(mrs_Main("Offset_X")), 0, mrs_Main("Offset_X"))
                     ldbl_OffsetY = IIf(IsNull(mrs_Main("Offset_Y")), 0, mrs_Main("Offset_Y"))
                     mrs_Main.fields("Slot_Type") = "Absolute"
                  End If
               End If
               mrs_Main.fields("Primary_Slot") = 1
               mrs_Main.fields("Primary_Slot_ID") = strNewPrimaryID
            Else
               If blnNewReference = False Then
                  mrs_Main.MoveFirst
                  mrs_Main.Find "Slot_ID='" & tvwPlatforms.Nodes(intCounter).Key & "'"
                  If Not mrs_Main.EOF Then
                     ldbl_OffsetX = IIf(IsNull(mrs_Main("Offset_X")), 0, mrs_Main("Offset_X"))
                     ldbl_OffsetY = IIf(IsNull(mrs_Main("Offset_Y")), 0, mrs_Main("Offset_Y"))
                     mrs_Main.fields("Slot_Type") = "Absolute"
                  End If
               End If
            End If
         End If
      End If
   Loop
         
   If blnNewPrimary = False And blnOldPrimary = True Then
      mrs_Main.MoveFirst
      mrs_Main.Find "Slot_ID='" & strOldPrimaryID & "'"
      If Not mrs_Main.EOF Then
         mrs_Main.fields("Primary_Slot") = 0
         mrs_Main.fields("Slot_Type") = "Offset"
         mrs_Main.fields("Primary_Slot_ID") = Null
      End If
   End If

   
'--------------
   
   If strOldReferenceID <> strNewReferenceID Or strOldReferenceID = "" Then
      If Not (ldbl_OffsetX = 0 And ldbl_OffsetY = 0) Then
         intCounter = 0
         mrs_Main.MoveFirst
         intCountRecord = mrs_Main.RecordCount
         Do While (intCounter < intCountRecord)
            intCounter = intCounter + 1
            mrs_Main.fields("Offset_X") = mrs_Main.fields("Offset_X") - ldbl_OffsetX
            mrs_Main.fields("Offset_Y") = mrs_Main.fields("Offset_Y") - ldbl_OffsetY
            If intCounter < intCountRecord Then mrs_Main.MoveNext
         Loop
      End If
   End If
   mrs_Main.Filter = adFilterNone
   
   mrs_Main.MoveFirst
   mrs_Main.Find "Slot_ID=" & SqlChar(ms_SlotID)
   With mrs_Main
      .AbsolutePosition = mi_AbsPosMain
      .ActiveConnection = cnRweb
      
      'retrieve previous Offsets for calculation of new primary slot.
      'ldbl_OffsetX = IIf(IsNull(.fields("Offset_X")), 0, .fields("Offset_X"))
      'ldbl_OffsetY = IIf(IsNull(.fields("Offset_Y")), 0, .fields("Offset_Y"))
      
      If txtSlot(0).DataChanged = True Then
         .fields("Slot_Name") = txtSlot(0)
         lblnReloadLabel = True
         mblnDataChanged = True
      End If
      If txtSlot(1).DataChanged = True Then
         .fields("Slot_Number") = txtSlot(1)
         lblnReloadLabel = True
         mblnDataChanged = True
      End If
      If txtSlot(2).DataChanged = True Then
         '.Fields("Offset_X") = IIf(Len(txtSlot(2).Text) = 0, Null, txtSlot(2).Text)
         '.Fields("Offset_X") = IIf(Len(cu.storeY("Platform_Slots", "Offset_X", txtSlot(2))) = 0, Null, cu.storeY("Platform_Slots", "Offset_X", txtSlot(2)))
         .fields("Offset_X") = cu.storeY("Platform_Slots", "Offset_X", txtSlot(2))
         mblnDataChanged = True
      End If
      If txtSlot(3).DataChanged = True Then
         '.Fields("Offset_Y") = IIf(Len(txtSlot(3).Text) = 0, Null, txtSlot(3).Text)
         '.Fields("Offset_Y") = IIf(Len(cu.storeY("Platform_Slots", "Offset_Y", txtSlot(3))) = 0, Null, cu.storeY("Platform_Slots", "Offset_Y", txtSlot(3)))
         .fields("Offset_Y") = cu.storeY("Platform_Slots", "Offset_Y", txtSlot(3))
         mblnDataChanged = True
      End If
      
      If OptSlotType(0).value = True Then    'Absolute
         If .fields("Slot_Type").value <> SlotType_2 Then
            .fields("Slot_Type").value = SlotType_2
            mblnDataChanged = True
         End If
      Else
         If .fields("Slot_Type").value <> SlotType_1 Then
            .fields("Slot_Type").value = SlotType_1
            mblnDataChanged = True
         End If
      End If
      
      'AS-20140526
'ER-20141002-19  add if
      'Erwin add if condition
      If txtSlot(0).DataChanged = True Then
         Call updateRecordSlotEx
      End If
      
'ER-20141002-20  Add get new data, update data X Y
      If chkPrimarySlot.DataChanged = True Or (chkReference.DataChanged = True And bUseSlotReference) Then     'AS-20140526
      'If chkPrimarySlot.DataChanged = True Then
         If Not IsNull(.fields("Primary_Slot_ID")) Then
            If mblnPrimarySlotChanged = True Or (chkReference.DataChanged = True And bUseSlotReference) Or chkPrimarySlot.DataChanged = True Then   'AS-20140526
            'If mblnPrimarySlotChanged = True Then
               'clear current primary slot Platform_slots
               ls_SlotID = .fields("Slot_ID")
               ls_PrimarySlotID = .fields("Primary_Slot_ID")
               'mrs_Main.Filter = adFilterNone
               blnNewPrimary = False
               blnNewReference = False
               intNewPrimary = 0
               intNewReference = 0
               'mrs_Main.Filter = adFilterNone
               '.AbsolutePosition = mi_AbsPosMain
            End If
         End If
         'set new primary slot in Platforms
         If chkPrimarySlot.value = vbChecked Or (chkReference.value = vbChecked And bUseSlotReference) Then    'AS-20140526
            .fields("Primary_Slot_ID") = .fields("Slot_ID").value
         End If
         mblnDataChanged = True
      Else
         ls_PrimarySlotID = .fields("Primary_Slot_ID")
      End If

      If txtGeo(2).DataChanged = True Or txtGeo(3).DataChanged = True Or txtGeo(0).DataChanged = True Or _
         txtGeo(14).DataChanged = True Or txtGeo(15).DataChanged = True Or txtGeo(16).DataChanged = True Or _
         txtGeo(17).DataChanged = True Or txtGeo(1).DataChanged = True Or mblnEllipsoidSelectionChanged = True Or _
         cboHemi.DataChanged = True Or cboMeri.DataChanged = True Or cboNHemi.DataChanged = True Then
         
         If Not IsValidToSave Then    'AS-20140429
            If mblnGeoToUTM = False And mblnUTMToGeo = False Then
               ls_Msg = "You have not made a conversion!  Please choose a conversion."
               If MsgBox(ls_Msg, vbOKOnly + vbExclamation, "UTM Conversion") Then
                  cnRweb.RollbackTrans
                  bInTrans = False
                  UpdateRecordSlot = False
                  Exit Function
               End If
            End If
         End If
         
         'If Len(Trim(txtSlot(2).Text)) = 0 And Len(Trim(txtSlot(3).Text) = 0) Then
         '   .Fields("Ref_Geoid_ID") = dflt_Datum_Id
         '   .Fields("Ref_Speroid_ID") = dflt_Ellipsoid_Id
         'Else
         If mblnEllipsoidSelectionChanged Then
            .fields("Ref_Geoid_ID") = IIf(Len(tdbgEllipsoid.Columns(5).value) = 0, Null, tdbgEllipsoid.Columns(5).value)
            .fields("Ref_Speroid_ID") = IIf(Len(tdbgEllipsoid.Columns(4).value) = 0, Null, tdbgEllipsoid.Columns(4).value)
         End If
   
         
         If Len(txtGeo(0).Text) > 0 Then
            If Not IsNull(.fields("Lat_Deg")) Then
                If .fields("Lat_Deg").value <> val(IIf(cboHemi.ListIndex = 1, -txtGeo(0).Text, txtGeo(0).Text)) Then
                    .fields("Lat_Deg").value = IIf(cboHemi.ListIndex = 1, -txtGeo(0).Text, txtGeo(0).Text)
                End If
            Else
                .fields("Lat_Deg").value = IIf(cboHemi.ListIndex = 1, -txtGeo(0).Text, txtGeo(0).Text)
            End If
         Else
            If Not IsNull(.fields("Lat_Deg").value) Then
                .fields("Lat_Deg").value = Null
            End If
         End If
        
         If Len(txtGeo(15)) > 0 Then
            If Not IsNull(.fields("Lat_Min")) Then
                If .fields("Lat_Min") <> val(txtGeo(15)) Then
                    .fields("Lat_Min") = Abs(txtGeo(15))
                End If
            Else
                .fields("Lat_Min") = Abs(txtGeo(15))
            End If
         Else
            If Not IsNull(.fields("Lat_Min")) Then
                .fields("Lat_Min") = Null
            End If
         End If
         If Len(txtGeo(17)) > 0 Then
            If Not IsNull(.fields("Lat_Sec")) Then
                If .fields("Lat_Sec") <> val(txtGeo(17)) Then
                    .fields("Lat_Sec") = Abs(txtGeo(17))
                End If
            Else
                .fields("Lat_Sec") = Abs(txtGeo(17))
            End If
         Else
            If Not IsNull(.fields("Lat_Sec")) Then
                .fields("Lat_Sec") = Null
            End If
         End If
         If Len(txtGeo(1).Text) > 0 Then
            If Not IsNull(.fields("Long_Deg").value) Then
                If .fields("Long_Deg").value <> val(IIf(cboMeri.ListIndex = 1, -txtGeo(1).Text, txtGeo(1).Text)) Then
                    .fields("Long_Deg").value = IIf(cboMeri.ListIndex = 1, -txtGeo(1).Text, txtGeo(1).Text)
                End If
            Else
                .fields("Long_Deg").value = IIf(cboMeri.ListIndex = 1, -txtGeo(1).Text, txtGeo(1).Text)
            End If
         Else
            If Not IsNull(.fields("Long_Deg").value) Then
                .fields("Long_Deg").value = Null
            End If
         End If

         If Len(txtGeo(14)) > 0 Then
            If Not IsNull(.fields("Long_Min")) Then
                If .fields("Long_Min") <> val(txtGeo(14)) Then
                    .fields("Long_Min") = Abs(txtGeo(14))
                End If
            Else
                .fields("Long_Min") = Abs(txtGeo(14))
            End If
         Else
            If Not IsNull(.fields("Long_Min")) Then
                .fields("Long_Min") = Null
            End If
         End If
         If Len(txtGeo(16)) > 0 Then
            If Not IsNull(.fields("Long_Sec")) Then
                If .fields("Long_Sec") <> val(txtGeo(16)) Then
                    .fields("Long_Sec") = Abs(txtGeo(16))
                End If
            Else
                .fields("Long_Sec") = Abs(txtGeo(16))
            End If
         Else
            If Not IsNull(.fields("Long_Sec")) Then
                .fields("Long_Sec") = Null
            End If
         End If
        
         If Len(txtCentralMeridian) > 0 Then
            If Not IsNull(.fields("Central_Meridian")) Then
               If .fields("Central_Meridian") <> val(IIf(cboMeri.ListIndex = 1, -txtCentralMeridian, txtCentralMeridian)) Then
                  .fields("Central_Meridian") = IIf(cboMeri.ListIndex = 1, -txtCentralMeridian, txtCentralMeridian)
               End If
            Else
               .fields("Central_Meridian") = IIf(cboMeri.ListIndex = 1, -txtCentralMeridian, txtCentralMeridian)
            End If
         Else
            If Not IsNull(.fields("Central_Meridian")) Then
               .fields("Central_Meridian") = Null
            End If
         End If
         
         If Len(txtGeo(2).Text) > 0 Then
            If Not IsNull(.fields("Easting")) Then
               If .fields("Easting") <> val(txtGeo(2)) Then
                  .fields("Easting") = txtGeo(2)
               End If
            Else
               .fields("Easting") = txtGeo(2)
            End If
         Else
            If Not IsNull(.fields("Easting")) Then
               .fields("Easting") = Null
            End If
         End If
         
         If Len(txtGeo(3)) > 0 Then
            ldblNorthing = val(txtGeo(3).Text)
            If cboNHemi.ListIndex = 1 Then
               ldblNorthing = -ldblNorthing
            End If
            
            If Not IsNull(.fields("Northing")) Then
'               If .Fields("Northing") <> Val(txtGeo(3)) Then
'                  .Fields("Northing") = txtGeo(3)
'               End If
               If .fields("Northing") <> ldblNorthing Then
                  .fields("Northing") = ldblNorthing
               End If
            Else
'               .Fields("Northing") = txtGeo(3)
               .fields("Northing") = ldblNorthing
            End If
         Else
            If Not IsNull(.fields("Northing")) Then
               .fields("Northing") = Null
            End If
         End If
         
         If Len(txtGeo(12)) > 0 Then
            If Not IsNull(.fields("UTM_Zone")) Then
               If .fields("UTM_Zone") <> val(txtGeo(12)) Then
                  .fields("UTM_Zone") = txtGeo(12)
               End If
            Else
               .fields("UTM_Zone") = txtGeo(12)
            End If
         Else
            If Not IsNull(.fields("UTM_Zone")) Then
               .fields("UTM_Zone") = Null
            End If
         End If
         
         sSQLWell = "UPDATE Well_Table"
         sSQLWell = sSQLWell & " SET "
         If IsNull(.fields("Lat_Deg").value) Then
            sSQLWell = sSQLWell & " Lat_Deg=NULL"
         Else
            sSQLWell = sSQLWell & " Lat_Deg=" & .fields("Lat_Deg").value
         End If
         If IsNull(.fields("Lat_Min").value) Then
            sSQLWell = sSQLWell & ",Lat_Min=NULL"
         Else
            sSQLWell = sSQLWell & ",Lat_Min=" & .fields("Lat_Min").value
         End If
         If IsNull(.fields("Lat_Sec").value) Then
            sSQLWell = sSQLWell & ",Lat_Sec=NULL"
         Else
            sSQLWell = sSQLWell & ",Lat_Sec=" & .fields("Lat_Sec").value
         End If
         If IsNull(.fields("Long_Deg").value) Then
            sSQLWell = sSQLWell & ",Long_Deg=NULL"
         Else
            sSQLWell = sSQLWell & ",Long_Deg=" & .fields("Long_Deg").value
         End If
         If IsNull(.fields("Long_Min").value) Then
            sSQLWell = sSQLWell & ",Long_Min=NULL"
         Else
            sSQLWell = sSQLWell & ",Long_Min=" & .fields("Long_Min").value
         End If
         If IsNull(.fields("Long_Sec").value) Then
            sSQLWell = sSQLWell & ",Long_Sec=NULL"
         Else
            sSQLWell = sSQLWell & ",Long_Sec=" & .fields("Long_Sec").value
         End If
         If IsNull(.fields("Easting").value) Then
            sSQLWell = sSQLWell & ",Easting=NULL"
         Else
            sSQLWell = sSQLWell & ",Easting=" & .fields("Easting").value
         End If
         If IsNull(.fields("Northing").value) Then
            sSQLWell = sSQLWell & ",Northing=NULL"
         Else
            sSQLWell = sSQLWell & ",Northing=" & .fields("Northing").value
         End If
         If IsNull(.fields("UTM_Zone").value) Then
            sSQLWell = sSQLWell & ",UTM_Zone=NULL"
         Else
            sSQLWell = sSQLWell & ",UTM_Zone=" & .fields("UTM_Zone").value
         End If
         If IsNull(.fields("Ref_Geoid_ID").value) Then
            sSQLWell = sSQLWell & ",Datum_ID=NULL"
         Else
            sSQLWell = sSQLWell & ",Datum_ID=" & .fields("Ref_Geoid_ID").value
         End If
         If IsNull(.fields("Ref_Speroid_ID").value) Then
            sSQLWell = sSQLWell & ",Ellipsoid_ID=NULL"
         Else
            sSQLWell = sSQLWell & ",Ellipsoid_ID=" & .fields("Ref_Speroid_ID").value
         End If
         sSQLWell = sSQLWell & " WHERE Slot_ID=" & SqlChar(.fields("Slot_ID").value)
         
         colWell.Add sSQLWell
         
         If .fields("Primary_Slot").value = True Then
            ldblEasting = IIf(IsNull(.fields("Easting")), 0, .fields("Easting"))
            ldblNorthing = IIf(IsNull(.fields("Northing")), 0, .fields("Northing"))
            If Len(txtGeo(12).Text) > 0 Then
               lintZone = CInt(txtGeo(12).Text)
            Else
               lintZone = 0
            End If
   
            mrs_Main.Filter = adFilterNone
   
            mrs_Main.Filter = "Platform_ID =" & SqlChar(ms_PlatformID)
            If Not (mrs_Main.EOF And mrs_Main.BOF) Then
               'Erwin
               intCounter = 3
               
               'should always have a record.
               mrs_Main.MoveFirst
               Do While Not mrs_Main.EOF
                  

                  'AS-20140526
                  bRecalculate = mrs_Main.fields("Primary_Slot").value <> True
                  
'ER-20141002-23  modify
                  If (bUseSlotReference) Then
                     bRecalculate = (mrs_Main.fields("Slot_Number").value <> -1)
                  End If
   
                  If bRecalculate Then 'AS-20140526
                  'If mrs_Main.fields("Primary_Slot").value <> True Then
                     If Not (IsNull(.fields("Slot_Type").value)) Then
                        If .fields("Slot_Type") = SlotType_1 Then
                           If Not (IsNull(.fields("Offset_X")) And IsNull(.fields("Offset_Y"))) Then
                              ldbl_OffsetX = IIf(IsNull(.fields("Offset_X")), 0, .fields("Offset_X"))
                              ldbl_OffsetY = IIf(IsNull(.fields("Offset_Y")), 0, .fields("Offset_Y"))
                              ldbl_OffsetX = ldblEasting + ldbl_OffsetX
                              ldbl_OffsetY = ldblNorthing + ldbl_OffsetY
         
                              'YFC 20251224 UNREMARK IF HEMISPIERE S NILAI NORHING (-) ELSE N NILAI (+)
                              If cboNHemi = "S" Then ldbl_OffsetY = -ldbl_OffsetY
                              'YFC 20251224 UNREMARK IF HEMISPIERE S NILAI NORHING (-) ELSE N NILAI (+)
                              
                              SemiMajor_Axis = tdbgEllipsoid.Columns(2).value
                              SemiMinor_Axis = tdbgEllipsoid.Columns(3).value
         
                              geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
                                ldbl_OffsetX, ldbl_OffsetY, lintZone, SemiMajor_Axis, SemiMinor_Axis, 2
                                
                              .fields("Lat_Deg").value = lat_deg
                              .fields("Lat_Min").value = Abs(lat_min)
                              .fields("Lat_Sec").value = Abs(lat_sec)
                              .fields("Long_Deg").value = long_deg
                              .fields("Long_Min").value = Abs(long_min)
                              .fields("Long_Sec").value = Abs(long_sec)
                              .fields("Easting").value = ldbl_OffsetX
                              .fields("Northing").value = ldbl_OffsetY 'Abs(ldbl_OffsetY)
                              .fields("UTM_Zone").value = lintZone
                              .fields("Central_Meridian").value = lintZone * 6 - 183
                              .fields("Ref_Geoid_ID").value = IIf(Len(tdbgEllipsoid.Columns(5).value) = 0, Null, tdbgEllipsoid.Columns(5).value)
                              .fields("Ref_Speroid_ID").value = IIf(Len(tdbgEllipsoid.Columns(4).value) = 0, Null, tdbgEllipsoid.Columns(4).value)
                              
                              sSQLWell = "UPDATE Well_Table"
                              sSQLWell = sSQLWell & " SET "
                              If IsNull(.fields("Lat_Deg").value) Then
                                 sSQLWell = sSQLWell & " Lat_Deg=NULL"
                              Else
                                 sSQLWell = sSQLWell & " Lat_Deg=" & .fields("Lat_Deg").value
                              End If
                              If IsNull(.fields("Lat_Min").value) Then
                                 sSQLWell = sSQLWell & ",Lat_Min=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Lat_Min=" & .fields("Lat_Min").value
                              End If
                              If IsNull(.fields("Lat_Sec").value) Then
                                 sSQLWell = sSQLWell & ",Lat_Sec=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Lat_Sec=" & .fields("Lat_Sec").value
                              End If
                              If IsNull(.fields("Long_Deg").value) Then
                                 sSQLWell = sSQLWell & ",Long_Deg=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Long_Deg=" & .fields("Long_Deg").value
                              End If
                              If IsNull(.fields("Long_Min").value) Then
                                 sSQLWell = sSQLWell & ",Long_Min=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Long_Min=" & .fields("Long_Min").value
                              End If
                              If IsNull(.fields("Long_Sec").value) Then
                                 sSQLWell = sSQLWell & ",Long_Sec=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Long_Sec=" & .fields("Long_Sec").value
                              End If
                              If IsNull(.fields("Easting").value) Then
                                 sSQLWell = sSQLWell & ",Easting=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Easting=" & .fields("Easting").value
                              End If
                              If IsNull(.fields("Northing").value) Then
                                 sSQLWell = sSQLWell & ",Northing=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Northing=" & .fields("Northing").value
                              End If
                              If IsNull(.fields("UTM_Zone").value) Then
                                 sSQLWell = sSQLWell & ",UTM_Zone=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",UTM_Zone=" & .fields("UTM_Zone").value
                              End If
                              If IsNull(.fields("Ref_Geoid_ID").value) Then
                                 sSQLWell = sSQLWell & ",Datum_ID=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Datum_ID=" & .fields("Ref_Geoid_ID").value
                              End If
                              If IsNull(.fields("Ref_Speroid_ID").value) Then
                                 sSQLWell = sSQLWell & ",Ellipsoid_ID=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Ellipsoid_ID=" & .fields("Ref_Speroid_ID").value
                              End If
                              sSQLWell = sSQLWell & " WHERE Slot_ID=" & SqlChar(.fields("Slot_ID").value)
                              
                              colWell.Add sSQLWell
                           End If
                        ElseIf .fields("Slot_Type") = SlotType_2 Then   'AS-20160517 add update statement for slot type = absolute.
                           .fields("Offset_X") = .fields("Easting") - ldblEasting
                           .fields("Offset_Y") = .fields("Northing") - ldblNorthing

                           sSQLWell = "UPDATE Well_Table"
                              sSQLWell = sSQLWell & " SET "
                              If IsNull(.fields("Easting").value) Then
                                 sSQLWell = sSQLWell & " Easting=NULL"
                              Else
                                 sSQLWell = sSQLWell & " Easting=" & .fields("Easting").value
                              End If
                              If IsNull(.fields("Northing").value) Then
                                 sSQLWell = sSQLWell & ",Northing=NULL"
                              Else
                                 sSQLWell = sSQLWell & ",Northing=" & .fields("Northing").value
                              End If
                              sSQLWell = sSQLWell & " WHERE Slot_ID=" & SqlChar(.fields("Slot_ID").value)

                              colWell.Add sSQLWell
                        End If
                     End If
                  End If
                  mrs_Main.MoveNext
'Erwin add
                  intCounter = intCounter + 1
               Loop
   
            End If
            mrs_Main.Filter = adFilterNone
            .AbsolutePosition = mi_AbsPosMain
         End If
         mblnDataChanged = True
      End If
      
      If mblnDataChanged Then
             '.UpdateBatch
         .Update
         
         For lVar = 1 To colWell.Count
            cnRweb.Execute colWell(lVar)
         Next
         
         cnRweb.CommitTrans
         
         If mblnPrimarySlotChanged Then
            lblnReloadImage = True
            mblnPrimarySlotChanged = False
         End If
      
         bUpdateSketch = True
      Else
         cnRweb.RollbackTrans
      End If
      bInTrans = False
      .ActiveConnection = Nothing
   End With
   
   If mblnDataChanged Then
      If lblnReloadLabel = True Then
         ls_SlotName = mrs_Main.fields("Slot_Name").value
         ls_SlotNumber = mrs_Main.fields("Slot_Number").value
         'ls_SlotNodeLabel = "Slot-" & ls_SlotNumber & " - " & ls_SlotName
         ls_SlotNodeLabel = getSlotNodeText(ls_SlotNumber, ls_SlotName)
         
         'AS-20140526
         If bUseSlotReference Then
             If ls_SlotNumber = -1 Then
                ls_SlotNodeLabel = "Reference"
             End If
         End If
         'If Not (mnod_Current Is Nothing) Then
         '   mnod_Current.Text = ls_SlotNodeLabel
         'End If
      End If
      db_Load_Main
Dim lrs As ADODB.Recordset
Dim sImageName As String

'      If lblnReloadImage Then
'         Set lrs = mrs_Main
'         lrs.Filter = "Slot_ID=" & SqlChar(ls_SlotID)
'         If lrs.fields("Primary_Slot").value <> 0 Then
'             sImageName = "slot_primary"
'         Else
'             sImageName = "slot"
'         End If
'         If SlotInUse(lrs.fields("Slot_ID").value) Then
'             sImageName = sImageName & "_in_use"
'         End If
'         tvwPlatforms.Nodes(ls_SlotID).Image = sImageName
'         'mnod_Current.Image = sImageName
'
'         lrs.Filter = "Slot_ID=" & SqlChar(ls_PrimarySlotID)
'         If lrs.fields("Primary_Slot").value <> 0 Then
'             sImageName = "slot_primary"
'         Else
'             sImageName = "slot"
'         End If
'         If SlotInUse(lrs.fields("Slot_ID").value) Then
'             sImageName = sImageName & "_in_use"
'         End If
'         tvwPlatforms.Nodes(ls_PrimarySlotID).Image = sImageName
'
'         'mblnPrimarySlotChanged = False
'      End If
   End If
   
   UpdateRecordSlot = True
   tvwPlatforms.Nodes(tvwPlatforms.SelectedItem.index).EnsureVisible 'YFC 20210801
   'tvwPlatforms.Nodes(35).EnsureVisible

exit_function:
   'If bInTrans Then
   '   cnRweb.RollbackTrans
   'End If
   If mrs_Main.State <> adStateClosed Then
      mrs_Main.Filter = ""
   End If
   ReleaseObject lrs
   RWEB_Close
   ReleaseObject colWell
   Exit Function
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".UpdateRecordSlot"
   If bInTrans Then
      RWEB_Open
      cnRweb.RollbackTrans
   End If
   
   UpdateRecordSlot = False
   Resume exit_function
Resume
End Function

Private Sub updateRecordSlotEx()
'AS-20140526
   If bUseSlotReference Then
'Erwin remark  need modify
'      If chkReference.DataChanged Or chkPrimarySlot.DataChanged Then
'         If chkReference.value = vbChecked Or chkPrimarySlot.value = vbChecked Then
            
      If chkPrimarySlot.DataChanged Then
         If chkPrimarySlot.value = vbChecked Then
            
            Dim strCurrentSlotID As String
            strCurrentSlotID = mrs_Main("Slot_ID")
            
            Dim strCurrentPrimarySlotID As String
            strCurrentPrimarySlotID = ms_PrimarySlotID
            
            'clone main recordset to keep previous primary/reference slot's value
            Dim rsOldPrimarySlot As ADODB.Recordset
            Set rsOldPrimarySlot = mrs_Main.Clone
            rsOldPrimarySlot.Filter = "Slot_ID = '" & strCurrentPrimarySlotID & "'"
            
            'change previous Primary Slot ID's Name and Number into regular
            'because current Slot will use that Name and Number
            Dim intNewRegularSlotNumber As Integer
            Dim strNewRegularSlotName As String
            
            If strCurrentSlotID = strCurrentPrimarySlotID Then
               'if same slot changed from Reference to Primary or vice versa
               intNewRegularSlotNumber = CInt(txtSlot(1).Text)
               strNewRegularSlotName = Trim(txtSlot(0).Text)
            Else
               If rsOldPrimarySlot("Slot_Number") = -1 Then
                  'this slot previously as reference, so generate new slot number (largest + 1)
                  intNewRegularSlotNumber = getLargestSlotNumber() + 1
               Else
                  'this slot previously as primary, use old slot number
                  intNewRegularSlotNumber = rsOldPrimarySlot("Slot_Number")
               End If
               
               'always use old slot name as default new name
               strNewRegularSlotName = rsOldPrimarySlot("Slot_Name")
            End If
            
            Set rsOldPrimarySlot = Nothing
            
            'change previous Primary Slot ID's node name
            tvwPlatforms.Nodes(strCurrentPrimarySlotID).Text = getSlotNodeText(CStr(intNewRegularSlotNumber), strNewRegularSlotName)
            tvwPlatforms.Nodes(strCurrentPrimarySlotID).Image = "slot"
            tvwPlatforms.Nodes(strCurrentSlotID).Image = "slot_primary"
            
            Dim vBook As Variant
            vBook = mrs_Main.Bookmark
            Dim strPreviousFilter As String
            If mrs_Main.Filter <> adFilterNone Then
               strPreviousFilter = mrs_Main.Filter
            End If
            
            mrs_Main.Filter = "Slot_ID = '" & strCurrentPrimarySlotID & "'"
            If mrs_Main.RecordCount > 0 Then
               mrs_Main("Slot_Number") = intNewRegularSlotNumber
'               mrs_Main("Slot_Name") = strNewRegularSlotName     'let its name still REFERENCE
               'mrs_Main("Primary_Slot") = 0
               'Erwin modify
               mrs_Main("Primary_Slot") = True
            End If
            mrs_Main.Filter = strPreviousFilter
            mrs_Main.Bookmark = vBook
            
         
         End If
      End If
   
   End If
End Sub

'Private Sub txtPlatform_Validate(Index As Integer, Cancel As Boolean)
'
'Dim lrs_Recordset As ADODB.Recordset
'
'On Error GoTo err_handler
'
'   Select Case Index
'      Case 0:
'         If Len(txtPlatform(Index).Text) = 0 Then
'            MsgBox "Please enter a name for the platform.", vbOKOnly + vbExclamation, "Platforms"
'            Cancel = True
'         Else
'            If ms_PlatformName <> txtPlatform(Index).Text Then
'               If txtPlatform(Index).DataChanged = True Then
'                  Set lrs_Recordset = mrs_Main
'                  lrs_Recordset.Filter = adFilterNone
'                  lrs_Recordset.Filter = "Platform_Name =" & SqlChar(txtPlatform(Index).Text)
'                  If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
'                     MsgBox "This name already exist! please enter a unique name for the platform.", vbOKOnly + vbExclamation, "Platforms"
'                     Cancel = True
'                  End If
'                  lrs_Recordset.Filter = adFilterNone
'               End If
'            Else
'               txtPlatform(Index).DataChanged = False
'            End If
'         End If
'      Case 1:
'         If Len(txtPlatform(Index).Text) = 0 Then
'            MsgBox "Please enter the platform code.", vbOKOnly + vbExclamation, "Platforms"
'            Cancel = True
'         End If
'      Case 4:
'         If Len(txtPlatform(Index).Text) = 0 Then
'            MsgBox "Please enter the platform water depth.", vbOKOnly + vbExclamation, "Platforms"
'            Cancel = True
'         End If
'   End Select
'
'exit_sub:
'
'    Set lrs_Recordset = Nothing
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".txtPlatform_Validate"
'    Resume exit_sub
'
'End Sub

Private Function ValidationPlatform() As Boolean
'==============================================================================
'Description: Validates the fields on the form just before an update.
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim lblnValidationOK As Boolean
Dim li_Index As Integer
Dim sErrMsg As String
Dim sMsg As String
Dim oCtrl As Control
Dim bContinue As Boolean

   On Error GoTo err_handler
   bHasError = False
   
   lblnValidationOK = True
   bContinue = True
   
   If Len(txtPlatform(0).Text) > 100 Then
      sErrMsg = "The Platform Name is too long (max 100 characters)." ', vbOKOnly + vbExclamation, "Platform"
      Set oCtrl = txtPlatform(0) '.SetFocus
      'lblnValidationOK = False
   ElseIf Not IsValidMandatory(txtPlatform(0).Text) Then
      sErrMsg = "The Platform Name" & VMANDATORY   ', vbOKOnly + vbExclamation, "Platform"
      Set oCtrl = txtPlatform(0) '.SetFocus
      'lblnValidationOK = False
   ElseIf Len(txtPlatform(1).Text) > 20 Then
      sErrMsg = "The Platform Code is too long (max 20 characters)." ', vbOKOnly + vbExclamation, "Platform"
      Set oCtrl = txtPlatform(1) '.SetFocus
      'lblnValidationOK = False
   ElseIf Not IsValidMandatory(txtPlatform(1).Text) Then
      sErrMsg = "The Platform Code" & VMANDATORY ', vbOKOnly + vbExclamation, "Platform"
      Set oCtrl = txtPlatform(1) '.SetFocus
      'lblnValidationOK = False
   End If
   
   If Not mblnDataChanged Then
      If dbProjects.Text <> "" Then
         'ONLY WARNING:
         'If user only view a data without editing, to accomodate old data, we only show this warning.
         'This warning can be canceled and continue.
         If Not IsPlatformProjectValid(dbProjects.Columns(0).value, ms_PlatformID) Then
            sErrMsg = "Some slot in this Platform has been assigned to another Project. Do You want to continue?"
            If MsgBox(sErrMsg, vbYesNo + vbQuestion, "") = vbYes Then
               sErrMsg = ""
               bContinue = True
            Else
               Set oCtrl = dbProjects '.SetFocus
               bContinue = False
               lblnValidationOK = False
               GoTo exit_sub
            End If
         End If
      End If
   Else
      'VALIDATION
      'In editing mode, user must meet this requirement: A Platform can only be attached to one Project
'      If Not mblnAddPlatform Then
      If Not IsValidMandatory(dbProjects.Text) Then
         sErrMsg = "The Project" & VMANDATORY
         Set oCtrl = dbProjects '.SetFocus
         bContinue = False
         lblnValidationOK = False
      ElseIf dbProjects.Text <> "" Then
         If Not mblnAddPlatform Then
         ''HARD
'            If Not IsPlatformProjectValid(dbProjects.Columns(0).Value, ms_PlatformID) Then
'               sErrMsg = "Some slot in this Platform has been assigned to another Project."
'               Set oCtrl = dbProjects '.SetFocus
'               bContinue = False
'               lblnValidationOK = False
'            End If

         ''SOFT
         If Not IsPlatformProjectValid(dbProjects.Columns(0).value, ms_PlatformID) Then
            sErrMsg = "Some slot in this Platform has been assigned to another Project. Do You want to continue?"
            If MsgBox(sErrMsg, vbYesNo + vbQuestion, "") = vbYes Then
               sErrMsg = ""
               bContinue = True
            Else
               Set oCtrl = dbProjects '.SetFocus
               bContinue = False
               lblnValidationOK = False
               GoTo exit_sub
            End If
         End If
         End If
      End If
'      End If
   End If
   
   If bContinue Then
      If Not IsValidMandatory(txtPlatform(4).Text) Then
         sErrMsg = "Water Depth" & VMANDATORY ', vbOKOnly + vbExclamation, "Platform"
         Set oCtrl = txtPlatform(4) '.SetFocus
         'lblnValidationOK = False
      ElseIf Not IsValidDouble(txtPlatform(4).Text) Then
         sErrMsg = "Water Depth" & VNOTDOUBLE   ', vbOKOnly + vbExclamation, "Platform"
         Set oCtrl = txtPlatform(4) '.SetFocus
         'lblnValidationOK = False
   '   ElseIf IsValidInteger(txtPlatform(5).Text) = False Then
   '      MsgBox "Invalid Total Number of slots.", vbOKOnly+ vbExclamation, "Platform"
   '      txtPlatform(5).SetFocus
   '      lblnValidationOK = False
   '   ElseIf Len(Trim(dbCountry.Text)) = 0 Then
   '      MsgBox "Please select a country.", vbOKOnly+ vbExclamation, "Platform"
   '      dbCountry.SetFocus
   '      lblnValidationOK = False
      End If
   End If

   If lblnValidationOK = True And (ms_PlatformName <> txtPlatform(0).Text) Then
      If txtPlatform(0).DataChanged = True Then
         Set lrs_Recordset = mrs_Main
         lrs_Recordset.Filter = adFilterNone
         lrs_Recordset.Filter = "Platform_Name =" & SqlChar(txtPlatform(0).Text)
         If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
            sErrMsg = "This Platform Name already exists. Please enter a unique name for the platform." ', vbOKOnly + vbExclamation, "Platform"
            Set oCtrl = txtPlatform(0) '.SetFocus
            'lblnValidationOK = False
         End If
         lrs_Recordset.Filter = adFilterNone
      End If
   End If
   
   If bClosePressed And sErrMsg <> "" Then
      sMsg = "Changes to this Platform have not been saved due to validation errors." & vbCrLf & vbCrLf
      sMsg = sMsg & "Do you want to close anyway?"
      If MsgBox(sMsg, vbQuestion + vbYesNo, "Platform") = vbYes Then
         bCloseMeNow = True
         lblnValidationOK = False
         GoTo exit_sub
      End If
   End If
   
   If sErrMsg <> "" Then
      bHasError = True
      lblnValidationOK = False
      MsgBox VERRORMSG & sErrMsg, vbOKOnly + vbExclamation, "Platform"
      oCtrl.SetFocus
   End If
   
exit_sub:
   ReleaseObject lrs_Recordset
   ReleaseObject oCtrl
   ValidationPlatform = lblnValidationOK
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ValidationPlatform"
   lblnValidationOK = False
   Resume exit_sub

End Function


Private Function ValidationSlot() As Boolean
'==============================================================================
'Description: Validates the fields on the form just before an update.
'
'Date             Programmer     Comments
'15/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim lblnValidationOK As Boolean
Dim li_Index As Integer
Dim sErrMsg As String
Dim sMsg As String
Dim oCtrl As Control

   On Error GoTo err_handler
   bHasError = False
   
   lblnValidationOK = True
   sMsg = ""
   
   If Len(txtSlot(0).Text) > 50 Then
      sErrMsg = "Slot name is too long (max 50 characters)." ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(0) '.SetFocus
      'lblnValidationOK = False
   ElseIf Not IsValidMandatory(txtSlot(0).Text) Then
      sErrMsg = "Slot Name" & VMANDATORY ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(0) '.SetFocus
      'lblnValidationOK = False
   ElseIf Not IsValidMandatory(txtSlot(1).Text) Then
      sErrMsg = "Slot Number" & VMANDATORY ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(1) '.SetFocus
      'lblnValidationOK = False
   ElseIf Not IsValidLong(txtSlot(1).Text) Then
      sErrMsg = "Slot Number" & VNOTDOUBLE    ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(1) '.SetFocus
   ElseIf (Trim(txtSlot(0).Text) <> "REFERENCE") And (CLng(txtSlot(1).Text) < 0) Then  'AS-20140526
      sErrMsg = "Slot Number must be larger than 0"    ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(1) '.SetFocus
   ElseIf Not IsValidDouble(txtSlot(2).Text) Then
      sErrMsg = "Slot Offset X" & VNOTDOUBLE  ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(2) '.SetFocus
      'lblnValidationOK = False
   ElseIf Not IsValidDouble(txtSlot(3).Text) Then
      sErrMsg = "Slot Offset Y" & VNOTDOUBLE  ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(3) '.SetFocus
      'lblnValidationOK = False
   ElseIf Len(txtSlot(2).Text) <> 0 And Len(txtSlot(3).Text) = 0 Then
      sErrMsg = "Please enter a value for the Y Offset component." ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(3) '.SetFocus
      'lblnValidationOK = False
   ElseIf Len(txtSlot(3).Text) <> 0 And Len(txtSlot(2).Text) = 0 Then
      sErrMsg = "Please enter a value for the X Offset component." ', vbOKOnly + vbExclamation, "Slot"
      Set oCtrl = txtSlot(2) '.SetFocus
      'lblnValidationOK = False
   End If

   If sErrMsg = "" Then
      'If lblnValidationOK = True And (ms_SlotNumber <> Trim$(txtSlot(1).Text)) Then
      If (ms_SlotNumber <> Trim$(txtSlot(1).Text)) Then
      
         'AS-20140526
         Dim blnSkipSlotNumberCheck As Boolean
         blnSkipSlotNumberCheck = False
         If bUseSlotReference And chkReference.value Then
            blnSkipSlotNumberCheck = True
         End If
      
         If txtSlot(1).DataChanged = True And Not blnSkipSlotNumberCheck Then    'AS-20140526
         'If txtSlot(1).DataChanged = True Then
            Set lrs_Recordset = mrs_Main.Clone
            lrs_Recordset.Filter = adFilterNone
            lrs_Recordset.Filter = "Platform_ID =" & SqlChar(ms_PlatformID) & " And Slot_Number =" & SqlChar(Trim$(txtSlot(1).Text))
            If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
               sErrMsg = "This Slot Number already exists. Please enter a unique slot number." ', vbOKOnly + vbExclamation, "Slot"
               Set oCtrl = txtSlot(1) '.SetFocus
               'lblnValidationOK = False
            End If
            lrs_Recordset.Filter = adFilterNone
         End If
      End If
   End If
   
   If bClosePressed And sErrMsg <> "" Then
      sMsg = "Changes to this Slot have not been saved due to validation errors." & vbCrLf & vbCrLf
      sMsg = sMsg & "Do you want to close anyway?"
      If MsgBox(sMsg, vbQuestion + vbYesNo, "Slot") = vbYes Then
         bCloseMeNow = True
         lblnValidationOK = False
         GoTo exit_sub
      End If
   End If
   
   If sErrMsg <> "" Then
      bHasError = True
      lblnValidationOK = False
      MsgBox sErrMsg, vbOKOnly + vbExclamation, "Slot"
      If oCtrl.Enabled Then   'AS-20140526
         oCtrl.SetFocus
      End If
   End If
   
exit_sub:
   ReleaseObject lrs_Recordset
   ReleaseObject oCtrl
   ValidationSlot = lblnValidationOK
   Exit Function
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ValidationSlot"
   lblnValidationOK = False
   Resume exit_sub
Resume
End Function

Private Sub WhichNode(Optional psThisNode As String)
'==============================================================================
'Description: Goto to a node on the tree
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim lnod_X As MSComctlLib.Node

Dim ls_Nodekey As String

On Error GoTo err_handler

   Set lrs_Recordset = mrs_Main.Clone
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
   'If Not (mrs_Main.EOF And mrs_Main.BOF) Then
      Select Case UCase(psThisNode)
         Case "FIRST"
            'Default to first node.
            lrs_Recordset.MoveFirst
            ls_Nodekey = lrs_Recordset.fields("Platform_ID").value
            Set lnod_X = tvwPlatforms.Nodes(ls_Nodekey)
            tvwPlatforms_NodeClick lnod_X
         Case Else
            'the Platform ID / Slot ID
            ls_Nodekey = psThisNode
            Set lnod_X = tvwPlatforms.Nodes(ls_Nodekey)
            tvwPlatforms_NodeClick lnod_X
      End Select
   Else
      'platform node
      ls_Nodekey = psThisNode
      Set lnod_X = tvwPlatforms.Nodes(ls_Nodekey)
      tvwPlatforms_NodeClick lnod_X
   End If

exit_sub:
    ReleaseObject lnod_X
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".WhichNode"
    Resume exit_sub

End Sub


Private Sub BeforeWhichNode()
'==============================================================================
'Description: Goto to a node on the tree
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

On Error GoTo err_handler

   Select Case UCase(ms_Tag)
      Case "ROOT"
         WhichNode "root"
      Case "P"
         WhichNode ms_PlatformID
      Case "S"
         WhichNode ms_SlotID
   End Select

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".BeforeWhichNode"
    Resume exit_sub

End Sub

Private Sub db_Load_Projects()

'==============================================================================
'Description: Sets up and initialises the dbgrid country dropdown.
'
'Date             Programmer     Comments
'28/12/2015       AS             Initial Creation
'==============================================================================

Dim rs As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem

'Dim dflt_Country_Id As String
'Dim dflt_CountryName As String
Dim sSql As String


On Error GoTo err_handler
    
    
    Set rs = Nothing
    Set rs = New ADODB.Recordset
'   set projects combo
    sSql = "Select Project_Id, Project_Name from Well_Projects Order by Project_Name"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    InitGridCombo dbProjects
    
    'dflt_Country_Id = "au"
    dbProjects.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs.MoveFirst
    Do While Not rs.EOF
        cItem.value = rs!project_id
        cItem.DisplayValue = rs!Project_Name
        dbProjects.Columns(0).ValueItems.Add cItem
        rs.MoveNext
    Loop
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
    
    Set xProject = New XArrayDB
    xProject.ReDim 0, 0, 0, 0
        
    Set dbProjects.Array = xProject
    dbProjects.ReBind

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub

Private Sub db_Load_Country()

'==============================================================================
'Description: Sets up and initialises the dbgrid country dropdown.
'
'Date             Programmer     Comments
'20/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim rs As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem

'Dim dflt_Country_Id As String
'Dim dflt_CountryName As String
Dim sSql As String


On Error GoTo err_handler
    
    
    Set rs = Nothing
    Set rs = New ADODB.Recordset
'   set country combo
    sSql = "Select Country_Id, Country from LU_Country Order by Country"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    InitGridCombo dbCountry
    
    'dflt_Country_Id = "au"
    dbCountry.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs.MoveFirst
    Do While Not rs.EOF
        cItem.value = rs!Country_Id
        cItem.DisplayValue = rs!Country
        dbCountry.Columns(0).ValueItems.Add cItem
        rs.MoveNext
    Loop
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
    
    Set xCountry = New XArrayDB
    xCountry.ReDim 0, 0, 0, 0
        
    Set dbCountry.Array = xCountry
    dbCountry.ReBind

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Country"
    Resume exit_sub

End Sub

Private Sub db_Load_Slot(ps_PlatformID As String, ps_PrimarySlotID As String)
'==============================================================================
'Description: Sets up and initialises the dbgrid slot dropdown.
'
'Date             Programmer     Comments
'20/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
'Dim cItem As TrueDBGrid80.ValueItem
Dim sSql As String

   On Error GoTo err_handler
   bLoadingSlotData = True
   Set colSlots = New Collection
    
    
   Set lrs_Recordset = Nothing
   Set lrs_Recordset = New ADODB.Recordset
   
   sSql = "SELECT Slot_Id, Slot_Name, Slot_Number FROM Platform_Slots " _
      & " WHERE Platform_ID = " & SqlChar(ps_PlatformID) _
      & " ORDER BY Slot_Number"
   RWEB_Open
   lrs_Recordset.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set lrs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   cboSlot.Clear
    
   'Set cItem = New TrueDBGrid80.ValueItem
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      cboSlot.Enabled = True
      cboSlot.BackColor = vbWindowBackground
      lrs_Recordset.MoveFirst
      Do While Not lrs_Recordset.EOF
         colSlots.Add lrs_Recordset.fields("Slot_ID").value
         ' cItem.Value = lrs_Recordset!Slot_Id
         ' cItem.DisplayValue = "Slot-" & lrs_Recordset.Fields("Slot_Number").Value
         'dbSlot.Columns(0).ValueItems.Add cItem
         
         
         If bUseSlotReference And lrs_Recordset.fields("Slot_Number").value = -1 Then   'AS-20140526
            cboSlot.AddItem "Reference"
         Else
            cboSlot.AddItem "Slot-" & lrs_Recordset.fields("Slot_Number").value
         End If
         
         If Trim$(ps_PrimarySlotID) = lrs_Recordset.fields("Slot_ID").value Then
            cboSlot.ListIndex = cboSlot.NewIndex
         End If
         lrs_Recordset.MoveNext
      Loop
    Else
      cboSlot.Enabled = False
      cboSlot.BackColor = vbButtonFace
    End If
    
    If lrs_Recordset.State <> adStateClosed Then
        lrs_Recordset.Close
    End If
    
   If Not ((Sec_Level = Admin_User) Or (Sec_Level = Ops_User)) Then
      cboSlot.Enabled = False
      cboSlot.BackColor = vbButtonFace
   End If

exit_sub:
   bLoadingSlotData = False
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Slot"
    Resume exit_sub

End Sub


Private Function tvwPlatform_BeforeNodeClick() As Boolean
'==============================================================================
'Description: Save the current changes of the node before loading the next record
'
'Date             Programmer     Comments
'21/08/2003        Wei Nang       Initial Creation
'==============================================================================
Dim lblnOk As Boolean

On Error GoTo err_handler

   'save current changes if any
   lblnOk = False
   
   Select Case ms_Tag
      Case "P"
        If mblnDataChanged Then
            If MsgBox("Save changes to platform?", vbQuestion + vbYesNo, "Confirm Save") = vbYes Then
                If ValidationPlatform = True Then
                   'Save Record
                   lblnOk = UpdateRecordPlatform
                   SetupTreeView
                End If
            Else
               lblnOk = True
               SetupTreeView
            End If
        Else
            lblnOk = True
        End If
      Case "S"
        If mblnDataChanged Then
            If MsgBox("Save changes to slot?", vbQuestion + vbYesNo, "Confirm Save") = vbYes Then
               If ValidationSlot = True Then
               'If ValidationSlot = True And ValidationGeodeticDatum = True Then
                  'Save Record
                  lblnOk = UpdateRecordSlot
                  SetupTreeView
               End If
            Else
               SetupTreeView
               lblnOk = True
            End If
        Else
            lblnOk = True
        End If
      Case Else
        lblnOk = True
   End Select
   
   

exit_function:
   tvwPlatform_BeforeNodeClick = lblnOk
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tvwPlatform_BeforeNodeClick"
    tvwPlatform_BeforeNodeClick = False
    Resume exit_function


End Function


'==================================================================================================

Private Sub tdbgEllipsoid_ComboSelect(ByVal ColIndex As Integer)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
   
   Dim nRow As Long
   
   nRow = tddEllipsoid.SelectedItem
   If nRow >= 0 Then
      xDatum(1, 0) = xSpheroid(nRow, 4)
      xDatum(1, 1) = xSpheroid(nRow, 5)
      xDatum(1, 2) = xSpheroid(nRow, 2)
      xDatum(1, 3) = xSpheroid(nRow, 3)
      xDatum(1, 4) = xSpheroid(nRow, 0)
      xDatum(1, 5) = xSpheroid(nRow, 1)
   End If
   
   Set tdbgEllipsoid.Array = xDatum
   tdbgEllipsoid.ReBind
   'tdbgEllipsoid.DataChanged = True
   mblnEllipsoidSelectionChanged = True
   
   DataIsChanged = True
   
End Sub

Private Sub tdbgEllipsoid_Validate(Cancel As Boolean)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  CheckGeo
End Sub


Private Sub CheckGeo()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  'cmdUtm2Geo.Enabled = IsNumeric(txtGeo(2)) And _
    IsNumeric(txtGeo(3)) And IsNumeric(txtGeo(12)) And _
    Len(Trim(cboNHemi)) > 0 And _
    Not IsNull(mrs_Main!Ref_speroid_Id) And Not IsNull(mrs_Main!Ref_Geoid_ID)
    cmdUtm2Geo.Enabled = IsNumeric(txtGeo(2)) And _
    IsNumeric(txtGeo(3)) And IsNumeric(txtGeo(12)) And _
    Len(Trim(cboNHemi)) > 0
  'cmdGeo2Utm.Enabled = _
    IsNumeric(txtGeo(0)) And IsNumeric(txtGeo(15)) And _
    IsNumeric(txtGeo(17)) And IsNumeric(txtGeo(1)) And _
    IsNumeric(txtGeo(14)) And IsNumeric(txtGeo(16)) And _
    Not IsNull(mrs_Main!Ref_speroid_Id) And Not IsNull(mrs_Main!Ref_Geoid_ID) And _
    Len(Trim(cboHemi)) > 0 And Len(Trim(cboMeri)) > 0
  cmdGeo2Utm.Enabled = _
    IsNumeric(txtGeo(0)) And IsNumeric(txtGeo(15)) And _
    IsNumeric(txtGeo(17)) And IsNumeric(txtGeo(1)) And _
    IsNumeric(txtGeo(14)) And IsNumeric(txtGeo(16)) And _
    Len(Trim(cboHemi)) > 0 And Len(Trim(cboMeri)) > 0
    
   If OptSlotType(1).value Then
      cmdUtm2Geo.Enabled = False
      cmdGeo2Utm.Enabled = False
   End If
End Sub



Private Sub Initialise_GeodeticDatum()
'==============================================================================
'Description: Loads the Geodetic Datum
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================

Dim i As Long
Dim sSql As String
'Dim sDateDiff As String
Dim rs As ADODB.Recordset
'Dim X As Variant

Dim cItem As TrueDBGrid80.ValueItem

On Error GoTo err_handler

'   set spheroid dropdown
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = "SELECT LU_Geodetic_Ellipsoid.Ellipsoid_Id, LU_Geodetic_Datum.Datum_Id, "
      sSql = sSql & " LU_Geodetic_Ellipsoid.MajorSemi_Axis, LU_Geodetic_Ellipsoid.MinorSemi_Axis, "
      sSql = sSql & " LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum "
      sSql = sSql & " FROM LU_Geodetic_Ellipsoid, LU_Geodetic_Datum "
      sSql = sSql & " WHERE  LU_Geodetic_Ellipsoid.Ellipsoid_Id = LU_Geodetic_Datum.Ellipsoid_Id "
      sSql = sSql & " ORDER BY LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum "
   Else
      sSql = "SELECT LU_Geodetic_Ellipsoid.Ellipsoid_id, LU_Geodetic_Datum.Datum_Id, " _
          & " LU_Geodetic_Ellipsoid.MajorSemi_Axis, LU_Geodetic_Ellipsoid.MinorSemi_Axis, " _
          & " LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum " _
          & " FROM LU_Geodetic_Ellipsoid INNER JOIN LU_Geodetic_Datum ON " _
          & "   LU_Geodetic_Ellipsoid.Ellipsoid_id = LU_Geodetic_Datum.Ellipsoid_Id " _
          & " ORDER BY LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum"
   End If
   
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    Set xSpheroid = New XArrayDB
    xSpheroid.ReDim 0, 0, 0, 5
  
    If rs.RecordCount > 0 Then
        'cboSpheroid.Column() = rs.GetRows
        
        rs.MoveFirst
        i = 0
        Do While Not rs.EOF
            xSpheroid(i, 0) = rs.fields("Ellipsoid_id").value
            xSpheroid(i, 1) = rs.fields("Datum_Id").value
            xSpheroid(i, 2) = rs.fields("MajorSemi_Axis").value
            xSpheroid(i, 3) = rs.fields("MinorSemi_Axis").value
            xSpheroid(i, 4) = rs.fields("Ellipsoid").value
            xSpheroid(i, 5) = rs.fields("Geodetic_Datum").value
            'Debug.Print "Ellipsoid: " & xSpheroid(i, 0) & " Datum: " & xSpheroid(i, 1)
            rs.MoveNext
            If Not rs.EOF Then
                i = i + 1
                xSpheroid.AppendRows 1
            End If
        Loop
    End If
    
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
    
    Set tddEllipsoid.Array = xSpheroid
    tddEllipsoid.DataField = tddEllipsoid.Columns(4)
    tddEllipsoid.ReBind
    
    GetGeodeticDatum dflt_Ellipsoid_Id, dflt_Datum_Id
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
       
    cboHemi.Clear
    cboHemi.AddItem "N"
    cboHemi.AddItem "S"
    
    cboNHemi.Clear
    cboNHemi.AddItem "N"
    cboNHemi.AddItem "S"
    
    cboMeri.Clear
    cboMeri.AddItem "E"
    cboMeri.AddItem "W"
    
    cboCMeri.Clear
    cboCMeri.AddItem "E"
    cboCMeri.AddItem "W"
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Initialise_GeodeticDatum"
    Resume exit_sub

End Sub
Private Sub cboNHemi_Change()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  Dim ch As String
  
  If Len(Trim(cboNHemi)) > 0 Then
    ch = UCase(cboNHemi)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      cboNHemi.SetFocus
    Else
      cboNHemi = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
  
  DataIsChanged = True
  
End Sub

Private Sub cboNHemi_Click()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  CheckGeo
  
  DataIsChanged = True
  
End Sub

Private Sub cboNHemi_Validate(Cancel As Boolean)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  Dim ch As String
  
  If Len(Trim(cboNHemi)) > 0 Then
    ch = UCase(cboNHemi)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      Cancel = True
    Else
      cboNHemi = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub cboHemi_Change()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  Dim ch As String
  
  If Len(cboHemi) > 0 Then
    ch = UCase(cboHemi)
    If Not IsNull(cboHemi) And ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      cboHemi.SetFocus
    Else
      cboHemi = ch
      If ch = "N" Then
         cboHemi.ListIndex = 0
      Else
         cboHemi.ListIndex = 1
      End If
      CheckGeo
    End If
  Else
    CheckGeo
  End If
  
  DataIsChanged = True
  
End Sub

Private Sub cboHemi_Click()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  CheckGeo
  DataIsChanged = True
  
End Sub

Private Sub cboHemi_Validate(Cancel As Boolean)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  Dim ch As String
  
  If Len(Trim(cboHemi)) > 0 Then
    ch = UCase(cboHemi)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      Cancel = True
    Else
      cboHemi = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub cboMeri_Change()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  Dim ch As String
  
    
  If Len(Trim(cboMeri)) > 0 Then
    ch = UCase(cboMeri)
    If ch <> "E" And ch <> "W" Then
      MsgBox "Expected E or W"
      cboMeri.SetFocus
    Else
      cboMeri = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
  
  DataIsChanged = True
  
End Sub

Private Sub cboMeri_Click()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  CheckGeo
  DataIsChanged = True
  
End Sub

Private Sub cboMeri_Validate(Cancel As Boolean)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
  
  Dim ch As String
  
  If Len(Trim(cboMeri)) > 0 Then
    ch = UCase(cboMeri)
    If ch <> "E" And ch <> "W" Then
      MsgBox "Expected E or W"
      Cancel = True
    Else
      cboMeri = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub txtCentralMeridian_Change()
    mblnDataChanged = True
    ManageCancelButton
End Sub

Private Sub txtGeo_Change(index As Integer)
    mblnDataChanged = True
    ManageCancelButton
End Sub

Private Sub txtGeo_KeyPress(index As Integer, KeyAscii As Integer)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================

    Select Case KeyAscii
  '   reset field to original value
  '   Case 27
        '
      Case 13
        SendKeys "{TAB}"
      Case Else
      ' Perform length truncation if necessary
      ' Maximum field length in iLength
      ' Dim iLength As Variant
      ' iLength = Array(25, 25, 15, 15, 50, 50, 50, 25, 8, 12, 12, 12)
      ' Call TruncateField(txtGeo(Index), iLength(Index) - 1)
    End Select
    
End Sub


Private Sub txtGeo_Validate(index As Integer, Cancel As Boolean)
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================
Dim lblnOk As Boolean
Dim ldblEasting As Double
Dim ldblNorthing As Double
Dim lintZone As Integer
Dim dOffsetX As Double
Dim dOffsetY As Double
   
'   Set cu = New UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load
  
   If Len(Trim(txtGeo(index).Text)) = 0 Then
      txtGeo(index).Text = ""
      Cancel = False
      CheckGeo
      Exit Sub
   End If
  
   If index > 1 And index < 14 And index <> 12 Then GoTo CheckEN
  
  
  
  If index = 12 Then
    If Not IsNumeric(txtGeo(index)) Then
      MsgBox "Expected a number between 1 and 60", vbOKOnly, "Input Error"
      Cancel = True
    Else
      If txtGeo(index) >= 60 Or txtGeo(index) < 1 Then
        MsgBox "Expected a number between 1 and 60", vbOKOnly, "Input Error"
        Cancel = True
      End If
    End If
  ElseIf Not IsNumeric(txtGeo(index)) Then
    MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
    Cancel = True
  Else
    Select Case index
      Case 0, 1, 20, 23
         If Abs(val(txtGeo(index).Text)) > 180 Then
           MsgBox "Expected a value between -180 and 180", vbOKOnly, "Input Error"
           Cancel = True
         End If
         
         If index = 0 Then
            If val(txtGeo(index).Text) < 0 Then
              cboHemi.ListIndex = 1
              Cancel = False
              txtGeo(index).Text = CStr(Abs(val(txtGeo(index).Text)))
            ElseIf val(txtGeo(index).Text) >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
              cboHemi.ListIndex = 0
            End If
         End If
         
         If index = 1 Then
            If val(txtGeo(index).Text) < 0 Then
              cboMeri.ListIndex = 1
              txtGeo(index).Text = CStr(Abs(val(txtGeo(index).Text)))
            ElseIf val(txtGeo(index).Text) >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
              cboMeri.ListIndex = 0
            End If
         End If
        
        
      'Min/Sec
      Case 14 To 17, 21, 22, 24, 25     '21,22,24,25 - Bottom Hole
         If txtGeo(index) >= 60 Or txtGeo(index) < 0 Then
           MsgBox "Expected a value >= 0 and < 60", vbOKOnly, "Input Error"
           Cancel = True
         End If
    
    End Select
  End If
  
CheckEN:
  If index = 2 Or index = 3 Or index = 4 Or index = 5 Then
    If Not IsNumeric(txtGeo(index)) Then
      MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
      Cancel = True
    Else
      Select Case index
        Case 3 'Northing
          If txtGeo(index).Text < 0 Then
            cboNHemi.ListIndex = 1
            Cancel = False
            txtGeo(index).Text = Abs(txtGeo(index).Text)
          ElseIf txtGeo(index).Text >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
            cboNHemi.ListIndex = 0
          End If
         lblnOk = getPrimaryUTM(ldblEasting, ldblNorthing, lintZone)
         If lblnOk = True Then
            'txtSlot(3).Text = Format(CDbl(txtGeo(3).Text) - ldblNorthing, "0.000")
               If chkPrimarySlot.value = vbChecked Then
                  txtSlot(3).Text = "0.00000"
               Else
                  If OptSlotType(0).value = True Then
                     txtSlot(3).Text = "0.00000"
                  Else
                     txtSlot(3).Text = Format(cu.getX("Platform_Slots", "Offset_Y", CDbl(txtGeo(3).Text) - ldblNorthing), "0.00000")
                  End If
                  
               End If
         End If
        
        Case 2 'Easting
          If txtGeo(index).Text < 0 Then
            MsgBox "Expected a value >= 0", vbOKOnly, "Input Error"
            Cancel = True
          Else
            lblnOk = getPrimaryUTM(ldblEasting, ldblNorthing, lintZone)
            If lblnOk = True Then
               If chkPrimarySlot.value = vbChecked Then
                  txtSlot(2).Text = "0.00000"
               Else
                  If OptSlotType(0).value = True Then
                     txtSlot(2).Text = "0.00000"
                  Else
                     txtSlot(2).Text = Format(cu.getX("Platform_Slots", "Offset_X", CDbl(txtGeo(2).Text) - ldblEasting), "0.00000")
                  End If
                  
               End If
               
               
            End If
          End If
        
        Case 5
          If txtGeo(index) < 0 Then
            cboNHemi.ListIndex = 1
            Cancel = False
            txtGeo(index) = Abs(txtGeo(index))
          ElseIf txtGeo(index) >= 0 And Left(Trim(txtGeo(index)), 1) = "+" Then
            'cboNHemi.ListIndex = 0
          End If
        Case 4
          If txtGeo(index) < 0 Then
            MsgBox "Expected a value >= 0", vbOKOnly, "Input Error"
            Cancel = True
          End If
      End Select
    End If
  End If
  
   'Test if coordinate conversion buttons can be enabled
   If Cancel <> True Then
      CheckGeo
   End If
    
' validate elevations
  If index >= 7 And index <= 11 Then
    If Not IsNumeric(txtGeo(index)) Then
      MsgBox "Expected a number", vbOKOnly, "Input Error"
      Cancel = True
    End If
  End If
    
  
End Sub


Private Sub cmdGeo2Utm_Click()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
Dim Easting As Double
Dim Northing As Double
Dim zone As Integer
Dim majorsemi_axis As Double
Dim minorsemi_axis As Double
Dim conversion_type As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

Dim lintCentralMeridian As Integer

  On Error GoTo err_handler
  
  mblnGeoToUTM = True
  
  lat_deg = txtGeo(0).Text
  lat_min = txtGeo(15).Text
  lat_sec = txtGeo(17).Text

  long_deg = txtGeo(1).Text
  long_min = txtGeo(14).Text
  long_sec = txtGeo(16).Text

  'SemiMajor_Axis = cboSpheroid.Column(2)
  'SemiMinor_Axis = cboSpheroid.Column(3)
  SemiMajor_Axis = tdbgEllipsoid.Columns(2).value
  SemiMinor_Axis = tdbgEllipsoid.Columns(3).value
  
  'YFC 20251224 REMARK===============
'  If cboHemi = "S" Then
'    lat_deg = -lat_deg
'    cboNHemi.ListIndex = 1
'  Else
'    cboNHemi.ListIndex = 0
'  End If
   'YFC 20251224 REMARK===============
  
  If cboMeri = "W" Then long_deg = -long_deg

  geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
    Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 1
  
  lintCentralMeridian = zone * 6 - 183
  txtCentralMeridian.Text = Abs(lintCentralMeridian)
  If lintCentralMeridian < 0 Then
    cboCMeri = "W"
  Else
    cboCMeri = "E"
  End If
  
  txtGeo(2).Text = Format(Easting, "#.000")
  txtGeo(3).Text = Format(Northing, "#.000")
  txtGeo(12).Text = zone
  
  CheckGeo


exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdGeo2Utm_Click"
  mblnGeoToUTM = False
  Resume exit_sub
  

End Sub
Private Sub cmdUtm2Geo_Click()
'==============================================================================
'Description:
'
'Date             Programmer     Comments
'22/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
'==============================================================================

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
Dim Easting As Double
Dim Northing As Double
Dim zone As Integer
Dim majorsemi_axis As Double
Dim minorsemi_axis As Double
Dim conversion_type As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

Dim lintCentralMeridian As Integer

  On Error GoTo err_handler
    
  mblnUTMToGeo = True
  Easting = txtGeo(2)
  Northing = txtGeo(3)
  zone = txtGeo(12)
  
'  'YFC 20251224 REMARK===============
  If cboNHemi = "S" Then Northing = -Northing
'  'YFC 20251224 REMARK===============
  
  'SemiMajor_Axis = cboSpheroid.Column(2)
  'SemiMinor_Axis = cboSpheroid.Column(3)
  'SemiMajor_Axis = dbSpheroid.Columns(2).Value
  'SemiMinor_Axis = dbSpheroid.Columns(3).Value
  SemiMajor_Axis = tdbgEllipsoid.Columns(2).value
  SemiMinor_Axis = tdbgEllipsoid.Columns(3).value
    
  geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
    Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 2
  
  txtGeo(0) = Abs(lat_deg)
  txtGeo(15) = Abs(lat_min)
  txtGeo(17) = Format(Abs(lat_sec), "#.00000")

  txtGeo(1) = Abs(long_deg)
  txtGeo(14) = Abs(long_min)
  txtGeo(16) = Format(Abs(long_sec), "#.00000")
  
  If lat_deg < 0 Then
    cboHemi = "S"
    cboHemi.ListIndex = 1 '"S"
  Else
    cboHemi = "N"
    cboHemi.ListIndex = 0 '"N"
  End If
  
  If long_deg < 0 Then
    cboMeri = "W"
    cboMeri.ListIndex = 1
  Else
    cboMeri = "E"
    cboMeri.ListIndex = 0
  End If
  
  lintCentralMeridian = zone * 6 - 183
  txtCentralMeridian.Text = Abs(lintCentralMeridian)
  If lintCentralMeridian < 0 Then
    cboCMeri = "W"
    cboCMeri.ListIndex = 1
  Else
    cboCMeri = "E"
    cboCMeri.ListIndex = 0
  End If
  
  CheckGeo
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdUtm2Geo_Click"
  mblnUTMToGeo = False
  Resume exit_sub
   
End Sub


'Private Function ValidationGeodeticDatum() As Boolean
''==============================================================================
''Description: Validates the fields on the form just before an update.
''
''Date             Programmer     Comments
''22/08/2003        Wei Nang       Initial Creation
''==============================================================================
'
''Dim lrs_Recordset As ADODB.Recordset
'Dim lblnValidationOK As Boolean
''Dim li_Index As Integer
'
'On Error GoTo err_handler
'
'   lblnValidationOK = True
'
'   If Not IsNumeric(Trim(txtGeo(0).Text)) Then
'      MsgBox "Geodetic Datum is not numeric.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(0).SetFocus
'      lblnValidationOK = False
'   ElseIf IsNumeric(Trim(txtGeo(1).Text)) Then
'      MsgBox "Geodetic Datum is not numeric.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(1).SetFocus
'      lblnValidationOK = False
'   ElseIf IsValidDouble(Trim(txtGeo(2).Text)) = False Then
'      MsgBox "Invalid Geodetic Datum not float.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(2).SetFocus
'      lblnValidationOK = False
'   ElseIf IsValidDouble(txtGeo(3).Text) = False Then
'      MsgBox "Invalid Geodetic Datum not float.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(3).SetFocus
'      lblnValidationOK = False
'   ElseIf IsNumeric(Trim(txtGeo(12).Text)) Then
'      MsgBox "Geodetic Datum is not numeric.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(12).SetFocus
'      lblnValidationOK = False
'   ElseIf IsNumeric(Trim(txtGeo(14).Text)) Then
'      MsgBox "Geodetic Datum is not numeric.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(14).SetFocus
'      lblnValidationOK = False
'   ElseIf IsNumeric(Trim(txtGeo(15).Text)) Then
'      MsgBox "Geodetic Datum is not numeric.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(15).SetFocus
'      lblnValidationOK = False
'   ElseIf IsValidDouble(Trim(txtGeo(16).Text)) = False Then
'      MsgBox "Invalid Geodetic Datum not float.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(16).SetFocus
'      lblnValidationOK = False
'   ElseIf IsValidDouble(txtGeo(17).Text) = False Then
'      MsgBox "Invalid Geodetic Datum not float.", vbOKOnly + vbExclamation, "Geodetic Datum"
'      txtGeo(17).SetFocus
'      lblnValidationOK = False
'   End If
'
'
'exit_sub:
'    ValidationGeodeticDatum = lblnValidationOK
'    Exit Function
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".ValidationGeodeticDatum"
'    lblnValidationOK = False
'    Resume exit_sub
'
'End Function

Private Sub GetGeodeticDatum(pvar_Ref_Speroid_ID As VariantTypeConstants, pvar_Ref_Geoid_ID As VariantTypeConstants)
'==============================================================================
'Description: Get the current geodetic datum
'
'Date             Programmer     Comments
'25/08/2003       Wei Nang       Initial Creation
'==============================================================================
Dim i As Integer
Dim lvar_Ellipsoid_Id As VariantTypeConstants
Dim lvar_Datum_Id As VariantTypeConstants

On Error GoTo err_handler
    
'   set defaults for current spheroid
    lvar_Ellipsoid_Id = pvar_Ref_Speroid_ID
    lvar_Datum_Id = pvar_Ref_Geoid_ID
    
    Set xDatum = New XArrayDB
    xDatum.ReDim 1, 1, 0, 5
        
    If Not IsNull(lvar_Ellipsoid_Id) And Not IsNull(lvar_Datum_Id) Then
      i = 0
      If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
         i = xSpheroid.Find(0, 0, CStr(lvar_Ellipsoid_Id))
      Else
         i = xSpheroid.Find(0, 0, lvar_Ellipsoid_Id)
      End If
      If i >= 0 Then
         xDatum(1, 0) = xSpheroid(i, 4)
         If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
            i = xSpheroid.Find(i, 1, CStr(lvar_Datum_Id))
         Else
            i = xSpheroid.Find(i, 1, lvar_Datum_Id)
         End If
         If i >= 0 Then
            xDatum(1, 1) = xSpheroid(i, 5)
            xDatum(1, 2) = xSpheroid(i, 2)
            xDatum(1, 3) = xSpheroid(i, 3)
            xDatum(1, 4) = xSpheroid(i, 0)
            xDatum(1, 5) = xSpheroid(i, 1)
         End If
      End If
    End If

    Set tdbgEllipsoid.Array = xDatum
    tdbgEllipsoid.ReBind
   
exit_sub:
   Exit Sub
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".getGeodeticDatum"
    Resume exit_sub

End Sub

Private Function getPrimaryUTM(pdbl_Easting As Double, pdbl_Northing As Double, pint_Zone As Integer) As Boolean
'==============================================================================
'Description: Gets the primary slot easting and northing
'
'Date             Programmer     Comments
'26/08/2003       Wei Nang       Initial Creation
'==============================================================================

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
Dim Easting As Double
Dim Northing As Double
Dim zone As Integer
Dim majorsemi_axis As Double
Dim minorsemi_axis As Double
Dim conversion_type As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

Dim lblnOk As Boolean
Dim lrs_Recordset As ADODB.Recordset

On Error GoTo err_handler

   lblnOk = False
   Set lrs_Recordset = Nothing
   Set lrs_Recordset = mrs_Main.Clone
   
   lrs_Recordset.Filter = adFilterNone
   lrs_Recordset.Filter = "Platform_ID = " & SqlChar(ms_PlatformID) & " And Primary_Slot = 1"
   
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      If Not IsNull(lrs_Recordset.fields("Lat_Deg").value) Then
         lat_deg = lrs_Recordset.fields("Lat_Deg").value
      End If
      If Not IsNull(lrs_Recordset.fields("Lat_Min").value) Then
         lat_min = lrs_Recordset.fields("Lat_Min").value
      End If
      If Not IsNull(lrs_Recordset.fields("Lat_Sec").value) Then
         lat_sec = lrs_Recordset.fields("Lat_Sec").value
      End If
      
      If Not IsNull(lrs_Recordset.fields("Long_Deg").value) Then
         long_deg = lrs_Recordset.fields("Long_Deg").value
      End If
      If Not IsNull(lrs_Recordset.fields("Long_Min").value) Then
         long_min = lrs_Recordset.fields("Long_Min").value
      End If
      If Not IsNull(lrs_Recordset.fields("Long_Sec").value) Then
         long_sec = lrs_Recordset.fields("Long_Sec").value
      End If
      
   
      'SemiMajor_Axis = cboSpheroid.Column(2)
      'SemiMinor_Axis = cboSpheroid.Column(3)
      SemiMajor_Axis = tdbgEllipsoid.Columns(2).value
      SemiMinor_Axis = tdbgEllipsoid.Columns(3).value
     

'     If cboHemi = "S" Then
'       lat_deg = -lat_deg
'       cboNHemi.ListIndex = 1
'     Else
'       cboNHemi.ListIndex = 0
'     End If
'
'     If cboMeri = "W" Then long_deg = -long_deg
      
      geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
         Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 1
      
'      If lat_deg < 0 Then
'         Northing = Northing * -1
'      End If
      
      
      pdbl_Easting = Easting
      pdbl_Northing = Northing
      pint_Zone = zone
      lblnOk = True
   Else
      'Platform does not have a primary slot set.
      'no calculation
      lblnOk = False
   End If
   
exit_sub:
   getPrimaryUTM = lblnOk
   Set lrs_Recordset = Nothing
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".getPrimaryUTM"
   lblnOk = False
   Resume exit_sub
Resume
End Function


Private Function getFullPrimaryUTM(pdbl_Easting As Double, pdbl_Northing As Double, pint_Zone As Integer, pint_NorthingFactor As Integer) As Boolean
'==============================================================================
'Description: Gets the primary slot easting and northing
'==============================================================================

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
Dim Easting As Double
Dim Northing As Double
Dim zone As Integer
Dim majorsemi_axis As Double
Dim minorsemi_axis As Double
Dim conversion_type As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

Dim lblnOk As Boolean
Dim lrs_Recordset As ADODB.Recordset

On Error GoTo err_handler

   lblnOk = False
   Set lrs_Recordset = Nothing
   Set lrs_Recordset = mrs_Main.Clone
   
   lrs_Recordset.Filter = adFilterNone
   'lrs_Recordset.Filter = "Platform_ID = " & SqlChar(ms_PlatformID) & " And Primary_Slot = 1"
   
   'AS-20140526
   If bUseSlotReference Then
      lrs_Recordset.Filter = "(Platform_ID = " & SqlChar(ms_PlatformID) & " And Primary_Slot = 1) Or " & "(Platform_ID = " & SqlChar(ms_PlatformID) & " And Slot_Number = -1)"
   Else
      lrs_Recordset.Filter = "Platform_ID = " & SqlChar(ms_PlatformID) & " And Primary_Slot = 1"
   End If
   
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      If Not IsNull(lrs_Recordset.fields("Lat_Deg").value) Then
         lat_deg = lrs_Recordset.fields("Lat_Deg").value
      End If
      If Not IsNull(lrs_Recordset.fields("Lat_Min").value) Then
         lat_min = lrs_Recordset.fields("Lat_Min").value
      End If
      If Not IsNull(lrs_Recordset.fields("Lat_Sec").value) Then
         lat_sec = lrs_Recordset.fields("Lat_Sec").value
      End If
      
      If Not IsNull(lrs_Recordset.fields("Long_Deg").value) Then
         long_deg = lrs_Recordset.fields("Long_Deg").value
      End If
      If Not IsNull(lrs_Recordset.fields("Long_Min").value) Then
         long_min = lrs_Recordset.fields("Long_Min").value
      End If
      If Not IsNull(lrs_Recordset.fields("Long_Sec").value) Then
         long_sec = lrs_Recordset.fields("Long_Sec").value
      End If
      
   
      'SemiMajor_Axis = cboSpheroid.Column(2)
      'SemiMinor_Axis = cboSpheroid.Column(3)
      SemiMajor_Axis = tdbgEllipsoid.Columns(2).value
      SemiMinor_Axis = tdbgEllipsoid.Columns(3).value
     

'     If cboHemi = "S" Then
'       lat_deg = -lat_deg
'       cboNHemi.ListIndex = 1
'     Else
'       cboNHemi.ListIndex = 0
'     End If
'
'     If cboMeri = "W" Then long_deg = -long_deg
      
      geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
         Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 1
      
      If lat_deg < 0 Then
         pint_NorthingFactor = -1
      Else
         pint_NorthingFactor = 1
      End If
      
      
      pdbl_Easting = Easting
      pdbl_Northing = Northing
      pint_Zone = zone
      lblnOk = True
   Else
      'Platform does not have a primary slot set.
      'no calculation
      lblnOk = False
   End If
   
exit_sub:
   getFullPrimaryUTM = lblnOk
   Set lrs_Recordset = Nothing
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".getFullPrimaryUTM"
   lblnOk = False
   Resume exit_sub
Resume
End Function

Private Sub txtPlatform_Change(index As Integer)
    DataIsChanged = True
End Sub

Private Sub ManageCancelButton()
    btnCancel.Enabled = mblnDataChanged 'Or mblnPrimarySlotChanged
End Sub

Private Sub txtSlot_Change(index As Integer)
    
    mblnDataChanged = True
    ManageCancelButton
    
End Sub

Private Sub txtSlot_Validate(index As Integer, Cancel As Boolean)

Dim lblnOk As Boolean
Dim ldblEasting As Double
Dim ldblNorthing As Double
Dim lintZone As Integer
Dim lintNorthingFactor As Integer
Dim dOffsetX As Double
Dim dOffsetY As Double

'   Set cu = New UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load

   Select Case index
   
      Case 2
         If Not IsValidDouble(txtSlot(2).Text) Then
            MsgBox VERRORMSG & "Slot Offset X" & VNOTDOUBLE, vbOKOnly + vbExclamation, "Slot"
            txtSlot(2).SetFocus
            Cancel = True
            Exit Sub
         ElseIf Len(Trim(txtSlot(2).Text)) <> 0 And Len(Trim(txtSlot(3).Text)) <> 0 Then
            If mblnFirstEnterOffset = False Then
               chkPrimarySlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
            End If
         ElseIf Len(Trim(txtSlot(2).Text)) = 0 Or Len(Trim(txtSlot(3).Text)) = 0 Then
            chkPrimarySlot.Enabled = False
         End If
      
      Case 3
         If IsValidDouble(Trim(txtSlot(3).Text)) = False Then
            MsgBox VERRORMSG & "Slot Offset Y" & VNOTDOUBLE, vbOKOnly + vbExclamation, "Slot"
            txtSlot(3).SetFocus
            Cancel = True
            Exit Sub
            
         ElseIf Len(Trim(txtSlot(2).Text)) <> 0 And Len(Trim(txtSlot(3).Text)) <> 0 Then
            If mblnFirstEnterOffset = False Then
               chkPrimarySlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'True
            End If
         ElseIf Len(Trim(txtSlot(2).Text)) = 0 Or Len(Trim(txtSlot(3).Text)) = 0 Then
            chkPrimarySlot.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User) 'False
         End If
      
      Case Else
      
   End Select
   
   If chkPrimarySlot.value <> 1 Then
      If txtSlot(2).DataChanged = True Or txtSlot(3).DataChanged = True Then
         If Len(txtSlot(2).Text) = 0 And Len(txtSlot(3).Text) = 0 Then
            txtGeo(0).Text = ""
            txtGeo(1).Text = ""
            txtGeo(15).Text = ""
            txtGeo(14).Text = ""
            txtGeo(17).Text = ""
            txtGeo(16).Text = ""
            txtGeo(2).Text = ""
            txtGeo(3).Text = ""
            'datachanged
         Else 'If Len(txtSlot(2).Text) <> 0 And Len(txtSlot(3).Text) <> 0 Then
            'if not null recal UTM
            'lblnOk = getPrimaryUTM(ldblEasting, ldblNorthing, lintZone)
            lblnOk = getFullPrimaryUTM(ldblEasting, ldblNorthing, lintZone, lintNorthingFactor)
            'If True recal UTM, else no calculations
            If lblnOk = True Then
               If Len(txtSlot(2).Text) <> 0 Then
                  dOffsetX = cu.storeY("Platform_Slots", "Offset_X", CDbl(txtSlot(2).Text))
               End If
               If Len(txtSlot(3).Text) <> 0 Then
                  dOffsetY = cu.storeY("Platform_Slots", "Offset_Y", CDbl(txtSlot(3).Text))
               End If
               ldblEasting = Abs(ldblEasting) + dOffsetX 'CDbl(txtSlot(2).Text)
               ldblNorthing = Abs(ldblNorthing) + dOffsetY 'CDbl(txtSlot(3).Text)
               txtGeo(2).Text = Format$(ldblEasting, "0.000")
               txtGeo(3).Text = Format$(ldblNorthing, "0.000")
               txtGeo(12).Text = Format$(lintZone, "0")
               
               If lintNorthingFactor <> -1 Then
                  cboNHemi.ListIndex = 0
               Else
                  cboNHemi.ListIndex = 1
               End If
               
               cmdUtm2Geo_Click
               
               'datachanged
            Else
               'stays old value and no change to data
               MsgBox "Unexpected Error." & vbCrLf & vbCrLf & "Platform should always have a primary slot.& " & vbCrLf & vbCrLf & "getPrimaryUTM not successful.", vbExclamation + vbOKOnly
               'mblnDataChanged = False
            End If
         End If
         
      End If
   End If
   
   
End Sub


'Private Sub Utm2Geo_Click(pdblEasting As Double, pdblNorthing As Double, pdblZone As Double)
''==============================================================================
''Description:
''
''Date             Programmer     Comments
''26/08/2003       Wei Nang       Initial Creation - Copy from Well Edit form
''==============================================================================
'
'Dim lat_deg As Integer
'Dim lat_min As Integer
'Dim lat_sec As Double
'Dim long_deg As Integer
'Dim long_min As Integer
'Dim long_sec As Double
'Dim Easting As Double
'Dim Northing As Double
'Dim zone As Integer
''Dim majorsemi_axis As Double
''Dim minorsemi_axis As Double
'Dim conversion_type As Integer
'
'Dim SemiMajor_Axis As Double
'Dim SemiMinor_Axis As Double
'
'Dim lintCentralMeridian As Integer
'
'  On Error GoTo err_handler
'
'  Easting = pdblEasting
'  Northing = pdblNorthing
'  zone = pdblZone
'
'  If cboNHemi = "S" Then Northing = -Northing
'
'
'  SemiMajor_Axis = tdbgEllipsoid.Columns(2).Value
'  SemiMinor_Axis = tdbgEllipsoid.Columns(3).Value
'
'  geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
'    Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 2
'
'  lintCentralMeridian = zone * 6 - 183
'  txtCentralMeridian.Text = Abs(lintCentralMeridian)
'  If lintCentralMeridian < 0 Then
'    cboCMeri = "W"
'  Else
'    cboCMeri = "E"
'  End If
'
'
''  txtGeo(0) = Abs(lat_deg)
''  txtGeo(15) = Abs(lat_min)
''  txtGeo(17) = Format(Abs(lat_sec), "#.00000")
''
''  txtGeo(1) = Abs(long_deg)
''  txtGeo(14) = Abs(long_min)
''  txtGeo(16) = Format(Abs(long_sec), "#.00000")
''
''  If lat_deg < 0 Then
''    cboHemi = "S"
''  Else
''    cboHemi = "N"
''  End If
''
''  If long_deg < 0 Then
''    cboMeri = "W"
''  Else
''    cboMeri = "E"
''  End If
''
''  CheckGeo
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".Utm2Geo_Click"
'  Resume exit_sub
'
'End Sub
'


Private Sub TabOrder()
'==============================================================================
'Description: set the tab order in Platform mode.
'
'Date             Programmer     Comments
'1/09/2003       Wei Nang       Initial Creation
'==============================================================================

On Error GoTo err_handler
Exit Sub
   tvwPlatforms.TabIndex = 0
   
   Select Case ms_Tag
   
   Case "P"
      txtPlatform(0).TabIndex = 1
      txtPlatform(1).TabIndex = 2
      txtPlatform(2).TabIndex = 3
      txtPlatform(3).TabIndex = 4
      dbProjects.TabIndex = 5
      dbCountry.TabIndex = 6
      txtPlatform(4).TabIndex = 7
      txtPlatform(5).TabIndex = 8
      cboSlot.TabIndex = 9
      btnAddPlatform.TabIndex = 10
      btnDeletePlatform.TabIndex = 11
      btnAddSlot.TabIndex = 12
      btnDeleteSlot.TabIndex = 13
      btnOk.TabIndex = 14
      btnCancel.TabIndex = 15
   Case "S"
      txtSlot(0).TabIndex = 1
      txtSlot(1).TabIndex = 2
      txtSlot(2).TabIndex = 3
      txtSlot(3).TabIndex = 4
      chkPrimarySlot.TabIndex = 5
      txtGeo(0).TabIndex = 6
      txtGeo(15).TabIndex = 7
      txtGeo(17).TabIndex = 8
      cboHemi.TabIndex = 9
      txtGeo(1).TabIndex = 10
      txtGeo(14).TabIndex = 11
      txtGeo(16).TabIndex = 12
      cboMeri.TabIndex = 13
      txtGeo(2).TabIndex = 14
      txtGeo(3).TabIndex = 15
      tdbgEllipsoid.TabIndex = 16
      cmdGeo2Utm.TabIndex = 17
      cmdUtm2Geo.TabIndex = 18
      btnAddSlot.TabIndex = 19
      btnDeleteSlot.TabIndex = 20
      btnOk.TabIndex = 21
      btnCancel.TabIndex = 22
   Case "root"
      btnAddPlatform.TabIndex = 1
      btnDeletePlatform.TabIndex = 2
      btnAddSlot.TabIndex = 3
      btnDeletePlatform.TabIndex = 4
      btnOk.TabIndex = 5
      btnCancel.TabIndex = 6
   End Select
   
exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TabOrder"
  Resume exit_sub

End Sub

Private Sub LoadGraph()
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

   On Error GoTo err_handler
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   sSql = "SELECT Slot_ID, Slot_Name, Slot_Number, Offset_X,Offset_Y "
   sSql = sSql & " FROM Platform_Slots "
   sSql = sSql & " WHERE Platform_ID=" & SqlChar(ms_PlatformID)
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint

   Do While graSlots.Series.Count > 0
      graSlots.Series.Remove 1
   Loop
   
   If rs.State = adStateOpen Then
      Do While Not rs.EOF
         lSlotNo = rs.fields("Slot_Number").value
         
         
         'Set oSeries = graSlots.Series.Add("Slot #" & lSlotNo, "")
         Set oSeries = graSlots.Series.Add("Slot #" & CStr(lSlotNo), "")
         If SlotInUse(rs.fields("Slot_ID")) Then
            oSeries.SeriesShape = stCircle
            oSeries.SeriesShapeColor = vbGreen
         Else
            oSeries.SeriesShape = stCircle 'stTube
            oSeries.SeriesShapeColor = &HC0C0C0
         End If
         oSeries.SeriesShapeSize = 10
         oSeries.DataLabelHorizontalPos = hPositionRight
         oSeries.DataLabelVerticalPos = vPositionAbove
         
         dOffX = 0
         If Not IsNull(rs.fields("Offset_X").value) Then
            dOffX = cu.getX("Platform_Slots", "Offset_X", rs.fields("Offset_X").value)
         End If
         
         dOffY = 0
         If Not IsNull(rs.fields("Offset_Y").value) Then
            dOffY = cu.getX("Platform_Slots", "Offset_Y", rs.fields("Offset_Y").value)
         End If
         
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         oSeries.ShowDataLabel = True
         oSeries.DataLabelContents = dlSeriesLabel
         
         
         Set oSeries = graSlots.Series.Add(rs.fields("Slot_Name").value, "")
         'If SlotInUse(rs.Fields("Slot_ID")) Then
         '   oSeries.SeriesShape = stCircle
         '   oSeries.SeriesShapeColor = vbGreen
         'Else
            oSeries.SeriesShape = stTube
            oSeries.SeriesShapeColor = vbBlack
         'End If
         oSeries.SeriesShapeSize = 10
               
         'dOffX = cu.getX("Platform_Slots", "Offset_X", rs.Fields("Offset_X").Value)
         'dOffY = cu.getX("Platform_Slots", "Offset_Y", rs.Fields("Offset_Y").Value)
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         
         oSeries.ShowDataLabel = True
         oSeries.DataLabelContents = dlSeriesLabel
         
         
         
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
   
   sMinX = ((sMinX \ 10) - 1) * 10
   sMaxX = ((sMaxX \ 10) + 1) * 10
   sMinY = ((sMinY \ 10) - 1) * 10
   sMaxY = ((sMaxY \ 10) + 1) * 10
   
   graSlots.ChartLabel.Caption = ms_PlatformName & " Platform"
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
   
   graSlots.Refresh
   
exit_sub:
   ReleaseObject cu
   RWEB_Close
   ReleaseObject rs
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitForm()"
   Resume exit_sub
Resume
End Sub

'Abstract   : Set focus to current platform
Private Sub SetCurrentPlatform()
    
    Dim strPlatformId As String
    strPlatformId = GetCurrentPlatformId()
    
    If strPlatformId = "" Then
        Exit Sub
    End If
        
    Dim objNode As Node
    objNode = tvwPlatforms.Nodes(strPlatformId)
    objNode.Selected = True
    
End Sub

'Abstract   : Set focus to current platform slot
Private Sub SetCurrentPlatformSlot()
    
    Dim strSlotId As String
    strSlotId = GetCurrentPlatformSlotId()
    
    If strSlotId = "" Then
        Exit Sub
    End If
    
    Dim objNode As Node
    Set objNode = tvwPlatforms.Nodes(strSlotId)
    objNode.Selected = True
    tvwPlatforms_NodeClick objNode
    
End Sub

'Abstract   : Get current platform
Private Function GetCurrentPlatformId() As String
    
    'Can't find platform if there is no current well
    If Trim$(Current.Well.ID) = "" Then
        Exit Function
    End If
    
    Dim strSQL As String, objPlatformId As Variant
    strSQL = "Select Platform_ID " + _
        "from Platform_Slots Inner Join Well_Table On Platform_Slots.Slot_ID = Well_Table.Slot_ID " + _
        "Where Seq = '" + Current.Well.ID + "'"
    objPlatformId = AdoHelper.GetScalar(strSQL)
    
    If IsEmpty(objPlatformId) Then
        Exit Function
    End If
    
    GetCurrentPlatformId = CStr(objPlatformId)
    
End Function

'Abstract   : Get current platform
Private Function GetCurrentPlatformSlotId() As String
    
    'Can't find platform if there is no current well
    If Trim$(Current.Well.ID) = "" Then
        Exit Function
    End If
    
    Dim strSQL As String, objSlotId As Variant
    strSQL = "Select Slot_ID " + _
        "from Well_Table " + _
        "Where Seq = '" + Current.Well.ID + "'"
    objSlotId = AdoHelper.GetScalar(strSQL)
    
    If IsNull(objSlotId) Then
        Exit Function
    End If
    
    GetCurrentPlatformSlotId = CStr(objSlotId)
    
End Function

Private Property Let DataIsChanged(ByVal value As Boolean)
    mblnDataChanged = value
    ManageCancelButton
End Property

'Abstract   : check against rule: "One platform cannot be in multiple projects"
'AS-20151228
Private Function IsPlatformProjectValid(project_id As String, platform_id As String) As Boolean

Dim sSql As String
Dim adrResult As ADODB.Recordset

   sSql = "select seq from Well_Table where Slot_ID in (" & _
          "select Slot_ID from Platform_Slots where Platform_ID = '#PLATFORM_ID#')" & _
          "and Project_ID <> '#PROJECT_ID#' " & _
          "and Slot_ID is not null"

   sSql = Replace(sSql, "#PLATFORM_ID#", platform_id)
   sSql = Replace(sSql, "#PROJECT_ID#", project_id)
   
   Set adrResult = AdoHelper.GetDisconnectedRecordset(sSql)

   IsPlatformProjectValid = (adrResult.RecordCount = 0)
   
   adrResult.Close
   Set adrResult = Nothing
   
End Function
