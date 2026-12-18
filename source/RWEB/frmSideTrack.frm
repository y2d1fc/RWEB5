VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmSideTrack 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Add/Edit Sidetracks"
   ClientHeight    =   3990
   ClientLeft      =   660
   ClientTop       =   1170
   ClientWidth     =   13065
   ControlBox      =   0   'False
   HelpContextID   =   11
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3990
   ScaleWidth      =   13065
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2340
      TabIndex        =   7
      Top             =   3510
      Width           =   1005
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1230
      TabIndex        =   6
      Top             =   3510
      Width           =   1005
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   3510
      Width           =   1005
   End
   Begin VB.Frame fraSideTrack 
      Caption         =   "Sidetracks"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   12825
      Begin TrueDBGrid80.TDBGrid tdbgSideTrack 
         Height          =   2805
         Left            =   150
         TabIndex        =   2
         Top             =   240
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   4948
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   17
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Sidetrack #"
         Columns(0).DataField=   ""
         Columns(0).DefaultValue=   "Main"
         Columns(0).DefaultValue.vt=   8
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Parent Hole"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Hole Type"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   " Kick Off       Depth      (x MDRT)"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   " Kick Off       Depth      (x TVDRT)"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Kick-Off Date Time"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "    TD             Driller       (x MDRT)"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Total Depth Date Time"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "     TD            Logger       (x MDRT)"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "TD TVD Driller (x TVDRT)"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   12
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).ScrollBars=   3
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=12"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3016"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2937"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=512"
         Splits(0)._ColumnProps(6)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=3069"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2990"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=516"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(14)=   "Column(1).AutoDropDown=1"
         Splits(0)._ColumnProps(15)=   "Column(1).DropDownList=1"
         Splits(0)._ColumnProps(16)=   "Column(2).Width=3175"
         Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=3096"
         Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=516"
         Splits(0)._ColumnProps(21)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(22)=   "Column(2).AutoDropDown=1"
         Splits(0)._ColumnProps(23)=   "Column(2).DropDownList=1"
         Splits(0)._ColumnProps(24)=   "Column(3).Width=1535"
         Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=1455"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=512"
         Splits(0)._ColumnProps(29)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(30)=   "Column(4).Width=2011"
         Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=1931"
         Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=516"
         Splits(0)._ColumnProps(35)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(36)=   "Column(5).Width=3889"
         Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=3810"
         Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=512"
         Splits(0)._ColumnProps(41)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(42)=   "Column(6).Width=1693"
         Splits(0)._ColumnProps(43)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(6)._WidthInPix=1614"
         Splits(0)._ColumnProps(45)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(46)=   "Column(6)._ColStyle=1"
         Splits(0)._ColumnProps(47)=   "Column(6).Order=9"
         Splits(0)._ColumnProps(48)=   "Column(7).Width=3995"
         Splits(0)._ColumnProps(49)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(7)._WidthInPix=3916"
         Splits(0)._ColumnProps(51)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(52)=   "Column(7)._ColStyle=512"
         Splits(0)._ColumnProps(53)=   "Column(7).Order=10"
         Splits(0)._ColumnProps(54)=   "Column(8).Width=1720"
         Splits(0)._ColumnProps(55)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(8)._WidthInPix=1640"
         Splits(0)._ColumnProps(57)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(58)=   "Column(8)._ColStyle=1"
         Splits(0)._ColumnProps(59)=   "Column(8).Order=11"
         Splits(0)._ColumnProps(60)=   "Column(9).Width=2593"
         Splits(0)._ColumnProps(61)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(62)=   "Column(9)._WidthInPix=2514"
         Splits(0)._ColumnProps(63)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(64)=   "Column(9)._ColStyle=1"
         Splits(0)._ColumnProps(65)=   "Column(9).Order=12"
         Splits(0)._ColumnProps(66)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(67)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(69)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(70)=   "Column(10).AllowSizing=0"
         Splits(0)._ColumnProps(71)=   "Column(10)._ColStyle=8196"
         Splits(0)._ColumnProps(72)=   "Column(10).FetchStyle=1"
         Splits(0)._ColumnProps(73)=   "Column(10).Order=1"
         Splits(0)._ColumnProps(74)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(75)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(76)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(77)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(78)=   "Column(11).AllowSizing=0"
         Splits(0)._ColumnProps(79)=   "Column(11)._ColStyle=8196"
         Splits(0)._ColumnProps(80)=   "Column(11).FetchStyle=1"
         Splits(0)._ColumnProps(81)=   "Column(11).Order=2"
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
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   3
         FootLines       =   1
         TabAction       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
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
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1,.fgcolor=&H80000005&"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=107,.parent=2,.namedParent=109"
         _StyleDefs(17)  =   "FilterBarStyle:id=110,.parent=1,.namedParent=112"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=108,.parent=107"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=111,.parent=110"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=60,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=57,.parent=12,.alignment=2"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=58,.parent=13,.alignment=3"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=59,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=88,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=85,.parent=12,.alignment=2"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=86,.parent=13,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=87,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=68,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=65,.parent=12,.alignment=2"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=66,.parent=13,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=67,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=28,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=12,.alignment=2"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=13,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=96,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=93,.parent=12,.alignment=2"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=94,.parent=13,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=95,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=80,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=78,.parent=13,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=79,.parent=15"
         _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=40,.parent=11,.alignment=2,.locked=0"
         _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=37,.parent=12,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=38,.parent=13,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=39,.parent=15"
         _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=84,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=81,.parent=12,.alignment=2"
         _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=82,.parent=13,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=83,.parent=15"
         _StyleDefs(62)  =   "Splits(0).Columns(8).Style:id=44,.parent=11,.alignment=2,.locked=0"
         _StyleDefs(63)  =   "Splits(0).Columns(8).HeadingStyle:id=41,.parent=12,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(8).FooterStyle:id=42,.parent=13,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(8).EditorStyle:id=43,.parent=15"
         _StyleDefs(66)  =   "Splits(0).Columns(9).Style:id=52,.parent=11,.alignment=2,.locked=0"
         _StyleDefs(67)  =   "Splits(0).Columns(9).HeadingStyle:id=49,.parent=12,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(9).FooterStyle:id=50,.parent=13,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(9).EditorStyle:id=51,.parent=15"
         _StyleDefs(70)  =   "Splits(0).Columns(10).Style:id=100,.parent=11,.alignment=3,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(10).HeadingStyle:id=97,.parent=12,.alignment=3"
         _StyleDefs(72)  =   "Splits(0).Columns(10).FooterStyle:id=98,.parent=13,.alignment=3"
         _StyleDefs(73)  =   "Splits(0).Columns(10).EditorStyle:id=99,.parent=15,.locked=-1"
         _StyleDefs(74)  =   "Splits(0).Columns(11).Style:id=106,.parent=11,.alignment=3,.locked=-1"
         _StyleDefs(75)  =   "Splits(0).Columns(11).HeadingStyle:id=103,.parent=12,.alignment=3"
         _StyleDefs(76)  =   "Splits(0).Columns(11).FooterStyle:id=104,.parent=13,.alignment=3"
         _StyleDefs(77)  =   "Splits(0).Columns(11).EditorStyle:id=105,.parent=15"
         _StyleDefs(78)  =   "Named:id=29:Normal"
         _StyleDefs(79)  =   ":id=29,.parent=0"
         _StyleDefs(80)  =   "Named:id=30:Heading"
         _StyleDefs(81)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(82)  =   ":id=30,.wraptext=-1"
         _StyleDefs(83)  =   "Named:id=31:Footing"
         _StyleDefs(84)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(85)  =   "Named:id=32:Selected"
         _StyleDefs(86)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(87)  =   "Named:id=33:Caption"
         _StyleDefs(88)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(89)  =   "Named:id=34:HighlightRow"
         _StyleDefs(90)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(91)  =   "Named:id=35:EvenRow"
         _StyleDefs(92)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(93)  =   "Named:id=36:OddRow"
         _StyleDefs(94)  =   ":id=36,.parent=29"
         _StyleDefs(95)  =   "Named:id=101:Lesson"
         _StyleDefs(96)  =   ":id=101,.parent=36,.locked=-1,.fgpicPosition=6,.bgpicMode=0,.fgbmp=1,.bgbmp=2"
         _StyleDefs(97)  =   "Named:id=102:Document"
         _StyleDefs(98)  =   ":id=102,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=3"
         _StyleDefs(99)  =   "Named:id=109:RecordSelector"
         _StyleDefs(100) =   ":id=109,.parent=30"
         _StyleDefs(101) =   "Named:id=112:FilterBar"
         _StyleDefs(102) =   ":id=112,.parent=29"
         _StyleDefs(103) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAQAAAAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAAx/DH8Mfwx/DH8Mf+d9w3wM"
         _StyleDefs(104) =   "bmp(1):id=1,fwx/DH8Mfwx/DH8Mfwx/LX8tfy1/LX8tfy1/6H3DfC1/LX8tfy1/LX8tfy1/LX8ufy5/Ln8ufy5/"
         _StyleDefs(105) =   "bmp(2):id=1,Ln8ufy5/Ln8ufy5/Ln8ufy5/Ln8uf09/T39Pf09/T39Pf09/T39Pf09/T39Pf09/T39Pf09/UX9R"
         _StyleDefs(106) =   "bmp(3):id=1,f1F/UX9Rf1F/UX8JflF/UX9Rf1F/UX9Rf1F/UX9yf3J/cn9yf3J/cn9yfwp+cn9yf3J/cn9yf3J/"
         _StyleDefs(107) =   "bmp(4):id=1,cn90f3N/c39zf3N/c39zf3N/o3xzf3N/c39zf3N/c39zf3N/dH90f3R/dH90f3R/dH+jfHR/dH90"
         _StyleDefs(108) =   "bmp(5):id=1,f3R/dH90f3R/dH+Vf5V/lX+Vf5V/lX+Vf6N8DH6Vf5V/lX+Vf5V/lX+Vf5V/lX+Vf5V/lX+Vf5V/"
         _StyleDefs(109) =   "bmp(6):id=1,o3xofZV/lX+Vf5V/lX+Vf5V/l3+Xf5d/l3+Xf5d/l3+jfKN8ln+Xf5d/l3+Xf5d/l3+4f7h/uH+4"
         _StyleDefs(110) =   "bmp(7):id=1,f7h/uH+4f6N8o3zyfrh/uH+4f7h/uH+4f7h/uH+4f7h/uH+4f7h/o3yjfC5+uH+4f7h/uH+4f7h/"
         _StyleDefs(111) =   "bmp(8):id=1,un+6f7p/un+6f7p/un+jfKN8T366f7p/un+6f7p/un/bf9t/23/bf9t/23/bf4p9o3xQftt/23/b"
         _StyleDefs(112) =   "bmp(9):id=1,f9t/23/bf9x/3H/cf9x/3H/cf9x/UH6jfNx/3H/cf9x/3H/cf9x/"
         _StyleDefs(113) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAQAAAAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAAx/DH8Mfwx/DH8Mf+d9w3wM"
         _StyleDefs(114) =   "bmp(1):id=2,fwx/DH8Mfwx/DH8Mfwx/LX8tfy1/LX8tfy1/6H3DfC1/LX8tfy1/LX8tfy1/LX8ufy5/Ln8ufy5/"
         _StyleDefs(115) =   "bmp(2):id=2,Ln8ufy5/Ln8ufy5/Ln8ufy5/Ln8uf09/T39Pf09/T39Pf09/T39Pf09/T39Pf09/T39Pf09/UX9R"
         _StyleDefs(116) =   "bmp(3):id=2,f1F/UX9Rf1F/UX8JflF/UX9Rf1F/UX9Rf1F/UX9yf3J/cn9yf3J/cn9yfwp+cn9yf3J/cn9yf3J/"
         _StyleDefs(117) =   "bmp(4):id=2,cn90f3N/c39zf3N/c39zf3N/o3xzf3N/c39zf3N/c39zf3N/dH90f3R/dH90f3R/dH+jfHR/dH90"
         _StyleDefs(118) =   "bmp(5):id=2,f3R/dH90f3R/dH+Vf5V/lX+Vf5V/lX+Vf6N8DH6Vf5V/lX+Vf5V/lX+Vf5V/lX+Vf5V/lX+Vf5V/"
         _StyleDefs(119) =   "bmp(6):id=2,o3xofZV/lX+Vf5V/lX+Vf5V/l3+Xf5d/l3+Xf5d/l3+jfKN8ln+Xf5d/l3+Xf5d/l3+4f7h/uH+4"
         _StyleDefs(120) =   "bmp(7):id=2,f7h/uH+4f6N8o3zyfrh/uH+4f7h/uH+4f7h/uH+4f7h/uH+4f7h/o3yjfC5+uH+4f7h/uH+4f7h/"
         _StyleDefs(121) =   "bmp(8):id=2,un+6f7p/un+6f7p/un+jfKN8T366f7p/un+6f7p/un/bf9t/23/bf9t/23/bf4p9o3xQftt/23/b"
         _StyleDefs(122) =   "bmp(9):id=2,f9t/23/bf9x/3H/cf9x/3H/cf9x/UH6jfNx/3H/cf9x/3H/cf9x/"
         _StyleDefs(123) =   "bmp(0):id=3,KAAAABAAAAAQAAAAAQAQAAAAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAB98H3wffB98H3wffB98H3wf"
         _StyleDefs(124) =   "bmp(1):id=3,fB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98"
         _StyleDefs(125) =   "bmp(2):id=3,H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98AAAAAAAAH3wffB98H3wffB98H3wf"
         _StyleDefs(126) =   "bmp(3):id=3,fB98H3wffB98AAAAfAAAEEIAAAAAH3wffB98H3wffB98H3wffB98AAAAfBhjAAAQQhhjGGMAAAAA"
         _StyleDefs(127) =   "bmp(4):id=3,H3wffB98H3wffB98AAAAfBhjAAAAAAAAEEIQQhhjH3wffB98H3wffB98AAAAfBhjAAAAfAB8AHwA"
         _StyleDefs(128) =   "bmp(5):id=3,AAAAEEIffB98H3wffB98AAAAfBhjAAAAfAB8AHwAfAB8AHwAAAAAH3wffB98H3wAABhjAAAAfAB8"
         _StyleDefs(129) =   "bmp(6):id=3,AHwAfAB8AHwAfAAAH3wffB98H3wffAAAAAAAfAB8AHwAfAB8AHwAfAAAH3wffB98H3wffB98H3wA"
         _StyleDefs(130) =   "bmp(7):id=3,AAAAAHwAfAB8AHwAfAAAH3wffB98H3wffB98H3wffB98H3wAAAAAAHwAfAAAH3wffB98H3wffB98"
         _StyleDefs(131) =   "bmp(8):id=3,H3wffB98H3wffB98H3wAAAAAH3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wf"
         _StyleDefs(132) =   "bmp(9):id=3,fB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98H3wffB98"
      End
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   8730
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmSideTrack.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3540
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   8160
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmSideTrack.frx":04F2
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3540
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9300
      TabIndex        =   0
      Top             =   3540
      Width           =   1005
   End
End
Attribute VB_Name = "frmSideTrack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsSidetrack As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem
Dim EditOK As Boolean
Dim CancelValidate As Boolean
Dim CheckCopyParent As Boolean

Private SaveHoleId As String
Private ThisModule As String
Private DataChanged As Boolean
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Private NewSidetrackID As String
Private NewSideTrackParentID As String

Private bSaving As Boolean


'Sub DoCheckCopySidetrackParent()
'
'On Error GoTo err_handler
'
'    tdbgSideTrack.Enabled = False
'    fraSideTrack.Enabled = False
''   btnClose.Enabled = False
''   cmdCancel.Visible = True
''   Line1.Visible = True
''   Line2.Visible = True
''   Line3.Visible = True
''   Line4.Visible = True
''   Shape1.Visible = True
''   btnOK.Enabled = True
''   btnOK.Visible = True
''
''   MsgBox "Please check your options for copying " _
''        & vbCrLf & "parent-hole data to the new Sidetrack. " _
''        & vbCrLf & "Tick any items you wish to copy, then Press OK.", vbInformation
''
''    btnOK.SetFocus
'
'
'     Load frmCopyParentHole
'     frmCopyParentHole.Show vbModal
'
'     If frmCopyParentHole.ReturnValue = vbOK Then
'       Call btnOK_Click
'     Else
'      'cmdCancel_Click
'     End If
'
'     Unload frmCopyParentHole
'     fraSideTrack.Enabled = True
'     tdbgSideTrack.Enabled = True
'     tdbgSideTrack.SetFocus
'
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    ThisModule = Me.Name & ".DoCheckCopy"
'    LogError Err.Number, Err.Description, ThisModule
'    Resume Next 'exit_sub
'
'End Sub


'Public Sub InitAdd()
'    GetNewBookmark
'    tdbgSideTrack.ReOpen MaxRow
'End Sub


Private Function DeleteRow(Bookmark As Variant) As Boolean
'DeleteRow is called to logically delete a record
'(row) from the array.  The row to be deleted is
'given by the Bookmark parameter.

Dim i As Long, Index As Long
Dim j As Integer
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String

    On Error GoTo err_handler

    'Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
      
    If Index < abs_Start Or Index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    'Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
      
    rsSidetrack.AbsolutePosition = Index
    
   RWEB_Open
   rsSidetrack.ActiveConnection = cnRweb
   rsSidetrack.UpdateBatch
   'Set rsSideTrack.ActiveConnection = Nothing
   'RWEB_Close
    
   cnRweb.BeginTrans
   bInTrans = True
      
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      NavDeleteForeignKey "tblSideTrack", rsSidetrack.fields("HoleID"), 0, False, False
   End If
   
   rsSidetrack.Delete
   rsSidetrack.UpdateBatch
   
   cnRweb.CommitTrans
   bInTrans = False
   
    DeleteRow = True
   
    'RWEB_Open
    'rsSideTrack.ActiveConnection = cnRweb
    'rsSideTrack.UpdateBatch
    Set rsSidetrack.ActiveConnection = Nothing
    RWEB_Close
    UpdateParentHoles
  
    
    'Calibrate scroll bars based on new dataset size
    tdbgSideTrack.ApproxCount = MaxRow
    
exit_function:
    Set rsSidetrack.ActiveConnection = Nothing
    RWEB_Close
    Exit Function
  
err_handler:
    'ThisModule = Me.Name & ".DeleteRow"
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".DeleteRow"
    Resume exit_function

End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long
Dim bm As Variant
Dim X As Variant
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    'Index = IndexFromBookmark(Bookmark, abs_Start)
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_Start Or Index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        If rsSidetrack.State <> adStateOpen Then
            GoTo exit_function
        End If
        
        On Error Resume Next
        bm = rsSidetrack.Bookmark
        On Error GoTo err_handler
       
        rsSidetrack.AbsolutePosition = Index
     
        Select Case Col
          Case 0: GetUserData = rsSidetrack.fields("WellType")
          Case 1
            If IsNull(rsSidetrack.fields("ParentHoleId")) And Not IsNull(rsSidetrack.fields("WellType")) Then
              GetUserData = Current.Well.HoleID
            Else
              GetUserData = rsSidetrack.fields("ParentHoleId")
            End If
          Case 2: GetUserData = rsSidetrack.fields("HoleTypeID")
          Case 3
            Set fld = rsSidetrack.fields("ko_Depth")
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
          Case 4
            Set fld = rsSidetrack.fields("ko_tvd")
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
          Case 5
            'td_datetime, ko_date,
            GetUserData = Format(rsSidetrack.fields("ko_date"), "dd-Mmm-yyyy HH:mm") ' AM/PM")
          Case 6
            Set fld = rsSidetrack.fields("td_drillermd")
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
          Case 7
            'td_datetime
            GetUserData = Format(rsSidetrack.fields("td_datetime"), "dd-Mmm-yyyy HH:mm") ' AM/PM")
          Case 8
            Set fld = rsSidetrack.fields("TD_Loggermd")
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
          Case 9
            Set fld = rsSidetrack.fields("td_drillertvdrt")
            X = cu.getX(stbl, fld.Name, fld.value)
            GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
          Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rsSidetrack.Bookmark = bm
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      ThisModule = Me.Name & ".GetUserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
Resume
End Function


''Private Function GetNewBookmark() As Variant
'''GetNewBookmark is called when we need to create a
'''bookmark for a newly added record (row), in tdbgrid.
''
''    On Error GoTo err_handler
''
''    'Since the grid row index of the last record is
''    '(MaxRow), the next available index for the row
''    'to be added is (MaxRow+1), so create a bookmark for
''    'the new row using MaxRow as an index.
''    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
''
''    'Increment the number of rows in our dataset
''    MaxRow = MaxRow + 1
''
''    'Add a new row to the dataset
''
''    rsSideTrack.AddNew
''
''    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError
''
''retry:
''    NewSidetrackID = CreateGUID
''    rsSideTrack![HoleId] = NewSidetrackID
''    If Err.Number = -2147217887 Then
''        'in FieldChangeCompleteError event adStatus argument is set to
''        'adStatusErrorsOcurred, yet pError object is not set!
''        'try again with a new guid
''        Err.Clear
''        GoTo retry
''    End If
''
''    On Error GoTo err_handler
''    rsSideTrack!WellID = WellID
''    rsSideTrack![Sidetrack] = 1
''    rsSideTrack![ParentHoleID] = HoleId
''    rsSideTrack.Update
''    DataChanged = True
'' '  DoUpdateBatch
''
''
''    '
''    'Calibrate the scroll bars based on the new dataset
''    'size.
''    tdbgSideTrack.ApproxCount = MaxRow
''
''    'set flag to display copy-parent dialogue
''    CheckCopyParent = True
''
''
''exit_function:
''    Exit Function
''
''err_handler:
''    ThisModule = Me.Name & ".GetNewBookmark"
''    LogError Err.Number, Err.Description, ThisModule
''
''    Resume exit_function
''
''End Function


''Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
''' StoreUserData is called from UnboundWriteData to
''' write the newly changed information in the grid to
''' the array.  This function is called once for each
''' field that needs to be stored.  The grid cell that
''' this function is called to store is referenced in
''' the same way as in GetUserData.
''
''Dim Index As Long
''
''    On Error GoTo err_handler
''
''    'Figure out which row the bookmark refers to
''    Index = IndexFromBookmark(Bookmark, 0)
''
''    If Index < abs_Start Or Index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
''        ' Cell position is invalid, so just return null
''        ' to indicate failure
''        StoreUserData = False
''    Else
''
''       rsSideTrack.AbsolutePosition = Index
''  '    rsSideTrack.Edit
''       DataChanged = True
''       Select Case Col
''            Case 0: rsSideTrack.Fields("WellType").Value = IIf(Len(Userval) = 0, Null, Userval)
''            Case 1: rsSideTrack.Fields("ParentHoleId").Value = IIf(Len(Userval) = 0, Null, Userval)
''            Case 2: rsSideTrack.Fields("HoleTypeID").Value = IIf(Len(Userval) = 0, Null, Userval)
''            Case 3
''              Set fld = rsSideTrack.Fields("ko_depth")
''              rsSideTrack.Fields("KO_Depth").Value = cu.storeY(stbl, fld.Name, Userval)
''            Case 4
''              Set fld = rsSideTrack.Fields("ko_tvd")
''              rsSideTrack.Fields("ko_tvd").Value = cu.storeY(stbl, fld.Name, Userval)
''            Case 5: rsSideTrack.Fields("ko_date").Value = IIf(Len(Userval) = 0, Null, Userval)
''            Case 6
''              Set fld = rsSideTrack.Fields("td_drillermd")
''              rsSideTrack.Fields("td_drillermd").Value = cu.storeY(stbl, fld.Name, Userval)
''            Case 7: rsSideTrack.Fields("td_datetime").Value = IIf(Len(Userval) = 0, Null, Userval)
''            Case 8
''              Set fld = rsSideTrack.Fields("TD_Loggermd")
''              rsSideTrack.Fields("TD_Loggermd").Value = cu.storeY(stbl, fld.Name, Userval)
''            Case 9
''              Set fld = rsSideTrack.Fields("td_drillertvdrt")
''              rsSideTrack.Fields("td_drillertvdrt").Value = cu.storeY(stbl, fld.Name, Userval)
''            Case Else
''            ' this should not have happened!
''        End Select
''
''
''        StoreUserData = True
''
''
''    End If
''
''exit_function:
''    Exit Function
''
''err_handler:
''    ThisModule = Me.Name & ".GetNewBookmark"
''    LogError Err.Number, Err.Description, ThisModule
''
''    Resume Next 'exit_function
''
''End Function

              
Private Sub btnAdd_Click()
Dim frmAdd As frmSidetrackAE

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set frmAdd = New frmSidetrackAE
   
   frmAdd.InitialiseAdd
   frmAdd.Show vbModal, Me
   
   If frmAdd.DialogResult = True Then
      With rsSidetrack
         NewSidetrackID = CreateGUID
         .AddNew
         .fields("HoleId").value = NewSidetrackID
         .fields("WellID").value = Current.Well.ID
         .fields("Sidetrack").value = 1
         .fields("ParentHoleID").value = frmAdd.ParentHole
         
         'Sidetrack# (WellType)
         .fields("WellType").value = frmAdd.txtSidetrackNumber.Text
         'HoleType
         .fields("HoleTypeID").value = frmAdd.HoleType
         
         'UWI
         .fields("UWI").value = frmAdd.txtUWI.Text
         
         'Kickoff MD
         .fields("ko_depth").value = cu.storeY("tblSideTrack", "ko_depth", frmAdd.txtKickOffMD.Text)
         'Kickoff TVD
         If Len(frmAdd.txtKickOffTVD.Text) > 0 Then
            .fields("ko_tvd").value = cu.storeY("tblSideTrack", "ko_tvd", frmAdd.txtKickOffTVD.Text)
         End If
         'Kickoff Date/Time
         If Not IsNull(frmAdd.dtpKickOffDate.value) Then
            .fields("ko_date").value = frmAdd.dtpKickOffDate.value
         End If
         
         'TD Driller MD
         If Len(frmAdd.txtDrillerMD.Text) > 0 Then
            .fields("td_drillermd").value = cu.storeY("tblSideTrack", "td_drillermd", frmAdd.txtDrillerMD.Text)
         End If
         'TD Driller TVD
         If Len(frmAdd.txtDrillerTVD.Text) > 0 Then
            .fields("td_drillertvdrt").value = cu.storeY("tblSideTrack", "td_drillertvdrt", frmAdd.txtDrillerTVD.Text)
         End If
         'TD Date/Time
         If Not IsNull(frmAdd.dtpTotalDepthDate.value) Then
            .fields("td_datetime").value = frmAdd.dtpTotalDepthDate.value
         End If
         'TD Logger MD
         If Len(frmAdd.txtTDLoggerMD.Text) > 0 Then
            .fields("td_loggermd").value = cu.storeY("tblSideTrack", "td_loggermd", frmAdd.txtTDLoggerMD.Text)
         End If
'        '   convert UOM
'            Set fld = .Fields("Top_Depth")
'            X = frmShowsAE.txtTopDepth.Text
'            .Fields("Top_Depth").Value = cu.storeY(stbl, fld.Name, X)
'
'            Set fld = .Fields("Bottom_Depth")
'            X = frmShowsAE.txtBottomDepth.Text
'            .Fields("Bottom_Depth").Value = cu.storeY(stbl, fld.Name, X)
'
'            .Fields("Percent_Range").Value = IIf(Len(frmShowsAE.txtPercentRange.Text) > 0, _
'               frmShowsAE.txtPercentRange.Text, Null)
'            .Fields("Shows").Value = IIf(Len(frmShowsAE.txtShow.Text) > 0, _
'               frmShowsAE.txtShow.Text, Null)
           
         .Update
         DataChanged = True
            
         DoUpdateBatch  'Commit the changes

         DoCheckCopySidetrackParent rsSidetrack, NewSidetrackID
      End With
        
      MaxRow = rsSidetrack.RecordCount
        'MaxCol = savemaxcol
      tdbgSideTrack.ReBind
     '  rs_Shows.Bookmark = rs_Shows.LastModified
      If MaxRow > 0 Then
         rsSidetrack.MoveLast
         tdbgSideTrack.Bookmark = MakeBookmark(rsSidetrack.AbsolutePosition)
      End If
        
      btnEdit.Enabled = bWriteOK And modMain.blnWriteWellMaint And rsSidetrack.RecordCount > 0
      btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rsSidetrack.RecordCount > 0
        
   End If
   
   
exit_sub:
   ReleaseObject frmAdd
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnClose_Click()
'    If tdbgSideTrack.DataChanged Then tdbgSideTrack.Update
    If DataChanged Then DoUpdateBatch
    Unload Me
End Sub


Private Sub DoUpdateBatch()
On Error GoTo err_handler

    RWEB_Open
    Set rsSidetrack.ActiveConnection = cnRweb
    rsSidetrack.UpdateBatch
    Set rsSidetrack.ActiveConnection = Nothing
    RWEB_Close
    UpdateParentHoles
    SetParentHoleCombo
    DataChanged = False
    
exit_sub:
    If Not (rsSidetrack Is Nothing) Then
        Set rsSidetrack.ActiveConnection = Nothing
    End If
    RWEB_Close
    Exit Sub
    
err_handler:
    'ThisModule = Me.Name & ".DoUpdateBatch"
    LogError Err.Number, Err.Description, Me.Name & ".DoUpdateBatch"
    Resume exit_sub
     
End Sub

'Private Sub btnOK_Click()
'Dim sSQL As String
'Dim MySideTrackID As String
'Dim bCopyParent As Boolean
'Dim MyParentID As String
'Dim rsTemp As ADODB.Recordset
'
'    On Error GoTo err_handler
'
'    If (frmCopyParentHole.chkPartners.Value = vbChecked) Or (frmCopyParentHole.chkContractors.Value = vbChecked) _
'        Or (frmCopyParentHole.chkCasing.Value = vbChecked) Or (frmCopyParentHole.chkFormations.Value = vbChecked) _
'        Or (frmCopyParentHole.chkTargets.Value = vbChecked) Then
'
'        RWEB_Open
'
'        Set rsSideTrack.ActiveConnection = cnRweb
'        rsSideTrack.UpdateBatch
'        Set rsSideTrack.ActiveConnection = Nothing
'
'        bCopyParent = True
'        cnRweb.BeginTrans
'    Else
'        bCopyParent = False
'    End If
'
'
'    MySideTrackID = NewSidetrackID
'    MySideTrackID = Mid(MySideTrackID, 2, Len(MySideTrackID) - 2)
'    NewSideTrackParentID = rsSideTrack![ParentHoleID]
'    MyParentID = NewSideTrackParentID
'    MyParentID = Mid(MyParentID, 2, Len(MyParentID) - 2)
'
'   'Copy Partner Details from Parent
'   '=================================
'   If frmCopyParentHole.chkPartners.Value = vbChecked Then
'
'      If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
'         sSQL = "INSERT INTO Well_Partner_Table " _
'            & "    (HoleID,Partner,Block_Interest,Participating_Interest) " _
'            & " SELECT " & SqlChar(MySideTrackID) & ",Partner,Block_Interest,Participating_Interest " _
'            & " FROM Well_Partner_Table " _
'            & " WHERE HoleID = " & SqlChar(MyParentID)
'         cnRweb.Execute sSQL
'      Else
'         Set rsTemp = New ADODB.Recordset
'         sSQL = "SELECT Partner,Block_Interest,Participating_Interest FROM Well_Partner_Table WHERE HoleID=" & SqlChar(MyParentID)
'         rsTemp.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'         If rsTemp.State = adStateOpen Then
'            Do While Not rsTemp.EOF
'               sSQL = "INSERT INTO Well_Partner_Table " _
'                  & "    (WPAuto,HoleID,Partner,Block_Interest,Participating_Interest) " _
'                  & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
'                  & " ," & SqlChar(rsTemp.Fields("Partner").Value) _
'                  & " ," & rsTemp.Fields("Block_Interest").Value _
'                  & " ," & rsTemp.Fields("Participating_Interest").Value _
'                  & " ) "
'               cnRweb.Execute sSQL
'               rsTemp.MoveNext
'            Loop
'         End If
'      End If
'   End If
'
'
'   'Copy Contractor Details from Parent
'   '====================================
'   If frmCopyParentHole.chkContractors.Value = vbChecked Then
'      If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
'         sSQL = "INSERT INTO Contractors_Table " _
'            & "    (HoleID,Seq,ContractorTypeLinkID,Equipment_Name,Equipment_Number ) " _
'            & " SELECT " & SqlChar(MySideTrackID) & ",Seq,ContractorTypeLinkID, " _
'            & "     Equipment_Name,Equipment_Number " _
'            & " FROM Contractors_Table " _
'            & " WHERE HoleID = " & SqlChar(MyParentID) _
'            & " ORDER BY Seq"
'         cnRweb.Execute sSQL
'      Else
'         Set rsTemp = New ADODB.Recordset
'         sSQL = "SELECT Seq,ContractorTypeLinkID,Equipment_Name,Equipment_Number " _
'            & " FROM Contractors_Table " _
'            & " WHERE HoleID=" & SqlChar(MyParentID) _
'            & " ORDER BY Seq"
'         rsTemp.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'         If rsTemp.State = adStateOpen Then
'            Do While Not rsTemp.EOF
'               sSQL = "INSERT INTO Contractors_Table " _
'                  & "    (WCAuto,HoleID,Seq,ContractorTypeLinkID,Equipment_Name,Equipment_Number) " _
'                  & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
'                  & " ," & rsTemp.Fields("Seq").Value _
'                  & " ," & SqlChar(rsTemp.Fields("ContractorTypeLinkID").Value) _
'                  & " ," & SqlChar(rsTemp.Fields("Equipment_Name").Value) _
'                  & " ," & SqlChar(rsTemp.Fields("Equipment_Number").Value) _
'                  & " ) "
'               cnRweb.Execute sSQL
'               rsTemp.MoveNext
'            Loop
'         End If
'      End If
'   End If
'
'
'    'Copy Well Casing Details from Parent
'    '=====================================
''    If frmCopyParentHole.chkCasing.Value = vbChecked Then
''        sSQL = "INSERT INTO Well_Casing_Table " _
''            & "    (HoleID,Seq,String,Shoe,Weight,Casing_ID,Casing_OD,Hole_Size,Shoe_Depth_TVDRT, " _
''            & "     Casing_Grade,Casing_Thread,Hole_Depth,Integrity_Test,Test_Type_Code,Test_Depth, " _
''            & "     TestDateTime,CsgSetDateTime) " _
''            & " SELECT " & SqlChar(MySideTrackID) & ",Seq,String,Shoe,Weight,Casing_ID,Casing_OD, " _
''            & "     Hole_Size,Shoe_Depth_TVDRT,Casing_Grade,Casing_Thread,Hole_Depth,Integrity_Test, " _
''            & "     Test_Type_Code,Test_Depth,TestDateTime,CsgSetDateTime " _
''            & " FROM Well_Casing_Table " _
''            & " WHERE HoleID = " & SqlChar(MyParentID) & "" _
''            & " AND Shoe > " & rsSideTrack.Fields("ko_depth").Value _
''            & " ORDER BY Seq"
''        cnRweb.Execute sSQL
''    End If
'
'
'   'Copy Formations Details from Parent
'   '====================================
'   If frmCopyParentHole.chkFormations.Value = vbChecked Then
'      If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
'         sSQL = "INSERT INTO Well_Formation_Tops_Table " _
'            & "    (HoleID,UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID,Depth_Prognosis_MD, " _
'            & "     Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT,ThicknessMD, " _
'            & "     Picks_Based_On,Comments) " _
'            & " SELECT " & SqlChar(MySideTrackID) & ",UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID, " _
'            & "     Depth_Prognosis_MD, Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT, " _
'            & "     ThicknessMD, Picks_Based_On,Comments " _
'            & " FROM Well_Formation_Tops_Table " _
'            & " WHERE HoleID = " & SqlChar(MyParentID) _
'            & " AND   (Actual_Prognosis_MD > " & rsSideTrack.Fields("ko_depth").Value _
'            & "   OR   Depth_Prognosis_MD > " & rsSideTrack.Fields("ko_depth").Value & ") " _
'            & " ORDER BY Seq"
'         cnRweb.Execute sSQL
'      Else
'         Set rsTemp = New ADODB.Recordset
'         sSQL = "SELECT UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID, " _
'            & "     Depth_Prognosis_MD, Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT, " _
'            & "     ThicknessMD, Picks_Based_On,Comments " _
'            & " FROM Well_Formation_Tops_Table " _
'            & " WHERE HoleID=" & SqlChar(MyParentID) _
'            & " AND   (Actual_Prognosis_MD > " & rsSideTrack.Fields("ko_depth").Value _
'            & "   OR   Depth_Prognosis_MD > " & rsSideTrack.Fields("ko_depth").Value & ") " _
'            & " ORDER BY Seq"
'         rsTemp.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'         If rsTemp.State = adStateOpen Then
'            Do While Not rsTemp.EOF
'               sSQL = "INSERT INTO Well_Formation_Tops_Table " _
'                  & "    (FTAuto,HoleID,UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID,Depth_Prognosis_MD, " _
'                  & "     Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT,ThicknessMD, " _
'                  & "     Picks_Based_On,Comments) " _
'                  & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
'                  & " ," & rsTemp.Fields("UserSetID").Value _
'                  & " ," & rsTemp.Fields("Seq").Value
'               sSQL = sSQL & " ," & rsTemp.Fields("BasinID").Value
'               If IsNull(rsTemp.Fields("FmAge").Value) Then
'                  sSQL = sSQL & ",NULL"
'               Else
'                  sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("FmAge"))
'               End If
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("TWT").Value), "NULL", rsTemp.Fields("TWT").Value)
'               If IsNull(rsTemp.Fields("SeismicEvent").Value) Then
'                  sSQL = sSQL & ",NULL"
'               Else
'                  sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("SeismicEvent"))
'               End If
'               sSQL = sSQL & " ," & rsTemp.Fields("FormationID").Value
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Depth_Prognosis_MD").Value), "NULL", rsTemp.Fields("Depth_Prognosis_MD").Value)
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Depth_Prognosis_TVD").Value), "NULL", rsTemp.Fields("Depth_Prognosis_TVD").Value)
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Actual_Prognosis_MD").Value), "NULL", rsTemp.Fields("Actual_Prognosis_MD").Value)
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Actual_Prognosis_TVD").Value), "NULL", rsTemp.Fields("Actual_Prognosis_TVD").Value)
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("ThicknessTVT").Value), "NULL", rsTemp.Fields("ThicknessTVT").Value)
'               sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("ThicknessMD").Value), "NULL", rsTemp.Fields("ThicknessMD").Value)
'               If IsNull(rsTemp.Fields("Picks_Based_On").Value) Then
'                  sSQL = sSQL & ",NULL"
'               Else
'                  sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("Picks_Based_On"))
'               End If
'               If IsNull(rsTemp.Fields("Comments").Value) Then
'                  sSQL = sSQL & ",NULL"
'               Else
'                  sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("Comments"))
'               End If
'               sSQL = sSQL & " ) "
'               cnRweb.Execute sSQL
'               rsTemp.MoveNext
'            Loop
'         End If
'      End If
'   End If
'
'
'   'Copy Targets Details from Parent
'   '=================================
'   If frmCopyParentHole.chkTargets.Value = vbChecked Then
'      'If Not IsNull(rsSideTrack.Fields("ko_tvd").Value) Then
'         If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
'            sSQL = "INSERT INTO Well_Targets_Table " _
'               & "    (HoleID, Seq, Type, Target_Name, Angle, " _
'               & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
'               & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
'               & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec,target_md) " _
'               & " SELECT " & SqlChar(MySideTrackID) & ",Seq, Type, Target_Name, Angle, " _
'               & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
'               & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
'               & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, target_md" _
'               & " FROM Well_Targets_Table " _
'               & " WHERE HoleID = " & SqlChar(MyParentID)
'               '& " AND   (Target_tvd > " & rsSideTrack.Fields("ko_tvd").Value & " OR Target_md > " & rsSideTrack.Fields("ko_depth").Value & ") " _
'               & " ORDER BY Seq"
'            If Not IsNull(rsSideTrack.Fields("ko_tvd").Value) Then
'               sSQL = sSQL & " AND   ( Target_tvd > " & rsSideTrack.Fields("ko_tvd").Value
'               If Not IsNull(rsSideTrack.Fields("ko_depth").Value) Then
'                  sSQL = sSQL & "   OR   Target_MD > " & rsSideTrack.Fields("ko_depth").Value
'               End If
'               sSQL = sSQL & ") "
'            Else
'               If Not IsNull(rsSideTrack.Fields("ko_depth").Value) Then
'                  sSQL = sSQL & "   AND   Target_MD > " & rsSideTrack.Fields("ko_depth").Value
'               End If
'            End If
'
'            sSQL = sSQL & " ORDER BY Seq"
'            cnRweb.Execute sSQL
'         Else
'            Set rsTemp = New ADODB.Recordset
'            sSQL = "SELECT Seq, Type, Target_Name, Angle, " _
'               & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
'               & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
'               & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec,Target_md" _
'               & " FROM Well_Targets_Table " _
'               & " WHERE HoleID=" & SqlChar(MyParentID)
'
'            If Not IsNull(rsSideTrack.Fields("ko_tvd").Value) Then
'               sSQL = sSQL & " AND   ( Target_tvd > " & rsSideTrack.Fields("ko_tvd").Value
'               sSQL = sSQL & ") "
'            End If
'            If Not IsNull(rsSideTrack.Fields("ko_depth").Value) Then
'               sSQL = sSQL & "   OR   Target_MD > " & rsSideTrack.Fields("ko_depth").Value
'            End If
'
'            sSQL = sSQL & " ORDER BY Seq"
'            rsTemp.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'            If rsTemp.State = adStateOpen Then
'               Do While Not rsTemp.EOF
'                  sSQL = "INSERT INTO Well_Targets_Table " _
'                     & "    (WTAuto,HoleID,Seq, Type, Target_Name, Angle, " _
'                     & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
'                     & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
'                     & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec,target_md) " _
'                     & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
'                     & " ," & rsTemp.Fields("Seq").Value
'                  If IsNull(rsTemp.Fields("Type").Value) Then
'                     sSQL = sSQL & ",NULL"
'                  Else
'                     sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("Type"))
'                  End If
'                  If IsNull(rsTemp.Fields("Target_Name").Value) Then
'                     sSQL = sSQL & ",NULL"
'                  Else
'                     sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("Target_Name"))
'                  End If
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Angle").Value), "NULL", rsTemp.Fields("Angle").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("GeometryTypeCode").Value), "NULL", rsTemp.Fields("GeometryTypeCode").Value)
'                  If IsNull(rsTemp.Fields("Tolerance").Value) Then
'                     sSQL = sSQL & ",NULL"
'                  Else
'                     sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("Tolerance"))
'                  End If
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Target_tvd").Value), "NULL", rsTemp.Fields("Target_tvd").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Easting").Value), "NULL", rsTemp.Fields("Easting").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Northing").Value), "NULL", rsTemp.Fields("Northing").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Intersect_Easting").Value), "NULL", rsTemp.Fields("Intersect_Easting").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Intersect_Northing").Value), "NULL", rsTemp.Fields("Intersect_Northing").Value)
'                  If IsNull(rsTemp.Fields("Seismic_Reference").Value) Then
'                     sSQL = sSQL & ",NULL"
'                  Else
'                     sSQL = sSQL & " ," & SqlChar(rsTemp.Fields("Seismic_Reference"))
'                  End If
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("lat_deg").Value), "NULL", rsTemp.Fields("lat_deg").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("lat_min").Value), "NULL", rsTemp.Fields("lat_min").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("lat_sec").Value), "NULL", rsTemp.Fields("lat_sec").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("long_deg").Value), "NULL", rsTemp.Fields("long_deg").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("long_min").Value), "NULL", rsTemp.Fields("long_min").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("long_sec").Value), "NULL", rsTemp.Fields("long_sec").Value)
'                  sSQL = sSQL & " ," & IIf(IsNull(rsTemp.Fields("Target_md").Value), "NULL", rsTemp.Fields("target_md").Value)
'                  sSQL = sSQL & " ) "
'
'                  cnRweb.Execute sSQL
'                  rsTemp.MoveNext
'               Loop
'            End If
'         End If
'      'End If
'   End If
'
'
'   If bCopyParent Then
'      cnRweb.CommitTrans
'   End If
'
'   bCopyParent = False
''   btnOK.Visible = False
''   btnOK.Enabled = False
''   btnClose.Enabled = True
''   cmdCancel.Visible = False
''   fraSideTrack.Enabled = True
''   tdbgSideTrack.Enabled = True
''   tdbgSideTrack.SetFocus
''   Line1.Visible = False
''   Line2.Visible = False
''   Line3.Visible = False
''   Line4.Visible = False
''   Shape1.Visible = False
'   CheckCopyParent = False
'
'exit_function:
'   ReleaseObject rsTemp
'   RWEB_Close
'
'   Exit Sub
'
'
'err_handler:
'   ThisModule = Me.Name & ".btnOK_Click"
'   If bCopyParent Then
'      cnRweb.RollbackTrans
'   End If
'   LogError Err.Number, Err.Description, ThisModule
'
'   Resume exit_function
'Resume
'End Sub


Private Sub cmdCancel_Click()
On Error GoTo err_handler

  EditOK = False
'  tdbgSideTrack.SetFocus
' btnOK.Visible = False
' btnOK.Enabled = False
' btnClose.Enabled = True
' cmdCancel.Visible = False
  fraSidetrack.Enabled = True
  tdbgSideTrack.Enabled = True
  tdbgSideTrack.SetFocus
'  Line1.Visible = False
'  Line2.Visible = False
'  Line3.Visible = False
'  Line4.Visible = False
' Shape1.Visible = False
  
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".cmdCancel_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
    
End Sub


Private Sub btnDelete_Click()
Dim bm_next As Variant
Dim rpos As Long
Dim bInTrans As Boolean

  On Error GoTo err_handler

  rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then
      If (MsgBox("Delete Sidetrack # " & Trim$(tdbgSideTrack.Columns(0)) & "?", vbYesNo + vbQuestion, "Sidetrack Delete") = vbYes) Then
         rsSidetrack.AbsolutePosition = rpos
         
         RWEB_Open
         rsSidetrack.ActiveConnection = cnRweb
         rsSidetrack.UpdateBatch
         cnRweb.BeginTrans
         bInTrans = True
            
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            NavDeleteForeignKey "tblSideTrack", rsSidetrack.fields("HoleID"), 0, False, False
         End If
         
         rsSidetrack.Delete
         rsSidetrack.UpdateBatch
         
         cnRweb.CommitTrans
         bInTrans = False
         
         Set rsSidetrack.ActiveConnection = Nothing
         RWEB_Close
         
         DataChanged = False
         
         UpdateParentHoles
         
         
         MaxRow = rsSidetrack.RecordCount
         tdbgSideTrack.ReBind
         If MaxRow > 0 Then
            ' move bookmark off the deleted record!
            If MaxRow < rpos Then
               tdbgSideTrack.MoveLast
               tdbgSideTrack.Bookmark = MakeBookmark(rsSidetrack.AbsolutePosition)
            Else
               tdbgSideTrack.ApproxCount = MaxRow
            End If
         Else
            HandleEmptyGrid
         End If
      End If
  End If
       
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetCasingData
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
   Resume exit_sub
End Sub

Private Sub btnEdit_Click()
Dim frmEdit As frmSidetrackAE
Dim rpos As Long
Dim bm As Variant

   On Error GoTo err_handler

   rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
    
   If rpos >= abs_Start Then
      rsSidetrack.AbsolutePosition = rpos
      Screen.MousePointer = vbHourglass
      ShowStatus ("Loading Sidetrack Add / Edit Form...")

      Set frmEdit = New frmSidetrackAE
   
      With frmEdit
         .InitialParentHole = rsSidetrack.fields("ParentHoleID").value
         .InitialHoleType = rsSidetrack.fields("HoleTypeID").value
'      .txtMRDate.Text = IIf(IsNull(rs_Shows.Fields("Report_Date").Value), _
'        "", Format(rs_Shows.Fields("Report_Date").Value, "dd-Mmm-yyyy"))
'
'    ' convert depths into output display units
'      Set fld = rs_Shows.Fields("Top_Depth")
'      X = cu.getX(stbl, fld.Name, fld.Value)
'      .txtTopDepth = Format(X, "0.00")
'
'      Set fld = rs_Shows.Fields("Bottom_Depth")
'      X = cu.getX(stbl, fld.Name, fld.Value)
'      .txtBottomDepth = Format(X, "0.00")
'
'      .txtPercentRange.Text = Field2Text(rs_Shows.Fields("Percent_Range").Value)
'      .txtShow.Text = Field2Text(rs_Shows.Fields("Shows").Value)
         SendSidetrackInfo frmEdit
         .InitialiseEdit
      
      End With
   
      'Populate with current record info
       
      frmEdit.Show vbModal, Me
       
      If frmEdit.DialogResult = True Then
         'Save the changes
      
         ReceiveSidetrackInfo frmEdit
         
         If DataChanged Then
            rsSidetrack.Update
            
            DoUpdateBatch
            
            bm = rsSidetrack.Bookmark
            tdbgSideTrack.ReBind
            rsSidetrack.Bookmark = bm
            tdbgSideTrack.Bookmark = MakeBookmark(rsSidetrack.AbsolutePosition)
         End If
      
      End If
   End If
   
exit_sub:
   ReleaseObject frmEdit
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub
   Resume
End Sub


Private Sub ReceiveSidetrackInfo(oEditForm As frmSidetrackAE)
  On Error GoTo err_handler

   ' Receive the current sidetrack information from the Add/Edit screen
    
   DataChanged = False
   With oEditForm
    
      If .txtSidetrackNumber.DataChanged Then
         rsSidetrack.fields("WellType").value = .txtSidetrackNumber.Text
         DataChanged = True
      End If
    
      If .cboHoleType.DataChanged Then
         rsSidetrack.fields("HoleTypeID").value = .HoleType
         DataChanged = True
      End If
    
      'UWI
      If .txtUWI.DataChanged Then
         rsSidetrack.fields("UWI").value = .txtUWI.Text
         DataChanged = True
      End If
    
      If .cboParentHole.DataChanged Then
         rsSidetrack.fields("ParentHoleID").value = .ParentHole
         DataChanged = True
      End If
    
      'Kickoff MD
      If .txtKickOffMD.DataChanged Then
         rsSidetrack.fields("ko_depth").value = cu.storeY("tblSideTrack", "ko_depth", .txtKickOffMD.Text)
         DataChanged = True
      End If
         
      'Kickoff TVD
      If .txtKickOffTVD.DataChanged Then
         If Len(.txtKickOffTVD.Text) > 0 Then
            rsSidetrack.fields("ko_tvd").value = cu.storeY("tblSideTrack", "ko_tvd", .txtKickOffTVD.Text)
         Else
            rsSidetrack.fields("ko_tvd").value = Null
         End If
         DataChanged = True
      End If
      
      'Kickoff Date/Time
      If .dtpKickOffDate.DataChanged Then
         If Not IsNull(.dtpKickOffDate.value) Then
            rsSidetrack.fields("ko_date").value = .dtpKickOffDate.value
         Else
            rsSidetrack.fields("ko_date").value = Null
         End If
         DataChanged = True
      End If

      'TD Driller MD
      If .txtDrillerMD.DataChanged Then
         If Len(.txtDrillerMD.Text) > 0 Then
            rsSidetrack.fields("td_drillermd").value = cu.storeY("tblSideTrack", "td_drillermd", .txtDrillerMD.Text)
         Else
            rsSidetrack.fields("td_drillermd").value = Null
         End If
         DataChanged = True
      End If

      'TD Driller TVD
      If .txtDrillerTVD.DataChanged Then
         If Len(.txtDrillerTVD.Text) > 0 Then
            rsSidetrack.fields("td_drillertvdrt").value = cu.storeY("tblSideTrack", "td_drillertvdrt", .txtDrillerTVD.Text)
         Else
            rsSidetrack.fields("td_drillertvdrt").value = Null
         End If
         DataChanged = True
      End If
      
      'TD Date/Time
      If .dtpTotalDepthDate.DataChanged Then
         If Not IsNull(.dtpTotalDepthDate.value) Then
            rsSidetrack.fields("td_datetime").value = .dtpTotalDepthDate.value
         Else
            rsSidetrack.fields("td_datetime").value = Null
         End If
         DataChanged = True
      End If

      'TD Logger MD
'         If Len(frmAdd.txtTDLoggerMD.Text) > 0 Then
'            .Fields("td_loggermd").Value = cu.storeY("tblSideTrack", "td_loggermd", frmAdd.txtTDLoggerMD.Text)
'         End If
      If .txtTDLoggerMD.DataChanged Then
         If Len(.txtTDLoggerMD.Text) > 0 Then
            rsSidetrack.fields("td_loggermd").value = cu.storeY("tblSideTrack", "td_loggermd", .txtTDLoggerMD.Text)
         Else
            rsSidetrack.fields("td_loggermd").value = Null
         End If
         DataChanged = True
      End If
 
   End With
    
exit_sub:
  Exit Sub
  
err_handler:
  If Err.Number = -2147217887 Then
    Err.Clear
    Resume Next
  End If

  LogError Err.Number, Err.Description, Me.Name & ".ReceiveSidetrackInfo"
  Resume Next 'exit_sub
        
End Sub

Private Sub SendSidetrackInfo(oEditForm As frmSidetrackAE)
   On Error GoTo err_handler
    
   'Send the sidetrack information to the Add/Edit screen
     
   With oEditForm
      .txtSidetrackNumber = rsSidetrack.fields("WellType").value
      'ParentHoleID
      'HoleType
      '.Fields("HoleTypeID").Value = frmAdd.HoleType
      
         'UWI
         If Not IsNull(rsSidetrack.fields("UWI").value) Then
            .txtUWI.Text = rsSidetrack.fields("UWI").value
         Else
            .txtUWI.Text = ""
         End If
      
         'Kickoff MD
         If Not IsNull(rsSidetrack.fields("ko_depth").value) Then
            .txtKickOffMD.Text = Format$(cu.getX("tblSideTrack", "ko_depth", rsSidetrack.fields("ko_depth").value), "0.00")
         Else
            .txtKickOffMD.Text = ""
         End If
         
         'Kickoff TVD
         If Not IsNull(rsSidetrack.fields("ko_tvd").value) Then
            .txtKickOffTVD.Text = Format$(cu.getX("tblSideTrack", "ko_tvd", rsSidetrack.fields("ko_tvd").value), "0.00")
         Else
            .txtKickOffTVD.Text = ""
         End If
         
         'Kickoff Date/Time
         If Not IsNull(rsSidetrack.fields("ko_date").value) Then
            .dtpKickOffDate.value = rsSidetrack.fields("ko_date").value
         Else
            .dtpKickOffDate.value = Now
            .dtpKickOffDate.value = Null
         End If
         
         'TD Driller MD
         If Not IsNull(rsSidetrack.fields("td_drillermd").value) Then
            .txtDrillerMD.Text = Format$(cu.getX("tblSideTrack", "td_drillermd", rsSidetrack.fields("td_drillermd").value), "0.00")
         Else
            .txtDrillerMD.Text = ""
         End If
         
         'TD Driller TVD
         If Not IsNull(rsSidetrack.fields("td_drillertvdrt").value) Then
            .txtDrillerTVD.Text = Format$(cu.getX("tblSideTrack", "td_drillertvdrt", rsSidetrack.fields("td_drillertvdrt").value), "0.00")
         Else
            .txtDrillerTVD.Text = ""
         End If
         
         'TD Date/Time
         If Not IsNull(rsSidetrack.fields("td_datetime").value) Then
            .dtpTotalDepthDate.value = rsSidetrack.fields("td_datetime").value
         Else
            .dtpTotalDepthDate.value = Now
            .dtpTotalDepthDate.value = Null
         End If
         
         'TD Logger MD
         If Not IsNull(rsSidetrack.fields("td_loggermd").value) Then
            .txtTDLoggerMD.Text = Format$(cu.getX("tblSideTrack", "td_loggermd", rsSidetrack.fields("td_loggermd").value), "0.00")
         Else
            .txtTDLoggerMD.Text = ""
         End If
      
      
'
'
'      Set fld = rs_Casing.Fields("Shoe_Depth_TVDRT")
'      .fShoeTVDRT = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblShoeTVDRT.Caption
'      .lblShoeTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Weight")
'      .fWeight = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblWeight.Caption
'      .lblWeight.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Casing_ID")
'      .fCasingID = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblCasingID.Caption
'      .lblCasingID.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Casing_OD")
'      .fCasingOD = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblCasingOD.Caption
'      .lblCasingOD.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Hole_Size")
'      .fHoleSize = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblHoleSize.Caption
'      .lblHoleSize.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Hole_Depth")
'      .fHoleDepth = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblHoleDepth.Caption
'      .lblHoleDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Hole_Depth_TVDRT")
'      .fHoleDepthTVDRT = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblHoleDepthTVDRT.Caption
'      .lblHoleDepthTVDRT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      frmCasingAddEdit.sCasingGrade = "" & rs_Casing.Fields("Casing_Grade").Value
'
'      Set fld = rs_Casing.Fields("Integrity_Test")
'      .fIntegrityPressure = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblIntegrityPressure.Caption
'      .lblIntegrityPressure.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      Set fld = rs_Casing.Fields("Test_Depth")
'      .fTestDepth = cu.getX(stbl, fld.Name, fld.Value)
'      sCap = .lblTestDepth.Caption
'      .lblTestDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
'        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'      .sTestType = rs_Casing.Fields("Test_Type_Code").Value
'      .sCasingThread = "" & rs_Casing.Fields("Casing_Thread").Value
'
'      .dTestDate = rs_Casing.Fields("TestDateTime").Value
'      .dCsgSetDate = rs_Casing.Fields("CsgSetDateTime").Value
'
'      If Not IsNull(rs_Casing.Fields("Open_Hole").Value) Then
'         .bOpenHole = (rs_Casing.Fields("Open_Hole").Value <> 0)
'      Else
'         .bOpenHole = False
'      End If
   End With
   
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SendSidetrackInfo"
   Resume exit_sub
  
End Sub

Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rsSidetrack.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID 'rsSideTrack.Fields("HoleId").Value
        frm.EditMode = 1
        
        frm.SourceKeyId = rsSidetrack.fields("HoleID").value
        frm.SourceTableName = "tblSideTrack"

        frm.SourceTitle = "SideTrack"
        frm.SourceItem = rsSidetrack.fields("Sidetrack").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rsSidetrack.fields("HoleID").value
    
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdDocs_Click"
    Resume exit_sub


End Sub

Private Sub cmdLessons_Click()
    'Lessons Learnt Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rsSidetrack.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = rsSidetrack.fields("HoleId").value
        frm.EditMode = 1
        
        frm.SourceKeyId = rsSidetrack.fields("HoleID").value
        frm.SourceTableName = "tblSideTrack"

        frm.SourceTitle = "SideTrack"
        frm.SourceItem = rsSidetrack.fields("Sidetrack").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rsSidetrack.fields("HoleID").value
    
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
    Resume exit_sub

End Sub

'Private Sub DTPicker1_LostFocus()
'  DTPicker1.Visible = False
'End Sub

'Private Sub DTPicker1_Validate(Cancel As Boolean)
'  If tdbgSideTrack.Col = 5 And IsNull(DTPicker1.Value) Then
'    MsgBox "Kick-Off start date/time is mandatory."
'    Cancel = True
'    Exit Sub
'  End If
'  tdbgSideTrack.Columns(tdbgSideTrack.Col).Text = _
'    Format(DTPicker1.Value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
'  CancelValidate = False
'  EditOK = True
'  tdbgSideTrack.SetFocus
'  DTPicker1.Visible = False
'End Sub

Private Sub Form_Load()
 
Dim cItem As TrueDBGrid80.ValueItem
Dim sSql As String
Dim rs As ADODB.Recordset
Dim sCap As String

    On Error GoTo err_handler
   
   FontFormControls Me
  
   Me.Caption = "View Sidetracks"
   
  ' btnOK.Enabled = False
  ' btnOK.Visible = False
    EditOK = True
    CheckCopyParent = False
    SaveHoleId = Current.Well.HoleID
    MaxCol = 11
    DataChanged = False
    tdbgSideTrack.Columns(0).Button = False
    tdbgSideTrack.EditDropDown = False
    CancelValidate = False
' '  DTPicker1.Value = Null
'    DTPicker1.Format = dtpCustom
'    DTPicker1.CustomFormat = "dd-MMM-yyyy HH:mm" ' tt"
     
'   set units conversion object
    If Not frmWellEdit.cu Is Nothing Then
      Set cu = frmWellEdit.cu
    Else
      Set cu = New UOM
      cu.connectionString = cnRweb.connectionString
      cu.Load cu.connectionString, Cur_DisplayUnit
    End If
    
    stbl = "tblSideTrack"
  
    SetupGridRecordSet Current.Well.HoleID
    
      'Lessons Learnt Code
    tdbgSideTrack.Columns(10).Width = 21 * Screen.TwipsPerPixelX
    tdbgSideTrack.Columns(10).HeadingStyle.ForegroundPicture = tdbgSideTrack.Styles("Lesson").ForegroundPicture
    tdbgSideTrack.Columns(10).HeadingStyle.ForegroundPicturePosition = tdbgSideTrack.Styles("Lesson").ForegroundPicturePosition
    tdbgSideTrack.Columns(10).HeadingStyle.TransparentForegroundPicture = True
    
  tdbgSideTrack.Columns(11).Width = 21 * Screen.TwipsPerPixelX
  tdbgSideTrack.Columns(11).HeadingStyle.ForegroundPicture = tdbgSideTrack.Styles("Document").ForegroundPicture
  tdbgSideTrack.Columns(11).HeadingStyle.ForegroundPicturePosition = tdbgSideTrack.Styles("Document").ForegroundPicturePosition
  tdbgSideTrack.Columns(11).HeadingStyle.TransparentForegroundPicture = True
    
    
    SetParentHoleCombo
    
'   set hole type combo
    sSql = "SELECT WellClassID, Class_Name " _
      & "From LU_Well_Classification where Class_Type = 'H' " _
      & "ORDER BY Class_Name"
    Set rs = New ADODB.Recordset
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    tdbgSideTrack.Columns(2).ValueItems.Clear
    tdbgSideTrack.Columns(2).ValueItems.Translate = True
    tdbgSideTrack.Columns(2).ValueItems.Presentation = dbgComboBox
    Set cItem = New TrueDBGrid80.ValueItem
    
    Do While Not rs.EOF
      cItem.DisplayValue = rs![Class_Name]
      cItem.value = rs!WellClassID
      tdbgSideTrack.Columns(2).ValueItems.Add cItem
      rs.MoveNext
    Loop
    
    ReleaseObject rs
    
    'Don't display drop down button
    tdbgSideTrack.Columns(2).AutoDropDown = False
    tdbgSideTrack.Columns(2).Button = False
    tdbgSideTrack.Columns(2).ButtonAlways = False
    
'
'   set units labels on grid-column headings
'
'   kick off depth
    Set fld = rsSidetrack.fields("ko_depth")
    sCap = tdbgSideTrack.Columns(3).Caption
    'tdbgSideTrack.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    sCap = "Kick Off" & vbLf & "Depth" & vbLf & "(" & cu.Label(stbl, fld.Name) & " MDRT)"
    tdbgSideTrack.Columns(3).Caption = sCap
    
'   kick off depth
    Set fld = rsSidetrack.fields("ko_tvd")
    sCap = tdbgSideTrack.Columns(4).Caption
    'tdbgSideTrack.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    sCap = "Kick Off" & vbLf & "Depth" & vbLf & "(" & cu.Label(stbl, fld.Name) & " TVDRT)"
    tdbgSideTrack.Columns(4).Caption = sCap
          
'   TD Driller
    Set fld = rsSidetrack.fields("td_drillermd")
    sCap = tdbgSideTrack.Columns(6).Caption
    'tdbgSideTrack.Columns(6).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    sCap = "TD" & vbLf & "Driller" & vbLf & "(" & cu.Label(stbl, fld.Name) & " MDRT)"
    tdbgSideTrack.Columns(6).Caption = sCap
    
'   TD Logger
    Set fld = rsSidetrack.fields("td_loggermd")
    sCap = tdbgSideTrack.Columns(8).Caption
    'tdbgSideTrack.Columns(8).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    sCap = "TD" & vbLf & "Logger" & vbLf & "(" & cu.Label(stbl, fld.Name) & " MDRT)"
    tdbgSideTrack.Columns(8).Caption = sCap
    
'   TD TVD Driller
    Set fld = rsSidetrack.fields("td_drillertvdrt")
    sCap = tdbgSideTrack.Columns(9).Caption
    'tdbgSideTrack.Columns(9).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    sCap = "TD TVD" & vbLf & "Driller" & vbLf & "(" & cu.Label(stbl, fld.Name) & " TVDRT)"
    tdbgSideTrack.Columns(9).Caption = sCap
   
   
'   setup read-write security
   'Add/Edit/Delete no longer performed via the Grid
    tdbgSideTrack.AllowAddNew = False 'bWriteOK And modMain.blnWriteWellMaint
    tdbgSideTrack.AllowDelete = False 'bWriteOK And modMain.blnWriteWellMaint
    tdbgSideTrack.AllowUpdate = False 'bWriteOK And modMain.blnWriteWellMaint
  
'   tdbgSideTrack.Columns(4).Button = bWriteOK And modMain.blnWriteWellMaint 'True
'   tdbgSideTrack.Columns(4).ButtonAlways = False
'   tdbgSideTrack.Columns(4).ButtonPicture = mdiGeois.imlInterpolate.ListImages(2).Picture
   
'   tdbgSideTrack.Columns(9).Button = bWriteOK And modMain.blnWriteWellMaint 'True
'   tdbgSideTrack.Columns(9).ButtonAlways = False
'   tdbgSideTrack.Columns(9).ButtonPicture = mdiGeois.imlInterpolate.ListImages(2).Picture
  
   btnAdd.Enabled = bWriteOK And modMain.blnWriteWellMaint
   btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And MaxRow > 0

   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnEdit.Caption = "&View..."
   End If
   
  
exit_sub:
    ReleaseObject rs
    RWEB_Close
   
   'Security
   LockFormControls Me, "EDITWELL"
   btnClose.Enabled = True
   cmdDocs.Enabled = True
   cmdLessons.Enabled = modMain.blnReadLessons
   cmdDocs.Enabled = modMain.blnReadLinkedDocument
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next

End Sub
Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
    sSql = "SELECT HoleID, WellID, Sidetrack, ParentHoleID, HoleTypeID, " _
    & " WellType, ko_depth, ko_tvd, td_drillermd, td_loggermd, " _
    & " td_drillertvdrt, td_datetime, ko_date, datecreated, lastupdated, L.LLSourceId, D.SourceId, UWI " _
    & " FROM (tblSideTrack " _
    & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on tblSideTrack.HoleID = L.LLSourceId) " _
    & "Left Join (Select Distinct SourceId from Linked_Docs) D on tblSideTrack.HoleID = D.SourceId " _
    & " WHERE WellID = " & SqlChar(Current.Well.ID) & " ORDER BY WellType"
    
    Set rsSidetrack = Nothing
    Set rsSidetrack = New ADODB.Recordset
    RWEB_Open
    rsSidetrack.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsSidetrack.Properties.Item("Unique Table") = "tblSideTrack"
    rsSidetrack.Properties("Update Criteria") = adCriteriaKey
    Set rsSidetrack.ActiveConnection = Nothing
    RWEB_Close
    
    rsSidetrack.Filter = "SideTrack <> 0" '= 1"
    MaxRow = rsSidetrack.RecordCount
    MaxCol = 12
    
    tdbgSideTrack.ReBind
    tdbgSideTrack.ApproxCount = MaxRow
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rsSidetrack.MoveFirst
            rsSidetrack.Find "HoleId = " & SqlChar(RecordId)
            If rsSidetrack.EOF Then rsSidetrack.MoveLast
        Else
            rsSidetrack.MoveLast
        End If
        tdbgSideTrack.Bookmark = MakeBookmark(rsSidetrack.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
End Sub

Private Sub SetParentHoleCombo()
Dim CurParentID As Variant
Dim CurBM As Variant
Dim i As Long

    On Error GoTo err_handler

    Set cItem = New TrueDBGrid80.ValueItem
    tdbgSideTrack.Columns(1).ValueItems.Clear
    'cItem.DisplayValue = rsSideTrack.Fields("WellType").Value ' "Main"
    rsSidetrack.Filter = "SideTrack=0"
    cItem.DisplayValue = rsSidetrack.fields("WellType").value ' "Main"
    cItem.value = rsSidetrack!HoleID
    tdbgSideTrack.Columns(1).ValueItems.Add cItem
    tdbgSideTrack.Columns(1).ValueItems.Translate = True
    tdbgSideTrack.Columns(1).ValueItems.Presentation = dbgComboBox
    rsSidetrack.Filter = "SideTrack<>0" '=1"
    Do While Not rsSidetrack.EOF
        cItem.value = rsSidetrack!HoleID
        cItem.DisplayValue = rsSidetrack.fields("WellType").value & ""
        tdbgSideTrack.Columns(1).ValueItems.Add cItem
        rsSidetrack.MoveNext
    Loop
    
    'Don't display drop down button
    tdbgSideTrack.Columns(1).AutoDropDown = False
    tdbgSideTrack.Columns(1).Button = False
    tdbgSideTrack.Columns(1).ButtonAlways = False

    If rsSidetrack.RecordCount > 0 Then rsSidetrack.MoveFirst
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".SetParentHoleCombo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub Form_Resize()
   tdbgSideTrack.Width = fraSidetrack.Width - (tdbgSideTrack.Left * 2)
   btnClose.Left = Me.ScaleWidth - btnClose.Width - (Screen.TwipsPerPixelX * 8)
   
   btnEdit.Left = btnAdd.Left + btnAdd.Width + (Screen.TwipsPerPixelX * 8)
   btnDelete.Left = btnEdit.Left + btnEdit.Width + (Screen.TwipsPerPixelX * 8)
   
   cmdDocs.Left = btnClose.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Current.Well.HoleID = SaveHoleId
    Set rsSidetrack = Nothing
End Sub


Private Sub tdbgSideTrack_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
'Dim Col As TrueDBGrid80.Column
'
'   Set Col = tdbgSideTrack.Columns(ColIndex)
'   CancelValidate = False
'   If bWriteOK And modMain.blnWriteWellMaint Then
'      If ColIndex = 5 Or ColIndex = 7 Then
'         Cancel = True
'         CancelValidate = True
'         'NOTE - Bug in Grid - need to reference 1 column to the right to get
'         ' correct Left position for column - caused by changing the column order and
'         ' having column(10) shown in position 0
'         DTPicker1.Left = tdbgSideTrack.Splits(0).Columns(ColIndex + 2).Left + tdbgSideTrack.Left '270
'         DTPicker1.Top = tdbgSideTrack.RowTop(tdbgSideTrack.row) + tdbgSideTrack.Top '360
'         DTPicker1.Width = tdbgSideTrack.Columns(ColIndex).Width + (Screen.TwipsPerPixelX * 3) '10
'         DTPicker1.Visible = True
'         DTPicker1.Value = tdbgSideTrack.Columns(ColIndex).Value
'         If IsNull(DTPicker1.Value) Then
'            DTPicker1.Value = Now
'            DTPicker1.Value = Null
'         End If
'         DTPicker1.SetFocus
'      End If
'   End If
End Sub

Private Sub tdbgSideTrack_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
'
'    Dim i As Integer
'
'    On Error GoTo err_handler
'
'    If Len(Trim(tdbgSideTrack.Columns(ColIndex))) = 0 And ColIndex <> 0 Then
'        Exit Sub
'    End If
'
'    Select Case ColIndex
'        Case 3, 4
'            If Not IsNumeric(tdbgSideTrack.Columns(ColIndex)) Then
'                MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
'                Cancel = True
'            End If
'        Case 6
'             'Check that the TD is greater than the Kickoff depth
'            If Len(Trim(tdbgSideTrack.Columns(6).Text)) > 0 _
'              And Len(Trim(tdbgSideTrack.Columns(3).Text)) > 0 Then
'              If Val(tdbgSideTrack.Columns(6).Value) < Val(tdbgSideTrack.Columns(3).Value) Then
'                i = MsgBox("TD Driller MDRT Depth should be greater than the Kick Off Depth. Save anyway?", _
'                      vbYesNo + vbQuestion, "Validation Error")
'                If i = vbNo Then
'                  Cancel = -1
'                  EditOK = False
'                End If
'              End If
'            End If
'        Case 8
'            If Len(Trim(tdbgSideTrack.Columns(8).Text)) > 0 _
'              And Len(Trim(tdbgSideTrack.Columns(3).Text)) > 0 Then
'              If Val(tdbgSideTrack.Columns(8).Value) < Val(tdbgSideTrack.Columns(3).Value) Then
'                i = MsgBox("TD Logger MDRT Depth should be greater than the Kick Off Depth. Save anyway?", _
'                      vbYesNo + vbQuestion, "Validation Error")
'                If i = vbNo Then
'                  Cancel = -1
'                  EditOK = False
'                End If
'              End If
'            End If
'        Case 9
'            If Len(Trim(tdbgSideTrack.Columns(9).Text)) > 0 _
'              And Len(Trim(tdbgSideTrack.Columns(4).Text)) > 0 Then
'              If Val(tdbgSideTrack.Columns(9).Value) < Val(tdbgSideTrack.Columns(4).Value) Then
'                i = MsgBox("TD TVD Driller Depth should be greater than the Kick Off Depth. Save anyway?", _
'                      vbYesNo + vbQuestion, "Validation Error")
'                If i = vbNo Then
'                  Cancel = -1
'                  EditOK = False
'                End If
'              End If
'            End If
'        Case 0
'            If Len(Trim(tdbgSideTrack.Columns(ColIndex))) = 0 Then
'                MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
'                Cancel = True
'            Else
'                tdbgSideTrack.Columns(0).Text = tdbgSideTrack.Columns(0).Text
'            End If
'        Case 5, 7
'          If IsDate(tdbgSideTrack.Columns(ColIndex)) Then
'            tdbgSideTrack.Columns(ColIndex).Text = _
'              Format(tdbgSideTrack.Columns(ColIndex), "dd-Mmm-yyyy hh:mm AM/PM")
'          End If
'        '
'    End Select
''    If Len(Trim(tdbgSideTrack.Columns(9).Text)) > 0 Then
''    If Val(tdbgSideTrack.Columns(9).Value) < Val(tdbgSideTrack.Columns(4).Value) Then
''      i = MsgBox("TD TVD Driller Depth should be greater than the Kick Off Depth. Save anyway?", _
''            vbYesNo + vbQuestion, "Validation Error")
''      If i = vbNo Then
''        Cancel = -1
''        EditOK = False
''      End If
''    End If
''  End If
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    ThisModule = Me.Name & ".tdbgSidetrack_BeforeColUpdate"
'    LogError Err.Number, Err.Description, ThisModule
'    Resume exit_sub
'

End Sub


Private Sub tdbgSideTrack_BeforeDelete(Cancel As Integer)
'Dim sMsg As String
'
'    sMsg = "Delete Sidetrack # " & Trim$(tdbgSideTrack.Columns(0)) & "?"
'    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
'        Cancel = -1
'        Exit Sub
'    End If
'
End Sub





Private Sub tdbgSideTrack_BeforeUpdate(Cancel As Integer)
'  Dim i As Integer
'
'  If CancelValidate Then Exit Sub
'
'  EditOK = True
'
'  If rsSideTrack.RecordCount = 0 Then Exit Sub
'
'  'Check mandatory columns:-
'  If Len(Trim(tdbgSideTrack.Columns(0).Text)) = 0 Then
'    MsgBox "SideTrack # field is mandatory."
'    Cancel = -1
'    EditOK = False
'  ElseIf Len(Trim(tdbgSideTrack.Columns(1).Text)) = 0 Then
'    MsgBox "Parent Hole field is mandatory."
'    Cancel = -1
'    EditOK = False
'  ElseIf Len(Trim(tdbgSideTrack.Columns(2).Text)) = 0 Then
'    MsgBox "Hole Type is mandatory."
'    Cancel = -1
'    EditOK = False
'  ElseIf Len(Trim(tdbgSideTrack.Columns(3).Text)) = 0 Then
'    MsgBox "Kick-Off Depth is mandatory."
'    Cancel = -1
'    EditOK = False
'  End If
'
'' check parent hole kick-off depth is above this sidetrack kick-off
'  For i = 1 To UBound(ParentHoles, 2)
'    If ParentHoles(3, i) = tdbgSideTrack.Columns(1).Value Then
'      If Val(tdbgSideTrack.Columns(3).Value) < ParentHoles(2, i) Then
'         MsgBox "Kick-Off Depth must be below Parent-Hole Kick-Off."
'         Cancel = -1
'         EditOK = False
'         Exit Sub
'      End If
'      If Not IsNull(ParentHoles(4, i)) Then
'        If Val(tdbgSideTrack.Columns(3).Value) > ParentHoles(4, i) Then
'          MsgBox "Kick-Off Depth must be above Parent-Hole TD."
'          Cancel = -1
'          EditOK = False
'          Exit Sub
'        End If
'      End If
'      Exit For
'    End If
'  Next
'

End Sub


Private Sub tdbgSideTrack_ButtonClick(ByVal ColIndex As Integer)
'Dim dblMD As Double
'Dim oNewPoint As PDSISCALC.cSurveyPoint
'Static bInHere As Boolean
'Dim lMeasureDepthIdx As Long
'
'   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then Exit Sub
'
'   If bInHere Then
'      Exit Sub
'   End If
'
'   bInHere = True
'
'   DoEvents
'
'   If ColIndex <> 4 And ColIndex <> 9 Then
'      GoTo exit_sub
'   End If
'
'   If ColIndex = 4 Then
'      lMeasureDepthIdx = 3
'   Else
'      lMeasureDepthIdx = 6
'   End If
'
'   If Not IsNumeric(tdbgSideTrack.Columns(lMeasureDepthIdx).Value) Then
'      GoTo exit_sub
'   End If
'
'   dblMD = tdbgSideTrack.Columns(lMeasureDepthIdx).Value
'
'   Set oNewPoint = InterpolatePoint(dblMD)
'   If Not (oNewPoint Is Nothing) Then
'      tdbgSideTrack.Columns(ColIndex).Value = Format$(oNewPoint.TrueVerticalDepth, "0.0")
'   End If
'
'exit_sub:
'   bInHere = False

End Sub

Private Sub tdbgSideTrack_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
'Dim Col As TrueDBGrid80.Column
'
'   Set Col = tdbgSideTrack.Columns(ColIndex)
'   CancelValidate = False
'   DTPicker1.Visible = False
'
'   If bWriteOK And modMain.blnWriteWellMaint Then
'      If ColIndex = 5 Or ColIndex = 7 Then
'         CancelValidate = True
'         'NOTE - Bug in Grid - need to reference 1 column to the right to get
'         ' correct Left position for column - caused by changing the column order and
'         ' having column(10) shown in position 0
'         DTPicker1.Left = tdbgSideTrack.Splits(0).Columns(ColIndex + 2).Left + tdbgSideTrack.Left '270
'         DTPicker1.Top = tdbgSideTrack.RowTop(tdbgSideTrack.row) + tdbgSideTrack.Top '360
'         DTPicker1.Width = tdbgSideTrack.Columns(ColIndex).Width + (Screen.TwipsPerPixelX * 3) '10
'         DTPicker1.Visible = True
'         DTPicker1.Value = tdbgSideTrack.Columns(ColIndex).Value
'         If IsNull(DTPicker1.Value) Then
'            DTPicker1.Value = Now
'            DTPicker1.Value = Null
'         End If
'      End If
'   End If
End Sub

Private Sub tdbgSideTrack_DblClick()
    If tdbgSideTrack.Bookmark = 0 Then Exit Sub
    Select Case tdbgSideTrack.Col
        Case 10
            cmdLessons_Click
        Case 11
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select

End Sub

Private Sub tdbgSideTrack_Error(ByVal DataError As Integer, Response As Integer)
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        MsgBox "Error from True DBGrid: " & tdbgSideTrack.ErrorText
        Response = 0
    End If
End Sub


Private Sub tdbgSideTrack_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
    
        If rsSidetrack.State <> adStateOpen Then
            Exit Sub
        End If
        rsSidetrack.AbsolutePosition = rpos
        
        If Col = 10 Then
            If Not IsNull(rsSidetrack.fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = tdbgSideTrack.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = tdbgSideTrack.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 11 Then
            If Not IsNull(rsSidetrack.fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = tdbgSideTrack.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = tdbgSideTrack.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If

End Sub

Private Sub tdbgSideTrack_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 17 Then
'        tdbgSideTrack.EditActive = True
'    End If
End Sub


Private Sub tdbgSideTrack_LostFocus()
'   If tdbgSideTrack.DataChanged Then
'      If Not bSaving Then
'         If EditOK And Not CancelValidate Then
'            tdbgSideTrack.Update
'         End If
'      End If
'   End If
End Sub


Private Sub tdbgSideTrack_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'Dim Col As TrueDBGrid80.Column
'Dim ColIndex As Integer
'
'   ColIndex = tdbgSideTrack.Col
'   Set Col = tdbgSideTrack.Columns(ColIndex)
'   CancelValidate = False
'   DTPicker1.Visible = False
'   If bWriteOK And modMain.blnWriteWellMaint Then
'      If ColIndex = 5 Or ColIndex = 7 Then
'         CancelValidate = True
'
'         'NOTE - Bug in Grid - need to reference 1 column to the right to get
'         ' correct Left position for column - caused by changing the column order and
'         ' having column(10) shown in position 0
'         DTPicker1.Left = tdbgSideTrack.Splits(0).Columns(ColIndex + 2).Left + tdbgSideTrack.Left '270
'         DTPicker1.Top = tdbgSideTrack.RowTop(tdbgSideTrack.row) + tdbgSideTrack.Top '360
'         DTPicker1.Width = tdbgSideTrack.Columns(ColIndex).Width + (Screen.TwipsPerPixelX * 3) '10
'         DTPicker1.Visible = True
'         DTPicker1.Value = tdbgSideTrack.Columns(ColIndex).Value
'         If IsNull(DTPicker1.Value) Then
'            DTPicker1.Value = Now()
'            DTPicker1.Value = Null
'         End If
'      End If
'   End If
'
''  Dim rpos As Long
''
''  On Error GoTo err_handler
''
''  rpos = IndexFromBookmark(tdbgSideTrack.GetBookmark(0), 0)
''
''  If rpos >= abs_Start Then _
''      rsSideTrack.AbsolutePosition = rpos
''
''exit_sub:
''  Exit Sub
''
''err_handler:
''  ThisModule = Me.Name & ".tdbgSideTrack_RowColChange"
''  LogError Err.Number, Err.Description, ThisModule
''  Resume exit_sub
'
End Sub


Private Sub tdbgSideTrack_Scroll(Cancel As Integer)
'If tdbgSideTrack.Col = 5 Or tdbgSideTrack.Col = 7 Then
'    tdbgSideTrack.Col = 6
'End If
End Sub

Private Sub tdbgSideTrack_SelChange(Cancel As Integer)
'
'   tdbgSideTrack.SetFocus
'
End Sub


Private Sub tdbgSideTrack_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
'
'Dim i As Integer, non_null As Integer, icount As Integer
'Dim NewVal As Variant
'
'    bSaving = True
'
'    On Error GoTo err_handler
'
''   Create a new row in the array and get a bookmark for
''   the new row
'    NewRowBookmark = GetNewBookmark()
'
'    NewSideTrackParentID = HoleId
'
'    'Loop over all the columns of the row, storing non-Null values
'    icount = 0
'    For i = 0 To RowBuf.ColumnCount - 1
'        'Note that since only one row of data may be
'        'added at a time, the first index of the row
'        'buffer Value array is always 0.
'        NewVal = RowBuf.Value(0, i)
'        If IsNull(NewVal) Then
'            'The row buffer does not contain a value for
'            'this column.  A default value should be set.
'            'A convenient value is the default value for
'            'the column.
'            NewVal = tdbgSideTrack.Columns(i).DefaultValue
'        Else
'            'Now store the new values.
'            If Not StoreUserData(NewRowBookmark, i, NewVal) Then
'                'Storage of the data has failed.  Delete the
'                'added row using a function, DeleteRow, which
'                'takes a bookmark as an argument.  Also,
'                'indicate that the update has failed by setting
'                'RowCount to 0.
'                DeleteRow NewRowBookmark
'                RowBuf.RowCount = 0
'                Exit Sub          ' It failed, so exit the event.
'            Else
'                If i = 1 Then
'                    NewSideTrackParentID = NewVal
'                End If
'                icount = icount + 1  'count successful column changes
'            End If
'        End If
'    Next i
'
'    If icount > 0 Then
'        rsSideTrack.Update
'        DataChanged = True
'        HoleId = rsSideTrack!HoleId
'        DoUpdateBatch
'    End If
'
'    DoCheckCopy
'
'
'exit_sub:
'   bSaving = False
'
'   Exit Sub
'
'err_handler:
'   ThisModule = Me.Name & ".tdbgSideTrack_UnboundAddData"
'   LogError Err.Number, Err.Description, ThisModule
'   Resume exit_sub

End Sub


Private Sub tdbgSideTrack_UnboundDeleteRow(Bookmark As Variant)
'' UnboundDeleteRow is fired when the user deletes an
'' existing row in the Unbound grid.  This event alerts
'' the user that the program must delete the row
'' specified by the Bookmark parameter from the dataset.
'' Here, an auxiliary function (DeleteRow) is used to do
'' this.
'
'    If Not DeleteRow(Bookmark) Then Bookmark = Null
'
End Sub


Private Sub tdbgSideTrack_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
  
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    
    RowsFetched = 0
      
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
        Next j
    
        ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
    ' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    ' Set the approximate scroll bar position. Only
    ' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
        ApproximatePosition = NewPosition
    tdbgSideTrack.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".tdbgSideTrack_UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub tdbgSideTrack_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
'
'Dim i As Integer, icount As Integer
'
'    On Error GoTo err_handler
'
'    bSaving = True
'
'    'Loop over all the columns of the row, storing
'    'all values
'    icount = 0
'    For i = 0 To RowBuf.ColumnCount - 1
'        If Not IsNull(RowBuf.Value(0, i)) Then
'            If Not StoreUserData(WriteLocation, i, RowBuf.Value(0, i)) Then
'                RowBuf.RowCount = 0 ' Tell the grid the
'                                    ' update failed, so
'            Else                    ' exit the event.
'               icount = icount + 1
'            End If
'        End If
'    Next i
'
'    If icount > 0 Then
'        rsSideTrack.Update
'        DataChanged = True
'        HoleId = rsSideTrack!HoleId
'        DoUpdateBatch
'    End If
'
'    If CheckCopyParent Then DoCheckCopy
'
'exit_sub:
'    bSaving = False
'    Exit Sub
'
'err_handler:
'    ThisModule = Me.Name & ".tdbgSideTrack_UnboundWriteData"
'    LogError Err.Number, Err.Description, ThisModule
'    Resume exit_sub
'
End Sub

Private Sub tdbgSideTrack_Validate(Cancel As Boolean)
'  Dim i As Long
'
'  If CancelValidate Then Exit Sub
'
'  EditOK = True
'
'  If rsSideTrack.RecordCount = 0 Then Exit Sub
'
'  'Check mandatory columns:-
'  If Len(Trim(tdbgSideTrack.Columns(0).Text)) = 0 Then
'    MsgBox "SideTrack # field is mandatory."
'    Cancel = -1
'    EditOK = False
'  ElseIf Len(Trim(tdbgSideTrack.Columns(1).Text)) = 0 Then
'    MsgBox "Parent Hole field is mandatory."
'    Cancel = -1
'    EditOK = False
'  ElseIf Len(Trim(tdbgSideTrack.Columns(2).Text)) = 0 Then
'    MsgBox "Hole Type is mandatory."
'    Cancel = -1
'    EditOK = False
'  ElseIf Len(Trim(tdbgSideTrack.Columns(3).Text)) = 0 Then
'    MsgBox "Kick-Off Depth is mandatory."
'    Cancel = -1
'    EditOK = False
'  End If
'
'  'Check that the TD is greater than the Kickoff depth
'  If Len(Trim(tdbgSideTrack.Columns(6).Text)) > 0 Then
'    If Val(tdbgSideTrack.Columns(6).Value) < Val(tdbgSideTrack.Columns(3).Value) Then
'      i = MsgBox("TD Driller MDRT Depth should be greater than the Kick Off Depth. Save anyway?", _
'            vbYesNo + vbQuestion, "Validation Error")
'      If i = vbNo Then
'        Cancel = -1
'        EditOK = False
'      End If
'    End If
'  End If
'
'  If Len(Trim(tdbgSideTrack.Columns(9).Text)) > 0 Then
'    If Val(tdbgSideTrack.Columns(9).Value) < Val(tdbgSideTrack.Columns(4).Value) Then
'      i = MsgBox("TD TVD Driller Depth should be greater than the Kick Off Depth. Save anyway?", _
'            vbYesNo + vbQuestion, "Validation Error")
'      If i = vbNo Then
'        Cancel = -1
'        EditOK = False
'      End If
'    End If
'  End If
'  If Len(Trim(tdbgSideTrack.Columns(8).Text)) > 0 Then
'    If Val(tdbgSideTrack.Columns(8).Value) < Val(tdbgSideTrack.Columns(3).Value) Then
'      i = MsgBox("TD Logger MDRT Depth should be greater than the Kick Off Depth. Save anyway?", _
'            vbYesNo + vbQuestion, "Validation Error")
'      If i = vbNo Then
'        Cancel = -1
'        EditOK = False
'      End If
'    End If
'  End If
'
'' check parent hole kick-off depth is above this sidetrack kick-off
'  For i = 0 To UBound(ParentHoles, 2) - 1
'    If ParentHoles(3, i) = tdbgSideTrack.Columns(1).Value Then
'      If Val(tdbgSideTrack.Columns(3).Value) < ParentHoles(2, i) Then
'         MsgBox "Kick-Off Depth must be below Parent-Hole Kick-Off."
'         Cancel = -1
'         EditOK = False
'         Exit Sub
'      End If
'      If Not IsNull(ParentHoles(4, i)) Then
'        If Val(tdbgSideTrack.Columns(3).Value) > ParentHoles(4, i) Then
'          MsgBox "Kick-Off Depth must be above Parent-Hole TD."
'          Cancel = -1
'          EditOK = False
'          Exit Sub
'        End If
'      End If
'      Exit For
'    End If
'  Next
'
'
'
End Sub


Private Sub HandleEmptyGrid()
    
    On Error GoTo err_handler
    
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
      
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rsSidetrack.RecordCount = 0) Then
        If bWriteOK And modMain.blnWriteWellMaint Then
            'We'll prompt the user
            If (MsgBox("There are no sidetracks. Add sidetrack?", vbYesNo, "No Sidetrack") = vbYes) Then
                btnAdd.SetFocus
                SendKeys "~"
            Else
                btnClose.SetFocus
                SendKeys "~"
            End If
        Else
          MsgBox "There are no Sidetacks.", vbOKOnly
          btnClose_Click
        End If
    End If
    
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
   Resume exit_sub
    
End Sub


