VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmFormation 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Formation Tops"
   ClientHeight    =   6525
   ClientLeft      =   870
   ClientTop       =   1755
   ClientWidth     =   13905
   ControlBox      =   0   'False
   HelpContextID   =   45
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6525
   ScaleWidth      =   13905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   10620
      MaskColor       =   &H00FF00FF&
      Picture         =   "FRMATION.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   6060
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   12060
      MaskColor       =   &H00FF00FF&
      Picture         =   "FRMATION.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   6060
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame fraWellView 
      Caption         =   "Well View"
      Height          =   705
      Left            =   5310
      TabIndex        =   3
      Top             =   90
      Width           =   3495
      Begin VB.ComboBox cboHoleSection 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   3255
      End
   End
   Begin VB.Frame fraThickness 
      Caption         =   "Reporting Thickness"
      Height          =   705
      Left            =   9750
      TabIndex        =   5
      Top             =   90
      Width           =   3495
      Begin VB.OptionButton optFormationThick 
         Caption         =   "Thickness TVT"
         Height          =   315
         Index           =   1
         Left            =   1800
         TabIndex        =   7
         Top             =   270
         Width           =   1425
      End
      Begin VB.OptionButton optFormationThick 
         Caption         =   "Thickness MD"
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   6
         Top             =   270
         Width           =   1425
      End
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   11580
      MaskColor       =   &H00FF00FF&
      Picture         =   "FRMATION.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   6060
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   11100
      MaskColor       =   &H00FF00FF&
      Picture         =   "FRMATION.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   6060
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "Copy Dataset..."
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      ToolTipText     =   "Copy current to another dataset"
      Top             =   210
      Width           =   1485
   End
   Begin VB.CommandButton cmdInsert 
      Caption         =   "&Insert..."
      Height          =   375
      Left            =   1425
      TabIndex        =   13
      ToolTipText     =   "Insert Formation above currently selected record"
      Top             =   6060
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid dbgFormation 
      DragIcon        =   "FRMATION.frx":0D9B
      Height          =   4455
      Left            =   180
      TabIndex        =   9
      Top             =   1050
      Width           =   13515
      _ExtentX        =   23839
      _ExtentY        =   7858
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Basin"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation Name"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Predicted        Depth    (x MDRT)"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Predicted         Depth    (x TVDRT)"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "  Actual        Depth      (x MDRT)"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "  Actual         Depth      (x TVDRT)"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Picks Based On"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Comments"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Hole"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Thickness (x MD)"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Thickness (x TVT)"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   4
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Show Depth Line"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   4
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Show Formation Label"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   15
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowSizing=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColSelect=   0   'False
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=15"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2699"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2619"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=512"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=4"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=0"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=5"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1614"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1535"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=514"
      Splits(0)._ColumnProps(18)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=6"
      Splits(0)._ColumnProps(20)=   "Column(3).Width=1614"
      Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=1535"
      Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=514"
      Splits(0)._ColumnProps(25)=   "Column(3).Order=7"
      Splits(0)._ColumnProps(26)=   "Column(4).Width=1614"
      Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=1535"
      Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=514"
      Splits(0)._ColumnProps(31)=   "Column(4).Order=8"
      Splits(0)._ColumnProps(32)=   "Column(5).Width=1614"
      Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=1535"
      Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(37)=   "Column(5).Order=9"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=512"
      Splits(0)._ColumnProps(43)=   "Column(6).Order=14"
      Splits(0)._ColumnProps(44)=   "Column(7).Width=4974"
      Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=4895"
      Splits(0)._ColumnProps(47)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=512"
      Splits(0)._ColumnProps(49)=   "Column(7).Order=15"
      Splits(0)._ColumnProps(50)=   "Column(8).Width=1058"
      Splits(0)._ColumnProps(51)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(8)._WidthInPix=979"
      Splits(0)._ColumnProps(53)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=8193"
      Splits(0)._ColumnProps(55)=   "Column(8).Order=3"
      Splits(0)._ColumnProps(56)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(57)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(58)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(59)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(60)=   "Column(9).FetchStyle=1"
      Splits(0)._ColumnProps(61)=   "Column(9).Order=1"
      Splits(0)._ColumnProps(62)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(63)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(65)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(10).FetchStyle=1"
      Splits(0)._ColumnProps(67)=   "Column(10).Order=2"
      Splits(0)._ColumnProps(68)=   "Column(11).Width=1508"
      Splits(0)._ColumnProps(69)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(70)=   "Column(11)._WidthInPix=1429"
      Splits(0)._ColumnProps(71)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(72)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(73)=   "Column(11)._ColStyle=8706"
      Splits(0)._ColumnProps(74)=   "Column(11).FetchStyle=1"
      Splits(0)._ColumnProps(75)=   "Column(11).Order=10"
      Splits(0)._ColumnProps(76)=   "Column(12).Width=1508"
      Splits(0)._ColumnProps(77)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(12)._WidthInPix=1429"
      Splits(0)._ColumnProps(79)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(81)=   "Column(12)._ColStyle=8706"
      Splits(0)._ColumnProps(82)=   "Column(12).FetchStyle=1"
      Splits(0)._ColumnProps(83)=   "Column(12).Order=11"
      Splits(0)._ColumnProps(84)=   "Column(13).Width=1244"
      Splits(0)._ColumnProps(85)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(86)=   "Column(13)._WidthInPix=1164"
      Splits(0)._ColumnProps(87)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(88)=   "Column(13)._ColStyle=1"
      Splits(0)._ColumnProps(89)=   "Column(13).Order=12"
      Splits(0)._ColumnProps(90)=   "Column(14).Width=1482"
      Splits(0)._ColumnProps(91)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(92)=   "Column(14)._WidthInPix=1402"
      Splits(0)._ColumnProps(93)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(94)=   "Column(14)._ColStyle=1"
      Splits(0)._ColumnProps(95)=   "Column(14).Order=13"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DataMode        =   2
      DefColWidth     =   0
      HeadLines       =   3
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      OLEDropMode     =   1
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
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=103,.parent=2,.namedParent=105"
      _StyleDefs(19)  =   "FilterBarStyle:id=106,.parent=1,.namedParent=108"
      _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2,.alignment=3"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8,.namedParent=34"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=104,.parent=103"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=107,.parent=106"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=64,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=61,.parent=12,.alignment=3"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=62,.parent=13,.alignment=3"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=63,.parent=15"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=28,.parent=11,.alignment=1,.wraptext=-1,.locked=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=12,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=13,.alignment=3"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=15"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=40,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=37,.parent=12,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=38,.parent=13,.alignment=3"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=39,.parent=15"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=44,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=41,.parent=12,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=42,.parent=13,.alignment=3"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=43,.parent=15"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=48,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=45,.parent=12,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=46,.parent=13,.alignment=3"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=47,.parent=15"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=52,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=49,.parent=12,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=50,.parent=13,.alignment=3"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=51,.parent=15"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=56,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=53,.parent=12,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=54,.parent=13,.alignment=3"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=55,.parent=15"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=72,.parent=11,.alignment=2,.locked=-1"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=69,.parent=12,.alignment=3"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=70,.parent=13,.alignment=3"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=71,.parent=15"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=86,.parent=11"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=12"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=13"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=15"
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=90,.parent=11"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=87,.parent=12"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=88,.parent=13"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=89,.parent=15"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=76,.parent=11,.alignment=1,.locked=-1"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=73,.parent=12,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=74,.parent=13,.alignment=3"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=75,.parent=15"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=82,.parent=11,.alignment=1,.locked=-1"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=79,.parent=12,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=80,.parent=13,.alignment=3"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=81,.parent=15"
      _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=98,.parent=11,.alignment=2,.locked=0"
      _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=95,.parent=12,.alignment=3"
      _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=96,.parent=13,.alignment=3"
      _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=97,.parent=15"
      _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=102,.parent=11,.alignment=2,.locked=0"
      _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=99,.parent=12,.alignment=3"
      _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=100,.parent=13,.alignment=3"
      _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=101,.parent=15"
      _StyleDefs(92)  =   "Named:id=29:Normal"
      _StyleDefs(93)  =   ":id=29,.parent=0"
      _StyleDefs(94)  =   "Named:id=30:Heading"
      _StyleDefs(95)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(96)  =   ":id=30,.wraptext=-1"
      _StyleDefs(97)  =   "Named:id=31:Footing"
      _StyleDefs(98)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(99)  =   "Named:id=32:Selected"
      _StyleDefs(100) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(101) =   "Named:id=33:Caption"
      _StyleDefs(102) =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(103) =   "Named:id=34:HighlightRow"
      _StyleDefs(104) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(105) =   "Named:id=35:EvenRow"
      _StyleDefs(106) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(107) =   "Named:id=36:OddRow"
      _StyleDefs(108) =   ":id=36,.parent=29"
      _StyleDefs(109) =   "Named:id=77:Lesson"
      _StyleDefs(110) =   ":id=77,.parent=36,.fgpicPosition=6,.fgbmp=1"
      _StyleDefs(111) =   "Named:id=78:Document"
      _StyleDefs(112) =   ":id=78,.parent=77,.fgbmp=2"
      _StyleDefs(113) =   "Named:id=105:RecordSelector"
      _StyleDefs(114) =   ":id=105,.parent=30"
      _StyleDefs(115) =   "Named:id=108:FilterBar"
      _StyleDefs(116) =   ":id=108,.parent=29"
      _StyleDefs(117) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
      _StyleDefs(118) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
      _StyleDefs(119) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
      _StyleDefs(120) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
      _StyleDefs(121) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
      _StyleDefs(122) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
      _StyleDefs(123) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
      _StyleDefs(124) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
      _StyleDefs(125) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
      _StyleDefs(126) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
      _StyleDefs(127) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
      _StyleDefs(128) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
      _StyleDefs(129) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
      _StyleDefs(130) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
      _StyleDefs(131) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
      _StyleDefs(132) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
      _StyleDefs(133) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
      _StyleDefs(134) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
      _StyleDefs(135) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
      _StyleDefs(136) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
      _StyleDefs(137) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
      _StyleDefs(138) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
      _StyleDefs(139) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
      _StyleDefs(140) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
      _StyleDefs(141) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
      _StyleDefs(142) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
      _StyleDefs(143) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
      _StyleDefs(144) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
      _StyleDefs(145) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
      _StyleDefs(146) =   "bmp(14):id=2,//8A//8A//8A/w=="
   End
   Begin VB.Frame Frame2 
      Caption         =   "Formation Tops"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4800
      Left            =   90
      TabIndex        =   8
      Top             =   825
      Width           =   13725
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   4110
      TabIndex        =   15
      ToolTipText     =   "Delete currently selected record"
      Top             =   6060
      Width           =   1215
   End
   Begin VB.CommandButton btnEditFormation 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   2760
      TabIndex        =   14
      ToolTipText     =   "Edit Currently Selected Record"
      Top             =   6060
      Width           =   1215
   End
   Begin VB.CommandButton btnAddFormation 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   90
      TabIndex        =   12
      ToolTipText     =   "Add a new formation"
      Top             =   6060
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   12525
      TabIndex        =   19
      Top             =   6060
      Width           =   1260
   End
   Begin TrueDBGrid80.TDBGrid dbUserSet 
      Height          =   300
      Left            =   960
      TabIndex        =   1
      Top             =   240
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   529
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
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Data Set"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   330
      Width           =   735
   End
   Begin VB.Label lblNumTops 
      Caption         =   "Label3"
      Height          =   255
      Left            =   2010
      TabIndex        =   11
      Top             =   5700
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Number of Formations = "
      Height          =   255
      Left            =   90
      TabIndex        =   10
      Top             =   5700
      Width           =   1935
   End
End
Attribute VB_Name = "frmFormation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 45
Option Explicit

Private rs_Formation As ADODB.Recordset
Private rs_clone As ADODB.Recordset
Private rs_Tops  As ADODB.Recordset
Private rs_Basin As ADODB.Recordset
Private inumrecs As Integer
Private ThisModule As String
Private DataChanged As Boolean
Private cu As UOM
Private cuProgTVD As UOM
Private cuActMD As UOM
Private cuActTVD As UOM
Private cuThickMD As UOM
Private cuThickTVD As UOM

Dim dragFromBM As Variant
Dim overCol As Integer
Dim overRow As Long

Dim xUserSet As XArrayDB
Dim bLoaded As Boolean

Dim bUpdateSketch As Boolean

Dim colHoleID As Collection
Dim colHoleName As Collection
   

Const tblUNIT = "Well_Formation_Tops_Table"
Const fmtDEPTH = "#.0"
Const C_FRAME_CAP = "View Formation Tops for "

'20151009 Erwin - Modify change Prognosed -> Predictedc

Public Sub Initialise()
  DataChanged = False
End Sub

Private Sub ReceiveFormationInfo()
 
  Dim stbl As String
  Dim X As Variant

  On Error GoTo err_handler
  stbl = "Well_Formation_Tops_Table"

  DataChanged = False
  
' Receive the current Formation information from the Add/Edit screen

  'rs_Formation.Fields("UserSetID").Value = Cur_UserSet   -- Moved this to the ADD and INSERT events
  If Not IsNull(rs_Formation.Fields("FormationID").value) Then
    If rs_Formation.Fields("FormationID").value <> frmFormationAddEdit.lFormationID Then
      rs_Formation.Fields("FormationID").value = frmFormationAddEdit.lFormationID
      DataChanged = True
    End If
  Else
    rs_Formation.Fields("FormationID").value = frmFormationAddEdit.lFormationID
    DataChanged = True
  End If
  
  If Not IsNull(rs_Formation.Fields("BasinID").value) Then
    If rs_Formation.Fields("BasinID").value <> frmFormationAddEdit.lBasinID Then
      rs_Formation.Fields("BasinID").value = frmFormationAddEdit.lBasinID
      DataChanged = True
    End If
  ElseIf frmFormationAddEdit.lBasinID > 0 Then
    rs_Formation.Fields("BasinID").value = frmFormationAddEdit.lBasinID
    DataChanged = True
  End If
  
  X = frmFormationAddEdit.fDepthMD
  If frmFormationAddEdit.txtDepthMD.DataChanged Then
    With rs_Formation.Fields("Depth_Prognosis_MD")
      If IsNull(X) Then
        .value = X
      Else
        .value = cu.storeY(stbl, .Name, X)
      End If
    End With
    DataChanged = True
  End If
  
  If frmFormationAddEdit.txtDepthTVD.DataChanged Then
    X = frmFormationAddEdit.fDepthTVD
    With rs_Formation.Fields("Depth_Prognosis_TVD")
      If IsNull(X) Then
        .value = X
      Else
        .value = cu.storeY(stbl, .Name, X)
      End If
    End With
    DataChanged = True
  End If
  
  If frmFormationAddEdit.txtActualMD.DataChanged Then
    X = frmFormationAddEdit.fActualMD
    With rs_Formation.Fields("Actual_Prognosis_MD")
      If IsNull(X) Then
        .value = X
      Else
        .value = cu.storeY(stbl, .Name, X)
      End If
    End With
    DataChanged = True
  End If
 
  If frmFormationAddEdit.txtActualTVD.DataChanged Then
    X = frmFormationAddEdit.fActualTVD
    With rs_Formation.Fields("Actual_Prognosis_TVD")
      If IsNull(X) Then
        .value = X
      Else
        .value = cu.storeY(stbl, .Name, X)
      End If
    End With
    DataChanged = True
  End If
  
  If frmFormationAddEdit.txtThicknessMD.DataChanged Then
    X = frmFormationAddEdit.fThicknessMD
    With rs_Formation.Fields("ThicknessMD")
      If IsNull(X) Then
        .value = X
      Else
        .value = cu.storeY(stbl, .Name, X)
      End If
    End With
    DataChanged = True
  End If
  
  If frmFormationAddEdit.txtThicknessTVT.DataChanged Then
    X = frmFormationAddEdit.fThicknessTVT
    With rs_Formation.Fields("ThicknessTVT")
      If IsNull(X) Then
        .value = X
      Else
        .value = cu.storeY(stbl, .Name, X)
      End If
    End With
    DataChanged = True
  End If
  
  If frmFormationAddEdit.txtPicks.DataChanged Then
    rs_Formation.Fields("Picks_Based_On").value = frmFormationAddEdit.sPicks
    DataChanged = True
  End If
  
  If frmFormationAddEdit.txtComments.DataChanged Then
    rs_Formation.Fields("Comments").value = frmFormationAddEdit.sComments
    DataChanged = True
  End If
  
   If frmFormationAddEdit.chkShowDepthLine.DataChanged Then
      If frmFormationAddEdit.bShowDepthLine Then
         rs_Formation.Fields("ShowDepthLine").value = 1
      Else
         rs_Formation.Fields("ShowDepthLine").value = 0
      End If
      DataChanged = True
   End If
   
   If frmFormationAddEdit.chkShowDepthLine.DataChanged And (frmFormationAddEdit.bShowDepthLine = False) Then
      rs_Formation.Fields("ShowFormationLabel").value = 0
   Else
      If frmFormationAddEdit.chkShowFormationLabel.DataChanged Then
         If frmFormationAddEdit.bShowFormationLabel Then
            rs_Formation.Fields("ShowFormationLabel").value = 1
         Else
            rs_Formation.Fields("ShowFormationLabel").value = 0
         End If
         DataChanged = True
      End If
   End If
  
exit_sub:
  Exit Sub
    
err_handler:
  ThisModule = Me.Name & ".ReceiveFormationInfo"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
  
End Sub

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    Dim i As Long
    Dim sParentFilter As String

    ' open database
    sSql = "SELECT FTAuto, HoleId, UserSetID, Seq, Well_Formation_Tops_Table.BasinID, FmAge, TWT, SeismicEvent, " _
        & " Well_Formation_Tops_Table.FormationID, Depth_Prognosis_MD, Depth_Prognosis_TVD, " _
        & " Actual_Prognosis_MD , Actual_Prognosis_TVD, ThicknessTVT, " _
        & " ThicknessMD , Picks_Based_On, Well_Formation_Tops_Table.Comments, L.LLSourceID, D.SourceId, ShowFormationLabel,ShowDepthLine,Formation_Name " _
        & " FROM (Well_Formation_Tops_Table " _
        & " INNER JOIN LU_Formations ON Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID  " _
        & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Well_Formation_Tops_Table.FTAuto = L.LLSourceId) " _
        & " Left Join (Select Distinct SourceId from Linked_Docs) D on Well_Formation_Tops_Table.FTAuto = D.SourceId "
        '& " WHERE HoleId = " & SqlChar(HoleId)
        '& " AND UserSetID = " & Cur_UserSet
  
   sParentFilter = ""
   'If optView(1).Value = True Then
   '   ' build parent hole filter to make top-hole data visible (& read only!)
   '   If UBound(ParentHoles, 2) > 0 Then
   '      For i = 1 To UBound(ParentHoles, 2)
   '         If Not IsNull(ParentHoles(2, i)) Then
   '            sParentFilter = sParentFilter _
   '               & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
   '               & " AND (Well_Formation_Tops_Table.Actual_Prognosis_MD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_MD", ParentHoles(2, i)) _
   '               & "   OR Well_Formation_Tops_Table.Actual_Prognosis_TVD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", ParentHoles(2, i)) _
   '               & " ) AND UserSetID = " & Cur_UserSet & ") "
   '         End If
   '      Next
   '   End If
   'End If
   If cboHoleSection.ListIndex <= 0 Then
      sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) _
        & " AND UserSetID = " & Cur_UserSet
   
      ' build parent hole filter to make top-hole data visible (& read only!)
      If UBound(ParentHoles, 2) > 0 Then
         For i = 1 To UBound(ParentHoles, 2)
            If Not IsNull(ParentHoles(2, i)) Then
               sParentFilter = sParentFilter _
                  & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
                  & " AND (Well_Formation_Tops_Table.Actual_Prognosis_MD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_MD", ParentHoles(2, i)) _
                  & "   OR Well_Formation_Tops_Table.Actual_Prognosis_TVD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", ParentHoles(2, i)) _
                  & " ) AND UserSetID = " & Cur_UserSet & ") "
            End If
         Next
      End If
   Else
      sSql = sSql & " WHERE HoleId = " & SqlChar(colHoleID(cboHoleSection.ListIndex)) _
        & " AND UserSetID = " & Cur_UserSet
   End If
   
   sSql = sSql & sParentFilter & " ORDER BY Seq"
   
'   'YFC 20241116 Order By di ubah menjadi base on Predicted Depth MD, Actual Depth MD
'   sSql = sSql & sParentFilter & " ORDER BY Depth_Prognosis_MD, Actual_Prognosis_MD"
   
    
    Set rs_Formation = Nothing
    Set rs_Formation = New ADODB.Recordset
    rs_Formation.CursorLocation = adUseClient
    RWEB_Open
    rs_Formation.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Formation.Properties.Item("Unique Table") = "Well_Formation_Tops_Table"
    rs_Formation.Properties("Update Criteria") = adCriteriaKey
    rs_Formation("Seq").Properties("Optimize") = True            '
    Set rs_Formation.ActiveConnection = Nothing
    RWEB_Close
  
    ' Populate grid recordset clone
    Set rs_clone = Nothing
    Set rs_clone = New ADODB.Recordset
    Set rs_clone = rs_Formation.Clone

    MaxRow = rs_Formation.RecordCount
    MaxCol = 15 '13
    dbgFormation.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Formation.MoveFirst
            rs_Formation.Find "FTAuto = " & SqlChar(RecordId)
            If rs_Formation.EOF Then rs_Formation.MoveLast
        Else
            rs_Formation.MoveLast
        End If
        dbgFormation.Bookmark = MakeBookmark(rs_Formation.AbsolutePosition)
    End If

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
End Sub


Private Sub ReLoad()
Dim cItem As TrueDBGrid80.ValueItem
Dim rs As ADODB.Recordset
Dim sSql As String

  
  On Error GoTo err_handler

' set global variables required by tdbgrid for unbound extended mode
  MaxRow = 0
  MaxCol = 13 '11
  
  'Lessons Learned Code
  dbgFormation.Columns(9).Width = 21 * Screen.TwipsPerPixelX
  dbgFormation.Columns(9).HeadingStyle.ForegroundPicture = dbgFormation.Styles("Lesson").ForegroundPicture
  dbgFormation.Columns(9).HeadingStyle.ForegroundPicturePosition = dbgFormation.Styles("Lesson").ForegroundPicturePosition
  dbgFormation.Columns(9).HeadingStyle.TransparentForegroundPicture = True

  dbgFormation.Columns(10).Width = 21 * Screen.TwipsPerPixelX
  dbgFormation.Columns(10).HeadingStyle.ForegroundPicture = dbgFormation.Styles("Document").ForegroundPicture
  dbgFormation.Columns(10).HeadingStyle.ForegroundPicturePosition = dbgFormation.Styles("Document").ForegroundPicturePosition
  dbgFormation.Columns(10).HeadingStyle.TransparentForegroundPicture = True
  
    SetupGridRecordSet
    
    btnEditFormation.Enabled = False
    btnDelete.Enabled = False
    If rs_Formation.RecordCount > 0 Then
        btnEditFormation.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
        btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
    End If
    cmdInsert.Enabled = btnEditFormation.Enabled
        
    lblNumTops.Caption = rs_Formation.RecordCount
  
' Populate data source combo:-
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    sSql = "SELECT UserSetID, UserSetName FROM LU_UserSet " _
        & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY UserSetName"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
  
    'cboUserSet.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    dbUserSet.Columns(0).ValueItems.Clear
    If rs.RecordCount > 0 Then
        'cboUserSet.Column() = rs.GetRows
        Do While Not rs.EOF
            cItem.value = rs!UserSetID
            cItem.DisplayValue = rs!UserSetName
            dbUserSet.Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
        
        xUserSet(0, 0) = Cur_UserSet
        dbUserSet.ReBind
        'For i = 0 To cboUserSet.ListCount - 1
        '    If cboUserSet.Column(0, i) = Cur_UserSet Then
        '        cboUserSet.ListIndex = i
        '        Exit For
        '    End If
        'Next
    End If

  
    rs.Close
    Set rs = Nothing

      
exit_sub:
    ReleaseObject rs
    RWEB_Close
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, Me.Name & ".ReLoad"
    Resume Next 'exit_sub
  
End Sub


Private Sub SaveFormation()

    On Error GoTo err_handler
    
    If DataChanged Then
      RWEB_Open
      Set rs_Formation.ActiveConnection = cnRweb
      rs_Formation.UpdateBatch
      rs_Formation.Close
      rs_Formation.open
      rs_Formation.Properties("Update Criteria") = adCriteriaKey
      Set rs_clone = rs_Formation
      Set rs_Formation.ActiveConnection = Nothing
      RWEB_Close
      DataChanged = False
    End If

  
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveFormation"
    Resume exit_sub
  
End Sub


Private Sub SendFormationInfo()
  Dim f As ADODB.Field
  Dim stbl As String
  Dim sCap As String

  On Error GoTo err_handler
  
  stbl = "Well_Formation_Tops_Table"

' Send the current Formation information to the Add/Edit screen
    
  With frmFormationAddEdit
  
    .lFormationID = rs_Formation.Fields("FormationID").value
    .lBasinID = rs_Formation.Fields("BasinID").value
   
  ' prognosed depth MD text box:  convert units
    Set f = rs_Formation.Fields("Depth_Prognosis_MD")
    .fDepthMD = cu.getX(stbl, f.Name, f.value)
    
    sCap = .lblDepthMD.Caption
    .lblDepthMD.Caption = _
      Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
  ' Depth_Prognosis_TVD
    Set f = rs_Formation.Fields("Depth_Prognosis_TVD")
    .fDepthTVD = cu.getX(stbl, f.Name, f.value)
    
    sCap = .lblDepthTVD.Caption
    .lblDepthTVD.Caption = _
      Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
 '  Actual_Prognosis_MD
    Set f = rs_Formation.Fields("Actual_Prognosis_MD")
    .fActualMD = cu.getX(stbl, f.Name, f.value)
    
    sCap = .lblActualMD.Caption
    .lblActualMD.Caption = _
      Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
 
 '  Actual_Prognosis_TVD
    Set f = rs_Formation.Fields("Actual_Prognosis_TVD")
    .fActualTVD = cu.getX(stbl, f.Name, f.value)
    
    sCap = .lblActualTVD.Caption
    .lblActualTVD.Caption = _
      Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
 '  ThicknessMD
    Set f = rs_Formation.Fields("ThicknessMD")
    .fThicknessMD = cu.getX(stbl, f.Name, f.value)
      
    sCap = .lblThicknessMD.Caption
    .lblThicknessMD.Caption = _
      Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
 '  ThicknessTVT
    Set f = rs_Formation.Fields("ThicknessTVT")
    .fThicknessTVT = cu.getX(stbl, f.Name, f.value)
      
    sCap = .lblThicknessTVT.Caption
    .lblThicknessTVT.Caption = _
      Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
    If Not IsNull(rs_Formation.Fields("Picks_Based_On").value) Then
      .sPicks = rs_Formation.Fields("Picks_Based_On").value
    Else
      .sPicks = ""
    End If
    
    If Not IsNull(rs_Formation.Fields("Comments").value) Then
      .sComments = rs_Formation.Fields("Comments").value
    Else
      .sComments = ""
    End If
  
    If Not IsNull(rs_Formation.Fields("ShowFormationLabel").value) Then
      .bShowFormationLabel = (rs_Formation.Fields("ShowFormationLabel").value <> 0)
    Else
      .bShowFormationLabel = False
    End If
  
    If Not IsNull(rs_Formation.Fields("ShowDepthLine").value) Then
      .bShowDepthLine = (rs_Formation.Fields("ShowDepthLine").value <> 0)
    Else
      .bShowDepthLine = False
    End If
  End With
  

exit_sub:
  Exit Sub
    
err_handler:
  ThisModule = Me.Name & ".SendFormationInfo"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
Resume
End Sub






Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
   
    Dim index As Long
    'Dim X As Variant
    'Dim stbl As String
    'Dim F As ADODB.field
    
    On Error GoTo err_handler
    
    'stbl = "Well_Formation_Tops_Table"
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
       Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        If rs_Formation.AbsolutePosition <> index Then
            rs_Formation.AbsolutePosition = index
        End If
        Select Case Col
             Case 0
               If rs_Basin.Filter <> "[BasinID]=" & rs_Formation.Fields("BasinId").value Then
                  rs_Basin.Filter = "[BasinID]=" & rs_Formation.Fields("BasinId").value
               End If
               GetUserData = rs_Basin.Fields("Basin_Name").value
               
            Case 1
'              rs_Tops.Filter = "[FormationID]=" & rs_Formation![FormationID]
'              If Not rs_Tops.EOF Then
'               GetUserData = rs_Tops![Formation_Name]
'              End If
              GetUserData = rs_Formation.Fields("Formation_Name").value
            Case 2
               'Set F = rs_Formation.Fields("Depth_Prognosis_MD")
               'X = cu.getX(stbl, F.Name, F.Value)
               'GetUserData = IIf(IsNull(X), X, Format(X, "#.0"))
               If Not IsNull(rs_Formation.Fields("Depth_Prognosis_MD").value) Then
                  GetUserData = Format(cu.getX(tblUNIT, "Depth_Prognosis_MD", rs_Formation.Fields("Depth_Prognosis_MD").value), fmtDEPTH)
               Else
                  GetUserData = ""
               End If
            Case 3
               'Set F = rs_Formation.Fields("Depth_Prognosis_TVD")
               'X = cu.getX(stbl, F.Name, F.Value)
               'GetUserData = IIf(IsNull(X), X, Format(X, "#.0"))
               If Not IsNull(rs_Formation.Fields("Depth_Prognosis_TVD").value) Then
                  GetUserData = Format(cuProgTVD.getX(tblUNIT, "Depth_Prognosis_TVD", rs_Formation.Fields("Depth_Prognosis_TVD").value), fmtDEPTH)
               Else
                  GetUserData = ""
               End If
            Case 4
               'Set F = rs_Formation.Fields("Actual_Prognosis_MD")
               'X = cu.getX(stbl, F.Name, F.Value)
               'GetUserData = IIf(IsNull(X), X, Format(X, "#.0"))
               If Not IsNull(rs_Formation.Fields("Actual_Prognosis_MD").value) Then
                  GetUserData = Format(cuActMD.getX(tblUNIT, "Actual_Prognosis_MD", rs_Formation.Fields("Actual_Prognosis_MD").value), fmtDEPTH)
               Else
                  GetUserData = ""
               End If
            Case 5
               'Set F = rs_Formation.Fields("Actual_Prognosis_TVD")
               'X = cu.getX(stbl, F.Name, F.Value)
               'GetUserData = IIf(IsNull(X), X, Format(X, "#.0"))
               If Not IsNull(rs_Formation.Fields("Actual_Prognosis_TVD").value) Then
                  GetUserData = Format(cuActTVD.getX(tblUNIT, "Actual_Prognosis_TVD", rs_Formation.Fields("Actual_Prognosis_TVD").value), fmtDEPTH)
               Else
                  GetUserData = ""
               End If
            Case 6
              GetUserData = rs_Formation.Fields("Picks_Based_On").value
            Case 7
              GetUserData = rs_Formation.Fields("Comments").value
            Case 8
              GetUserData = GetHoleType(rs_Formation.Fields("HoleId").value)
            Case 11
               'Set F = rs_Formation.Fields("ThicknessMD")
               'X = cu.getX(stbl, F.Name, F.Value)
               'GetUserData = IIf(IsNull(X), X, Format(X, "#.0"))
               If Not IsNull(rs_Formation.Fields("ThicknessMD").value) Then
                  GetUserData = Format(cuThickMD.getX(tblUNIT, "ThicknessMD", rs_Formation.Fields("ThicknessMD").value), fmtDEPTH)
               Else
                  GetUserData = ""
               End If
            Case 12
               'Set F = rs_Formation.Fields("ThicknessTVT")
               'X = cu.getX(stbl, F.Name, F.Value)
               'GetUserData = IIf(IsNull(X), X, Format(X, "#.0"))
               If Not IsNull(rs_Formation.Fields("ThicknessTVT").value) Then
                  GetUserData = Format(cuThickTVD.getX(tblUNIT, "ThicknessTVT", rs_Formation.Fields("ThicknessTVT").value), fmtDEPTH)
               Else
                  GetUserData = ""
               End If
            
            Case 13
               If Not IsNull(rs_Formation.Fields("ShowDepthLine").value) Then
                  GetUserData = (rs_Formation.Fields("ShowDepthLine").value <> 0)
               Else
                  GetUserData = False
               End If
            
            Case 14
               If Not IsNull(rs_Formation.Fields("ShowFormationLabel").value) Then
                  GetUserData = (rs_Formation.Fields("ShowFormationLabel").value <> 0)
               Else
                  GetUserData = False
               End If
            
            Case Else
               'If Col <> 9 And Col <> 10 Then
               '   MsgBox "col=" & Col
               'End If
              'this should not have happened!
        End Select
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
      Unload Me
   End If
End Function


Private Sub btnAddFormation_Click()

    Dim iNewSequence As Long
    Dim NewFTAuto As String
    Dim f As ADODB.Field
    Dim X As Variant
    Dim stbl As String
    Dim sCap As String
    
    
  ' Dim dummy As DAO.Recordset
  ' Dim sSql As String
    
    On Error GoTo err_handler
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Add / Edit Formation Form")
    Load frmFormationAddEdit
    
'   set default basin to current record, if there is one
    If rs_Formation.RecordCount > 0 Then
      frmFormationAddEdit.lBasinID = rs_Formation.Fields("BasinID").value
    Else
      frmFormationAddEdit.lBasinID = -1
    End If
    
    frmFormationAddEdit.InitialiseAdd
    stbl = "Well_Formation_Tops_Table"
    
    
'   setup units labels
    With frmFormationAddEdit
    
      frmFormationAddEdit.lNextSeq = 99999
      frmFormationAddEdit.lMode = 0 'Add
      
    ' prognosed depth MD text box:  convert units
      Set f = rs_Formation.Fields("Depth_Prognosis_MD")
      X = cu.getX(stbl, f.Name, 1)
      
      sCap = .lblDepthMD.Caption
      .lblDepthMD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
  '   Depth_Prognosis_TVD
      Set f = rs_Formation.Fields("Depth_Prognosis_TVD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblDepthTVD.Caption
      .lblDepthTVD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
 '    Actual_Prognosis_MD
      Set f = rs_Formation.Fields("Actual_Prognosis_MD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblActualMD.Caption
      .lblActualMD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
 
   '  Actual_Prognosis_TVD
      Set f = rs_Formation.Fields("Actual_Prognosis_TVD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblActualTVD.Caption
      .lblActualTVD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
   '  ThicknessMD
      Set f = rs_Formation.Fields("ThicknessMD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblThicknessMD.Caption
      .lblThicknessMD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
   '  ThicknessTVT
      Set f = rs_Formation.Fields("ThicknessTVT")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblThicknessTVT.Caption
      .lblThicknessTVT.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
    End With
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    frmFormationAddEdit.Show vbModal
    
    
    
    If frmFormationAddEdit.Retval = ok Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Saving Data")
'       get next sequence
        
        If rs_Formation.RecordCount > 0 Then
'          rs_Formation.Sort = "Seq ASC"
          'YFC 20241116 Update Order By Formation Tops Base On Predicted Depth MD, Actual Depth MD
          rs_Formation.Sort = "Depth_Prognosis_MD ASC, Actual_Prognosis_MD ASC"
          rs_Formation.Filter = ""
          rs_Formation.MoveLast
          iNewSequence = rs_Formation!Seq + 1
        Else
          iNewSequence = 1
        End If
      
        rs_Formation.AddNew
 
retry:
        NewFTAuto = CreateGUID
        On Error Resume Next
        rs_Formation.Fields("FTAuto").value = NewFTAuto
        If Err.Number = -2147217887 Then
        ' in FieldChangeCompleteError event adStatus argument is set to
        ' adStatusErrorsOcurred, yet pError object is not set!
        ' Try again with a new key
          Err.Clear
          GoTo retry
        End If
        On Error GoTo err_handler
        
        rs_Formation.Fields("HoleId").value = Current.Well.HoleID
        rs_Formation.Fields("Seq").value = iNewSequence
        
        ReceiveFormationInfo
        rs_Formation.Fields("UserSetID").value = Cur_UserSet
        rs_Formation.Update
        DataChanged = True
        
        RWEB_Open
        Set rs_Formation.ActiveConnection = cnRweb
        rs_Formation.UpdateBatch
        rs_Formation.Close
        rs_Formation.open
        Set rs_Formation.ActiveConnection = Nothing
        RWEB_Close
        Set rs_clone = rs_Formation
        DataChanged = False
        
       
        MaxRow = rs_Formation.RecordCount
        dbgFormation.ReBind
        dbgFormation.Bookmark = MakeBookmark(rs_Formation.AbsolutePosition)
        
      cmdInsert.Enabled = bWriteOK And modMain.blnWriteWellMaint
      If MaxRow > 0 Then
         btnEditFormation.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
         btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
      Else
         btnEditFormation.Enabled = False
         btnDelete.Enabled = False
      End If
      lblNumTops.Caption = rs_Formation.RecordCount
      
      bUpdateSketch = True
       
    End If
    
    Unload frmFormationAddEdit
    
exit_sub:
   RWEB_Close
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
  Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".btnAddFormation_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
    
End Sub


Private Sub btnDelete_Click()

Dim bm_next As Variant
Dim rpos As Long
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String

    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgFormation.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
      rs_Formation.AbsolutePosition = rpos
      
      If ReferenceMe("Well_Formation_Tops_Table", rs_Formation.Fields("FTAuto").value) Then
        MsgBox "You are unable to delete this record as it is referenced elsewhere in the system.", vbExclamation, "Delete"
        GoTo exit_sub
      End If
      
      If (MsgBox("Delete this Formation?", vbYesNo + vbQuestion, "Formation Delete") = vbYes) Then
          Screen.MousePointer = vbHourglass
          ShowStatus ("Deleting Selected record")
          

          RWEB_Open
          
          cnRweb.BeginTrans
          bInTrans = True
          
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            NavDeleteForeignKey "Well_Formation_Tops_Table", rs_Formation.Fields("FTAuto").value, 0, False, True
         Else
            cnRweb.Execute "Delete from Well_Formation_Tops_Table " _
              & " WHERE FTAuto=" & SqlChar(rs_Formation.Fields("FTAuto").value)
            
         End If
         
          cnRweb.CommitTrans
          bInTrans = False
          
          RWEB_Close
        
          DataChanged = True
          SaveFormation
        
          MaxRow = rs_Formation.RecordCount
          dbgFormation.ReBind
          lblNumTops.Caption = rs_Formation.RecordCount
          
          If MaxRow < rpos And MaxRow > 0 Then
            dbgFormation.MoveLast
            dbgFormation.Bookmark = MakeBookmark(rs_Formation.AbsolutePosition)
          Else
            dbgFormation.ApproxCount = MaxRow
          End If
             
          If MaxRow > 0 Then
            btnEditFormation.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
          Else
            btnEditFormation.Enabled = False
          End If
          cmdInsert.Enabled = btnEditFormation.Enabled
          btnDelete.Enabled = btnEditFormation.Enabled 'bWriteOK And HoleId = rs_Formation!HoleId
         
          bUpdateSketch = True
          
      End If
    End If
    
exit_sub:
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    Set rs_Formation.ActiveConnection = Nothing
    RWEB_Close
    Exit Sub

err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans Or lErr = 3246 Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    ThisModule = Me.Name & ".btnDelete_Click"
    LogError lErr, sErr, ThisModule
    Resume exit_sub
    
End Sub

Private Sub btnEditFormation_Click()

    Dim bm_next As Variant
    Dim rpos As Long, bm As Long
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgFormation.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Formation Tops form for editing...")
      ' Passes the field values for the current record to FormationAddEdit form
        Load frmFormationAddEdit
        'bm = rs_Formation.Fields("Sequence").Value
        SendFormationInfo
        frmFormationAddEdit.InitialiseEdit
        
      frmFormationAddEdit.lNextSeq = rs_Formation!Seq
      frmFormationAddEdit.lMode = 2    'Edit
        
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmFormationAddEdit.Show 1
        
        If frmFormationAddEdit.Retval = ok Then
          Screen.MousePointer = vbHourglass
          ShowStatus ("Saving Data")
        ' The return values have been validated, update the database
        ' rs_Formation.Edit
          ReceiveFormationInfo
          If DataChanged Then
            rs_Formation.Update
            DataChanged = True
            SaveFormation
            MaxRow = rs_Formation.RecordCount
            dbgFormation.ReBind
         
            bUpdateSketch = True
               
         End If
        
        End If
        
        Unload frmFormationAddEdit
        
  End If
    
exit_sub:
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".btnEditFormation_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub



Private Sub btnOK_Click()
  
  SaveFormation
  Unload Me
    
End Sub




Private Sub cboUserSet_Click()
'  On Error GoTo err_handler
'
'  If Not Me.Visible Then Exit Sub
'  If cboUserSet = Cur_UserSet Then Exit Sub
'
'  SaveFormation
'
'  Cur_UserSet = cboUserSet
'  Screen.MousePointer = vbHourglass
'  ShowStatus ("Setting DataSource...")
'  OpenSettingsRS
'  UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
'  SaveSettingsRS
'  CloseSettingsRS
'  rs_Formation.Close
'
'  ReLoad
'  Screen.MousePointer = vbDefault
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".cboUserSet_Click"
'  Resume exit_sub
  
End Sub


Private Sub cboHoleSection_Click()
   Screen.MousePointer = vbHourglass
   Me.Caption = C_FRAME_CAP & cboHoleSection.List(cboHoleSection.ListIndex)
   SetupGridRecordSet
   Screen.MousePointer = vbDefault
End Sub


Private Sub cmdDiscuss_Click()
'Dim frm As frmDiscussion
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Loading Discussion Form...")
'
'   Set frm = New frmDiscussion
'
'   frm.LinkModule = FormationTops
   Discussions FormationTops
'
'   frm.Show vbModal, Me
'
'exit_sub:
'   ReleaseObject frm
'
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
'
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".cmdDiscuss_Click()"
'   Resume exit_sub
End Sub

Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(dbgFormation.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Formation.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID 'rs_Formation.Fields("HoleId").Value
        If Current.Well.HoleID <> rs_Formation.Fields("HoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Formation.Fields("FTAuto").value
        frm.SourceTableName = "Well_Formation_Top_Table"

        frm.SourceTitle = "Formation"
        frm.SourceItem = dbgFormation.Columns(1).value 'Formation name

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Formation.Fields("FTAuto").value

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

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Formation_Tops"
   Call ConvertGridToExcel(Me, dbgFormation, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdImport_Click()
   
  On Error GoTo err_handler
  
  SaveFormation
  
  frmMergeTops.Show vbModal
  
  bUpdateSketch = True
  
  rs_Formation.Close
  ReLoad
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdImport_Click"
  Resume exit_sub
  
End Sub


Private Sub cmdInsert_Click()
    
    Dim iNewSequence As Long
    Dim NewFTAuto As String
    Dim f As ADODB.Field
    Dim X As Variant
    Dim stbl As String
    Dim sCap As String
   
    
    On Error GoTo err_handler
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Formation Tops Insert Form...")
    Load frmFormationAddEdit
    frmFormationAddEdit.InitialiseAdd
    stbl = "Well_Formation_Tops_Table"
    
    
'   setup units labels
    With frmFormationAddEdit
    
      frmFormationAddEdit.lNextSeq = rs_Formation!Seq
      frmFormationAddEdit.lMode = 1    'Insert
      
    ' prognosed depth MD text box:  convert units
      Set f = rs_Formation.Fields("Depth_Prognosis_MD")
      X = cu.getX(stbl, f.Name, 1)
      
      sCap = .lblDepthMD.Caption
      .lblDepthMD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
  '   Depth_Prognosis_TVD
      Set f = rs_Formation.Fields("Depth_Prognosis_TVD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblDepthTVD.Caption
      .lblDepthTVD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
 '    Actual_Prognosis_MD
      Set f = rs_Formation.Fields("Actual_Prognosis_MD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblActualMD.Caption
      .lblActualMD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
 
   '  Actual_Prognosis_TVD
      Set f = rs_Formation.Fields("Actual_Prognosis_TVD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblActualTVD.Caption
      .lblActualTVD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
   '  ThicknessMD
      Set f = rs_Formation.Fields("ThicknessMD")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblThicknessMD.Caption
      .lblThicknessMD.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
   '  ThicknessTVT
      Set f = rs_Formation.Fields("ThicknessTVT")
      X = cu.getX(stbl, f.Name, 1)
    
      sCap = .lblThicknessTVT.Caption
      .lblThicknessTVT.Caption = _
        Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
    
    End With
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    frmFormationAddEdit.Show vbModal
    
    
    
    If frmFormationAddEdit.Retval = ok Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Saving Data")
'       get current sequence
        iNewSequence = rs_Formation!Seq
        
        
'       renumber remaining sequences
        Do While Not rs_Formation.EOF
          rs_Formation!Seq = rs_Formation!Seq + 1
          rs_Formation.Update
          rs_Formation.MoveNext
        Loop
        
        rs_Formation.AddNew
 
retry:
        NewFTAuto = CreateGUID
        On Error Resume Next
        rs_Formation.Fields("FTAuto").value = NewFTAuto
        If Err.Number = -2147217887 Then
        ' in FieldChangeCompleteError event adStatus argument is set to
        ' adStatusErrorsOcurred, yet pError object is not set!
        ' Try again with a new key
          Err.Clear
          GoTo retry
        End If
        On Error GoTo err_handler
        
        rs_Formation.Fields("HoleId").value = Current.Well.HoleID
        rs_Formation.Fields("Seq").value = iNewSequence
        
        ReceiveFormationInfo
        rs_Formation.Fields("UserSetID").value = Cur_UserSet
        DataChanged = True
        SaveFormation
        MaxRow = rs_Formation.RecordCount
        dbgFormation.ReBind
        
        rs_Formation.MoveFirst
        rs_Formation.Find "Seq =" & iNewSequence
        
        If Not rs_Formation.EOF Then
          btnEditFormation.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
          dbgFormation.Bookmark = MakeBookmark(rs_Formation.AbsolutePosition)
          cmdInsert.Enabled = btnEditFormation.Enabled
          btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
        End If
        
        
    
        
        lblNumTops.Caption = rs_Formation.RecordCount
        
         bUpdateSketch = True
      'End If
      'Screen.MousePointer = vbDefault
      'ShowStatus ("Ready")
       
    End If
    
    Unload frmFormationAddEdit
    
exit_sub:
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
  Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".cmdInsert_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
    
End Sub

Private Sub cmdLessons_Click()
    'Lessons Learned Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(dbgFormation.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Formation.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = rs_Formation.Fields("HoleId").value
        If Current.Well.HoleID <> rs_Formation.Fields("HoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Formation.Fields("FTAuto").value
        frm.SourceTableName = "Well_Formation_Top_Table"

        frm.SourceTitle = "Formation"
        frm.SourceItem = dbgFormation.Columns(1).value 'Formation name

        

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Formation.Fields("FTAuto").value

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

Private Sub dbgFormation_DblClick()
    If dbgFormation.Bookmark = 0 Then Exit Sub
    Select Case dbgFormation.Col
        Case 9
            cmdLessons_Click
        Case 10
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgFormation_DragCell(ByVal SplitIndex As Integer, RowBookmark As Variant, ByVal ColIndex As Integer)

   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then Exit Sub    'Don't allow for View access
   
' save bookmark of row being dragged from
  dragFromBM = RowBookmark


' Set up drag operation
  dbgFormation.Drag vbBeginDrag

End Sub

Private Sub dbgFormation_DragDrop(Source As Control, X As Single, Y As Single)

'
' drop causes the "dragged" record to adopt the sequence number of the record being
' dropped onto.  The sequence number of the dropped-on record, and all records
' between the dropped-on record and the drag-from record, are adjusted up or down,
' according to the direction of drag.
'

Dim iNewSequence As Long
Dim bmFrom As Variant
Dim bmTo As Variant
Dim MovingDown As Boolean
Dim i As Long

   On Error GoTo err_handler
   
   If overRow < 0 Then overRow = dbgFormation.VisibleRows - 1
   If overRow >= 0 And dragFromBM >= 0 Then
       
'    get new sequence
     bmFrom = dragFromBM
     bmTo = dbgFormation.RowBookmark(overRow)
     If bmFrom = bmTo Then Exit Sub   'nothing changed
        
     MovingDown = val(bmFrom) < val(bmTo)
     
     If MovingDown Then
       rs_Formation.AbsolutePosition = bmTo
       iNewSequence = rs_Formation!Seq
       rs_Formation.AbsolutePosition = bmFrom
        
'      renumber remaining sequences
       For i = val(bmFrom) To val(bmTo)
         If i = val(bmFrom) Then
           rs_Formation!Seq = iNewSequence
         Else
           rs_Formation!Seq = rs_Formation!Seq - 1
         End If
         rs_Formation.Update
         rs_Formation.MoveNext
       Next
     
     Else  'moving up
       rs_Formation.AbsolutePosition = bmTo
       iNewSequence = rs_Formation!Seq
      
       For i = val(bmTo) To val(bmFrom)
         If i = val(bmFrom) Then
           rs_Formation!Seq = iNewSequence
         Else
           rs_Formation!Seq = rs_Formation!Seq + 1
         End If
         rs_Formation.Update
         rs_Formation.MoveNext
       Next
     End If
     
     RWEB_Open
     Set rs_Formation.ActiveConnection = cnRweb
     rs_Formation.UpdateBatch
     rs_Formation.Close
     rs_Formation.open
     Set rs_clone = rs_Formation
     Set rs_Formation.ActiveConnection = Nothing
     RWEB_Close
     DataChanged = False
     
     MaxRow = rs_Formation.RecordCount
     dbgFormation.ReBind
     rs_Formation.MoveFirst
     rs_Formation.Find "[Seq]=" & iNewSequence
     
     If Not rs_Formation.EOF Then
       dbgFormation.Bookmark = MakeBookmark(rs_Formation.AbsolutePosition)
     End If
   End If
   
   
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgFormation_DragDrop"
  Resume Next 'exit_sub
  

End Sub

Private Sub dbgFormation_DragOver(Source As Control, X As Single, Y As Single, State As Integer)

  On Error GoTo err_handler
  
  
  Select Case State

    Case vbEnter
        
    Case vbLeave
       
    Case vbOver
        overCol = dbgFormation.ColContaining(X)
        overRow = dbgFormation.RowContaining(Y)
        If overCol >= 0 Then dbgFormation.Col = overCol
        If overRow >= 0 Then dbgFormation.row = overRow
        If overRow = 0 Then dbgFormation.Scroll 0, -1
        If overRow < 0 Then dbgFormation.Scroll 0, 1
        
    
  End Select

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgFormation_DragOver"
  Resume exit_sub
  
End Sub

Private Sub dbgFormation_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Formation.AbsolutePosition = rpos
        
        If Col = 9 Then
            If Not IsNull(rs_Formation.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgFormation.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgFormation.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True

            End If
        End If

        If Col = 10 Then
            If Not IsNull(rs_Formation.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgFormation.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgFormation.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True

             End If
        End If
    End If
        
End Sub

Private Sub dbgFormation_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
  
    rs_clone.AbsolutePosition = Int(Bookmark)
    
    If rs_clone!HoleID <> Current.Well.HoleID Then
      RowStyle.BackColor = &H8000000F   'Grey
    Else
      RowStyle.BackColor = &H80000005   'Window Background
    End If
  
End Sub

Private Sub dbgFormation_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  
Dim rpos As Long

   On Error GoTo err_handler
  
   rpos = IndexFromBookmark(dbgFormation.GetBookmark(0), 0)
   If rpos >= abs_Start Then
      rs_Formation.AbsolutePosition = rpos
    
      'btnEditFormation.Enabled = bWriteOK And HoleId = rs_Formation!HoleId
      If Current.Well.HoleID = rs_Formation!HoleID Then
         btnEditFormation.Enabled = True     'Enable for bWriteOK & View access
      Else
         btnEditFormation.Enabled = False
      End If

      btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
   End If
  
exit_sub:
   Exit Sub
  
err_handler:
   ThisModule = Me.Name & ".dbgFormation_RowColChange"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
  
End Sub

Private Sub dbgFormation_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgFormation.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Formation.AbsolutePosition = rpos
    
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgFormation_SelChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub dbgFormation_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)

    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0

    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   OffSet + i)

        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For

        ' Place the record data into the row buffer

        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, _
                                 ColIndex)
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
    dbgFormation.ApproxCount = MaxRow
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".dbgFormation_UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
      
    
End Sub


Private Sub dbUserSet_ComboSelect(ByVal ColIndex As Integer)
    On Error GoTo err_handler
    
    DoEvents
    
    If Not Me.Visible Then Exit Sub
    If dbUserSet.Columns(0).value = Cur_UserSet Then Exit Sub
    
    SaveFormation
    
    Cur_UserSet = dbUserSet.Columns(0).value
    Screen.MousePointer = vbHourglass
    ShowStatus ("Setting DataSource...")
    OpenSettingsRS sLocalPath
    UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
    SaveSettingsRS
    CloseSettingsRS
    rs_Formation.Close
    
    ReLoad
    
   bUpdateSketch = True
    
    
exit_sub:
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbUserSet_ComboSelect"
   Resume exit_sub
    
End Sub





Private Sub Form_Load()

Dim X As Variant
Dim sCap As String
Dim sSql As String
Dim rsAdmin As ADODB.Recordset
Dim rs As ADODB.Recordset
Dim sParentFilter As String
Dim i As Long

  bUpdateSketch = False
  
   FontFormControls Me
  
  InitGridCombo dbUserSet
  dbUserSet.AllowUpdate = True   'Allow for View access
  
  Set xUserSet = New XArrayDB
  xUserSet.ReDim 0, 0, 0, 0
  Set dbUserSet.Array = xUserSet
  dbUserSet.ReBind
  
  Set rs_Formation = New ADODB.Recordset
  Set cu = frmWellEdit.cu
  
  Set cuProgTVD = New PDSIUOM.UOM
  cuProgTVD.connectionString = cu.connectionString
  cuProgTVD.Load cu.connectionString, Cur_DisplayUnit
  Set cuActMD = New PDSIUOM.UOM
  cuActMD.connectionString = cu.connectionString
  cuActMD.Load cu.connectionString, Cur_DisplayUnit
  Set cuActTVD = New PDSIUOM.UOM
  cuActTVD.connectionString = cu.connectionString
  cuActTVD.Load cu.connectionString, Cur_DisplayUnit
  Set cuThickMD = New PDSIUOM.UOM
  cuThickMD.connectionString = cu.connectionString
  cuThickMD.Load cu.connectionString, Cur_DisplayUnit
  Set cuThickTVD = New PDSIUOM.UOM
  cuThickTVD.connectionString = cu.connectionString
  cuThickTVD.Load cu.connectionString, Cur_DisplayUnit
  
  
  
' get data
  ReLoad  'is also called when new DataSource is selected
    
'
' setup unit labels in grid column headings:-
'
  X = cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_MD", 1)
  sCap = dbgFormation.Columns(2).Caption
  dbgFormation.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  dbgFormation.Columns(2).Caption = "Predicted Depth" & vbCr & "(" & cu.Label & " MDRT)"
  '20151009 Erwin - Modify
  'dbgFormation.Columns(2).Caption = "Prognosed Depth" & vbCr & "(" & cu.Label & " MDRT)"
  
  X = cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", 1)
  'sCap = dbgFormation.Columns(3).Caption
  'dbgFormation.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  dbgFormation.Columns(3).Caption = "Predicted Depth" & vbCr & "(" & cu.Label & " TVDRT)"
  '20151009 Erwin - Modify
  'dbgFormation.Columns(3).Caption = "Prognosed Depth" & vbCr & "(" & cu.Label & " TVDRT)"
    
  X = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", 1)
  'sCap = dbgFormation.Columns(4).Caption
  'dbgFormation.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  dbgFormation.Columns(4).Caption = "Actual Depth" & vbCr & "(" & cu.Label & " MDRT)"
    
  X = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", 1)
  'sCap = dbgFormation.Columns(5).Caption
  'dbgFormation.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  dbgFormation.Columns(5).Caption = "Actual Depth" & vbCr & "(" & cu.Label & " TVDRT)"
    
  X = cu.getX("Well_Formation_Tops_Table", "ThicknessMD", 1)
  dbgFormation.Columns(11).Caption = "Thickness" & vbCr & "(" & cu.Label & " MD)"
  X = cu.getX("Well_Formation_Tops_Table", "ThicknessTVT", 1)
  dbgFormation.Columns(12).Caption = "Thickness" & vbCr & "(" & cu.Label & " TVT)"
    
     
' Populate Basin lookup recordset
  Set rs_Basin = New ADODB.Recordset
  sSql = "Select BasinId, Basin_Name from LU_Basins where DataSourceID = " _
    & SqlChar(Cur_DataSource) & " ORDER BY Basin_Name"
  RWEB_Open
  rs_Basin.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Basin.ActiveConnection = Nothing
  RWEB_Close
  

' Populate Formation tops lookup recordset
  sSql = "SELECT Formation_Name, FormationID From LU_Formations " _
    & "WHERE DataSourceID = " & SqlChar(Cur_DataSource) & " ORDER BY Formation_Name"
  
  Set rs_Tops = New ADODB.Recordset
  RWEB_Open
  rs_Tops.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Tops.ActiveConnection = Nothing
  RWEB_Close
     
     
' setup read-write restrictions
  btnAddFormation.Enabled = bWriteOK And modMain.blnWriteWellMaint
  btnEditFormation.Enabled = False
  If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
   btnEditFormation.Caption = "&View..."
  End If
  btnDelete.Enabled = False
  cmdInsert.Enabled = False
  cmdImport.Enabled = bWriteOK And modMain.blnWriteWellMaint
  If rs_Formation.RecordCount > 0 Then
    btnEditFormation.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
    cmdInsert.Enabled = btnEditFormation.Enabled
    btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And Current.Well.HoleID = rs_Formation!HoleID
  End If
  
  lblNumTops.Caption = rs_Formation.RecordCount
  
  
   fraThickness.Enabled = bWriteOK And modMain.blnWriteWellMaint
   optFormationThick(0).Enabled = bWriteOK And modMain.blnWriteWellMaint
   optFormationThick(1).Enabled = bWriteOK And modMain.blnWriteWellMaint
  
   Set rsAdmin = New ADODB.Recordset
   sSql = "SELECT FormationThicknessTVT FROM tblAdmin "
   RWEB_Open
   rsAdmin.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rsAdmin.ActiveConnection = Nothing
   RWEB_Close
  
   If rsAdmin.State <> adStateClosed Then
      If Not rsAdmin.EOF Then
         If rsAdmin.Fields("FormationThicknessTVT").value <> 0 Then
            optFormationThick(1).value = True
         Else
            optFormationThick(0).value = True
         End If
      End If
   End If
  
   ReleaseObject rsAdmin
  
   'Open form in Well View Mode
   'fraWellView.Visible = False
   
   'Make sure well options are only enabled if well has sidetracks
   sSql = "SELECT HoleId, SideTrack, ParentHoleid, WellType FROM tblSideTrack "
   sSql = sSql & " WHERE Holeid = " & SqlChar(Current.Well.HoleID) '& " OR ParentHoleid = " & SqlChar(HoleId)
   
    sParentFilter = ""
    If UBound(ParentHoles, 2) > 0 Then
        For i = 1 To UBound(ParentHoles, 2)
            sParentFilter = sParentFilter & " OR HoleID = " & SqlChar(ParentHoles(1, i))
                '& " AND Interval_Bottom_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i))) & ") "
        Next
    End If
   
   sSql = sSql & sParentFilter
   sSql = sSql & " ORDER BY Sidetrack, ko_depth"
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   ReleaseObject colHoleID
   ReleaseObject colHoleName
   cboHoleSection.Clear
   cboHoleSection.AddItem "Entire Well"
   cboHoleSection.ListIndex = 0
   
   If Not rs Is Nothing Then
      
      Set colHoleID = New Collection
      Set colHoleName = New Collection
       
       'rs.MoveFirst
       'If Not rs.EOF Then
       '    rs.Find "HoleId = " & SqlChar(HoleId)
       '    If Not rs.EOF Then
       '        optView(0).Caption = rs.Fields("WellType").Value & " Section Only"
       '        If rs.Fields("SideTrack").Value = False Then
       '            rs.Find "ParentHoleid = " & SqlChar(HoleId)
       '            If rs.EOF Then
       '                fraWellView.Visible = False
       '                optView(0).Value = False
       '                optView(1).Value = True
       '            End If
       '        End If
       '    End If
       'End If
       
       If Not rs.EOF Then
         rs.MoveFirst
         
         If rs.Fields("HoleID") = Current.Well.HoleID And rs.Fields("Sidetrack") = 0 Then
            fraWellView.Enabled = False
            fraWellView.Visible = False
            cboHoleSection.Enabled = False
            cboHoleSection.Visible = False
         Else
            fraWellView.Enabled = True
            cboHoleSection.Enabled = True
            cboHoleSection.Visible = True
            fraWellView.Visible = True
            
            Do While Not rs.EOF
               colHoleID.Add rs.Fields("HoleID").value
               colHoleName.Add rs.Fields("WellType").value & " Section Only"
               cboHoleSection.AddItem rs.Fields("WellType").value & " Section Only"
               If rs.Fields("HoleID") = Current.Well.HoleID Then
                  cboHoleSection.ListIndex = cboHoleSection.NewIndex
               End If
               
              'rs.Find "HoleId = " & SqlChar(HoleId)
              'If Not rs.EOF Then
              '    optView(0).Caption = rs.Fields("WellType").Value & " Section Only"
              '    If rs.Fields("SideTrack").Value = False Then
              '        rs.Find "ParentHoleid = " & SqlChar(HoleId)
              '        If rs.EOF Then
              '            fraWellView.Visible = False
              '            optView(0).Value = False
              '            optView(1).Value = True
              '        End If
              '    End If
              'End If
              rs.MoveNext
            Loop
         End If
       End If
   
   End If
   Me.Caption = C_FRAME_CAP & cboHoleSection.List(cboHoleSection.ListIndex) 'IIf(optView(0).Value, optView(0).Caption, optView(1).Caption)
   ReleaseObject rs
  
   bLoaded = True
   
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
End Sub



Private Sub Form_Resize()
   fraThickness.Left = Me.ScaleWidth - fraThickness.Width - (Screen.TwipsPerPixelX * 6)
   fraWellView.Left = fraThickness.Left - fraWellView.Width - (Screen.TwipsPerPixelX * 6)
   
   btnOK.Left = Me.ScaleWidth - btnOK.Width - (Screen.TwipsPerPixelX * 6)
   
   cmdDiscuss.Left = btnOK.Left - cmdDiscuss.Width - (Screen.TwipsPerPixelX * 8)
   cmdDocs.Left = cmdDiscuss.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
End Sub

Private Sub refreshWellSketch()

'   Dim oldMaxDepth As Single
'   Dim newMaxDepth As Single
   
'Update Well Sketch
   If bUpdateSketch Then
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetFormationData
   
'            oldMaxDepth = .MaxY
            .DetermineDepthScale
'            newMaxDepth = .MaxY
   
'            If oldMaxDepth = newMaxDepth Then
'
'            Else
               .DrawSketch .picSketch
'            End If
            
         End With
      End If
   End If
   
End Sub

Private Sub Form_Unload(Cancel As Integer)

  On Error Resume Next
  
  rs_Formation.Close
  Set rs_Formation = Nothing
  
  refreshWellSketch
  
'   'Update Well Sketch
'   If bUpdateSketch Then
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetFormationData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'   End If

exit_sub:
   ReleaseObject colHoleID
   ReleaseObject colHoleName
   ReleaseObject cuProgTVD
   ReleaseObject cuActMD
   ReleaseObject cuActTVD
   ReleaseObject cuThickMD
   ReleaseObject cuThickTVD
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Unload"
   Resume exit_sub
End Sub


Private Sub optFormationThick_Click(index As Integer)
   
   If Not bLoaded Then
      Exit Sub
   End If
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   RWEB_Open
   cnRweb.Execute "UPDATE tblAdmin SET FormationThicknessTVT = " & index
   RWEB_Close

exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".optFormationThick_Click"
   Resume exit_sub
   
End Sub

'Private Sub optView_Click(Index As Integer)
'   Screen.MousePointer = vbHourglass
'   Select Case Index
'      Case 0:
'         Me.Caption = C_FRAME_CAP & optView(0).Caption
'      Case 1:
'         Me.Caption = C_FRAME_CAP & optView(1).Caption
'   End Select
'   SetupGridRecordSet
'   Screen.MousePointer = vbDefault
'End Sub
