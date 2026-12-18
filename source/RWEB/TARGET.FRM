VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmTarget 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Targets"
   ClientHeight    =   2985
   ClientLeft      =   1020
   ClientTop       =   1725
   ClientWidth     =   10410
   ControlBox      =   0   'False
   HelpContextID   =   47
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2985
   ScaleWidth      =   10410
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   7020
      MaskColor       =   &H00FF00FF&
      Picture         =   "TARGET.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   8460
      MaskColor       =   &H00FF00FF&
      Picture         =   "TARGET.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   7980
      MaskColor       =   &H00FF00FF&
      Picture         =   "TARGET.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   7500
      MaskColor       =   &H00FF00FF&
      Picture         =   "TARGET.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame Frame1 
      Caption         =   "Target Records"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   10215
      Begin TrueDBGrid80.TDBGrid dbgTarget 
         Bindings        =   "TARGET.frx":0D9B
         Height          =   1935
         Left            =   180
         TabIndex        =   8
         Top             =   240
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   3413
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Target Name"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Directional / Vertical"
         Columns(1).DataField=   "Type"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Intersection Angle"
         Columns(2).DataField=   "Angle"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   " Target    (x TVD)"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   16
         Columns(4)._MaxComboItems=   5
         Columns(4).ValueItems(0)._DefaultItem=   0
         Columns(4).ValueItems(0).Value=   "1"
         Columns(4).ValueItems(0).Value.vt=   8
         Columns(4).ValueItems(0).DisplayValue=   "Circle"
         Columns(4).ValueItems(0).DisplayValue.vt=   8
         Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(1)._DefaultItem=   0
         Columns(4).ValueItems(1).Value=   "2"
         Columns(4).ValueItems(1).Value.vt=   8
         Columns(4).ValueItems(1).DisplayValue=   "Polygon"
         Columns(4).ValueItems(1).DisplayValue.vt=   8
         Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems.Count=   2
         Columns(4).Caption=   "Target Geometry"
         Columns(4).DataField=   "Geometry"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Target Tolerance"
         Columns(5).DataField=   "Tolerance"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Target Latitude"
         Columns(6).DataField=   "Latitude"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Target Longitude"
         Columns(7).DataField=   "Longitude"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "  Target   East. (x)"
         Columns(8).DataField=   "Easting"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "  Target   North. (x)"
         Columns(9).DataField=   "Northing"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Intersect  East. (x)"
         Columns(10).DataField=   "Intersect Easting"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Intersect  North. (x)"
         Columns(11).DataField=   "Intersect Northing"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Seismic Reference"
         Columns(12).DataField=   "Seismic Reference"
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   " Target    (x MD)"
         Columns(14).DataField=   ""
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).DataField=   ""
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   16
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=16"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=516"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2117"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2037"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1984"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1905"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=1455"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1376"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=1"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=1614"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=1535"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=8"
         Splits(0)._ColumnProps(31)=   "Column(4).AutoDropDown=1"
         Splits(0)._ColumnProps(32)=   "Column(5).Width=1773"
         Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=1693"
         Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(37)=   "Column(5).Order=9"
         Splits(0)._ColumnProps(38)=   "Column(6).Width=2143"
         Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=2064"
         Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(43)=   "Column(6).Order=10"
         Splits(0)._ColumnProps(44)=   "Column(7).Width=1958"
         Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=1879"
         Splits(0)._ColumnProps(47)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=8193"
         Splits(0)._ColumnProps(49)=   "Column(7).Order=11"
         Splits(0)._ColumnProps(50)=   "Column(8).Width=1879"
         Splits(0)._ColumnProps(51)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(52)=   "Column(8)._WidthInPix=1799"
         Splits(0)._ColumnProps(53)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=8193"
         Splits(0)._ColumnProps(55)=   "Column(8).Order=12"
         Splits(0)._ColumnProps(56)=   "Column(9).Width=1931"
         Splits(0)._ColumnProps(57)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(9)._WidthInPix=1852"
         Splits(0)._ColumnProps(59)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(60)=   "Column(9)._ColStyle=8193"
         Splits(0)._ColumnProps(61)=   "Column(9).Order=13"
         Splits(0)._ColumnProps(62)=   "Column(10).Width=2037"
         Splits(0)._ColumnProps(63)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(64)=   "Column(10)._WidthInPix=1958"
         Splits(0)._ColumnProps(65)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(66)=   "Column(10)._ColStyle=8193"
         Splits(0)._ColumnProps(67)=   "Column(10).Order=14"
         Splits(0)._ColumnProps(68)=   "Column(11).Width=2011"
         Splits(0)._ColumnProps(69)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(70)=   "Column(11)._WidthInPix=1931"
         Splits(0)._ColumnProps(71)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(72)=   "Column(11)._ColStyle=8193"
         Splits(0)._ColumnProps(73)=   "Column(11).Order=15"
         Splits(0)._ColumnProps(74)=   "Column(12).Width=1746"
         Splits(0)._ColumnProps(75)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(76)=   "Column(12)._WidthInPix=1667"
         Splits(0)._ColumnProps(77)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(78)=   "Column(12)._ColStyle=8193"
         Splits(0)._ColumnProps(79)=   "Column(12).Order=16"
         Splits(0)._ColumnProps(80)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(81)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(82)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(83)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(84)=   "Column(13).AllowSizing=0"
         Splits(0)._ColumnProps(85)=   "Column(13)._ColStyle=8196"
         Splits(0)._ColumnProps(86)=   "Column(13).FetchStyle=1"
         Splits(0)._ColumnProps(87)=   "Column(13).Order=1"
         Splits(0)._ColumnProps(88)=   "Column(14).Width=1455"
         Splits(0)._ColumnProps(89)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(90)=   "Column(14)._WidthInPix=1376"
         Splits(0)._ColumnProps(91)=   "Column(14)._EditAlways=0"
         Splits(0)._ColumnProps(92)=   "Column(14)._ColStyle=1"
         Splits(0)._ColumnProps(93)=   "Column(14).Order=7"
         Splits(0)._ColumnProps(94)=   "Column(15).Width=2725"
         Splits(0)._ColumnProps(95)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(96)=   "Column(15)._WidthInPix=2646"
         Splits(0)._ColumnProps(97)=   "Column(15)._EditAlways=0"
         Splits(0)._ColumnProps(98)=   "Column(15).AllowSizing=0"
         Splits(0)._ColumnProps(99)=   "Column(15)._ColStyle=8196"
         Splits(0)._ColumnProps(100)=   "Column(15).FetchStyle=1"
         Splits(0)._ColumnProps(101)=   "Column(15).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=123,.parent=2,.namedParent=125"
         _StyleDefs(21)  =   "FilterBarStyle:id=126,.parent=1,.namedParent=128"
         _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=124,.parent=123"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=127,.parent=126"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=98,.parent=37,.alignment=3,.locked=0"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=95,.parent=38,.alignment=2"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=96,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=97,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=50,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=53,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=94,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=91,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=92,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=93,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=58,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=66,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=65,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=70,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=69,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=74,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=78,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=77,.parent=41"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=82,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=38,.alignment=3"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=39,.alignment=3"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=41"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=86,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=83,.parent=38,.alignment=3"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=85,.parent=41"
         _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=90,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=87,.parent=38,.alignment=3"
         _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=88,.parent=39,.alignment=3"
         _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=89,.parent=41"
         _StyleDefs(86)  =   "Splits(0).Columns(13).Style:id=102,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(87)  =   "Splits(0).Columns(13).HeadingStyle:id=99,.parent=38,.alignment=3"
         _StyleDefs(88)  =   "Splits(0).Columns(13).FooterStyle:id=100,.parent=39,.alignment=3"
         _StyleDefs(89)  =   "Splits(0).Columns(13).EditorStyle:id=101,.parent=41"
         _StyleDefs(90)  =   "Splits(0).Columns(14).Style:id=107,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(91)  =   "Splits(0).Columns(14).HeadingStyle:id=104,.parent=38,.alignment=3"
         _StyleDefs(92)  =   "Splits(0).Columns(14).FooterStyle:id=105,.parent=39,.alignment=3"
         _StyleDefs(93)  =   "Splits(0).Columns(14).EditorStyle:id=106,.parent=41"
         _StyleDefs(94)  =   "Splits(0).Columns(15).Style:id=121,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(95)  =   "Splits(0).Columns(15).HeadingStyle:id=118,.parent=38,.alignment=3"
         _StyleDefs(96)  =   "Splits(0).Columns(15).FooterStyle:id=119,.parent=39,.alignment=3"
         _StyleDefs(97)  =   "Splits(0).Columns(15).EditorStyle:id=120,.parent=41"
         _StyleDefs(98)  =   "Named:id=29:Normal"
         _StyleDefs(99)  =   ":id=29,.parent=0"
         _StyleDefs(100) =   "Named:id=30:Heading"
         _StyleDefs(101) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(102) =   ":id=30,.wraptext=-1"
         _StyleDefs(103) =   "Named:id=31:Footing"
         _StyleDefs(104) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(105) =   "Named:id=32:Selected"
         _StyleDefs(106) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(107) =   "Named:id=33:Caption"
         _StyleDefs(108) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(109) =   "Named:id=34:HighlightRow"
         _StyleDefs(110) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(111) =   "Named:id=35:EvenRow"
         _StyleDefs(112) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(113) =   "Named:id=36:OddRow"
         _StyleDefs(114) =   ":id=36,.parent=29"
         _StyleDefs(115) =   "Named:id=103:Lesson"
         _StyleDefs(116) =   ":id=103,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(117) =   "Named:id=122:Document"
         _StyleDefs(118) =   ":id=122,.parent=103,.fgbmp=2"
         _StyleDefs(119) =   "Named:id=125:RecordSelector"
         _StyleDefs(120) =   ":id=125,.parent=30"
         _StyleDefs(121) =   "Named:id=128:FilterBar"
         _StyleDefs(122) =   ":id=128,.parent=29"
         _StyleDefs(123) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(124) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(125) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(126) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(127) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(128) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(129) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(130) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(131) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(132) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(133) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(134) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(135) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(136) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(137) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(138) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(139) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(140) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(141) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(142) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(143) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(144) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(145) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(146) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(147) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(148) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(149) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(150) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(151) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(152) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2970
      TabIndex        =   3
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton btnEditTarget 
      Caption         =   "&Edit"
      Height          =   375
      Left            =   1650
      TabIndex        =   2
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton btnAddTarget 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   330
      TabIndex        =   1
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8940
      TabIndex        =   0
      Top             =   2520
      Width           =   1215
   End
End
Attribute VB_Name = "frmTarget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim index
#End If

Dim rs_Target As ADODB.Recordset
Dim ThisModule As String
Dim DataChanged As Boolean
Dim fld As ADODB.Field
Dim stbl As String
Dim savemaxrow As Long
Dim savemaxcol As Integer
Private cu As UOM




Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
        
'   Function called by tdbgrid UnboundReadDataEx event
   
    Dim index As Long, bm As Variant
   
    
    On Error GoTo Error_Handler
        
'   Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        rs_Target.AbsolutePosition = index
        Select Case Col
          Case 0
            GetUserData = rs_Target.Fields("Target_Name").Value
          Case 1
            'Target_Name
            GetUserData = rs_Target.Fields("Type").Value
          Case 2
            GetUserData = rs_Target.Fields("Angle").Value
          Case 3
            GetUserData = cu.getX("Well_Targets_Table", "Target_tvd", rs_Target.Fields("Target_tvd").Value)
          Case 4
            GetUserData = rs_Target.Fields("GeometryTypeCode").Value
          Case 5
            GetUserData = rs_Target.Fields("Tolerance").Value
          Case 6
            GetUserData = Format(rs_Target.Fields("Lat_Deg"), " 0") & " " & Chr(176) & " " _
              & Format(rs_Target.Fields("Lat_Min"), " 0") & " ' " _
              & Format(rs_Target.Fields("Lat_Sec"), " 0.0") & " "" "
          Case 7
            GetUserData = Format(rs_Target.Fields("Long_Deg"), " 0") & " " & Chr(176) & " " _
              & Format(rs_Target.Fields("Long_Min"), " 0") & " ' " _
              & Format(rs_Target.Fields("Long_Sec"), " 0.0") & " "" "
          Case 8
            GetUserData = rs_Target.Fields("Easting").Value
          Case 9
            GetUserData = rs_Target.Fields("Northing").Value
          Case 10
            GetUserData = rs_Target.Fields("Intersect_Easting").Value
          Case 11
            GetUserData = rs_Target.Fields("Intersect_Northing").Value
          Case 12
            GetUserData = rs_Target.Fields("Seismic_Reference").Value
          Case 14
            GetUserData = cu.getX("Well_Targets_Table", "Target_md", rs_Target.Fields("Target_md").Value)
        End Select
    End If
    
exit_function:
    Exit Function
       
Error_Handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      ThisModule = Me.Name & ".GetUserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
  
End Function


Private Sub HandleEmptyGrid()
    On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
    ' Force an addnew if no records present
    
    If (rs_Target.RecordCount = 0) Then
      If bWriteOK And modMain.blnWriteWellMaint Then
        If (MsgBox("There are no targets. Add one?", vbYesNo, "No targets") = vbYes) Then
          btnAddTarget.SetFocus
          SendKeys "~"
        Else
          btnOK.SetFocus
          SendKeys "~"
        End If
      Else
        MsgBox "There are no targets.", vbOKOnly
        btnOK_Click
      End If
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".HandleEmptyGrid"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub

Private Sub ReceiveTargetInfo()
Dim X As Variant

    On Error GoTo err_handler
    
  ' Receive the current Target information from the Add/Edit screen
    With frmTargetAddEdit
      DataChanged = False
      If IsNull(rs_Target.Fields("Type")) Then
         rs_Target.Fields("Type").Value = .sType
         DataChanged = True
      Else
         If rs_Target.Fields("Type").Value <> .sType Then
           rs_Target.Fields("Type").Value = .sType
           DataChanged = True
         End If
      End If
      If .txtAngle.DataChanged Then
        rs_Target.Fields("Angle").Value = .sAngle
        DataChanged = True
      End If
      If .cboGeometry.DataChanged Then
        rs_Target.Fields("GeometryTypeCode").Value = .sGeometry
        DataChanged = True
      End If
      'If .txtTolerance.DataChanged Then
      '  rs_Target.Fields("Tolerance").Value = cu.storeY(stbl, "Tolerance", .sTolerance)
      'End If
      If .txtTargetTVD.DataChanged Then
        rs_Target.Fields("Target_tvd").Value = cu.storeY(stbl, "Target_tvd", .sTargetTVD)
        DataChanged = True
      End If
      If .txtTargetMD.DataChanged Then
        rs_Target.Fields("Target_md").Value = cu.storeY(stbl, "Target_md", .sTargetMD)
        DataChanged = True
      End If
      If .txtTolerance.DataChanged Then
        rs_Target.Fields("Tolerance").Value = .sTolerance
        DataChanged = True
      End If
      If .txtLatitude(0).DataChanged Then
        rs_Target.Fields("Lat_Deg").Value = .sLat_Deg
        DataChanged = True
      End If
      If .txtLatitude(1).DataChanged Then
        rs_Target.Fields("Lat_Min").Value = .sLat_Min
        DataChanged = True
      End If
      If .txtLatitude(2).DataChanged Then
        rs_Target.Fields("Lat_Sec").Value = .sLat_Sec
        DataChanged = True
      End If
      If .txtLongitude(0).DataChanged Then
        rs_Target.Fields("Long_Deg").Value = .sLong_Deg
        DataChanged = True
      End If
      If .txtLongitude(1).DataChanged Then
        rs_Target.Fields("Long_Min").Value = .sLong_Min
        DataChanged = True
      End If
      If .txtLongitude(2).DataChanged Then
        rs_Target.Fields("Long_Sec").Value = .sLong_Sec
        DataChanged = True
      End If
      If .txtEasting.DataChanged Then
        rs_Target.Fields("Easting").Value = .sEasting
        DataChanged = True
      End If
      If .txtNorthing.DataChanged Then
        rs_Target.Fields("Northing").Value = .sNorthing
        DataChanged = True
      End If
      If .txtIntersectEasting.DataChanged Then
        rs_Target.Fields("Intersect_Easting").Value = .sIntersectEasting
        DataChanged = True
      End If
      If .txtIntersectNorthing.DataChanged Then
        rs_Target.Fields("Intersect_Northing").Value = .sIntersectNorthing
        DataChanged = True
      End If
      If .txtSeismicReference.DataChanged Then
        rs_Target.Fields("Seismic_Reference").Value = .sSeismicReference
        DataChanged = True
      End If
      If .txtTarget_Name.DataChanged Then
        rs_Target.Fields("Target_Name").Value = .sTarget_Name
        DataChanged = True
      End If
    End With
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".ReceiveTargetInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
     
End Sub


Private Sub SendTargetInfo()
Dim X As Variant

 
  ' Send the current Target information to the Add/Edit screen
    On Error GoTo err_handler
    
    frmTargetAddEdit.sType = "" & rs_Target.Fields("Type").Value
    frmTargetAddEdit.sAngle = rs_Target.Fields("Angle").Value
    frmTargetAddEdit.sGeometry = "" & rs_Target.Fields("GeometryTypeCode").Value
    
 '  convert target_tvd units, and set units caption
    Set fld = rs_Target.Fields("Target_tvd")
    frmTargetAddEdit.sTargetTVD = cu.getX(stbl, fld.Name, fld.Value)
    frmTargetAddEdit.lblTarget_tvd.Caption = _
      frmTargetAddEdit.lblTarget_tvd.Caption & " (" & cu.Label & ")"
      
    Set fld = rs_Target.Fields("Target_md")
    frmTargetAddEdit.sTargetMD = cu.getX(stbl, fld.Name, fld.Value)
    frmTargetAddEdit.lblTarget_md.Caption = _
      frmTargetAddEdit.lblTarget_md.Caption & " (" & cu.Label & ")"
      
      
    frmTargetAddEdit.sTolerance = rs_Target.Fields("Tolerance").Value
    frmTargetAddEdit.sLat_Deg = rs_Target.Fields("Lat_Deg").Value
    frmTargetAddEdit.sLat_Min = rs_Target.Fields("Lat_Min").Value
    frmTargetAddEdit.sLat_Sec = rs_Target.Fields("Lat_Sec").Value
    frmTargetAddEdit.sLong_Deg = rs_Target.Fields("Long_Deg").Value
    frmTargetAddEdit.sLong_Min = rs_Target.Fields("Long_Min").Value
    frmTargetAddEdit.sLong_Sec = rs_Target.Fields("Long_Sec").Value
    frmTargetAddEdit.sEasting = rs_Target.Fields("Easting").Value
    frmTargetAddEdit.sNorthing = rs_Target.Fields("Northing").Value
    frmTargetAddEdit.sIntersectEasting = rs_Target.Fields("Intersect_Easting").Value
    frmTargetAddEdit.sIntersectNorthing = rs_Target.Fields("Intersect_Northing").Value
    frmTargetAddEdit.sSeismicReference = "" & rs_Target.Fields("Seismic_Reference").Value
    frmTargetAddEdit.sTarget_Name = "" & rs_Target.Fields("Target_Name").Value
    frmTargetAddEdit.sWTAuto = rs_Target.Fields("WTAuto").Value
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".SendTargetInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
         
End Sub


Private Sub btnAddTarget_Click()

    Dim iNewSequence As Long
    Dim bm As Variant
    Dim newPKey As String
    Dim sSql As String
   
       
    
    On Error GoTo err_handler
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Targets Add / Edit Form...")
    Load frmTargetAddEdit
    frmTargetAddEdit.InitialiseAdd
    
    frmTargetAddEdit.lblTarget_tvd.Caption = _
      frmTargetAddEdit.lblTarget_tvd.Caption _
      & " (" & cu.Label(stbl, "Target_tvd") & ")"
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    frmTargetAddEdit.Show vbModal
    
waitforclose:
    If frmTargetAddEdit.Retval = ok Then
    Screen.MousePointer = vbHourglass
    ShowStatus ("Saving Target Data")
    ' Get the new sequence number
    ' The new sequence number is one larger
    ' than the lowest sequence number for all
    ' of the wells, not just the current one
      If rs_Target.RecordCount = 0 Then
        iNewSequence = 1
      Else
        rs_Target.MoveLast
        iNewSequence = rs_Target.Fields("Seq").Value + 1
      End If
       
    ' The return values have been validated, add the wellid and
    ' Target sequence and update the database
      rs_Target.AddNew
              
On Error Resume Next
TryAgain:
        newPKey = CreateGUID
        rs_Target.Fields("WTAuto") = newPKey
        frmTargetAddEdit.sWTAuto = newPKey
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAgain
        End If
On Error GoTo err_handler
      
      ReceiveTargetInfo
      rs_Target.Fields("HoleId").Value = Current.Well.HoleID
      rs_Target.Fields("Seq").Value = iNewSequence
      rs_Target.Update
      
      DataChanged = True
      DoBatchUpdate
      
      
'     Are we adding polygon data?
      If frmTargetAddEdit.bCheckPoly Then
        
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        frmTargetAddEdit.bCheckPoly = False
        Screen.MousePointer = vbNormal
        'frmTargetAddEdit.Show vbModal
        frmEditTargetPoly.Show vbModal
        frmEditTargetPoly.ZOrder
       
'       restore parent grid
        MaxRow = savemaxrow
        MaxCol = savemaxcol
        'GoTo waitforclose
        
      End If
        
 
 'Remark Sementara ngetest isi bookmark YFC 20251219
      bm = rs_Target.Bookmark
      MaxRow = rs_Target.RecordCount
      dbgTarget.ReBind
      rs_Target.Bookmark = bm
      dbgTarget.Bookmark = MakeBookmark(rs_Target.AbsolutePosition)
      btnEditTarget.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Target.RecordCount > 0
      btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Target.RecordCount > 0
      
    End If
    
    
    Unload frmTargetAddEdit
    Unload frmEditTargetPoly
    
    
    
exit_sub:
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnAddTarget_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
  
End Sub


Private Sub btnDelete_Click()
  Dim bm_next As Variant
  Dim rpos As Long
  Dim sSql As String
    
  On Error GoTo err_handler

  rpos = IndexFromBookmark(dbgTarget.GetBookmark(0), 0)
    
  If rpos >= abs_Start Then

      If (MsgBox("Delete this target?", vbYesNo + vbQuestion, "Target Delete") = vbYes) Then
          
          rs_Target.AbsolutePosition = rpos
      
      '   delete dependent polygon records
          sSql = "Delete from Well_Target_Polygons where WTAuto = " _
            & SqlChar(rs_Target!WTAuto)
          RWEB_Open
          cnRweb.Execute sSql
          RWEB_Close
          
          rs_Target.Delete
          RWEB_Open
          Set rs_Target.ActiveConnection = cnRweb
          rs_Target.UpdateBatch
          Set rs_Target.ActiveConnection = Nothing
          RWEB_Close
          DataChanged = False
            
          MaxRow = rs_Target.RecordCount
          dbgTarget.ReBind
          
          If MaxRow < rpos And MaxRow > 0 Then
            rs_Target.MoveLast
            dbgTarget.Bookmark = MakeBookmark(rs_Target.AbsolutePosition)
          Else
            dbgTarget.ApproxCount = MaxRow
          End If
        
          btnEditTarget.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Target.RecordCount > 0
          btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Target.RecordCount > 0
          HandleEmptyGrid
          
         'Update Well Sketch
         Screen.MousePointer = vbHourglass
         ShowStatus ("Updating Well Sketch...")
         If IsFormLoaded("frmWellSketch") Then
            With frmWellSketch
               .GetTargetData
               
               .DetermineDepthScale
               
               .DrawSketch .picSketch
            End With
         End If
         Screen.MousePointer = vbDefault
         ShowStatus ("Ready")
      
      End If
  End If

exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnDelete_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub btnEditTarget_Click()
    
    Dim bm_next As Variant
    Dim rpos As Long
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgTarget.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Targets Add /Edit Form...")
        rs_Target.AbsolutePosition = rpos
  
    
        Load frmTargetAddEdit
        
    '   Pass the field values for the current record to TargetAddEdit form
        SendTargetInfo
        
        frmTargetAddEdit.InitialiseEdit
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmTargetAddEdit.Show vbModal
waitforclose:
        
        
        If frmTargetAddEdit.Retval = ok Then
        ' The return values have been validated, update the database
        ' rs_Target.Edit
          Screen.MousePointer = vbHourglass
          ShowStatus ("Saving Targets Data...")
          ReceiveTargetInfo
          If DataChanged Then
            DoBatchUpdate
            bm_next = rs_Target.Bookmark
            dbgTarget.ReBind
            rs_Target.Bookmark = bm_next
            dbgTarget.Bookmark = MakeBookmark(rs_Target.AbsolutePosition)
          End If
        End If
        
        If frmTargetAddEdit.bCheckPoly Then
          savemaxrow = MaxRow
          savemaxcol = MaxCol
          frmTargetAddEdit.bCheckPoly = False
          Screen.MousePointer = vbNormal
          frmEditTargetPoly.Show vbModal
          frmTargetAddEdit.Show vbModal
  '       restore parent grid
          MaxRow = savemaxrow
          MaxCol = savemaxcol
          GoTo waitforclose
        End If
        
        Unload frmTargetAddEdit
        
    End If
    
exit_sub:
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnEditTarget_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub


Private Sub btnOK_Click()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rs_Target.ActiveConnection = cnRweb
    rs_Target.UpdateBatch
    Set rs_Target.ActiveConnection = Nothing
    RWEB_Close
  End If
  
  Unload Me
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnOK_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
      
End Sub

Private Sub DoBatchUpdate()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rs_Target.ActiveConnection = cnRweb
    rs_Target.UpdateBatch
    Set rs_Target.ActiveConnection = Nothing
    RWEB_Close
    DataChanged = False
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetTargetData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
  
  End If
  
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".doBatchUpdate"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
    sSql = "SELECT WTAuto, HoleID, Seq, Type, Target_Name, Angle, GeometryTypeCode, " _
        & " Tolerance, Target_tvd, Easting, Northing, Intersect_Easting, Intersect_Northing, " _
        & " Seismic_Reference , lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, Target_md, " _
        & " L.LLSourceId, D.SourceId FROM (Well_Targets_Table " _
        & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Well_Targets_Table.WTAuto = L.LLSourceId) " _
        & "Left Join (Select Distinct SourceId from Linked_Docs) D on Well_Targets_Table.WTAuto = D.SourceId " _
        & "WHERE HoleId = " & SqlChar(Current.Well.HoleID) & " ORDER BY Seq"
  
    Set rs_Target = Nothing
    Set rs_Target = New ADODB.Recordset
    rs_Target.CursorLocation = adUseClient
    RWEB_Open
    rs_Target.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Target.Properties.Item("Unique Table") = "Well_Targets_Table"
    rs_Target.Properties("Update Criteria") = adCriteriaKey
    Set rs_Target.ActiveConnection = Nothing
    RWEB_Close
    
    ' Setup TDBgrid
    MaxRow = rs_Target.RecordCount
    MaxCol = 16
    
    dbgTarget.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Target.MoveFirst
            rs_Target.Find "WTAuto = " & SqlChar(RecordId)
            If rs_Target.EOF Then rs_Target.MoveLast
        Else
            rs_Target.MoveLast
        End If
        dbgTarget.Bookmark = MakeBookmark(rs_Target.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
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
'   frm.LinkModule = Targets
   Discussions Targets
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

    rpos = IndexFromBookmark(dbgTarget.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Target.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID  'rs_Target.Fields("HoleId").Value
        If Current.Well.HoleID <> rs_Target.Fields("HoleId").Value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Target.Fields("WTAuto").Value
        frm.SourceTableName = "Well_Targets_Table"

        frm.SourceTitle = "Target"
        frm.SourceItem = rs_Target.Fields("Target_Name").Value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Target.Fields("WTAuto").Value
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
   
   sExportFileName = "Targets"
   Call ConvertGridToExcel(Me, dbgTarget, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdLessons_Click()
    'Lessons Learned Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(dbgTarget.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Target.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = rs_Target.Fields("HoleId").Value
        If Current.Well.HoleID <> rs_Target.Fields("HoleId").Value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rs_Target.Fields("WTAuto").Value
        frm.SourceTableName = "Well_Targets_Table"

        frm.SourceTitle = "Target"
        frm.SourceItem = rs_Target.Fields("Target_Name").Value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Target.Fields("WTAuto").Value
    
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

Private Sub dbgTarget_DblClick()
    If dbgTarget.Bookmark = 0 Then Exit Sub
    Select Case dbgTarget.Col
        Case 13
            cmdLessons_Click
        Case 15
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgTarget_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Target.AbsolutePosition = rpos
        
        If Col = 13 Then
            If Not IsNull(rs_Target.Fields("LLSourceID").Value) Then
                CellStyle.ForegroundPicture = dbgTarget.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgTarget.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 15 Then
            If Not IsNull(rs_Target.Fields("SourceID").Value) Then
                 CellStyle.ForegroundPicture = dbgTarget.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgTarget.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If

End Sub

Private Sub dbgTarget_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgTarget.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Target.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgTarget_RowColChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
    
End Sub
Private Sub dbgTarget_SelChange(Cancel As Integer)
   Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgTarget.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Target.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgTarget_SelChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub dbgTarget_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
            RowBuf.Value(i, j) = GetUserData(Bookmark, _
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
      dbgTarget.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".dbgTarget_UnboundReadDataEx"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
       
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub



Private Sub Form_Load()

  Dim sSql As String
  Dim sCap As String
  Dim X As Variant
  
  On Error GoTo err_handler
  
   FontFormControls Me
  
  Set cu = frmWellEdit.cu
  stbl = "Well_Targets_Table"

  SetupGridRecordSet
  
'  '------------------------------------------------------------------------------------------------------------
'   'Add YFC 20241123 (Update Satuan di Nothing (Offset X) dan Easting (Offset Y) sesuai setting field units)
'   '------------------------------------------------------------------------------------------------------------
'  ' set target units caption
'  X = cu.getX("Well_Targets_Table", "Easting", 1)
'  sCap = dbgTarget.Columns(8).Caption
'  dbgTarget.Columns(8).Caption = Mid(sCap, 1, InStr(sCap, _
'    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'    ' set target units caption
'  X = cu.getX("Well_Targets_Table", "Northing", 1)
'  sCap = dbgTarget.Columns(9).Caption
'  dbgTarget.Columns(9).Caption = Mid(sCap, 1, InStr(sCap, _
'    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'    ' set target units caption
'  X = cu.getX("Well_Targets_Table", "Intersect_Easting", 1)
'  sCap = dbgTarget.Columns(10).Caption
'  dbgTarget.Columns(10).Caption = Mid(sCap, 1, InStr(sCap, _
'    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'
'    ' set target units caption
'  X = cu.getX("Well_Targets_Table", "Intersect_Northing", 1)
'  sCap = dbgTarget.Columns(11).Caption
'  dbgTarget.Columns(11).Caption = Mid(sCap, 1, InStr(sCap, _
'    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
'    '------------------------------------------------------------------------------------------------------------
    
    
    '------------------------------------------------------------------------------------------------------------
   'Add YFC 20250117 (Update Hardcode)
   '------------------------------------------------------------------------------------------------------------
  ' set target units caption
  sCap = dbgTarget.Columns(8).Caption
  dbgTarget.Columns(8).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & "m" & Mid(sCap, InStr(sCap, "(x") + 2)
    
    ' set target units caption
  sCap = dbgTarget.Columns(9).Caption
  dbgTarget.Columns(9).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & "m" & Mid(sCap, InStr(sCap, "(x") + 2)
    
    ' set target units caption
  sCap = dbgTarget.Columns(10).Caption
  dbgTarget.Columns(10).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & "m" & Mid(sCap, InStr(sCap, "(x") + 2)
    
    ' set target units caption
  sCap = dbgTarget.Columns(11).Caption
  dbgTarget.Columns(11).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & "m" & Mid(sCap, InStr(sCap, "(x") + 2)
    '------------------------------------------------------------------------------------------------------------
    
  'Lessons Learned Code
    dbgTarget.Columns(13).Width = 21 * Screen.TwipsPerPixelX
    dbgTarget.Columns(13).HeadingStyle.ForegroundPicture = dbgTarget.Styles("Lesson").ForegroundPicture
    dbgTarget.Columns(13).HeadingStyle.ForegroundPicturePosition = dbgTarget.Styles("Lesson").ForegroundPicturePosition
    dbgTarget.Columns(13).HeadingStyle.TransparentForegroundPicture = True

  dbgTarget.Columns(15).Width = 21 * Screen.TwipsPerPixelX
  dbgTarget.Columns(15).HeadingStyle.ForegroundPicture = dbgTarget.Styles("Document").ForegroundPicture
  dbgTarget.Columns(15).HeadingStyle.ForegroundPicturePosition = dbgTarget.Styles("Document").ForegroundPicturePosition
  dbgTarget.Columns(15).HeadingStyle.TransparentForegroundPicture = True
  
' set target units caption
  X = cu.getX("Well_Targets_Table", "Target_tvd", 1)
  sCap = dbgTarget.Columns(3).Caption
  dbgTarget.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  
' set target units caption
  X = cu.getX("Well_Targets_Table", "Target_md", 1)
  sCap = dbgTarget.Columns(14).Caption
  dbgTarget.Columns(14).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  
   ' setup read-write options
   btnAddTarget.Enabled = bWriteOK And modMain.blnWriteWellMaint
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnEditTarget.Caption = "&View"
   End If
   'btnEditTarget.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Target.RecordCount > 0
   btnEditTarget.Enabled = rs_Target.RecordCount > 0
   btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And rs_Target.RecordCount > 0

    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".Form_Load"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
  rs_Target.Close
  Set rs_Target = Nothing
'  db.Close
'  Set db = Nothing

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetTargetData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

End Sub
