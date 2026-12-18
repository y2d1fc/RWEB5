VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmPOBList 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "POB Listing"
   ClientHeight    =   8145
   ClientLeft      =   360
   ClientTop       =   2925
   ClientWidth     =   13665
   ControlBox      =   0   'False
   HelpContextID   =   49
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8145
   ScaleWidth      =   13665
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Tag             =   "POB List"
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   9330
      MaskColor       =   &H00FF00FF&
      Picture         =   "POBLIST.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5070
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdCopyFromAnotherWell 
      Caption         =   "Copy from Another Well"
      Height          =   375
      Left            =   4695
      TabIndex        =   13
      Top             =   5070
      Visible         =   0   'False
      Width           =   2490
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   10425
      MaskColor       =   &H00FF00FF&
      Picture         =   "POBLIST.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5085
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   9825
      MaskColor       =   &H00FF00FF&
      Picture         =   "POBLIST.frx":07A7
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5085
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame Frame2 
      Caption         =   "Personnel On Location"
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
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   12075
      Begin TrueDBGrid80.TDBGrid dbgPOBList 
         Bindings        =   "POBLIST.frx":0C99
         Height          =   3705
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   11685
         _ExtentX        =   20611
         _ExtentY        =   6535
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Surname"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "First Name"
         Columns(1).DataField=   "Name"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   16
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Company"
         Columns(2).DataField=   "Company"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   16
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Position"
         Columns(3).DataField=   "Position"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Position Order"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Date On"
         Columns(5).DataField=   "Date On"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Date Off"
         Columns(6).DataField=   "Date Off"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Comments"
         Columns(7).DataField=   "Comments"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   10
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
         Splits(0)._ColumnProps(0)=   "Columns.Count=10"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2249"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2170"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8196"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2143"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2064"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8192"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=3598"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=3519"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8192"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=3731"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=3651"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8192"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=1349"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=1270"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=1"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=2249"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=2170"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=2328"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=2249"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=8192"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(49)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(50)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(52)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(8).AllowSizing=0"
         Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=8196"
         Splits(0)._ColumnProps(55)=   "Column(8).FetchStyle=1"
         Splits(0)._ColumnProps(56)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(57)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(58)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(59)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(60)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(61)=   "Column(9).AllowSizing=0"
         Splits(0)._ColumnProps(62)=   "Column(9)._ColStyle=8196"
         Splits(0)._ColumnProps(63)=   "Column(9).FetchStyle=1"
         Splits(0)._ColumnProps(64)=   "Column(9).Order=10"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=101,.parent=2,.namedParent=103"
         _StyleDefs(21)  =   "FilterBarStyle:id=104,.parent=1,.namedParent=106"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=102,.parent=101"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=105,.parent=104"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=74,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=73,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=50,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=54,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=53,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=58,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=96,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=93,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=94,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=95,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=66,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=65,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=70,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=69,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=87,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=84,.parent=38,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=85,.parent=39,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=86,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=91,.parent=37,.alignment=3,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=88,.parent=38,.alignment=3"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=89,.parent=39,.alignment=3"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=90,.parent=41"
         _StyleDefs(74)  =   "Named:id=29:Normal"
         _StyleDefs(75)  =   ":id=29,.parent=0"
         _StyleDefs(76)  =   "Named:id=30:Heading"
         _StyleDefs(77)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(78)  =   ":id=30,.wraptext=-1"
         _StyleDefs(79)  =   "Named:id=31:Footing"
         _StyleDefs(80)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(81)  =   "Named:id=32:Selected"
         _StyleDefs(82)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(83)  =   "Named:id=33:Caption"
         _StyleDefs(84)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(85)  =   "Named:id=34:HighlightRow"
         _StyleDefs(86)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(87)  =   "Named:id=35:EvenRow"
         _StyleDefs(88)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(89)  =   "Named:id=36:OddRow"
         _StyleDefs(90)  =   ":id=36,.parent=29"
         _StyleDefs(91)  =   "Named:id=79:Lesson"
         _StyleDefs(92)  =   ":id=79,.parent=36,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(93)  =   "Named:id=92:Document"
         _StyleDefs(94)  =   ":id=92,.parent=79,.fgbmp=2"
         _StyleDefs(95)  =   "Named:id=103:RecordSelector"
         _StyleDefs(96)  =   ":id=103,.parent=30"
         _StyleDefs(97)  =   "Named:id=106:FilterBar"
         _StyleDefs(98)  =   ":id=106,.parent=29"
         _StyleDefs(99)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(100) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(101) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(102) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(103) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(104) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(105) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(106) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(107) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(108) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(109) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(110) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(111) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(112) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(113) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(114) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(115) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(116) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(117) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(118) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(119) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(120) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(121) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(122) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(123) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(124) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(125) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(126) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(127) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(128) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Sort Order"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7215
      Begin VB.PictureBox Frame1Pic 
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   360
         ScaleHeight     =   315
         ScaleWidth      =   6015
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   6015
         Begin VB.OptionButton OptPosition 
            Caption         =   "Sort by Position"
            Height          =   255
            Left            =   4650
            TabIndex        =   4
            Top             =   0
            Width           =   1575
         End
         Begin VB.OptionButton OptName 
            Caption         =   "Sort by Name"
            Height          =   255
            Left            =   0
            TabIndex        =   2
            Top             =   0
            Width           =   1935
         End
         Begin VB.OptionButton OptDate 
            Caption         =   "Sort by Date On"
            Height          =   255
            Left            =   2295
            TabIndex        =   3
            Top             =   0
            Value           =   -1  'True
            Width           =   1575
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10935
      TabIndex        =   11
      Top             =   5085
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2760
      TabIndex        =   8
      Top             =   5070
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "&Edit"
      Height          =   375
      Left            =   1440
      TabIndex        =   7
      Top             =   5070
      Width           =   1215
   End
   Begin VB.CommandButton cmdAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   5070
      Width           =   1215
   End
   Begin VB.Menu ctxMenuPersonnel 
      Caption         =   "Context Menu"
      Visible         =   0   'False
      Begin VB.Menu mnuCopyPersonnel 
         Caption         =   "Copy"
      End
      Begin VB.Menu mnuPastePersonnel 
         Caption         =   "Paste"
      End
   End
End
Attribute VB_Name = "frmPOBList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Modification List:
'AS-20140523:
' - Copy/Paste Personnel's data
'     .Steps:
'     .  1. Select by row
'     .  2. Right Click
'     .  3. Copy
'     .  4. Go to Personnel page for another well
'     .  5. Right Click
'     .  6. Paste

'AS-20140509:
' - Copy from another well:
'     ContractorId, PositionId, FName, SName, Comments, DateOn, DateOff, Sequence
'AS-20140511:
' - only show "Add one" message only once when first load
Dim bFirstRun As Boolean

Private bSortBy As Boolean
Dim rs_POBList As ADODB.Recordset
Dim DataChanged As Boolean
Dim ThisModule As String

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
    'open database
    sSql = "SELECT PAuto, WellID, SName, FName, ContractorID, People.PositionID, Date_On, " _
        & " Date_Off, Comments, L.LLSourceId, D.SourceId, Seq, LU_Positions.PositionType " _
        & " FROM (People LEFT JOIN LU_Positions ON People.PositionID = LU_Positions.PositionID " _
        & " LEFT JOIN (Select Distinct LLSourceId from Lessons_Learnt) L on People.PAuto = L.LLSourceId) " _
        & " LEFT JOIN (Select Distinct SourceId from Linked_Docs) D on People.PAuto = D.SourceId " _
        & " WHERE WellId = " & SqlChar(Current.Well.ID)
    
    Set rs_POBList = Nothing
    Set rs_POBList = New ADODB.Recordset
    rs_POBList.CursorLocation = adUseClient
    RWEB_Open
    rs_POBList.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_POBList.Properties.Item("Unique Table") = "People"
    rs_POBList.Properties("Update Criteria") = adCriteriaKey
    rs_POBList("SName").Properties("Optimize") = True
    rs_POBList("Date_On").Properties("Optimize") = True
    Set rs_POBList.ActiveConnection = Nothing
    RWEB_Close
  
    'Check on sorting
    If (OptName.value = True) Then
        rs_POBList.Sort = "SName ASC"
    ElseIf (OptDate.value = True) Then
        rs_POBList.Sort = "Date_On ASC"
    ElseIf (OptPosition.value = True) Then
        rs_POBList.Sort = "PositionType ASC, Seq ASC"
    End If

    'Setup tdbgrid
    MaxRow = rs_POBList.RecordCount
    MaxCol = 9
    
    dbgPOBList.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_POBList.MoveFirst
            rs_POBList.Find "PAuto = " & SqlChar(RecordId)
            If rs_POBList.EOF Then rs_POBList.MoveLast
        Else
            rs_POBList.MoveLast
        End If
        dbgPOBList.Bookmark = MakeBookmark(rs_POBList.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
Resume
End Sub

Private Sub cmdAddNew_Click()
Dim iNewSequence As Long
    
    On Error GoTo err_handler
    
    Load frmPOBListAE
    frmPOBListAE.InitialiseAdd
    frmPOBListAE.Show vbModal
    
    If frmPOBListAE.Retval = ok Then
        'RWEB_Open
        'The return values have been validated, add the HoleId
        rs_POBList.AddNew
        rs_POBList.Fields("PAuto").value = CreateGUID
        rs_POBList.Fields("WellId").value = Current.Well.ID
        'rs_POBList.Fields("Sequence").Value = iNewSequence
        ReceivePersonnelInfo
        rs_POBList.Update
        RWEB_Open
        Set rs_POBList.ActiveConnection = cnRweb
        rs_POBList.UpdateBatch
        Set rs_POBList.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
               
        MaxRow = rs_POBList.RecordCount
        dbgPOBList.ReBind
        'rs_POBList.Bookmark = rs_POBList.LastModified
        rs_POBList.MoveLast
        dbgPOBList.Bookmark = MakeBookmark(rs_POBList.AbsolutePosition)
        
    End If
    
    Unload frmPOBListAE
    
exit_sub:
    Set rs_POBList.ActiveConnection = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".cmdAddNew_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    'Resume Next
End Sub


Private Sub cmdDelete_Click()
Dim bm_next As Variant
Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgPOBList.GetBookmark(0), 0)
      
    If rpos >= abs_Start Then
        If (MsgBox("Delete this Entry?", vbYesNo + vbQuestion, "Personnel Delete") = vbYes) Then
            
            rs_POBList.AbsolutePosition = rpos
      
            rs_POBList.Delete
            RWEB_Open
            Set rs_POBList.ActiveConnection = cnRweb
            rs_POBList.UpdateBatch
            Set rs_POBList.ActiveConnection = Nothing
            RWEB_Close
            DataChanged = False
            MaxRow = rs_POBList.RecordCount
            dbgPOBList.ReBind
            If MaxRow > 0 Then
              If MaxRow < rpos Then
                'move bookmark off the deleted record!
                 rs_POBList.MoveLast
                 dbgPOBList.Bookmark = MakeBookmark(rs_POBList.AbsolutePosition)
              Else
                dbgPOBList.ApproxCount = MaxRow
              End If
            Else
                HandleEmptyGrid
            End If
        End If
    End If

exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".cmdDelete_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub

Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(dbgPOBList.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_POBList.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        frm.EditMode = 1 'Edit Mode (not view only mode)
        
        frm.SourceKeyId = rs_POBList.Fields("PAuto").value
        frm.SourceTableName = "People"

        frm.SourceTitle = "Personnel"
        frm.SourceItem = rs_POBList.Fields("FName").value & " " & rs_POBList.Fields("SName").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_POBList.Fields("PAuto").value
    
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

Private Sub cmdEdit_Click()
Dim bm_next As Variant
Dim rpos As Long
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgPOBList.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        
        rs_POBList.AbsolutePosition = rpos
        bm_next = rs_POBList.Bookmark
    
        'Passes the field values for the current record to Personnel form
        Load frmPOBListAE
        SendPersonnelInfo
        frmPOBListAE.InitialiseEdit
        frmPOBListAE.Show vbModal
      
        If frmPOBListAE.Retval = ok Then
          'The return values have been validated, update the database
          'rs_POBList.Edit
          ReceivePersonnelInfo
          If DataChanged Then
            rs_POBList.Update
            RWEB_Open
            Set rs_POBList.ActiveConnection = cnRweb
            rs_POBList.UpdateBatch
            Set rs_POBList.ActiveConnection = Nothing
            RWEB_Close
            DataChanged = False
            
            'resynch to tdbgrid
            dbgPOBList.ReBind
            'rs_POBList.Bookmark = rs_POBList.LastModified
            rs_POBList.Bookmark = bm_next
            dbgPOBList.Bookmark = MakeBookmark(rs_POBList.AbsolutePosition)
          End If
        End If
        
        Unload frmPOBListAE
        
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".cmdEdit_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub cmdExit_Click()

    On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open
        Set rs_POBList.ActiveConnection = cnRweb
        rs_POBList.UpdateBatch
        Set rs_POBList.ActiveConnection = Nothing
        RWEB_Close
    End If
    
    
exit_sub:
    
    Set rs_POBList.ActiveConnection = Nothing
    RWEB_Close
    
    Unload Me
    
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".cmdExit_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub cmdCopyFromAnotherWell_Click()
'AS-20140509
   
   'PasteFromClipboard
   
   Dim sSourceWellId As String
   Dim sSourceWellName As String
   
   Dim frm As New frmLookupWell
   frm.Show vbModal, Me
   
   If frm.SelectedWellId <> vbNullString Then
      sSourceWellId = frm.SelectedWellId
      sSourceWellName = frm.SelectedWellName
   End If
   
   Unload frm
   
   Dim sConfirm As String
   
   If Trim(sSourceWellId) <> vbNullString Then
   
      sConfirm = "Copy all personnels from well " & sSourceWellName & "?"
      If MsgBox(sConfirm, vbQuestion + vbOKCancel, "Copy Personnels") = vbOK Then
      
         CopyPersonnelFromWell sSourceWellId
         
         SetupGridRecordSet
          
         'setup company and position-translation columns on grid:-
         SetGridColumns
      End If
   
   End If
   
End Sub

Private Sub CopyPersonnelFromWell(sourceWellId As String)
'AS-20140509

Dim sSql As String
Dim rsSource As ADODB.Recordset
Dim rsTarget As ADODB.Recordset
Dim bInTransaction As Boolean

   On Error GoTo err_handler
   
   If Trim(Current.Well.ID) = vbNullString Then
      GoTo exit_sub
   End If

   RWEB_Open
   bInTransaction = False
   
   sSql = "Select * from People where WellId = " & SqlGUID(sourceWellId)
   Set rsSource = New ADODB.Recordset
   rsSource.open sSql, cnRweb, adOpenStatic, adLockReadOnly
   Set rsSource.ActiveConnection = Nothing
   
   sSql = "select * from People where WellId = " & SqlGUID(Current.Well.ID)
   Set rsTarget = New ADODB.Recordset
   rsTarget.open sSql, cnRweb, adOpenKeyset, adLockBatchOptimistic
   Set rsTarget.ActiveConnection = Nothing
   
   RWEB_Close
   
   If (rsSource.RecordCount > 0) Then
      rsSource.MoveFirst
      Do While Not rsSource.EOF
      
         rsTarget.AddNew
         rsTarget("PAuto").value = CreateGUID
         rsTarget("WellId").value = Current.Well.ID
      
         rsTarget("SName").value = rsSource("SName").value
         rsTarget("FName").value = rsSource("FName").value
         rsTarget("ContractorID").value = rsSource("ContractorID").value
         rsTarget("PositionID").value = rsSource("PositionID").value
         rsTarget("Date_On").value = rsSource("Date_On").value
         rsTarget("Date_Off").value = rsSource("Date_Off").value
         rsTarget("Comments").value = rsSource("Comments").value
         rsTarget("Seq").value = rsSource("Seq").value
      
         rsSource.MoveNext
      Loop
      
      RWEB_Open
      Set rsTarget.ActiveConnection = cnRweb
      
      cnRweb.BeginTrans
      bInTransaction = True
      
      rsTarget.UpdateBatch
      
      cnRweb.CommitTrans
      bInTransaction = False
      
      RWEB_Close
   End If

exit_sub:

   ReleaseObject rsSource
   ReleaseObject rsTarget

   Exit Sub
   
err_handler:
   
   If bInTransaction Then
      cnRweb.RollbackTrans
      bInTransaction = False
   End If
   
   LogError Err.Number, Err.Description, Me.Name & ".LoadWells()"
   Resume exit_sub
End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Personnel"
   Call ConvertGridToExcel(Me, dbgPOBList, sLocalPath, sExportFileName)
   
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

    rpos = IndexFromBookmark(dbgPOBList.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_POBList.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        frm.EditMode = 1 'Edit Mode (not view only mode)
        
        frm.SourceKeyId = rs_POBList.Fields("PAuto").value
        frm.SourceTableName = "People"

        frm.SourceTitle = "Personnel"
        frm.SourceItem = rs_POBList.Fields("FName").value & " " & rs_POBList.Fields("SName").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_POBList.Fields("PAuto").value
    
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



Private Sub dbgPOBList_DblClick()
    If dbgPOBList.Bookmark = 0 Then Exit Sub
    Select Case dbgPOBList.Col
        Case 8
            cmdLessons_Click
        Case 9
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgPOBList_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_POBList.AbsolutePosition = rpos
        
        If Col = 8 Then
            If Not IsNull(rs_POBList.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgPOBList.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgPOBList.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True

            End If
        End If

        If Col = 9 Then
            If Not IsNull(rs_POBList.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgPOBList.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgPOBList.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True

             End If
        End If
    End If
        
End Sub



Private Sub dbgPOBList_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'AS-20140523

   If Button = vbRightButton Then
      'If (X <= dbgPOBList.RecordSelectorWidth) Then
   
         Dim dblStartX As Double
         Dim dblStartY As Double
      
         dblStartX = Frame2.Left + dbgPOBList.Left + X
         dblStartY = Frame2.Top + dbgPOBList.Top + Y
         
         mnuCopyPersonnel.Enabled = (dbgPOBList.SelBookmarks.Count > 0)
         mnuPastePersonnel.Enabled = isClipboardValid
         
         PopupMenu ctxMenuPersonnel, , dblStartX, dblStartY
         
      'End If
   End If
   
End Sub

Private Function isClipboardValid()
'AS-20140523
   Dim strData As String
   strData = Clipboard.GetText()
   If Left(strData, 10) = "PERSONNELS" Then
      isClipboardValid = True
   End If
End Function

Private Sub copyPersonnelsToClipboard()
'AS-20140523
   Dim strData As String
   strData = "PERSONNELS|"
   
   Dim bookmarkCount As Integer
   Dim i As Integer
   Dim selectedRowIndex As Integer
   Dim adrClone As ADODB.Recordset
   
   Set adrClone = rs_POBList.Clone
   adrClone.Sort = rs_POBList.Sort
   
   bookmarkCount = dbgPOBList.SelBookmarks.Count
   If bookmarkCount = 0 Then Exit Sub
   
   For i = 0 To bookmarkCount - 1
   
      selectedRowIndex = dbgPOBList.SelBookmarks(i)
      
      adrClone.AbsolutePosition = selectedRowIndex
      
      strData = strData & adrClone(0).value & "|"
      
   Next
   
   strData = Left(strData, Len(strData) - 1)
   
   Clipboard.Clear
   Clipboard.SetText strData
   
   MsgBox bookmarkCount & " personnel(s) data copied to clipboard", vbInformation
   
End Sub

Private Sub pastePersonnelsFromClipboard()
'AS-20140523
   On Error GoTo err_handler
   
   If (isClipboardValid) Then
   
      Dim arrPersonnelData() As String
      arrPersonnelData = Split(Clipboard.GetText(), "|")
      
      If (MsgBox("Paste " & UBound(arrPersonnelData) & " personnel(s) data from clipboard?", vbQuestion + vbYesNo) = vbYes) Then
         Dim i As Integer
         Dim strSql As String
         Dim strWhere As String
         Dim adrSource As ADODB.Recordset
         Dim adrTarget As ADODB.Recordset
         
         'generate Where clause for source
         For i = 1 To UBound(arrPersonnelData)
            strWhere = strWhere & "PAuto = '" & arrPersonnelData(i) & "'"
            If i < UBound(arrPersonnelData) Then
               strWhere = strWhere & " or "
            End If
         Next
         
         strSql = "Select * from People where " & strWhere
         
         RWEB_Open
         
         Set adrSource = New ADODB.Recordset
         adrSource.open strSql, cnRweb, adOpenStatic, adLockReadOnly
         
         strSql = "select PAuto,WellID,ContractorID,PositionID,FName,SName,Comments,Date_On,Date_Off,Seq from People where 1=0"
         Set adrTarget = New ADODB.Recordset
         adrTarget.open strSql, cnRweb, adOpenKeyset, adLockBatchOptimistic
         
         Do While Not adrSource.EOF
            adrTarget.AddNew
            
            For i = 0 To adrTarget.Fields.Count - 1
               adrTarget(i) = adrSource(i)
            Next
         
            'reassign new key and hole id
            adrTarget("PAuto") = CreateGUID
            adrTarget("WellID") = Current.Well.ID
         
            adrSource.MoveNext
         Loop
         
         adrTarget.UpdateBatch adAffectAllChapters
         adrTarget.Close
         adrSource.Close
         
         RWEB_Close
         
         
         SetupGridRecordSet
         'setup company and position-translation columns on grid:-
         SetGridColumns
         
      End If
      
      
   End If
   
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".dbgPOBList_RowColChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
   
End Sub

Private Sub mnuCopyPersonnel_Click()
'AS-20140523
   Call copyPersonnelsToClipboard
End Sub

Private Sub mnuPastePersonnel_Click()
'AS-20140523
   Call pastePersonnelsFromClipboard
End Sub

Private Sub dbgPOBList_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
  
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgPOBList.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_POBList.AbsolutePosition = rpos
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".dbgPOBList_RowColChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
 
End Sub


Private Sub dbgPOBList_SelChange(Cancel As Integer)
Dim rpos As Long
  
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgPOBList.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_POBList.AbsolutePosition = rpos
    End If
  
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".dbgPOBList_SelChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub dbgPOBList_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        'Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        'If the next row is BOF or EOF, then stop fetching
        'and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        'Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
        Next j
    
        'Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        'Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
    'Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    'Set the approximate scroll bar position. Only
    'nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then
        ApproximatePosition = NewPosition
    End If
    
    dbgPOBList.ApproxCount = MaxRow
      
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".dbgPOBList_UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
'Function called by tdbgrid UnboundReadDataEx event
Dim index As Long, bm As Variant
    
    On Error GoTo Error_Handler
        
    'Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        rs_POBList.AbsolutePosition = index
        Select Case Col
            Case 0
                GetUserData = rs_POBList.Fields("SName").value
            Case 1
                GetUserData = rs_POBList.Fields("FName").value
            Case 2
                GetUserData = rs_POBList.Fields("ContractorID").value
            Case 3
                GetUserData = rs_POBList.Fields("PositionID").value
            Case 4
                GetUserData = IIf(IsNull(rs_POBList.Fields("Seq").value), "", rs_POBList.Fields("Seq").value)
            Case 5
                GetUserData = Format(rs_POBList.Fields("Date_On").value, "dd-Mmm-yyyy") ' "Short Date")
            Case 6
                GetUserData = Format(rs_POBList.Fields("Date_Off").value, "dd-MMM-yyyy") ' "Short Date")
            Case 7
                GetUserData = rs_POBList.Fields("Comments").value
            Case Else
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
   Resume Next 'exit_function
  
End Function


Private Sub HandleEmptyGrid()
  
    On Error GoTo err_handler
    
    'Handles the "empty grid = show add/edit form"
    'design philosophy
    
    'If (rs_POBList.RecordCount = 0) Then
    If (rs_POBList.RecordCount = 0 And bFirstRun) Then   'AS-20140511
        If bWriteOK And modMain.blnWriteWellMaint Then
            If (MsgBox("There are no Personnel. Add one?", vbYesNo, "No Personnel") = vbYes) Then
                cmdAddNew.SetFocus
                SendKeys "~"
            Else
               'AS-20140509
               'remarked because now we can copy personnels from other well
'                cmdExit.SetFocus
'                SendKeys "~"
            End If
        Else
            MsgBox "There are no Personnel.", vbOKOnly
            cmdExit_Click
        End If
        
        bFirstRun = False  'AS-20140511
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".HandleEmptyGrid"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Public Sub Initialise()
    bSortBy = True
    OptName.value = False
    OptDate.value = True
    UpdatePersonnelList
End Sub


Private Sub SetGridColumns()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem
   
    On Error GoTo err_handler
    
    
   'Lessons Learned Code
   dbgPOBList.Columns(8).Order = 0
   dbgPOBList.Columns(8).Width = 21 * Screen.TwipsPerPixelX
   dbgPOBList.Columns(8).HeadingStyle.ForegroundPicture = dbgPOBList.Styles("Lesson").ForegroundPicture
   dbgPOBList.Columns(8).HeadingStyle.ForegroundPicturePosition = dbgPOBList.Styles("Lesson").ForegroundPicturePosition
   dbgPOBList.Columns(8).HeadingStyle.TransparentForegroundPicture = True
 
   dbgPOBList.Columns(9).Order = 1
   dbgPOBList.Columns(9).Width = 21 * Screen.TwipsPerPixelX
   dbgPOBList.Columns(9).HeadingStyle.ForegroundPicture = dbgPOBList.Styles("Document").ForegroundPicture
   dbgPOBList.Columns(9).HeadingStyle.ForegroundPicturePosition = dbgPOBList.Styles("Document").ForegroundPicturePosition
   dbgPOBList.Columns(9).HeadingStyle.TransparentForegroundPicture = True
  
    sSql = "SELECT ContractorID, ContractorName " _
        & " FROM LU_MasterContractors " _
        & " ORDER BY ContractorName "
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    dbgPOBList.Columns(2).ValueItems.Clear
    dbgPOBList.Columns(2).ValueItems.Translate = True
    dbgPOBList.Columns(3).ValueItems.Clear
    dbgPOBList.Columns(3).ValueItems.Translate = True
    
    Set cItem = New TrueDBGrid80.ValueItem
    
    Do While Not rs.EOF
        cItem.DisplayValue = rs!contractorName
        cItem.value = rs!ContractorID
        dbgPOBList.Columns(2).ValueItems.Add cItem
        rs.MoveNext
    Loop
  
    rs.Close
    
    sSql = "SELECT PositionID, PositionType " _
        & " FROM LU_Positions " _
        & "ORDER BY PositionType"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    Do While Not rs.EOF
        cItem.DisplayValue = rs!PositionType
        cItem.value = rs!PositionID
        dbgPOBList.Columns(3).ValueItems.Add cItem
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetGridColumns"
    Resume exit_sub
    
End Sub


Private Sub UpdatePersonnelList()
Dim sSql As String
  
   On Error GoTo err_handler
    
   'sort the Personnel for this well
    
   If (OptName.value = True) Then
      rs_POBList.Sort = "SName ASC"
   ElseIf (OptDate.value = True) Then
      rs_POBList.Sort = "Date_On ASC"
   ElseIf (OptPosition.value = True) Then
      rs_POBList.Sort = "PositionType,Seq"
   End If
    
   'set up the grid
   MaxRow = rs_POBList.RecordCount
   dbgPOBList.ReBind
   If MaxRow > 0 Then
      dbgPOBList.Bookmark = MakeBookmark(rs_POBList.AbsolutePosition)
   End If
      
exit_sub:
   Exit Sub
      
err_handler:
   ThisModule = Me.Name & ".UpdatePersonnelList"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
    
End Sub


Private Sub SendPersonnelInfo()

    On Error GoTo err_handler
    
    frmPOBListAE.sSName = rs_POBList.Fields("SName").value
    frmPOBListAE.sFName = rs_POBList.Fields("FName").value
    frmPOBListAE.sCompany = rs_POBList.Fields("ContractorID").value
'
'   This will be handled differently when ADO/Access2000 version implemented.
'   Function CheckPosition  will no longer be needed.
    frmPOBListAE.sPosition = rs_POBList.Fields("PositionID").value
    
    frmPOBListAE.dDateOn = IIf(IsNull(rs_POBList.Fields("Date_On").value), Now(), rs_POBList.Fields("Date_On").value)
      
    frmPOBListAE.dDateOff = IIf(IsNull(rs_POBList.Fields("Date_Off").value), Null, rs_POBList.Fields("Date_Off").value)
    frmPOBListAE.mComments = rs_POBList.Fields("Comments").value
    frmPOBListAE.vSeq = IIf(IsNull(rs_POBList.Fields("Seq").value), Null, rs_POBList.Fields("Seq").value)
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".SendPersonnelInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


'Private Function CheckPosition(testpos As Variant) As String
'
' temporary function to be deleted when ADO/Acess2000 version implemented
'
'  Dim Positions(1 To 14) As String, test As String
'  Dim i As Long
'
'  On Error GoTo err_handler
'  ThisModule = Me.Name & ".CheckPosition"
'
'  CheckPosition = "Geologist"
'
'  If IsNull(testpos) Then Exit Function
'
'  test = Trim(testpos)
'
'  Positions(1) = "Geologist"
'  Positions(2) = "Mudlogger"
'  Positions(3) = "Data Engineer"
'  Positions(4) = "MWD/LWD Engineer"
'  Positions(5) = "Wireline Engineer"
'  Positions(6) = "Mud Engineer"
'  Positions(7) = "Sample Catcher"
'  Positions(8) = "Pressure Engineer"
'  Positions(9) = "Wireline Operator"
'  Positions(10) = "Wireline Specialist"
'  Positions(11) = "Core Hand"
'  Positions(12) = "Core Assistant"
'  Positions(13) = "Cementer"
'  Positions(14) = "Geophysicist"
'
'  For i = 1 To 14
'    If test = Positions(i) Then
'      CheckPosition = test
'      Exit For
'    End If
'  Next
'
'exit_sub:
'  Exit Function
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
'
'End Function


Private Sub InitialisePositions()
Dim Positions(1 To 14) As String
Dim i As Long
Dim sSql As String
Dim rs As ADODB.Recordset
  
    On Error GoTo err_handler
    
    sSql = "SELECT PositionID, PositionType From LU_Positions "
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs.ActiveConnection = Nothing
    rs.Properties("Update Criteria") = adCriteriaKey
    RWEB_Close
    
    Positions(1) = "Geologist"
    Positions(2) = "Mudlogger"
    Positions(3) = "Data Engineer"
    Positions(4) = "MWD/LWD Engineer"
    Positions(5) = "Wireline Engineer"
    Positions(6) = "Mud Engineer"
    Positions(7) = "Sample Catcher"
    Positions(8) = "Pressure Engineer"
    Positions(9) = "Wireline Operator"
    Positions(10) = "Wireline Specialist"
    Positions(11) = "Core Hand"
    Positions(12) = "Core Assistant"
    Positions(13) = "Cementer"
    Positions(14) = "Geophysicist"
    
    For i = 1 To 14
        rs.AddNew
        rs!PositionType = Positions(i)
        rs.Update
    Next
    
    RWEB_Open
    Set rs.ActiveConnection = cnRweb
    rs.UpdateBatch
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    rs.Close
    Set rs = Nothing
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialisePositions"
    Resume exit_sub
    
End Sub

Private Sub ReceivePersonnelInfo()
    On Error GoTo err_handler
  
    'Receive the current Personnel information from the Add/Edit screen
    
With frmPOBListAE

    DataChanged = False

    If .txtSurname.DataChanged Then
        rs_POBList.Fields("SName").value = Trim(frmPOBListAE.sSName)
        DataChanged = True
    End If
    If .txtFirstName.DataChanged Then
        rs_POBList.Fields("FName").value = Trim(frmPOBListAE.sFName)
        DataChanged = True
    End If
    If .dbCompany.DataChanged Then
        rs_POBList.Fields("ContractorID").value = frmPOBListAE.sCompany
        DataChanged = True
    End If
    If .dbPosition.DataChanged Then
        rs_POBList.Fields("PositionID").value = Trim(frmPOBListAE.sPosition)
        DataChanged = True
    End If
    If .dtpDateOnRig.DataChanged Then
        rs_POBList.Fields("Date_On").value = frmPOBListAE.dDateOn
        DataChanged = True
    End If
    If .dtpDateOffRig.DataChanged Then
        rs_POBList.Fields("Date_Off").value = frmPOBListAE.dDateOff
        DataChanged = True
    End If
    If .txtComments.DataChanged Then
        rs_POBList.Fields("Comments").value = Trim(frmPOBListAE.mComments)
        DataChanged = True
    End If

    If .txtOrder.DataChanged Then
      If frmPOBListAE.vSeq <> "" Then
        rs_POBList.Fields("Seq").value = frmPOBListAE.vSeq
      Else
        rs_POBList.Fields("Seq").value = Null
      End If
        DataChanged = True
    End If

End With
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".ReceivePersonnelInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
Resume
End Sub


Private Sub Form_Load()
Dim sSql As String

   bFirstRun = True     'AS-20140511

   On Error GoTo Error_Handler
   FontFormControls Me
   
   DataChanged = False
   
   SetupGridRecordSet
       
   'setup company and position-translation columns on grid:-
   SetGridColumns
   
   'setup read-write options
   cmdAddNew.Enabled = bWriteOK And modMain.blnWriteWellMaint
   cmdDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint
   cmdCopyFromAnotherWell.Enabled = bWriteOK And modMain.blnWriteWellMaint 'AS-20140509
   
   'cmdEdit.Enabled = bWriteOK And modMain.blnWriteWellMaint
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      cmdEdit.Caption = "View"
   End If
   cmdEdit.Enabled = True
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
    
exit_sub:
   Exit Sub
    
Error_Handler:
   ThisModule = Me.Name & ".Form_Load"
   LogError Err.Number, Err.Description, ThisModule
   Resume Next 'exit_sub
  
End Sub


Private Sub Form_Resize()
   cmdExit.Top = Me.ScaleHeight - cmdExit.Height - (Screen.TwipsPerPixelY * 6)
   cmdExit.Left = Me.ScaleWidth - cmdExit.Width - (Screen.TwipsPerPixelX * 6)
   
   cmdAddNew.Top = cmdExit.Top
   cmdAddNew.Left = (Screen.TwipsPerPixelX * 6)
   
   cmdEdit.Top = cmdExit.Top
   cmdEdit.Left = cmdAddNew.Left + cmdAddNew.Width + (Screen.TwipsPerPixelX * 8)
   
   cmdDelete.Top = cmdExit.Top
   cmdDelete.Left = cmdEdit.Left + cmdEdit.Width + (Screen.TwipsPerPixelX * 8)
   
   'AS-20140509
   cmdCopyFromAnotherWell.Top = cmdExit.Top
   cmdCopyFromAnotherWell.Left = cmdDelete.Left + cmdDelete.Width + (Screen.TwipsPerPixelX * 16)
   
   cmdDocs.Top = cmdExit.Top
   cmdDocs.Left = cmdExit.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 16)
   
   cmdLessons.Top = cmdExit.Top
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
   
   cmdExportToExcel.Top = cmdExit.Top
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - (Screen.TwipsPerPixelX * 8)
   
   'Sort
   Frame1.Left = (Screen.TwipsPerPixelX * 6)
   Frame1.Width = Me.ScaleWidth - ((Screen.TwipsPerPixelX * 6) * 2)
   Frame1Pic.Width = Frame1.Width - (Frame1Pic.Left * 2)
   
   'Grid
   Frame2.Left = (Screen.TwipsPerPixelX * 6)
   Frame2.Height = cmdAddNew.Top - Frame2.Top - (Screen.TwipsPerPixelX * 8)
   Frame2.Width = Me.ScaleWidth - ((Screen.TwipsPerPixelX * 6) * 2)

   dbgPOBList.Left = (Screen.TwipsPerPixelX * 8)
   dbgPOBList.Width = Frame2.Width - ((Screen.TwipsPerPixelX * 8) * 2)
   dbgPOBList.Height = Frame2.Height - dbgPOBList.Top - (Screen.TwipsPerPixelX * 8)

End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not (rs_POBList Is Nothing) Then
        If rs_POBList.State <> adStateClosed Then
            rs_POBList.Close
        End If
        
        Set rs_POBList = Nothing
    End If
End Sub

Private Sub OptDate_Click()
   bSortBy = True
   UpdatePersonnelList
End Sub


Private Sub OptName_Click()
   bSortBy = True
   UpdatePersonnelList
End Sub


Private Sub OptPosition_Click()
   bSortBy = True
   UpdatePersonnelList
End Sub





'AS-20140428 : Import data from clipboard.
'PDSIPaste tidak support karena:
'1. Property untuk foreign key (FKeyID dan FKeyName) biasanya diisi dgn parent Id (header table)
'2. Dalam 1x import, seluruh data menggunakan foreign key yang sama
'3. Untuk Personnel (table People), tidak ada header table, dan foreign key merupakan
'   reference dari LU_MasterContractor dan LU_Position, dan setiap record memiliki
'   nilai yang berbeda2 untuk kedua table reference tsb
Private Sub PasteFromClipboard()
Dim oPaste As PDSIPaste.StdFunctions

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oPaste = New PDSIPaste.StdFunctions
   
   oPaste.connectionString = cnRweb.connectionString
   oPaste.HoleID = Current.Well.HoleID              '"{674F6A02-6335-45B0-8E86-0B8BD6972811}"
   oPaste.PasteCaption = "Personnel Data"
   oPaste.UnitStr = Cur_DisplayUnit    '"ImperialUnits_Id"
   oPaste.WellID = Current.Well.ID              '"{A7BC1442-49E6-44AC-BB36-34E92E061E3E}"
   
   oPaste.DataTable = "People"
   oPaste.PKeyName = "PAuto"
'   oPaste.FKeyID = WellID
'   oPaste.FKeyName = "ContractorID"
   
   oPaste.InitGlobals

   'Fill data definition
'   [PAuto]
'      ,[WellID]
'      ,[ContractorID]
'      ,[PositionID]
'      ,[FName]
'      ,[SName]
'      ,[Comments]
'      ,[Date_On]
'      ,[Date_Off]
'      ,[Seq]
      
   With oPaste
'      .AddColumnDef "Contractor_Name", "Contractor Name", False, False, True, 75
'      .AddColumnDef "PositionType", "PositionType", False, False, True, 25
      .AddColumnDef "FName", "First Name", False, False, True, 25
      .AddColumnDef "SName", "Surename", False, False, True, 25
      .AddColumnDef "Comments", "Comments", False, False, True, 255
      .AddColumnDef "Date_On", "Date On", False, True, False
      .AddColumnDef "Date_Off", "Date Off", False, True, False
      .AddColumnDef "Seq", "Sequence", False, False, False
   End With

   oPaste.InitFormSize (mdiGeois.Width * 0.9), (mdiGeois.Height * 0.9)

   oPaste.Paste

   SetupGridRecordSet

exit_sub:
   ReleaseObject oPaste
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Screen.MousePointer = vbDefault
   LogError Err.Number, Err.Description, Me.Name & ".PasteFromClipboard()"
   Resume exit_sub
Resume

End Sub
