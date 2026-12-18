VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLoggingRuns 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Logging - Run Summary"
   ClientHeight    =   5835
   ClientLeft      =   1440
   ClientTop       =   3300
   ClientWidth     =   13905
   ControlBox      =   0   'False
   HelpContextID   =   41
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5835
   ScaleWidth      =   13905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   10830
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLRUNS.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   12060
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLRUNS.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   11670
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLRUNS.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   11250
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLRUNS.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame Frame2 
      Caption         =   "Ops Diary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   12330
      TabIndex        =   8
      Top             =   120
      Width           =   1455
      Begin VB.CommandButton btnOpsDiary 
         Caption         =   "Ops &Diary..."
         Height          =   375
         Left            =   180
         TabIndex        =   9
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   12480
      TabIndex        =   7
      Top             =   5340
      Width           =   1095
   End
   Begin VB.CommandButton btnDeleteRun 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   5340
      Width           =   1095
   End
   Begin VB.CommandButton btnEditRun 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Top             =   5340
      Width           =   1095
   End
   Begin VB.CommandButton btnAddRun 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   5340
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Wireline Runs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5085
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12075
      Begin TrueDBGrid80.TDBGrid dbgLoggingRuns 
         DragIcon        =   "WLRUNS.frx":0D9B
         Height          =   4695
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   11805
         _ExtentX        =   20823
         _ExtentY        =   8281
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Run Number"
         Columns(0).DataField=   "Run Number"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Run Date"
         Columns(1).DataField=   "Run Date"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Class"
         Columns(2).DataField=   "WirelineClassDescription"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Sub Class"
         Columns(3).DataField=   "WirelineSubClassDescription"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Tool String"
         Columns(4).DataField=   "Tool String"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Log From Depth (x MDRT)"
         Columns(5).DataField=   "Log From Depth"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Log To Depth (x MDRT)"
         Columns(6).DataField=   "Log To Depth"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Date Time Logger On Bottom"
         Columns(7).DataField=   "Date Time On Bottom"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Max BHT (x)"
         Columns(8).DataField=   "Max BHT"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Max BHT Depth (x TVDRT)"
         Columns(9).DataField=   "Max BHT Depth"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   4
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Use for Horner"
         Columns(10).DataField=   "Use For Horner"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Comments"
         Columns(11).DataField=   "Comments"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   14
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
         Splits(0)._ColumnProps(0)=   "Columns.Count=14"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1508"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1429"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2328"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2249"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=5265"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=5186"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8192"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=1852"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=1773"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=1720"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=1640"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=9"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=2275"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2196"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=10"
         Splits(0)._ColumnProps(49)=   "Column(8).Width=1376"
         Splits(0)._ColumnProps(50)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(8)._WidthInPix=1296"
         Splits(0)._ColumnProps(52)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(54)=   "Column(8).Order=11"
         Splits(0)._ColumnProps(55)=   "Column(9).Width=2037"
         Splits(0)._ColumnProps(56)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(9)._WidthInPix=1958"
         Splits(0)._ColumnProps(58)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(60)=   "Column(9).Order=12"
         Splits(0)._ColumnProps(61)=   "Column(10).Width=1720"
         Splits(0)._ColumnProps(62)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(10)._WidthInPix=1640"
         Splits(0)._ColumnProps(64)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(65)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(66)=   "Column(10).Order=13"
         Splits(0)._ColumnProps(67)=   "Column(11).Width=3519"
         Splits(0)._ColumnProps(68)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(69)=   "Column(11)._WidthInPix=3440"
         Splits(0)._ColumnProps(70)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(71)=   "Column(11)._ColStyle=8192"
         Splits(0)._ColumnProps(72)=   "Column(11).Order=14"
         Splits(0)._ColumnProps(73)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(74)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(75)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(76)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(77)=   "Column(12).AllowSizing=0"
         Splits(0)._ColumnProps(78)=   "Column(12)._ColStyle=139777"
         Splits(0)._ColumnProps(79)=   "Column(12).FetchStyle=1"
         Splits(0)._ColumnProps(80)=   "Column(12).Order=1"
         Splits(0)._ColumnProps(81)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(82)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(83)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(84)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(85)=   "Column(13).AllowSizing=0"
         Splits(0)._ColumnProps(86)=   "Column(13)._ColStyle=139777"
         Splits(0)._ColumnProps(87)=   "Column(13).FetchStyle=1"
         Splits(0)._ColumnProps(88)=   "Column(13).Order=2"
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
         HeadLines       =   3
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
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=105,.parent=2,.namedParent=107"
         _StyleDefs(21)  =   "FilterBarStyle:id=108,.parent=1,.namedParent=110"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=106,.parent=105"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=109,.parent=108"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=58,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=57,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=62,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=18,.parent=37"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=15,.parent=38"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=16,.parent=39"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=17,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=14,.parent=37"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=11,.parent=38"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=12,.parent=39"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=13,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=66,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=70,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=74,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=73,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=94,.parent=37"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=91,.parent=38"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=92,.parent=39"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=93,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=82,.parent=37"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=79,.parent=38"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=80,.parent=39"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=81,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=86,.parent=37"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=38"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=39"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=41"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=90,.parent=37"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=87,.parent=38"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=88,.parent=39"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=89,.parent=41"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=78,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=77,.parent=41"
         _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=98,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=95,.parent=38,.alignment=2"
         _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=96,.parent=39,.alignment=2"
         _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=97,.parent=41"
         _StyleDefs(86)  =   "Splits(0).Columns(13).Style:id=103,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(87)  =   "Splits(0).Columns(13).HeadingStyle:id=100,.parent=38,.alignment=2"
         _StyleDefs(88)  =   "Splits(0).Columns(13).FooterStyle:id=101,.parent=39,.alignment=2"
         _StyleDefs(89)  =   "Splits(0).Columns(13).EditorStyle:id=102,.parent=41"
         _StyleDefs(90)  =   "Named:id=29:Normal"
         _StyleDefs(91)  =   ":id=29,.parent=0,.alignment=2"
         _StyleDefs(92)  =   "Named:id=30:Heading"
         _StyleDefs(93)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(94)  =   ":id=30,.wraptext=-1"
         _StyleDefs(95)  =   "Named:id=31:Footing"
         _StyleDefs(96)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(97)  =   "Named:id=32:Selected"
         _StyleDefs(98)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(99)  =   "Named:id=33:Caption"
         _StyleDefs(100) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(101) =   "Named:id=34:HighlightRow"
         _StyleDefs(102) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(103) =   "Named:id=35:EvenRow"
         _StyleDefs(104) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(105) =   "Named:id=36:OddRow"
         _StyleDefs(106) =   ":id=36,.parent=29"
         _StyleDefs(107) =   "Named:id=99:Lesson"
         _StyleDefs(108) =   ":id=99,.parent=36,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(109) =   "Named:id=104:Document"
         _StyleDefs(110) =   ":id=104,.parent=99,.fgbmp=2"
         _StyleDefs(111) =   "Named:id=107:RecordSelector"
         _StyleDefs(112) =   ":id=107,.parent=30"
         _StyleDefs(113) =   "Named:id=110:FilterBar"
         _StyleDefs(114) =   ":id=110,.parent=29"
         _StyleDefs(115) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(116) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(117) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(118) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(119) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(120) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(121) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(122) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(123) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(124) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(125) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(126) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(127) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(128) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(129) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(130) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(131) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(132) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(133) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(134) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(135) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(136) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(137) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(138) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(139) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(140) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(141) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(142) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(143) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(144) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
End
Attribute VB_Name = "frmLoggingRuns"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 41
Option Explicit

Public Retval As Integer
Public lSuite As String
Public lLogSuite As Long
Public lRunSeq As String
Private rs_LoggingRuns As ADODB.Recordset
Private DataChanged As Boolean

'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim fNames() As Variant
Dim fCols() As Variant
Dim fEdit() As Variant
Dim fmt() As Variant

Dim dragFromBM As Variant
Dim overCol As Integer
Dim overRow As Long
Private rs_clone As ADODB.Recordset

'Dim oldLogSuiteCount As Integer

Private Sub refreshWellSketch()

   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetLoggingData
         
         oldMaxDepth = .MaxY
         .DetermineDepthScale
         newMaxDepth = .MaxY
         
         If oldMaxDepth = newMaxDepth Then
            .DrawLoggingSuites .picSketch
         Else
            .DrawSketch .picSketch
         End If
         
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   
End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim X As Variant
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
       Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
      If rs_LoggingRuns.State <> adStateOpen Then
         GetUserData = Null
         GoTo exit_function
      End If
        
      If rs_LoggingRuns.AbsolutePosition <> index Then
         rs_LoggingRuns.AbsolutePosition = index
      End If
    
        Select Case Col
            Case 0: GetUserData = rs_LoggingRuns!Run_Number
            Case 1: GetUserData = Format(rs_LoggingRuns!Run_Date, "dd-Mmm-yyyy")
            Case 2: GetUserData = rs_LoggingRuns!WirelineClassDescription
            Case 3: GetUserData = rs_LoggingRuns!WirelineSubClassDescription
            
            'Case 2: GetUserData = rs_LoggingRuns!Tool_String
            Case 4: GetUserData = rs_LoggingRuns!Tool_String
            
            
            
'            Case 3, 4, 6, 7
'              Set fld = rs_LoggingRuns.fields(Getfld(Col))
'              X = cu.getX(stbl, fld.Name, fld.value)
'              GetUserData = Format(X, Getfmt(Col))
              
            Case 5, 6, 8, 9
              Set fld = rs_LoggingRuns.Fields(Getfld(Col))
              X = cu.getX(stbl, fld.Name, fld.Value)
              GetUserData = Format(X, Getfmt(Col))
              
         '  Case 3: GetUserData = rs_LoggingRuns!Log_From_Depth
         '  Case 4: GetUserData = rs_LoggingRuns!Log_To_Depth
            
            'Case 5: GetUserData = Format(rs_LoggingRuns!Date_Time_On_Bottom, "dd-Mmm-yyyy HH:nn")
            Case 7: GetUserData = Format(rs_LoggingRuns!Date_Time_On_Bottom, "dd-Mmm-yyyy HH:nn")
         
         
         '  Case 6: GetUserData = rs_LoggingRuns!Max_BHT
         '  Case 7: GetUserData = rs_LoggingRuns![MaxBHTDepth]
            
'            Case 8: GetUserData = rs_LoggingRuns![useforhorner]
'            Case 9: GetUserData = rs_LoggingRuns![Comments]
            Case 10: GetUserData = rs_LoggingRuns![useforhorner]
            Case 11: GetUserData = rs_LoggingRuns![Comments]
            
            
            Case Else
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
      If Err.Number = -2147217885 Then
         'Ignore deleted row
         GetUserData = Null
      Else
         LogError Err.Number, Err.Description, Me.Name & ".GetUserDdata"
      End If
   End If
   Resume exit_function
  
End Function
Private Function Getfld(icol As Integer) As String
  
  Dim i As Integer
   
  Getfld = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfld = fNames(i)
      Exit Function
    End If
  Next
  
   
End Function

Private Function Getfmt(icol As Integer) As String
  Dim i As Integer
   
  Getfmt = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfmt = fmt(i)
      Exit Function
    End If
  Next
  
End Function

Private Sub SendCaptionInfo()
  Dim sCap As String
  Dim lbl As String
  Dim i As Integer
    
  On Error GoTo err_handler
    
' Send the current caption information to the Add/Edit screen
  With frmLoggingRunsAE
    For i = LBound(fEdit) To UBound(fEdit)
      Set fld = rs_LoggingRuns.Fields(fNames(i))
      lbl = "lbl" & fEdit(i)
      sCap = .Controls(lbl).Caption
      .Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    Next
    
    .sWirelineClassId = ""
    .sWirelineSubClassId = ""
  End With

   
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume exit_sub
  
End Sub
Private Sub btnAddRun_Click()
Dim lSeq As Long

'   Dim iNewSequence As Long
'   Dim dummy As adodb.Recordset
'   Dim sSQL As String
    
   On Error GoTo err_handler
    
    Load frmLoggingRunsAE
    frmLoggingRunsAE.InitialiseAdd
    frmLoggingRunsAE.loadComboDefault
    lCurrentLoggingSuite = frmLoggingSuite.lSuite
    SendCaptionInfo
    frmLoggingRunsAE.Show vbModal
    If frmLoggingRunsAE.Retval = ok Then
      lSeq = 1
      On Error Resume Next
      Err.Clear
      rs_LoggingRuns.MoveLast
      If Err.Number = 0 Then
         If Not IsNull(rs_LoggingRuns.Fields("Seq").Value) Then
            lSeq = rs_LoggingRuns.Fields("Seq").Value + 1
         End If
      End If
      On Error GoTo err_handler
      
      rs_LoggingRuns.AddNew
      ReceiveLoggingRunInfo
      rs_LoggingRuns.Fields("WRAuto").Value = CreateGUID
      rs_LoggingRuns.Fields("WHAuto").Value = lCurrentLoggingSuite
      rs_LoggingRuns.Fields("Seq").Value = lSeq
      rs_LoggingRuns.Update
      DataChanged = True
      DoUpdateBatch
      MaxRow = rs_LoggingRuns.RecordCount
      dbgLoggingRuns.ReBind
      rs_LoggingRuns.MoveLast
      dbgLoggingRuns.Bookmark = MakeBookmark(rs_LoggingRuns.AbsolutePosition)
    End If
    
    Unload frmLoggingRunsAE
    btnDeleteRun.Enabled = bWriteOK And modMain.blnWriteLogging And MaxRow > 0
    
    SetupGridRecordSet lRunSeq
    dbgLoggingRuns.Refresh
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAddRun_Click"
  Resume exit_sub
  
End Sub


Private Sub btnDeleteRun_Click()

' This procedure deletes all the operations and mud records associated with this run
' It also deletes the run itself.
    
   Dim bm_next As Variant
   Dim rpos As Long
   Dim bInTrans As Boolean
   Dim lErr As Long
   Dim sErr As String

   On Error GoTo err_handler

   'YFC 20260702 == Valid Delete Run Wireline
   If Not IsValidDeleteRun(rs_LoggingRuns.Fields("WRAuto").Value) Then
        MsgBox ("Cannot delete because there is pressure data recorded for this Run.")
        Exit Sub
   End If

   rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        If (MsgBox("Delete Logging Run?", vbYesNo + vbExclamation, "Confirm Logging Run Delete?") = vbYes) Then
            If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, _
                "Delete Logging Run") = vbYes) Then
                               
                rs_LoggingRuns.AbsolutePosition = rpos
                Screen.MousePointer = vbHourglass
                ShowStatus ("Deleting Logging Run record...")
           
               If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
                   RWEB_Open
                   Set rs_LoggingRuns.ActiveConnection = cnRweb
                  
                   cnRweb.BeginTrans
                   bInTrans = True
                   
                   NavDeleteForeignKey "Wireline_Run_Table", rs_LoggingRuns.Fields("WRAuto").Value, 0, False, False
                  
                   cnRweb.CommitTrans
                   bInTrans = False
                   
                   Set rs_LoggingRuns.ActiveConnection = Nothing
                   RWEB_Close
               End If
               
                rs_LoggingRuns.Delete
                DataChanged = True
                DoUpdateBatch
               
                MaxRow = rs_LoggingRuns.RecordCount
                btnDeleteRun.Enabled = bWriteOK And modMain.blnWriteLogging And MaxRow > 0
                'dbgLoggingRuns.Rebind
                
                SetupGridRecordSet
                
                Screen.MousePointer = vbDefault
                ShowStatus ("")
                If rs_LoggingRuns.RecordCount > 0 Then
                  If MaxRow < rpos Then
                    rs_LoggingRuns.MoveLast
                    dbgLoggingRuns.Bookmark = MakeBookmark(rs_LoggingRuns.AbsolutePosition)
                  Else
                    dbgLoggingRuns.ApproxCount = MaxRow
                  End If
                Else
                    HandleEmptyGrid
                End If
            End If
        End If
  End If
       

exit_sub:
    Set rs_LoggingRuns.ActiveConnection = Nothing
    RWEB_Close
    Screen.MousePointer = vbDefault
    ShowStatus ("")
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    If bInTrans = True Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    LogError lErr, sErr, Me.Name & ".btnDeleteRun_Click"
    Resume exit_sub

End Sub


Private Sub btnEditRun_Click()
    Dim rpos As Long
    Dim bm As Variant
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_LoggingRuns.AbsolutePosition = rpos
      ' Passes the field values for the current record to CasingAddEdit form
      ' Load frmCoreAddEdit
        Load frmLoggingRunsAE
        SendCaptionInfo
        SendLoggingRunInfo
        frmLoggingRunsAE.InitialiseEdit
        frmLoggingRunsAE.loadComboDefault
        frmLoggingRunsAE.Show vbModal
        
        If frmLoggingRunsAE.Retval = ok Then
        ' The return values have been validated, update the database
        ' rs_LoggingRuns.Edit
          ReceiveLoggingRunInfo
          If DataChanged Then
            rs_LoggingRuns.Update
            DataChanged = True
            DoUpdateBatch
            bm = rs_LoggingRuns.Bookmark
            dbgLoggingRuns.ReBind
          ' rs_LoggingRuns.Bookmark = rs_LoggingRuns.LastModified
            rs_LoggingRuns.Bookmark = bm
            dbgLoggingRuns.Bookmark = MakeBookmark(rs_LoggingRuns.AbsolutePosition)
          End If
        End If
        
        Unload frmLoggingRunsAE
        
        SetupGridRecordSet lRunSeq
        dbgLoggingRuns.Refresh
    End If
    
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnEditRun_Click"
  Resume exit_sub
  
End Sub

Private Sub btnOK_Click()
   
  DoUpdateBatch
  Unload Me

End Sub

Private Sub DoUpdateBatch()

    On Error GoTo err_handler
  
    If DataChanged Then
        RWEB_Open
        Set rs_LoggingRuns.ActiveConnection = cnRweb
        rs_LoggingRuns.UpdateBatch
        
      Set rs_clone = rs_LoggingRuns
        
        Set rs_LoggingRuns.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
    
      refreshWellSketch
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetLoggingData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
    End If

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoUpdateBatch"
    Resume exit_sub
    
End Sub


Private Sub SendLoggingRunInfo()
Dim i As Integer
Dim X As Variant
Dim lbl As String

On Error GoTo err_handler

' Send the current Logging Run information to the Add/Edit screen
   
  frmLoggingRunsAE.sWirelineClassId = ""
  frmLoggingRunsAE.sWirelineSubClassId = ""
        
  If Not IsNull(rs_LoggingRuns!WirelineClassId) Then
      frmLoggingRunsAE.sWirelineClassId = rs_LoggingRuns!WirelineClassId
  End If
        
  If Not IsNull(rs_LoggingRuns!WirelineSubClassId) Then
      frmLoggingRunsAE.sWirelineSubClassId = rs_LoggingRuns!WirelineSubClassId
  End If
          
' UOM conversions
  For i = LBound(fEdit) To UBound(fEdit)
    Set fld = rs_LoggingRuns.Fields(fNames(i))
    lbl = "txt" & fEdit(i)
    X = cu.getX(stbl, fld.Name, fld.Value)
    frmLoggingRunsAE.Controls(lbl).Text = Format(X, fmt(i))
  Next
    
  frmLoggingRunsAE.lRunNumber = rs_LoggingRuns!Run_Number
  frmLoggingRunsAE.dRunDate = rs_LoggingRuns!Run_Date
  frmLoggingRunsAE.dTimeLgrOnBottom = rs_LoggingRuns!Date_Time_On_Bottom
  frmLoggingRunsAE.dbMudSelect.Columns(0).Value = rs_LoggingRuns!WMAuto
  frmLoggingRunsAE.sComments = rs_LoggingRuns![Comments]
  frmLoggingRunsAE.sUseforhorner = IIf(rs_LoggingRuns![useforhorner] = 0, False, True)
  frmLoggingRunsAE.sToolString = rs_LoggingRuns!Tool_String
  
' frmLoggingRunsAE.fMaxBHT = rs_LoggingRuns!Max_BHT
' frmLoggingRunsAE.fMaxBHTDepth = rs_LoggingRuns![MaxBHTDepth]
' frmLoggingRunsAE.fLogFromDepth = rs_LoggingRuns!Log_From_Depth
' frmLoggingRunsAE.fLogToDepth = rs_LoggingRuns!Log_To_Depth
' frmLoggingRunsAE.fRepeatFromDepth = rs_LoggingRuns!Repeat_From_Depth
' frmLoggingRunsAE.fRepeatToDepth = rs_LoggingRuns!Repeat_to_Depth
  
    

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendLoggingRunInfo"
  Resume Next 'exit_sub
          

End Sub

Private Sub HandleEmptyGrid()
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
    
    
   On Error GoTo err_handler
    
   If rs_LoggingRuns.State <> adStateOpen Then
      GoTo exit_sub
   End If
    
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
      
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_LoggingRuns.RecordCount = 0) And _
            (frmLoggingRuns.Visible) Then
        If bWriteOK And modMain.blnWriteLogging Then
          ' We'll prompt the user
            If (MsgBox("There is no Logging Run. Add Logging Run?", vbYesNo, "No Logging Suite") = vbYes) Then
                btnAddRun.SetFocus
                SendKeys "~"
            Else
              ' Unload Me
                btnOK.SetFocus
                SendKeys "~"
            End If
       Else
         MsgBox "There are no logging runs.", vbOKOnly
         btnOK_Click
       End If
    End If
    
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
   Resume exit_sub
   Resume
End Sub

Private Sub btnOpsDiary_Click()
    On Error GoTo err_handler
    
    Dim dDate As Date
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    
    DoUpdateBatch  'update pending changes
    
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    lRunSeq = rs_LoggingRuns![WRAuto]
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Operations for  " & Trim(Current.Well.Name) & "...")
    Load frmWLOps
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmWLOps.Show vbModal
    ShowStatus ("")
    MaxRow = savemaxrow
    MaxCol = savemaxcol
    
    Screen.MousePointer = vbHourglass
    DoEvents
        
    SetupGridRecordSet lRunSeq
    
  
exit_sub:
   ReleaseObject frmWLOps
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnOpsDiary_Click"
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
'   frm.LinkModule = Logging
   Discussions Logging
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

    rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_LoggingRuns.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_LoggingRuns.Fields("WRAuto").Value
        frm.SourceTableName = "Wireline_Run_Table"

        frm.SourceTitle = "Logging Run"
        frm.SourceItem = rs_LoggingRuns.Fields("Run_Number").Value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_LoggingRuns.Fields("WRAuto").Value
    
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
   
   sExportFileName = "Logging_Runs"
   Call ConvertGridToExcel(Me, dbgLoggingRuns, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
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

    rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_LoggingRuns.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_LoggingRuns.Fields("WRAuto").Value
        frm.SourceTableName = "Wireline_Run_Table"

        frm.SourceTitle = "Logging Run"
        frm.SourceItem = rs_LoggingRuns.Fields("Run_Number").Value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_LoggingRuns.Fields("WRAuto").Value
    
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

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
   sSql = "SELECT Run_Number, WMAuto, Run_Date, Wireline_Run_Table.WirelineRunClassId as WirelineClassId, Wireline_Run_Table.WirelineRunSubClassId as WirelineSubClassId, WirelineClassDescription, WirelineSubClassDescription, Date_Time_On_Bottom, Max_BHT, MaxBHTDepth, Tool_String, " _
    & " Log_From_Depth, Log_To_Depth, Repeat_From_Depth, Repeat_to_Depth, Comments, Useforhorner, " _
    & " WHAuto, WRAuto, L.LLSourceID, D.SourceID, Seq " _
    & " FROM (Wireline_Run_Table " _
    & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Run_Table.WRAuto = L.LLSourceId) " _
    & " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Run_Table.WRAuto = D.SourceId " _
    & " Left Join LU_WirelineClass X on X.WirelineClassId = Wireline_Run_Table.WirelineRunClassId " _
    & " Left Join LU_WirelineSubClass Y on Y.WirelineClassId = Wireline_Run_Table.WirelineRunClassId And Y.WirelineSubClassId = Wireline_Run_Table.WirelineRunSubClassId " _
    & " WHERE WHAuto = " & SqlChar(lCurrentLoggingSuite) _
    & " ORDER BY Seq,Run_Number "
    'Date_Time_On_Bottom " 'Run_Date " 'Run_Number"

    Set rs_LoggingRuns = Nothing
    Set rs_LoggingRuns = New ADODB.Recordset
    rs_LoggingRuns.CursorLocation = adUseClient
    RWEB_Open
    rs_LoggingRuns.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_LoggingRuns.Properties.Item("Unique Table") = "Wireline_Run_Table"
    rs_LoggingRuns.Properties.Item("Update Criteria") = adCriteriaKey
    Set rs_LoggingRuns.ActiveConnection = Nothing
    RWEB_Close
  
    ' Populate grid recordset clone
    Set rs_clone = Nothing
    Set rs_clone = New ADODB.Recordset
    Set rs_clone = rs_LoggingRuns.Clone
  
    MaxRow = rs_LoggingRuns.RecordCount
    'MaxCol = 12
    MaxCol = 14
    dbgLoggingRuns.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_LoggingRuns.MoveFirst
            rs_LoggingRuns.Find "WRAuto = " & SqlChar(RecordId)
            If rs_LoggingRuns.EOF Then rs_LoggingRuns.MoveLast
        Else
            rs_LoggingRuns.MoveLast
        End If
        dbgLoggingRuns.Bookmark = MakeBookmark(rs_LoggingRuns.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
End Sub

Private Sub dbgLoggingRuns_DblClick()
    If dbgLoggingRuns.Bookmark = 0 Then Exit Sub
    Select Case dbgLoggingRuns.Col
'        Case 10
'            cmdLessons_Click
'        Case 11
'            cmdDocs_Click
            
        Case 12
            cmdLessons_Click
        Case 13
            cmdDocs_Click
            
        Case Else
            Exit Sub
    End Select
End Sub


Private Sub dbgLoggingRuns_DragCell(ByVal SplitIndex As Integer, RowBookmark As Variant, ByVal ColIndex As Integer)

' save bookmark of row being dragged from
  dragFromBM = RowBookmark


' Set up drag operation
  dbgLoggingRuns.Drag vbBeginDrag

End Sub


Private Sub dbgLoggingRuns_DragDrop(Source As Control, X As Single, Y As Single)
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
   
   If overRow < 0 Then overRow = dbgLoggingRuns.VisibleRows - 1
   If overRow >= 0 And dragFromBM >= 0 Then
       
'    get new sequence
     bmFrom = dragFromBM
     bmTo = dbgLoggingRuns.RowBookmark(overRow)
     If bmFrom = bmTo Then Exit Sub   'nothing changed
        
     MovingDown = val(bmFrom) < val(bmTo)
     
     If MovingDown Then
       rs_LoggingRuns.AbsolutePosition = bmTo
       iNewSequence = rs_LoggingRuns!Seq
       rs_LoggingRuns.AbsolutePosition = bmFrom
        
'      renumber remaining sequences
       For i = val(bmFrom) To val(bmTo)
         If i = val(bmFrom) Then
           rs_LoggingRuns!Seq = iNewSequence
         Else
           rs_LoggingRuns!Seq = rs_LoggingRuns!Seq - 1
         End If
         rs_LoggingRuns.Update
         rs_LoggingRuns.MoveNext
       Next
     
     Else  'moving up
       rs_LoggingRuns.AbsolutePosition = bmTo
       iNewSequence = rs_LoggingRuns!Seq
      
       For i = val(bmTo) To val(bmFrom)
         If i = val(bmFrom) Then
           rs_LoggingRuns!Seq = iNewSequence
         Else
           rs_LoggingRuns!Seq = rs_LoggingRuns!Seq + 1
         End If
         rs_LoggingRuns.Update
         rs_LoggingRuns.MoveNext
       Next
     End If
     
     RWEB_Open
     Set rs_LoggingRuns.ActiveConnection = cnRweb
     rs_LoggingRuns.UpdateBatch
     rs_LoggingRuns.Close
     rs_LoggingRuns.open
     Set rs_clone = rs_LoggingRuns
     Set rs_LoggingRuns.ActiveConnection = Nothing
     RWEB_Close
     DataChanged = False
     
     MaxRow = rs_LoggingRuns.RecordCount
     dbgLoggingRuns.ReBind
     rs_LoggingRuns.MoveFirst
     rs_LoggingRuns.Find "[Seq]=" & iNewSequence
     
     If Not rs_LoggingRuns.EOF Then
       dbgLoggingRuns.Bookmark = MakeBookmark(rs_LoggingRuns.AbsolutePosition)
     End If
   End If
   
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingRuns_DragDrop"
  Resume Next 'exit_sub
  
End Sub


Private Sub dbgLoggingRuns_DragOver(Source As Control, X As Single, Y As Single, State As Integer)

  On Error GoTo err_handler
  
  
  Select Case State

    Case vbEnter
        
    Case vbLeave
       
    Case vbOver
        overCol = dbgLoggingRuns.ColContaining(X)
        overRow = dbgLoggingRuns.RowContaining(Y)
        If overCol >= 0 Then dbgLoggingRuns.Col = overCol
        If overRow >= 0 Then dbgLoggingRuns.row = overRow
        If overRow = 0 Then dbgLoggingRuns.Scroll 0, -1
        If overRow < 0 Then dbgLoggingRuns.Scroll 0, 1
        
    
  End Select

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingRuns_DragOver"
  Resume exit_sub
  

End Sub


Private Sub dbgLoggingRuns_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    Dim tmpstyle As TrueDBGrid80.StyleDisp
    
   rpos = IndexFromBookmark(Bookmark, 0)
    
   If rs_LoggingRuns.State <> adStateOpen Then
      GoTo exit_sub
   End If
    
    If rpos >= abs_Start Then
        rs_LoggingRuns.AbsolutePosition = rpos
        
        If Col = 10 Then
            If Not IsNull(rs_LoggingRuns.Fields("LLSourceID").Value) Then
                CellStyle.ForegroundPicture = dbgLoggingRuns.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgLoggingRuns.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 11 Then
            If Not IsNull(rs_LoggingRuns.Fields("SourceID").Value) Then
                 CellStyle.ForegroundPicture = dbgLoggingRuns.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgLoggingRuns.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        
exit_sub:
    Set tmpstyle = Nothing
End Sub

Private Sub dbgLoggingRuns_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_LoggingRuns.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingRuns_RowColChange"
  Resume exit_sub
  
End Sub


Private Sub dbgLoggingRuns_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_LoggingRuns.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingRuns_SelChange"
  Resume exit_sub
  
End Sub

Private Sub dbgLoggingRuns_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
      dbgLoggingRuns.ApproxCount = MaxRow
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingRuns_UnboundReadDataEx"
    Resume exit_sub

End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub

Private Sub ReceiveLoggingRunInfo()
Dim X As Variant
Dim i As Integer
Dim lbl As String
   
On Error GoTo err_handler

With rs_LoggingRuns

  DataChanged = False

' UOM conversions
  For i = LBound(fEdit) To UBound(fEdit)
    lbl = "txt" & fEdit(i)
    If frmLoggingRunsAE.Controls(lbl).DataChanged Then
      Set fld = rs_LoggingRuns.Fields(fNames(i))
      X = frmLoggingRunsAE.Controls(lbl).Text
      .Fields(fNames(i)).Value = cu.storeY(stbl, fld.Name, X)
      DataChanged = True
    End If
  Next
  
  If frmLoggingRunsAE.txtRunNumber.DataChanged Then
    !Run_Number = frmLoggingRunsAE.lRunNumber
    DataChanged = True
  End If
  
  If Not IsNull(frmLoggingRunsAE.dbMudSelect.Columns(0).Value) _
    And Not IsNull(!WMAuto) _
  Then
    If !WMAuto <> frmLoggingRunsAE.dbMudSelect.Columns(0).Value Then
      !WMAuto = frmLoggingRunsAE.dbMudSelect.Columns(0).Value
      DataChanged = True
    End If
  Else
    !WMAuto = frmLoggingRunsAE.dbMudSelect.Columns(0).Value
    DataChanged = True
  End If
  
  If frmLoggingRunsAE.dtpRunDate.DataChanged Then
    !Run_Date = frmLoggingRunsAE.dRunDate
    DataChanged = True
  End If
  
   If frmLoggingRunsAE.dtpTimeLgrOnBottom.DataChanged Then
      If Not IsNull(frmLoggingRunsAE.dtpTimeLgrOnBottom.Value) Then
         .Fields("Date_Time_On_Bottom").Value = Format(frmLoggingRunsAE.dtpTimeLgrOnBottom.Value, "dd-Mmm-yyyy HH:mm")
      Else
         .Fields("Date_Time_On_Bottom").Value = Null
      End If
    DataChanged = True
  End If
  
  If frmLoggingRunsAE.txtToolString.DataChanged Then
    !Tool_String = frmLoggingRunsAE.sToolString
    DataChanged = True
  End If
  
  If frmLoggingRunsAE.txtComments.DataChanged Then
    ![Comments] = frmLoggingRunsAE.sComments
    DataChanged = True
  End If
  
  If IsNull(![useforhorner]) Then
    ![useforhorner] = frmLoggingRunsAE.chkUseforhorner.Value
    DataChanged = True
  Else
    If ![useforhorner] And frmLoggingRunsAE.chkUseforhorner.Value = vbUnchecked Then
      ![useforhorner] = frmLoggingRunsAE.chkUseforhorner.Value
      DataChanged = True
    ElseIf Not ![useforhorner] And frmLoggingRunsAE.chkUseforhorner.Value = vbChecked Then
      ![useforhorner] = frmLoggingRunsAE.chkUseforhorner.Value
      DataChanged = True
    End If
  End If
  
  
  If frmLoggingRunsAE.dbWirelineClass.Columns(0).DataChanged Then
    !WirelineClassId = frmLoggingRunsAE.dbWirelineClass.Columns(0).Value
    DataChanged = True
  End If
  
  If frmLoggingRunsAE.dbWirelineSubClass.Columns(0).DataChanged Then
    !WirelineSubClassId = frmLoggingRunsAE.dbWirelineSubClass.Columns(0).Value
    DataChanged = True
  End If
  
 ' !Max_BHT = IIf(Len(frmLoggingRunsAE.fMaxBHT) = 0, Null, frmLoggingRunsAE.fMaxBHT)
 ' ![MaxBHTDepth] = IIf(Len(frmLoggingRunsAE.fMaxBHTDepth) = 0, Null, frmLoggingRunsAE.fMaxBHTDepth)
 ' !Log_From_Depth = IIf(Len(frmLoggingRunsAE.fLogFromDepth) = 0, Null, frmLoggingRunsAE.fLogFromDepth)
 ' !Log_To_Depth = IIf(Len(frmLoggingRunsAE.fLogToDepth) = 0, Null, frmLoggingRunsAE.fLogToDepth)
 ' !Repeat_From_Depth = IIf(Len(frmLoggingRunsAE.fRepeatFromDepth) = 0, Null, frmLoggingRunsAE.fRepeatFromDepth)
 ' !Repeat_to_Depth = IIf(Len(frmLoggingRunsAE.fRepeatToDepth) = 0, Null, frmLoggingRunsAE.fRepeatToDepth)
  
End With

      
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ReceiveLoggingRunInfo"
  Resume Next 'exit_sub

End Sub





Private Sub Form_Load()
On Error GoTo err_handler
    
  Dim sSql As String
  Dim sCap As String
  Dim i As Integer
    
   FontFormControls Me
   
  
' set units conversion object
  Set cu = frmLoggingSuite.cu
  stbl = "Wireline_Run_Table"

' UOM Conversion arrays:-
  fNames = Array("Max_BHT", "MaxBHTDepth", "Log_From_Depth", _
    "Log_To_Depth", "Repeat_From_Depth", "Repeat_to_Depth")
  
'  fCols = Array(6, 7, 3, 4)    '..grid column fields
   fCols = Array(8, 9, 5, 6)    '..grid column fields
  fEdit = Array("MaxBHT", "MaxBHTDepth", "LogFromDepth", _
    "LogToDepth", "RepeatFromDepth", "RepeatToDepth")        '..edit form fields
                                                            
  fmt = Array("0.00", "0.00", "0.00", "0.00", "0.00", "0.00") '..format decimals


  lCurrentLoggingSuite = frmLoggingSuite.lSuite
  DataChanged = False
  
  SetupGridRecordSet
  
'    'Lessons Learnt Code
'    dbgLoggingRuns.Columns(10).Width = 21 * Screen.TwipsPerPixelX
'    dbgLoggingRuns.Columns(10).HeadingStyle.ForegroundPicture = dbgLoggingRuns.Styles("Lesson").ForegroundPicture
'    dbgLoggingRuns.Columns(10).HeadingStyle.ForegroundPicturePosition = dbgLoggingRuns.Styles("Lesson").ForegroundPicturePosition
'    dbgLoggingRuns.Columns(10).HeadingStyle.TransparentForegroundPicture = True
'
'    dbgLoggingRuns.Columns(11).Width = 21 * Screen.TwipsPerPixelX
'    dbgLoggingRuns.Columns(11).HeadingStyle.ForegroundPicture = dbgLoggingRuns.Styles("Document").ForegroundPicture
'    dbgLoggingRuns.Columns(11).HeadingStyle.ForegroundPicturePosition = dbgLoggingRuns.Styles("Document").ForegroundPicturePosition
'    dbgLoggingRuns.Columns(11).HeadingStyle.TransparentForegroundPicture = True

   dbgLoggingRuns.Columns(2).Alignment = dbgLeft
   dbgLoggingRuns.Columns(3).Alignment = dbgLeft
  
    'Lessons Learnt Code
    dbgLoggingRuns.Columns(12).Width = 21 * Screen.TwipsPerPixelX
    dbgLoggingRuns.Columns(12).HeadingStyle.ForegroundPicture = dbgLoggingRuns.Styles("Lesson").ForegroundPicture
    dbgLoggingRuns.Columns(12).HeadingStyle.ForegroundPicturePosition = dbgLoggingRuns.Styles("Lesson").ForegroundPicturePosition
    dbgLoggingRuns.Columns(12).HeadingStyle.TransparentForegroundPicture = True

    dbgLoggingRuns.Columns(13).Width = 21 * Screen.TwipsPerPixelX
    dbgLoggingRuns.Columns(13).HeadingStyle.ForegroundPicture = dbgLoggingRuns.Styles("Document").ForegroundPicture
    dbgLoggingRuns.Columns(13).HeadingStyle.ForegroundPicturePosition = dbgLoggingRuns.Styles("Document").ForegroundPicturePosition
    dbgLoggingRuns.Columns(13).HeadingStyle.TransparentForegroundPicture = True

'
' set units labels on grid-column headings
'
Dim sCapTxt As String
  For i = LBound(fCols) To UBound(fCols)
    Set fld = rs_LoggingRuns.Fields(fNames(i))
    sCap = dbgLoggingRuns.Columns(fCols(i)).Caption
    
    sCapTxt = Mid(sCap, 1, InStr(sCap, "(x") - 1)
    If Asc(Right$(sCapTxt, 1)) = 32 Then
      sCapTxt = Mid$(sCapTxt, 1, (Len(sCapTxt) - 1)) & vbCr & "("
    End If
    'dbgLoggingRuns.Columns(fCols(I)).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgLoggingRuns.Columns(fCols(i)).Caption = sCapTxt & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
    
   btnAddRun.Enabled = bWriteOK And modMain.blnWriteLogging
   btnDeleteRun.Enabled = bWriteOK And modMain.blnWriteLogging And MaxRow > 0
   If (Not bWriteOK) Or (Not modMain.blnWriteLogging) Then
      btnEditRun.Caption = "&View..."
   End If
   btnEditRun.Enabled = True 'bWriteOK And modMain.blnWriteLogging     'Allow for View access
    
  'xCentre Me
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub


Private Sub Form_Resize()
   Frame2.Left = Me.ScaleWidth - Frame2.Width - (Screen.TwipsPerPixelX * 6)
   Frame1.Width = Frame2.Left - Frame1.Left - (Screen.TwipsPerPixelX * 8)
   dbgLoggingRuns.Width = Frame1.Width - dbgLoggingRuns.Left - (Screen.TwipsPerPixelX * 8)
   
   btnAddRun.Left = Frame1.Left
   btnEditRun.Left = btnAddRun.Left + btnAddRun.Width + (Screen.TwipsPerPixelX * 8)
   btnDeleteRun.Left = btnEditRun.Left + btnEditRun.Width + (Screen.TwipsPerPixelX * 8)
   
   btnOK.Left = Frame2.Left + btnOpsDiary.Left
   
   cmdDiscuss.Left = Frame1.Left + Frame1.Width - cmdDiscuss.Width
   cmdDocs.Left = cmdDiscuss.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - (Screen.TwipsPerPixelX * 8)

End Sub


Private Sub Form_Unload(Cancel As Integer)
' db.Close
' Set db = Nothing
 'rs_CoreHeader.Close
  
  On Error Resume Next
  If Not rs_LoggingRuns Is Nothing Then
    Set rs_LoggingRuns = Nothing
  End If
  
  Unload frmLoggingRuns

  refreshWellSketch
  
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetLoggingData
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

End Sub
