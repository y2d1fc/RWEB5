VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmCoreHeader 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Coring"
   ClientHeight    =   6870
   ClientLeft      =   585
   ClientTop       =   2745
   ClientWidth     =   13770
   ControlBox      =   0   'False
   HelpContextID   =   6
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6870
   ScaleWidth      =   13770
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   6375
      MaskColor       =   &H00FF00FF&
      Picture         =   "COREHEAD.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   2760
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   7800
      MaskColor       =   &H00FF00FF&
      Picture         =   "COREHEAD.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2760
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Pre&view"
      Height          =   375
      Left            =   8400
      TabIndex        =   12
      Top             =   2100
      Width           =   1215
   End
   Begin VB.CommandButton btnCoreDescriptions 
      Caption         =   "D&escriptions"
      Height          =   375
      Left            =   8400
      TabIndex        =   11
      Top             =   480
      Width           =   1215
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   7320
      MaskColor       =   &H00FF00FF&
      Picture         =   "COREHEAD.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2760
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   6840
      MaskColor       =   &H00FF00FF&
      Picture         =   "COREHEAD.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2760
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame fraReport 
      Caption         =   "Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   8280
      TabIndex        =   9
      Top             =   1830
      Width           =   1455
   End
   Begin VB.Frame fraCore 
      Caption         =   "Core Data"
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
      Left            =   8280
      TabIndex        =   8
      Top             =   120
      Width           =   1455
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8400
      TabIndex        =   7
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   3240
      TabIndex        =   3
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton btnAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Frame fraCoreHeader 
      Caption         =   "Core Header Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8055
      Begin TrueDBGrid80.TDBGrid dbgCoreHeader 
         Height          =   2175
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   3836
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Date"
         Columns(0).DataField=   "Date"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Core Number"
         Columns(1).DataField=   "Core Number"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Service Company"
         Columns(2).DataField=   "Service Company"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Hole Size"
         Columns(3).DataField=   "Hole Size"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Start Depth"
         Columns(4).DataField=   "Start Depth"
         Columns(4).NumberFormat=   "#.00"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "End Depth"
         Columns(5).DataField=   "End Depth"
         Columns(5).NumberFormat=   "#.00"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Recovery Length"
         Columns(6).DataField=   "Recovery Length"
         Columns(6).NumberFormat=   "#.00"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Formation"
         Columns(7).DataField=   "Formation"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Core Diameter"
         Columns(8).DataField=   "Core Diameter"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Comments"
         Columns(9).DataField=   "Comments"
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
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=12"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2117"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2037"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1455"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1376"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2990"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2910"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8192"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=1746"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1667"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=1931"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=1852"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=1799"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=1720"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=1720"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=1640"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=8193"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=9"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=3069"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2990"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=8448"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=10"
         Splits(0)._ColumnProps(49)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(50)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(52)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(8)._ColStyle=8193"
         Splits(0)._ColumnProps(54)=   "Column(8).Order=11"
         Splits(0)._ColumnProps(55)=   "Column(9).Width=6562"
         Splits(0)._ColumnProps(56)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(9)._WidthInPix=6482"
         Splits(0)._ColumnProps(58)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(9)._ColStyle=8192"
         Splits(0)._ColumnProps(60)=   "Column(9).Order=12"
         Splits(0)._ColumnProps(61)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(62)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(64)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(65)=   "Column(10).AllowSizing=0"
         Splits(0)._ColumnProps(66)=   "Column(10)._ColStyle=139777"
         Splits(0)._ColumnProps(67)=   "Column(10).FetchStyle=1"
         Splits(0)._ColumnProps(68)=   "Column(10).Order=1"
         Splits(0)._ColumnProps(69)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(70)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(71)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(72)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(73)=   "Column(11).AllowSizing=0"
         Splits(0)._ColumnProps(74)=   "Column(11)._ColStyle=139777"
         Splits(0)._ColumnProps(75)=   "Column(11).FetchStyle=1"
         Splits(0)._ColumnProps(76)=   "Column(11).Order=2"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=138,.parent=2,.namedParent=140"
         _StyleDefs(21)  =   "FilterBarStyle:id=141,.parent=1,.namedParent=143"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=139,.parent=138"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=142,.parent=141"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=58,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=82,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=79,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=80,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=81,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=86,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=83,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=85,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=106,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=103,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=104,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=105,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=110,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=107,.parent=38,.alignment=0"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=108,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=109,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=114,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=111,.parent=38,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=112,.parent=39,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=113,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=118,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=115,.parent=38,.alignment=3"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=116,.parent=39,.alignment=3"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=117,.parent=41"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=132,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=129,.parent=38,.alignment=2"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=130,.parent=39,.alignment=2"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=131,.parent=41"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=136,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=133,.parent=38,.alignment=2"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=134,.parent=39,.alignment=2"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=135,.parent=41"
         _StyleDefs(82)  =   "Named:id=29:Normal"
         _StyleDefs(83)  =   ":id=29,.parent=0,.alignment=2"
         _StyleDefs(84)  =   "Named:id=30:Heading"
         _StyleDefs(85)  =   ":id=30,.parent=29,.alignment=2,.valignment=2,.bgcolor=&H8000000F&"
         _StyleDefs(86)  =   ":id=30,.fgcolor=&H80000012&,.wraptext=-1"
         _StyleDefs(87)  =   "Named:id=31:Footing"
         _StyleDefs(88)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(89)  =   "Named:id=32:Selected"
         _StyleDefs(90)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(91)  =   "Named:id=33:Caption"
         _StyleDefs(92)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(93)  =   "Named:id=34:HighlightRow"
         _StyleDefs(94)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(95)  =   "Named:id=35:EvenRow"
         _StyleDefs(96)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(97)  =   "Named:id=36:OddRow"
         _StyleDefs(98)  =   ":id=36,.parent=29"
         _StyleDefs(99)  =   "Named:id=127:Lesson"
         _StyleDefs(100) =   ":id=127,.parent=29,.locked=-1,.fgpicPosition=6,.bgpicMode=0,.fgbmp=1"
         _StyleDefs(101) =   "Named:id=137:Document"
         _StyleDefs(102) =   ":id=137,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=2"
         _StyleDefs(103) =   "Named:id=140:RecordSelector"
         _StyleDefs(104) =   ":id=140,.parent=30"
         _StyleDefs(105) =   "Named:id=143:FilterBar"
         _StyleDefs(106) =   ":id=143,.parent=29"
         _StyleDefs(107) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(108) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(109) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(110) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(111) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(112) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(113) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(114) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(115) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(116) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(117) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(118) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(119) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(120) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(121) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(122) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(123) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(124) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(125) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(126) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(127) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(128) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(129) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(130) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(131) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(132) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(133) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(134) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(135) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(136) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
End
Attribute VB_Name = "frmCoreHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 6
Option Explicit

#If False Then
   Dim value
#End If

Public dCoreDate As Variant
Public Retval As Integer
Public Xformation As XArrayDB
Public sGeos As String

Public InitialRecID As String

'UOM conversion
Public cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim lCurrentCore As String
Dim rs_Link As ADODB.Recordset
Public rs_CoreHeader As ADODB.Recordset
'Public db As DAO.Database
Private DataChanged As Boolean


Private Function CheckData() As Boolean
    
Dim sSql As String
Dim rsCheckData As ADODB.Recordset


    On Error GoTo err_handler
  
    sSql = "SELECT Count(Core_Chips_Table.Chip_Number) As CountOfChips " _
        & " FROM Core_Chips_Table " _
        & " WHERE Core_Chips_Table.CHAuto = " & SqlChar(lCurrentCore)
    
    Set rsCheckData = New ADODB.Recordset
    rsCheckData.CursorLocation = adUseClient
    RWEB_Open
    rsCheckData.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsCheckData.ActiveConnection = Nothing
    RWEB_Close
    
    CheckData = (rsCheckData!CountOfChips > 0)
    
    rsCheckData.Close
    Set rsCheckData = Nothing
        
exit_function:
   RWEB_Close
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".CheckData"
    Resume Next 'exit_function
  
End Function


Private Sub DoBatchUpdate()
    On Error GoTo err_handler

    If DataChanged And bWriteOK And modMain.blnWriteCoring Then
        RWEB_Open
        Set rs_CoreHeader.ActiveConnection = cnRweb
        rs_CoreHeader.UpdateBatch
        Set rs_CoreHeader.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
    End If
    
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
    Resume exit_sub
      
End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long, i As Long, sFTAuto As String
Dim bm As Variant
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
        
        On Error Resume Next
        bm = rs_CoreHeader.Bookmark
        On Error GoTo err_handler
        
        rs_CoreHeader.AbsolutePosition = index
        Select Case Col
            Case 0
              GetUserData = Format(rs_CoreHeader![Core_Date], "DD-Mmm-YYYY")
            Case 1
              GetUserData = rs_CoreHeader!Core_Number
            Case 2
              If Not IsNull(rs_CoreHeader!ContractorTypeLinkID) Then
                rs_Link.Filter = "[ContractorTypeLinkID]= " & SqlChar(rs_CoreHeader!ContractorTypeLinkID)
                If rs_Link.RecordCount > 0 Then
                  GetUserData = rs_Link![ContractorID]
                Else
                  GetUserData = Null
                End If
              Else
                GetUserData = Null
              End If
               
            Case 3
              Set fld = rs_CoreHeader.Fields("Hole_Size")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.000"))
              End If
            Case 4
              Set fld = rs_CoreHeader.Fields("Start_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 5
              Set fld = rs_CoreHeader.Fields("End_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 6
              Set fld = rs_CoreHeader.Fields("Recovery_Length")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 7
              If Not IsNull(rs_CoreHeader.Fields("FTAuto").value) Then
                  If Xformation.UpperBound(1) > 1 Then
                    sFTAuto = rs_CoreHeader![FTAuto]
                    i = Xformation.Find(1, 0, sFTAuto)
                    If i > 1 Then GetUserData = Xformation(i, 1)
                  Else
                    GetUserData = Null
                  End If
              Else
                  GetUserData = Null
              End If
            Case 8
              Set fld = rs_CoreHeader.Fields("Core_Diameter")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.000"))
              End If
            Case 9
              GetUserData = rs_CoreHeader![Comments]
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_CoreHeader.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
   End If
   Resume Next 'exit_function
  
End Function




Private Sub btnAddNew_Click()
    Dim iNewSequence As Long
    
    Dim dummy As ADODB.Recordset
    Dim sSql As String
    
    On Error GoTo err_handler
    
    Load frmCoreAddEdit
    SendCoreLabelInfo
    frmCoreAddEdit.InitialiseAdd
    frmCoreAddEdit.Show vbModal
    If frmCoreAddEdit.Retval = ok Then
    
        ' Get the new sequence number
        ' The new sequence number is one larger
        ' than the lowest sequence number for all
        ' of the wells, not just the current one

          sSql = "SELECT max(Core_Header_Table.Seq) as MaxOfSequence " _
                   & " FROM Core_Header_Table " _
                   & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
          Set dummy = New ADODB.Recordset 'db.OpenRecordset(sSQL, dbOpenForwardOnly)
          dummy.CursorLocation = adUseClient
          RWEB_Open
          dummy.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
          Set dummy.ActiveConnection = Nothing
          RWEB_Close
           
          If IsNull(dummy.Fields("MaxOfSequence")) Then
               iNewSequence = 1
          Else
               iNewSequence = dummy.Fields("MaxOfSequence").value + 1
          End If
        
          Set dummy = Nothing
        
        ' The return values have been validated, add the wellid and
        ' casing sequence and update the database
        
          rs_CoreHeader.AddNew
          rs_CoreHeader.Fields("CHAuto").value = CreateGUID
          rs_CoreHeader.Fields("HoleID").value = Current.Well.HoleID
          rs_CoreHeader.Fields("Seq").value = iNewSequence
          ReceiveCoreHeaderInfo
          rs_CoreHeader.Update
          DataChanged = True
          DoBatchUpdate
          MaxRow = rs_CoreHeader.RecordCount
          dbgCoreHeader.ReBind
       '  rs_CoreHeader.Bookmark = rs_CoreHeader.LastModified
          rs_CoreHeader.MoveLast
          dbgCoreHeader.Bookmark = MakeBookmark(rs_CoreHeader.AbsolutePosition)
          btnDelete.Enabled = (bWriteOK And modMain.blnWriteCoring) And (MaxRow > 0)
        
         refreshWellSketch
         
'         'Update Well Sketch
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Updating Well Sketch...")
'         If IsFormLoaded("frmWellSketch") Then
'            With frmWellSketch
'               .GetCoringData
'
'               .DetermineDepthScale
'
'               .DrawSketch .picSketch
'            End With
'         End If
'         Screen.MousePointer = vbDefault
'         ShowStatus ("Ready")
        
    End If
    Unload frmCoreAddEdit
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAddNew_Click"
  Resume exit_sub
  
  End Sub

Private Sub refreshWellSketch()
   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetCoringData
         
         oldMaxDepth = .MaxY
         .DetermineDepthScale
         newMaxDepth = .MaxY
         
         If oldMaxDepth = newMaxDepth Then
            .DrawCoring .picSketch
         Else
            .DrawSketch .picSketch
         End If
         
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub



Private Sub ReceiveCoreHeaderInfo()
    
    On Error GoTo err_handler
With frmCoreAddEdit
    If .txtCoreNumber.DataChanged Then
        rs_CoreHeader.Fields("Core_Number").value = frmCoreAddEdit.lCoreNumber
        DataChanged = True
    End If
    If .dtpDate.DataChanged Then
        rs_CoreHeader.Fields("Core_Date").value = frmCoreAddEdit.dDate
        DataChanged = True
    End If
    
    'If Not IsNull(frmCoreAddEdit.sServiceCompany) And _
      Not IsNull(frmCoreAddEdit.sContractorService) _
      And Not IsEmpty(frmCoreAddEdit.sServiceCompany) _
      And Not IsEmpty(frmCoreAddEdit.sContractorService) _
    Then
    '  rs_Link.Filter = "[ContractorID]=" & sqlchar(frmCoreAddEdit.sServiceCompany) _
    '    & " AND [ContractorTypeID]=" & sqlchar(frmCoreAddEdit.sContractorService )
    '  If rs_Link.RecordCount > 0 Then
    '    rs_CoreHeader.Fields("ContractorTypeLinkId").Value = rs_Link![ContractorTypeLinkID]
    '  Else
    '    rs_CoreHeader.Fields("ContractorTypeLinkId").Value = Null
    '  End If
    'End If
    If .txtService.DataChanged Then
        If Not (frmCoreAddEdit.sServiceCompany = "") Then
            rs_Link.Filter = "[ContractorTypeLinkID]=" & SqlChar(frmCoreAddEdit.sServiceCompany)
            If rs_Link.RecordCount > 0 Then
                rs_CoreHeader.Fields("ContractorTypeLinkId").value = rs_Link![ContractorTypeLinkID]
            Else
                rs_CoreHeader.Fields("ContractorTypeLinkId").value = Null
            End If
        Else
            rs_CoreHeader.Fields("ContractorTypeLinkId").value = Null
        End If
        DataChanged = True
    End If
    If .txtHoleSize.DataChanged Then
        rs_CoreHeader.Fields("Hole_Size").value = cu.storeY("Core_Header_Table", _
          "Hole_Size", val(frmCoreAddEdit.fHoleSize))
        DataChanged = True
    End If
    If .txtFormation.DataChanged Then
        rs_CoreHeader.Fields("FTAuto").value = IIf(Len(frmCoreAddEdit.sFTAuto) > 0, _
          frmCoreAddEdit.sFTAuto, Null)
'        rs_CoreHeader.Fields("UserSetId").Value = IIf(frmCoreAddEdit.UserSetID > 0, frmCoreAddEdit.UserSetID, Null)
         DataChanged = True
    End If
    If .txtOuterBarrelLength.DataChanged Then
        rs_CoreHeader.Fields("Outer_Barrel_Length").value = cu.storeY("Core_Header_Table", _
          "Outer_Barrel_Length", val(frmCoreAddEdit.fOuterBArrelLength))
        DataChanged = True
    End If
    If .txtInnerBarrelType.DataChanged Then
        rs_CoreHeader.Fields("Inner_Barrel_Type").value = frmCoreAddEdit.sInnerBarrelType
        DataChanged = True
    End If
    If .txtMudType.DataChanged Then
        rs_CoreHeader.Fields("Mud_Type").value = frmCoreAddEdit.sMudType
        DataChanged = True
    End If
    If .txtMudWeight.DataChanged Then
        rs_CoreHeader.Fields("Mud_Weight").value = cu.storeY("Core_Header_Table", _
          "Mud_Weight", val(frmCoreAddEdit.fMudWeight))
        DataChanged = True
    End If
    If .txtStartDepth.DataChanged Then
        rs_CoreHeader.Fields("Start_Depth").value = cu.storeY("Core_Header_Table", _
          "Start_Depth", val(frmCoreAddEdit.fStartDepth))
        DataChanged = True
    End If
    If .txtEndDepth.DataChanged Then
        rs_CoreHeader.Fields("End_Depth").value = cu.storeY("Core_Header_Table", _
          "End_Depth", val(frmCoreAddEdit.fEndDepth))
        DataChanged = True
    End If
    If .txtROPMin.DataChanged Then
        rs_CoreHeader.Fields("ROP_Min").value = cu.storeY("Core_Header_Table", _
          "ROP_Min", val(frmCoreAddEdit.fROPMin))
        DataChanged = True
    End If
    If .txtROPMax.DataChanged Then
        rs_CoreHeader.Fields("ROP_Max").value = cu.storeY("Core_Header_Table", _
          "ROP_Max", val(frmCoreAddEdit.fROPMax))
        DataChanged = True
    End If
    If .txtROPAvg.DataChanged Then
      rs_CoreHeader.Fields("ROP_Avg").value = cu.storeY("Core_Header_Table", _
        "ROP_Avg", val(frmCoreAddEdit.fROPAvg))
        DataChanged = True
    End If
    If .txtBitType.DataChanged Then
        rs_CoreHeader.Fields("Bit_Type").value = frmCoreAddEdit.sBitType
        DataChanged = True
    End If
    If .txtRecoveryLength.DataChanged Then
        rs_CoreHeader.Fields("Recovery_Length").value = cu.storeY("Core_Header_Table", _
          "Recovery_Length", val(frmCoreAddEdit.fRecoveryLength))
        DataChanged = True
    End If
    If .txtCoreDiameter.DataChanged Then
        rs_CoreHeader.Fields("Core_Diameter").value = cu.storeY("Core_Header_Table", _
          "Core_Diameter", val(frmCoreAddEdit.fCoreDiameter))
        DataChanged = True
    End If
    If .txtComments.DataChanged Then
        rs_CoreHeader.Fields("Comments").value = Trim(frmCoreAddEdit.sComments)
        DataChanged = True
    End If
End With
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ReceiveCoreHeaderInfo"
  Resume exit_sub
   
End Sub

Private Sub btnCoreDescriptions_Click()
    Dim dummy As Integer
    Dim sMsg As String
    Dim sBM As Variant
    Dim savemaxrow As Long
    Dim savemaxcol As Integer
    
   
    On Error GoTo err_handler
    
    DoBatchUpdate

    If (rs_CoreHeader.RecordCount = 0) Then
        sMsg = "No Core Runs to edit." & vbCrLf & "Click Add New to add a new Core"
        dummy = MsgBox(sMsg, vbOKOnly + vbExclamation, sAppName)
    Else
        sBM = rs_CoreHeader.Bookmark

        ShowStatus ("Loading Core Chip data and Lithologies for " & Trim(Current.Well.Name) & "...")
        Screen.MousePointer = vbHourglass
     
'       Save grid settings
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        
        Load frmCoreDescriptions
        lCurrentCore = rs_CoreHeader![CHAuto]
        dCoreDate = rs_CoreHeader![Core_Date]
        frmCoreDescriptions.Initialise (True) ' True = allow editing
    
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        frmCoreDescriptions.Show vbModal
        
'       reset grid
        MaxRow = savemaxrow
        MaxCol = savemaxcol
        dbgCoreHeader.ReBind
        rs_CoreHeader.Bookmark = sBM
        dbgCoreHeader.Bookmark = MakeBookmark(rs_CoreHeader.AbsolutePosition)
       
    End If


exit_sub:
   Set frmCoreDescriptions = Nothing
   Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnCoreDescriptions_Click"
  Resume Next 'exit_sub
        
End Sub

Private Sub btnDelete_Click()
 
Dim bm_next As Variant
Dim rpos As Long
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgCoreHeader.GetBookmark(0), 0)
      
    If rpos >= abs_Start Then
        If (MsgBox("Delete this Core Run?", vbYesNo + vbQuestion, "Delete Core Run") = vbYes) Then
            If (MsgBox("All associated records for this Coring Run will also be deleted." & vbCrLf _
                & "Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, _
                "Delete Coring Run") = vbYes) Then
                            
                rs_CoreHeader.AbsolutePosition = rpos
      
                Screen.MousePointer = vbHourglass
                ShowStatus ("Deleting Core Run records...")
                  
                RWEB_Open
                Set rs_CoreHeader.ActiveConnection = cnRweb
               
               If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
                  cnRweb.BeginTrans
                  bInTrans = True
                  
                  NavDeleteForeignKey "Core_Header_Table", rs_CoreHeader.Fields("CHAuto").value, 0, False, False
                  
                  cnRweb.CommitTrans
                  bInTrans = False
               End If
               
                rs_CoreHeader.Delete
                DataChanged = True
                DoBatchUpdate
                
                MaxRow = rs_CoreHeader.RecordCount
                dbgCoreHeader.ReBind
                If rs_CoreHeader.RecordCount > 0 Then
                    If MaxRow < rpos Then
                      rs_CoreHeader.MoveLast
                      dbgCoreHeader.Bookmark = MakeBookmark(rs_CoreHeader.AbsolutePosition)
                    Else
                      dbgCoreHeader.ApproxCount = MaxRow
                    End If
                    btnDelete.Enabled = (bWriteOK And modMain.blnWriteCoring) And (MaxRow > 0)
                Else
                    HandleEmptyGrid
                End If
            
               refreshWellSketch
               
'               'Update Well Sketch
'               Screen.MousePointer = vbHourglass
'               ShowStatus ("Updating Well Sketch...")
'               If IsFormLoaded("frmWellSketch") Then
'                  With frmWellSketch
'                     .GetCoringData
'
'                     .DetermineDepthScale
'
'                     .DrawSketch .picSketch
'                  End With
'               End If
'               Screen.MousePointer = vbDefault
'               ShowStatus ("Ready")
                        
            End If
        End If
    End If
       

exit_sub:
    Set rs_CoreHeader.ActiveConnection = Nothing
    RWEB_Close
    Screen.MousePointer = vbDefault
    ShowStatus ("")
    Exit Sub
    
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnDelete_Click"
    Resume exit_sub
        
End Sub

Private Sub btnEdit_Click()
    
    Dim rpos As Long, bm As Variant
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgCoreHeader.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Core Add / Edit Form...")
        rs_CoreHeader.AbsolutePosition = rpos
        bm = rs_CoreHeader.Bookmark
        
      ' Passes the field values for the current record to CasingAddEdit form
      ' Load frmCoreAddEdit
        
        SendCoreHeaderInfo
        frmCoreAddEdit.InitialiseEdit
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmCoreAddEdit.Show vbModal
        
        
        If frmCoreAddEdit.Retval = ok Then
          ' The return values have been validated, update the database
          ' rs_CoreHeader.Edit
            ReceiveCoreHeaderInfo
            If DataChanged Then
                DoBatchUpdate
                bm = rs_CoreHeader.Bookmark
                dbgCoreHeader.ReBind
                rs_CoreHeader.Bookmark = bm   'rs_CoreHeader.LastModified
                dbgCoreHeader.Bookmark = MakeBookmark(rs_CoreHeader.AbsolutePosition)
            
               refreshWellSketch
               
'               'Update Well Sketch
'               Screen.MousePointer = vbHourglass
'               ShowStatus ("Updating Well Sketch...")
'               If IsFormLoaded("frmWellSketch") Then
'                  With frmWellSketch
'                     .GetCoringData
'
'                     .DetermineDepthScale
'
'                     .DrawSketch .picSketch
'                  End With
'               End If
'               Screen.MousePointer = vbDefault
'               ShowStatus ("Ready")
            End If
        End If
        Unload frmCoreAddEdit
        
    End If

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click "
    Resume exit_sub
    
End Sub


Private Sub btnOK_Click()
  DoBatchUpdate
  Unload Me
End Sub



Private Sub HandleEmptyGrid()
    
    On Error GoTo err_handler
    
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
   
    Dim i As Integer
    
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_CoreHeader.RecordCount = 0) Then
      If bWriteOK And modMain.blnWriteCoring Then
            ' We'll prompt the user
            If (MsgBox("There are no Coring Runs. Add New Run?", vbQuestion + vbYesNo, "No Cores") = vbYes) Then
                btnAddNew.SetFocus
                SendKeys "~"
            Else
               'Unload Me
                btnOK.SetFocus
                SendKeys "~"
            End If
      Else
        MsgBox "There are no coring runs. ", vbOKOnly
        btnOK.SetFocus
        SendKeys "~"
      End If
      
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub

End Sub

Private Sub SendCoreHeaderInfo()

On Error GoTo err_handler

    frmCoreAddEdit.lCoreNumber = rs_CoreHeader.Fields("Core_Number").value
  ' frmCoreAddEdit.sServiceCompany = rs_CoreHeader.Fields("Service_Company").Value
          
    If Not IsNull(rs_CoreHeader!ContractorTypeLinkID) Then
      frmCoreAddEdit.sServiceCompany = rs_CoreHeader!ContractorTypeLinkID
      'rs_Link.Filter = "[ContractorTypeLinkID]=" & sqlchar(rs_CoreHeader!ContractorTypeLinkID )
      'If rs_Link.RecordCount > 0 Then
      '  frmCoreAddEdit.sServiceCompany = rs_Link![ContractorID]
      '  frmCoreAddEdit.sContractorService = rs_Link![ContractorTypeID]
      'Else
      '  frmCoreAddEdit.sServiceCompany = Null
      '  frmCoreAddEdit.sContractorService = Null
      'End If
    Else
      frmCoreAddEdit.sServiceCompany = Null
      'frmCoreAddEdit.sContractorService = Null
    End If
  
    If IsNull(rs_CoreHeader.Fields("Core_Date").value) Then
        frmCoreAddEdit.dDate = Empty
    Else
        frmCoreAddEdit.dDate = rs_CoreHeader.Fields("Core_Date").value
    End If
    frmCoreAddEdit.sFTAuto = IIf(IsNull(rs_CoreHeader!FTAuto), "", rs_CoreHeader!FTAuto)
   
   'frmCoreAddEdit.fHoleSize = rs_CoreHeader.Fields("Hole_Size").Value
   frmCoreAddEdit.fHoleSize = cu.getX("Core_Header_Table", "Hole_Size", _
     rs_CoreHeader.Fields("Hole_Size").value)
   frmCoreAddEdit.lbHoleSize.Caption = frmCoreAddEdit.lbHoleSize.Caption _
     & "(" & cu.Label & ")"
   
   'frmCoreAddEdit.fOuterBArrelLength = rs_CoreHeader.Fields("Outer_Barrel_Length").Value
    frmCoreAddEdit.fOuterBArrelLength = cu.getX("Core_Header_Table", "Outer_Barrel_Length", _
      rs_CoreHeader.Fields("Outer_Barrel_Length").value)
    frmCoreAddEdit.lblOuterBarrelLength.Caption = frmCoreAddEdit.lblOuterBarrelLength.Caption _
      & "(" & cu.Label & ")"
    
    frmCoreAddEdit.sInnerBarrelType = rs_CoreHeader.Fields("Inner_Barrel_Type").value
    frmCoreAddEdit.sMudType = rs_CoreHeader.Fields("Mud_Type").value
  
  ' frmCoreAddEdit.fMudWeight = rs_CoreHeader.Fields("Mud_Weight").Value
    frmCoreAddEdit.fMudWeight = cu.getX("Core_Header_Table", "Mud_Weight", _
      rs_CoreHeader.Fields("Mud_Weight").value)
    frmCoreAddEdit.lblMudWeight.Caption = frmCoreAddEdit.lblMudWeight.Caption _
      & "(" & cu.Label & ")"
      
  ' frmCoreAddEdit.fStartDepth = rs_CoreHeader.Fields("Start_Depth").Value
    frmCoreAddEdit.fStartDepth = cu.getX("Core_Header_Table", "Start_Depth", _
      rs_CoreHeader.Fields("Start_Depth").value)
    frmCoreAddEdit.lblStartDepth.Caption = frmCoreAddEdit.lblStartDepth.Caption _
      & "(" & cu.Label & ")"
      
  ' frmCoreAddEdit.fEndDepth = rs_CoreHeader.Fields("End_Depth").Value
    frmCoreAddEdit.fEndDepth = cu.getX("Core_Header_Table", "End_Depth", _
      rs_CoreHeader.Fields("End_Depth").value)
    frmCoreAddEdit.lblEndDepth.Caption = frmCoreAddEdit.lblEndDepth.Caption _
      & "(" & cu.Label & ")"
      
        
    frmCoreAddEdit.tdbgFormation.Columns(2).Caption = _
      frmCoreAddEdit.tdbgFormation.Columns(2).Caption & "  (" & cu.Label & ")"
    
    frmCoreAddEdit.tdbgFormation.Columns(3).Caption = _
      frmCoreAddEdit.tdbgFormation.Columns(3).Caption & "  (" & cu.Label & ")"
      
    
  ' frmCoreAddEdit.fROPMin = rs_CoreHeader.Fields("ROP_Min").Value
    frmCoreAddEdit.fROPMin = cu.getX("Core_Header_Table", "ROP_Min", _
      rs_CoreHeader.Fields("ROP_Min").value)
    frmCoreAddEdit.lblROPMin.Caption = frmCoreAddEdit.lblROPMin.Caption _
      & "(" & cu.Label & ")"
      
 '  frmCoreAddEdit.fROPMax = rs_CoreHeader.Fields("ROP_Max").Value
    frmCoreAddEdit.fROPMax = cu.getX("Core_Header_Table", "ROP_Max", _
      rs_CoreHeader.Fields("ROP_Max").value)
    frmCoreAddEdit.lblROPMax.Caption = frmCoreAddEdit.lblROPMax.Caption _
      & "(" & cu.Label & ")"
    
 '  frmCoreAddEdit.fROPAvg = rs_CoreHeader.Fields("ROP_Avg").Value
    frmCoreAddEdit.fROPAvg = cu.getX("Core_Header_Table", "ROP_Avg", _
      rs_CoreHeader.Fields("ROP_Avg").value)
    frmCoreAddEdit.lblROPAvg.Caption = frmCoreAddEdit.lblROPAvg.Caption _
      & "(" & cu.Label & ")"
     
    frmCoreAddEdit.sBitType = "" & rs_CoreHeader.Fields("Bit_Type").value
    
    
'   frmCoreAddEdit.fRecoveryLength = rs_CoreHeader.Fields("Recovery_Length").Value
    frmCoreAddEdit.fRecoveryLength = cu.getX("Core_Header_Table", "Recovery_Length", _
      rs_CoreHeader.Fields("Recovery_Length").value)
    frmCoreAddEdit.lblRecLength.Caption = frmCoreAddEdit.lblRecLength.Caption _
      & "(" & cu.Label & ")"
     
     
'   frmCoreAddEdit.fCoreDiameter = rs_CoreHeader.Fields("Core_Diameter").Value
    frmCoreAddEdit.fCoreDiameter = cu.getX("Core_Header_Table", "Core_Diameter", _
      rs_CoreHeader.Fields("Core_Diameter").value)
    frmCoreAddEdit.lblCoreDiameter.Caption = frmCoreAddEdit.lblCoreDiameter.Caption _
      & "(" & cu.Label & ")"
    
    frmCoreAddEdit.sComments = ""
    If Not IsNull(rs_CoreHeader.Fields("Comments").value) Then
      frmCoreAddEdit.sComments = rs_CoreHeader.Fields("Comments").value
    End If
    

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCoreHeaderInfo"
  Resume Next 'exit_sub
       

End Sub
Private Sub SendCoreLabelInfo()

   On Error GoTo err_handler

   frmCoreAddEdit.fHoleSize = cu.getX("Core_Header_Table", "Hole_Size", 0)
   frmCoreAddEdit.lbHoleSize.Caption = frmCoreAddEdit.lbHoleSize.Caption _
     & "(" & cu.Label & ")"
   
   frmCoreAddEdit.fOuterBArrelLength = cu.getX("Core_Header_Table", "Outer_Barrel_Length", 0)
   frmCoreAddEdit.lblOuterBarrelLength.Caption = frmCoreAddEdit.lblOuterBarrelLength.Caption _
      & "(" & cu.Label & ")"
  
   frmCoreAddEdit.fMudWeight = cu.getX("Core_Header_Table", "Mud_Weight", 0)
   frmCoreAddEdit.lblMudWeight.Caption = frmCoreAddEdit.lblMudWeight.Caption _
      & "(" & cu.Label & ")"
      
   frmCoreAddEdit.fStartDepth = cu.getX("Core_Header_Table", "Start_Depth", 0)
   frmCoreAddEdit.lblStartDepth.Caption = frmCoreAddEdit.lblStartDepth.Caption _
      & "(" & cu.Label & ")"
      
   frmCoreAddEdit.fEndDepth = cu.getX("Core_Header_Table", "End_Depth", 0)
   frmCoreAddEdit.lblEndDepth.Caption = frmCoreAddEdit.lblEndDepth.Caption _
      & "(" & cu.Label & ")"
      
   frmCoreAddEdit.tdbgFormation.Columns(2).Caption = _
      frmCoreAddEdit.tdbgFormation.Columns(2).Caption & "  (" & cu.Label & ")"
    
   frmCoreAddEdit.tdbgFormation.Columns(3).Caption = _
      frmCoreAddEdit.tdbgFormation.Columns(3).Caption & "  (" & cu.Label & ")"
    
   frmCoreAddEdit.fROPMin = cu.getX("Core_Header_Table", "ROP_Min", 0)
   frmCoreAddEdit.lblROPMin.Caption = frmCoreAddEdit.lblROPMin.Caption _
      & "(" & cu.Label & ")"
      
   frmCoreAddEdit.fROPMax = cu.getX("Core_Header_Table", "ROP_Max", 0)
   frmCoreAddEdit.lblROPMax.Caption = frmCoreAddEdit.lblROPMax.Caption _
      & "(" & cu.Label & ")"
    
   frmCoreAddEdit.fROPAvg = cu.getX("Core_Header_Table", "ROP_Avg", 0)
   frmCoreAddEdit.lblROPAvg.Caption = frmCoreAddEdit.lblROPAvg.Caption _
      & "(" & cu.Label & ")"
     
   frmCoreAddEdit.fRecoveryLength = cu.getX("Core_Header_Table", "Recovery_Length", _
      0)
   frmCoreAddEdit.lblRecLength.Caption = frmCoreAddEdit.lblRecLength.Caption _
      & "(" & cu.Label & ")"

   frmCoreAddEdit.fCoreDiameter = cu.getX("Core_Header_Table", "Core_Diameter", _
      0)
   frmCoreAddEdit.lblCoreDiameter.Caption = frmCoreAddEdit.lblCoreDiameter.Caption _
      & "(" & cu.Label & ")"
  

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCoreLabelInfo"
  Resume Next 'exit_sub
  
End Sub
       

Private Sub SetGridColumns()

  Dim rs As ADODB.Recordset
  Dim sSql As String
  Dim cItem As TrueDBGrid80.ValueItem
  Dim i As Long
  Dim Xtemp As Double
  
  
  On Error GoTo err_handler
  
' set contractors name and address columns
  sSql = "SELECT ContractorID, ContractorName " _
    & "FROM LU_MasterContractors ORDER BY ContractorName "
    
  Set rs = New ADODB.Recordset
  rs.CursorLocation = adUseClient
  RWEB_Open
  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  RWEB_Close
  
  'Lessons Learnt Code
  dbgCoreHeader.Columns(10).Width = 21 * Screen.TwipsPerPixelX
  dbgCoreHeader.Columns(10).HeadingStyle.ForegroundPicture = dbgCoreHeader.Styles("Lesson").ForegroundPicture
  dbgCoreHeader.Columns(10).HeadingStyle.ForegroundPicturePosition = dbgCoreHeader.Styles("Lesson").ForegroundPicturePosition
  dbgCoreHeader.Columns(10).HeadingStyle.TransparentForegroundPicture = True

  dbgCoreHeader.Columns(11).Width = 21 * Screen.TwipsPerPixelX
  dbgCoreHeader.Columns(11).HeadingStyle.ForegroundPicture = dbgCoreHeader.Styles("Document").ForegroundPicture
  dbgCoreHeader.Columns(11).HeadingStyle.ForegroundPicturePosition = dbgCoreHeader.Styles("Document").ForegroundPicturePosition
  dbgCoreHeader.Columns(11).HeadingStyle.TransparentForegroundPicture = True

  
  dbgCoreHeader.Columns(2).ValueItems.Clear
  dbgCoreHeader.Columns(2).ValueItems.Translate = True
  dbgCoreHeader.Columns(2).ValueItems.Presentation = dbgNormal
  Set cItem = New TrueDBGrid80.ValueItem
  
  Do While Not rs.EOF
    cItem.DisplayValue = rs!contractorName
    cItem.value = rs!ContractorID
    dbgCoreHeader.Columns(2).ValueItems.Add cItem
    rs.MoveNext
  Loop
  
  rs.Close
  Set rs = Nothing
  
    
 'setup formations lookup table
  GetFormations Xformation, cu
 
  
  
' set units labels in grid column-head captions
   Xtemp = cu.getX("Core_Header_Table", "Hole_Size", 0)
   dbgCoreHeader.Columns(3).Caption = dbgCoreHeader.Columns(3).Caption _
     & "  (" & cu.Label & ")"
   
   Xtemp = cu.getX("Core_Header_Table", "Start_Depth", 0)
   dbgCoreHeader.Columns(4).Caption = dbgCoreHeader.Columns(4).Caption _
      & "  (" & cu.Label & ")"
      
   Xtemp = cu.getX("Core_Header_Table", "End_Depth", 0)
   dbgCoreHeader.Columns(5).Caption = dbgCoreHeader.Columns(5).Caption _
      & "  (" & cu.Label & ")"
    
   Xtemp = cu.getX("Core_Header_Table", "Recovery_Length", 0)
   dbgCoreHeader.Columns(6).Caption = dbgCoreHeader.Columns(6).Caption _
      & "  (" & cu.Label & ")"

   Xtemp = cu.getX("Core_Header_Table", "Core_Diameter", 0)
   dbgCoreHeader.Columns(8).Caption = dbgCoreHeader.Columns(8).Caption _
      & "  (" & cu.Label & ")"
      
  

  
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".setgridcolumns"
    Resume exit_sub
              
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

Private Sub btnPreview_Click()
On Error GoTo err_handler
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   
   If Not rs_CoreHeader.EOF And Not rs_CoreHeader.BOF Then
        lCurrentCore = rs_CoreHeader.Fields("CHAuto").value
   Else
        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
        Exit Sub
   End If
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   'CoreID=3dfcd372-9f16-46e6-9e4b-68266d501a13 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 AutomaticPreview=Y
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""CoreID=" & LCase(lCurrentCore) & """ ""DefaultReport=Default_Core_Description_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=Coring"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   'MsgBox rwebReportingPath
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
'            Do Until Now > DateAdd("s", 5, startTime)
'            Loop
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   If (strWaitMessage <> "") Then
'               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
   End If
   
   Screen.MousePointer = vbDefault


'    Dim sSql As String
'    Dim i As Integer
'    Dim sMsg As String
'
'    DoBatchUpdate
'
'    'Define the currently selected core.
'    If Not rs_CoreHeader.EOF And Not rs_CoreHeader.BOF Then
'        lCurrentCore = rs_CoreHeader.fields("CHAuto").value
'    Else
'        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
'        Exit Sub
'    End If
'
''    If Not CheckData() Then
''        i = MsgBox("No Core Chip Data to Preview." & vbCrLf _
''            & "Enter Core Chip data first.", vbOKOnly + vbExclamation, "No Data ")
''    Else
'        GetGeologists
'        ShowStatus ("Loading Core Report...")
'        Screen.MousePointer = vbHourglass
'        sSql = ""
'        'sSQL = "{Core_Chips_Table.CHAuto} = " & SqlReportChar(lCurrentCore)
'        sSql = "{Core_Header_Table.CHAuto} = " & SqlReportChar(lCurrentCore)
'        frmCoreHeader.Enabled = False
'        frmCRViewer.ReportName = "CoreDesc.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
'        frmCRViewer.Caption = "Crystal Reports - Core Descriptions Report"
'        Load frmCRViewer
'        If frmCRViewer.Retval = ok Then
'            frmCRViewer.Show vbModal
'        End If
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'        Unload frmCRViewer
'        frmCoreHeader.Enabled = True
''    End If
    
exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPreview_Click"
   Resume exit_sub
Resume
End Sub

Private Sub btnPrint_Click()
On Error Resume Next

    Dim i As Integer
    Dim sMsg As String
    
    DoBatchUpdate
   
    'Define the currently selected core.
    If Not rs_CoreHeader.EOF And Not rs_CoreHeader.BOF Then
            lCurrentCore = rs_CoreHeader.Fields("CHAuto").value
    Else
        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
        Exit Sub
    End If
    
        If Not CheckData() Then
            i = MsgBox("No Core Chip Data to Preview." & vbCrLf _
                & "Enter Core Chip data first.", vbOKOnly + vbExclamation, "No Data ")
        Else
            PrintCoreDescriptionsReport (False)
        End If
        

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
'   frm.LinkModule = Coring
   Discussions Coring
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

    rpos = IndexFromBookmark(dbgCoreHeader.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_CoreHeader.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_CoreHeader.Fields("CHAuto").value
        frm.SourceTableName = "Core_Header_Table"

        frm.SourceTitle = "Core"
        frm.SourceItem = rs_CoreHeader.Fields("Core_Number").value
        
        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_CoreHeader.Fields("CHAuto").value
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
   
   sExportFileName = "Coring_Header"
   Call ConvertGridToExcel(Me, dbgCoreHeader, sLocalPath, sExportFileName)
   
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

    rpos = IndexFromBookmark(dbgCoreHeader.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_CoreHeader.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_CoreHeader.Fields("CHAuto").value
        frm.SourceTableName = "Core_Header_Table"

        frm.SourceTitle = "Core"
        frm.SourceItem = rs_CoreHeader.Fields("Core_Number").value
        
        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_CoreHeader.Fields("CHAuto").value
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

Private Sub dbgCoreHeader_DblClick()
    If dbgCoreHeader.Bookmark = 0 Then Exit Sub
    Select Case dbgCoreHeader.Col
        Case 10
            cmdLessons_Click
        Case 11
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgCoreHeader_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    Dim tmpstyle As TrueDBGrid80.StyleDisp
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_CoreHeader.AbsolutePosition = rpos
        
        If Col = 10 Then
            If Not IsNull(rs_CoreHeader.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgCoreHeader.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgCoreHeader.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 11 Then
            If Not IsNull(rs_CoreHeader.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgCoreHeader.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgCoreHeader.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        
    Set tmpstyle = Nothing
    
End Sub

Private Sub dbgCoreHeader_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgCoreHeader.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_CoreHeader.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCoreHeader_RowColChange"
  Resume exit_sub
End Sub


Private Sub dbgCoreHeader_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgCoreHeader.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_CoreHeader.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCoreHeader_SelChange"
  Resume exit_sub
  
End Sub


Private Sub dbgCoreHeader_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)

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
       dbgCoreHeader.ApproxCount = MaxRow
       
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCoreHeader_UnboundReadDataEx"
  Resume exit_sub
  

End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub

Private Sub PrintCoreDescriptionsReport(bPreview As Boolean)

'   Dim i  As Integer
'   Dim sMsg As String
'   Dim sGeos As String
'   Dim sCrysFile As String
'   Dim iJobNo As Integer
'   Dim bError As Boolean
'   Dim hWndCrystal As Integer
'   Dim rcSet As ADODB.Recordset
'   Dim dbDummy As DAO.Database
'   Dim bm As Variant
'   Dim iRunNumber As Integer
'   Dim icount As Integer
'   Dim sSQL As String


'On Error GoTo err_handler
'
'    If bPreview Then
'        ShowStatus ("Loading Core Report...")
'        Screen.MousePointer = vbHourglass
'    Else
'        ShowStatus ("Printing Report to Printer...")
'        Screen.MousePointer = vbHourglass
'    End If
'    lCurrentCore = rs_CoreHeader.Fields("CHAuto").Value
'
'    If bPEOpen Then
'        crCore.LastErrorNumber = 0
'        If bPreview Then
'            crCore.Destination = 0
'        Else
'            crCore.Destination = 1
'        End If
'        'Set location of tables for the report
'        'For i = 0 To 3 ' there are 4 tables used in the report.
'        '    crCore.DataFiles(i) = sDBPathName
'        'Next i
'        sCrysFile = sDBPath & "CoreDesc.rpt"
'        If FileExist(sCrysFile) Then
'            crCore.ReportFileName = sCrysFile
'            sMsg = ""
'            sMsg = "({Core_Header_Table.HoleID}=" & sqlchar(HoleId) & ") " _
'                    & "AND ({Core_Header_Table.CHAuto}= " & sqlchar(lCurrentCore)
'
'           Debug.Print sMsg
'            crCore.SelectionFormula = ""
'            crCore.SelectionFormula = sMsg
'            If bPreview Then
'                crCore.WindowTitle = "Core Description Report Preview"
'                crCore.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'                crCore.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'                crCore.WindowLeft = 25
'                crCore.WindowTop = 25
'                crCore.WindowShowCloseBtn = True
'                crCore.WindowShowCancelBtn = True
'                crCore.WindowShowExportBtn = True
'                crCore.WindowShowNavigationCtls = True
'                crCore.WindowShowPrintBtn = True
'                crCore.WindowShowPrintSetupBtn = True
'                crCore.WindowShowProgressCtls = True
'                crCore.WindowShowZoomCtl = True
'                crCore.Destination = 0
'                crCore.ProgressDialog = True
'            Else
'                crCore.Destination = 1
'            End If
'
'
'           'Get the Geologists
'           'Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
'            Set rcSet = New ADODB.Recordset  '.OpenRecordset(
'            rcSet.CursorLocation = adUseClient
'            sSQL = "SELECT People.* " _
'              & " FROM People WHERE (People.[WellID] = " & sqlchar(WellID) & ")" _
'              & " And (People.Date_On <= " & sqlchar(Format(rs_CoreHeader.Fields("Core_Date").Value, "dd-Mmm-yyyy")) & ")" _
'              & " And (People.Date_Off Is Null) Or (People.Date_Off >= " & sqlchar(Format(rs_CoreHeader.Fields("Core_Date").Value, "dd-Mmm-yyyy")) & ")" _
'              & " And (People.PositionID Like '%Geol%')"
'            Rweb_Open
'            rcSet.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'            Set rcSet.ActiveConnection = Nothing
'            Rweb_Close
'
'            icount = rcSet.RecordCount
'            sMsg = ""
'            Do While Not rcSet.EOF
'              sMsg = sMsg & rcSet.Fields("NameID").Value & "   "
'              rcSet.MoveNext
'             'Debug.Print sMsg
'            Loop
'
'            sMsg = sMsg
'
'            crCore.Formulas(i) = "Geologists= " & "'" & sMsg & "'"
'
'            rcSet.Close
'            Set rcSet = Nothing
'
'          ' Start the Preview
'            i = crCore.PrintReport
'            If (i <> 0) Then
'                ShowStatus ("An error has occurred")
'                i = MsgBox("Print Engine Error : " & i & " - " & crCore.LastErrorString, _
'                       vbOKOnly + vbExclamation, "Print Engine Error")
'                Screen.MousePointer = vbDefault
'                ShowStatus ("")
'            End If
'
'
'            If crCore.LastErrorNumber <> 0 Then
'                crCore.LastErrorNumber = 0
'                'i = MsgBox("Print Engine Error : " & crSWC.LastErrorString, _
'                '        vbOKOnly + vbExclamation, "Print Engine Error")
'                'Screen.MousePointer = vbDefault
'            Else
'                ShowStatus ("")
'                Screen.MousePointer = vbDefault
'                ' Wait here for the user to close the window
'                If bPreview Then
'                    hWndCrystal = GetActiveWindow()
'                    While (IsWindow(hWndCrystal))
'                        DoEvents
'                    Wend
'                    'Close the report
'                    crCore.ReportFileName = ""
'                    crCore.Reset
'                End If
'            End If
'        End If
'    Else
'        sMsg = "Can't find file 'COREDESC.RPT' - should be in " & sShortName & " directory"
'        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "Core Descriptions")
'    End If
'

'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".PrintCoreDescriptionsReport"
'  Resume Next 'exit_sub
'
'
End Sub


Private Sub Form_Load()
Dim sSql As String
    
   On Error GoTo err_handler
   
   FontFormControls Me
   
    DataChanged = False
  
  ' Initialise Units of Measure conversion
    Set cu = New UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    stbl = "Core_Header_Table"
  
   'setup recordset to link contractors and service types
    Set rs_Link = New ADODB.Recordset
    rs_Link.CursorLocation = adUseClient
    sSql = "SELECT ContractorTypeLinkID, ContractorTypeID, ContractorID " _
      & " FROM LU_ContractorTypeLink "
    RWEB_Open
    rs_Link.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Link.ActiveConnection = Nothing
    RWEB_Close
    rs_Link.Properties("Update Criteria") = adCriteriaKey
        
    frmCoreHeader.Caption = "Core Data"
    
    SetupGridRecordSet InitialRecID
    
    btnAddNew.Enabled = bWriteOK And modMain.blnWriteCoring
    btnDelete.Enabled = (bWriteOK And modMain.blnWriteCoring) And (MaxRow > 0)
    
   If (Not bWriteOK) Or (Not modMain.blnWriteCoring) Then
      btnEdit.Caption = "&View..."
   End If
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
    
    SetGridColumns
    
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
  

End Sub
Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
    'sSQL = "SELECT C.CHAuto, C.HoleID, C.Core_Date, C.Seq, C.Core_Number, C.FTAuto, " _
        & "     C.Core_Diameter, C.ContractorTypeLinkID, C.Hole_Size, C.Outer_Barrel_Length, " _
        & "     C.Inner_Barrel_Type, C.Mud_Type, C.Mud_Weight, C.Start_Depth, C.End_Depth, " _
        & "     C.ROP_Min, C.ROP_Max, C.ROP_Avg, C.Bit_Type, C.Recovery_Length, C.Comments, L.LLSourceID, D.SourceId " _
        & " FROM Core_Header_Table C Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on CHAuto = L.LLSourceId " _
        & "Left Join (Select Distinct SourceId from Linked_Docs) D on CHAuto = D.SourceId " _
        & " WHERE C.HoleID=" & SqlChar(HoleId) _
        & " ORDER BY C.Core_Number"
    sSql = "SELECT C.CHAuto, C.HoleID, C.Core_Date, C.Seq, C.Core_Number, C.FTAuto, " _
        & "     C.Core_Diameter, C.ContractorTypeLinkID, C.Hole_Size, C.Outer_Barrel_Length, " _
        & "     C.Inner_Barrel_Type, C.Mud_Type, C.Mud_Weight, C.Start_Depth, C.End_Depth, " _
        & "     C.ROP_Min, C.ROP_Max, C.ROP_Avg, C.Bit_Type, C.Recovery_Length, C.Comments, L.LLSourceID, D.SourceId " _
        & " FROM (Core_Header_Table C Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on C.CHAuto = L.LLSourceId) " _
        & "Left Join (Select Distinct SourceId from Linked_Docs) D on C.CHAuto = D.SourceId " _
        & " WHERE C.HoleID=" & SqlChar(Current.Well.HoleID) _
        & " ORDER BY C.Core_Number"

    Set rs_CoreHeader = Nothing
    Set rs_CoreHeader = New ADODB.Recordset
    
    rs_CoreHeader.CursorLocation = adUseClient
    RWEB_Open
    rs_CoreHeader.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_CoreHeader.Properties.Item("Unique Table") = "Core_Header_Table"
    rs_CoreHeader.Properties("Update Criteria") = adCriteriaKey
    Set rs_CoreHeader.ActiveConnection = Nothing
    RWEB_Close
   
    MaxRow = rs_CoreHeader.RecordCount
    MaxCol = 12
    dbgCoreHeader.ReBind
    
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_CoreHeader.MoveFirst
            rs_CoreHeader.Find "CHAuto = " & SqlChar(RecordId)
            If rs_CoreHeader.EOF Then rs_CoreHeader.MoveLast
        Else
            rs_CoreHeader.MoveLast
        End If
        'dbgCoreHeader.Bookmark = dbgCoreHeader.SelBookmarks(rs_CoreHeader.AbsolutePosition) 'MakeBookmark(rs_CoreHeader.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
    
End Sub


Private Sub Form_Resize()
Dim sY6 As Single
Dim sY8 As Single
Dim sX6 As Single
Dim sX8 As Single

Dim sBtnTop As Single

   On Error GoTo err_handler
   
   sY6 = Screen.TwipsPerPixelY * 6
   sY8 = Screen.TwipsPerPixelY * 8
   sX6 = Screen.TwipsPerPixelX * 6
   sX8 = Screen.TwipsPerPixelX * 8
   
   sBtnTop = Me.ScaleHeight - btnOK.Height - sY6
  
   fraCore.Top = sY6
   fraCore.Left = Me.ScaleWidth - fraCore.Width - sX6
   fraCore.Height = btnCoreDescriptions.Height + (sY6 * 3) + (sY6 * 2)
   
   fraReport.Left = fraCore.Left
   fraCore.Height = btnPreview.Height + (sY6 * 3) + (sY6 * 2)
   fraReport.Top = fraCore.Top + (fraCore.Height * 2) '=sBtnTop - fraReport.Height - sY8
   
   fraCoreHeader.Left = sX6
   fraCoreHeader.Top = sY6
   fraCoreHeader.Height = sBtnTop - fraCoreHeader.Top - sY8
   fraCoreHeader.Width = fraCore.Left - fraCoreHeader.Left - sX6
   
   
   btnCoreDescriptions.Left = Me.ScaleWidth - btnCoreDescriptions.Width - sX6 - sX8
   btnCoreDescriptions.Top = fraCore.Top + (sY6 * 3)
   
   btnPreview.Left = btnCoreDescriptions.Left
   btnPreview.Top = fraReport.Top + (sY6 * 3)
   
   dbgCoreHeader.Top = (sY8 * 2)
   dbgCoreHeader.Left = sX8
   dbgCoreHeader.Width = fraCoreHeader.Width - (sX8 * 2)
   dbgCoreHeader.Height = fraCoreHeader.Height - dbgCoreHeader.Top - sY8
   
   btnOK.Top = sBtnTop
   btnOK.Left = Me.ScaleWidth - btnOK.Width - sX6 - sX8
   
   btnAddNew.Top = sBtnTop
   btnAddNew.Left = sX6 'btnAddNew.Left + btnAddNew.Width + sX8
   
   btnEdit.Top = sBtnTop
   btnEdit.Left = btnAddNew.Left + btnAddNew.Width + sX8
   
   btnDelete.Top = sBtnTop
   btnDelete.Left = btnEdit.Left + btnEdit.Width + sX8
   
   cmdDiscuss.Top = sBtnTop
   cmdDiscuss.Left = fraCoreHeader.Left + fraCoreHeader.Width - cmdDiscuss.Width
   
   cmdDocs.Top = sBtnTop
   cmdDocs.Left = cmdDiscuss.Left - cmdDocs.Width - sX8
   
   cmdLessons.Top = sBtnTop
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - sX8
   
   cmdExportToExcel.Top = sBtnTop
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - sX8
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
Resume
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_CoreHeader Is Nothing Then
    rs_CoreHeader.Close
    Set rs_CoreHeader = Nothing
  End If
    
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetCoringData
'
'         .DetermineDepthScale
'
'         .DrawSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
    
End Sub


Private Sub GetGeologists()
Dim sSql As String
Dim rcSet As ADODB.Recordset
Dim i As Integer

   sGeos = ""
   
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      sSql = "SELECT DISTINCT SUBSTRING(People.FName, 1, 1) + SUBSTRING(' ', 1, 1) + People.SName AS Geologist, Seq" _
         & " FROM People INNER JOIN LU_Positions ON People.PositionID = LU_Positions.PositionID" _
         & " WHERE LU_Positions.PositionType = " & SqlChar("Geologist") & " AND WellID = " & SqlChar(Current.Well.ID)
      sSql = sSql & " ORDER BY Seq"
   Else
      sSql = "SELECT DISTINCT Left(People.FName, 1) + ' ' + People.SName AS Geologist, Seq"
      sSql = sSql & " FROM People INNER JOIN LU_Positions ON People.PositionID = LU_Positions.PositionID"
      sSql = sSql & " WHERE LU_Positions.PositionType = " & SqlChar("Geologist") & " AND WellID = " & SqlChar(Current.Well.ID)
      sSql = sSql & " ORDER BY Seq"
   End If
    
   RWEB_Open
   Set rcSet = New ADODB.Recordset
   rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rcSet.ActiveConnection = Nothing
   RWEB_Close

    If Not rcSet.EOF Then
        'rcSet.FindFirst "Date = #" & Format(ddate, "mm/dd/yyyy") & "#"
        'rcSet.MoveLast
        i = rcSet.RecordCount
        rcSet.MoveFirst
        sGeos = ""
        Do While Not rcSet.EOF
            sGeos = sGeos & rcSet.Fields("Geologist").value & "   "
            rcSet.MoveNext
        Loop
        sGeos = sGeos
    Else
        sGeos = ""
    End If

    If Not (rcSet Is Nothing) Then
        Set rcSet = Nothing
    End If
    
exit_sub:
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetGeologists"
    Resume exit_sub
End Sub

