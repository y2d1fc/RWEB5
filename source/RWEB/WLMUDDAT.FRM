VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLMudHeader 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Mud Data"
   ClientHeight    =   2985
   ClientLeft      =   1860
   ClientTop       =   1905
   ClientWidth     =   9075
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   41
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2985
   ScaleWidth      =   9075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   5955
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLMUDDAT.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   6990
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLMUDDAT.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   6420
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLMUDDAT.frx":07A7
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7560
      TabIndex        =   4
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   2520
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   2520
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Wireline Mud Data"
      Height          =   2295
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8775
      Begin TrueDBGrid80.TDBGrid dbgMudData 
         Height          =   1935
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   3413
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Date Mud Check"
         Columns(0).DataField=   "Date Mud Check"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Mud Name"
         Columns(1).DataField=   "Mud Name"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Date time Circ Stopped"
         Columns(2).DataField=   "Date Time Circ Stopped"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Circ Time (x)"
         Columns(3).DataField=   "Circ Time"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Mud Weight (x)"
         Columns(4).DataField=   "Mud Weight"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Rmf (x)"
         Columns(5).DataField=   "Rmf"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Rm (x)"
         Columns(6).DataField=   "Rm"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Rmc (x)"
         Columns(7).DataField=   "Rmc"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Comments"
         Columns(8).DataField=   "Comments"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   11
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=11"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2355"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2275"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=3545"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=3466"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8192"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=3704"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=3625"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=2143"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2064"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=1"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=1"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=1"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=9"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=1"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=10"
         Splits(0)._ColumnProps(49)=   "Column(8).Width=3889"
         Splits(0)._ColumnProps(50)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(8)._WidthInPix=3810"
         Splits(0)._ColumnProps(52)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(8)._ColStyle=0"
         Splits(0)._ColumnProps(54)=   "Column(8).Order=11"
         Splits(0)._ColumnProps(55)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(56)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(58)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(9).AllowSizing=0"
         Splits(0)._ColumnProps(60)=   "Column(9)._ColStyle=139777"
         Splits(0)._ColumnProps(61)=   "Column(9).FetchStyle=1"
         Splits(0)._ColumnProps(62)=   "Column(9).Order=1"
         Splits(0)._ColumnProps(63)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(64)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(65)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(66)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(67)=   "Column(10).AllowSizing=0"
         Splits(0)._ColumnProps(68)=   "Column(10)._ColStyle=139777"
         Splits(0)._ColumnProps(69)=   "Column(10).FetchStyle=1"
         Splits(0)._ColumnProps(70)=   "Column(10).Order=2"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=-1,.fontsize=825,.italic=0"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=173,.parent=2,.namedParent=175"
         _StyleDefs(21)  =   "FilterBarStyle:id=176,.parent=1,.namedParent=178"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=174,.parent=173"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=177,.parent=176"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=62,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=70,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=146,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=143,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=144,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=145,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=78,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=77,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=154,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=151,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=152,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=153,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=150,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=147,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=148,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=149,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=158,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=155,.parent=38,.alignment=3"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=156,.parent=39,.alignment=3"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=157,.parent=41"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=162,.parent=37,.alignment=0,.locked=0"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=159,.parent=38,.alignment=3"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=160,.parent=39,.alignment=3"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=161,.parent=41"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=167,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=164,.parent=38,.alignment=2"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=165,.parent=39,.alignment=2"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=166,.parent=41"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=171,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=168,.parent=38,.alignment=2"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=169,.parent=39,.alignment=2"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=170,.parent=41"
         _StyleDefs(78)  =   "Named:id=29:Normal"
         _StyleDefs(79)  =   ":id=29,.parent=0,.alignment=2"
         _StyleDefs(80)  =   "Named:id=30:Heading"
         _StyleDefs(81)  =   ":id=30,.parent=29,.alignment=2,.valignment=2,.bgcolor=&H8000000F&"
         _StyleDefs(82)  =   ":id=30,.fgcolor=&H80000012&,.wraptext=-1"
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
         _StyleDefs(95)  =   "Named:id=163:Lesson"
         _StyleDefs(96)  =   ":id=163,.parent=36,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(97)  =   "Named:id=172:Document"
         _StyleDefs(98)  =   ":id=172,.parent=163,.fgbmp=2"
         _StyleDefs(99)  =   "Named:id=175:RecordSelector"
         _StyleDefs(100) =   ":id=175,.parent=30"
         _StyleDefs(101) =   "Named:id=178:FilterBar"
         _StyleDefs(102) =   ":id=178,.parent=29"
         _StyleDefs(103) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(104) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(105) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(106) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(107) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(108) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(109) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(110) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(111) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(112) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(113) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(114) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(115) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(116) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(117) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(118) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(119) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(120) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(121) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(122) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(123) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(124) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(125) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(126) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(127) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(128) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(129) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(130) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(131) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(132) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
End
Attribute VB_Name = "frmWLMudHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Retval As Integer
Public DateMudCheck As Variant

Private lCurrentLoggingSuite As String
Private rs_MudData As ADODB.Recordset   ',  db As DAO.Database
Private DataChanged As Boolean

'UOM Conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim fNames() As Variant
Dim fEdit() As Variant
Dim fmt() As Variant
Dim fCols() As Variant

 



Private Sub HandleEmptyGrid()
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
    
    
    On Error GoTo err_handler
    
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
      
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_MudData.RecordCount = 0) And _
            (frmWLMudHeader.Visible) Then
        If bWriteOK And modMain.blnWriteLogging Then
          ' We'll prompt the user
            If (MsgBox("There are no Mud Records. Add Mud Data?", vbYesNo, "No Mud Data") = vbYes) Then
                btnAdd.SetFocus
                SendKeys "~"
            Else
               'Unload Me
               btnOK.SetFocus
               SendKeys "~"
            End If
       Else
         MsgBox "There are no Mud records.", vbOKOnly
         btnOK_Click
       End If
       
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub
  
End Sub
Private Sub btnAdd_Click()

    Dim newPKey As String
    Dim i As Integer
    Dim lbl As String
    Dim X As Variant
    Dim bNoPrevious As Boolean
    
    
    On Error GoTo err_handler
    
    If rs_MudData.RecordCount = 0 Then
      bNoPrevious = True
      DateMudCheck = Null
    Else
      bNoPrevious = False
      DateMudCheck = rs_MudData!Date_Mud_Check
    End If
    
  ' Add Mud Data
    Load frmWLMudData
    frmWLMudData.InitialiseAdd
    SendCaptionInfo
    
        
  ' Show the form
    frmWLMudData.Show vbModal
    
    If frmWLMudData.Retval = ok Then
    ' Add the data in here
      With rs_MudData
        .AddNew
             
        On Error Resume Next
TryAgain:
        newPKey = CreateGUID
        !WMAuto = newPKey
        If Err.Number = -2147217887 Then
           Err.Clear
           GoTo TryAgain
        End If
    
        On Error GoTo err_handler
        
   
        ![WHAuto] = lCurrentLoggingSuite
        
        ReceiveMudData
        
      End With
        
        
      rs_MudData.Update
      DataChanged = True
      DoBatchUpdate
      
      MaxRow = rs_MudData.RecordCount
      dbgMudData.ReBind
     'rs_MudData.Bookmark = rs_MudData.LastModified
      If MaxRow > 0 Then
        rs_MudData.MoveLast
        dbgMudData.Bookmark = MakeBookmark(rs_MudData.AbsolutePosition)
      End If
    
    End If
    
    btnDelete.Enabled = (bWriteOK And modMain.blnWriteLogging) And (MaxRow > 0)
    Unload frmWLMudData
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
    Resume Next 'exit_sub
    
End Sub
Private Sub ReceiveMudData()

Dim i As Integer
Dim lbl As String
Dim X As Variant

      On Error GoTo err_handler
  
        
      With rs_MudData
        
        DataChanged = False
        
        If frmWLMudData.dtpDateMudCheck.DataChanged Then
          !Date_Mud_Check = frmWLMudData.dtpDateMudCheck.value
          DataChanged = True
        End If
        
        If frmWLMudData.txtMudName.DataChanged Then
          !Mud_Name = frmWLMudData.txtMudName.Text
          DataChanged = True
        End If
        
        If frmWLMudData.txtMudType.DataChanged Then
          !Mud_Type = frmWLMudData.txtMudType.Text
          DataChanged = True
        End If
        
        If frmWLMudData.txtSampleFrom.DataChanged Then
          !Sample_From = frmWLMudData.txtSampleFrom.Text
          DataChanged = True
        End If
        
        If frmWLMudData.dtpDateTimeCircStopped.DataChanged Then
            If Not IsNull(frmWLMudData.dtpDateTimeCircStopped.value) Then
               !Date_Time_Circ_Stopped = Format(frmWLMudData.dtpDateTimeCircStopped.value, "dd-Mmm-yyyy HH:mm")
            Else
               .Fields("Date_Time_Circ_Stopped").value = Null
            End If
            DataChanged = True
        End If
        
        If frmWLMudData.txtMudpH.DataChanged Then
          !Mud_pH = IIf(Len(frmWLMudData.txtMudpH.Text) = 0, Null, _
             frmWLMudData.txtMudpH.Text)
          DataChanged = True
        End If
        
        If frmWLMudData.txtEstimatedRmf.DataChanged Then
          !Estimated_Rmf = IIf(Len(frmWLMudData.txtEstimatedRmf.Text) = 0, Null, _
            frmWLMudData.txtEstimatedRmf.Text)
          DataChanged = True
        End If
          
        If frmWLMudData.txtEsterWaterRatio.DataChanged Then
          !Ester_Water_Ratio = frmWLMudData.txtEsterWaterRatio.Text
          DataChanged = True
        End If
        
        If frmWLMudData.txtTracerName.DataChanged Then
          !TracerName = frmWLMudData.txtTracerName.Text
          DataChanged = True
        End If
        
        If frmWLMudData.txtComments.DataChanged Then
          ![Comments] = frmWLMudData.txtComments
          DataChanged = True
        End If
        
               
  '     UOM conversions for input
        For i = LBound(fNames) To UBound(fNames)
          lbl = "txt" & fEdit(i)
          If frmWLMudData.Controls(lbl).DataChanged Then
            Set fld = .Fields(fNames(i))
            X = frmWLMudData.Controls(lbl).Text
            .Fields(fNames(i)) = cu.storeY(stbl, fld.Name, X)
            DataChanged = True
          End If
        Next
        
    End With
        
        
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ReceiveMudData"
  Resume exit_sub
  
End Sub
Private Sub btnDelete_Click()
    
    On Error GoTo err_handler
    
    Dim rsDummy As ADODB.Recordset
    Dim dummy As Integer
    Dim bm As String
    Dim sSql As String
    Dim sMessage As String
    Dim i As Integer
    Dim dDateMudCheck As Date
    Dim bm_next As Variant
    Dim rpos As Long
    
    Screen.MousePointer = vbHourglass
    
    ShowStatus ("Deleting Logging Suite records...")
    rpos = IndexFromBookmark(dbgMudData.GetBookmark(0), 0)
    dDateMudCheck = rs_MudData!Date_Mud_Check
    If rpos >= abs_Start Then
        If (MsgBox("Delete this Mud Record?", vbYesNo + vbQuestion, "Delete Mud Data") = vbYes) Then
            ' Check Wireline_Run_Table to make sure that no runs
            ' have the associated mud check data for this run.
            
            lCurrentLoggingSuite = frmLoggingSuite.lSuite
            
            sSql = "SELECT Run_Number, Tool_String " _
            & " FROM Wireline_Run_Table" _
            & " WHERE WMAuto = " & SqlChar(rs_MudData.Fields("WMAuto").value) _
            & " ORDER BY Run_Number"
            
            '   Set rsDummmy = db.OpenRecordset(sSQL, dbOpenForwardOnly)
            '   If Not rsDummmy.EOF Then
            
            Set rsDummy = New ADODB.Recordset
            rsDummy.CursorLocation = adUseClient
            RWEB_Open
            rsDummy.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set rsDummy.ActiveConnection = Nothing
            RWEB_Close
        
            If rsDummy.RecordCount > 0 Then
                sMessage = ""
                Do While Not rsDummy.EOF
                    sMessage = sMessage & "  Run_Number " & rsDummy.Fields("Run_Number").value _
                        & "  " & rsDummy!Tool_String & vbCrLf
                    rsDummy.MoveNext
                Loop
                i = MsgBox("The Following records are associated with this Mud record. Please delete these first." _
                   & vbCrLf & sMessage, vbOKOnly + vbExclamation, "Delete Mud Data")
                
                rsDummy.Close
                Set rsDummy = Nothing
                Screen.MousePointer = vbDefault
                ShowStatus ("")
            
            Else
        
                rsDummy.Close
                Set rsDummy = Nothing
            
                rs_MudData.AbsolutePosition = rpos
                rs_MudData.Delete
                DataChanged = True
                DoBatchUpdate
                
                Screen.MousePointer = vbDefault
                ShowStatus ("")
                
                MaxRow = rs_MudData.RecordCount
                dbgMudData.ReBind
                btnDelete.Enabled = (bWriteOK And modMain.blnWriteLogging) And (MaxRow > 0)
                If rs_MudData.RecordCount > 0 Then
                  If MaxRow < rpos Then
                    rs_MudData.MoveLast
                    dbgMudData.Bookmark = MakeBookmark(rs_MudData.AbsolutePosition)
                  Else
                    dbgMudData.ApproxCount = MaxRow
                  End If
                Else
                    HandleEmptyGrid
                End If
            
            End If
        
        End If
    End If

   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume Next 'exit_sub
    
End Sub

Private Sub btnEdit_Click()
On Error GoTo err_handler
    
  ' Dim rsClone As adodb.Recordset
    Dim bNoPrevious As Boolean
    Dim lThisSeq As String
    Dim sSql As String
    Dim bm As Variant
    Dim sCap As String
    Dim i As Integer
    Dim ctl As Control
    Dim lbl As String
    Dim X As Variant
    
    
    DateMudCheck = rs_MudData!Date_Mud_Check
    
  ' Edit cutting
    Load frmWLMudData
    SendCaptionInfo
    
  ' Set initial textboxes here
    With frmWLMudData
      .dtpDateMudCheck.value = IIf(IsNull(rs_MudData!Date_Mud_Check), Empty, rs_MudData!Date_Mud_Check)
      .txtMudType.Text = IIf(IsNull(rs_MudData!Mud_Type), "", rs_MudData!Mud_Type)
      .txtMudName.Text = IIf(IsNull(rs_MudData!Mud_Name), "", rs_MudData!Mud_Name)
      .txtMudpH.Text = IIf(IsNull(rs_MudData!Mud_pH), "", rs_MudData!Mud_pH)
      .txtEsterWaterRatio.Text = IIf(IsNull(rs_MudData!Ester_Water_Ratio), "", rs_MudData!Ester_Water_Ratio)
      .dtpDateTimeCircStopped.value = IIf(IsNull(rs_MudData!Date_Time_Circ_Stopped), Empty, rs_MudData!Date_Time_Circ_Stopped)
      .txtSampleFrom.Text = IIf(IsNull(rs_MudData!Sample_From), "", rs_MudData!Sample_From)
      .dtpDateTimeCircStopped.value = IIf(IsNull(rs_MudData!Date_Time_Circ_Stopped), Empty, rs_MudData!Date_Time_Circ_Stopped)
      .txtComments.Text = IIf(IsNull(rs_MudData![Comments]), "", rs_MudData![Comments])
      .txtTracerName.Text = IIf(IsNull(rs_MudData![TracerName]), "", rs_MudData![TracerName])
      .txtTracerName.Text = IIf(IsNull(rs_MudData![TracerName]), "", rs_MudData![TracerName])
      .txtEstimatedRmf.Text = IIf(IsNull(rs_MudData![Estimated_Rmf]), "", rs_MudData![Estimated_Rmf])
      
'     UOM conversions for display
      For i = LBound(fNames) To UBound(fNames)
        Set fld = rs_MudData.Fields(fNames(i))
        lbl = "txt" & fEdit(i)
        X = cu.getX(stbl, fld.Name, fld.value)
        .Controls(lbl).Text = Format(X, fmt(i))
      Next

    End With
    
    lThisSeq = rs_MudData![WMAuto]
    
  ' Show the form
    frmWLMudData.InitialiseEdit
    frmWLMudData.Show vbModal
    
    If frmWLMudData.Retval = ok Then
    ' Add the data in here
      
      ReceiveMudData
        
      If DataChanged Then
         
        'lThisSeq = rs_MudData![Sequence]
         rs_MudData.Update
         bm = rs_MudData.Bookmark
         DoBatchUpdate
         dbgMudData.ReBind
       ' rs_MudData.Bookmark = rs_MudData.LastModified
         rs_MudData.Bookmark = bm
         dbgMudData.Bookmark = MakeBookmark(rs_MudData.AbsolutePosition)
      End If
    End If
    
    Unload frmWLMudData
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
    Resume exit_sub
        
End Sub
Private Sub btnOK_Click()
  
    On Error GoTo err_handler
    
    DoBatchUpdate
    Unload Me
     
  
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & "btnOK_Click"
    Resume exit_sub
    
End Sub

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
    sSql = "SELECT WMAuto, WHAuto, Date_Mud_Check, Mud_Type, Mud_Name, Mud_Viscosity, " _
      & "Mud_Weight, Mud_Fluid_Loss, Mud_pH, Mud_PV, Mud_YP, Mud_Solids_pc, " _
      & "Mud_KCL_pc, Mud_Salinity, Mud_Chlorides, Mud_NaCl_Eqv, Mud_Barite_pc, " _
      & "Estimated_Rmf, Electrical_Stability, Ester_Water_Ratio, WP_Salinity, WP_CaCl2, " _
      & "TracerName, TracerValue, Hot_Mud_Weight, Sample_From, Date_Time_Circ_Stopped, " _
      & "Circ_Time, Rm, Rmf , Rmc, Rm_Temp, Rmf_Temp, Rmc_Temp, " _
      & "Comments, L.LLSourceId, D.SourceID " _
      & " FROM (Wireline_Mud_Table " _
      & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Mud_Table.WMAuto = L.LLSourceId) " _
      & " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Mud_Table.WMAuto = D.SourceId " _
      & " WHERE WHAuto = " & SqlChar(lCurrentLoggingSuite) _
      & " ORDER BY Wireline_Mud_Table.Date_Mud_Check"
      
    Set rs_MudData = Nothing
    Set rs_MudData = New ADODB.Recordset
    rs_MudData.CursorLocation = adUseClient
    RWEB_Open
    rs_MudData.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_MudData.Properties.Item("Unique Table") = "Wireline_Mud_Table"
    rs_MudData.Properties("Update Criteria") = adCriteriaKey
    Set rs_MudData.ActiveConnection = Nothing
    RWEB_Close
    
    MaxRow = rs_MudData.RecordCount
    MaxCol = 11
    
    dbgMudData.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_MudData.MoveFirst
            rs_MudData.Find "WMAuto = " & SqlChar(RecordId)
            If rs_MudData.EOF Then rs_MudData.MoveLast
        Else
            rs_MudData.MoveLast
        End If
        dbgMudData.Bookmark = MakeBookmark(rs_MudData.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
End Sub

Private Sub DoBatchUpdate()
   On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open
        Set rs_MudData.ActiveConnection = cnRweb
        rs_MudData.UpdateBatch
        Set rs_MudData.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False
    End If
  
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
    Resume exit_sub
    
End Sub



Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(dbgMudData.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_MudData.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_MudData.Fields("WMAuto").value
        frm.SourceTableName = "Wireline_Mud_Table"

        frm.SourceTitle = "Mud Data"
        frm.SourceItem = rs_MudData.Fields("Date_Mud_Check").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_MudData.Fields("WMAuto").value
    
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
   
   sExportFileName = "Logging_Mud"
   Call ConvertGridToExcel(Me, dbgMudData, sLocalPath, sExportFileName)
   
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

    rpos = IndexFromBookmark(dbgMudData.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_MudData.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_MudData.Fields("WMAuto").value
        frm.SourceTableName = "Wireline_Mud_Table"

        frm.SourceTitle = "Mud Data"
        frm.SourceItem = rs_MudData.Fields("Date_Mud_Check").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_MudData.Fields("WMAuto").value
    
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

Private Sub dbgMudData_DblClick()
    If dbgMudData.Bookmark = 0 Then Exit Sub
    Select Case dbgMudData.Col
        Case 9
            cmdLessons_Click
        Case 10
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub dbgMudData_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    Dim tmpstyle As TrueDBGrid80.StyleDisp
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_MudData.AbsolutePosition = rpos
        
        If Col = 9 Then
            If Not IsNull(rs_MudData.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgMudData.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgMudData.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 10 Then
            If Not IsNull(rs_MudData.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgMudData.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgMudData.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        
    Set tmpstyle = Nothing

End Sub

Private Sub dbgMudData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  rpos = IndexFromBookmark(dbgMudData.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_MudData.AbsolutePosition = rpos
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgMudData_RowColChange"
  Resume exit_sub
  
End Sub
Private Sub dbgMudData_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  rpos = IndexFromBookmark(dbgMudData.GetBookmark(0), abs_Start)
  If rpos >= abs_Start Then _
    rs_MudData.AbsolutePosition = rpos
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgMudData_SelChange"
  Resume exit_sub
  
End Sub
Private Sub dbgMudData_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
      dbgMudData.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".bgMudData_UnboundReadDataEx"
  Resume exit_sub

End Sub



Private Sub Form_Activate()
    HandleEmptyGrid
End Sub

Private Sub SendCaptionInfo()
Dim sCap As String
Dim i As Integer
Dim ctl As Control
Dim lbl As String
Dim bResDone As Boolean
Dim bTempDone As Boolean
    
On Error GoTo err_handler
    
    
  bResDone = False
  bTempDone = False
  
' Send the current caption information to the Add/Edit screen
  With frmWLMudData
    
    For i = LBound(fEdit) To UBound(fEdit)
      
      Set fld = rs_MudData.Fields(fNames(i))
      
      If (fld.Name = "Rm" Or fld.Name = "Rmf" Or fld.Name = "Rmc") Then
        If Not bResDone Then
          lbl = "lblResistivity"
          Set ctl = .Controls(lbl)
          sCap = ctl.Caption
          ctl.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
          bResDone = True
        End If
      ElseIf (fld.Name = "Rm_Temp" Or fld.Name = "Rmf_Temp" Or fld.Name = "Rmc_Temp") Then
        If Not bTempDone Then
          lbl = "lblTemperature"
          Set ctl = .Controls(lbl)
          sCap = ctl.Caption
          ctl.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
          bTempDone = True
        End If
      Else
        lbl = "lbl" & fEdit(i)
        Set ctl = .Controls(lbl)
        sCap = ctl.Caption
        ctl.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      End If
      
      
      
    Next
    
  End With
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long, savebm As Variant
Dim X As Variant
Dim sRes As String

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
        savebm = rs_MudData.Bookmark
        On Error GoTo err_handler
        
        rs_MudData.AbsolutePosition = index
    
        Select Case Col
            Case 0
              GetUserData = Format(rs_MudData!Date_Mud_Check, "dd-Mmm-yyyy")
            Case 1
              GetUserData = rs_MudData!Mud_Name
            Case 2
              GetUserData = Format(rs_MudData!Date_Time_Circ_Stopped, "dd-Mmm-yyyy HH:nn")
            Case 3
              Set fld = rs_MudData.Fields("Circ_Time")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 4
              Set fld = rs_MudData.Fields("Mud_Weight")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 5
              GetUserData = rs_MudData![Rmf]
              Set fld = rs_MudData.Fields("Rmf")
              X = cu.getX(stbl, fld.Name, fld.value)
              sRes = Format(X, "0.00")
              Set fld = rs_MudData![Rmf_Temp]
              X = cu.getX(stbl, fld.Name, fld.value)
              sRes = sRes & " @ " & Format(X, "0.00") & " " & cu.Label
              GetUserData = sRes
            Case 6
              Set fld = rs_MudData.Fields("Rm")
              X = cu.getX(stbl, fld.Name, fld.value)
              sRes = Format(X, "0.00")
              Set fld = rs_MudData![Rm_Temp]
              X = cu.getX(stbl, fld.Name, fld.value)
              sRes = sRes & " @ " & Format(X, "0.00") & " " & cu.Label
              GetUserData = sRes
            Case 7
              Set fld = rs_MudData.Fields("Rmc")
              X = cu.getX(stbl, fld.Name, fld.value)
              sRes = Format(X, "0.00")
              Set fld = rs_MudData![Rmc_Temp]
              X = cu.getX(stbl, fld.Name, fld.value)
              sRes = sRes & " @ " & Format(X, "0.00") & " " & cu.Label
              GetUserData = sRes
            Case 8
              GetUserData = rs_MudData![Comments]
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_MudData.Bookmark = savebm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
      Unload Me
  End If
  Resume exit_function
End Function

Private Sub Form_Load()
Dim sSql As String
Dim sCap As String
Dim i As Integer
    
   On Error GoTo err_handler
    
   FontFormControls Me
   
'   set units conversion object
    Set cu = frmLoggingSuite.cu
    stbl = "Wireline_Mud_Table"
    
'   Initialise UOM Conversion arrays:-
    fNames = Array("Mud_Viscosity", "Mud_Weight", "Mud_Fluid_Loss", "Mud_PV", _
      "Mud_YP", "Mud_Solids_pc", "Mud_KCL_pc", "Mud_Salinity", "Mud_Chlorides", _
      "Mud_NaCl_Eqv", "Mud_Barite_pc", "Electrical_Stability", "WP_Salinity", _
      "WP_CaCl2", "TracerValue", "Hot_Mud_Weight", "Circ_Time", "Rm", "Rmf", _
      "Rmc", "Rm_Temp", "Rmf_Temp", "Rmc_Temp")
      
    fCols = Array(16, 1, 18, 17, 19)
    
    fEdit = Array("MudViscosity", "MudWeight", "MudFluidLoss", "MudPV", _
      "MudYP", "MudSolidspc", "MudKCLpc", "MudSalinity", "MudChlorides", _
      "MudNaCLEquiv", "MudBaritepc", "ElectricalStability", "WaterPhaseSalinity", _
      "WaterPhaseCaCL2", "TracerValue", "HotMudWeight", "CirculationTime", "Rm", "Rmf", _
      "Rmc", "RmTemp", "RmfTemp", "RmcTemp")
                                                            
    fmt = Array("0.00", "0.00", "0.00", "0.00", _
                "0.00", "0", "0", "0", "0", _
                "0", "0.00", "0", "0", _
                "0", "0.00", "0.00", "0.00", "0.00", "0.00", _
                "0.00", "0.00", "0.00", "0.00")                     '..format decimals
      
    
    lCurrentLoggingSuite = frmLoggingSuite.lSuite
    DataChanged = False
      
    SetupGridRecordSet
    
    'Lessons Learnt Code
    dbgMudData.Columns(9).Width = 21 * Screen.TwipsPerPixelX
    dbgMudData.Columns(9).HeadingStyle.ForegroundPicture = dbgMudData.Styles("Lesson").ForegroundPicture
    dbgMudData.Columns(9).HeadingStyle.ForegroundPicturePosition = dbgMudData.Styles("Lesson").ForegroundPicturePosition
    dbgMudData.Columns(9).HeadingStyle.TransparentForegroundPicture = True
  
    dbgMudData.Columns(10).Width = 21 * Screen.TwipsPerPixelX
    dbgMudData.Columns(10).HeadingStyle.ForegroundPicture = dbgMudData.Styles("Document").ForegroundPicture
    dbgMudData.Columns(10).HeadingStyle.ForegroundPicturePosition = dbgMudData.Styles("Document").ForegroundPicturePosition
    dbgMudData.Columns(10).HeadingStyle.TransparentForegroundPicture = True

'   Annotate units on grid headings
    For i = LBound(fCols) To UBound(fCols)
      Set fld = rs_MudData.Fields(fNames(fCols(i)))
      sCap = dbgMudData.Columns(i + 3).Caption
      dbgMudData.Columns(i + 3).Caption = Mid(sCap, 1, InStr(sCap, _
        "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    Next
   
    btnAdd.Enabled = bWriteOK And modMain.blnWriteLogging
    btnDelete.Enabled = bWriteOK And modMain.blnWriteLogging
    
    If (Not bWriteOK) Or (Not modMain.blnWriteLogging) Then
      btnEdit.Caption = "&View..."
    End If
    btnEdit.Enabled = True 'bWriteOK    'Allow View access
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_MudData Is Nothing Then
    rs_MudData.Close
    Set rs_MudData = Nothing
  End If
  
' db.Close
  
  refreshWellSketch
  
End Sub

Private Sub refreshWellSketch()
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetLoggingData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

End Sub
