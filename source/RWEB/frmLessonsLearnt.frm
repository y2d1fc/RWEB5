VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLessonsLearned 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Well Events Form"
   ClientHeight    =   6375
   ClientLeft      =   1290
   ClientTop       =   2745
   ClientWidth     =   12000
   ControlBox      =   0   'False
   HelpContextID   =   17
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6375
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   9585
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLessonsLearnt.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   9990
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLessonsLearnt.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnReports 
      Caption         =   "Reports..."
      Height          =   375
      Left            =   4605
      TabIndex        =   12
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10680
      TabIndex        =   4
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1500
      TabIndex        =   2
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   5880
      Width           =   1095
   End
   Begin VB.Frame fraLessonsLearnt 
      Caption         =   "Well Events for (S) (I)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5715
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   11775
      Begin VB.Frame fraWellView 
         Caption         =   "Well View"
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
         Left            =   8160
         TabIndex        =   5
         Top             =   120
         Width           =   3495
         Begin VB.OptionButton optView 
            Caption         =   "SideTrack Section Only"
            Height          =   195
            Index           =   0
            Left            =   30
            TabIndex        =   7
            Top             =   300
            Value           =   -1  'True
            Width           =   1995
         End
         Begin VB.OptionButton optView 
            Caption         =   "Entire Well"
            Height          =   195
            Index           =   1
            Left            =   2340
            TabIndex        =   6
            Top             =   300
            Width           =   1095
         End
      End
      Begin VB.Frame fraSourceView 
         Caption         =   "(S) View"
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
         Left            =   5820
         TabIndex        =   13
         Top             =   120
         Width           =   5835
         Begin VB.OptionButton optSourceView 
            Caption         =   "All (S) items for Well"
            Height          =   405
            Index           =   1
            Left            =   3000
            TabIndex        =   15
            Top             =   180
            Width           =   2805
         End
         Begin VB.OptionButton optSourceView 
            Caption         =   "(S) (I) Only"
            Height          =   405
            Index           =   0
            Left            =   120
            TabIndex        =   14
            Top             =   180
            Value           =   -1  'True
            Width           =   2805
         End
      End
      Begin VB.OptionButton optShow 
         Caption         =   "Show All"
         Height          =   285
         Index           =   2
         Left            =   3150
         TabIndex        =   11
         Top             =   450
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optShow 
         Caption         =   "Show Complete"
         Height          =   285
         Index           =   1
         Left            =   1710
         TabIndex        =   10
         Top             =   450
         Width           =   1695
      End
      Begin VB.OptionButton optShow 
         Caption         =   "Show Outstanding"
         Height          =   285
         Index           =   0
         Left            =   90
         TabIndex        =   9
         Top             =   450
         Width           =   1665
      End
      Begin TrueDBGrid80.TDBGrid DataGrid 
         Height          =   4815
         Left            =   120
         TabIndex        =   8
         Top             =   780
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   8493
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "LLID"
         Columns(0).DataField=   "LLID"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "LLWellID"
         Columns(1).DataField=   "LLWellID"
         Columns(1).NumberFormat=   "Standard"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "LLHoleID"
         Columns(2).DataField=   "LLHoleID"
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Hole"
         Columns(3).DataField=   "WellType"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Problem Date"
         Columns(6).DataField=   "LLDate"
         Columns(6).NumberFormat=   "Medium Date"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Primary Category"
         Columns(7).DataField=   "CatName"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Main Category"
         Columns(8).DataField=   "CatMainName"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Minor Category"
         Columns(9).DataField=   "CatMinorName"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Depth (x)"
         Columns(10).DataField=   "LLDepth"
         Columns(10).NumberFormat=   "General Number"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Problem"
         Columns(11).DataField=   "LLProblemTitle"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   12
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   953
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=12"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=370"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=291"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).AllowSizing=0"
         Splits(0)._ColumnProps(6)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(7)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=291"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=212"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1).AllowSizing=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(15)=   "Column(1).Visible=0"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=185"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=106"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(23)=   "Column(2).Visible=0"
         Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(25)=   "Column(3).Width=1508"
         Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=1429"
         Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(30)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(31)=   "Column(3).Merge=1"
         Splits(0)._ColumnProps(32)=   "Column(4).Width=476"
         Splits(0)._ColumnProps(33)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(4)._WidthInPix=397"
         Splits(0)._ColumnProps(35)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(36)=   "Column(4).AllowSizing=0"
         Splits(0)._ColumnProps(37)=   "Column(4)._ColStyle=139777"
         Splits(0)._ColumnProps(38)=   "Column(4).FetchStyle=1"
         Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(40)=   "Column(5).Width=423"
         Splits(0)._ColumnProps(41)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(42)=   "Column(5)._WidthInPix=344"
         Splits(0)._ColumnProps(43)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(44)=   "Column(5).AllowSizing=0"
         Splits(0)._ColumnProps(45)=   "Column(5)._ColStyle=139777"
         Splits(0)._ColumnProps(46)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(47)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(48)=   "Column(6).Width=1958"
         Splits(0)._ColumnProps(49)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(6)._WidthInPix=1879"
         Splits(0)._ColumnProps(51)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(52)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(53)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(54)=   "Column(7).Width=2566"
         Splits(0)._ColumnProps(55)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(7)._WidthInPix=2487"
         Splits(0)._ColumnProps(57)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(58)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(59)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(60)=   "Column(8).Width=2249"
         Splits(0)._ColumnProps(61)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(62)=   "Column(8)._WidthInPix=2170"
         Splits(0)._ColumnProps(63)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(64)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(65)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(66)=   "Column(9).Width=2328"
         Splits(0)._ColumnProps(67)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(9)._WidthInPix=2249"
         Splits(0)._ColumnProps(69)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(70)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(71)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(72)=   "Column(10).Width=1746"
         Splits(0)._ColumnProps(73)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(74)=   "Column(10)._WidthInPix=1667"
         Splits(0)._ColumnProps(75)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(76)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(77)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(78)=   "Column(11).Width=6509"
         Splits(0)._ColumnProps(79)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(80)=   "Column(11)._WidthInPix=6429"
         Splits(0)._ColumnProps(81)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(82)=   "Column(11)._ColStyle=8192"
         Splits(0)._ColumnProps(83)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(84)=   "Column(11).Order=12"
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
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33,.wraptext=0"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.alignment=2,.bold=-1,.fontsize=825"
         _StyleDefs(11)  =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=148,.parent=2,.namedParent=150"
         _StyleDefs(21)  =   "FilterBarStyle:id=151,.parent=1,.namedParent=153"
         _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2,.alignment=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=149,.parent=148"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=152,.parent=151"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=58,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=57,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=70,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=118,.parent=37"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=115,.parent=38"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=116,.parent=39"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=117,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=147,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=144,.parent=38,.alignment=2"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=145,.parent=39,.alignment=2"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=146,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=134,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   ":id=134,.transparentBmp=-1"
         _StyleDefs(56)  =   "Splits(0).Columns(5).HeadingStyle:id=131,.parent=38,.alignment=2"
         _StyleDefs(57)  =   "Splits(0).Columns(5).FooterStyle:id=132,.parent=39,.alignment=2"
         _StyleDefs(58)  =   "Splits(0).Columns(5).EditorStyle:id=133,.parent=41"
         _StyleDefs(59)  =   "Splits(0).Columns(6).Style:id=102,.parent=37"
         _StyleDefs(60)  =   "Splits(0).Columns(6).HeadingStyle:id=99,.parent=38"
         _StyleDefs(61)  =   "Splits(0).Columns(6).FooterStyle:id=100,.parent=39"
         _StyleDefs(62)  =   "Splits(0).Columns(6).EditorStyle:id=101,.parent=41"
         _StyleDefs(63)  =   "Splits(0).Columns(7).Style:id=130,.parent=37"
         _StyleDefs(64)  =   "Splits(0).Columns(7).HeadingStyle:id=127,.parent=38"
         _StyleDefs(65)  =   "Splits(0).Columns(7).FooterStyle:id=128,.parent=39"
         _StyleDefs(66)  =   "Splits(0).Columns(7).EditorStyle:id=129,.parent=41"
         _StyleDefs(67)  =   "Splits(0).Columns(8).Style:id=126,.parent=37"
         _StyleDefs(68)  =   "Splits(0).Columns(8).HeadingStyle:id=123,.parent=38"
         _StyleDefs(69)  =   "Splits(0).Columns(8).FooterStyle:id=124,.parent=39"
         _StyleDefs(70)  =   "Splits(0).Columns(8).EditorStyle:id=125,.parent=41"
         _StyleDefs(71)  =   "Splits(0).Columns(9).Style:id=122,.parent=37"
         _StyleDefs(72)  =   "Splits(0).Columns(9).HeadingStyle:id=119,.parent=38"
         _StyleDefs(73)  =   "Splits(0).Columns(9).FooterStyle:id=120,.parent=39"
         _StyleDefs(74)  =   "Splits(0).Columns(9).EditorStyle:id=121,.parent=41"
         _StyleDefs(75)  =   "Splits(0).Columns(10).Style:id=106,.parent=37"
         _StyleDefs(76)  =   "Splits(0).Columns(10).HeadingStyle:id=103,.parent=38"
         _StyleDefs(77)  =   "Splits(0).Columns(10).FooterStyle:id=104,.parent=39"
         _StyleDefs(78)  =   "Splits(0).Columns(10).EditorStyle:id=105,.parent=41"
         _StyleDefs(79)  =   "Splits(0).Columns(11).Style:id=86,.parent=37,.alignment=0,.wraptext=-1"
         _StyleDefs(80)  =   ":id=86,.locked=-1"
         _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=83,.parent=38,.alignment=3"
         _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=85,.parent=41"
         _StyleDefs(84)  =   "Named:id=29:Normal"
         _StyleDefs(85)  =   ":id=29,.parent=0"
         _StyleDefs(86)  =   "Named:id=30:Heading"
         _StyleDefs(87)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(88)  =   ":id=30,.wraptext=-1"
         _StyleDefs(89)  =   "Named:id=31:Footing"
         _StyleDefs(90)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(91)  =   "Named:id=32:Selected"
         _StyleDefs(92)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(93)  =   "Named:id=33:Caption"
         _StyleDefs(94)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(95)  =   "Named:id=34:HighlightRow"
         _StyleDefs(96)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(97)  =   "Named:id=35:EvenRow"
         _StyleDefs(98)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(99)  =   "Named:id=36:OddRow"
         _StyleDefs(100) =   ":id=36,.parent=29"
         _StyleDefs(101) =   "Named:id=143:Document"
         _StyleDefs(102) =   ":id=143,.parent=36,.locked=-1,.transparentBmp=0,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(103) =   "Named:id=150:RecordSelector"
         _StyleDefs(104) =   ":id=150,.parent=30"
         _StyleDefs(105) =   "Named:id=153:FilterBar"
         _StyleDefs(106) =   ":id=153,.parent=29"
         _StyleDefs(107) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(108) =   "bmp(1):id=1,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(109) =   "bmp(2):id=1,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(110) =   "bmp(3):id=1,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(111) =   "bmp(4):id=1,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(112) =   "bmp(5):id=1,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(113) =   "bmp(6):id=1,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(114) =   "bmp(7):id=1,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(115) =   "bmp(8):id=1,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(116) =   "bmp(9):id=1,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(117) =   "bmp(10):id=1,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(118) =   "bmp(11):id=1,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(119) =   "bmp(12):id=1,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(120) =   "bmp(13):id=1,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(121) =   "bmp(14):id=1,//8A//8A//8A/w=="
      End
   End
End
Attribute VB_Name = "frmLessonsLearned"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 17
Option Explicit

#If False Then
   Dim value
   Dim index
#End If

Private rsData As ADODB.Recordset
Private DataChanged As Boolean
Private mvarHoleID As String
Private mvarWellID As String
Private cu As PDSIUOM.UOM
Private mvarSourceKeyId As String
Private mvarSourceTableName As String
Private mvarFilterClause As String
Private mvarSourceItem As String
Private mvarSourceTitle As String
Private mvarMode As Integer

Private Const C_MODE_VIEW = 0
Private Const C_MODE_EDIT = 1
'YFC 20241123 Update Name Lesson Learned Become Well Events Text
Private Const C_FRAME_CAP = "Well Events for "

Public Property Let EditMode(vData As Integer)
    mvarMode = vData
End Property

Public Property Let SourceTitle(vData As String)
    mvarSourceTitle = vData
End Property

Public Property Let SourceItem(vData As String)
    mvarSourceItem = vData
End Property

Public Property Let Well(vData As String)
    mvarWellID = vData
End Property

Public Property Let Hole(vData As String)
    mvarHoleID = vData
End Property

Public Property Let SourceKeyId(vData As String)
    mvarSourceKeyId = vData
End Property

Public Property Let SourceTableName(vData As String)
    mvarSourceTableName = vData
End Property

Public Property Let FilterClause(vData As String)
    mvarFilterClause = vData
End Property

Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
    
        
    sSql = "SELECT  LL.LLID, LL.LLWellID, " & _
            "LL.LLHoleID, LL.LLSourceID, LLSourceName, S.WellType as Hole, " & _
            "LL.LLDate, PR.CatName, MA.CatMainName, MI.CatMinorName, " & _
            "LL.LLDepth , LL.LLProblemTitle, LL.LLImpactOnOpsID, D.SourceId " & _
            "FROM ((((Lessons_Learnt LL LEFT JOIN tblSideTrack S ON LL.LLHoleID = S.HoleID) " & _
            "INNER JOIN LU_Cat_Minor MI ON LL.LLCatMinorId = MI.CatMinorId) " & _
            "LEFT JOIN LU_Cat_Main MA on MI.CatMainId = MA.CatMainID) " & _
            "LEFT JOIN LU_Cat_Primary PR on MI.CatId = PR.CatId) " & _
            "Left Join (Select Distinct SourceId from Linked_Docs) D on LL.LLID = D.SourceId " _

    
    If mvarSourceKeyId = "" Then
    
        
        
        'If SideTrack View only selected then base SQL on HoleID
        If optView(0).value = True Then
            sSql = sSql & " WHERE LLHoleID = " & SqlChar(mvarHoleID)
        Else
            'Base SQL on WellID
            sSql = sSql & " WHERE LLWellID = " & SqlChar(mvarWellID)
        End If
    
    Else
        
        'If Source item only then
        If optSourceView(0).value = True Then
            sSql = sSql & " WHERE LLSourceId = " & SqlChar(mvarSourceKeyId)
        Else
            'All items of type source in the current well
            sSql = sSql & " WHERE LLSourceName = " & SqlChar(mvarSourceTableName) & " AND LLWellID = " & SqlChar(mvarWellID)
        End If
    
    End If
    
    ' If filtering complete/incomplete lessons
    If optShow(0).value = True Then
        sSql = sSql & " AND LLCompletionDate IS NULL "
    ElseIf optShow(1).value = True Then 'Show Complete only
        sSql = sSql & " AND LLCompletionDate IS NOT NULL "
    End If
    
    sSql = sSql & " ORDER BY LL.LLHoleID, LL.LLDate "
    
    'DataGrid.HoldFields
    'DataGrid.ClearFields
    
    Set rsData = New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsData.ActiveConnection = Nothing
    RWEB_Close

    MaxRow = rsData.RecordCount
    MaxCol = 12
    DataGrid.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rsData.MoveFirst
            rsData.Find "LLID = " & SqlChar(RecordId)
            If rsData.EOF Then rsData.MoveLast

        Else
            rsData.MoveLast
        End If
        DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If

End Sub

Private Sub btnAdd_Click()
On Error GoTo err_handler
    Dim sSql As String
    Dim rsTmp As ADODB.Recordset
    
    Dim frm As frmLessonsLearnedAE
    Dim CurLessonId As String
    
    Set frm = New frmLessonsLearnedAE
    frm.Lesson = ""
    frm.Hole = mvarHoleID
    frm.SourceKeyId = IIf(mvarSourceKeyId = "", mvarWellID, mvarSourceKeyId)
    frm.SourceTableName = IIf(mvarSourceTableName = "", "Well_Table", mvarSourceTableName)
    
    Select Case UCase(mvarSourceTableName)
        Case "LWD_TOOLS"
            'sSQL = "Select CatID, CatMainID, CatMinorID From LU_Cat_Minor Where CatMinorName = " & SqlChar("Tool Failure")
            sSql = "Select LU_Cat_Minor.CatID, LU_Cat_Minor.CatMainID, CatMinorID "
            sSql = sSql & " FROM LU_Cat_Minor, LU_Cat_Main "
            sSql = sSql & " WHERE LU_Cat_Minor.CatMainID = LU_Cat_Main.CatMainID "
            sSql = sSql & " AND CatMainName = " & SqlChar("FEWD")
            sSql = sSql & " AND CatMinorName = " & SqlChar("Tool Failure")
            Set rsTmp = New ADODB.Recordset
            RWEB_Open
            rsTmp.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
            Set rsTmp.ActiveConnection = Nothing
            RWEB_Close
            If Not rsTmp.EOF Then
                frm.CatMinorId = IIf(IsNull(rsTmp.Fields("CatMinorID").value), "", rsTmp.Fields("CatMinorID").value)
                frm.CatMainId = IIf(IsNull(rsTmp.Fields("CatMainID").value), "", rsTmp.Fields("CatMainID").value)
                frm.CatId = IIf(IsNull(rsTmp.Fields("CatID").value), "", rsTmp.Fields("CatID").value)
            End If
            
    End Select

    
    'Default mode for form is Edit so don't need to set mode
    frm.Show vbModal, Me
    
    If frm.Lesson <> "" Then
        'Refresh Grid with new Lessons Learnt information
        CurLessonId = frm.Lesson
        
        Screen.MousePointer = vbHourglass
        SetupGridRecordSet CurLessonId
        Screen.MousePointer = vbDefault
        
    End If

exit_sub:
    Set frm = Nothing
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
    Resume exit_sub
    
End Sub

Private Sub btnDelete_Click()

    Dim bm_next As Variant
    Dim rpos As Long
    Dim nextpos As Long
    Dim sSql As String
    Dim CurLessonId As String
    Dim NextLessonId As String
    
    
    On Error GoTo err_handler
    
    
    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    nextpos = IndexFromBookmark(DataGrid.GetBookmark(-1), 0)
    If nextpos < abs_Start Then nextpos = abs_Start
    If rpos >= abs_Start Then
        If (MsgBox("Delete Lesson Learnt?", vbYesNo + vbExclamation, "Delete Lesson Learnt") = vbYes) Then
            If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, "Delete Lesson Learnt") = vbYes) Then
                
                Screen.MousePointer = vbHourglass
                ShowStatus ("Deleting Lesson Learnt record...")
                
                rsData.AbsolutePosition = rpos
                CurLessonId = rsData.Fields("LLID").value
                
                If nextpos > abs_Start Then
                    rsData.AbsolutePosition = nextpos
                    NextLessonId = rsData.Fields("LLID").value
                End If
                sSql = "DELETE FROM Lessons_learnt WHERE LLID = " & SqlChar(CurLessonId)
                
                RWEB_Open
                cnRweb.Execute sSql

                If nextpos <= abs_Start Then
                    SetupGridRecordSet
                Else
                    SetupGridRecordSet NextLessonId
                End If
            
                Screen.MousePointer = vbDefault
                ShowStatus ("Ready")
            
            End If
        End If
    End If
    
exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub

End Sub

Private Sub btnEdit_Click()
    Dim rpos As Long
    Dim CurLessonId As String
    Dim frm As frmLessonsLearnedAE
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rsData.AbsolutePosition = rpos
        CurLessonId = rsData.Fields("LLID").value
        
        Set frm = New frmLessonsLearnedAE
        
        frm.EditMode = IIf(btnEdit.Caption = "&View", C_MODE_VIEW, C_MODE_EDIT)
        frm.Hole = rsData.Fields("LLHoleID").value
        frm.SourceKeyId = IIf(mvarSourceKeyId = "", mvarWellID, mvarSourceKeyId)
        frm.SourceTableName = IIf(mvarSourceTableName = "", "Well_Table", mvarSourceTableName)
        frm.Lesson = CurLessonId
        frm.Show vbModal, Me
        
        If frm.Lesson <> "" Then
            Screen.MousePointer = vbHourglass
            SetupGridRecordSet CurLessonId
            Screen.MousePointer = vbDefault
        End If
    End If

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
  LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
  Resume exit_sub

    
End Sub
Private Sub DoBatchUpdate()
On Error GoTo err_handler
    
  If DataChanged Then
    RWEB_Open
    Set rsData.ActiveConnection = cnRweb
    rsData.UpdateBatch
    Set rsData.ActiveConnection = Nothing
    RWEB_Close
    DataChanged = False
  End If

exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".doBatchUpdate"
  Resume exit_sub
  
End Sub


Private Sub SetupButtons(DesiredMode As Integer)
    
        'Only allow edit mode if form is in that mode
        If DesiredMode = C_MODE_EDIT And mvarMode <> C_MODE_VIEW Then
            
            btnAdd.Enabled = bWriteOK And modMain.blnWriteLessons
            If bWriteOK And modMain.blnWriteLessons Then
                btnEdit.Caption = "&Edit"
            Else
                btnEdit.Caption = "&View"
            End If
            btnDelete.Enabled = bWriteOK And modMain.blnWriteLessons
        
        'Force view mode
        Else
           
            btnAdd.Enabled = False
            btnEdit.Caption = "&View"
            btnDelete.Enabled = False
            
        End If

End Sub

Private Sub btnReports_Click()
Dim sRepFile As String

'    sRepFile = "Lessons_Learned_02.rpt"
'    If Not FileExist(sDBPath & sRepFile) Then
'        MsgBox "Couldn't find " & sRepFile & ".  Contact Petroleum Data Systems International", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'        Exit Sub
'    End If
'    sRepFile = "Lessons_Learned_04.rpt"
'    If Not FileExist(sDBPath & sRepFile) Then
'        MsgBox "Couldn't find " & sRepFile & ".  Contact Petroleum Data Systems International", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'        Exit Sub
'    End If
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned Report Selection Report...")
    If DOLOAD Then
        Load frmSelectLLReport
    End If
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    frmSelectLLReport.Show vbModal, Me
End Sub

Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rsData.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID 'rsData.Fields("LLID").Value
        If Current.Well.HoleID <> rsData.Fields("LLHoleId").value Then frm.EditMode = 0 'Force View Only Mode
        
        frm.SourceKeyId = rsData.Fields("LLID").value
        frm.SourceTableName = "Lessons_Learnt"

        frm.SourceTitle = "Lesson"
        frm.SourceItem = DataGrid.Columns(3).value & " Problem Date " & DataGrid.Columns(6).value
        
        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rsData.Fields("LLID").value
        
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
   
   sExportFileName = "Well_Events"
   Call ConvertGridToExcel(Me, DataGrid, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub DataGrid_DblClick()
    Select Case DataGrid.Col
        Case 4
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub

Private Sub DataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rsData.AbsolutePosition = rpos
        
        If Col = 5 Then
            If Not IsNull(rsData.Fields("LLImpactOnOpsID").value) Then
                CellStyle.ForegroundPicture = mdiGeois.imlLessonFlag.ListImages(rsData.Fields("LLImpactOnOpsID").value + 1).Picture
                CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 4 Then
            If Not IsNull(rsData.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = DataGrid.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = DataGrid.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If

    End If

End Sub

Private Sub DataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
    rsData.AbsolutePosition = Int(Bookmark)
    
    If mvarSourceKeyId <> "" Then
        If rsData.Fields("LLSourceID") <> mvarSourceKeyId Then
            RowStyle.BackColor = &H8000000F    'Grey
        Else
            RowStyle.BackColor = &H80000005   'Window Background
        End If
    Else
        If rsData.Fields("LLHoleID") <> mvarHoleID Then
            RowStyle.BackColor = &H8000000F    'Grey
        Else
            RowStyle.BackColor = &H80000005   'Window Background
        End If
    End If

End Sub

Private Sub DataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        rsData.AbsolutePosition = rpos
    
        If mvarSourceKeyId <> "" Then
            If rsData.Fields("LLSourceID") <> mvarSourceKeyId Then
                SetupButtons C_MODE_VIEW
            Else
                SetupButtons C_MODE_EDIT
            End If
        Else
            If rsData.Fields("LLHoleID") <> mvarHoleID Then
                SetupButtons C_MODE_VIEW
            Else
                SetupButtons C_MODE_EDIT
            End If
        End If
    End If
    
exit_sub:
      Exit Sub
      
err_handler:
      LogError Err.Number, Err.Description, Me.Name & ".DataGrid_RowColChange"
      Resume exit_sub

End Sub

Private Sub DataGrid_SelChange(Cancel As Integer)
      Dim rpos As Long
    
      On Error GoTo err_handler
      
      rpos = IndexFromBookmark(DataGrid.GetBookmark(0), 0)
      
      If rpos >= abs_Start Then rsData.AbsolutePosition = rpos
        
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_SelChange"
    Resume exit_sub

End Sub

Private Sub DataGrid_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer
    Dim j As Integer
    Dim RowsFetched As Integer
    Dim i As Long
    Dim NewPosition As Long
    Dim Bookmark As Variant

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
      DataGrid.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundReadDataEx"
  Resume exit_sub

End Sub

Private Sub Form_Initialize()
    'default mode for form
    mvarMode = C_MODE_EDIT
End Sub

Private Sub Form_Load()
    Dim lRunSequence As String
    Dim lCurrentLoggingSuite As String
    Dim sSql As String
    Dim sCap As String
    Dim rs As ADODB.Recordset
    
    'On Error GoTo err_handler
    
    
    
   FontFormControls Me
   
    DataChanged = False
    Screen.MousePointer = vbHourglass
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit

    DataGrid.Columns(5).Width = 21 * Screen.TwipsPerPixelX
    DataGrid.Columns(5).HeadingStyle.ForegroundPicture = mdiGeois.imlLessonFlag.ListImages(1).Picture
    DataGrid.Columns(5).HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
    DataGrid.Columns(5).HeadingStyle.TransparentForegroundPicture = True

    DataGrid.Columns(4).Width = 21 * Screen.TwipsPerPixelX
    DataGrid.Columns(4).HeadingStyle.ForegroundPicture = DataGrid.Styles("Document").ForegroundPicture
    DataGrid.Columns(4).HeadingStyle.ForegroundPicturePosition = DataGrid.Styles("Document").ForegroundPicturePosition
    DataGrid.Columns(4).HeadingStyle.TransparentForegroundPicture = True

    sCap = fraSourceView.Caption
    fraSourceView.Caption = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    
    sCap = optSourceView(0).Caption
    sCap = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    optSourceView(0).Caption = Mid(sCap, 1, InStr(sCap, "(I") - 1) & mvarSourceItem & Mid(sCap, InStr(sCap, "(I") + 3)
    
    sCap = optSourceView(1).Caption
    optSourceView(1).Caption = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    
    'Initialise form view based on member variables set or not set.
    
    If mvarSourceKeyId = "" Then
    
        'Open form in Well View Mode
        fraSourceView.Visible = False
        
        'Make sure well options are only enabled if well has sidetracks
        sSql = "SELECT HoleId, SideTrack, ParentHoleid, WellType FROM tblSideTrack WHERE Holeid = " & SqlChar(mvarHoleID) & " OR ParentHoleid = " & SqlChar(mvarHoleID)
        RWEB_Open
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseClient
        rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rs.ActiveConnection = Nothing
        RWEB_Close
        
        If Not rs Is Nothing Then
            rs.MoveFirst
            If Not rs.EOF Then
                rs.Find "HoleId = " & SqlChar(mvarHoleID)
                If Not rs.EOF Then
                    optView(0).Caption = rs.Fields("WellType").value & " Section Only"
                    If rs.Fields("SideTrack").value = False Then
                        rs.Find "ParentHoleid = " & SqlChar(mvarHoleID)
                        If rs.EOF Then
                            fraWellView.Visible = False
                            optView(0).value = False
                            optView(1).value = True
                        End If
                    End If
                End If
            End If
        End If
        fraLessonsLearnt.Caption = C_FRAME_CAP & IIf(optView(0).value, optView(0).Caption, optView(1).Caption)
    Else
        'Open in Source item mode
        fraWellView.Visible = False
        fraLessonsLearnt.Caption = C_FRAME_CAP & IIf(optSourceView(0).value, optSourceView(0).Caption, optSourceView(1).Caption)
    End If
    
    SetupGridRecordSet
    SetupButtons C_MODE_EDIT
    
    'Conversion of Grid Depth to user units
    sCap = DataGrid.Columns(10).Caption
    DataGrid.Columns(10).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("Lessons_Learnt", "LLDepth") & Mid(sCap, InStr(sCap, "(x") + 2)

    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    
    ' ## Check security on Lessons Learned module
    If Not modMain.blnReadLessons Then
        ' ## Give user feedback
        'MsgBox "The currently logged in account does not have read permission to the Lessons Learned module.", vbInformation, "No Permission"
        
        ' ## Hide/lock main controls on form
        modMain.LockFormControls Me, "LESSONS"
        Me.DataGrid.Visible = False
        Me.btnOK.Enabled = True
    End If
    
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
    btnReports.Enabled = objCurrentUser.HasAccess(LessonsReport)
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next 'exit_sub

End Sub
Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    
    Dim index As Long
    Dim savebm As Variant
    Dim X As Variant
    Dim fld As ADODB.Field
    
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
        savebm = rsData.Bookmark
        On Error GoTo err_handler
        
        rsData.AbsolutePosition = index
        
        Select Case Col
        
            Case 0: GetUserData = rsData.Fields("LLID").value
            Case 1: GetUserData = rsData.Fields("LLWellID").value
            Case 2: GetUserData = rsData.Fields("LLHoleID").value
            Case 3: GetUserData = rsData.Fields("Hole").value
            Case 4:
            Case 5: GetUserData = rsData.Fields("LLImpactOnOpsID").value
            Case 6: GetUserData = Format(rsData.Fields("LLDate").value, "dd-mmm-yyyy")
            Case 7: GetUserData = rsData.Fields("CatName").value
            Case 8: GetUserData = rsData.Fields("CatMainName").value
            Case 9: GetUserData = rsData.Fields("CatMinorName").value
            
            Case 10:
                    Set fld = rsData.Fields("LLDepth")
                    X = cu.getX("Lessons_Learnt", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            
            Case 11: GetUserData = rsData.Fields("LLProblemTitle").value
            
            Case Else
                'This should not happen!
                Debug.Assert True
        End Select

        On Error Resume Next
        rsData.Bookmark = savebm
        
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
   Resume exit_function
  
End Function

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  
  rsData.Close
  Set rsData = Nothing
  
  refreshWellSketch
End Sub

Private Sub refreshWellSketch()
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         
         .GetLessonData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

End Sub

Private Sub optShow_Click(index As Integer)
    Screen.MousePointer = vbHourglass
    SetupGridRecordSet
    Screen.MousePointer = vbDefault

End Sub

Private Sub optSourceView_Click(index As Integer)
    Screen.MousePointer = vbHourglass
    Select Case index
        Case 0:
            SetupButtons C_MODE_EDIT
            fraLessonsLearnt.Caption = C_FRAME_CAP & optSourceView(0).Caption
        Case 1:
            SetupButtons C_MODE_VIEW
            fraLessonsLearnt.Caption = C_FRAME_CAP & optSourceView(1).Caption
    End Select
    SetupGridRecordSet
    Screen.MousePointer = vbDefault
End Sub

Private Sub optView_Click(index As Integer)
    Screen.MousePointer = vbHourglass
    SetupButtons C_MODE_EDIT
     Select Case index
        Case 0:
            fraLessonsLearnt.Caption = C_FRAME_CAP & optView(0).Caption
        Case 1:
            fraLessonsLearnt.Caption = C_FRAME_CAP & optView(1).Caption
    End Select
    SetupGridRecordSet
    Screen.MousePointer = vbDefault
End Sub
