VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLessonsLearnedAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Well Events Details"
   ClientHeight    =   7320
   ClientLeft      =   555
   ClientTop       =   75
   ClientWidth     =   9405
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
   HelpContextID   =   17
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7320
   ScaleWidth      =   9405
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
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
      Left            =   4770
      TabIndex        =   12
      Top             =   6840
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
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
      Left            =   3330
      TabIndex        =   13
      Top             =   6840
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Descriptive Data"
      Height          =   3060
      Left            =   120
      TabIndex        =   14
      Top             =   3705
      Width           =   9195
      Begin VB.TextBox txtProblemTitle 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1260
         MaxLength       =   100
         TabIndex        =   30
         Top             =   300
         Width           =   6675
      End
      Begin TabDlg.SSTab sstLLDetails 
         Height          =   2235
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   8895
         _ExtentX        =   15690
         _ExtentY        =   3942
         _Version        =   393216
         Style           =   1
         Tabs            =   5
         TabsPerRow      =   5
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Problem Description"
         TabPicture(0)   =   "frmLessonsLearntAE.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "txtProblemDesc"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Immediate Cause"
         TabPicture(1)   =   "frmLessonsLearntAE.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "txtImmediateCause"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Root Cause"
         TabPicture(2)   =   "frmLessonsLearntAE.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "txtRootCause"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Solution Applied"
         TabPicture(3)   =   "frmLessonsLearntAE.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "txtSolutionApplied"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Followup Results"
         TabPicture(4)   =   "frmLessonsLearntAE.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "txtFollowUpResults"
         Tab(4).ControlCount=   1
         Begin VB.TextBox txtRootCause 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1575
            Left            =   -74820
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   29
            Top             =   480
            Width           =   8535
         End
         Begin VB.TextBox txtImmediateCause 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1575
            Left            =   -74820
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   28
            Top             =   480
            Width           =   8535
         End
         Begin VB.TextBox txtFollowUpResults 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1575
            Left            =   -74820
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   27
            Top             =   480
            Width           =   8535
         End
         Begin VB.TextBox txtSolutionApplied 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1575
            Left            =   -74820
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   25
            Top             =   480
            Width           =   8535
         End
         Begin VB.TextBox txtProblemDesc 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1575
            Left            =   180
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   11
            Top             =   480
            Width           =   8535
         End
      End
      Begin VB.Label Label5 
         Caption         =   "Problem Title:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   31
         Top             =   360
         Width           =   1875
      End
   End
   Begin TrueDBGrid80.TDBGrid tdbgFormation 
      Height          =   2085
      Left            =   930
      TabIndex        =   32
      Top             =   960
      Visible         =   0   'False
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   3678
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Actual MD"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "0.0"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Actual TVD"
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "0.0"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Picks Based On"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Comments"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "User Set"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2593"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2514"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=1826"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=1746"
      Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(3).Width=1773"
      Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=1693"
      Splits(0)._ColumnProps(20)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(3).Order=5"
      Splits(0)._ColumnProps(22)=   "Column(4).Width=2408"
      Splits(0)._ColumnProps(23)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(4)._WidthInPix=2328"
      Splits(0)._ColumnProps(25)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(4).Order=6"
      Splits(0)._ColumnProps(27)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(28)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(30)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(5).Order=7"
      Splits(0)._ColumnProps(32)=   "Column(6).Width=2566"
      Splits(0)._ColumnProps(33)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(6)._WidthInPix=2487"
      Splits(0)._ColumnProps(35)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(6).Order=3"
      Splits(0)._ColumnProps(37)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(7).AllowSizing=0"
      Splits(0)._ColumnProps(42)=   "Column(7)._ColStyle=8196"
      Splits(0)._ColumnProps(43)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(44)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(45)=   "Column(7).Order=8"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      Appearance      =   0
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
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
      _StyleDefs(16)  =   "RecordSelectorStyle:id=61,.parent=2,.namedParent=63"
      _StyleDefs(17)  =   "FilterBarStyle:id=64,.parent=1,.namedParent=66"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=62,.parent=61"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=65,.parent=64"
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
      _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=56,.parent=11"
      _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=53,.parent=12"
      _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=54,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=55,.parent=15"
      _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=60,.parent=11,.alignment=3,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=57,.parent=12,.alignment=3"
      _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=58,.parent=13,.alignment=3"
      _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=59,.parent=15"
      _StyleDefs(62)  =   "Named:id=29:Normal"
      _StyleDefs(63)  =   ":id=29,.parent=0"
      _StyleDefs(64)  =   "Named:id=30:Heading"
      _StyleDefs(65)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(66)  =   ":id=30,.wraptext=-1"
      _StyleDefs(67)  =   "Named:id=31:Footing"
      _StyleDefs(68)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(69)  =   "Named:id=32:Selected"
      _StyleDefs(70)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(71)  =   "Named:id=33:Caption"
      _StyleDefs(72)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(73)  =   "Named:id=34:HighlightRow"
      _StyleDefs(74)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(75)  =   "Named:id=35:EvenRow"
      _StyleDefs(76)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(77)  =   "Named:id=36:OddRow"
      _StyleDefs(78)  =   ":id=36,.parent=29"
      _StyleDefs(79)  =   "Named:id=63:RecordSelector"
      _StyleDefs(80)  =   ":id=63,.parent=30"
      _StyleDefs(81)  =   "Named:id=66:FilterBar"
      _StyleDefs(82)  =   ":id=66,.parent=29"
   End
   Begin VB.Frame Frame4 
      Caption         =   "Well Events Details"
      Height          =   3555
      Left            =   5400
      TabIndex        =   19
      Top             =   120
      Width           =   3915
      Begin VB.Frame Frame3 
         Caption         =   "Impact on Operations:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   120
         TabIndex        =   22
         Top             =   1200
         Width           =   3675
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            AutoRedraw      =   -1  'True
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   225
            Index           =   3
            Left            =   810
            ScaleHeight     =   225
            ScaleWidth      =   225
            TabIndex        =   38
            Top             =   1110
            Width           =   225
         End
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            AutoRedraw      =   -1  'True
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   225
            Index           =   2
            Left            =   810
            ScaleHeight     =   225
            ScaleWidth      =   225
            TabIndex        =   37
            Top             =   870
            Width           =   225
         End
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            AutoRedraw      =   -1  'True
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   225
            Index           =   1
            Left            =   810
            ScaleHeight     =   225
            ScaleWidth      =   225
            TabIndex        =   36
            Top             =   630
            Width           =   225
         End
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            AutoRedraw      =   -1  'True
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   225
            Index           =   0
            Left            =   810
            ScaleHeight     =   225
            ScaleWidth      =   225
            TabIndex        =   35
            Top             =   390
            Width           =   225
         End
         Begin VB.OptionButton optImpact 
            Alignment       =   1  'Right Justify
            Caption         =   "Critical"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   0
            Left            =   1080
            TabIndex        =   6
            Top             =   300
            Width           =   1395
         End
         Begin VB.OptionButton optImpact 
            Alignment       =   1  'Right Justify
            Caption         =   "Serious"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   1
            Left            =   1080
            TabIndex        =   7
            Top             =   540
            Width           =   1395
         End
         Begin VB.OptionButton optImpact 
            Alignment       =   1  'Right Justify
            Caption         =   "Minor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   2
            Left            =   1080
            TabIndex        =   8
            Top             =   780
            Width           =   1395
         End
         Begin VB.OptionButton optImpact 
            Alignment       =   1  'Right Justify
            Caption         =   "Suggestion"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   3
            Left            =   1080
            TabIndex        =   9
            Top             =   1020
            Width           =   1395
         End
      End
      Begin VB.CheckBox chkFollowUp 
         Alignment       =   1  'Right Justify
         Caption         =   "Follow Up Required:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   10
         Top             =   2760
         Width           =   1815
      End
      Begin VB.TextBox txtProblemDepth 
         BackColor       =   &H00FFFFFF&
         DataSource      =   "dsMorning"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1620
         TabIndex        =   4
         Top             =   360
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker dtpProblemDate 
         Height          =   315
         Left            =   1620
         TabIndex        =   5
         Top             =   780
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         Format          =   16056323
         CurrentDate     =   37483
         MaxDate         =   65745
         MinDate         =   2
      End
      Begin MSComCtl2.DTPicker dtpDateCompleted 
         Height          =   315
         Left            =   1680
         TabIndex        =   23
         Top             =   3120
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy"
         Format          =   16056323
         CurrentDate     =   37483
         MaxDate         =   65745
         MinDate         =   2
      End
      Begin VB.Label Label6 
         Caption         =   "Date Completed:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   3180
         Width           =   1275
      End
      Begin VB.Label lblDate 
         Caption         =   "Problem Date:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   840
         Width           =   1035
      End
      Begin VB.Label lblDepth 
         Caption         =   "Problem Depth (x):"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   420
         Width           =   1395
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Options"
      Height          =   3555
      Left            =   135
      TabIndex        =   0
      Top             =   120
      Width           =   5175
      Begin VB.CommandButton cmdShowFormation 
         Height          =   255
         Left            =   4665
         Picture         =   "frmLessonsLearntAE.frx":008C
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   570
         UseMaskColor    =   -1  'True
         Width           =   255
      End
      Begin VB.TextBox txtFormation 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         MultiLine       =   -1  'True
         TabIndex        =   33
         Top             =   540
         Width           =   2310
      End
      Begin VB.ListBox lstMinorCat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2130
         IntegralHeight  =   0   'False
         ItemData        =   "frmLessonsLearntAE.frx":011E
         Left            =   2640
         List            =   "frmLessonsLearntAE.frx":0120
         TabIndex        =   3
         Top             =   1260
         Width           =   2295
      End
      Begin VB.ListBox lstMainCat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2130
         IntegralHeight  =   0   'False
         ItemData        =   "frmLessonsLearntAE.frx":0122
         Left            =   150
         List            =   "frmLessonsLearntAE.frx":0124
         TabIndex        =   2
         Top             =   1260
         Width           =   2295
      End
      Begin VB.ComboBox cboPrimaryCat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "frmLessonsLearntAE.frx":0126
         Left            =   180
         List            =   "frmLessonsLearntAE.frx":0128
         TabIndex        =   1
         Text            =   "cboPrimaryCat"
         Top             =   540
         Width           =   2325
      End
      Begin VB.Label Label3 
         Caption         =   "Formation"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2640
         TabIndex        =   26
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label4 
         Caption         =   "Minor Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2640
         TabIndex        =   18
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Main Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   17
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Primary Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   16
         Top             =   300
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmLessonsLearnedAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 17
Option Explicit

Private mvarLessonID As String
Private PrimaryArr() As String
Private MainArr() As String
Private MinorArr() As String

Private mvarPrimaryId As String
Private mvarMainId As String
Private mvarMinorId As String

Private optImpactDataChanged As Boolean
Private curImpact As Integer
Private cu As PDSIUOM.UOM
Private bKeepopenFormation As Boolean
Private Xformation As XArrayDB
Private sFTAuto As String
Private UserSetID As String
Private DataChanged As Boolean
Private mvarMode As Integer
Private mvarHoleID As String
Private mvarSourceTableName As String
Private mvarSourceKeyId As String


Private Const C_MODE_VIEW = 0
Private Const C_MODE_EDIT = 1

Private Const C_IMPACT_CRITICAL = 0
Private Const C_IMPACT_SERIOUS = 1
Private Const C_IMPACT_MINOR = 2
Private Const C_IMPACT_SUGGESTION = 3
Private Const C_IMPACT_NULL = -1

Public Property Let SourceKeyId(vData As String)
    mvarSourceKeyId = vData
End Property

Public Property Let SourceTableName(vData As String)
    mvarSourceTableName = vData
End Property

Public Property Let Hole(vData As String)
    mvarHoleID = vData
End Property

Public Property Let EditMode(vData As Integer)
    mvarMode = vData
End Property

Public Property Let Lesson(vData As String)
    mvarLessonID = vData
End Property

Public Property Get Lesson() As String
    Lesson = mvarLessonID
End Property

Public Property Let CatId(vData As String)
    mvarPrimaryId = vData
End Property
Public Property Let CatMainId(vData As String)
    mvarMainId = vData
End Property
Public Property Let CatMinorId(vData As String)
    mvarMinorId = vData
End Property

Private Sub LoadLessonLearned()
Dim sSql As String
Dim rs As ADODB.Recordset
Dim i As Integer
Dim tmpPrimaryId As String
Dim tmpMainId As String
Dim tmpMinorId As String
Dim X As Variant
Dim fld As ADODB.Field
Dim FoundFormAndUserSet As Boolean
    
    On Error GoTo err_handler
        
    If mvarLessonID = "" Then Exit Sub
        
    sSql = "SELECT LLID, LLWellID, LLHoleID, " & _
           " LLDate, LLCatMinorID, LLSourceID, LLSourceName," & _
           " LLDepth, LLProblemDesc, LLImpactOnOpsID, LLSolutionApplied," & _
           " LLFollowUpRequired, LLFollowUpOwner, LLCompletionDate, LLFollowUpResults," & _
           " LLCreatedByID, LLDateCreated, LLEditedByID, LLLastEdited, " & _
           " LLImmediateCause, LLRootCause, LLProblemTitle, LLFTAuto, W.UserSetId, " & _
           " M.CatID , M.CatMainID" & _
           " FROM (Lessons_Learnt LL INNER JOIN LU_Cat_Minor M ON LL.LLCatMinorID = M.CatMinorID) " & _
           " LEFT JOIN Well_Formation_Tops_Table W ON LL.LLFTAuto = W.FTAuto " & _
           " WHERE LLID = " & SqlChar(mvarLessonID)

   RWEB_Open
    
    Set rs = New ADODB.Recordset
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If Not rs.EOF Then
        
        
        Set fld = rs.fields("LLDepth")
        X = cu.getX("Lessons_Learnt", fld.Name, fld.value)
        txtProblemDepth.Text = IIf(IsNull(X), Null, Format(X, "0.0"))
        txtProblemDepth.DataChanged = False
        
        dtpProblemDate.value = rs.fields("LLDate").value
        dtpProblemDate.DataChanged = False
        
        If Not IsNull(rs.fields("LLImpactOnOpsID").value) Then
            optImpact(rs.fields("LLImpactOnOpsID").value) = 1
        End If
        
        If Not IsNull(rs.fields("LLFollowUpRequired").value) Then
            chkFollowUp.value = IIf(rs.fields("LLFollowUpRequired").value, 1, 0)
            chkFollowUp.DataChanged = False
        End If
        
        dtpDateCompleted.value = Now
        dtpDateCompleted.value = rs.fields("LLCompletionDate").value
        chkFollowUp.Enabled = IsNull(dtpDateCompleted.value)
        dtpDateCompleted.DataChanged = False
        
        If Not IsNull(rs.fields("LLProblemDesc").value) Then
         txtProblemDesc.Text = rs.fields("LLProblemDesc").value
        Else
         txtProblemDesc.Text = ""
        End If
        txtProblemDesc.DataChanged = False
        
        If Not IsNull(rs.fields("LLSolutionApplied").value) Then
         txtSolutionApplied.Text = rs.fields("LLSolutionApplied").value
        Else
         txtSolutionApplied.Text = ""
        End If
        txtSolutionApplied.DataChanged = False
        
        If Not IsNull(rs.fields("LLFollowUpResults").value) Then
         txtFollowUpResults.Text = rs.fields("LLFollowUpResults").value
        Else
         txtFollowUpResults.Text = ""
        End If
        txtFollowUpResults.DataChanged = False
        
        sFTAuto = IIf(IsNull(rs.fields("LLFTAuto").value), "", rs.fields("LLFTAuto").value)
        
        If Not IsNull(rs.fields("LLImmediateCause").value) Then
         txtImmediateCause.Text = rs.fields("LLImmediateCause").value
        Else
         txtImmediateCause.Text = ""
        End If
        txtImmediateCause.DataChanged = False
        
        If Not IsNull(rs.fields("LLRootCause").value) Then
         txtRootCause.Text = rs.fields("LLRootCause").value
        Else
         txtRootCause.Text = ""
        End If
        txtRootCause.DataChanged = False
        
        If Not IsNull(rs.fields("LLProblemTitle").value) Then
         txtProblemTitle.Text = rs.fields("LLProblemTitle").value
        Else
         txtProblemTitle.Text = ""
        End If
        txtProblemTitle.DataChanged = False
        
        'Locate current formation
        FoundFormAndUserSet = False
        If Xformation.UpperBound(1) > 1 And Len(sFTAuto) > 0 Then
            i = Xformation.Find(1, 0, sFTAuto)
            If i >= 0 Then
                Do
                    If Xformation(i, 7) = rs.fields("UserSetId").value Then
                        FoundFormAndUserSet = True
                        tdbgFormation.Bookmark = i
                    End If
                Loop While (Not FoundFormAndUserSet And i >= 0)
            End If
        End If
        
        If FoundFormAndUserSet Then
            txtFormation.Text = Xformation(i, 1)
            UserSetID = rs.fields("UserSetId").value
        Else
            txtFormation.Text = "<None>"
        End If
        txtFormation.DataChanged = False
        
        tmpPrimaryId = rs.fields("CatID").value
        tmpMainId = rs.fields("CatMainID").value
        tmpMinorId = rs.fields("LLCatMinorID").value
        
        For i = 0 To UBound(PrimaryArr)
            If PrimaryArr(i) = tmpPrimaryId Then
                cboPrimaryCat.ListIndex = i
                Exit For
            End If
        Next i
        For i = 0 To UBound(MainArr)
            If MainArr(i) = tmpMainId Then
                lstMainCat.ListIndex = i
                Exit For
            End If
        Next i
        For i = 0 To UBound(MinorArr)
            If MinorArr(i) = tmpMinorId Then
                lstMinorCat.ListIndex = i
                Exit For
            End If
        Next i
        cboPrimaryCat.DataChanged = False
        lstMainCat.DataChanged = False
        lstMinorCat.DataChanged = False
    End If

    DataChanged = False
    
    If Not rs.State = adStateClosed Then rs.Close
    

exit_sub:
   If Not rs Is Nothing Then
      If rs.State <> adStateClosed Then rs.Close
   End If
   ReleaseObject rs
   
   RWEB_Close
   
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".LoadLessonLearned"
   Resume exit_sub
Resume
End Sub

Private Function SaveLessonLearned() As Boolean

    Dim sSql As String
    Dim rs As ADODB.Recordset
    Dim ConDepth As Double
    Dim numitems As Integer
    
    On Error GoTo err_handler
    SaveLessonLearned = False
    
    'Convert Depth
    ConDepth = cu.storeY("Lessons_Learnt", "LLDepth", CDbl(IIf(Len(txtProblemDepth.Text) = 0, 0, txtProblemDepth.Text)))
 
    If mvarLessonID = "" Then
    
        sSql = "INSERT INTO Lessons_Learnt " & _
                " (LLID,LLWellID, LLHoleID, LLDateCreated,LLDate, LLCatMinorID, " & _
                "  LLSourceID, LLSourceName, LLDepth, LLProblemDesc, " & _
                "  LLImpactOnOpsID, LLSolutionApplied, LLFollowUpRequired, " & _
                "  LLFollowUpOwner, LLCompletionDate, LLFollowUpResults, " & _
                "  LLCreatedByID, LLEditedByID, LLLastEdited, LLFTAuto, " & _
                "  LLImmediateCause, LLRootCause, LLPRoblemTitle) " & _
                " VALUES ("
        'LLID is automatically generated GUID
        sSql = sSql & SqlChar(CreateGUID) & ","
        sSql = sSql & SqlChar(Current.Well.ID) & ","
        sSql = sSql & SqlChar(mvarHoleID) & ","
        'LLSeqNo is automatically generated DateTime (a Timestamp of creation on server)
        sSql = sSql & SqlChar(Format(Now, "dd-MMM-yyyy Hh:nn:ss")) & ","
        sSql = sSql & SqlChar(Format(dtpProblemDate.value, "dd-MMM-yyyy h:mm AMPM")) & ","
        sSql = sSql & SqlChar(MinorArr(lstMinorCat.ListIndex)) & ","
        sSql = sSql & IIf(Len(mvarSourceKeyId) = 0, "NULL", SqlChar(mvarSourceKeyId)) & ", "
        sSql = sSql & IIf(Len(mvarSourceTableName) = 0, "NULL", SqlChar(mvarSourceTableName)) & ", "
        sSql = sSql & ConDepth & ", "
        sSql = sSql & SqlChar(txtProblemDesc.Text) & ","
        sSql = sSql & IIf(curImpact = C_IMPACT_NULL, "NULL", curImpact) & ", "
        sSql = sSql & SqlChar(txtSolutionApplied.Text) & ","
        sSql = sSql & chkFollowUp.value & ", "
        sSql = sSql & "NULL, " 'Need to set up Followup Owner
        sSql = sSql & IIf(IsNull(dtpDateCompleted.value), "NULL", SqlChar(Format(dtpDateCompleted.value, "dd-MMM-yyyy"))) & ", "
        sSql = sSql & SqlChar(txtFollowUpResults.Text) & ", "
        sSql = sSql & "NULL, " 'Need to set up Users
        'sSQL = sSQL & "NULL, " 'Date Created now has default value when record created
        sSql = sSql & "NULL, " 'Need to set up Users
        sSql = sSql & "NULL," 'Need to set up Users
        sSql = sSql & IIf(Len(sFTAuto) = 0, "NULL", SqlChar(sFTAuto)) & ", "
        sSql = sSql & SqlChar(txtImmediateCause.Text) & ", "
        sSql = sSql & SqlChar(txtRootCause.Text) & ", "
        sSql = sSql & SqlChar(txtProblemTitle.Text)
        sSql = sSql & ")"
        'Print dtpDateCompleted.MinDate
    Else
        If dtpProblemDate.DataChanged Then
            sSql = sSql & "LLDate = " & SqlChar(Format(dtpProblemDate.value, "dd-MMM-yyyy h:mm AMPM"))
        End If
        If lstMinorCat.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLCatMinorID = " & SqlChar(MinorArr(lstMinorCat.ListIndex))
        End If
        If txtProblemDepth.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLDepth = " & ConDepth
        End If
        If txtProblemDesc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLProblemDesc = " & SqlChar(txtProblemDesc.Text)
        End If
        If optImpactDataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLImpactOnOpsID = " & IIf(curImpact = C_IMPACT_NULL, "NULL", curImpact)
        End If
        If txtSolutionApplied.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLSolutionApplied = " & SqlChar(txtSolutionApplied.Text)
        End If
        If chkFollowUp.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLFollowUpRequired = " & chkFollowUp.value
        End If
        If dtpDateCompleted.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLCompletionDate = " & IIf(IsNull(dtpDateCompleted.value), "NULL", SqlChar(Format(dtpDateCompleted.value, "dd-MMM-yyyy")))
        End If
        If txtFollowUpResults.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLFollowUpResults = " & SqlChar(txtFollowUpResults.Text)
        End If
        If txtFormation.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLFTAuto = " & IIf(Len(sFTAuto) = 0, "NULL", SqlChar(sFTAuto))
        End If
        If txtImmediateCause.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLImmediateCause = " & SqlChar(txtImmediateCause.Text)
        End If
        If txtRootCause.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLRootCause = " & SqlChar(txtRootCause.Text)
        End If
        If txtProblemTitle.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LLProblemTitle = " & SqlChar(txtProblemTitle.Text)
        End If
        sSql = sSql & " WHERE LLID = " & SqlChar(mvarLessonID)
    
        sSql = "UPDATE Lessons_Learnt SET " & sSql
    End If
    
    RWEB_Open
    
    cnRweb.Execute sSql
    
    If mvarLessonID = "" Then
        
        'Get the Id for the newly created lesson learned if no errors
        Set rs = New ADODB.Recordset
        sSql = "SELECT LLID FROM Lessons_Learnt WHERE LLDateCreated = (SELECT Max(LLDateCreated) FROM Lessons_Learnt)"
        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        If Not rs.EOF Then
            mvarLessonID = rs.fields("LLID").value
        End If
        rs.Close
    
    End If

    SaveLessonLearned = True

exit_sub:
   ReleaseObject rs
   RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveLessonLearned"
    Resume exit_sub
    
End Function
        
Public Sub InitialiseForm()
    Dim sSql As String
    
    On Error GoTo err_handler
    
    
    If mvarLessonID = "" Then
        'New Lesson Learned
    
        frmLessonsLearnedAE.Caption = "Add Lesson Learned"
        
    Else
        'Editing exsiting Lesson Learned
        
        frmLessonsLearnedAE.Caption = "Edit Lesson Learned"
    
        'Populate controls based on info
        LoadLessonLearned
    End If
   
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Initialise"
  Resume exit_sub
    
End Sub

Private Sub SetupPrimaryCatCombo()
    Dim rsPrimary As ADODB.Recordset
    Dim sSql As String

    On Error GoTo err_handler
 
    sSql = "SELECT CatID,CatName " _
        & " FROM LU_Cat_Primary " _
        & " ORDER BY CatSeqNo"
        
    Set rsPrimary = New ADODB.Recordset
    RWEB_Open
    rsPrimary.CursorLocation = adUseClient
    rsPrimary.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsPrimary.ActiveConnection = Nothing
   RWEB_Close
    
    cboPrimaryCat.Clear
    
    'Reset Primary Array (holds guids against names)
    ReDim PrimaryArr(0)
    
    Do While Not rsPrimary.EOF
      If Not IsNull(rsPrimary.fields("CatID").value) Then
            cboPrimaryCat.AddItem rsPrimary.fields("CatName").value
            PrimaryArr(UBound(PrimaryArr)) = rsPrimary.fields("CatId").value
            ReDim Preserve PrimaryArr(UBound(PrimaryArr) + 1)
      End If
      
      rsPrimary.MoveNext
    Loop
    


exit_sub:
    
    If Not (rsPrimary Is Nothing) Then
        Set rsPrimary = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupPrimaryCatCombo"
    Resume exit_sub
    
End Sub
    
Private Sub SetupMainCatList()
    Dim rsMain As ADODB.Recordset
    Dim sSql As String
    
    On Error GoTo err_handler
 
   'First build Main Category list for lookup
    sSql = "SELECT CatMainID,CatMainName " _
        & " FROM LU_Cat_Main " _
        & " WHERE CatID = " & SqlChar(mvarPrimaryId) _
        & " ORDER BY CatMainSeqNo"
        
    Set rsMain = New ADODB.Recordset
    RWEB_Open
    
    rsMain.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsMain.ActiveConnection = Nothing
   RWEB_Close
   
    lstMainCat.Clear
    ReDim MainArr(0)
    
    If rsMain.State <> adStateClosed Then
        Do While Not rsMain.EOF
            If Not IsNull(rsMain.fields("CatMainId").value) Then
                lstMainCat.AddItem rsMain.fields("CatMainName").value
                MainArr(UBound(MainArr)) = rsMain.fields("CatMainId").value
                ReDim Preserve MainArr(UBound(MainArr) + 1)
            End If
            rsMain.MoveNext
        Loop
    End If
    
    'Clear the Minor Category List because it could now be incorrect.
    lstMinorCat.Clear
    
exit_sub:
    
    If Not (rsMain Is Nothing) Then
        Set rsMain = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupMainCatList"
    Resume exit_sub
    
End Sub

Private Sub SetupMinorCatList()
    Dim rsMinor As ADODB.Recordset
    Dim sSql As String
    
    On Error GoTo err_handler
 
   'First build Minor Category list for lookup
    sSql = "SELECT CatMinorID,CatMinorName " _
        & " FROM LU_Cat_Minor " _
        & " WHERE CatMainID = " & SqlChar(mvarMainId) & " AND CatId = " & SqlChar(mvarPrimaryId) _
        & " ORDER BY CatMinorSeqNo"
        
    Set rsMinor = New ADODB.Recordset
    RWEB_Open
    
    rsMinor.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsMinor.ActiveConnection = Nothing
   RWEB_Close
   
    lstMinorCat.Clear
    ReDim MinorArr(0)
    
    If rsMinor.State <> adStateClosed Then
        Do While Not rsMinor.EOF
            If Not IsNull(rsMinor.fields("CatMinorId").value) Then
                lstMinorCat.AddItem rsMinor.fields("CatMinorName").value
                MinorArr(UBound(MinorArr)) = rsMinor.fields("CatMinorId").value
                ReDim Preserve MinorArr(UBound(MinorArr) + 1)
            End If
            rsMinor.MoveNext
        Loop
    End If
    
exit_sub:
    
    If Not (rsMinor Is Nothing) Then
        Set rsMinor = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupMinorCatList"
    Resume exit_sub
    
End Sub
Private Sub cboPrimaryCat_Click()
  
    If (cboPrimaryCat.ListIndex >= 0) And (PrimaryArr(cboPrimaryCat.ListIndex) <> mvarPrimaryId) Then
        DataChanged = True
        mvarPrimaryId = PrimaryArr(cboPrimaryCat.ListIndex)
        
        'Reset the Main Category list in grid
        mvarMainId = 0
        SetupMainCatList
        
        
    
    End If

End Sub

Private Sub chkFollowUp_Click()
    DataChanged = True
End Sub

Private Sub cmdCancel_Click()
    
If bWriteOK And modMain.blnWriteLessons Then
    If DataChanged Then
        If MsgBox("Changes have been made.  Do you want to lose the changes?", vbQuestion + vbYesNo, "Lose Changes") = vbNo Then
            GoTo exit_sub
        End If
    End If
End If
    Screen.MousePointer = vbHourglass
    
    mvarLessonID = ""
    Unload Me

    
exit_sub:
    Screen.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdCancel_Click"
    Resume exit_sub
    
End Sub

Private Sub cmdOK_Click()
    On Error GoTo err_handler
    
     Screen.MousePointer = vbHourglass

    'If no changes then just unload form
    If Not DataChanged Then
        Unload Me
        GoTo exit_sub
    End If
    
    'Changes made - validate
    If lstMainCat.ListIndex = -1 Then
        MsgBox "Please select a Main Category for Lesson Learned.", vbOK, "Input Error"
        lstMainCat.SetFocus
        GoTo exit_sub
    End If
    
    If lstMinorCat.ListIndex = -1 Then
        MsgBox "Please select a Minor Category for Lesson Learned.", vbOK, "Input Error"
        lstMinorCat.SetFocus
        GoTo exit_sub
    End If
            
    If Not IsValidDouble(txtProblemDepth.Text) Then
        MsgBox "Problem Depth must be empty or a valid number.", vbOK, "Input Error"
        txtProblemDepth.SetFocus
        GoTo exit_sub
    End If
    
    If Not IsDate(dtpProblemDate.value) Then
        MsgBox "Problem Date must be be a valid date.", vbOK, "Input Error"
        dtpProblemDate.SetFocus
        GoTo exit_sub
    End If
    
    'Make sure that an impact option has been selected
    If curImpact = C_IMPACT_NULL Then
        MsgBox "A Level of Impact on Operations must be selected.", vbOK, "Input Error"
        GoTo exit_sub
    End If
    
    'All ok - now save as new record
    If SaveLessonLearned Then
        Unload Me
    Else
        MsgBox "Unable to save Lesson Learned." & vbCrLf & vbCrLf & "Please check you have entered valid information.", vbOK, "Input Error"
    End If
exit_sub:
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdOK_Click"
    Resume exit_sub
    
End Sub







Private Sub cmdShowFormation_Click()
    If tdbgFormation.Visible Then
        tdbgFormation.Visible = False
    Else
        tdbgFormation.Visible = True
        
        tdbgFormation.SetFocus
    End If
End Sub

Private Sub dtpDateCompleted_Change()
    DataChanged = True
    dtpDateCompleted.DataChanged = True
    chkFollowUp.Enabled = IsNull(dtpDateCompleted.value)
End Sub

Private Sub dtpDateCompleted_Click()
    DataChanged = True
    dtpDateCompleted.DataChanged = True
    chkFollowUp.Enabled = IsNull(dtpDateCompleted.value)
End Sub

Private Sub dtpProblemDate_Change()
    dtpProblemDate.DataChanged = True
    DataChanged = True
End Sub

Private Sub Form_Click()
    tdbgFormation.Visible = False

End Sub

Private Sub Form_Initialize()
    'Default Mode is Edit
    mvarMode = C_MODE_EDIT
End Sub

Private Sub Form_Load()
    Dim sCap As String
    Dim i As Integer
    
    FontFormControls Me
    
    bKeepopenFormation = True
    Screen.MousePointer = vbHourglass
   
    mdiGeois.imlLessonFlag.ListImages(1).Draw Picture1(0).hDC, , , imlTransparent
    mdiGeois.imlLessonFlag.ListImages(2).Draw Picture1(1).hDC, , , imlTransparent
    mdiGeois.imlLessonFlag.ListImages(3).Draw Picture1(2).hDC, , , imlTransparent
    mdiGeois.imlLessonFlag.ListImages(4).Draw Picture1(3).hDC, , , imlTransparent
    
    'Do Control conversion to user units of measure
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    sCap = lblDepth.Caption
    lblDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("Lessons_Learnt", "LLDepth") & Mid(sCap, InStr(sCap, "(x") + 2)
    
    DataChanged = False
    
    'Set up Form with Defaults
    SetupPrimaryCatCombo
    
    'setup formations lookup table
    GetFormations Xformation, cu, mvarHoleID
    tdbgFormation.Array = Xformation
    tdbgFormation.Refresh
    tdbgFormation.RecordSelectors = False
    
    dtpProblemDate.value = Now()
    dtpDateCompleted.value = Now()
    dtpDateCompleted.value = Null
    txtProblemDepth.Text = ""
    curImpact = C_IMPACT_NULL
    
    ' If form open in view only mode disable all controls
    If mvarMode = C_MODE_VIEW Then
'        Frame1.Enabled = False
'        Frame3.Enabled = False
'        Frame4.Enabled = False
'        'Cannot disable Frame 2 - Has Tab Control to view info in it
'        txtProblemTitle.Enabled = False
'        txtFollowUpResults.Enabled = False
'        txtImmediateCause.Enabled = False
'        txtProblemDesc.Enabled = False
'        txtRootCause.Enabled = False
'        txtSolutionApplied.Enabled = False
        
        'Security
        LockFormControls Me, "LESSONS"
        cmdCancel.Enabled = True
        
'        lstMinorCat.Enabled = True
'        lstMainCat.Enabled = True
        sstLLDetails.Enabled = True
        cboPrimaryCat.Enabled = True
        cboPrimaryCat.Locked = True
        
    End If
    
    If mvarLessonID <> "" Then
        
        LoadLessonLearned
        
    Else
        
        'Setup categories
        If Len(mvarPrimaryId) > 0 Then
            For i = 0 To UBound(PrimaryArr)
                If PrimaryArr(i) = mvarPrimaryId Then
                    cboPrimaryCat.ListIndex = i
                    SetupMainCatList
                    Exit For
                End If
            Next i
            
            If Len(mvarMainId) > 0 Then
                For i = 0 To UBound(MainArr)
                    If MainArr(i) = mvarMainId Then
                        lstMainCat.ListIndex = i
                        SetupMinorCatList
                        Exit For
                    End If
                Next i
                
                If Len(mvarMinorId) > 0 Then
                
                    For i = 0 To UBound(MinorArr)
                        If MinorArr(i) = mvarMinorId Then
                            lstMinorCat.ListIndex = i
                            Exit For
                        End If
                    Next i
                
                End If
            End If
        End If
        
        cboPrimaryCat.DataChanged = False
        lstMainCat.DataChanged = False
        lstMinorCat.DataChanged = False
    
    End If
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Terminate()
    Set cu = Nothing
End Sub

Private Sub lstMainCat_Click()
    
    If (lstMainCat.ListIndex >= 0) And (MainArr(lstMainCat.ListIndex) <> mvarMainId) Then
        DataChanged = True
        mvarMainId = MainArr(lstMainCat.ListIndex)
        
        'Reset the minor category list
        mvarMinorId = 0
        SetupMinorCatList
    End If

End Sub

Private Sub tdbgFormation_LostFocus()
    tdbgFormation.Visible = False
End Sub

Private Sub tdbgFormation_SelChange(Cancel As Integer)
  tdbgFormation.SetFocus
End Sub

Private Sub tdbgFormation_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
   
   If (Not bWriteOK) Or (Not modMain.blnWriteLessons) Then Exit Sub
   
   txtFormation = Trim(tdbgFormation.Columns(1))
   sFTAuto = tdbgFormation.Columns(0)
   UserSetID = tdbgFormation.Columns(7)
   If Not bKeepopenFormation Then
     txtFormation.SetFocus
     txtFormation_Click
   Else
     bKeepopenFormation = False
   End If
   
End Sub

Private Sub lstMinorCat_Click()

    If (lstMinorCat.ListIndex >= 0) And (MinorArr(lstMinorCat.ListIndex) <> mvarMinorId) Then
        DataChanged = True
        mvarMinorId = MinorArr(lstMinorCat.ListIndex)
    End If

End Sub

Private Sub optImpact_Click(Index As Integer)
    curImpact = Index
    optImpactDataChanged = True
    DataChanged = True
End Sub


Private Sub txtFollowUpResults_Change()
    DataChanged = True
End Sub

Private Sub txtFormation_Change()
    DataChanged = True
End Sub

Private Sub txtFormation_Click()

    tdbgFormation.Visible = False
End Sub

Private Sub txtImmediateCause_Change()
    DataChanged = True
End Sub

Private Sub txtProblemDepth_Change()
    DataChanged = True
End Sub

Private Sub txtProblemDesc_Change()
    DataChanged = True
End Sub

Private Sub txtProblemTitle_Change()
    DataChanged = True
End Sub

Private Sub txtRootCause_Change()
    DataChanged = True
End Sub

Private Sub txtSolutionApplied_Change()
    DataChanged = True
End Sub
