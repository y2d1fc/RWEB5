VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLoggingRunsAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Logging  - Runs Add /Edit"
   ClientHeight    =   4710
   ClientLeft      =   1260
   ClientTop       =   2310
   ClientWidth     =   9975
   ControlBox      =   0   'False
   HelpContextID   =   41
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4710
   ScaleWidth      =   9975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   8640
      TabIndex        =   15
      Top             =   3710
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   8640
      TabIndex        =   14
      Top             =   4220
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Comments"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   120
      TabIndex        =   23
      Top             =   3260
      Width           =   8295
      Begin VB.TextBox txtComments 
         Height          =   975
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   12
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Wireline Logging Run "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3090
      Left            =   150
      TabIndex        =   13
      Top             =   105
      Width           =   9015
      Begin MSComCtl2.DTPicker dtpRunDate 
         Height          =   315
         Left            =   1560
         TabIndex        =   1
         Top             =   600
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         Format          =   16121857
         CurrentDate     =   36711
      End
      Begin VB.CheckBox chkUseforhorner 
         Caption         =   "Use for Horner Plot"
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   2660
         Width           =   2175
      End
      Begin VB.TextBox txtMaxBHTDepth 
         Height          =   315
         Left            =   6720
         TabIndex        =   11
         Top             =   2400
         Width           =   1215
      End
      Begin VB.TextBox txtMaxBHT 
         Height          =   315
         Left            =   6720
         TabIndex        =   10
         Top             =   2040
         Width           =   1215
      End
      Begin VB.TextBox txtRepeatToDepth 
         Height          =   315
         Left            =   6720
         TabIndex        =   9
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtRepeatFromDepth 
         Height          =   315
         Left            =   6720
         TabIndex        =   8
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtLogToDepth 
         Height          =   315
         Left            =   6720
         TabIndex        =   7
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtLogFromDepth 
         Height          =   315
         Left            =   6720
         TabIndex        =   6
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtToolString 
         Height          =   315
         Left            =   1560
         TabIndex        =   3
         Top             =   2040
         Width           =   2175
      End
      Begin VB.TextBox txtRunNumber 
         Height          =   315
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   0
         Top             =   240
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpTimeLgrOnBottom 
         Height          =   315
         Left            =   6720
         TabIndex        =   4
         ToolTipText     =   "Enable checkbox to select a date"
         Top             =   240
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   16121857
         CurrentDate     =   36711
      End
      Begin TrueDBGrid80.TDBGrid dbMudSelect 
         Height          =   315
         Left            =   1560
         TabIndex        =   2
         Top             =   1680
         Width           =   2175
         _ExtentX        =   3836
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
      Begin TrueDBGrid80.TDBGrid dbWirelineClass 
         Height          =   315
         Left            =   1560
         TabIndex        =   29
         Top             =   960
         Width           =   2415
         _ExtentX        =   4260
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
      Begin TrueDBGrid80.TDBGrid dbWirelineSubClass 
         Height          =   315
         Left            =   1560
         TabIndex        =   31
         Top             =   1320
         Width           =   2415
         _ExtentX        =   4260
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub Class"
         Height          =   255
         Index           =   24
         Left            =   480
         TabIndex        =   30
         Top             =   1380
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Class"
         Height          =   255
         Index           =   23
         Left            =   480
         TabIndex        =   28
         Top             =   1020
         Width           =   975
      End
      Begin VB.Label lblMaxBHTDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Max BHT Depth (x TVDRT)"
         Height          =   255
         Left            =   4230
         TabIndex        =   27
         Top             =   2460
         Width           =   2445
      End
      Begin VB.Label lblMaxBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Max BHT (x)"
         Height          =   255
         Left            =   4200
         TabIndex        =   26
         Top             =   2100
         Width           =   2445
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Time Date Logger on Bottom"
         Height          =   255
         Index           =   8
         Left            =   4065
         TabIndex        =   25
         Top             =   300
         Width           =   2565
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Check Date"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   24
         Top             =   1740
         Width           =   1350
      End
      Begin VB.Label lblRepeatToDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Repeat To Depth (x MDRT)"
         Height          =   255
         Left            =   4080
         TabIndex        =   22
         Top             =   1740
         Width           =   2565
      End
      Begin VB.Label lblRepeatFromDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Repeat From Depth (x MDRT)"
         Height          =   255
         Left            =   4080
         TabIndex        =   21
         Top             =   1380
         Width           =   2565
      End
      Begin VB.Label lblLogToDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Log To Depth (x MDRT)"
         Height          =   255
         Left            =   4080
         TabIndex        =   20
         Top             =   1020
         Width           =   2565
      End
      Begin VB.Label lblLogFromDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Log From Depth (x MDRT)"
         Height          =   255
         Left            =   4065
         TabIndex        =   19
         Top             =   660
         Width           =   2565
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool String"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   18
         Top             =   2100
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Run Date"
         Height          =   255
         Index           =   1
         Left            =   480
         TabIndex        =   17
         Top             =   660
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Run Number"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   300
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmLoggingRunsAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 41
Option Explicit

'Const sDATEFORMAT = "dd/mm/yyyy"
'Const sDATETIMEFORMAT = "dd/mm/yyyy hh:mm:ss"
'Public lCurrentLoggingSuite As Long
Public Retval As Integer
Public dRunDate As Date
Public dTimeLgrOnBottom As Variant
Public fMaxBHT As Variant
Public fMaxBHTDepth As Variant
Public lRunNumber As String 'Long
Public lMudSelect As Long
Public dDateMudCheck As Date
Public sToolString As String
Public fLogFromDepth As Variant
Public fLogToDepth As Variant
Public fRepeatFromDepth As Variant
Public fRepeatToDepth As Variant
Public sComments As String
Public sUseforhorner As Boolean

Public sWirelineClassId As String
Public sWirelineSubClassId As String

Dim xMudSelect As XArrayDB


Public Sub InitialiseAdd()
On Error GoTo err_handler

    Dim i As Integer
    ' We're adding a new Run
    Retval = ok
    'isAdd = True
    btnOK.Caption = "Add"
    'iActionx = btnOK.left
    btnCancel.Visible = True
    frmLoggingRunsAE.Caption = "Add New Logging Run"
    
    'cmbMudSelect.ListIndex = -1
    xMudSelect(0, 0) = ""
    dbMudSelect.ReBind

    ' Display the initial information on the form
    txtRunNumber.Text = ""
    dtpRunDate.value = Date
    dtpTimeLgrOnBottom.value = Now  'Just to give a default
    dtpTimeLgrOnBottom.value = Null
    txtToolString.Text = ""
    txtLogFromDepth.Text = ""
    txtLogToDepth.Text = ""
    txtRepeatFromDepth.Text = ""
    txtRepeatToDepth.Text = ""
    txtMaxBHT.Text = ""
    txtMaxBHTDepth.Text = ""
    txtComments.Text = ""
    chkUseforhorner.value = vbChecked
    ControlsChanged Me, True
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".InitialiseAdd"
  Resume exit_sub
  
End Sub
Public Sub InitialiseEdit()
On Error GoTo err_handler
    
   Retval = ok
   btnOK.Caption = "OK"
   btnCancel.Visible = True
   
   If bWriteOK And modMain.blnWriteLogging Then
      frmLoggingRunsAE.Caption = "Edit Existing Logging Run"
   Else
      frmLoggingRunsAE.Caption = "View Existing Logging Run"
   End If
    dtpRunDate.value = dRunDate
    If IsNull(dTimeLgrOnBottom) Then
      dtpTimeLgrOnBottom.value = Now  'Just to give a default
        dtpTimeLgrOnBottom.value = Null 'Empty
    Else
        dtpTimeLgrOnBottom.value = Format(dTimeLgrOnBottom, "dd-Mmm-yyyy HH:nn:ss")
    End If
'   cmbMudSelect.Text = Format(dDateMudCheck, "dd-Mmm-yyyy")
'   txtMaxBHT.Text = IIf(IsNull(fMaxBHT), "", fMaxBHT)
'   txtMaxBHTDepth.Text = IIf(IsNull(fMaxBHTDepth), "", fMaxBHTDepth)
    txtRunNumber.Text = lRunNumber
    txtToolString.Text = IIf(IsNull(sToolString), "", sToolString)
'   txtLogFromDepth.Text = IIf(IsNull(fLogFromDepth), "", fLogFromDepth)
'   txtLogToDepth.Text = IIf(IsNull(fLogToDepth), "", fLogToDepth)
'   txtRepeatFromDepth.Text = IIf(IsNull(fRepeatFromDepth), "", fRepeatFromDepth)
'   txtRepeatToDepth.Text = IIf(IsNull(fRepeatToDepth), "", fRepeatToDepth)
    txtComments = IIf(IsNull(sComments), "", sComments)
    If sUseforhorner = True Then
        chkUseforhorner.value = vbChecked
    Else
        chkUseforhorner.value = vbUnchecked
    End If
    
    ControlsChanged Me, False
    
   LockFormControls Me, "LOGGING"
   btnCancel.Enabled = True
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
    Resume exit_sub

End Sub



Private Sub btnCancel_Click()
    Retval = Cancel
    Unload Me
End Sub


Private Sub btnOK_Click()
    Dim sError As String
Dim lVar As Long

    On Error GoTo err_handler

    ' Validate this information
    sError = ValidateLoggingRun()
    
    If Len(sError) = 0 Then
        ' No validation errors
        dRunDate = dtpRunDate.value
        dTimeLgrOnBottom = dtpTimeLgrOnBottom.value
        lRunNumber = txtRunNumber.Text
        'lMudSelect = rs_MudSelect.Fields("Sequence").Value
        
        'dDateMudCheck = cmbMudSelect.Text
        For lVar = 0 To dbMudSelect.Columns(0).ValueItems.Count - 1
            If dbMudSelect.Columns(0).ValueItems(lVar).value = dbMudSelect.Columns(0).value Then
                dDateMudCheck = dbMudSelect.Columns(0).ValueItems(lVar).DisplayValue
                Exit For
            End If
        Next lVar
        
        sToolString = Trim(txtToolString.Text)
        fLogFromDepth = txtLogFromDepth.Text
        fLogToDepth = txtLogToDepth.Text
        fRepeatFromDepth = txtRepeatFromDepth.Text
        fRepeatToDepth = txtRepeatToDepth.Text
        fMaxBHT = txtMaxBHT.Text
        fMaxBHTDepth = txtMaxBHTDepth.Text
        sUseforhorner = chkUseforhorner.value
        sComments = txtComments.Text
        sWirelineClassId = Trim(dbWirelineClass.Columns(0).value)
        sWirelineSubClassId = Trim(dbWirelineSubClass.Columns(0).value)
      ' Tell the calling function everything is hunky dory
        Retval = ok
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
  Resume exit_sub
  
End Sub

Private Function ValidateLoggingRun() As String
    Dim i As Integer
    
    On Error GoTo err_handler
    
    ValidateLoggingRun = ""
    
    ' Mandatory fields
    If Not (Len(txtRunNumber.Text) > 0) Then
        ValidateLoggingRun = "Run_Number" & VMANDATORY
        Call MoveToTextBox(txtRunNumber)
    End If
    
   'If Not (Len(mtxtRunDate.Text) > 0) Then
   '    ValidateLoggingRun = "Run_Date" & VMANDATORY
   '    Call MoveToTextBox(txtRunDate)
   'End If
    
    'If Not (Len(cmbMudSelect.Text)) > 0 Then
    If Not (Len(dbMudSelect.Columns(0).value)) > 0 Then
        ValidateLoggingRun = "Select Mud Date" & VMANDATORY
        dbMudSelect.SetFocus
    End If
    
        
        
        
    ' Double fields contain numeric info only
        'If Not (IsValidDouble(txtRunNumber)) Then
        '    ValidateLoggingRun = "Run_Number " & VNOTDOUBLE
        '    Call MoveToTextBox(txtRunNumber)
        'End If
    
        If Not (IsValidDouble(txtLogFromDepth.Text)) Then
            ValidateLoggingRun = "Log_From_Depth " & VNOTDOUBLE
            Call MoveToTextBox(txtLogFromDepth)
        End If
    
        If Not (IsValidDouble(txtLogToDepth.Text)) Then
            ValidateLoggingRun = "Log_To_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtLogToDepth)
        End If
        If Not (IsValidDouble(txtMaxBHT.Text)) Then
            ValidateLoggingRun = "Max_BHT " & VNOTDOUBLE
            Call MoveToTextBox(txtMaxBHT)
        End If
    
        If Not (IsValidDouble(txtMaxBHTDepth.Text)) Then
            ValidateLoggingRun = "Max_BHT_depth" & VNOTDOUBLE
            Call MoveToTextBox(txtMaxBHTDepth)
        End If
        
        
        If Not (IsValidDouble(txtRepeatFromDepth.Text)) Then
            ValidateLoggingRun = "Repeat_From_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtRepeatFromDepth)
        End If
        If Not (IsValidDouble(txtRepeatToDepth.Text)) Then
            ValidateLoggingRun = "RepeatTo Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtRepeatToDepth)
        End If
       
        
    'Check date entry fields
    
    'If mtxtRunDate <> "__/__/____" And Not (IsValidDate(mtxtRunDate)) Then
    '        ValidateLoggingRun = "RunDate" & VNOTDATE
    '        Call MoveToTextBox(mtxtRunDate)
    'End If
    'If Not (Len(txtComments.Text) > 0) Then
    '        txtComments.Text = "<None>"
    'End If
    
  
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ValidateLoggingRun"
  Resume exit_function
    
End Function



Private Sub dbMudSelect_Change()
  dbMudSelect.DataChanged = True
End Sub

Private Sub dbWirelineSubClass_Click()
   If dbWirelineClass.Columns(0).value <> "" Then
      db_Load_WirelineSubClass (dbWirelineClass.Columns(0).value)
   End If
   
End Sub

Private Sub dtpRunDate_Change()
  dtpRunDate.DataChanged = True
End Sub

Private Sub dtpTimeLgrOnBottom_Change()
  dtpTimeLgrOnBottom.DataChanged = True
End Sub

Private Sub Form_Activate()
  txtRunNumber.SetFocus
End Sub

Private Sub db_Load_WirelineClass()
Dim sSql As String
Dim rs_Recordset As ADODB.Recordset
Dim rs_WDS As ADODB.Recordset
Dim xProject As XArrayDB
Dim cItem As TrueDBGrid80.ValueItem
Dim sSelectedProject As String
   
    

On Error GoTo err_handler
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
  sSql = " Select '{00000000-0000-0000-0000-000000000000}' as WirelineClassId, '' as WirelineClassDescription " _
         & " Union All " _
         & "Select WirelineClassId, WirelineClassDescription " _
         & "From LU_WirelineClass " _
         & "order by WirelineClassDescription"
  
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

    dbWirelineClass.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs_Recordset.MoveFirst
    Do While Not rs_Recordset.EOF
        cItem.value = rs_Recordset!WirelineClassId
        cItem.DisplayValue = rs_Recordset!WirelineClassDescription
        dbWirelineClass.Columns(0).ValueItems.Add cItem
        rs_Recordset.MoveNext
    Loop

    Set xProject = New XArrayDB
    xProject.ReDim 0, 0, 0, 0
        
    'Current project
    'If IsNull(rsWirelineLogging.fields("WirelineClassId")) Then rsWirelineLogging.fields("WirelineClassId") = dflt_Country_Id
    If Not IsNull(sWirelineClassId) And sWirelineClassId <> "" And dbWirelineClass.Columns(0).ValueItems.Count > 0 Then
        xProject(0, 0) = sWirelineClassId
    End If
    
    
    
   Set dbWirelineClass.Array = xProject
    dbWirelineClass.ReBind

   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub


Private Sub db_Load_WirelineSubClass(ByVal wirelineClass As String, Optional ByVal bFromLoad As Boolean = True)
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   Dim rs_WDS As ADODB.Recordset
   Dim xProject As XArrayDB
   Dim cItem As TrueDBGrid80.ValueItem
   Dim sSelectedProject As String

   On Error GoTo err_handler
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSql = " Select '{00000000-0000-0000-0000-000000000000}' as WirelineSubClassId, '' as WirelineSubClassDescription " _
          & " Union All " _
          & " Select WirelineSubClassId, WirelineSubClassDescription " _
          & "From LU_WirelineSubClass Where WirelineClassId = " & SqlChar(wirelineClass) & " " _
          & "order by WirelineSubClassDescription"
  
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   
   dbWirelineSubClass.Columns(0).ValueItems.Clear
   Set cItem = New TrueDBGrid80.ValueItem
   If rs_Recordset.RecordCount > 0 Then
      rs_Recordset.MoveFirst
      Do While Not rs_Recordset.EOF
          cItem.value = rs_Recordset!WirelineSubClassId
          cItem.DisplayValue = rs_Recordset!WirelineSubClassDescription
          dbWirelineSubClass.Columns(0).ValueItems.Add cItem
          rs_Recordset.MoveNext
      Loop
   End If
    
   Set xProject = New XArrayDB
   xProject.ReDim 0, 0, 0, 0
        
   'Current project
   If Not bFromLoad Then
      sWirelineSubClassId = "{00000000-0000-0000-0000-000000000000}"
      dbWirelineSubClass.Columns(0).value = sWirelineSubClassId
   End If
   If Not IsNull(sWirelineSubClassId) And sWirelineSubClassId <> "" And dbWirelineSubClass.Columns(0).ValueItems.Count > 0 Then
       xProject(0, 0) = sWirelineSubClassId
   End If
    
    
    
   Set dbWirelineSubClass.Array = xProject
   dbWirelineSubClass.ReBind

   Set rs_Recordset = Nothing
   
exit_sub:
   RWEB_Close
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
   Resume exit_sub

End Sub

Public Sub loadComboDefault()
   Dim lBackColour As Long
   InitGridCombo dbWirelineClass
   InitGridCombo dbWirelineSubClass
   
   lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   dbWirelineClass.Enabled = bWriteOK
   dbWirelineClass.BackColor = lBackColour
    
   dbWirelineSubClass.Enabled = bWriteOK
   dbWirelineSubClass.BackColor = lBackColour
   
   db_Load_WirelineClass
   
   If sWirelineClassId = "" Then
      sWirelineClassId = "{00000000-0000-0000-0000-000000000000}"
   End If
   
   db_Load_WirelineSubClass (sWirelineClassId)
End Sub


Private Sub Form_Load()

Dim rs_MudSelect As ADODB.Recordset  ', db As DAO.Database
Dim sSql As String
'Dim i As Long
'Dim DateMudCheck() As Variant
Dim cItem As TrueDBGrid80.ValueItem

    On Error GoTo err_handler
    
    FontFormControls Me
    
    InitGridCombo dbMudSelect
    
    Set xMudSelect = New XArrayDB
    xMudSelect.ReDim 0, 0, 0, 0
    Set dbMudSelect.Array = xMudSelect
    dbMudSelect.ReBind
    
    dtpRunDate.CustomFormat = "dd-MMM-yyyy"
    dtpRunDate.Format = dtpCustom
    dtpTimeLgrOnBottom.CustomFormat = "dd-MMM-yyyy HH:mm"
    dtpTimeLgrOnBottom.Format = dtpCustom
  
 'Initialise the MudSelect Combo
    sSql = "SELECT WMAuto, Date_Mud_Check FROM Wireline_Mud_Table" _
        & " WHERE WHAuto = " & SqlChar(lCurrentLoggingSuite) _
        & " ORDER BY Date_Mud_Check"
              
 '  Set db = OpenDatabase(sdbpathname)
    RWEB_Open
    Set rs_MudSelect = New ADODB.Recordset  '.OpenRecordset(sSQL, dbOpenForwardOnly)
    rs_MudSelect.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_MudSelect.ActiveConnection = Nothing
    RWEB_Close
    
    dbMudSelect.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    
    If rs_MudSelect.EOF Then
        'cmbMudSelect.Enabled = False
        dbMudSelect.Enabled = False
    Else
  '   rs_Formations.MoveFirst
      'ReDim DateMudCheck(0 To 1, 0 To rs_MudSelect.RecordCount - 1)
      'DateMudCheck = rs_MudSelect.GetRows
      
      'For i = 0 To UBound(DateMudCheck, 2)
      '  DateMudCheck(1, i) = Format(DateMudCheck(1, i), "dd-Mmm-yyyy")
      'Next
      
      rs_MudSelect.MoveFirst
      Do While Not rs_MudSelect.EOF
        cItem.value = rs_MudSelect!WMAuto
        cItem.DisplayValue = Format$(rs_MudSelect!Date_Mud_Check, "dd-Mmm-yyyy")
        dbMudSelect.Columns(0).ValueItems.Add cItem
        rs_MudSelect.MoveNext
      Loop
      
      'cmbMudSelect.Clear
      'cmbMudSelect.Column() = DateMudCheck
       
    End If
    
    rs_MudSelect.Close
    Set rs_MudSelect = Nothing
 '  db.Close
 '  Set db = Nothing
    
   
    
    'xCentre Me
    
exit_sub:
   RWEB_Close
 Exit Sub
 
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
  
End Sub



Private Sub txtLogFromDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub



Private Sub txtLogToDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub





Private Sub txtMaxBHT_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub


Private Sub txtMaxBHTDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub

Private Sub txtRepeatFromDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub



Private Sub txtRepeatToDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub

Private Sub txtRunNumber_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select

End Sub



Private Sub txtToolString_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
 End Select
End Sub
