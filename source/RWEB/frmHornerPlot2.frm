VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGraphing.ocx"
Begin VB.Form frmHornerPlot 
   Caption         =   "Horner Plot"
   ClientHeight    =   9045
   ClientLeft      =   705
   ClientTop       =   735
   ClientWidth     =   14655
   HelpContextID   =   41
   Icon            =   "frmHornerPlot2.frx":0000
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   ScaleHeight     =   9045
   ScaleWidth      =   14655
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame4 
      Caption         =   "Normalized"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   11205
      TabIndex        =   47
      Top             =   6330
      Width           =   1935
      Begin VB.CheckBox chkNormalize 
         Caption         =   "Show Normalized"
         Height          =   225
         Left            =   120
         TabIndex        =   50
         Top             =   360
         Width           =   1545
      End
      Begin VB.OptionButton optNormalizedTemp 
         Caption         =   "Standard"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   49
         Top             =   730
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton optNormalizedTemp 
         Caption         =   "Correct for air and water gap"
         Height          =   405
         Index           =   1
         Left            =   120
         TabIndex        =   48
         Top             =   990
         Width           =   1680
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Temperature"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   9675
      TabIndex        =   44
      Top             =   6330
      Width           =   1425
      Begin VB.OptionButton optPlotTemp 
         Caption         =   "Use Surface"
         Height          =   255
         Index           =   1
         Left            =   90
         TabIndex        =   46
         Top             =   690
         Width           =   1215
      End
      Begin VB.OptionButton optPlotTemp 
         Caption         =   "Use Seabed"
         Height          =   255
         Index           =   0
         Left            =   90
         TabIndex        =   45
         Top             =   450
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "&Print"
      Height          =   375
      Left            =   13275
      TabIndex        =   42
      Top             =   6915
      Width           =   1215
   End
   Begin PDSIGraphing.PDSIGraph graGradient 
      Height          =   2355
      Left            =   4350
      TabIndex        =   41
      Top             =   330
      Width           =   3045
      _ExtentX        =   5371
      _ExtentY        =   4154
   End
   Begin VB.PictureBox picData 
      Height          =   4905
      Left            =   1800
      ScaleHeight     =   4845
      ScaleWidth      =   6585
      TabIndex        =   30
      Top             =   1080
      Visible         =   0   'False
      Width           =   6645
      Begin TrueDBGrid80.TDBGrid grdTemp 
         Height          =   465
         Left            =   0
         TabIndex        =   38
         Top             =   3240
         Width           =   6315
         _ExtentX        =   11139
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(42)  =   "Named:id=29:Normal"
         _StyleDefs(43)  =   ":id=29,.parent=0"
         _StyleDefs(44)  =   "Named:id=30:Heading"
         _StyleDefs(45)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(46)  =   ":id=30,.wraptext=-1"
         _StyleDefs(47)  =   "Named:id=31:Footing"
         _StyleDefs(48)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(49)  =   "Named:id=32:Selected"
         _StyleDefs(50)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(51)  =   "Named:id=33:Caption"
         _StyleDefs(52)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(53)  =   "Named:id=34:HighlightRow"
         _StyleDefs(54)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(55)  =   "Named:id=35:EvenRow"
         _StyleDefs(56)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(57)  =   "Named:id=36:OddRow"
         _StyleDefs(58)  =   ":id=36,.parent=29"
         _StyleDefs(59)  =   "Named:id=43:RecordSelector"
         _StyleDefs(60)  =   ":id=43,.parent=30"
         _StyleDefs(61)  =   "Named:id=46:FilterBar"
         _StyleDefs(62)  =   ":id=46,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid grdAveGradient 
         Height          =   465
         Left            =   0
         TabIndex        =   37
         Top             =   2790
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
         _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=52,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=49,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=50,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=51,.parent=15"
         _StyleDefs(42)  =   "Named:id=29:Normal"
         _StyleDefs(43)  =   ":id=29,.parent=0"
         _StyleDefs(44)  =   "Named:id=30:Heading"
         _StyleDefs(45)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(46)  =   ":id=30,.wraptext=-1"
         _StyleDefs(47)  =   "Named:id=31:Footing"
         _StyleDefs(48)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(49)  =   "Named:id=32:Selected"
         _StyleDefs(50)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(51)  =   "Named:id=33:Caption"
         _StyleDefs(52)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(53)  =   "Named:id=34:HighlightRow"
         _StyleDefs(54)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(55)  =   "Named:id=35:EvenRow"
         _StyleDefs(56)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(57)  =   "Named:id=36:OddRow"
         _StyleDefs(58)  =   ":id=36,.parent=29"
         _StyleDefs(59)  =   "Named:id=55:RecordSelector"
         _StyleDefs(60)  =   ":id=55,.parent=30"
         _StyleDefs(61)  =   "Named:id=58:FilterBar"
         _StyleDefs(62)  =   ":id=58,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid grdMain 
         Height          =   465
         Left            =   0
         TabIndex        =   35
         Top             =   30
         Width           =   9990
         _ExtentX        =   17621
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=45,.parent=2,.namedParent=47"
         _StyleDefs(17)  =   "FilterBarStyle:id=48,.parent=1,.namedParent=50"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=46,.parent=45"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=49,.parent=48"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=44,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=41,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=42,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=43,.parent=15"
         _StyleDefs(46)  =   "Named:id=29:Normal"
         _StyleDefs(47)  =   ":id=29,.parent=0"
         _StyleDefs(48)  =   "Named:id=30:Heading"
         _StyleDefs(49)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(50)  =   ":id=30,.wraptext=-1"
         _StyleDefs(51)  =   "Named:id=31:Footing"
         _StyleDefs(52)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(53)  =   "Named:id=32:Selected"
         _StyleDefs(54)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(55)  =   "Named:id=33:Caption"
         _StyleDefs(56)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(57)  =   "Named:id=34:HighlightRow"
         _StyleDefs(58)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(59)  =   "Named:id=35:EvenRow"
         _StyleDefs(60)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(61)  =   "Named:id=36:OddRow"
         _StyleDefs(62)  =   ":id=36,.parent=29"
         _StyleDefs(63)  =   "Named:id=47:RecordSelector"
         _StyleDefs(64)  =   ":id=47,.parent=30"
         _StyleDefs(65)  =   "Named:id=50:FilterBar"
         _StyleDefs(66)  =   ":id=50,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid grdGradient 
         Height          =   465
         Left            =   0
         TabIndex        =   32
         Top             =   1890
         Width           =   9990
         _ExtentX        =   17621
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
         _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=44,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=41,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=42,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=43,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=48,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=45,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=46,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=47,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=52,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=49,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=50,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=51,.parent=15"
         _StyleDefs(54)  =   "Named:id=29:Normal"
         _StyleDefs(55)  =   ":id=29,.parent=0"
         _StyleDefs(56)  =   "Named:id=30:Heading"
         _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(58)  =   ":id=30,.wraptext=-1"
         _StyleDefs(59)  =   "Named:id=31:Footing"
         _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(61)  =   "Named:id=32:Selected"
         _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=33:Caption"
         _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(65)  =   "Named:id=34:HighlightRow"
         _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(67)  =   "Named:id=35:EvenRow"
         _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(69)  =   "Named:id=36:OddRow"
         _StyleDefs(70)  =   ":id=36,.parent=29"
         _StyleDefs(71)  =   "Named:id=55:RecordSelector"
         _StyleDefs(72)  =   ":id=55,.parent=30"
         _StyleDefs(73)  =   "Named:id=58:FilterBar"
         _StyleDefs(74)  =   ":id=58,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid grdHornerData 
         Height          =   465
         Left            =   0
         TabIndex        =   31
         Top             =   1170
         Width           =   9990
         _ExtentX        =   17621
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Depth"
         Columns(0).DataField=   ""
         Columns(0).NumberFormat=   "General Number"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Temp"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "t"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "tx"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "t/(tx+t)"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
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
         DeadAreaBackColor=   14215660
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bgcolor=&H80000005&"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=65,.parent=2,.namedParent=67"
         _StyleDefs(17)  =   "FilterBarStyle:id=68,.parent=1,.namedParent=70"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=66,.parent=65"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=69,.parent=68"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=40,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=37,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=38,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=39,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=28,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=44,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=41,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=42,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=43,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=56,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=53,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=54,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=55,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=64,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=61,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=62,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=63,.parent=15"
         _StyleDefs(54)  =   "Named:id=29:Normal"
         _StyleDefs(55)  =   ":id=29,.parent=0,.bgcolor=&H80000005&"
         _StyleDefs(56)  =   "Named:id=30:Heading"
         _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(58)  =   ":id=30,.wraptext=-1,.bold=0,.fontsize=825,.italic=0,.underline=0"
         _StyleDefs(59)  =   ":id=30,.strikethrough=0,.charset=0"
         _StyleDefs(60)  =   ":id=30,.fontname=MS Sans Serif"
         _StyleDefs(61)  =   "Named:id=31:Footing"
         _StyleDefs(62)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(63)  =   "Named:id=32:Selected"
         _StyleDefs(64)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(65)  =   "Named:id=33:Caption"
         _StyleDefs(66)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(67)  =   "Named:id=34:HighlightRow"
         _StyleDefs(68)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(69)  =   "Named:id=35:EvenRow"
         _StyleDefs(70)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(71)  =   "Named:id=36:OddRow"
         _StyleDefs(72)  =   ":id=36,.parent=29"
         _StyleDefs(73)  =   "Named:id=67:RecordSelector"
         _StyleDefs(74)  =   ":id=67,.parent=30"
         _StyleDefs(75)  =   "Named:id=70:FilterBar"
         _StyleDefs(76)  =   ":id=70,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid grdGradientValue 
         Height          =   465
         Left            =   0
         TabIndex        =   36
         Top             =   2340
         Width           =   9990
         _ExtentX        =   17621
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=65,.parent=2,.namedParent=67"
         _StyleDefs(17)  =   "FilterBarStyle:id=68,.parent=1,.namedParent=70"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=66,.parent=65"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=69,.parent=68"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=56,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=53,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=54,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=55,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=60,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=64,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=61,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=62,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=63,.parent=15"
         _StyleDefs(54)  =   "Named:id=29:Normal"
         _StyleDefs(55)  =   ":id=29,.parent=0"
         _StyleDefs(56)  =   "Named:id=30:Heading"
         _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(58)  =   ":id=30,.wraptext=-1"
         _StyleDefs(59)  =   "Named:id=31:Footing"
         _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(61)  =   "Named:id=32:Selected"
         _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=33:Caption"
         _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(65)  =   "Named:id=34:HighlightRow"
         _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(67)  =   "Named:id=35:EvenRow"
         _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(69)  =   "Named:id=36:OddRow"
         _StyleDefs(70)  =   ":id=36,.parent=29"
         _StyleDefs(71)  =   "Named:id=67:RecordSelector"
         _StyleDefs(72)  =   ":id=67,.parent=30"
         _StyleDefs(73)  =   "Named:id=70:FilterBar"
         _StyleDefs(74)  =   ":id=70,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid grdShell 
         Height          =   465
         Left            =   0
         TabIndex        =   39
         Top             =   4380
         Width           =   6315
         _ExtentX        =   11139
         _ExtentY        =   820
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(42)  =   "Named:id=29:Normal"
         _StyleDefs(43)  =   ":id=29,.parent=0"
         _StyleDefs(44)  =   "Named:id=30:Heading"
         _StyleDefs(45)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(46)  =   ":id=30,.wraptext=-1"
         _StyleDefs(47)  =   "Named:id=31:Footing"
         _StyleDefs(48)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(49)  =   "Named:id=32:Selected"
         _StyleDefs(50)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(51)  =   "Named:id=33:Caption"
         _StyleDefs(52)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(53)  =   "Named:id=34:HighlightRow"
         _StyleDefs(54)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(55)  =   "Named:id=35:EvenRow"
         _StyleDefs(56)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(57)  =   "Named:id=36:OddRow"
         _StyleDefs(58)  =   ":id=36,.parent=29"
         _StyleDefs(59)  =   "Named:id=43:RecordSelector"
         _StyleDefs(60)  =   ":id=43,.parent=30"
         _StyleDefs(61)  =   "Named:id=46:FilterBar"
         _StyleDefs(62)  =   ":id=46,.parent=29"
      End
      Begin VB.Label lblCorrectionFactor 
         BackColor       =   &H000000FF&
         Caption         =   "(Northwest Shelf correction factor is Extrap. BHT * 1.09)"
         Height          =   195
         Left            =   0
         TabIndex        =   29
         Top             =   3690
         Width           =   3945
      End
      Begin VB.Label lblShell 
         BackColor       =   &H000000FF&
         Caption         =   "Shell Method"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   0
         TabIndex        =   40
         Top             =   4110
         Width           =   3000
      End
      Begin VB.Label lblGeothermal 
         BackColor       =   &H000000FF&
         Caption         =   " Geothermal Gradient Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   0
         TabIndex        =   34
         Top             =   1620
         Width           =   3000
      End
      Begin VB.Label lblHorner 
         AutoSize        =   -1  'True
         BackColor       =   &H000000FF&
         Caption         =   " Horner Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   0
         TabIndex        =   33
         Top             =   900
         Width           =   1440
      End
   End
   Begin PDSIGraphing.PDSIGraph graHorner 
      Height          =   3135
      Left            =   300
      TabIndex        =   28
      Top             =   360
      Visible         =   0   'False
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   5530
   End
   Begin VB.Frame Frame3 
      Caption         =   "Display"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   7890
      TabIndex        =   15
      Top             =   6330
      Width           =   1665
      Begin VB.OptionButton optPlotType 
         Caption         =   "Geothermal Data"
         Height          =   255
         Index           =   3
         Left            =   90
         TabIndex        =   19
         Top             =   1070
         Width           =   1545
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Horner Data"
         Height          =   255
         Index           =   2
         Left            =   90
         TabIndex        =   18
         Top             =   830
         Width           =   1335
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Gradient Plot"
         Height          =   255
         Index           =   1
         Left            =   90
         TabIndex        =   17
         Top             =   590
         Width           =   1335
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Horner Plot"
         Height          =   255
         Index           =   0
         Left            =   90
         TabIndex        =   16
         Top             =   350
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   13275
      TabIndex        =   2
      Top             =   7425
      Width           =   1215
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "&Refresh"
      Enabled         =   0   'False
      Height          =   375
      Left            =   13275
      TabIndex        =   1
      Top             =   6405
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Returned Data (Checked BHT and Gradient will be saved to database)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   90
      TabIndex        =   0
      Top             =   6330
      Width           =   7695
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   3
         Left            =   7260
         TabIndex        =   27
         Top             =   1095
         Width           =   255
      End
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   2
         Left            =   7260
         TabIndex        =   26
         Top             =   810
         Width           =   255
      End
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   1
         Left            =   7260
         TabIndex        =   25
         Top             =   525
         Width           =   255
      End
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   0
         Left            =   7260
         TabIndex        =   24
         Top             =   240
         Value           =   1  'Checked
         Width           =   255
      End
      Begin VB.TextBox txtAverageBHT 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2550
         TabIndex        =   21
         Top             =   1095
         Width           =   945
      End
      Begin VB.TextBox txtAverageGradient 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   20
         Top             =   1095
         Width           =   945
      End
      Begin VB.TextBox txtShellGradient 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   14
         Top             =   810
         Width           =   945
      End
      Begin VB.TextBox txtHornerModGradient 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   13
         Top             =   525
         Width           =   945
      End
      Begin VB.TextBox txtHornerGradient 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   12
         Top             =   240
         Width           =   945
      End
      Begin VB.TextBox txtShellBHT 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2550
         TabIndex        =   8
         Top             =   810
         Width           =   945
      End
      Begin VB.TextBox txtHornerModBHT 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2550
         TabIndex        =   7
         Top             =   525
         Width           =   945
      End
      Begin VB.TextBox txtExtrapHornerBHT 
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2550
         TabIndex        =   6
         Top             =   240
         Width           =   945
      End
      Begin VB.Label lblAverageBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Average BHT (x)"
         Height          =   255
         Left            =   480
         TabIndex        =   23
         Top             =   1125
         Width           =   2025
      End
      Begin VB.Label lblAverageGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Average Gradient (x)"
         Height          =   255
         Left            =   3660
         TabIndex        =   22
         Top             =   1125
         Width           =   2385
      End
      Begin VB.Label lblShellGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Shell Gradient (x)"
         Height          =   255
         Left            =   3660
         TabIndex        =   11
         Top             =   840
         Width           =   2385
      End
      Begin VB.Label lblHornerModGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Horner Mod. Gradient (x)"
         Height          =   255
         Left            =   3570
         TabIndex        =   10
         Top             =   555
         Width           =   2475
      End
      Begin VB.Label lblHornerGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Horner Gradient (x)"
         Height          =   255
         Left            =   3660
         TabIndex        =   9
         Top             =   270
         Width           =   2385
      End
      Begin VB.Label lblShellBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Extrap. Shell Method BHT (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   5
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label lblHornerModBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Extrap. Horner Modified BHT (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   4
         Top             =   555
         Width           =   2415
      End
      Begin VB.Label lblExtrapHornerBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Extrap. Horner BHT (x)"
         Height          =   255
         Left            =   570
         TabIndex        =   3
         Top             =   270
         Width           =   1935
      End
   End
   Begin PDSIGraphing.PDSIGraph graPrint 
      Height          =   3135
      Index           =   0
      Left            =   0
      TabIndex        =   43
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   5530
   End
End
Attribute VB_Name = "frmHornerPlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 41
Option Explicit

Const CLR_ORANGE = &H92C4F5
Const CLR_GREEN = &HC7FDC4

Const CORRECTION_FACTOR = 1.09

Private Const FORM_MIN_WIDTH = 12510 '10995
Private Const FORM_MIN_HEIGHT = 8205

'Dim xlsChart As Excel.Chart
'Dim xlsWorkBook As Excel.Workbook
'Dim xlsSheet As Excel.Worksheet
'Dim xlsPicture As Excel.PictureFormat
'Dim xlsOleObject As Excel.OLEObject
'Dim xlsApp As Excel.Application
'Dim Shape As Excel.Shape
Dim ReportName As String
Dim iVarCount As Integer
'lCurrentLoggingSuite = frmLoggingSuite.rs_Logging![Suite]
'lCurrentLoggingSuiteID = frmLoggingSuite.rs_Logging![WHAuto]
'dLoggingDate = frmLoggingSuite.rs_Logging![Date]
'lSeaBedTemp = frmLoggingSuite.rs_Logging!Sea_Bed_Temp
'lLoggersDepth = frmLoggingSuite.rs_Logging!Loggers_Depth

'------------------------
Private tx As Double
Private sASFTLabel As String
Private sLgrDepthLabel As String
Private lRigRT As Double
Private lWaterDepth As Double
Private sRTELabel As String
Private sWDLabel As String
'------------------------

Dim lCurrentLoggingSuite As String 'Long
Dim lCurrentLoggingSuiteId As String
Dim dLoggingDate As Date
Dim lSeaBedTemp As Double
Dim sSeabedTempLabel As String
Dim lSurfaceTemp As Double
Dim sSurfaceTempLabel As String
Dim lLoggersDepth As Double
Dim sLoggersDepthLabel As String
Dim sHDDepthLabel As String
Dim sHDTempLabel As String
Dim sGGD_Depth_Label As String
Dim sTXLabel As String
Dim sTSCSLAbel As String
Dim sGGD_Temp_Label As String
Dim sSM_Rock_Column_LAbel As String
Dim sSM_First_Log_temp_Label As String
Dim sSM_Corr_temp_Label As String
Dim sSM_Thermal_Gradient_Label As String
Dim sEBHT_Label As String
Dim sHorner_Modified_Label As String
Dim sHD_Gradient As String
Dim sHM_Gradient As String
Dim sSM_Gradient As String
Dim ABHT_Label As String
Dim lMudSelect As String
Dim sLogoPath As String

Dim cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim fEdit() As Variant
Dim ExBHT As Variant
Dim rs_BHT As ADODB.Recordset

Dim ExBHTMethod As Variant
Dim GeoGradient As Variant
Dim rsLogos As ADODB.Recordset

Dim bNoData As Boolean
Dim bLoading As Boolean


Private Sub btnClose_Click()
  Unload Me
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

Private Sub btnPrint_Click()

   
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""SuiteId=" & LCase(lCurrentLoggingSuiteId) & """ ""DefaultReport=Default_Horner_Geothermal_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=HornerGeothermal"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault

''   picPrint.Visible = False
''   picPrint.Enabled = False
''   picPrint.BorderStyle = 1
''   picPrint.Appearance = 1
'
'   'graHorner.BorderStyle = 0
'   'graHorner.Refresh
'   'Set Picture1.Picture = CaptureWindowByHandle(graGradient.GraphGraphHWnd)
'
'   Load graPrint(1)
'   With graPrint(1)
'      .InitGraph
'
'      .BorderStyle = 0
'      .BackColor = graHorner.BackColor  'vbWhite
'      .BackColor = graHorner.BackColor
'      .ChartBackColor = graHorner.ChartBackColor
'      .ChartBorderColor = graHorner.ChartBorderColor
'      .AllowDragLines = graHorner.AllowDragLines
'      .NoRightMargin = graHorner.NoRightMargin
'
'      .TrendLabelContents = graHorner.TrendLabelContents
'      .TrendLabelUnits = graHorner.TrendLabelUnits
'      .InterceptUnits = graHorner.InterceptUnits
'
'      Set .Series = graHorner.Series
'      Set .Trends = graHorner.Trends
'      Set .XAxis = graHorner.XAxis
'      Set .YAxis = graHorner.YAxis
'      Set .XAxisLabel = graHorner.XAxisLabel
'      Set .YAxisLabel = graHorner.YAxisLabel
'      Set .ChartLabel = graHorner.ChartLabel
'      Set .DefaultTrend = graHorner.DefaultTrend
'      Set .GraphLegend = graHorner.GraphLegend
'      Set .GraphText = graHorner.GraphText
'      Set .InterceptFont = graHorner.InterceptFont
'   End With
'
'   Load graPrint(2)
'   With graPrint(2)
'      .InitGraph
'
'      .BorderStyle = 0
'      .BackColor = graGradient.BackColor  'vbWhite
'      .BackColor = graGradient.BackColor
'      .ChartBackColor = graGradient.ChartBackColor
'      .ChartBorderColor = graGradient.ChartBorderColor
'      .AllowDragLines = graGradient.AllowDragLines
'      .NoRightMargin = graGradient.NoRightMargin
'
'      .TrendLabelContents = graGradient.TrendLabelContents
'      .TrendLabelUnits = graGradient.TrendLabelUnits
'      .InterceptUnits = graGradient.InterceptUnits
'
'      Set .Series = graGradient.Series
'      Set .Trends = graGradient.Trends
'      Set .XAxis = graGradient.XAxis
'      Set .YAxis = graGradient.YAxis
'      Set .XAxisLabel = graGradient.XAxisLabel
'      Set .YAxisLabel = graGradient.YAxisLabel
'      Set .ChartLabel = graGradient.ChartLabel
'      Set .DefaultTrend = graGradient.DefaultTrend
'      Set .GraphLegend = graGradient.GraphLegend
'      Set .GraphText = graGradient.GraphText
'      Set .InterceptFont = graGradient.InterceptFont
'   End With
'
'   'Size the graph
''   graPrint.Move 0, 0, graHorner.Width, graHorner.Height 'Me.Width, Me.Height
''   With graHorner
''      graPrint.Move .Left, .Top, .Width, .Height
''   End With
''   graPrint.Refresh
''
''   graPrint.Visible = False
''   graPrint.ZOrder
'
'   'Set Picture1.Picture = graHorner.GraphPicture 'Picture1.Image 'CaptureWindowByHandle(graHorner.GraphGraphHWnd)
''   Set picPrint.Picture = LoadPicture("")
''   Set picPrint.Picture = graPrint.GraphPicture 'Picture1.Image 'CaptureWindowByHandle(graHorner.GraphGraphHWnd)
''   graPrint.ClearGraphPicture
''   graPrint.Refresh
''   Clipboard.Clear
''   Clipboard.SetData picPrint.Picture, vbCFBitmap
'
'
''=====================================================================
'Dim i As Integer
'Dim sMsg As String
''Dim rsOpsDiary As DAO.Recordset
''Dim dbOpsDiary As DAO.Database
'Dim sSql As String
''Dim lCurrentLoggingSuite As Long
'Dim lCurrentLoggingRun As String 'Long
'Dim fLastCasing As Double
'
''   prgBar.Visible = True
''    prgBar.Value = 10
'    'Define the currently selected logging suite and Run_Number.
'    If Len(lCurrentLoggingSuite) = 0 Then
'        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
'        Exit Sub
'    End If
'
''    If optLQC(0).Value = True Then
'        'Print LQC Report
''        prgBar.Visible = True
''        prgBar.Value = 10
'        ShowStatus ("Loading Wireline Logging Report...")
'        Screen.MousePointer = vbHourglass
'        fLastCasing = IIf(IsNull(frmLoggingSuite.Dr_Shoe_Depth), 0, frmLoggingSuite.Dr_Shoe_Depth)
'        sSql = ""
'        sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") " _
'                & "AND ({Wireline_Header_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuiteId) & ") "
''        prgBar.Value = 30
''        frmLQCSelect.Enabled = False
'        frmCRViewer.ReportName = "lqc_horner_report.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
''        prgBar.Value = 50
'        Load frmCRViewer
'        frmCRViewer.fLastCasing = fLastCasing
'        frmCRViewer.Caption = "Crystal Reports - Wireline Logging Report"
'
''      Set frmCRViewer.oPicHorner = New stdole.StdPicture ' Public oPicHorner As stdole.StdPicture
''      Set frmCRViewer.oPicHorner = picPrint.Picture
'
''        prgBar.Value = 90
'        If frmCRViewer.Retval = ok Then
''            prgBar.Value = 100
'            frmCRViewer.Show vbModal
'        End If
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'
'        Unload graPrint(2)
'        Unload graPrint(1)
'
'        Unload frmCRViewer
'
'        ReleaseObject frmCRViewer
'
''        frmLQCSelect.Enabled = True
''        prgBar.Visible = False
''    End If

End Sub


Private Sub btnRefresh_Click()
On Error GoTo 0 'err_handler

'Dim dbTemp As DAO.Database
Dim rsTempData As ADODB.Recordset
Dim rsGas As ADODB.Recordset
Dim rsOil As ADODB.Recordset
Dim rsOutlier As ADODB.Recordset
Dim rsHydro As ADODB.Recordset
Dim rsWell As ADODB.Recordset
Dim rsMudCheck As ADODB.Recordset
Dim i As Integer
Dim sSql As String
Dim lDateDiff As Double
Dim sWaterDepthLabel As String
Dim t As Long
Dim iRow As Integer, iTop As Integer, iBottom As Integer
Dim iColumn As Integer
Dim sRigRTLabel As String
Dim dDateMudCheck As Date, dLoggingDate As Date
Dim sShapeName As String

Dim sMaxX As Double, sMaxY As Double
Dim sMinX As Double, sMinY As Double
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim lMultFactor As Double
Dim iVar As Integer

Dim sXArr() As Double, sYArr() As Double
Dim sXArrNorm() As Double, sYArrNorm() As Double
Dim nArr As Long
Dim oSeries As PDSIGraphing.CSeries
Dim oSeriesNorm As PDSIGraphing.CSeries
Dim oTrend As PDSIGraphing.CTrend
Dim oTrendNorm As PDSIGraphing.CTrend
Dim sBHTShell As Double, sBHTHorner As Double, sBHTHornerMod As Double
Dim sBHTShellNorm As Double, sBHTHornerNorm As Double, sBHTHornerModNorm As Double
Dim sSlope As Double
Dim sSlopeNorm As Double
Dim oTrendA As CSeriesPoint
Dim oTrendB As CSeriesPoint

Dim sIntercept As Double
Dim sInterceptNorm As Double
Dim sHornerGrad As Double, sHornerModGrad As Double, sShellGrad As Double
Dim sHornerGradNorm As Double, sHornerModGradNorm As Double, sShellGradNorm As Double

Dim XHornerData As XArrayDB
Dim XMainData As XArrayDB
Dim XGradientData As XArrayDB
Dim XGradientValue As XArrayDB
Dim XAveGradient As XArrayDB
Dim XTemperature As XArrayDB
Dim XShell As XArrayDB

Dim XHornerDataNorm As XArrayDB
Dim XGradientDataNorm As XArrayDB
Dim XGradientValueNorm As XArrayDB
Dim XAveGradientNorm As XArrayDB
Dim XTemperatureNorm As XArrayDB
Dim XShellNorm As XArrayDB

Dim oColumn As TrueDBGrid80.Column
Dim bOnlyOnePoint As Boolean
Dim bOffshore As Boolean

iVarCount = iVarCount + 1

   bNoData = False

'On Error GoTo err_handler
ShowStatus ("Setting up chart data...")
Screen.MousePointer = vbHourglass


sSql = "SELECT Well_Table.Rig_RT_above_Datum, Well_Table.Water_Depth, OffShore" _
        & " FROM Well_Table WHERE [Seq] = " & SqlGUID(Current.Well.ID)
'Set dbTemp = Workspaces(0).OpenDatabase(sdbpathname)
'Set rsWell = dbTemp.OpenRecordset(sSQL, dbOpenForwardOnly)

Set rsWell = New ADODB.Recordset
rsWell.CursorLocation = adUseClient
RWEB_Open
rsWell.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
Set rsWell.ActiveConnection = Nothing
   RWEB_Close

   bOffshore = False
   If Not IsNull(rsWell.fields("OffShore").value) Then
      bOffshore = rsWell.fields("OffShore").value <> 0
   End If
   
lRigRT = IIf(IsNull(rsWell!Rig_RT_Above_datum), Empty, _
   cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell!Rig_RT_Above_datum))
sRigRTLabel = IIf(IsNull(rsWell!Rig_RT_Above_datum), Empty, _
   "RT Elevation (" & cu.Label("well_Table", "Rig_RT_above_Datum")) & "):" '.Label("Well_Table", "Rig_RT_above_Datum")
  
If optPlotTemp(1).value = True Then
   lWaterDepth = 0
   sWaterDepthLabel = "Surface Depth (" & cu.Label("Well_Table", "Water_Depth") & "):"
Else
   lWaterDepth = IIf(IsNull(rsWell!Water_Depth), Empty, _
      cu.getX("Well_Table", "Water_Depth", rsWell!Water_Depth))
   sWaterDepthLabel = IIf(IsNull(rsWell!Water_Depth), Empty, _
      "Water Depth (" & cu.Label("Well_Table", "Water_Depth")) & "):"
End If
  
'rsWell.Close
'Set rsWell = Nothing
ReleaseObject rsWell

sSql = "SELECT WHAuto, WMAuto" _
        & " FROM Wireline_Mud_Table" _
        & " WHERE WHAuto=" & SqlGUID(lCurrentLoggingSuiteId)
        

Set rsTempData = New ADODB.Recordset
RWEB_Open
rsTempData.CursorLocation = adUseClient
rsTempData.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
Set rsTempData.ActiveConnection = Nothing
   RWEB_Close
Select Case rsTempData.RecordCount
  Case 0
     ReleaseObject rsTempData
     MsgBox "No Data to Plot!", vbApplicationModal + vbInformation + vbOKOnly, "Horner Plot"
     bNoData = True
     
     GoTo exit_sub
  
  Case Is > 1
 '  MsgBox ("More than 1 set of data exists")
    Load frmMudSelect
  ' frmMudSelect.Initialise
    If frmLoggingSuite.Retval = ok Then
        ShowStatus "Ready..."
        Screen.MousePointer = vbDefault
        frmMudSelect.Show vbModal
        If frmLoggingSuite.Retval = ok Then
           'Get the Mud AutoNumber
            lMudSelect = frmMudSelect.lMudSelect
            Unload frmMudSelect
            
            'rsTempData.Close
            CloseObject rsTempData
        Else
            ShowStatus "Ready..."
            Screen.MousePointer = vbDefault
            lMudSelect = ""
           'MsgBox "No data returned.", vbOKOnly + vbInformation
            Unload frmMudSelect
            'rsTempData.Close
            'Set rsTempData = Nothing
            ReleaseObject rsTempData
            GoTo exit_sub
        End If
    Else
       'ShowStatus "Ready..."
        Screen.MousePointer = vbDefault
        MsgBox "No Logging Suites exist for this well", vbOKOnly + vbInformation, "No Logging Suites"
        Unload frmMudSelect
        'rsTempData.Close
        'Set rsTempData = Nothing
        ReleaseObject rsTempData
        GoTo exit_sub
    End If
    
  Case Is = 1
    lMudSelect = rsTempData.fields("WMAuto").value
    'rsTempData.Close
    CloseObject rsTempData
End Select

  
  'sSQL = "SELECT Wireline_Run_Table.WRAuto, Wireline_Run_Table.WHAuto, " _
    & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Max_BHT," _
    & " Wireline_Run_Table.MaxBHTDepth, Wireline_Mud_Table.Date_Mud_Check," _
    & " Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time," _
    & " Wireline_Mud_Table.WMAuto, Wireline_Header_Table.ExBHT, Wireline_Header_Table.Loggers_Depth," _
    & " Wireline_Header_Table.GeoGradient, Wireline_Header_Table.Sea_Bed_Temp," _
    & " Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Header_Table.ExBHTMethod, " _
    & " Wireline_Header_Table.Surface_Temp " _
    & " FROM (Wireline_Header_Table INNER JOIN Wireline_Mud_Table INNER JOIN " _
    & " Wireline_Run_Table ON Wireline_Mud_Table.WMAuto = " _
    & " Wireline_Run_Table.WMAuto ON Wireline_Header_Table.WHAuto = " _
    & " Wireline_Run_Table.WHAuto AND Wireline_Header_Table.WHAuto = " _
    & " Wireline_Mud_Table.WHAuto) " _
    & " WHERE Wireline_Run_Table.WHAuto= " & SqlGUID(lCurrentLoggingSuiteId) _
    & " AND Wireline_Mud_Table.WMAuto = " & SqlGUID(lMudSelect) _
    & " AND Wireline_Run_Table.Useforhorner <> 0" & "" _
    & " ORDER BY Wireline_Run_Table.Run_Number"

  'sSQL = "SELECT Wireline_Run_Table.WRAuto, Wireline_Run_Table.WHAuto, " _
    & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Max_BHT," _
    & " Wireline_Run_Table.MaxBHTDepth, Wireline_Mud_Table.Date_Mud_Check," _
    & " Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time," _
    & " Wireline_Mud_Table.WMAuto, Wireline_Header_Table.ExBHT, Wireline_Header_Table.Loggers_Depth," _
    & " Wireline_Header_Table.GeoGradient, Wireline_Header_Table.Sea_Bed_Temp," _
    & " Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Header_Table.ExBHTMethod, " _
    & " Wireline_Header_Table.Surface_Temp " _
    & " FROM ((Wireline_Header_Table INNER JOIN Wireline_Mud_Table " _
    & "   ON Wireline_Header_Table.WHAuto=Wireline_Mud_Table.WHAuto) " _
    & " INNER JOIN Wireline_Run_Table " _
    & "   ON Wireline_Header_Table.WHAuto=Wireline_Run_Table.WHAuto " _
    & "   AND Wireline_Mud_Table.WMAuto=Wireline_Run_Table.WMAuto) " _
    & " WHERE Wireline_Run_Table.WHAuto=" & SqlGUID(lCurrentLoggingSuiteId) _
    & " AND Wireline_Mud_Table.WMAuto=" & SqlGUID(lMudSelect) _
    & " AND Wireline_Run_Table.Useforhorner <> 0" & "" _
    & " ORDER BY Wireline_Run_Table.Run_Number"

  sSql = "SELECT Wireline_Run_Table.WRAuto, Wireline_Run_Table.WHAuto, " _
      & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Max_BHT," _
      & " Wireline_Run_Table.MaxBHTDepth, Wireline_Mud_Table.Date_Mud_Check," _
      & " Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time," _
      & " Wireline_Mud_Table.WMAuto, Wireline_Header_Table.ExBHT, Wireline_Header_Table.Loggers_Depth," _
      & " Wireline_Header_Table.GeoGradient, Wireline_Header_Table.Sea_Bed_Temp," _
      & " Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Header_Table.ExBHTMethod, " _
      & " Wireline_Header_Table.Surface_Temp " _
      & " FROM ((Wireline_Header_Table INNER JOIN Wireline_Mud_Table " _
      & "   ON Wireline_Mud_Table.WHAuto=Wireline_Header_Table.WHAuto) " _
      & " INNER JOIN Wireline_Run_Table " _
      & "   ON Wireline_Run_Table.WHAuto=Wireline_Mud_Table.WHAuto " _
      & "   AND Wireline_Run_Table.WMAuto=Wireline_Mud_Table.WMAuto) "
   'sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto=" & SqlGUID(lCurrentLoggingSuiteId)
   sSql = sSql & " WHERE Wireline_Header_Table.WHAuto=" & SqlGUID(lCurrentLoggingSuiteId)
   sSql = sSql & " AND Wireline_Mud_Table.WMAuto=" & SqlGUID(lMudSelect) _
      & " AND Wireline_Run_Table.Useforhorner <> 0" & "" _
      & " ORDER BY Wireline_Run_Table.Run_Number"

  RWEB_Open
  Set rs_BHT = New ADODB.Recordset
  'rs_BHT.CursorLocation = adUseServer
  rs_BHT.CursorLocation = adUseClient
  'rs_BHT.Properties("Update Criteria") = adCriteriaKey
  'rs_BHT.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_BHT.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  'rs_BHT.Properties.Item("Unique Table") = "Wireline_Header_Table"
  
  Set rs_BHT.ActiveConnection = Nothing
  RWEB_Close
  
  
  If rs_BHT.RecordCount > 0 Then
   If rs_BHT.RecordCount = 1 Then
      chkBHT(0).Enabled = False
      chkBHT(1).Enabled = False
      chkBHT(2).Enabled = bWriteOK And modMain.blnWriteLogging
      chkBHT(3).Enabled = False
      bOnlyOnePoint = True
   Else
      chkBHT(0).Enabled = bWriteOK And modMain.blnWriteLogging
      chkBHT(1).Enabled = bWriteOK And modMain.blnWriteLogging
      chkBHT(2).Enabled = bWriteOK And modMain.blnWriteLogging
      chkBHT(3).Enabled = bWriteOK And modMain.blnWriteLogging
      bOnlyOnePoint = False
   End If
    Select Case rs_BHT!ExBHTMethod
      Case "Horner Method"
        chkBHT(0) = 1
      Case "Horner Modified Method"
        chkBHT(1) = 1
      Case "Shell Method"
        chkBHT(2) = 1
      Case "Averaged Method"
        chkBHT(3) = 1
    End Select
  Else
     'MsgBox ("No Data to Plot!")
     MsgBox "No Data to Plot!", vbApplicationModal + vbInformation + vbOKOnly, "Horner Plot"
     bNoData = True
     'rs_BHT.Close
     'Set rs_BHT = Nothing
     ReleaseObject rs_BHT
     GoTo exit_sub
  End If

   bNoData = False
   
'xLoad frmGraph
'xSet frmGraph.GraphSystem = Nothing
'xSet frmGraph.GraphSystem = New CGraphSystem
graHorner.InitGraph
graGradient.InitGraph

'xfrmGraph.GraphSystem.ChartBackColor = &HCAFFFF 'Yellow
graHorner.ChartBackColor = &HCAFFFF  'Yellow
graGradient.ChartBackColor = &HCAFFFF  'Yellow

'ShowStatus ("Setting up Excel spreadsheet to receive data...")
'sLoggersDepthLabel = CStr(cu.Label("wireline_Header_Tabel", "Loggers_Depth"))

'OLE1.UpdateOptions = 2
'
'check if excel is open..
'Dim sHD_Gradient As String
'Dim sHM_Gradient As String
'Dim sSM_Gradient As String
'sHDDepthLabel = "Depth" & vbLf & "(" & cu.Label("WireLine_Run_Table", "MaxBHTDepth") & " MDRT)"
sHDDepthLabel = "Depth" & vbLf & "(" & cu.Label("WireLine_Run_Table", "MaxBHTDepth") & " TVDRT)"
sHDTempLabel = "Temp" & vbLf & "(" & cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sGGD_Depth_Label = "Depth" & vbLf & "(" & cu.Label("WireLine_Run_Table", "MaxBHTDepth") & " TVD" & Current.Well.ElevationCode & ")" 'SS)"
sGGD_Temp_Label = "Temp." & vbLf & "(" & cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sSM_Rock_Column_LAbel = "Rock Column (" & cu.Label("WireLine_Run_Table", "MaxBHTDepth") & " TVD" & Current.Well.ElevationCode & ")" 'SS)"
sSM_First_Log_temp_Label = "First Log Temp (" & cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sSM_Corr_temp_Label = "Shell Corrected Temp. (" & cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sSM_Thermal_Gradient_Label = "Geothermal Gradient (" & cu.Label("WireLine_Header_Table", "GeoGradient") & ")"
sEBHT_Label = "Extrap. BHT " & cu.Label("WireLine_Header_Table", "ExBHT")
sHorner_Modified_Label = "Horner Modified " & cu.Label("WireLine_Header_Table", "ExBHT")
ABHT_Label = "Average BHT " & cu.Label("WireLine_Header_Table", "ExBHT")
sHD_Gradient = cu.Label("WireLine_Header_Table", "GeoGradient")
sHM_Gradient = cu.Label("WireLine_Header_Table", "GeoGradient")
sSM_Gradient = cu.Label("WireLine_Header_Table", "GeoGradient")

SetupGridLayout


Set XMainData = New XArrayDB
XMainData.ReDim 0, 3, 0, 3
XMainData.value(0, 0) = "Well:"
XMainData.value(1, 0) = "Date:"
XMainData.value(2, 0) = "Suite #:"
XMainData.value(3, 0) = "Run #:"

XMainData.value(0, 1) = Trim(Current.Well.Name) ' "Example Well - 1"
XMainData.value(1, 1) = dLoggingDate ' "12:00:00 AM"
XMainData.value(2, 1) = lCurrentLoggingSuite ' "1"
XMainData.value(3, 1) = "" ' "?"

If optPlotTemp(0).value Then
   XMainData.value(0, 2) = sSeabedTempLabel  ' "Sea Bed Temp:"
Else
   XMainData.value(0, 2) = sSurfaceTempLabel ' "Surface Temp:"
End If
XMainData.value(1, 2) = sWaterDepthLabel ' "Water Depth:"
XMainData.value(2, 2) = sRigRTLabel ' "RT Elevation:"
XMainData.value(3, 2) = sLoggersDepthLabel ' "Loggers Depth:"

If optPlotTemp(0).value Then
   XMainData.value(0, 3) = lSeaBedTemp ' "59.00"
Else
   XMainData.value(0, 3) = lSurfaceTemp
End If
XMainData.value(1, 3) = lWaterDepth ' "328.1"
XMainData.value(2, 3) = lRigRT ' "82.0"
XMainData.value(3, 3) = lLoggersDepth ' "1640.4"
  
grdMain.Array = XMainData
grdMain.Refresh



'Set the cursor to the first cell
iRow = 9
iColumn = 2

ReDim sXArr(0)
ReDim sYArr(0)

ReDim sXArrNorm(0)
ReDim sYArrNorm(0)

nArr = 0

If bOnlyOnePoint Then
   'GoTo GraphGradient
End If

'ShowStatus ("Populating Excel spreadsheet with data...")
'With xlsWorkBook.Sheets("Horner_Data")
'.Activate
   
   graHorner.AllowDragLines = False
   
   'If Not bOnlyOnePoint Then
      Set oSeries = graHorner.Series.Add("Horner Plot", "Horner Plot")
      oSeries.ShowDataLabel = True
      oSeries.DataLabelContents = dlYValue
      oSeries.DataLabelHorizontalPos = hPositionLeft
      oSeries.DataLabelVerticalPos = vPositionAbove
      oSeries.SeriesShape = stCircle
      oSeries.SeriesShapeColor = vbRed
      oSeries.ShowTrendline = False 'True
      oSeries.TrendlineColor = &HC00000 'vbBlue
      oSeries.TrendlineSize = 2
   
      If chkNormalize.value = 1 Then
         Set oSeriesNorm = graHorner.Series.Add("Horner Plot Normalized", "Horner Plot Normalized")
         oSeriesNorm.ShowDataLabel = True
         oSeriesNorm.DataLabelContents = dlYValue
         oSeriesNorm.DataLabelHorizontalPos = hPositionLeft
         oSeriesNorm.DataLabelVerticalPos = vPositionAbove
         oSeriesNorm.SeriesShape = stCircle
         oSeriesNorm.SeriesShapeColor = &H8000& 'vbGreen
         oSeriesNorm.ShowTrendline = False 'True
         oSeriesNorm.TrendlineColor = &H8000& 'Green
         oSeriesNorm.TrendlineSize = 2
      End If
   'End If

Set XHornerData = New XArrayDB
XHornerData.ReDim 0, rs_BHT.RecordCount - 1, 0, 5

Set XHornerDataNorm = New XArrayDB
XHornerDataNorm.ReDim 0, rs_BHT.RecordCount - 1, 0, 5

Do While Not rs_BHT.EOF
    tx = IIf(IsNull(rs_BHT.fields("Circ_Time").value), 0, _
      cu.getX("Wireline_Mud_Table", "Circ_Time", rs_BHT.fields("Circ_Time").value))
    sTXLabel = cu.Label("Wireline_Mud_Table", "Circ_Time")
    'sTSCSLAbel = cu.Label("Wireline_Run_Table", "Date_Time_Circ_Stopped")
    lDateDiff = 0
    If Not IsNull(rs_BHT.fields("Date_Time_Circ_Stopped").value) _
      And Not IsNull(rs_BHT.fields("Date_Time_On_Bottom").value) _
    Then
      lDateDiff = (DateDiff("s", rs_BHT.fields("Date_Time_Circ_Stopped").value, _
        rs_BHT.fields("Date_Time_On_Bottom").value)) / 3600
    End If
    
   nArr = nArr + 1
   ReDim Preserve sXArr(nArr - 1)
   ReDim Preserve sYArr(nArr - 1)
   ReDim Preserve sXArrNorm(nArr - 1)
   ReDim Preserve sYArrNorm(nArr - 1)
   
   XHornerData.value(nArr - 1, 0) = IIf(IsNull(rs_BHT.fields("MaxBHTDepth").value), 0, _
      cu.getX("Wireline_Run_Table", "MaxBHTDepth", rs_BHT.fields("MaxBHTDepth").value))
   XHornerData.value(nArr - 1, 1) = IIf(IsNull(rs_BHT.fields("Max_BHT").value), 0, _
      cu.getX("Wireline_Run_Table", "Max_BHT", rs_BHT.fields("Max_BHT").value))
   
   
   sYArr(nArr - 1) = XHornerData.value(nArr - 1, 1)
    
   XHornerData.value(nArr - 1, 2) = lDateDiff
   XHornerData.value(nArr - 1, 3) = CStr(tx)
    
   If tx > 0 And lDateDiff > 0 Then
      XHornerData.value(nArr - 1, 4) = lDateDiff / (tx + lDateDiff)
      XHornerData.value(nArr - 1, 5) = Log(lDateDiff / (tx + lDateDiff))
      sXArr(nArr - 1) = XHornerData.value(nArr - 1, 4) 'lDateDiff / (tx + lDateDiff)
   End If
    
    
   '-------------------------------------------------------------------------
   'Add Perhitungan Temperature Chevron
   'YFC 20140207
   '-------------------------------------------------------------------------
   XHornerDataNorm.value(nArr - 1, 0) = lLoggersDepth
   If XHornerData.value(nArr - 1, 1) <> 0 Then
        'XHornerDataNorm.value(nArr - 1, 1) = (XHornerData.value(nArr - 1, 1) / XHornerData.value(nArr - 1, 0)) * lLoggersDepth     'ARS-20120626, MaxBHTDepth = null, causing divison by zero error
        If XHornerData.value(nArr - 1, 0) <> 0 Then
            If optNormalizedTemp(0).value = True Then
                XHornerDataNorm.value(nArr - 1, 1) = (XHornerData.value(nArr - 1, 1) / XHornerData.value(nArr - 1, 0)) * lLoggersDepth
            Else
                XHornerDataNorm.value(nArr - 1, 1) = ((XHornerData.value(nArr - 1, 1) - lSeaBedTemp) / (XHornerData.value(nArr - 1, 0) - (lWaterDepth + lRigRT)) * (lLoggersDepth - XHornerData.value(nArr - 1, 0))) + XHornerData.value(nArr - 1, 1)
            End If
        Else
            XHornerDataNorm.value(nArr - 1, 1) = 0
        End If
   Else
      XHornerDataNorm.value(nArr - 1, 1) = 0
   End If
   '-------------------------------------------------------------------------
   XHornerDataNorm.value(nArr - 1, 2) = XHornerData.value(nArr - 1, 2)
   XHornerDataNorm.value(nArr - 1, 3) = XHornerData.value(nArr - 1, 3)
   XHornerDataNorm.value(nArr - 1, 4) = XHornerData.value(nArr - 1, 4)
   XHornerDataNorm.value(nArr - 1, 5) = XHornerData.value(nArr - 1, 5)
   sYArrNorm(nArr - 1) = XHornerDataNorm.value(nArr - 1, 1)
   sXArrNorm(nArr - 1) = XHornerDataNorm.value(nArr - 1, 4)
    
   'If Not bOnlyOnePoint Then
      oSeries.SeriesPoints.Add sXArr(nArr - 1), sYArr(nArr - 1)
   
      If chkNormalize.value = 1 Then
         oSeriesNorm.SeriesPoints.Add sXArrNorm(nArr - 1), sYArrNorm(nArr - 1)
      End If
   'End If
   
   iRow = iRow + 1
   rs_BHT.MoveNext
Loop

   If chkNormalize.value <> 1 Then
      grdHornerData.Array = XHornerData
   Else
      grdHornerData.Array = XHornerDataNorm
   End If
  grdHornerData.Refresh


'End With

ShowStatus ("Retrieving data...")
   
   'xIf optPlotType(1).Value = True Then
   On Error Resume Next

      For iVar = LBound(sXArr) To UBound(sXArr)
         sXArr(iVar) = Log(sXArr(iVar))
         sXArrNorm(iVar) = Log(sXArrNorm(iVar))
      Next iVar
   On Error GoTo 0
      sBHTHorner = Intercept(sYArr(), sXArr(), sSlope)
      sBHTHornerMod = sBHTHorner * CORRECTION_FACTOR
      sBHTShell = ShellCorrectedTemp(sYArr(0))
   
      sBHTHornerNorm = Intercept(sYArrNorm(), sXArrNorm(), sSlopeNorm)
      sBHTHornerModNorm = sBHTHornerNorm * CORRECTION_FACTOR
      sBHTShellNorm = ShellCorrectedTemp(sYArrNorm(0))
   
      For iVar = LBound(sXArr) To UBound(sXArr)
         sXArr(iVar) = Exp(sXArr(iVar))
         sXArrNorm(iVar) = Exp(sXArrNorm(iVar))
      Next iVar
         
      
      'Calculate Trend line
      '=====================
      If Not bOnlyOnePoint Then
         If oSeries.SeriesPoints.Count >= 1 Then
            sMinX = oSeries.SeriesPoints(1).X
            sMaxX = oSeries.SeriesPoints(1).X
         End If
         For iVar = 1 To oSeries.SeriesPoints.Count
            If oSeries.SeriesPoints(iVar).X < sMinX Then
               sMinX = oSeries.SeriesPoints(iVar).X
            End If
            If oSeries.SeriesPoints(iVar).X > sMaxX Then
               sMaxX = oSeries.SeriesPoints(iVar).X
            End If
         Next
      
         Set oTrendA = New CSeriesPoint
         Set oTrendB = New CSeriesPoint
      
         oTrendA.X = sMinX - 0.1 'oSeries.SeriesPoints(1).X - 0.1
         If oTrendA.X < 0.1 Then oTrendA.X = 0.1
         oTrendA.Y = (Log(oTrendA.X) * sSlope) + sBHTHorner
         oTrendA.X = Log((oTrendA.X * 10)) / Log(10)
         
         oTrendB.X = sMaxX + 0.5 'oSeries.SeriesPoints(2).X + 0.5
         If oTrendB.X > 0.9999999999 Then oTrendB.X = 0.9999999999
         oTrendB.Y = (Log(oTrendB.X) * sSlope) + sBHTHorner
         oTrendB.X = Log((oTrendB.X * 10)) / Log(10)
         
         graHorner.Trends.Add oTrendA, oTrendB, True, ""  ' "Horner"
         graHorner.Trends(1).Color = oSeries.TrendlineColor 'vbGreen
         graHorner.Trends(1).Size = oSeries.TrendlineSize
         
         'Calculate Nomalized Trend line
         '===============================
         If chkNormalize.value = 1 Then
            If oSeriesNorm.SeriesPoints.Count >= 1 Then
               sMinX = oSeriesNorm.SeriesPoints(1).X
               sMaxX = oSeriesNorm.SeriesPoints(1).X
            End If
            For iVar = 1 To oSeriesNorm.SeriesPoints.Count
               If oSeriesNorm.SeriesPoints(iVar).X < sMinX Then
                  sMinX = oSeriesNorm.SeriesPoints(iVar).X
               End If
               If oSeriesNorm.SeriesPoints(iVar).X > sMaxX Then
                  sMaxX = oSeriesNorm.SeriesPoints(iVar).X
               End If
            Next
            
            Set oTrendA = New CSeriesPoint
            Set oTrendB = New CSeriesPoint
         
            oTrendA.X = sMinX - 0.1 'oSeries.SeriesPoints(1).X - 0.1
            If oTrendA.X < 0.1 Then oTrendA.X = 0.1
            oTrendA.Y = (Log(oTrendA.X) * sSlopeNorm) + sBHTHornerNorm
            oTrendA.X = Log((oTrendA.X * 10)) / Log(10)
            
            oTrendB.X = sMaxX + 0.5 'oSeries.SeriesPoints(2).X + 0.5
            If oTrendB.X > 0.9999999999 Then oTrendB.X = 0.9999999999
            oTrendB.Y = (Log(oTrendB.X) * sSlopeNorm) + sBHTHornerNorm
            oTrendB.X = Log((oTrendB.X * 10)) / Log(10)
            
            graHorner.Trends.Add oTrendA, oTrendB, True, ""  ' "Horner"
            graHorner.Trends(2).Color = oSeriesNorm.TrendlineColor 'vbGreen
            graHorner.Trends(2).Size = oSeriesNorm.TrendlineSize
         End If
      End If
      'xlsWorkBook.RefreshAll
   
   
GraphGradient:
         
      If Not bOnlyOnePoint Then
         Set oSeries = graGradient.Series.Add("Horner", "Horner")
         With oSeries
            .ShowDataLabel = True
            .DataLabelContents = dlXValue
            .SeriesShape = stDiamond
            .SeriesShapeColor = &HC00000 'Blue
            .ShowTrendline = True
            .TrendlineColor = vbBlack
            .TrendlineSize = 2
            .DataLabelHorizontalPos = hPositionLeft
            
            If optPlotTemp(0).value Then
               .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
            Else
               .SeriesPoints.Add CSng(lSurfaceTemp), CSng(lWaterDepth)
            End If
            .SeriesPoints.Add CSng(sBHTHorner), CSng(lLoggersDepth - lRigRT)
         End With
      End If
      
      Set oSeries = graGradient.Series.Add("Shell Method", "Shell Method")
      With oSeries
         .ShowDataLabel = True
         .DataLabelContents = dlXValue
         .SeriesShape = stCross
         .SeriesShapeColor = &H8000& 'Green
         .ShowTrendline = True
         .TrendlineColor = &H8000&  'vbGreen
         .TrendlineSize = 2
         .DataLabelHorizontalPos = hPositionLeft
         
         If optPlotTemp(0).value Then
            .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
         Else
            .SeriesPoints.Add CSng(lSurfaceTemp), CSng(lWaterDepth)
         End If
         .SeriesPoints.Add CSng(sBHTShell), CSng(lLoggersDepth - lRigRT)
      End With
      
      If Not bOnlyOnePoint Then
         Set oSeries = graGradient.Series.Add("Horner Modified", "Horner Modified")
         With oSeries
            .ShowDataLabel = True
            .DataLabelContents = dlXValue
            .SeriesShape = stTriangle
            .SeriesShapeColor = vbRed '&HC0& 'Red
            .ShowTrendline = True
            .TrendlineColor = &HC00000 'vbBlue
            .TrendlineSize = 2
            .DataLabelHorizontalPos = hPositionLeft
            
            If optPlotTemp(0).value Then
               .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
            Else
               .SeriesPoints.Add CSng(lSurfaceTemp), CSng(lWaterDepth)
            End If
            .SeriesPoints.Add CSng(sBHTHornerMod), CSng(lLoggersDepth - lRigRT)
         End With
      End If
      
      If chkNormalize.value = 1 Then
         If Not bOnlyOnePoint Then
            Set oSeries = graGradient.Series.Add("Horner - Normalized", "Horner - Normalized")
            With oSeries
               .ShowDataLabel = True
               .DataLabelContents = dlXValue
               .SeriesShape = stDiamond
               .SeriesShapeColor = &HC00000 'Blue
               .ShowTrendline = True
               .TrendlineColor = vbBlack
               .TrendlineSize = 1
               .TrendLineStyle = vbDot
            .DataLabelHorizontalPos = hPositionLeft
               
               If optPlotTemp(0).value Then
                  .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
               Else
                  .SeriesPoints.Add CSng(lSurfaceTemp), CSng(lWaterDepth)
               End If
               .SeriesPoints.Add CSng(sBHTHornerNorm), CSng(lLoggersDepth - lRigRT)
            End With
         End If
         
         Set oSeries = graGradient.Series.Add("Shell Method - Normalized", "Shell Method - Normalized")
         With oSeries
            .ShowDataLabel = True
            .DataLabelContents = dlXValue
            .SeriesShape = stCross
            .SeriesShapeColor = &H8000& 'Green
            .ShowTrendline = True
            .TrendlineColor = &H8000&  'vbGreen
            .TrendlineSize = 1
            .TrendLineStyle = vbDot
         .DataLabelHorizontalPos = hPositionLeft
            
            If optPlotTemp(0).value Then
               .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
            Else
               .SeriesPoints.Add CSng(lSurfaceTemp), CSng(lWaterDepth)
            End If
            .SeriesPoints.Add CSng(sBHTShellNorm), CSng(lLoggersDepth - lRigRT)
         End With
         
         If Not bOnlyOnePoint Then
            Set oSeries = graGradient.Series.Add("Horner Modified - Normalized", "Horner Modified - Normalized")
            With oSeries
               .ShowDataLabel = True
               .DataLabelContents = dlXValue
               .SeriesShape = stTriangle
               .SeriesShapeColor = vbRed '&HC0& 'Red
               .ShowTrendline = True
               .TrendlineColor = &HC00000 'vbBlue
               .TrendlineSize = 1
               .TrendLineStyle = vbDot
            .DataLabelHorizontalPos = hPositionLeft
               
               If optPlotTemp(0).value Then
                  .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
               Else
                  .SeriesPoints.Add CSng(lSurfaceTemp), CSng(lWaterDepth)
               End If
               .SeriesPoints.Add CSng(sBHTHornerModNorm), CSng(lLoggersDepth - lRigRT)
            End With
         End If
      End If
               
Set XGradientData = New XArrayDB
XGradientData.ReDim 0, 1, 0, 5

XGradientData.value(0, 0) = lWaterDepth '328.084
XGradientData.value(1, 0) = lLoggersDepth - lRigRT '1558.399
If optPlotTemp(0).value Then
   XGradientData.value(0, 1) = lSeaBedTemp '59.9
Else
   XGradientData.value(0, 1) = lSurfaceTemp
End If
If Not bOnlyOnePoint Then
   XGradientData.value(1, 1) = sBHTHorner '125.9
Else
   XGradientData.value(1, 1) = "N/A"
End If

XGradientData.value(0, 2) = lWaterDepth '328.084
XGradientData.value(1, 2) = lLoggersDepth - lRigRT '1558.399
If optPlotTemp(0).value Then
   XGradientData.value(0, 3) = lSeaBedTemp '59.9
Else
   XGradientData.value(0, 3) = lSurfaceTemp
End If
If Not bOnlyOnePoint Then
   XGradientData.value(1, 3) = sBHTHornerMod  '137.2
Else
   XGradientData.value(1, 3) = "N/A"
End If

XGradientData.value(0, 4) = lWaterDepth '328.084
XGradientData.value(1, 4) = lLoggersDepth - lRigRT '1558.399
If optPlotTemp(0).value Then
   XGradientData.value(0, 5) = lSeaBedTemp '59.9
Else
   XGradientData.value(0, 5) = lSurfaceTemp
End If
XGradientData.value(1, 5) = sBHTShell '144.8


Set XGradientDataNorm = New XArrayDB
XGradientDataNorm.ReDim 0, 1, 0, 5

XGradientDataNorm.value(0, 0) = lWaterDepth '328.084
XGradientDataNorm.value(1, 0) = lLoggersDepth - lRigRT '1558.399
If optPlotTemp(0).value Then
   XGradientDataNorm.value(0, 1) = lSeaBedTemp '59.9
Else
   XGradientDataNorm.value(0, 1) = lSurfaceTemp
End If
If Not bOnlyOnePoint Then
   XGradientDataNorm.value(1, 1) = sBHTHornerNorm  '125.9
Else
   XGradientDataNorm.value(1, 1) = "N/A"
End If

XGradientDataNorm.value(0, 2) = lWaterDepth '328.084
XGradientDataNorm.value(1, 2) = lLoggersDepth - lRigRT '1558.399
If optPlotTemp(0).value Then
   XGradientDataNorm.value(0, 3) = lSeaBedTemp '59.9
Else
   XGradientDataNorm.value(0, 3) = lSurfaceTemp
End If
If Not bOnlyOnePoint Then
   XGradientDataNorm.value(1, 3) = sBHTHornerModNorm   '137.2
Else
   XGradientDataNorm.value(1, 3) = "N/A"
End If

XGradientDataNorm.value(0, 4) = lWaterDepth '328.084
XGradientDataNorm.value(1, 4) = lLoggersDepth - lRigRT '1558.399
If optPlotTemp(0).value Then
   XGradientDataNorm.value(0, 5) = lSeaBedTemp '59.9
Else
   XGradientDataNorm.value(0, 5) = lSurfaceTemp
End If
XGradientDataNorm.value(1, 5) = sBHTShellNorm  '144.8

If chkNormalize.value <> 1 Then
   grdGradient.Array = XGradientData
Else
   grdGradient.Array = XGradientDataNorm
End If
grdGradient.Refresh

ReDim sYArr(1)
ReDim sXArr(1)


'Gradient Values
'================
Set XGradientValue = New XArrayDB
XGradientValue.ReDim 0, 1, 0, 5

Set XGradientValueNorm = New XArrayDB
XGradientValueNorm.ReDim 0, 1, 0, 5

sXArr(0) = lWaterDepth
sXArr(1) = lLoggersDepth - lRigRT

If optPlotTemp(0).value Then
   sYArr(0) = lSeaBedTemp
Else
   sYArr(0) = lSurfaceTemp
End If
sYArr(1) = sBHTHorner

'Use SI units
sXArr(0) = cu.storeY("Well_Table", "Water_Depth", sXArr(0))
sXArr(1) = cu.storeY("Well_Table", "Water_Depth", sXArr(1))
sYArr(0) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(0))
sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))

sIntercept = Intercept(sYArr(), sXArr(), sHornerGrad)
sHornerGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerGrad)
'sHornerGrad = sHornerGrad * 100

XGradientValue.value(0, 0) = "Gradient"
If Not bOnlyOnePoint Then
   XGradientValue.value(1, 0) = sHornerGrad
Else
   XGradientValue.value(1, 0) = "N/A"
End If
XGradientValue.value(1, 1) = sHD_Gradient

sYArr(1) = sBHTHornerMod
sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units

sIntercept = Intercept(sYArr(), sXArr(), sHornerModGrad)
sHornerModGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerModGrad)
'sHornerModGrad = sHornerModGrad * 100

XGradientValue.value(0, 2) = "Gradient"
If Not bOnlyOnePoint Then
   XGradientValue.value(1, 2) = sHornerModGrad
Else
   XGradientValue.value(1, 2) = "N/A"
End If
XGradientValue.value(1, 3) = sHM_Gradient

sYArr(1) = sBHTShell
sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units

sIntercept = Intercept(sYArr(), sXArr(), sShellGrad)
sShellGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sShellGrad)
'sShellGrad = sShellGrad * 100

XGradientValue.value(0, 4) = "Gradient"
XGradientValue.value(1, 4) = sShellGrad
XGradientValue.value(1, 5) = sSM_Gradient

'Normalized
sYArr(1) = sBHTHornerNorm
sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units

sInterceptNorm = Intercept(sYArr(), sXArr(), sHornerGradNorm)
sHornerGradNorm = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerGradNorm)
'sHornerGradNorm = sHornerGradNorm * 100

XGradientValueNorm.value(0, 0) = "Gradient"
If Not bOnlyOnePoint Then
   XGradientValueNorm.value(1, 0) = sHornerGradNorm
Else
   XGradientValueNorm.value(1, 0) = "N/A"
End If
XGradientValueNorm.value(1, 1) = sHD_Gradient

sYArr(1) = sBHTHornerModNorm
sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units

sInterceptNorm = Intercept(sYArr(), sXArr(), sHornerModGradNorm)
sHornerModGradNorm = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerModGradNorm)
'sHornerModGradNorm = sHornerModGradNorm * 100

XGradientValueNorm.value(0, 2) = "Gradient"
If Not bOnlyOnePoint Then
   XGradientValueNorm.value(1, 2) = sHornerModGradNorm
Else
   XGradientValueNorm.value(1, 2) = "N/A"
End If
XGradientValueNorm.value(1, 3) = sHM_Gradient

sYArr(1) = sBHTShellNorm
sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units

sInterceptNorm = Intercept(sYArr(), sXArr(), sShellGradNorm)
sShellGradNorm = cu.getX("Wireline_Header_Table", "GeoGradient", sShellGradNorm)
'sShellGradNorm = sShellGradNorm * 100

XGradientValueNorm.value(0, 4) = "Gradient"
XGradientValueNorm.value(1, 4) = sShellGradNorm
XGradientValueNorm.value(1, 5) = sSM_Gradient


If chkNormalize.value <> 1 Then
   grdGradientValue.Array = XGradientValue
Else
   grdGradientValue.Array = XGradientValueNorm
End If
grdGradientValue.Refresh


'Average Gradient
'==================
Set XAveGradient = New XArrayDB
XAveGradient.ReDim 0, 0, 0, 2

Set XAveGradientNorm = New XArrayDB
XAveGradientNorm.ReDim 0, 0, 0, 2

XAveGradient.value(0, 0) = "Ave. Gradient"
If Not bOnlyOnePoint Then
   XAveGradient.value(0, 1) = (sHornerGrad + sHornerModGrad + sShellGrad) / 3
Else
   XAveGradient.value(0, 1) = "N/A"
End If
XAveGradient.value(0, 2) = ""

XAveGradientNorm.value(0, 0) = "Ave. Gradient"
If Not bOnlyOnePoint Then
   XAveGradientNorm.value(0, 1) = (sHornerGradNorm + sHornerModGradNorm + sShellGradNorm) / 3
Else
   XAveGradientNorm.value(0, 1) = "N/A"
End If
XAveGradientNorm.value(0, 2) = ""

If chkNormalize.value <> 1 Then
   grdAveGradient.Array = XAveGradient
Else
   grdAveGradient.Array = XAveGradientNorm
End If
grdAveGradient.Refresh


'Temperatures
'=============
Set XTemperature = New XArrayDB
XTemperature.ReDim 0, 2, 0, 2

Set XTemperatureNorm = New XArrayDB
XTemperatureNorm.ReDim 0, 2, 0, 2

XTemperature.value(0, 0) = sEBHT_Label             ' "Extrap. BHT"
If Not bOnlyOnePoint Then
   XTemperature.value(0, 1) = sBHTHorner '125.9
Else
   XTemperature.value(0, 1) = "N/A"
End If
XTemperature.value(0, 2) = ""

XTemperature.value(1, 0) = sHorner_Modified_Label  ' "Horner Modified"
If Not bOnlyOnePoint Then
   XTemperature.value(1, 1) = sBHTHornerMod
Else
   XTemperature.value(1, 1) = "N/A"
End If
XTemperature.value(1, 2) = ""

XTemperature.value(2, 0) = ABHT_Label              ' "Average BHT"
If Not bOnlyOnePoint Then
   XTemperature.value(2, 1) = (sBHTHorner + sBHTHornerMod + sBHTShell) / 3  '125.9
Else
   XTemperature.value(2, 1) = "N/A"
End If
XTemperature.value(2, 2) = ""

'Normalized
XTemperatureNorm.value(0, 0) = sEBHT_Label             ' "Extrap. BHT"
If Not bOnlyOnePoint Then
   XTemperatureNorm.value(0, 1) = sBHTHornerNorm '125.9
Else
   XTemperatureNorm.value(0, 1) = "N/A"
End If
XTemperatureNorm.value(0, 2) = ""

XTemperatureNorm.value(1, 0) = sHorner_Modified_Label  ' "Horner Modified"
If Not bOnlyOnePoint Then
   XTemperatureNorm.value(1, 1) = sBHTHornerModNorm
Else
   XTemperatureNorm.value(1, 1) = "N/A"
End If
XTemperatureNorm.value(1, 2) = ""

XTemperatureNorm.value(2, 0) = ABHT_Label              ' "Average BHT"
If Not bOnlyOnePoint Then
   XTemperatureNorm.value(2, 1) = (sBHTHornerNorm + sBHTHornerModNorm + sBHTShellNorm) / 3  '125.9
Else
   XTemperatureNorm.value(2, 1) = "N/A"
End If
XTemperatureNorm.value(2, 2) = ""

If chkNormalize.value <> 1 Then
   grdTemp.Array = XTemperature
Else
   grdTemp.Array = XTemperatureNorm
End If
grdTemp.Refresh


'Shell Method
'=============
Set XShell = New XArrayDB
XShell.ReDim 0, 3, 0, 2

Set XShellNorm = New XArrayDB
XShellNorm.ReDim 0, 3, 0, 2

XShell.value(0, 0) = sSM_Rock_Column_LAbel      ' "Rock Column
If bOffshore Then
   XShell.value(0, 1) = lLoggersDepth - lWaterDepth - lRigRT
Else
   XShell.value(0, 1) = lLoggersDepth - lRigRT
End If
XShell.value(0, 2) = ""

XShell.value(1, 0) = sSM_First_Log_temp_Label   ' "First Log Temp
XShell.value(1, 1) = "N/A"
On Error Resume Next
XShell.value(1, 1) = XHornerData.value(0, 1)
On Error GoTo err_handler
XShell.value(1, 2) = ""

XShell.value(2, 0) = sSM_Corr_temp_Label        ' "Shell Corrected Temp
XShell.value(2, 1) = sBHTShell
XShell.value(2, 2) = ""

XShell.value(3, 0) = sSM_Thermal_Gradient_Label ' "Geothermal Gradient
XShell.value(3, 1) = sShellGrad
XShell.value(3, 2) = ""

'Normalized
XShellNorm.value(0, 0) = sSM_Rock_Column_LAbel      ' "Rock Column
If bOffshore Then
   XShellNorm.value(0, 1) = lLoggersDepth - lWaterDepth - lRigRT
Else
   XShellNorm.value(0, 1) = lLoggersDepth - lRigRT
End If
XShellNorm.value(0, 2) = ""

XShellNorm.value(1, 0) = sSM_First_Log_temp_Label   ' "First Log Temp
XShellNorm.value(1, 1) = "N/A"
On Error Resume Next
XShellNorm.value(1, 1) = XHornerDataNorm.value(0, 1)
On Error GoTo err_handler
XShellNorm.value(1, 2) = ""

XShellNorm.value(2, 0) = sSM_Corr_temp_Label        ' "Shell Corrected Temp
XShellNorm.value(2, 1) = sBHTShellNorm
XShellNorm.value(2, 2) = ""

XShellNorm.value(3, 0) = sSM_Thermal_Gradient_Label ' "Geothermal Gradient
XShellNorm.value(3, 1) = sShellGradNorm
XShellNorm.value(3, 2) = ""


If chkNormalize.value <> 1 Then
   grdShell.Array = XShell
Else
   grdShell.Array = XShellNorm
End If
grdShell.Refresh

   
If chkNormalize.value <> 1 Then
   If Not bOnlyOnePoint Then
      txtExtrapHornerBHT.Text = Format(sBHTHorner, "0.00")
      txtHornerModBHT.Text = Format(sBHTHornerMod, "0.00")
      txtShellBHT.Text = Format(sBHTShell, "0.00")
      txtAverageBHT.Text = Format((sBHTHorner + sBHTHornerMod + sBHTShell) / 3, "0.00")
      
      txtHornerGradient.Text = Format(sHornerGrad, "0.00")
      txtHornerModGradient.Text = Format(sHornerModGrad, "0.00")
      txtShellGradient.Text = Format(sShellGrad, "0.00")
      txtAverageGradient.Text = Format((sHornerGrad + sHornerModGrad + sShellGrad) / 3, "0.00")
   Else
      txtExtrapHornerBHT.Text = ""
      txtHornerModBHT.Text = ""
      txtShellBHT.Text = Format(sBHTShell, "0.00")
      txtAverageBHT.Text = ""
      
      txtHornerGradient.Text = ""
      txtHornerModGradient.Text = ""
      txtShellGradient.Text = Format(sShellGrad, "0.00")
      txtAverageGradient.Text = ""
   End If
Else
   If Not bOnlyOnePoint Then
      txtExtrapHornerBHT.Text = Format(sBHTHornerNorm, "0.00")
      txtHornerModBHT.Text = Format(sBHTHornerModNorm, "0.00")
      txtShellBHT.Text = Format(sBHTShellNorm, "0.00")
      txtAverageBHT.Text = Format((sBHTHornerNorm + sBHTHornerModNorm + sBHTShellNorm) / 3, "0.00")
      
      txtHornerGradient.Text = Format(sHornerGradNorm, "0.00")
      txtHornerModGradient.Text = Format(sHornerModGradNorm, "0.00")
      txtShellGradient.Text = Format(sShellGradNorm, "0.00")
      txtAverageGradient.Text = Format((sHornerGradNorm + sHornerModGradNorm + sShellGradNorm) / 3, "0.00")
   Else
      txtExtrapHornerBHT.Text = ""
      txtHornerModBHT.Text = ""
      txtShellBHT.Text = Format(sBHTShell, "0.00")
      txtAverageBHT.Text = ""
      
      txtHornerGradient.Text = ""
      txtHornerModGradient.Text = ""
      txtShellGradient.Text = Format(sShellGrad, "0.00")
      txtAverageGradient.Text = ""
   End If
End If

'Load_Logos
'Call BlobToFile(rsLogos!logoObject, sLogoPath)

'Dim objSheet As Excel.Worksheet
'Dim objObject As Excel.OLEObject
'Dim objWorkBook As Excel.Workbook
'Dim objShape As Excel.Shape
Dim txtText As String
Dim txtText1 As String
Dim Left As Integer, Top As Integer, Width As Integer, Height As Integer
'xlsWorkBook.Sheets("horner_plot").Activate
'OLE1.SourceDoc = sDBPath & "Horner.xls"
'OLE1.CreateLink sDBPath & "Horner.xls"
'OLE1.Update
'OLE1.Refresh

If Not (rs_BHT.BOF And rs_BHT.EOF) Then
   rs_BHT.MoveFirst
End If

sASFTLabel = " (" & cu.Label("Wireline_Header_Table", "Sea_Bed_Temp") & ")"
'sLgrDepthLabel = " (" & cu.Label("Wireline_Header_Table", "Loggers_Depth") & " MDRT)"
sLgrDepthLabel = " (" & cu.Label("Wireline_Header_Table", "Loggers_DepthTVD") & " TVDRT)"
sRTELabel = " (" & cu.Label("Well_Table", "Rig_RT_Above_Datum") & ")"
sWDLabel = " (" & cu.Label("Well_Table", "Water_Depth") & ")"
txtText = ""
txtText1 = ""
'txtText = "Horner Temperature Plot" & vbLf _
            & Current.Well.Name & vbLf _
            & "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf _
            & "Tx = " & tx & " " & sTXLabel & vbLf _
            & "t = Time Since Circ Stopped (Hrs)" & vbLf _
            & "Extrapolated BHT  = " & Format(Val(txtExtrapHornerBHT), "0.00") & sASFTLAbel & vbLf _
            & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLAbel & vbLf _
            & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf _
            & "Rig RTE = " & Format(lRigRT, "#.0") & sRTELabel & "," & " WD = " & Format(lWaterDepth, "#.##") & sWDLabel & vbLf
            '& "Author: (Enter Author Name)" & vbLf
'txtText1 = "Geothermal Gradient Plot" & vbLf _
            & Current.Well.Name & vbLf _
            & "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf _
            & "Tx = " & tx & sTXLabel & vbLf _
            & "t = Time Since Circ Stopped (Hrs)" & vbLf _
            & "Geothermal Gradient  = " & Format(Val(txtHornerGradient), "0.00") & sHD_Gradient & vbLf _
            & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLAbel & vbLf _
            & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf _
            & "Rig RTE = " & Format(lRigRT, "0.0") & sRTELabel & "," & " WD =" & Format(lWaterDepth, "#.##") & sWDLabel & vbLf _
            '& "Author: (Enter Author Name)" & vbLf
'Set xlsChart = xlsWorkBook.Sheets("horner_plot")
'Set objSheet = xlsWorkBook.Sheets("Sheet3")
'Left = rsLogos.Fields("LogoObject2Left")
'Top = rsLogos.Fields("LogoObject2Top")
'Width = rsLogos.Fields("LogoWidth") * (rsLogos.Fields("LogoObject2_X_Aspect_Ratio") / 100)
'Height = rsLogos.Fields("LogoHeight") * (rsLogos.Fields("LogoObject2_Y_Aspect_Ratio") / 100)
'On Error GoTo err_handler
'With xlsChart
'    .Activate
'    .Visible = True
'    .HasTitle = True
'    '.Axes(xlCategory).AxisTitle.Caption = "Pressure (" & cu.Label(stbl, "FSIP_psia") & "a)"
'    On Error Resume Next
'    .Axes(xlValue).AxisTitle.Caption = "Temperature (" & Cu.Label("Wireline_Run_Table", "Max_BHT") & ")"
'On Error GoTo err_handler'
'
'    .ChartTitle.Text = Trim(Current.Well.Name) & " -  WIRELINE HORNER PLOT"
    
    'xIf optPlotType(1).Value <> True Then
      'xWith frmGraph.GraphSystem
      With graHorner
         .ChartLabel.Caption = Trim(Current.Well.Name) & " -  WIRELINE HORNER PLOT"
         .ChartLabel.Font.FontName = "Arial"
         .ChartLabel.Font.Size = 12
         .ChartLabel.Font.Bold = True
         .ChartLabel.Font.Italic = False
         
         .YAxisLabel.Caption = "Temperature (" & cu.Label("Wireline_Run_Table", "Max_BHT") & ")"
         .YAxisLabel.Font.FontName = "Arial"
         .YAxisLabel.Font.Size = 10
         .YAxisLabel.Font.Bold = True
         .YAxisLabel.Font.Italic = False
         
         .XAxisLabel.Caption = "t/(tx+t)"
         .XAxisLabel.Font.FontName = "Arial"
         .XAxisLabel.Font.Size = 10
         .XAxisLabel.Font.Bold = True
         .XAxisLabel.Font.Italic = False
   
         .XAxis.LogScale = True
      End With
      
    'xEnd If
    
'    OLE1.DoVerb (0)
'    .Select
'    If iVarCount = 1 Then
'    .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left, Top, Width, Height
'    For Each Shape In xlsChart.Shapes
'        If Shape.Type = msoPicture Then
'            sShapeName = Shape.Name
'            .Shapes(sShapeName).Line.Style = msoLineSingle
'            .Shapes(sShapeName).Line.Visible = msoTrue
'            .Shapes(sShapeName).Fill.BackColor.RGB = RGB(0, 0, 0)
'        End If
'    Next
'    End If
'    OLE1.Update
'    .Application.WindowState = xlMinimized
'    '.Shapes("AutoShape 3").TextFrame.Characters.Text = "" 'txtText
'    .Shapes("AutoShape 3").TextFrame.Characters.Text = txtText
'End With
'    xlsWorkBook.RefreshAll
    'SendKeys "{F9}"
'Set xlsChart = Nothing
'Set xlsChart = xlsWorkBook.Sheets("gradient")
'With xlsChart
'    .Activate
'    .Visible = True
'    .HasTitle = True
'    .Axes(xlCategory).AxisTitle.Caption = "Temperature  (" & Cu.Label("Wireline_run_Table", "Max_BHT") & ")"
'    .Axes(xlValue).AxisTitle.Caption = "Depth (" & Cu.Label("Wireline_Run_Table", "MaxBHTDepth") & " MDRT)"
'    .ChartTitle.Text = Trim(Current.Well.Name) & "   GEOTHERMAL GRADIENT PLOT"
'
'   'xIf optPlotType(1).Value = True Then
'      'xWith frmGraph.GraphSystem.ChartLabel
      With graGradient.ChartLabel
         .Caption = Trim(Current.Well.Name) & "   GEOTHERMAL GRADIENT PLOT"
         With .Font
            .Bold = True
            .FontName = "Arial"
            .Size = 12
         End With
      End With
      'xWith frmGraph.GraphSystem.XAxisLabel
      With graGradient.XAxisLabel
         .Caption = "Temperature  (" & cu.Label("Wireline_run_Table", "Max_BHT") & ")"
         With .Font
            .Bold = True
            .FontName = "Arial"
            .Size = 10
         End With
      End With
   
      'xWith frmGraph.GraphSystem.YAxisLabel
      With graGradient.YAxisLabel
         '.Caption = "Depth (" & cu.Label("Wireline_Run_Table", "MaxBHTDepth") & " MDRT)"
         .Caption = "Depth (" & cu.Label("Wireline_Run_Table", "MaxBHTDepth") & " TVD" & Current.Well.ElevationCode & ")" 'SS)"
         With .Font
            .Bold = True
            .FontName = "Arial"
            .Size = 10
         End With
      End With
   'xEnd If


   'Set up Axis for Horner Plot
   '============================
   sMaxX = 0: sMaxY = 0
   sMinX = 100000: sMinY = 100000
   'xFor Each oSeries In frmGraph.GraphSystem.Series
   For Each oSeries In graHorner.Series
      For Each oPoint In oSeries.SeriesPoints
         If oPoint.X < sMinX Then sMinX = oPoint.X
         If oPoint.X > sMaxX Then sMaxX = oPoint.X
         If oPoint.Y < sMinY Then sMinY = oPoint.Y
         If oPoint.Y > sMaxY Then sMaxY = oPoint.Y
      Next
   Next
   
   For Each oTrend In graHorner.Trends
      Set oPoint = oTrend.PointA
      If oPoint.X < sMinX Then sMinX = oPoint.X
      If oPoint.X > sMaxX Then sMaxX = oPoint.X
      If oPoint.Y < sMinY Then sMinY = oPoint.Y
      If oPoint.Y > sMaxY Then sMaxY = oPoint.Y
   
      Set oPoint = oTrend.PointB
      If oPoint.X < sMinX Then sMinX = oPoint.X
      If oPoint.X > sMaxX Then sMaxX = oPoint.X
      If oPoint.Y < sMinY Then sMinY = oPoint.Y
      If oPoint.Y > sMaxY Then sMaxY = oPoint.Y
   Next
   
   'Auto scale the Axis
   'sMaxX = ((sMaxX \ 20) + 2) * 20
   
   'xIf Not frmGraph.GraphSystem.XAxis.LogScale Then
   If Not graHorner.XAxis.LogScale Then
      sMaxX = sMaxX / 8   '7 Divisions
      lMultFactor = 8
      If sMaxX > 10 Then
         sMaxX = sMaxX / 10
         lMultFactor = lMultFactor * 10
         If sMaxX > 10 Then
            sMaxX = sMaxX / 10
            lMultFactor = lMultFactor * 10
         End If
      End If
      sMaxX = Round(sMaxX + 0.5) * lMultFactor
      
      'xfrmGraph.GraphSystem.XAxis.Max = sMaxX
      graHorner.XAxis.Max = sMaxX
      'xfrmGraph.GraphSystem.XAxis.Unit = sMaxX \ 8 '20
      graHorner.XAxis.unit = sMaxX \ 8 '20
   Else
      'xfrmGraph.GraphSystem.XAxis.Min = 0 '.1
      graHorner.XAxis.min = 0 '.1
      'xfrmGraph.GraphSystem.XAxis.Max = 1
      graHorner.XAxis.Max = 1
      'xfrmGraph.GraphSystem.XAxis.Unit = 0.1
      graHorner.XAxis.unit = 0.1
      'xfrmGraph.GraphSystem.XAxis.Decimals = 1
      graHorner.XAxis.Decimals = 1
   End If
   
   sMaxY = ((sMaxY \ 10) + 1) * 10
   'sMaxY = ((sMaxY \ 200) + 2) * 200
   'sMaxY = sMaxY / 10   '10 Divisions
   'lMultFactor = 10
   'If sMaxY > 15 Then
   '   sMaxY = sMaxY / 10
   '   lMultFactor = lMultFactor * 10
   '   If sMaxY > 10 Then
   '      sMaxY = sMaxY / 10
   '      lMultFactor = lMultFactor * 10
   '   End If
   'Else
   '   If sMaxY > 10 Then
   '      lMultFactor = lMultFactor * 1.1   'Up it by 10%
   '   End If
   'End If
   'sMaxY = Round(sMaxY + 0.5) * lMultFactor
   
   sMinY = sMinY / 1.1  'Reduce by 10%
   sMinY = (sMinY \ 10) * 10
'   frmGraph.GraphSystem.YAxis.Min = 100
   'frmGraph.GraphSystem.YAxis.Max = sMaxY
   graHorner.YAxis.min = sMinY '(sMinY \ 10) * 10
Dim iUnit As Integer
    iUnit = (sMaxY - graHorner.YAxis.min) \ 10
   graHorner.YAxis.unit = (sMaxY - graHorner.YAxis.min) \ iUnit '200
   graHorner.YAxis.MinorUnit = graHorner.YAxis.unit / 5
   
   graHorner.YAxis.Max = sMinY + (graHorner.YAxis.unit * iUnit) 'sMaxY 'graHorner.YAxis.min + (((sMaxY - graHorner.YAxis.min) \ 10) * 10)
   
   'graHorner.YAxis.Unit = (sMaxY - graHorner.YAxis.min) \ 10 '200
   'xfrmGraph.GraphSystem.YAxis.Max = frmGraph.GraphSystem.YAxis.Min + (((sMaxY - frmGraph.GraphSystem.YAxis.Min) \ 10) * 10)
   'graGradient.YAxis.Max = graGradient.YAxis.min + (((sMaxY - graGradient.YAxis.min) \ 10) * 10)
   'graHorner.YAxis.Max = graHorner.YAxis.min + (((sMaxY - graHorner.YAxis.min) \ 10) * 10)
   
   graHorner.XAxis.AxisTickMark = tmOutside
   graHorner.XAxis.MinorAxisTickMark = tmInside
   graHorner.YAxis.AxisTickMark = tmOutside
   graHorner.YAxis.MinorAxisTickMark = tmInside
   
   'Set up Axis for Gradient
   '=========================
   sMaxX = 0: sMaxY = 0
   sMinX = 100000: sMinY = 100000
   'xFor Each oSeries In frmGraph.GraphSystem.Series
   For Each oSeries In graGradient.Series
      For Each oPoint In oSeries.SeriesPoints
         If oPoint.X < sMinX Then sMinX = oPoint.X
         If oPoint.X > sMaxX Then sMaxX = oPoint.X
         If oPoint.Y < sMinY Then sMinY = oPoint.Y
         If oPoint.Y > sMaxY Then sMaxY = oPoint.Y
      Next
   Next
   
   'Auto scale the Axis
   'sMaxX = ((sMaxX \ 20) + 2) * 20
   
   'xIf Not frmGraph.GraphSystem.XAxis.LogScale Then
   If Not graGradient.XAxis.LogScale Then
      'sMaxX = Round(sMaxX + 0.5)
      'sMaxX = Round((sMaxX * 1.1) + 0.5) 'Up by 10%
      sMaxX = ((sMaxX \ 20) + 1) * 20
    '  sMaxX = sMaxX / 8   '7 Divisions
    '  lMultFactor = 8
    '  If sMaxX > 10 Then
    '     sMaxX = sMaxX / 10
    '     lMultFactor = lMultFactor * 10
    '     If sMaxX > 10 Then
    '        sMaxX = sMaxX / 10
    '        lMultFactor = lMultFactor * 10
    '     End If
    '  End If
    '  sMaxX = Round(sMaxX + 0.5) * lMultFactor
    '  sMaxX = sMaxX * lMultFactor
      
      'xfrmGraph.GraphSystem.XAxis.Max = sMaxX
      graGradient.XAxis.Max = sMaxX
      'xfrmGraph.GraphSystem.XAxis.Unit = sMaxX \ 8 '20
      graGradient.XAxis.unit = sMaxX \ 10 '8 '20
   Else
      'xfrmGraph.GraphSystem.XAxis.Min = 0 '.1
      graGradient.XAxis.min = 0 '.1
      'xfrmGraph.GraphSystem.XAxis.Max = 1
      graGradient.XAxis.Max = 1
      'xfrmGraph.GraphSystem.XAxis.Unit = 0.1
      graGradient.XAxis.unit = 0.1
      'xfrmGraph.GraphSystem.XAxis.Decimals = 1
      graGradient.XAxis.Decimals = 1
   End If
   
   'sMaxY = ((sMaxY \ 200) + 2) * 200
   sMaxY = ((sMaxY \ 200) + 1) * 200
   'sMaxY = sMaxY / 10   '10 Divisions
   'lMultFactor = 10
   'If sMaxY > 15 Then
   '   sMaxY = sMaxY / 10
   '   lMultFactor = lMultFactor * 10
   '   If sMaxY > 10 Then
   '      sMaxY = sMaxY / 10
   '      lMultFactor = lMultFactor * 10
   '   End If
   'Else
   '   If sMaxY > 10 Then
   '      lMultFactor = lMultFactor * 1.1   'Up it by 10%
   '   End If
   'End If
   'sMaxY = Round(sMaxY + 0.5) * lMultFactor
   
'   frmGraph.GraphSystem.YAxis.Min = 100
   'frmGraph.GraphSystem.YAxis.Max = sMaxY
   'xfrmGraph.GraphSystem.YAxis.Unit = (sMaxY - frmGraph.GraphSystem.YAxis.Min) \ 10 '200
   graGradient.YAxis.unit = (sMaxY - graGradient.YAxis.min) \ 10 '200
   'xfrmGraph.GraphSystem.YAxis.Max = frmGraph.GraphSystem.YAxis.Min + (((sMaxY - frmGraph.GraphSystem.YAxis.Min) \ 10) * 10)
   'graGradient.YAxis.Max = graGradient.YAxis.min + (((sMaxY - graGradient.YAxis.min) \ 10) * 10)
   graGradient.YAxis.Max = graGradient.YAxis.min + (((sMaxY - graGradient.YAxis.min) \ 10) * 10)
   
   
   'xIf optPlotType(1).Value = True Then
      'xfrmGraph.GraphSystem.YAxis.Reverse = True
      graGradient.YAxis.Reverse = True
   'xElse
      'xfrmGraph.GraphSystem.YAxis.Reverse = False
      graHorner.YAxis.Reverse = False
   'xEnd If
   
'    'OLE1.DoVerb (0)
'    .Select
'    If iVarCount = 1 Then
'    .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left + 25, Top, Width, Height
'    For Each Shape In xlsChart.Shapes
'        If Shape.Type = msoPicture Then
'            sShapeName = Shape.Name
'            .Shapes(sShapeName).Line.Style = msoLineSingle
'            .Shapes(sShapeName).Line.Visible = msoTrue
'        End If
'    Next
'    End If
'    OLE1.Update
'    .Application.WindowState = xlMinimized
'    '.Shapes("AutoShape 1").TextFrame.Characters.Text = "" 'txtText1
'    .Shapes("AutoShape 1").TextFrame.Characters.Text = txtText1
    
   'xWith frmGraph.GraphSystem.GraphText
      
   'xIf optPlotType(1).Value = True Then
      With graGradient.GraphText
         .Visible = True
         .HAlign = hAlignRight
         .VAlign = vAlignTop
         
         .BorderColor = &H808080 'DarkGrey
         
         .Title = Current.Well.Name
         .SubTitle = "Geothermal Gradient Plot"
         
         GenerateGradientText
         
         .TitleFont.Bold = True
         .TitleFont.Italic = False
         .TitleFont.FontName = "Arial"
         .TitleFont.Size = 12
         
         .SubTitleFont.Bold = True
         .SubTitleFont.Italic = False
         .SubTitleFont.FontName = "Arial"
         .SubTitleFont.Size = 10
         
         With .TextFont
            .Bold = False
            .Italic = False
            .FontName = "Arial"
            .Size = 9
         End With
      End With
   'xElse
      
      'If Not bOnlyOnePoint Then
      
         With graHorner.GraphText
            .Visible = True
            .HAlign = hAlignLeft '= Left
            .VAlign = vAlignTop '= Top
            
            .BorderColor = &H808080 'DarkGrey
            
            .Title = Current.Well.Name
            .SubTitle = "Horner Temperature Plot"
            
            GenerateHornerText
            
            .TitleFont.Bold = True
            .TitleFont.Italic = False
            .TitleFont.FontName = "Arial"
            .TitleFont.Size = 12
            
            .SubTitleFont.Bold = True
            .SubTitleFont.Italic = False
            .SubTitleFont.FontName = "Arial"
            .SubTitleFont.Size = 10
            
            With .TextFont
               .Bold = False
               .Italic = False
               .FontName = "Arial"
               .Size = 9
            End With
         End With
      'xEnd If
      'End If
      
      With graGradient.GraphLegend
         .Visible = True
         .HAlign = hAlignLeft
         .VAlign = vAlignBottom
         
         .BorderColor = &H808080 'DarkGrey
         
         With .Font
            .Bold = False
            .Italic = False
            .FontName = "Arial"
            .Size = 9
         End With
      End With
      
      'If Not bOnlyOnePoint Then
         With graHorner.GraphLegend
            If chkNormalize.value = 1 Then
               .Visible = True
               .HAlign = hAlignLeft
               .VAlign = vAlignBottom
               
               .BorderColor = &H808080 'DarkGrey
               
               With .Font
                  .Bold = False
                  .Italic = False
                  .FontName = "Arial"
                  .Size = 9
               End With
            Else
               .Visible = False
            End If
         End With
      'End If
    
'End With
'OLE1.Update
'OLE1.Refresh
'optPlotType(2).Value = True
'optPlotType(0).Value = True

'   If Not bOnlyOnePoint Then
'      'optPlotTemp(0).Enabled = False
'      optPlotType(0).Enabled = True
'      optPlotType(2).Enabled = True
'   Else
'      optPlotType(0).Enabled = False
'      optPlotType(2).Enabled = False
'      If optPlotType(0).Value Then
'         optPlotType(1).Value = True
'      Else
'         If Not optPlotType(2).Value And Not optPlotType(3).Value Then
'            optPlotType(1).Value = True
'         End If
'      End If
'   End If
   
DoUpdate

'Set rsTempData = Nothing
ReleaseObject rsTempData

ShowStatus ("Ready")
Screen.MousePointer = vbDefault


'xfrmGraph.Show vbModal, Me
graHorner.Refresh
graGradient.Refresh

'If optPlotType(1).Value = True Then
'   graGradient.Visible = True
'   graHorner.Visible = False
'Else
'   graHorner.Visible = True
'   graGradient.Visible = False
'End If

exit_sub:
   If Not bNoData Then
      grdMain.Refresh
      grdHornerData.Refresh
      grdGradient.Refresh
      grdGradientValue.Refresh
      grdAveGradient.Refresh
      grdTemp.Refresh
      grdShell.Refresh
   End If
   
   RWEB_Close
   ShowStatus ("")
   Screen.MousePointer = vbDefault
  
   If bNoData Then
      'Unload Me
      'Me.SetFocus
   End If
   Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnRefresh_Click"
  Resume Next 'exit_sub

End Sub


Private Sub GenerateHornerText()
   With graHorner.GraphText
      .Text = "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf
      .Text = .Text & "Tx = " & tx & sTXLabel & vbLf
      .Text = .Text & "t = Time Since Circ Stopped (Hrs)" & vbLf
      
      If chkBHT(0).value Then
         .Text = .Text & "Extrapolated BHT  = " & Format(val(txtExtrapHornerBHT), "0.00") & sASFTLabel & vbLf
      ElseIf chkBHT(1).value Then
         .Text = .Text & "Extrapolated Modified BHT  = " & Format(val(txtHornerModBHT), "0.00") & sASFTLabel & vbLf
      ElseIf chkBHT(2).value Then
         .Text = .Text & "Extrapolated Shell BHT  = " & Format(val(txtShellBHT), "0.00") & sASFTLabel & vbLf
      ElseIf chkBHT(3).value Then
         .Text = .Text & "Average BHT  = " & Format(val(txtAverageBHT), "0.00") & sASFTLabel & vbLf
      Else
         .Text = .Text & "Extrapolated BHT  = " & Format(val(txtExtrapHornerBHT), "0.00") & sASFTLabel & vbLf
      End If
      
      If optPlotTemp(0).value Then
         .Text = .Text & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLabel & vbLf
      Else
         .Text = .Text & "Ambient Surface Temp = " & Format(lSurfaceTemp, "#.0#") & sASFTLabel & vbLf
      End If
      .Text = .Text & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf
      .Text = .Text & "Rig RTE = " & Format(lRigRT, "0.0") & sRTELabel
      
      If Not optPlotTemp(1).value = True Then
         .Text = .Text & "," & " WD =" & Format(lWaterDepth, "0.0#") & sWDLabel '& vbLf
      End If
   End With
End Sub


Private Sub GenerateGradientText()
   With graGradient.GraphText
      .Text = "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf
      .Text = .Text & "Tx = " & tx & sTXLabel & vbLf
      .Text = .Text & "t = Time Since Circ Stopped (Hrs)" & vbLf
      
      If chkBHT(0).value Then
         .Text = .Text & "Geothermal Gradient  = " & Format(val(txtHornerGradient), "0.00") & sHD_Gradient & vbLf
      ElseIf chkBHT(1).value Then
         .Text = .Text & "Modified Gradient  = " & Format(val(txtHornerModGradient), "0.00") & sHM_Gradient & vbLf
      ElseIf chkBHT(2).value Then
         .Text = .Text & "Shell Gradient  = " & Format(val(txtShellGradient), "0.00") & sSM_Gradient & vbLf
      ElseIf chkBHT(3).value Then
         .Text = .Text & "Average Gradient  = " & Format(val(txtAverageGradient), "0.00") & sHD_Gradient & vbLf
      Else
         .Text = .Text & "Geothermal Gradient  = " & Format(val(txtHornerGradient), "0.00") & sHD_Gradient & vbLf
      End If
      
      If optPlotTemp(0).value Then
         .Text = .Text & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLabel & vbLf
      Else
         .Text = .Text & "Ambient Surface Temp = " & Format(lSurfaceTemp, "#.0#") & sASFTLabel & vbLf
      End If
      .Text = .Text & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf
      .Text = .Text & "Rig RTE = " & Format(lRigRT, "0.0") & sRTELabel
      
      If Not optPlotTemp(1).value = True Then
         .Text = .Text & "," & " WD =" & Format(lWaterDepth, "0.0#") & sWDLabel '& vbLf
      End If
   End With
End Sub


Private Sub DoUpdate()
Dim i As Integer
Dim sSql As String

On Error GoTo err_handler

' Store extrapolated BHT and Gradient
   ExBHTMethod = "Horner Method"
  
  For i = 0 To 3
    If chkBHT(i) = 1 Then
      Select Case i
        Case 0
          ExBHTMethod = "Horner Method"
          ExBHT = IIf(Len(Trim(txtExtrapHornerBHT.Text)) > 0, _
            txtExtrapHornerBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtHornerGradient.Text)) > 0, _
            txtHornerGradient.Text, Null)
        Case 1
          ExBHTMethod = "Horner Modified Method"
          ExBHT = IIf(Len(Trim(txtHornerModBHT.Text)) > 0, _
            txtHornerModBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtHornerModGradient.Text)) > 0, _
            txtHornerModGradient.Text, Null)
        Case 2
          ExBHTMethod = "Shell Method"
          ExBHT = IIf(Len(Trim(txtShellBHT.Text)) > 0, _
            txtShellBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtShellGradient.Text)) > 0, _
            txtShellGradient.Text, Null)
        Case 3
          ExBHTMethod = "Averaged Method"
          ExBHT = IIf(Len(Trim(txtAverageBHT.Text)) > 0, _
            txtAverageBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtAverageGradient.Text)) > 0, _
            txtAverageGradient.Text, Null)
      End Select
    End If
  Next
  
  
'   stbl = "Wireline_Header_Table"
'   rs_BHT!ExBHTMethod = ExBHTMethod
'   rs_BHT!GeoGradient = cu.storeY(stbl, "GeoGradient", GeoGradient)
'   rs_BHT!ExBHT = cu.storeY(stbl, "exBHT", ExBHT)
'   rs_BHT.Update
'   RWEB_Open
'   Set rs_BHT.ActiveConnection = cnRweb
'   rs_BHT.UpdateBatch
'   Set rs_BHT.ActiveConnection = Nothing
'   RWEB_Close

   sSql = "UPDATE Wireline_Header_Table SET "
   sSql = sSql & " ExBHTMethod = " & SqlChar(ExBHTMethod)
   If Not IsNull(GeoGradient) Then
      sSql = sSql & " ,GeoGradient = " & cu.storeY(stbl, "GeoGradient", GeoGradient)
   Else
      sSql = sSql & " ,GeoGradient = NULL"
   End If
   If Not IsNull(GeoGradient) Then
      sSql = sSql & " ,ExBHT = " & cu.storeY(stbl, "exBHT", ExBHT)
   Else
      sSql = sSql & " ,ExBHT = NULL"
   End If
   sSql = sSql & " WHERE WHAuto = " & SqlGUID(lCurrentLoggingSuiteId)
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
  

exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoUpdate"
  Resume exit_sub
  
End Sub

Private Sub chkBHT_Click(index As Integer)
Dim i As Integer
 
   For i = 0 To 3
      If i <> index Then
         If chkBHT(i) = 1 And chkBHT(index) = 1 Then chkBHT(i) = 0
      End If
   Next
     
   If Me.Visible Then
      DoUpdate
      
      GenerateHornerText
      GenerateGradientText
      
      graHorner.Refresh
      graGradient.Refresh
   End If
End Sub


Private Sub chkNormalize_Click()
   Call btnRefresh_Click
   If bNoData Then
      Unload Me
      'Me.SetFocus
   End If

End Sub


Private Sub Form_Activate()
  If bNoData Then
      Unload Me
  End If

End Sub

Private Sub Form_Load()
Dim i As Integer
Dim lbl As String
Dim sCap As String

Dim sngWidth As Double
Dim sngHeight As Double

   FontFormControls Me
   
   'sngWidth = Screen.Width * (5 / 6)
   'sngHeight = Screen.Height * (5 / 6)
   
   'Me.Height = sngHeight
   'Me.Width = sngWidth
   'Me.Move 0, 0, sngWidth, sngHeight
'   Hook Me.hwnd
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If

   On Error GoTo 0
  iVarCount = 0
  ShowStatus ("Loading Excel Objects...")
  Screen.MousePointer = vbHourglass
  
' set UOM labels on form
  Set cu = frmLoggingSuite.cu  'units of measure conversion object
  stbl = "Wireline_Header_Table"
  
  
  fEdit = Array("ExtrapHornerBHT", "HornerModBHT", "ShellBHT", "AverageBHT", _
    "HornerGradient", "HornerModGradient", "ShellGradient", "AverageGradient")
  
  For i = LBound(fEdit) To UBound(fEdit)
    lbl = "lbl" & fEdit(i)
    sCap = Me.Controls(lbl).Caption
    If i < 4 Then
      Me.Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, "Max_BHT_Temp") & Mid(sCap, InStr(sCap, "(x") + 2)
    Else
      Me.Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, "GeoGradient") & Mid(sCap, InStr(sCap, "(x") + 2)
    End If
  Next

  
  lCurrentLoggingSuite = frmLoggingSuite.lCurrentLoggingSuite
  lCurrentLoggingSuiteId = frmLoggingSuite.lCurrentLoggingSuiteId
  dLoggingDate = frmLoggingSuite.dLoggingDate
  
  lSeaBedTemp = Format(frmLoggingSuite.lSeaBedTemp, "0.00")
  sSeabedTempLabel = "Sea Bed Temp (" & cu.Label("Wireline_Header_Table", "Sea_Bed_Temp") & "):"
  
  lSurfaceTemp = Format(frmLoggingSuite.lSurfaceTemp, "0.00")
  sSurfaceTempLabel = "Surface Temp (" & cu.Label("Wireline_Header_Table", "Surface_Temp") & "):"
  
  lLoggersDepth = frmLoggingSuite.lLoggersDepth
  sLoggersDepthLabel = "Loggers Depth (" & cu.Label("Wireline_Header_Table", "Loggers_DepthTVD") & " TVDRT):"



'Set xlsWorkBook = GetObject(sDBPath & "horner.xls")
'Set xlsChart = xlsWorkBook.Charts("horner_plot")
'ShowStatus ("Updating OLE links...")
'OLE1.SourceDoc = sDBPath & "Horner.xls"
'OLE1.CreateLink sDBPath & "Horner.xls"
'xlsWorkBook.Sheets("horner_plot").Activate

'SetupGridLayout

Call btnRefresh_Click
'Call optPlotType_Click(0)
If Not bNoData Then
   If optPlotType(0).Enabled Then
      optPlotType(0).value = True
   End If
End If


    ' ## Module level security
    'modMain.LockFormControls Me, "LOGGING"
    'Me.btnClose.Enabled = True
    'Me.btnPrint.Enabled = True
    Me.chkBHT(0).Enabled = bWriteOK And modMain.blnWriteLogging
    Me.chkBHT(1).Enabled = bWriteOK And modMain.blnWriteLogging
    Me.chkBHT(2).Enabled = bWriteOK And modMain.blnWriteLogging
    Me.chkBHT(3).Enabled = bWriteOK And modMain.blnWriteLogging
    
    If Not modMain.blnWriteLogging Then
        Me.chkBHT(0).value = vbUnchecked
        Me.chkBHT(1).value = vbUnchecked
        Me.chkBHT(2).value = vbUnchecked
        Me.chkBHT(3).value = vbUnchecked
    End If

exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
Resume
End Sub

Public Sub ResizeForm()
    Call Form_Resize
End Sub

Private Sub Form_Resize()
'   With Frame1
'      graHorner.Move Screen.TwipsPerPixelX * 5, Screen.TwipsPerPixelY * 10, .Width - (Screen.TwipsPerPixelX * 4), .Height - (Screen.TwipsPerPixelY * 20)
'      graGradient.Move Screen.TwipsPerPixelX * 5, Screen.TwipsPerPixelY * 10, .Width - (Screen.TwipsPerPixelX * 4), .Height - (Screen.TwipsPerPixelY * 20)
'   End With

If Me.WindowState = vbMinimized Then
   Exit Sub
End If

   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then '7455 Then
         Me.Height = FORM_MIN_HEIGHT '7455
      End If
   End If


'Return Values
Frame2.Top = Me.ScaleHeight - Frame2.Height - (Screen.TwipsPerPixelY * 5)
Frame2.Left = (Screen.TwipsPerPixelX * 5)

'Plot Type
Frame3.Top = Frame2.Top
Frame3.Left = Frame2.Left + Frame2.Width + (Screen.TwipsPerPixelX * 5)

'Temperatue
Frame1.Top = Frame2.Top
Frame1.Left = Frame3.Left + Frame3.Width + (Screen.TwipsPerPixelX * 5)

'Normalized
Frame4.Top = Frame2.Top
Frame4.Left = Frame1.Left + Frame1.Width + (Screen.TwipsPerPixelX * 5)

'Buttons
btnRefresh.Left = Me.ScaleWidth - btnRefresh.Width - (Screen.TwipsPerPixelX * 5)
btnRefresh.Top = Frame1.Top + (Screen.TwipsPerPixelY * 5)

btnClose.Left = Me.ScaleWidth - btnRefresh.Width - (Screen.TwipsPerPixelX * 5)
btnClose.Top = Me.ScaleHeight - btnClose.Height - (Screen.TwipsPerPixelY * 5)
btnPrint.Left = btnClose.Left
btnPrint.Top = btnClose.Top - btnPrint.Height - (Screen.TwipsPerPixelY * 8)

'Graphing
graHorner.Left = (Screen.TwipsPerPixelX * 5)
graHorner.Top = (Screen.TwipsPerPixelY * 5)
graHorner.Width = Me.ScaleWidth - graHorner.Left - (Screen.TwipsPerPixelX * 5)
graHorner.Height = Frame2.Top - graHorner.Top - (Screen.TwipsPerPixelY * 5)


With graHorner
   graGradient.Move .Left, .Top, .Width, .Height
   picData.Move .Left, .Top, .Width, .Height
   
   grdHornerData.Height = picData.ScaleHeight - grdHornerData.Top
   'If graPrint.Visible Then
   '   graPrint.Move .Left, .Top, .Width, .Height
   'End If
End With

End Sub


Private Sub Form_Unload(Cancel As Integer)

DoEvents

On Error Resume Next
  
'  xlsWorkBook.[Close] False
'  Set xlsChart = Nothing
'  Set xlsWorkBook = Nothing
  'Set rsTempData = Nothing
  ReleaseObject rs_BHT
  'rs_BHT.Close
  'Set rs_BHT = Nothing

  Unhook

End Sub


Private Sub grdAveGradient_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
   With CellStyle
      .BackColor = CLR_GREEN 'ORANGE
      '.Font.Bold = False
      '.Font.Italic = False
      '.Font.Size = 8
      '.Font.Name = "MS Sans Serif" 'Arial"
   End With

End Sub

Private Sub grdGradient_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
   CellStyle.BackColor = CLR_GREEN
End Sub

Private Sub grdHornerData_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
   'If (Col = 4) Or (Col = 6) Then
      CellStyle.BackColor = CLR_GREEN 'ORANGE
   'End If
   
End Sub


Private Sub grdMain_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
   'If (Col = 1) Or (Col = 3) Then
      CellStyle.BackColor = CLR_ORANGE
      CellStyle.Font.Bold = True
   'End If
End Sub


Private Sub grdTemp_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
   With CellStyle
      .BackColor = CLR_GREEN
      .Font.Bold = False
      .Font.Italic = False
      .Font.Size = 8
      .Font.Name = "MS Sans Serif" 'Arial"
   End With
End Sub

'Behaviour Option Normalized
'YFC 20130207
Private Sub BehaviourOptionNormalized()
    If optPlotTemp(0).value = True Then
        optNormalizedTemp(1).Enabled = True
    Else
        optNormalizedTemp(0).value = True
        optNormalizedTemp(1).Enabled = False
    End If
End Sub

Private Sub optNormalizedTemp_Click(index As Integer)
   btnRefresh_Click
   If bNoData Then
      Unload Me
   End If
End Sub

Private Sub optPlotTemp_Click(index As Integer)
   BehaviourOptionNormalized
   btnRefresh_Click
   If bNoData Then
      Unload Me
   End If
End Sub


Private Sub optPlotType_Click(index As Integer)
On Error GoTo err_handler

If index = 0 Then
'    xlsWorkBook.Sheets("horner_plot").Activate
'    OLE1.SizeMode = 1
'    OLE1.Update
    graHorner.Visible = True
    graGradient.Visible = False
    picData.Visible = False
    
ElseIf index = 1 Then
'    xlsWorkBook.Sheets("gradient").Activate
'    OLE1.SizeMode = 1
'    OLE1.Update
    graHorner.Visible = False
    graGradient.Visible = True
    picData.Visible = False
    
ElseIf index = 2 Then
'    xlsWorkBook.Sheets("horner_data").Select
'    xlsWorkBook.Sheets("horner_data").Activate
'    OLE1.SizeMode = 3
'    OLE1.Update
    graHorner.Visible = False
    graGradient.Visible = False
    picData.Visible = True
    lblHorner.Visible = True
    grdHornerData.Visible = True
    lblHorner.ZOrder 0  'Move to front
    grdHornerData.ZOrder 0  'Move to front
    
ElseIf index = 3 Then
'    xlsWorkBook.Sheets("horner_data").Select
'    xlsWorkBook.Sheets("horner_data").Activate
'    OLE1.SizeMode = 3
'    OLE1.Update
    graHorner.Visible = False
    graGradient.Visible = False
    picData.Visible = True
    lblHorner.Visible = False
    grdHornerData.Visible = False
End If
 

exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
If Err.Number = 462 Then
    btnRefresh_Click
    Resume Next
    'MsgBox "The sheet you are trying to access is no longer available.", vbCritical + vbOKOnly, "R-WEB Error"
Else
  LogError Err.Number, Err.Description, Me.Name & ".optPlotType_Click"
  Resume exit_sub
End If




End Sub


Private Sub Load_Logos()
Dim sSql As String
    ReportName = "Horner.xls"
    sSql = "SELECT LogoPath, LogoObject, LogoObjectComments, LogoWidth, LogoHeight, ReportName," _
        & "   LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " _
        & "   LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio " _
        & " FROM Logos, LU_Reports " _
        & " WHERE Logos.LogoID = LU_Reports.LogoID " _
        & " AND ReportName = " & SqlChar(ReportName)
    Set rsLogos = New ADODB.Recordset
    rsLogos.CursorLocation = adUseClient
   
    RWEB_Open
    rsLogos.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rsLogos.ActiveConnection = Nothing
    RWEB_Close

End Sub


Private Sub SetupGridLayout()
Dim oColumn As TrueDBGrid80.Column
Dim oSplit As TrueDBGrid80.Split

   'Set control width's
   With lblHorner
      .AutoSize = True
      .Appearance = 0
      .BackColor = vbRed
      .BorderStyle = vbBSSolid
      .AutoSize = False
      .Width = grdHornerData.Width
   End With
   
   With lblGeothermal
      .AutoSize = True
      .Appearance = 0
      .BackColor = vbRed
      .BorderStyle = vbBSSolid
      .AutoSize = False
      .Width = grdHornerData.Width
   End With
   
   With lblCorrectionFactor
      .AutoSize = True
      .Appearance = 0
      .BackColor = CLR_ORANGE
      .BorderStyle = vbBSSolid
      .AutoSize = False
      .Width = grdHornerData.Width
   End With
   
   With lblShell
      .AutoSize = True
      .Appearance = 0
      .BackColor = vbRed
      .BorderStyle = vbBSSolid
      .AutoSize = False
      .Width = grdHornerData.Width
   End With
   
   grdGradient.Width = grdHornerData.Width
   grdGradientValue.Width = grdHornerData.Width
   grdAveGradient.Width = grdHornerData.Width
   grdTemp.Width = grdHornerData.Width
   grdShell.Width = grdHornerData.Width

   'Set up Main Data
   '=================
   With grdMain
      Do While .Columns.Count > 0
         .Columns.Remove 0
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowColSelect = False
      .AllowDelete = False
      .AllowRowSelect = False
      .AllowRowSizing = False
      .AllowUpdate = False
      .RecordSelectors = False
      .ScrollBars = dbgNone
      
      .RowDividerStyle = dbgBlackLine
      
      '.HeadLines = 1
      '.HeadingStyle.Alignment = dbgCenter
      .ColumnHeaders = False
      
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "1"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "2"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      'oColumn.FetchStyle = True
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 3) - (Screen.TwipsPerPixelX * 0)
   
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "3"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 3) - (Screen.TwipsPerPixelX * 0)
   
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "4"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid4"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      'oColumn.FetchStyle = True
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 1)
      
      .Height = .RowHeight * 4 + (Screen.TwipsPerPixelY * 1)
   End With


   'Set up Horner Data
   '===================
   With grdHornerData
      Do While .Columns.Count > 0 '3
         .Columns.Remove 0 '3
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowDelete = False
      .AllowRowSizing = False
      .AllowUpdate = False
      .RecordSelectors = False
      .ScrollBars = dbgVertical
      
      .RowDividerStyle = dbgBlackLine
      
      .HeadLines = 2
      .HeadingStyle.Alignment = dbgCenter
      .HeadingStyle.Font.Bold = True
      .HeadingStyle.BackColor = &H808080
      
      .InactiveStyle.Font.Bold = True
      .InactiveStyle.BackColor = &H808080
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sHDDepthLabel ' "Depth"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sHDTempLabel ' "Temp"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "t"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "tx"
      oColumn.Visible = True
      'oColumn.Locked = False
      oColumn.DataField = "ub_grid4"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "t(tx+t)"
      oColumn.Visible = True
      'oColumn.DataWidth = 10
      oColumn.DataField = "ub_grid5"
      oColumn.NumberFormat = "0.0000000"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "Ln"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid6"
      oColumn.NumberFormat = "0.0000000"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.DividerStyle = dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 2) - 240 '- (mdiGeois.)
   End With
   
   
   'Setup Gradient Data
   '====================
   With grdGradient
      Do While .Columns.Count > 0
         .Columns.Remove 0
      Loop
      Do While .Splits.Count > 1
         .Splits.Remove (.Splits.Count - 1)
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowDelete = False
      .AllowRowSizing = False
      .AllowColSelect = False
      .AllowUpdate = False
      .AllowRowSelect = False
      .RecordSelectors = False
      .ScrollBars = dbgNone
      
      .RowDividerStyle = dbgBlackLine
      
      .HeadLines = 2
      .HeadingStyle.Alignment = dbgCenter
      .HeadingStyle.Font.Bold = True
      .HeadingStyle.BackColor = &H808080
      
      .InactiveStyle.Font.Bold = True
      .InactiveStyle.BackColor = &H808080
      
      .CaptionStyle.BackColor = CLR_ORANGE
      .CaptionStyle.Font.Bold = True
      .CaptionStyle.Alignment = dbgLeft
      
      .Height = (.RowHeight * 5) - (Screen.TwipsPerPixelY * 1)
      
      'Horner Data
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sGGD_Depth_Label ' "Depth"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "0.000"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.Width = .Width / 6
      oColumn.DividerStyle = dbgBlackLine
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sGGD_Temp_Label ' "Temp"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.Width = .Width / 6 - (Screen.TwipsPerPixelX * 0)
      oColumn.DividerStyle = dbgBlackLine
      
      'Horner Modified
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sGGD_Depth_Label ' "Depth"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "0.000"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.Width = .Width / 6
      oColumn.DividerStyle = dbgBlackLine
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sGGD_Temp_Label ' "Temp"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid4"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.Width = .Width / 6 - (Screen.TwipsPerPixelX * 0)
      oColumn.DividerStyle = dbgBlackLine
      
      'Shell Method
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sGGD_Depth_Label ' "Depth"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid5"
      oColumn.NumberFormat = "0.000"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.Width = .Width / 6
      oColumn.DividerStyle = dbgBlackLine
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = sGGD_Temp_Label ' "Temp"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid6"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.Width = .Width / 6 - (Screen.TwipsPerPixelX * 1)
      oColumn.DividerStyle = dbgBlackLine
      
      Set oSplit = .Splits.Add(.Splits.Count)
      Set oSplit = .Splits.Add(.Splits.Count)
      
      .Splits(0).Caption = "Horner Data"
      .Splits(1).Caption = "Horner Modified"
      .Splits(2).Caption = "Shell Method"
            
      With .Splits(0)
         .AllowSizing = False
         .ScrollBars = dbgNone
         .DividerStyle = dbgBlackLine
         .SizeMode = dbgNumberOfColumns
         .Size = 2

         .Columns(2).Visible = False: .Columns(2).Locked = True: .Columns(2).Width = 0
         .Columns(3).Visible = False: .Columns(3).Locked = True: .Columns(3).Width = 0
         .Columns(4).Visible = False: .Columns(4).Locked = True: .Columns(4).Width = 0
         .Columns(5).Visible = False: .Columns(5).Locked = True: .Columns(5).Width = 0
      End With
      
      With .Splits(1)
         .AllowSizing = False
         .ScrollBars = dbgNone
         .DividerStyle = dbgBlackLine
         .SizeMode = dbgNumberOfColumns
         .Size = 2
         
         .Columns(0).Visible = False: .Columns(0).Locked = True: .Columns(0).Width = 0
         .Columns(1).Visible = False: .Columns(1).Locked = True: .Columns(1).Width = 0
         .Columns(4).Visible = False: .Columns(4).Locked = True: .Columns(4).Width = 0
         .Columns(5).Visible = False: .Columns(5).Locked = True: .Columns(5).Width = 0
      End With
      
      With .Splits(2)
         .AllowSizing = False
         .ScrollBars = dbgNone
         .DividerStyle = dbgBlackLine
         .SizeMode = dbgNumberOfColumns
         .Size = 2

         .Columns(0).Visible = False: .Columns(0).Locked = True: .Columns(0).Width = 0
         .Columns(1).Visible = False: .Columns(1).Locked = True: .Columns(1).Width = 0
         .Columns(2).Visible = False: .Columns(2).Locked = True: .Columns(2).Width = 0
         .Columns(3).Visible = False: .Columns(3).Locked = True: .Columns(3).Width = 0
      End With
   End With
   
   
   'Setup Gradient Value
   '=====================
   With grdGradientValue
      Do While .Columns.Count > 0
         .Columns.Remove 0
      Loop
      Do While .Splits.Count > 1
         .Splits.Remove (.Splits.Count - 1)
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowDelete = False
      .AllowRowSizing = False
      .AllowColSelect = False
      .AllowUpdate = False
      .AllowRowSelect = False
      .RecordSelectors = False
      .ScrollBars = dbgNone
      
      .RowDividerStyle = dbgBlackLine
      
      '.HeadLines = 2
      '.HeadingStyle.Alignment = dbgCenter
      '.HeadingStyle.Font.Bold = True
      '.HeadingStyle.BackColor = &H808080
      .ColumnHeaders = False
      .ColumnFooters = False 'True
      
      With .CaptionStyle
         '.BackColor = CLR_GREEN
         '.Font.Bold = True
         '.Font.Italic = True
         '.Font.Size = 12
         '.Font.Name = "Arial"
         '.Alignment = dbgLeft
      End With
      
      With .Styles(0)
         .BackColor = CLR_GREEN
         .Font.Bold = True
         .Font.Italic = True
         .Font.Size = 11
         .Font.Name = "Arial"
         '.Alignment = dbgLeft
      End With
      With .EvenRowStyle
         '.BackColor = CLR_GREEN
         '.Font.Bold = True
         '.Font.Italic = True
         '.Font.Size = 11
         '.Font.Name = "Arial"
         '.Alignment = dbgRight
      End With
      '.Columns(0).Alignment
      With .OddRowStyle '.FooterStyle
         '.BackColor = CLR_GREEN
         '.Font.Bold = True
         '.Font.Italic = True
         '.Font.Size = 11
         '.Font.Name = "Arial"
         '.Alignment = dbgLeft
      End With
      
      .Height = (.RowHeight * 2)
      .RowDividerStyle = dbgNoDividers
      
      '.FetchRowStyle = True
      '.AlternatingRowStyle = True
      '.Columns(0).HeaderDivider = False
      
      'Horner Data
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      'oColumn.FetchStyle = True
      oColumn.Width = grdGradientValue.Width / 6
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgLeft
      'oColumn.FetchStyle = True
      oColumn.Width = (grdGradientValue.Width / 6) + (Screen.TwipsPerPixelX * 1)
      oColumn.DividerStyle = dbgBlackLine
      
      'Horner Modified
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      'oColumn.FetchStyle = True
      oColumn.Width = grdGradientValue.Width / 6
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Visible = True
      oColumn.DataField = "ub_grid4"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgLeft
      'oColumn.FetchStyle = True
      oColumn.Width = (grdGradientValue.Width / 6) + (Screen.TwipsPerPixelX * 1)
      oColumn.DividerStyle = dbgBlackLine
      
      'Shell Method
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Visible = True
      oColumn.DataField = "ub_grid5"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      'oColumn.FetchStyle = True
      oColumn.Width = grdGradientValue.Width / 6
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Visible = True
      oColumn.DataField = "ub_grid6"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgLeft
      'oColumn.FetchStyle = True
      oColumn.Width = (grdGradientValue.Width / 6) + (Screen.TwipsPerPixelX * 1)
      oColumn.DividerStyle = dbgBlackLine
      
      
      
'      Set oSplit = .Splits.Add(.Splits.Count)
'      Set oSplit = .Splits.Add(.Splits.Count)
      
'      .Splits(0).Caption = "" 'Gradient"
'      .Splits(1).Caption = "Gradient"
'      .Splits(2).Caption = "Gradient"
                  
'      .Columns(0).FooterText = "5.44" & " " & sHD_Gradient
'      '.Columns(0).Width = .Splits(0).Size
'      .Columns(1).FooterText = "6.36" & " " & sHM_Gradient
'      .Columns(2).FooterText = "5.97" & " " & sSM_Gradient
      
'      With .Splits(0)
'         .AllowSizing = False
'         .ScrollBars = dbgNone
'         '.SizeMode = dbgNumberOfColumns
'         '.Columns(0).Width = grdGradientValue.Width / 3
'         .DividerStyle = dbgBlackLine
'         .Columns(1).Visible = False: .Columns(1).Locked = True: .Columns(1).Width = 0
'         .Columns(2).Visible = False: .Columns(2).Locked = True: .Columns(2).Width = 0
'      End With
      
'      With .Splits(1)
'         .AllowSizing = False
'         .ScrollBars = dbgNone
'
'         '.Columns(1).Width = grdGradientValue.Width / 3
'         .DividerStyle = dbgBlackLine
'
'         .Columns(0).Visible = False: .Columns(0).Locked = True: .Columns(0).Width = 0
'         .Columns(2).Visible = False: .Columns(2).Locked = True: .Columns(2).Width = 0
'      End With
      
'      With .Splits(2)
'         .AllowSizing = False
'         .ScrollBars = dbgNone
'
'         '.Columns(2).Width = grdGradientValue.Width / 3 - (Screen.TwipsPerPixelX * 1)
'         .DividerStyle = dbgBlackLine'
'
'         .Columns(0).Visible = False: .Columns(0).Locked = True: .Columns(0).Width = 0
'         .Columns(1).Visible = False: .Columns(1).Locked = True: .Columns(1).Width = 0
'      End With
   End With
   
   
   'Setup Average Gradient Value
   '=============================
   With grdAveGradient
      Do While .Columns.Count > 0
         .Columns.Remove 0
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowColSelect = False
      .AllowDelete = False
      .AllowRowSelect = False
      .AllowRowSizing = False
      .AllowUpdate = False
      .RecordSelectors = False
      .ScrollBars = dbgNone
      
      .RowDividerStyle = dbgNoDividers 'dbgBlackLine
      
      '.HeadLines = 1
      '.HeadingStyle.Alignment = dbgCenter
      .ColumnHeaders = False
      
      With .Styles(0)
         .BackColor = CLR_ORANGE
         .Font.Bold = True
         .Font.Italic = False
         .Font.Size = 11
         .Font.Name = "Arial"
         .Alignment = dbgLeft
      End With
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "1"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 3) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "2"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
   
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "3"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 2) - (Screen.TwipsPerPixelX * 1)
   
      .Height = .RowHeight * 1
   End With
   
   
   'Setup Temperatures
   '===================
   With grdTemp
      Do While .Columns.Count > 0
         .Columns.Remove 0
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowColSelect = False
      .AllowDelete = False
      .AllowRowSelect = False
      .AllowRowSizing = False
      .AllowUpdate = False
      .RecordSelectors = False
      .ScrollBars = dbgNone
      
      .RowDividerStyle = dbgNoDividers 'dbgBlackLine
      
      '.HeadLines = 1
      '.HeadingStyle.Alignment = dbgCenter
      .ColumnHeaders = False
      
      With .Styles(0)
         .BackColor = CLR_ORANGE
         .Font.Bold = True
         .Font.Italic = False
         .Font.Size = 11
         .Font.Name = "Arial"
         .Alignment = dbgLeft
      End With
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "1"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 3) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "2"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = dbgFetchCellStyleColumn
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
   
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "3"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgNoDividers 'dbgBlackLine
      oColumn.Width = (grdGradientValue.Width / 2) - (Screen.TwipsPerPixelX * 1)
   
      .Height = .RowHeight * 3 - (Screen.TwipsPerPixelY * 1)
   End With
   
   
   'Setup Shell Method
   '===================
   With grdShell
      Do While .Columns.Count > 0
         .Columns.Remove 0
      Loop
      
      '.DataMode = dbgUnboundSt
      .Appearance = dbgFlat
      
      .AllowAddNew = False
      .AllowColMove = False
      .AllowColSelect = False
      .AllowDelete = False
      .AllowRowSelect = False
      .AllowRowSizing = False
      .AllowUpdate = False
      .RecordSelectors = False
      .ScrollBars = dbgNone
      
      .RowDividerStyle = dbgBlackLine 'dbgNoDividers
      
      '.HeadLines = 1
      '.HeadingStyle.Alignment = dbgCenter
      .ColumnHeaders = False
      
      With .Styles(0)
      '   .BackColor = CLR_ORANGE
      End With
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "1"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid1"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgBlackLine 'dbgNoDividers
      oColumn.BackColor = CLR_ORANGE
      oColumn.Width = (grdGradientValue.Width / 3) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "2"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid2"
      oColumn.NumberFormat = "0.00"
      oColumn.Alignment = dbgRight
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgBlackLine 'dbgNoDividers
      oColumn.BackColor = CLR_GREEN
      oColumn.Width = (grdGradientValue.Width / 6) - (Screen.TwipsPerPixelX * 0)
      
      Set oColumn = .Columns.Add(.Columns.Count)
      oColumn.Caption = "3"
      oColumn.Visible = True
      oColumn.DataField = "ub_grid3"
      oColumn.NumberFormat = "" ' "0.00"
      oColumn.Alignment = dbgLeft
      oColumn.FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleNone
      oColumn.DividerStyle = dbgBlackLine 'dbgNoDividers
      oColumn.BackColor = CLR_ORANGE
      oColumn.Width = (grdGradientValue.Width / 2) - (Screen.TwipsPerPixelX * 1)
   
      .Height = .RowHeight * 4 '- (Screen.TwipsPerPixelY * 1)
   End With
   
   
   'Position controls
   '==================
   grdMain.Move 0, 0
   
   lblHorner.Left = 0
   lblHorner.Top = grdMain.Top + grdMain.Height + grdMain.RowHeight
   
   grdHornerData.Left = 0
   grdHornerData.Top = lblHorner.Top + lblHorner.Height
   grdHornerData.Height = picData.ScaleHeight - grdHornerData.Top
   
   lblGeothermal.Left = 0
   lblGeothermal.Top = lblHorner.Top 'grdHornerData.Top + grdHornerData.Height
   
   grdGradient.Left = 0
   grdGradient.Top = lblGeothermal.Top + lblGeothermal.Height
   
   grdGradientValue.Top = grdGradient.Top + grdGradient.Height - (Screen.TwipsPerPixelY * 1)
   grdGradientValue.Left = 0
   
   grdAveGradient.Top = grdGradientValue.Top + grdGradientValue.Height - (Screen.TwipsPerPixelY * 1)
   grdAveGradient.Left = 0
  
   grdTemp.Top = grdAveGradient.Top + grdAveGradient.Height - (Screen.TwipsPerPixelY * 1)
   grdTemp.Left = 0
   
   lblCorrectionFactor.BackColor = CLR_ORANGE
   lblCorrectionFactor.Left = 0
   lblCorrectionFactor.Top = grdTemp.Top + grdTemp.Height - (Screen.TwipsPerPixelY * 1)
   
   lblShell.Left = 0
   lblShell.Top = lblCorrectionFactor.Top + lblCorrectionFactor.Height + grdMain.RowHeight
  
   grdShell.Left = 0
   grdShell.Top = lblShell.Top + lblShell.Height
End Sub
