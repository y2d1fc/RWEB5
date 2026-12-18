VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmDrillingData 
   Caption         =   "Drilling Data"
   ClientHeight    =   7815
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13155
   ClipControls    =   0   'False
   HelpContextID   =   15
   Icon            =   "frmDrillingData.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7815
   ScaleWidth      =   13155
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDeleteAll 
      Caption         =   "Delete All Data"
      Height          =   405
      Left            =   150
      TabIndex        =   3
      Top             =   7320
      Width           =   1365
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   405
      Left            =   11610
      TabIndex        =   1
      Top             =   7230
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      Caption         =   "Drilling Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6795
      Left            =   210
      TabIndex        =   0
      Top             =   300
      Width           =   12795
      Begin TrueDBGrid80.TDBGrid tdbgDrillingData 
         Height          =   6345
         Left            =   150
         TabIndex        =   2
         Top             =   270
         Width           =   12375
         _ExtentX        =   21828
         _ExtentY        =   11192
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Depth (x MDRT)"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "ROP (x)"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Torque (x)"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "WOB (x)"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "MW In (x)"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "MW Out (x)"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Temp In (x)"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Temp Out (x)"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "D-Exp (x)"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "RPM (x)"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "SPP (x)"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Flow Rate (x)"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Rotating Hours (x)"
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Drilling Hours (x)"
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Bit Distance (x)"
         Columns(14).DataField=   ""
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Bit Revs (x)"
         Columns(15).DataField=   ""
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "PVT (x)"
         Columns(16).DataField=   ""
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   17
         Splits(0)._UserFlags=   0
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=17"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1852"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1773"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=1508"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=1429"
         Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(11)=   "Column(2).Width=1588"
         Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=1508"
         Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(16)=   "Column(3).Width=1535"
         Splits(0)._ColumnProps(17)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(3)._WidthInPix=1455"
         Splits(0)._ColumnProps(19)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(20)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(21)=   "Column(4).Width=1508"
         Splits(0)._ColumnProps(22)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(4)._WidthInPix=1429"
         Splits(0)._ColumnProps(24)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(25)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(26)=   "Column(5).Width=1561"
         Splits(0)._ColumnProps(27)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(5)._WidthInPix=1482"
         Splits(0)._ColumnProps(29)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(30)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(31)=   "Column(6).Width=1693"
         Splits(0)._ColumnProps(32)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(6)._WidthInPix=1614"
         Splits(0)._ColumnProps(34)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(35)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(36)=   "Column(7).Width=1852"
         Splits(0)._ColumnProps(37)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(7)._WidthInPix=1773"
         Splits(0)._ColumnProps(39)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(40)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(41)=   "Column(8).Width=1561"
         Splits(0)._ColumnProps(42)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(43)=   "Column(8)._WidthInPix=1482"
         Splits(0)._ColumnProps(44)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(45)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(46)=   "Column(9).Width=1561"
         Splits(0)._ColumnProps(47)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(48)=   "Column(9)._WidthInPix=1482"
         Splits(0)._ColumnProps(49)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(50)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(51)=   "Column(10).Width=1482"
         Splits(0)._ColumnProps(52)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(10)._WidthInPix=1402"
         Splits(0)._ColumnProps(54)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(55)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(56)=   "Column(11).Width=1429"
         Splits(0)._ColumnProps(57)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(11)._WidthInPix=1349"
         Splits(0)._ColumnProps(59)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(60)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(61)=   "Column(12).Width=1640"
         Splits(0)._ColumnProps(62)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(12)._WidthInPix=1561"
         Splits(0)._ColumnProps(64)=   "Column(12)._ColStyle=131585"
         Splits(0)._ColumnProps(65)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(66)=   "Column(13).Width=1561"
         Splits(0)._ColumnProps(67)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(13)._WidthInPix=1482"
         Splits(0)._ColumnProps(69)=   "Column(13)._ColStyle=131585"
         Splits(0)._ColumnProps(70)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(71)=   "Column(14).Width=1693"
         Splits(0)._ColumnProps(72)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(73)=   "Column(14)._WidthInPix=1614"
         Splits(0)._ColumnProps(74)=   "Column(14)._ColStyle=131585"
         Splits(0)._ColumnProps(75)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(76)=   "Column(15).Width=1852"
         Splits(0)._ColumnProps(77)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(78)=   "Column(15)._WidthInPix=1773"
         Splits(0)._ColumnProps(79)=   "Column(15)._ColStyle=131585"
         Splits(0)._ColumnProps(80)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(81)=   "Column(16).Width=1984"
         Splits(0)._ColumnProps(82)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(83)=   "Column(16)._WidthInPix=1905"
         Splits(0)._ColumnProps(84)=   "Column(16)._ColStyle=131585"
         Splits(0)._ColumnProps(85)=   "Column(16).Order=17"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   2
         OLEDragMode     =   1
         OLEDropMode     =   2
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=101,.parent=2,.namedParent=103"
         _StyleDefs(19)  =   "FilterBarStyle:id=104,.parent=1,.namedParent=106"
         _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=102,.parent=101"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=105,.parent=104"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=11"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=12"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=15"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=80,.parent=11"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=77,.parent=12"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=78,.parent=13"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=79,.parent=15"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=76,.parent=11"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=73,.parent=12"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=74,.parent=13"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=75,.parent=15"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=60,.parent=11"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=64,.parent=11"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=61,.parent=12"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=62,.parent=13"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=63,.parent=15"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=68,.parent=11"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=65,.parent=12"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=66,.parent=13"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=67,.parent=15"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=72,.parent=11"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=69,.parent=12"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=70,.parent=13"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=71,.parent=15"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=40,.parent=11"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=37,.parent=12"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=38,.parent=13"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=39,.parent=15"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=48,.parent=11"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=45,.parent=12"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=46,.parent=13"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=47,.parent=15"
         _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=56,.parent=11"
         _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=53,.parent=12"
         _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=54,.parent=13"
         _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=55,.parent=15"
         _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=52,.parent=11"
         _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=49,.parent=12"
         _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=50,.parent=13"
         _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=51,.parent=15"
         _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=96,.parent=11"
         _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=93,.parent=12"
         _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=94,.parent=13"
         _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=95,.parent=15"
         _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=88,.parent=11"
         _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=85,.parent=12"
         _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=86,.parent=13"
         _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=87,.parent=15"
         _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=92,.parent=11"
         _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=89,.parent=12"
         _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=90,.parent=13"
         _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=91,.parent=15"
         _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=84,.parent=11"
         _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=81,.parent=12"
         _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=82,.parent=13"
         _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=83,.parent=15"
         _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=100,.parent=11"
         _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=97,.parent=12"
         _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=98,.parent=13"
         _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=99,.parent=15"
         _StyleDefs(100) =   "Named:id=29:Normal"
         _StyleDefs(101) =   ":id=29,.parent=0"
         _StyleDefs(102) =   "Named:id=30:Heading"
         _StyleDefs(103) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(104) =   ":id=30,.wraptext=-1"
         _StyleDefs(105) =   "Named:id=31:Footing"
         _StyleDefs(106) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(107) =   "Named:id=32:Selected"
         _StyleDefs(108) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(109) =   "Named:id=33:Caption"
         _StyleDefs(110) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(111) =   "Named:id=34:HighlightRow"
         _StyleDefs(112) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(113) =   "Named:id=35:EvenRow"
         _StyleDefs(114) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(115) =   "Named:id=36:OddRow"
         _StyleDefs(116) =   ":id=36,.parent=29"
         _StyleDefs(117) =   "Named:id=103:RecordSelector"
         _StyleDefs(118) =   ":id=103,.parent=30"
         _StyleDefs(119) =   "Named:id=106:FilterBar"
         _StyleDefs(120) =   ":id=106,.parent=29"
      End
   End
End
Attribute VB_Name = "frmDrillingData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 15
Option Explicit
Private Const FORM_MIN_WIDTH = 12510 '10995
Private Const FORM_MIN_HEIGHT = 8205
Private rsData As ADODB.Recordset
Private DataChanged As Boolean
Private mvarHoleID As String
Private mvarWellID As String
Private cu As PDSIUOM.UOM
Private mvarMode As Integer
Private aFieldDataNames() As Variant
Private aFieldTextNames() As Variant

Private dblGapX As Double
Private dblGapY As Double

Public InitialRecID As String
Private xDrillingData As XArrayDBObject.XArrayDB

Private Sub cmdClose_Click()
    On Error GoTo err_handler
'    doBatchUpdate
    Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click"
  Resume exit_sub

    
End Sub

Private Sub cmdDeleteAll_Click()
Dim sSql As String

   On Error GoTo err_handler
   
   If MsgBox("Are you Absolutely certain you want to " & vbCrLf _
      & "DELETE ALL Drilling Data?", vbYesNo + vbQuestion, "Delete Drilling Data") = vbYes Then
      If MsgBox("Do you REALLY want to do this?", vbYesNo + vbQuestion, "Delete Drilling Data!!!!") = vbYes Then
        
         Screen.MousePointer = vbHourglass

         RWEB_Open
         sSql = "DELETE FROM tblMLData WHERE HoleID=" & SqlChar(Current.Well.HoleID)
         cnRweb.Execute sSql
         RWEB_Close

         'Reload
         GetDrillingData
      
      End If
   End If
exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub

Private Sub Form_Activate()
HandleEmptyGrid
End Sub

Private Sub Form_Load()
Dim sSql As String
Dim sCap As String
Dim rs As ADODB.Recordset
Dim i As Integer
       
   On Error GoTo err_handler
   FontFormControls Me
   
   Me.Icon = mdiGeois.Icon
   
   dblGapX = (Screen.TwipsPerPixelX * 8)
   dblGapY = (Screen.TwipsPerPixelY * 8)
   
   Me.Width = mdiGeois.Width * 0.9
   Me.Height = mdiGeois.Height * 0.9
   
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
   
   DataChanged = False
   Screen.MousePointer = vbHourglass
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   'Setup array of field names for the numerica data types
   aFieldDataNames = Array("DepthMD", "ROP", "Torque", "WOB", "MWIn", "MWOut", "TempIn", _
                           "TempOut", "Dxc", "RPM", "SPP", "FlowRate", "RotatingHrs", "DrillHrs", _
                           "Bitm", "BitRevs", "PVT")
   
   'Setup array of field names for the string data types
   'Conversion of Grid Depth to user units
   tdbgDrillingData.Columns(0).Caption = "Depth MDRT" & vbCr & "(" & cu.Label("tblMLData", "DepthMD") & ")"
   tdbgDrillingData.Columns(1).Caption = "ROP" & vbCr & "(" & cu.Label("tblMLData", "ROP") & ")"
   tdbgDrillingData.Columns(2).Caption = "Torque" & vbCr & "(" & cu.Label("tblMLData", "Torque") & ")"
   tdbgDrillingData.Columns(3).Caption = "WOB" & vbCr & "(" & cu.Label("tblMLData", "WOB") & ")"
   tdbgDrillingData.Columns(4).Caption = "MW In" & vbCr & "(" & cu.Label("tblMLData", "MWIn") & ")"
   tdbgDrillingData.Columns(5).Caption = "MW Out" & vbCr & "(" & cu.Label("tblMLData", "MWOut") & ")"
   tdbgDrillingData.Columns(6).Caption = "Temp In" & vbCr & "(" & cu.Label("tblMLData", "TempIn") & ")"
   tdbgDrillingData.Columns(7).Caption = "Temp Out" & vbCr & "(" & cu.Label("tblMLData", "TempOut") & ")"
   tdbgDrillingData.Columns(8).Caption = "Dxc" & vbCr & "(" & cu.Label("tblMLData", "Dxc") & ")"
   tdbgDrillingData.Columns(9).Caption = "RPM" & vbCr & "(" & cu.Label("tblMLData", "RPM") & ")"
   tdbgDrillingData.Columns(10).Caption = "SPP" & vbCr & "(" & cu.Label("tblMLData", "SPP") & ")"
   tdbgDrillingData.Columns(11).Caption = "Flow Rate" & vbCr & "(" & cu.Label("tblMLData", "FlowRate") & ")"
   tdbgDrillingData.Columns(12).Caption = "Rotating Hrs" & vbCr & "(" & cu.Label("tblMLData", "RotatingHrs") & ")"
   tdbgDrillingData.Columns(13).Caption = "Drill Hrs" & vbCr & "(" & cu.Label("tblMLData", "DrillHrs") & ")"
   tdbgDrillingData.Columns(14).Caption = "Bit Dist." & vbCr & "(" & cu.Label("tblMLData", "Bitm") & ")"
   tdbgDrillingData.Columns(15).Caption = "Bit Revs" & vbCr & "(" & cu.Label("tblMLData", "BitRevs") & ")"
   tdbgDrillingData.Columns(16).Caption = "PVT" & vbCr & "(" & cu.Label("tblMLData", "PVT") & ")"
   
   GetDrillingData
    
   cmdDeleteAll.Enabled = bWriteOK
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
    
exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
End Sub


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
    
'    sSQL = "SELECT BitRun_ID, BitRunNo, BitSize, " & _
'            "DateIn, DateOut, BitName, BitMaker, " & _
'            "BitCode, BitType, DepthIn, DepthOut, " & _
'            "No_Jets, Min_ROP, Max_ROP, Avg_ROP, " & _
'            "Min_WOB, Max_WOB, Avg_WOB, Min_Torq, " & _
'            "Max_Torq, Avg_Torq,  Min_FlowRate, Max_FlowRate, " & _
'            "Avg_FlowRate, Min_SPP, Max_SPP , Avg_SPP, " & _
'            "IADC_BitGrade, Comments " & _
'            "FROM (BitRunData INNER JOIN tblSideTrack ON BitRunData.Hole_ID = tblSideTrack.HoleID) " & _
'            "WHERE (BitRunData.Hole_ID = " & SqlChar(HoleId) & ") " & _
'            "ORDER BY BitRunData.BitRunNo"
            
            
    sSql = "SELECT tblMLData.HoleID, tblMLData.DepthMD, tblMLData.ROP, tblMLData.Torque, " & _
            "tblMLData.WOB, tblMLData.MWin, tblMLData.MWOut, tblMLData.TempIn, " & _
            "tblMLData.TempOut, tblMLData.Dxc, tblMLData.RPM, tblMLData.SPP, tblMLData.FlowRate, " & _
            "tblMLData.RotatingHrs, tblMLData.DrillHrs, tblMLData.Bitm, tblMLData.BitRevs , tblMLData.PVT " & _
            "FROM  (tblMLData INNER JOIN tblSideTrack ON tblMLData.HoleID = tblSideTrack.HoleID) " & _
            "WHERE (tblMLData.HoleID = " & SqlChar(Current.Well.HoleID) & ") " & _
            "ORDER BY tblMLData.DepthMD"
    
    tdbgDrillingData.HoldFields
    tdbgDrillingData.ClearFields
    
    Set rsData = New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsData.ActiveConnection = Nothing
    RWEB_Close

    MaxRow = rsData.RecordCount
    MaxCol = 17
    tdbgDrillingData.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rsData.MoveFirst
            rsData.Find "MLDAuto = " & SqlChar(RecordId)
            If rsData.EOF Then rsData.MoveLast

        Else
            rsData.MoveLast
        End If
        tdbgDrillingData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If

End Sub


Private Sub Form_Resize()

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


   cmdClose.Left = Me.ScaleWidth - cmdClose.Width - dblGapX
   cmdClose.Top = Me.ScaleHeight - cmdClose.Height - dblGapY
   
   cmdDeleteAll.Left = dblGapX
   cmdDeleteAll.Top = cmdClose.Top
   
   Frame1.Top = dblGapY
   Frame1.Left = dblGapX
   Frame1.Width = Me.ScaleWidth - (dblGapX * 2)
   Frame1.Height = cmdClose.Top - (dblGapY * 2)
   'Frame1.Left = (Screen.TwipsPerPixelX * 8)
   
   tdbgDrillingData.Left = dblGapX
   tdbgDrillingData.Top = (dblGapY * 2)
   tdbgDrillingData.Width = Frame1.Width - (dblGapX * 2)
   tdbgDrillingData.Height = Frame1.Height - (dblGapY * 3)

End Sub

Private Sub Form_Terminate()
    Set cu = Nothing
    Set xDrillingData = Nothing
    Set rsData = Nothing
End Sub


Private Sub Form_Unload(Cancel As Integer)
    Unhook
End Sub

Private Sub tdbgDrillingData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(tdbgDrillingData.GetBookmark(0), 0)
    
'    If rpos >= abs_Start Then
'        rsData.AbsolutePosition = rpos
'
'        If mvarSourceKeyId <> "" Then
'            If rsData.Fields("LLSourceID") <> mvarSourceKeyId Then
'                SetupButtons C_MODE_VIEW
'            Else
'                SetupButtons C_MODE_EDIT
'            End If
'        Else
'            If rsData.Fields("LLHoleID") <> mvarHoleID Then
'                SetupButtons C_MODE_VIEW
'            Else
'                SetupButtons C_MODE_EDIT
'            End If
'        End If
'    End If
    
exit_sub:
      Exit Sub
      
err_handler:
      LogError Err.Number, Err.Description, Me.Name & ".tdbgDrillingData_RowColChange"
      Resume exit_sub

End Sub

Private Sub tdbgDrillingData_SelChange(Cancel As Integer)
      Dim rpos As Long
    
      On Error GoTo err_handler
      
      rpos = IndexFromBookmark(tdbgDrillingData.GetBookmark(0), 0)
      
      If rpos >= abs_Start Then rsData.AbsolutePosition = rpos
        
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgDrillingData_SelChange"
    Resume exit_sub
End Sub

Private Sub HandleEmptyGrid()
On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
    ' Force an addnew if no records present
     
    Dim i As Integer
    
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rsData.RecordCount = 0) Then
'        If bWriteOK Then
'            If (MsgBox("There is no Drilling data to display.", vbOKOnly, "No Drilling Data") = vbOK) Then
'                cmdClose.SetFocus
'                SendKeys "~"
'            Else
'                'Unload Me
'                cmdClose.SetFocus
'                SendKeys "~"
'            End If
'        Else
        MsgBox "There is no drilling data loaded.", vbOKOnly
        cmdClose.SetFocus
        SendKeys "~"
'        End If
    End If
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub

End Sub



Private Sub GetDrillingData()
    Dim sSql As String
    Dim iLoop As Long
    Dim X As Variant
    Dim fld As ADODB.Field
    Dim lCol As Long
    Dim sFld As String
    Dim sFmt As String
    
    On Error GoTo err_handler
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
    
    sSql = "SELECT tblMLData.HoleID, tblMLData.DepthMD, tblMLData.ROP, tblMLData.Torque, " & _
         " tblMLData.WOB, tblMLData.MWin, tblMLData.MWOut, tblMLData.TempIn, " & _
         " tblMLData.TempOut, tblMLData.Dxc, tblMLData.RPM, tblMLData.SPP, tblMLData.FlowRate, " & _
         " tblMLData.RotatingHrs, tblMLData.DrillHrs, tblMLData.Bitm, tblMLData.BitRevs , tblMLData.PVT " & _
         " FROM  (tblMLData INNER JOIN tblSideTrack ON tblMLData.HoleID = tblSideTrack.HoleID) " & _
         " WHERE (tblMLData.HoleID = " & SqlChar(Current.Well.HoleID) & ") " & _
         " ORDER BY tblMLData.DepthMD"
    
    
   Set rsData = New ADODB.Recordset
   rsData.CursorLocation = adUseClient
   rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rsData.ActiveConnection = Nothing
   RWEB_Close
   
   'First Read in the Data from the Recordset into the XArrayDB
   MaxRow = rsData.RecordCount
   MaxCol = 17
        
   Set xDrillingData = New XArrayDB
    
   If MaxRow > 0 Then
      rsData.MoveFirst
      xDrillingData.ReDim 0, MaxRow - 1, 0, MaxCol
      For iLoop = 1 To MaxRow
         xDrillingData.value(iLoop - 1, 0) = rsData.fields("DepthMD").value
         xDrillingData.value(iLoop - 1, 1) = rsData.fields("ROP").value
         xDrillingData.value(iLoop - 1, 2) = rsData.fields("Torque").value
         xDrillingData.value(iLoop - 1, 3) = rsData.fields("WOB").value
         xDrillingData.value(iLoop - 1, 4) = rsData.fields("MWIn").value
         xDrillingData.value(iLoop - 1, 5) = rsData.fields("MWOut").value
         xDrillingData.value(iLoop - 1, 6) = rsData.fields("TempIn").value
         xDrillingData.value(iLoop - 1, 7) = rsData.fields("TempOut").value
         xDrillingData.value(iLoop - 1, 8) = rsData.fields("Dxc").value
         xDrillingData.value(iLoop - 1, 9) = rsData.fields("RPM").value
         xDrillingData.value(iLoop - 1, 10) = rsData.fields("SPP").value
         xDrillingData.value(iLoop - 1, 11) = rsData.fields("FlowRate").value
         xDrillingData.value(iLoop - 1, 12) = rsData.fields("RotatingHrs").value
         xDrillingData.value(iLoop - 1, 13) = rsData.fields("DrillHrs").value
         xDrillingData.value(iLoop - 1, 14) = rsData.fields("Bitm").value
         xDrillingData.value(iLoop - 1, 15) = rsData.fields("BitRevs").value
         xDrillingData.value(iLoop - 1, 16) = rsData.fields("PVT").value
         rsData.MoveNext
      Next
        
      'Now Convert the XArrayDB Data to the required output Unit.
      For lCol = 0 To MaxCol - 1
         sFmt = "0.0"
         sFld = ""
         Select Case lCol
            Case 0
               sFld = "DepthMD"
            Case 1
               sFld = "ROP"
            Case 2
               sFld = "Torque"
               sFmt = "0"
            Case 3
               sFld = "WOB"
               sFmt = "0"
            Case 4
               sFld = "MWIn"
               sFmt = "0.00"
            Case 5
               sFld = "MWOut"
               sFmt = "0.00"
            Case 6
               sFld = "TempIn"
            Case 7
               sFld = "TempOut"
            Case 8
               sFld = "Dxc"
               sFmt = "0.0"
            Case 9
               sFld = "RPM"
               sFmt = "0"
            Case 10
               sFld = "SPP"
               sFmt = "0"
            Case 11
               sFld = "FlowRate"
               sFmt = "0"
            Case 12
               sFld = "RotatingHrs"
            Case 13
               sFld = "DrillHrs"
            Case 14
               sFld = "Bitm"
            Case 15
               sFld = "BitRevs"
               sFmt = "0"
            Case 16
               sFld = "PVT"
         End Select
            
         If sFld <> "" Then
            For iLoop = 0 To MaxRow - 1
               xDrillingData.value(iLoop, lCol) = Format(cu.getX("tblMLData", sFld, xDrillingData.value(iLoop, lCol)), sFmt)
            Next
         End If
      Next
   End If
    
   tdbgDrillingData.Array = xDrillingData
   tdbgDrillingData.ReBind
   
    
    
'    If MaxRow > 0 Then
'        If RecordId <> "" Then
'            rsData.MoveFirst
'            rsData.Find "MLDAuto = " & SqlChar(RecordId)
'            If rsData.EOF Then rsData.MoveLast
'
'        Else
'            rsData.MoveLast
'        End If
'        tdbgDrillingData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
'    End If
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetDrillingData"
   Resume exit_sub
End Sub
