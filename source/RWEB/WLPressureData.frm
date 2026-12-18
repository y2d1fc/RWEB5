VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGR~1.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWLPressureData 
   Caption         =   "Pressure Data Entry"
   ClientHeight    =   8430
   ClientLeft      =   885
   ClientTop       =   870
   ClientWidth     =   12120
   HelpContextID   =   74
   Icon            =   "WLPressureData.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   8430
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin TrueDBGrid80.TDBDropDown TDBDDFormations 
      Height          =   2535
      Left            =   630
      TabIndex        =   8
      Top             =   2520
      Visible         =   0   'False
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   4471
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "FTAuto"
      Columns(0).DataField=   "FTAuto"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation Name"
      Columns(1).DataField=   "Formation_Name"
      Columns(1).DataWidth=   255
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "UserSetId"
      Columns(2).DataField=   "UserSetId"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "User Set"
      Columns(3).DataField=   "UserSet"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Actual MD (x)"
      Columns(4).DataField=   "Actual Prognosis MD"
      Columns(4).DataWidth=   23
      Columns(4).NumberFormat=   "0.0"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Actual TVD (x)"
      Columns(5).DataField=   "Actual Prognosis TVD"
      Columns(5).DataWidth=   23
      Columns(5).NumberFormat=   "0.0"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Picks Based On"
      Columns(6).DataField=   "Picks Based On"
      Columns(6).DataWidth=   255
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Comments"
      Columns(7).DataField=   "Comments"
      Columns(7).DataWidth=   65535
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   688
      Splits(0).DividerColor=   14215660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=131585"
      Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=3069"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2990"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=139776"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=131585"
      Splits(0)._ColumnProps(20)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2566"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2487"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=131585"
      Splits(0)._ColumnProps(27)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(28)=   "Column(4).Width=2566"
      Splits(0)._ColumnProps(29)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._WidthInPix=2487"
      Splits(0)._ColumnProps(31)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._ColStyle=513"
      Splits(0)._ColumnProps(33)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(34)=   "Column(4)._AlignLeft=0"
      Splits(0)._ColumnProps(35)=   "Column(5).Width=2646"
      Splits(0)._ColumnProps(36)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(37)=   "Column(5)._WidthInPix=2566"
      Splits(0)._ColumnProps(38)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._ColStyle=131585"
      Splits(0)._ColumnProps(40)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(41)=   "Column(5)._AlignLeft=0"
      Splits(0)._ColumnProps(42)=   "Column(6).Width=2408"
      Splits(0)._ColumnProps(43)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(6)._WidthInPix=2328"
      Splits(0)._ColumnProps(45)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(46)=   "Column(6)._ColStyle=131585"
      Splits(0)._ColumnProps(47)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(48)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(49)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(50)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(51)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(52)=   "Column(7)._ColStyle=131585"
      Splits(0)._ColumnProps(53)=   "Column(7).Order=8"
      Splits.Count    =   1
      AllowRowSizing  =   0   'False
      Appearance      =   0
      BorderStyle     =   1
      ColumnHeaders   =   -1  'True
      DataMode        =   4
      DefColWidth     =   0
      Enabled         =   -1  'True
      HeadLines       =   1
      RowDividerStyle =   2
      LayoutName      =   ""
      LayoutFileName  =   ""
      LayoutURL       =   ""
      EmptyRows       =   0   'False
      ListField       =   ""
      DataField       =   "FTAuto"
      IntegralHeight  =   0   'False
      FetchRowStyle   =   0   'False
      AlternatingRowStyle=   0   'False
      ColumnFooters   =   0   'False
      FootLines       =   1
      DeadAreaBackColor=   -2147483633
      ValueTranslate  =   0   'False
      RowDividerColor =   14215660
      RowSubDividerColor=   14215660
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.locked=0"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=101,.parent=2,.namedParent=103"
      _StyleDefs(17)  =   "FilterBarStyle:id=104,.parent=1,.namedParent=106"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=102,.parent=101"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=105,.parent=104"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=80,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=77,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=78,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=79,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=52,.parent=11,.alignment=0,.locked=-1"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=49,.parent=12,.alignment=2"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=50,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=51,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=100,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=97,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=98,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=99,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=96,.parent=11"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=93,.parent=12"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=94,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=95,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=64,.parent=11,.alignment=2,.locked=0"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=61,.parent=12,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=62,.parent=13,.alignment=3"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=63,.parent=15"
      _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=68,.parent=11"
      _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=65,.parent=12"
      _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=66,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=67,.parent=15"
      _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=72,.parent=11"
      _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=69,.parent=12"
      _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=70,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=71,.parent=15"
      _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=76,.parent=11"
      _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=73,.parent=12"
      _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=74,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=75,.parent=15"
      _StyleDefs(62)  =   "Named:id=29:Normal"
      _StyleDefs(63)  =   ":id=29,.parent=0,.alignment=2,.locked=0"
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
      _StyleDefs(79)  =   "Named:id=103:RecordSelector"
      _StyleDefs(80)  =   ":id=103,.parent=30"
      _StyleDefs(81)  =   "Named:id=106:FilterBar"
      _StyleDefs(82)  =   ":id=106,.parent=29"
   End
   Begin PDSIGraphing.PDSIGraph graPrint 
      Height          =   1245
      Index           =   0
      Left            =   10050
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   7140
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   2196
   End
   Begin MSComctlLib.ImageList imgTool 
      Left            =   2490
      Top             =   540
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   32
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":000C
            Key             =   "imgZoomIn"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":011E
            Key             =   "imgPrint"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0230
            Key             =   "imgCurve"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0342
            Key             =   "imgGradient"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0454
            Key             =   "imgZoomOut"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0566
            Key             =   "imgOpsDiary"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0678
            Key             =   "imgNew"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":078A
            Key             =   "imgOpen"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":089C
            Key             =   "imgProperties"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":09AE
            Key             =   "imgSave"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0AC0
            Key             =   "imgRegression"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0BD2
            Key             =   "imgSelect"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":0F24
            Key             =   "imgGroup"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1036
            Key             =   "imgClearGroup"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1148
            Key             =   "imgSelectSeries"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":125A
            Key             =   "imgSample"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":136C
            Key             =   "imgGrid"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":147E
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1590
            Key             =   "imgText"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":16A2
            Key             =   "imgHorizontal"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":17B4
            Key             =   "imgQuest"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":18C6
            Key             =   "imgDelete"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":19D8
            Key             =   "imgDelete2"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1AEA
            Key             =   "imgDiscuss"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1BFC
            Key             =   "imgOpenBook"
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1D0E
            Key             =   "imgLaptop"
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1E20
            Key             =   "imgPaste"
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":1F32
            Key             =   "imgEdit"
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":2044
            Key             =   "imgBrowse"
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":2156
            Key             =   "imgCopy"
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":2268
            Key             =   "imgHideEmptyColumns"
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WLPressureData.frx":51EE
            Key             =   "imgExportExcel"
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog dlgLASSelect 
      Left            =   11820
      Top             =   3900
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox picSplitter 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000C&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   165
      Left            =   8910
      ScaleHeight     =   165
      ScaleWidth      =   1485
      TabIndex        =   13
      Top             =   5730
      Width           =   1485
   End
   Begin VB.PictureBox picGraph 
      BorderStyle     =   0  'None
      Height          =   1935
      Left            =   90
      ScaleHeight     =   1935
      ScaleWidth      =   10545
      TabIndex        =   10
      Top             =   6270
      Width           =   10545
      Begin VB.PictureBox picGraphSplitter 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000C&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1665
         Left            =   3510
         ScaleHeight     =   1665
         ScaleWidth      =   195
         TabIndex        =   14
         Top             =   150
         Width           =   195
      End
      Begin PDSIGraphing.PDSIGraph graGamma 
         Height          =   1755
         Left            =   300
         TabIndex        =   11
         Top             =   60
         Visible         =   0   'False
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   3096
      End
      Begin PDSIGraphing.PDSIGraph graPressure 
         Height          =   1725
         Left            =   3840
         TabIndex        =   12
         Top             =   120
         Width           =   6585
         _ExtentX        =   11615
         _ExtentY        =   3043
      End
      Begin VB.Image imgGraphSplitter 
         Height          =   1785
         Left            =   3480
         MousePointer    =   9  'Size W E
         Top             =   90
         Width           =   255
      End
   End
   Begin MSComctlLib.Toolbar tbrWireline 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   12120
      _ExtentX        =   21378
      _ExtentY        =   741
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Appearance      =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   40
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnNewView"
            Object.ToolTipText     =   "Clear View"
            Object.Tag             =   "Clear"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnOpenView"
            Object.ToolTipText     =   "Open View"
            Object.Tag             =   "Open"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnSaveView"
            Object.ToolTipText     =   "Save View"
            Object.Tag             =   "Save"
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   2
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnmSave"
                  Text            =   "Save"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "btnmSaveAs"
                  Text            =   "Save As..."
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDelete"
            Object.ToolTipText     =   "View Deletion"
            Object.Tag             =   "Delete"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnViewProperties"
            Object.ToolTipText     =   "View Properties"
            Object.Tag             =   "Prop"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Gamma"
            Object.ToolTipText     =   "Load Gamma Ray Data"
            Object.Tag             =   "Gamma"
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   2
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "GammaLoad"
                  Text            =   "Load"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "GammaDisplay"
                  Text            =   "Display"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "ZoomIn"
            Object.ToolTipText     =   "Select Zoom In Tool"
            Object.Tag             =   "Zoom"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "UnZoom"
            Object.ToolTipText     =   "Restore Plot"
            Object.Tag             =   "UnZoom"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Gradient"
            Object.ToolTipText     =   "Select Gradient Tool"
            Object.Tag             =   "Gradient"
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "GradientData"
                  Text            =   "Gradient Data"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Graph"
            Object.ToolTipText     =   "View Graph"
            Object.Tag             =   "Graph"
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Sampling"
            Object.ToolTipText     =   "Sampling"
            Object.Tag             =   "Sampling"
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "GridSetup"
            Object.ToolTipText     =   "Grid Setup"
            Object.Tag             =   "Setup"
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "HideEmptyColumns"
            Object.ToolTipText     =   "Hide empty columns"
            Object.Tag             =   "HideCol"
            Style           =   1
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Export"
            Object.ToolTipText     =   "Export"
            Object.Tag             =   "Export"
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button21 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            Object.Tag             =   "Print"
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   4
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "PrintDataOnly"
                  Text            =   "Data Only"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "PrintChartOnly"
                  Text            =   "Chart Only"
               EndProperty
               BeginProperty ButtonMenu3 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "PrintSample"
                  Text            =   "Sampling Report Summary"
               EndProperty
               BeginProperty ButtonMenu4 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "PrintSampleDetailed"
                  Text            =   "Sampling Report Detailed"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button22 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button23 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "WellSelect"
            Object.ToolTipText     =   "Well Selection"
            Object.Tag             =   "Select"
         EndProperty
         BeginProperty Button24 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnGroup"
            Object.ToolTipText     =   "Group Points. Use <Ctrl> to add to selection."
            Object.Tag             =   "Group"
            Style           =   1
         EndProperty
         BeginProperty Button25 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnClearGroup"
            Object.ToolTipText     =   "Clear Entire Selection"
            Object.Tag             =   "UnGroup"
         EndProperty
         BeginProperty Button26 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnSeriesSelect"
            Object.ToolTipText     =   "Select/Unselect Series. Use <Alt> to remove."
            Object.Tag             =   "SelSer"
            Style           =   1
         EndProperty
         BeginProperty Button27 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPointSelect"
            Object.ToolTipText     =   "Select/Unselect Point"
            Object.Tag             =   "SelPnt"
            Style           =   1
         EndProperty
         BeginProperty Button28 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Regression"
            Object.ToolTipText     =   "Regression through selection points"
            Object.Tag             =   "Linear"
         EndProperty
         BeginProperty Button29 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnTextObj"
            Object.ToolTipText     =   "Add Text Object"
            Object.Tag             =   "Text"
         EndProperty
         BeginProperty Button30 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnHorizontal"
            Object.ToolTipText     =   "Add Horizontal Line"
            Object.Tag             =   "Horiz"
         EndProperty
         BeginProperty Button31 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button32 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDataView"
            Object.ToolTipText     =   "Data Viewer"
            Object.Tag             =   "DatVw"
         EndProperty
         BeginProperty Button33 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "OpsDiary"
            Object.ToolTipText     =   "Operations Diary"
            Object.Tag             =   "Ops Diary"
         EndProperty
         BeginProperty Button34 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDiscuss"
            Object.ToolTipText     =   "Discussions"
            Object.Tag             =   "Disc"
         EndProperty
         BeginProperty Button35 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnSync"
            Object.ToolTipText     =   "Synchronize with Head Office"
            Object.Tag             =   "Sync"
         EndProperty
         BeginProperty Button36 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button37 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnCopy"
            Object.ToolTipText     =   "Copy Pressure Data to Clipboard"
         EndProperty
         BeginProperty Button38 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPaste"
            Object.ToolTipText     =   "Paste"
            Object.Tag             =   "Paste"
         EndProperty
         BeginProperty Button39 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button40 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnExportGridExcel"
            Object.ToolTipText     =   "Export Grid to Excel"
            Object.Tag             =   "ExportGridExcel"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.CommandButton btnOkX 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10200
      TabIndex        =   3
      Top             =   5250
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame2 
      Caption         =   "Pressure Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4995
      Left            =   60
      TabIndex        =   0
      Top             =   780
      Width           =   11205
      Begin MSComCtl2.DTPicker dtpDateTime 
         Height          =   315
         Left            =   0
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   4170
         Visible         =   0   'False
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         DateIsNull      =   -1  'True
         Format          =   67305475
         CurrentDate     =   37505
      End
      Begin VB.PictureBox picFrame2 
         Height          =   345
         Left            =   60
         ScaleHeight     =   285
         ScaleWidth      =   10965
         TabIndex        =   15
         Top             =   150
         Width           =   11025
         Begin VB.Frame fraLegend 
            Caption         =   "Legend"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   9150
            TabIndex        =   23
            Top             =   -90
            Width           =   3015
            Begin VB.Label lblOilPoint 
               AutoSize        =   -1  'True
               Caption         =   "Oil"
               ForeColor       =   &H00008000&
               Height          =   195
               Left            =   60
               TabIndex        =   27
               Top             =   150
               Width           =   180
            End
            Begin VB.Label lblGasPoint 
               AutoSize        =   -1  'True
               Caption         =   "Gas"
               ForeColor       =   &H000000FF&
               Height          =   195
               Left            =   360
               TabIndex        =   28
               Top             =   150
               Width           =   285
            End
            Begin VB.Label lblWaterPoint 
               AutoSize        =   -1  'True
               Caption         =   "Water"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   690
               TabIndex        =   29
               Top             =   150
               Width           =   435
            End
            Begin VB.Label lblNormalPoint 
               AutoSize        =   -1  'True
               Caption         =   "Normal"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1710
               TabIndex        =   26
               Top             =   150
               Width           =   495
            End
            Begin VB.Label lblSamplePoint 
               AutoSize        =   -1  'True
               BackColor       =   &H0080C0FF&
               Caption         =   "Sample"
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
               Height          =   195
               Left            =   2280
               TabIndex        =   25
               Top             =   150
               Width           =   630
            End
            Begin VB.Label lblOutlierPoint 
               AutoSize        =   -1  'True
               Caption         =   "Outlier"
               ForeColor       =   &H00004080&
               Height          =   195
               Left            =   1200
               TabIndex        =   24
               Top             =   150
               Width           =   450
            End
         End
         Begin VB.CommandButton cmdRefresh 
            Caption         =   "Refresh"
            Height          =   285
            Left            =   8310
            TabIndex        =   19
            Top             =   0
            Width           =   825
         End
         Begin VB.ComboBox cboSortOrder 
            Height          =   315
            Left            =   5610
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   0
            Width           =   2505
         End
         Begin VB.Label lblSort 
            Caption         =   "Sort Order:"
            Height          =   195
            Left            =   4740
            TabIndex        =   17
            Top             =   120
            Width           =   1035
         End
         Begin VB.Label lblPressureTest 
            BackStyle       =   0  'Transparent
            Caption         =   "Pressure Data"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   16
            Top             =   30
            Width           =   4365
         End
      End
      Begin TrueDBGrid80.TDBGrid dbgPressures 
         Height          =   4245
         Left            =   90
         TabIndex        =   7
         Top             =   600
         Width           =   9375
         _ExtentX        =   16536
         _ExtentY        =   7488
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Pretest Number"
         Columns(0).DataField=   "Pretest Number"
         Columns(0).DataWidth=   11
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Prog. Number"
         Columns(1).DataField=   "Programmed Number"
         Columns(1).DataWidth=   11
         Columns(1).ConvertEmptyCell=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Mini Pretest Number"
         Columns(2).DataField=   "Mini pretest Number"
         Columns(2).DataWidth=   255
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Pretest Depth  (x MD)"
         Columns(3).DataField=   "Pretest Depth MD"
         Columns(3).DataWidth=   23
         Columns(3).ConvertEmptyCell=   1
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Prog. Depth  (x MD)"
         Columns(4).DataField=   "Programmed Depth MD"
         Columns(4).DataWidth=   23
         Columns(4).ConvertEmptyCell=   1
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Pretest Depth (xTVDSS)"
         Columns(5).DataField=   "Pretest Depth TVDSS"
         Columns(5).DataWidth=   23
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Prog. Depth (xTVDSS)"
         Columns(6).DataField=   "Programmed depth TVDSS"
         Columns(6).DataWidth=   23
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   1
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Formation"
         Columns(7).DataField=   "FTAuto"
         Columns(7).DataWidth=   255
         Columns(7).DropDown=   "TDBDDFormations"
         Columns(7).DropDown.vt=   8
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Set Time"
         Columns(8).DataField=   "Set Time"
         Columns(8).DataWidth=   19
         Columns(8).ConvertEmptyCell=   1
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Hydrostatic Before (xa)"
         Columns(9).DataField=   "Hydrostatic before psia"
         Columns(9).DataWidth=   23
         Columns(9).ConvertEmptyCell=   1
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Hydrostatic Before (xg)"
         Columns(10).DataField=   "Hydrostatic Before psig"
         Columns(10).DataWidth=   23
         Columns(10).ConvertEmptyCell=   1
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Start Draw Down Time"
         Columns(11).DataField=   "Start DD Time"
         Columns(11).DataWidth=   19
         Columns(11).ConvertEmptyCell=   1
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Draw Down Volume (x)"
         Columns(12).DataField=   "Draw Down Volume"
         Columns(12).DataWidth=   255
         Columns(12).ConvertEmptyCell=   1
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Initial Flow Press (xa)"
         Columns(13).DataField=   "IFP psia"
         Columns(13).DataWidth=   23
         Columns(13).ConvertEmptyCell=   1
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Time Fill up"
         Columns(14).DataField=   "Time Fill up"
         Columns(14).DataWidth=   19
         Columns(14).ConvertEmptyCell=   1
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Final Flow Press (xa)"
         Columns(15).DataField=   "FFP psia"
         Columns(15).DataWidth=   23
         Columns(15).ConvertEmptyCell=   1
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Initial Shut In Press (xa)"
         Columns(16).DataField=   "ISIP psia"
         Columns(16).DataWidth=   23
         Columns(16).ConvertEmptyCell=   1
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "Start Shut in Time"
         Columns(17).DataField=   "Start Shut in Time"
         Columns(17).DataWidth=   19
         Columns(17).ConvertEmptyCell=   1
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Final Shut In Press. (xa)"
         Columns(18).DataField=   "FSIP psia"
         Columns(18).DataWidth=   23
         Columns(18).ConvertEmptyCell=   1
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "End Shut in Time"
         Columns(19).DataField=   "End Shut in Time"
         Columns(19).DataWidth=   19
         Columns(19).ConvertEmptyCell=   1
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(20)._VlistStyle=   0
         Columns(20)._MaxComboItems=   5
         Columns(20).Caption=   "Gauge Temp. (x)"
         Columns(20).DataField=   "Gauge Temperature"
         Columns(20).DataWidth=   23
         Columns(20).ConvertEmptyCell=   1
         Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(21)._VlistStyle=   0
         Columns(21)._MaxComboItems=   5
         Columns(21).Caption=   "Hydrostatic After (xa)"
         Columns(21).DataField=   "Hydrostatic After psia"
         Columns(21).DataWidth=   23
         Columns(21).ConvertEmptyCell=   1
         Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(22)._VlistStyle=   0
         Columns(22)._MaxComboItems=   5
         Columns(22).Caption=   "Hydrostatic After (xg)"
         Columns(22).DataField=   "Hydrostatic After psig"
         Columns(22).DataWidth=   23
         Columns(22).ConvertEmptyCell=   1
         Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(23)._VlistStyle=   0
         Columns(23)._MaxComboItems=   5
         Columns(23).Caption=   "Mobility (x)"
         Columns(23).DataField=   "Mobility"
         Columns(23).DataWidth=   23
         Columns(23).ConvertEmptyCell=   1
         Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(24)._VlistStyle=   0
         Columns(24)._MaxComboItems=   5
         Columns(24).Caption=   "Comments"
         Columns(24).DataField=   "Comments"
         Columns(24).DataWidth=   65535
         Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(25)._VlistStyle=   20
         Columns(25)._MaxComboItems=   5
         Columns(25).ValueItems(0)._DefaultItem=   0
         Columns(25).ValueItems(0).Value=   "0"
         Columns(25).ValueItems(0).Value.vt=   8
         Columns(25).ValueItems(0).DisplayValue=   "False"
         Columns(25).ValueItems(0).DisplayValue.vt=   8
         Columns(25).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(25).ValueItems(1)._DefaultItem=   0
         Columns(25).ValueItems(1).Value=   "1"
         Columns(25).ValueItems(1).Value.vt=   8
         Columns(25).ValueItems(1).DisplayValue=   "True"
         Columns(25).ValueItems(1).DisplayValue.vt=   8
         Columns(25).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(25).ValueItems.Count=   2
         Columns(25).Caption=   "Sample Taken"
         Columns(25).DataField=   "Sample Taken"
         Columns(25).DataWidth=   10
         Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(26)._VlistStyle=   20
         Columns(26)._MaxComboItems=   5
         Columns(26).ValueItems(0)._DefaultItem=   0
         Columns(26).ValueItems(0).Value=   "0"
         Columns(26).ValueItems(0).Value.vt=   8
         Columns(26).ValueItems(0).DisplayValue=   "False"
         Columns(26).ValueItems(0).DisplayValue.vt=   8
         Columns(26).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(26).ValueItems(1)._DefaultItem=   0
         Columns(26).ValueItems(1).Value=   "1"
         Columns(26).ValueItems(1).Value.vt=   8
         Columns(26).ValueItems(1).DisplayValue=   "True"
         Columns(26).ValueItems(1).DisplayValue.vt=   8
         Columns(26).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(26).ValueItems.Count=   2
         Columns(26).Caption=   "Gas Point"
         Columns(26).DataField=   "Gas Point"
         Columns(26).DataWidth=   10
         Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(27)._VlistStyle=   0
         Columns(27)._MaxComboItems=   5
         Columns(27).Caption=   "Gas Series"
         Columns(27).DataField=   "Gas_Series"
         Columns(27).DataWidth=   11
         Columns(27)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(28)._VlistStyle=   20
         Columns(28)._MaxComboItems=   5
         Columns(28).ValueItems(0)._DefaultItem=   0
         Columns(28).ValueItems(0).Value=   "0"
         Columns(28).ValueItems(0).Value.vt=   8
         Columns(28).ValueItems(0).DisplayValue=   "False"
         Columns(28).ValueItems(0).DisplayValue.vt=   8
         Columns(28).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(28).ValueItems(1)._DefaultItem=   0
         Columns(28).ValueItems(1).Value=   "1"
         Columns(28).ValueItems(1).Value.vt=   8
         Columns(28).ValueItems(1).DisplayValue=   "True"
         Columns(28).ValueItems(1).DisplayValue.vt=   8
         Columns(28).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(28).ValueItems.Count=   2
         Columns(28).Caption=   "Oil Point"
         Columns(28).DataField=   "Oil Point"
         Columns(28).DataWidth=   10
         Columns(28)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(29)._VlistStyle=   0
         Columns(29)._MaxComboItems=   5
         Columns(29).Caption=   "Oil Series"
         Columns(29).DataField=   "Oil_Series"
         Columns(29).DataWidth=   11
         Columns(29)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(30)._VlistStyle=   20
         Columns(30)._MaxComboItems=   5
         Columns(30).ValueItems(0)._DefaultItem=   0
         Columns(30).ValueItems(0).Value=   "0"
         Columns(30).ValueItems(0).Value.vt=   8
         Columns(30).ValueItems(0).DisplayValue=   "False"
         Columns(30).ValueItems(0).DisplayValue.vt=   8
         Columns(30).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(30).ValueItems(1)._DefaultItem=   0
         Columns(30).ValueItems(1).Value=   "1"
         Columns(30).ValueItems(1).Value.vt=   8
         Columns(30).ValueItems(1).DisplayValue=   "True"
         Columns(30).ValueItems(1).DisplayValue.vt=   8
         Columns(30).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(30).ValueItems.Count=   2
         Columns(30).Caption=   "Water Point"
         Columns(30).DataField=   "Water Point"
         Columns(30).DataWidth=   10
         Columns(30)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(31)._VlistStyle=   0
         Columns(31)._MaxComboItems=   5
         Columns(31).Caption=   "Water Series"
         Columns(31).DataField=   "Water_Series"
         Columns(31).DataWidth=   11
         Columns(31).NumberFormat=   "Yes/No"
         Columns(31)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(32)._VlistStyle=   20
         Columns(32)._MaxComboItems=   5
         Columns(32).ValueItems(0)._DefaultItem=   0
         Columns(32).ValueItems(0).Value=   "0"
         Columns(32).ValueItems(0).Value.vt=   8
         Columns(32).ValueItems(0).DisplayValue=   "False"
         Columns(32).ValueItems(0).DisplayValue.vt=   8
         Columns(32).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(32).ValueItems(1)._DefaultItem=   0
         Columns(32).ValueItems(1).Value=   "1"
         Columns(32).ValueItems(1).Value.vt=   8
         Columns(32).ValueItems(1).DisplayValue=   "True"
         Columns(32).ValueItems(1).DisplayValue.vt=   8
         Columns(32).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(32).ValueItems.Count=   2
         Columns(32).Caption=   "Outlier Point"
         Columns(32).DataField=   "Outlier Point"
         Columns(32).DataWidth=   10
         Columns(32)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(33)._VlistStyle=   0
         Columns(33)._MaxComboItems=   5
         Columns(33).Caption=   "Outlier Series"
         Columns(33).DataField=   "Outlier_Series"
         Columns(33).DataWidth=   11
         Columns(33)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(34)._VlistStyle=   0
         Columns(34)._MaxComboItems=   5
         Columns(34).Caption=   "Start Pumpout Time"
         Columns(34).DataField=   "Start Pumpout Time"
         Columns(34).DataWidth=   19
         Columns(34).ConvertEmptyCell=   1
         Columns(34)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(35)._VlistStyle=   0
         Columns(35)._MaxComboItems=   5
         Columns(35).Caption=   "End Pumpout Time"
         Columns(35).DataField=   "End Pumpout Time"
         Columns(35).DataWidth=   19
         Columns(35).ConvertEmptyCell=   1
         Columns(35)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(36)._VlistStyle=   0
         Columns(36)._MaxComboItems=   5
         Columns(36).Caption=   "Minimum Pressure (x)"
         Columns(36).DataField=   "Minimum Pressure psia"
         Columns(36).DataWidth=   23
         Columns(36).ConvertEmptyCell=   1
         Columns(36)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(37)._VlistStyle=   0
         Columns(37)._MaxComboItems=   5
         Columns(37).Caption=   "Volume Pumped (x)"
         Columns(37).DataField=   "Volume Pumped"
         Columns(37).DataWidth=   23
         Columns(37).ConvertEmptyCell=   1
         Columns(37)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(38)._VlistStyle=   0
         Columns(38)._MaxComboItems=   5
         Columns(38).Caption=   "OFA Colour"
         Columns(38).DataField=   "OFA Colour"
         Columns(38).DataWidth=   50
         Columns(38)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(39)._VlistStyle=   0
         Columns(39)._MaxComboItems=   5
         Columns(39).Caption=   "OFA Fluid Type"
         Columns(39).DataField=   "OFA Fluid Type"
         Columns(39).DataWidth=   50
         Columns(39)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(40)._VlistStyle=   0
         Columns(40)._MaxComboItems=   5
         Columns(40).Caption=   "Resistivity Initial (x)"
         Columns(40).DataField=   "Resistivity Initial"
         Columns(40).DataWidth=   23
         Columns(40).ConvertEmptyCell=   1
         Columns(40)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(41)._VlistStyle=   0
         Columns(41)._MaxComboItems=   5
         Columns(41).Caption=   "Resistivity End (x)"
         Columns(41).DataField=   "Resistivity End"
         Columns(41).DataWidth=   23
         Columns(41).ConvertEmptyCell=   1
         Columns(41)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(42)._VlistStyle=   4
         Columns(42)._MaxComboItems=   5
         Columns(42).Caption=   "Variable Throttle"
         Columns(42).DataField=   "Variable Throttle"
         Columns(42).DataWidth=   10
         Columns(42)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(43)._VlistStyle=   0
         Columns(43)._MaxComboItems=   5
         Columns(43).Caption=   "Throttle setting"
         Columns(43).DataField=   "Throttle setting"
         Columns(43).DataWidth=   23
         Columns(43)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(44)._VlistStyle=   0
         Columns(44)._MaxComboItems=   5
         Columns(44).Caption=   "Open To Chamber Time"
         Columns(44).DataField=   "Open To Chamber Time"
         Columns(44).DataWidth=   19
         Columns(44).ConvertEmptyCell=   1
         Columns(44)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(45)._VlistStyle=   0
         Columns(45)._MaxComboItems=   5
         Columns(45).Caption=   "Seal Chamber Time"
         Columns(45).DataField=   "Seal Chamber Time"
         Columns(45).DataWidth=   19
         Columns(45).ConvertEmptyCell=   1
         Columns(45)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(46)._VlistStyle=   1
         Columns(46)._MaxComboItems=   7
         Columns(46).ValueItems(0)._DefaultItem=   0
         Columns(46).ValueItems(0).Value=   "Valid"
         Columns(46).ValueItems(0).Value.vt=   8
         Columns(46).ValueItems(0).DisplayValue=   "Valid"
         Columns(46).ValueItems(0).DisplayValue.vt=   8
         Columns(46).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems(1)._DefaultItem=   0
         Columns(46).ValueItems(1).Value=   "Tight"
         Columns(46).ValueItems(1).Value.vt=   8
         Columns(46).ValueItems(1).DisplayValue=   "Tight"
         Columns(46).ValueItems(1).DisplayValue.vt=   8
         Columns(46).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems(2)._DefaultItem=   0
         Columns(46).ValueItems(2).Value=   "Dry"
         Columns(46).ValueItems(2).Value.vt=   8
         Columns(46).ValueItems(2).DisplayValue=   "Dry"
         Columns(46).ValueItems(2).DisplayValue.vt=   8
         Columns(46).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems(3)._DefaultItem=   0
         Columns(46).ValueItems(3).Value=   "Seal Failure"
         Columns(46).ValueItems(3).Value.vt=   8
         Columns(46).ValueItems(3).DisplayValue=   "Seal Failure"
         Columns(46).ValueItems(3).DisplayValue.vt=   8
         Columns(46).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems(4)._DefaultItem=   0
         Columns(46).ValueItems(4).Value=   "Aborted"
         Columns(46).ValueItems(4).Value.vt=   8
         Columns(46).ValueItems(4).DisplayValue=   "Aborted"
         Columns(46).ValueItems(4).DisplayValue.vt=   8
         Columns(46).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems(5)._DefaultItem=   0
         Columns(46).ValueItems(5).Value=   "Super Charged"
         Columns(46).ValueItems(5).Value.vt=   8
         Columns(46).ValueItems(5).DisplayValue=   "Supercharged"
         Columns(46).ValueItems(5).DisplayValue.vt=   8
         Columns(46).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems(6)._DefaultItem=   0
         Columns(46).ValueItems(6).Value=   "Unstable"
         Columns(46).ValueItems(6).Value.vt=   8
         Columns(46).ValueItems(6).DisplayValue=   "Unstable"
         Columns(46).ValueItems(6).DisplayValue.vt=   8
         Columns(46).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
         Columns(46).ValueItems.Count=   7
         Columns(46).Caption=   "Pretest Result"
         Columns(46).DataField=   ""
         Columns(46)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(47)._VlistStyle=   0
         Columns(47)._MaxComboItems=   5
         Columns(47).Caption=   "Well Deviation (x)"
         Columns(47).DataField=   "WellDeviation"
         Columns(47)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(48)._VlistStyle=   0
         Columns(48)._MaxComboItems=   5
         Columns(48).Caption=   "Pretest Rate 1 (x)"
         Columns(48).DataField=   "PretestRate1"
         Columns(48)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(49)._VlistStyle=   0
         Columns(49)._MaxComboItems=   5
         Columns(49).Caption=   "Pretest Volume 1 (x)"
         Columns(49).DataField=   "PretestVol1"
         Columns(49)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(50)._VlistStyle=   0
         Columns(50)._MaxComboItems=   5
         Columns(50).Caption=   "Pretest Duration 1 (x)"
         Columns(50).DataField=   "PretestDuration1"
         Columns(50)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(51)._VlistStyle=   0
         Columns(51)._MaxComboItems=   5
         Columns(51).Caption=   "Pretest Rate 2 (x)"
         Columns(51).DataField=   "PretestRate2"
         Columns(51)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(52)._VlistStyle=   0
         Columns(52)._MaxComboItems=   5
         Columns(52).Caption=   "Pretest Volume 2 (x)"
         Columns(52).DataField=   "PretestVol2"
         Columns(52)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(53)._VlistStyle=   0
         Columns(53)._MaxComboItems=   5
         Columns(53).Caption=   "Pretest Duration 2 (x)"
         Columns(53).DataField=   "PretestDuration2"
         Columns(53)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(54)._VlistStyle=   0
         Columns(54)._MaxComboItems=   5
         Columns(54).Caption=   "Annular Pressure Before (x)"
         Columns(54).DataField=   "AnnualPressureBefore"
         Columns(54)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(55)._VlistStyle=   0
         Columns(55)._MaxComboItems=   5
         Columns(55).Caption=   "Annular Pressure After (x)"
         Columns(55).DataField=   "AnnualPressureAfter"
         Columns(55)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(56)._VlistStyle=   0
         Columns(56)._MaxComboItems=   5
         Columns(56).Caption=   "Initial Draw Down Pressure (x)"
         Columns(56).DataField=   "InitialDrawDownPressure"
         Columns(56)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(57)._VlistStyle=   0
         Columns(57)._MaxComboItems=   5
         Columns(57).Caption=   "Repeat Draw Down Pressure 1 (x)"
         Columns(57).DataField=   "RepeatDrawDownPressure1"
         Columns(57)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(58)._VlistStyle=   0
         Columns(58)._MaxComboItems=   5
         Columns(58).Caption=   "Repeat Draw Down Pressure 2 (x)"
         Columns(58).DataField=   "RepeatDrawDownPressure2"
         Columns(58)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(59)._VlistStyle=   0
         Columns(59)._MaxComboItems=   5
         Columns(59).Caption=   "Total Test Time (x)"
         Columns(59).DataField=   "TotalTestTime"
         Columns(59)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(60)._VlistStyle=   0
         Columns(60)._MaxComboItems=   5
         Columns(60).Caption=   "Time Since Drilled (x)"
         Columns(60).DataField=   "TimeSinceDrilled"
         Columns(60)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(61)._VlistStyle=   0
         Columns(61)._MaxComboItems=   5
         Columns(61).Caption=   "Mud Weight (x)"
         Columns(61).DataField=   "MudWeight"
         Columns(61)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(62)._VlistStyle=   0
         Columns(62)._MaxComboItems=   5
         Columns(62).Caption=   "Final Temperature (x)"
         Columns(62).DataField=   "FinalTemperature"
         Columns(62)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(63)._VlistStyle=   0
         Columns(63)._MaxComboItems=   5
         Columns(63).Caption=   "6 Sec Slope (x)"
         Columns(63).DataField=   "SixSecSlope"
         Columns(63)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(64)._VlistStyle=   0
         Columns(64)._MaxComboItems=   5
         Columns(64).Caption=   "Probe Orientation (x)"
         Columns(64).DataField=   "ProbeOrientation"
         Columns(64)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(65)._VlistStyle=   0
         Columns(65)._MaxComboItems=   5
         Columns(65).Caption=   "Circulation Rate (x)"
         Columns(65).DataField=   "CirculationRate"
         Columns(65)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(66)._VlistStyle=   1
         Columns(66)._MaxComboItems=   2
         Columns(66).ValueItems(0)._DefaultItem=   0
         Columns(66).ValueItems(0).Value=   "On"
         Columns(66).ValueItems(0).Value.vt=   8
         Columns(66).ValueItems(0).DisplayValue=   "On"
         Columns(66).ValueItems(0).DisplayValue.vt=   8
         Columns(66).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(66).ValueItems(1)._DefaultItem=   0
         Columns(66).ValueItems(1).Value=   "Off"
         Columns(66).ValueItems(1).Value.vt=   8
         Columns(66).ValueItems(1).DisplayValue=   "Off"
         Columns(66).ValueItems(1).DisplayValue.vt=   8
         Columns(66).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(66).ValueItems.Count=   2
         Columns(66).Caption=   "Pump Status"
         Columns(66).DataField=   "PumpStatus"
         Columns(66)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(67)._VlistStyle=   0
         Columns(67)._MaxComboItems=   5
         Columns(67).Caption=   "Test Type"
         Columns(67).DataField=   "TestType"
         Columns(67)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(68)._VlistStyle=   0
         Columns(68)._MaxComboItems=   5
         Columns(68).Caption=   "Quality Bit Best Test"
         Columns(68).DataField=   "QualityBitBestTest"
         Columns(68)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(69)._VlistStyle=   0
         Columns(69)._MaxComboItems=   5
         Columns(69).Caption=   "Number Best Test"
         Columns(69).DataField=   "NumberBestTest"
         Columns(69)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(70)._VlistStyle=   0
         Columns(70)._MaxComboItems=   5
         Columns(70).Caption=   "Test Type Remark"
         Columns(70).DataField=   "TestTypeRemark"
         Columns(70)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(71)._VlistStyle=   0
         Columns(71)._MaxComboItems=   5
         Columns(71).Caption=   "Result Remark"
         Columns(71).DataField=   "ResultRemark"
         Columns(71)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(72)._VlistStyle=   0
         Columns(72)._MaxComboItems=   5
         Columns(72).Caption=   "Initial Formation EMW (x)"
         Columns(72).DataField=   "InitialFormationEMW"
         Columns(72)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(73)._VlistStyle=   0
         Columns(73)._MaxComboItems=   5
         Columns(73).Caption=   "Repeat Formation EMW 1 (x)"
         Columns(73).DataField=   "RepeatFormationEMW1"
         Columns(73)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(74)._VlistStyle=   0
         Columns(74)._MaxComboItems=   5
         Columns(74).Caption=   "Repeat Formation EMW 2 (x)"
         Columns(74).DataField=   "RepeatFormationEMW2"
         Columns(74)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(75)._VlistStyle=   0
         Columns(75)._MaxComboItems=   5
         Columns(75).Caption=   "Repeat Formation Pressure 1 (x)"
         Columns(75).DataField=   "RepeateFormationPressure1"
         Columns(75)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(76)._VlistStyle=   0
         Columns(76)._MaxComboItems=   5
         Columns(76).Caption=   "Repeat Formation Pressure 2 (x)"
         Columns(76).DataField=   "RepeateFormationPressure2"
         Columns(76)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(77)._VlistStyle=   0
         Columns(77)._MaxComboItems=   5
         Columns(77).DataField=   ""
         Columns(77)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   78
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).PartialRightColumn=   0   'False
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).AllowSizing=   -1  'True
         Splits(0).RecordSelectorWidth=   688
         Splits(0).ScrollBars=   3
         Splits(0).DividerColor=   14215660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=78"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1217"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1138"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=32"
         Splits(0)._ColumnProps(6)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1746"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1667"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=33"
         Splits(0)._ColumnProps(12)=   "Column(1)._AlignLeft=0"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1693"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1614"
         Splits(0)._ColumnProps(16)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(17)=   "Column(2).Order=34"
         Splits(0)._ColumnProps(18)=   "Column(3).Width=1244"
         Splits(0)._ColumnProps(19)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(3)._WidthInPix=1164"
         Splits(0)._ColumnProps(21)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(22)=   "Column(3).Order=35"
         Splits(0)._ColumnProps(23)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(24)=   "Column(4).Width=1244"
         Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=1164"
         Splits(0)._ColumnProps(27)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(28)=   "Column(4).Order=36"
         Splits(0)._ColumnProps(29)=   "Column(4)._AlignLeft=0"
         Splits(0)._ColumnProps(30)=   "Column(5).Width=1852"
         Splits(0)._ColumnProps(31)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(32)=   "Column(5)._WidthInPix=1773"
         Splits(0)._ColumnProps(33)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(34)=   "Column(5).Order=37"
         Splits(0)._ColumnProps(35)=   "Column(5)._AlignLeft=0"
         Splits(0)._ColumnProps(36)=   "Column(6).Width=1852"
         Splits(0)._ColumnProps(37)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(6)._WidthInPix=1773"
         Splits(0)._ColumnProps(39)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(40)=   "Column(6).Order=38"
         Splits(0)._ColumnProps(41)=   "Column(6)._AlignLeft=0"
         Splits(0)._ColumnProps(42)=   "Column(7).Width=3863"
         Splits(0)._ColumnProps(43)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(7)._WidthInPix=3784"
         Splits(0)._ColumnProps(45)=   "Column(7)._ColStyle=131584"
         Splits(0)._ColumnProps(46)=   "Column(7).Button=1"
         Splits(0)._ColumnProps(47)=   "Column(7).Order=39"
         Splits(0)._ColumnProps(48)=   "Column(8).Width=3519"
         Splits(0)._ColumnProps(49)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(8)._WidthInPix=3440"
         Splits(0)._ColumnProps(51)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(52)=   "Column(8).Order=40"
         Splits(0)._ColumnProps(53)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(54)=   "Column(9).Width=1773"
         Splits(0)._ColumnProps(55)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(9)._WidthInPix=1693"
         Splits(0)._ColumnProps(57)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(58)=   "Column(9).Order=41"
         Splits(0)._ColumnProps(59)=   "Column(9)._AlignLeft=0"
         Splits(0)._ColumnProps(60)=   "Column(10).Width=1720"
         Splits(0)._ColumnProps(61)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(62)=   "Column(10)._WidthInPix=1640"
         Splits(0)._ColumnProps(63)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(64)=   "Column(10).Order=42"
         Splits(0)._ColumnProps(65)=   "Column(10)._AlignLeft=0"
         Splits(0)._ColumnProps(66)=   "Column(11).Width=1640"
         Splits(0)._ColumnProps(67)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(11)._WidthInPix=1561"
         Splits(0)._ColumnProps(69)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(70)=   "Column(11).Order=43"
         Splits(0)._ColumnProps(71)=   "Column(11)._AlignLeft=0"
         Splits(0)._ColumnProps(72)=   "Column(12).Width=1588"
         Splits(0)._ColumnProps(73)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(74)=   "Column(12)._WidthInPix=1508"
         Splits(0)._ColumnProps(75)=   "Column(12)._ColStyle=131585"
         Splits(0)._ColumnProps(76)=   "Column(12).Order=44"
         Splits(0)._ColumnProps(77)=   "Column(13).Width=1535"
         Splits(0)._ColumnProps(78)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(79)=   "Column(13)._WidthInPix=1455"
         Splits(0)._ColumnProps(80)=   "Column(13)._ColStyle=131585"
         Splits(0)._ColumnProps(81)=   "Column(13).Order=46"
         Splits(0)._ColumnProps(82)=   "Column(13)._AlignLeft=0"
         Splits(0)._ColumnProps(83)=   "Column(14).Width=1455"
         Splits(0)._ColumnProps(84)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(85)=   "Column(14)._WidthInPix=1376"
         Splits(0)._ColumnProps(86)=   "Column(14)._ColStyle=131585"
         Splits(0)._ColumnProps(87)=   "Column(14).Order=47"
         Splits(0)._ColumnProps(88)=   "Column(14)._AlignLeft=0"
         Splits(0)._ColumnProps(89)=   "Column(15).Width=1561"
         Splits(0)._ColumnProps(90)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(91)=   "Column(15)._WidthInPix=1482"
         Splits(0)._ColumnProps(92)=   "Column(15)._ColStyle=131585"
         Splits(0)._ColumnProps(93)=   "Column(15).Order=48"
         Splits(0)._ColumnProps(94)=   "Column(15)._AlignLeft=0"
         Splits(0)._ColumnProps(95)=   "Column(16).Width=1588"
         Splits(0)._ColumnProps(96)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(97)=   "Column(16)._WidthInPix=1508"
         Splits(0)._ColumnProps(98)=   "Column(16)._ColStyle=131585"
         Splits(0)._ColumnProps(99)=   "Column(16).Order=45"
         Splits(0)._ColumnProps(100)=   "Column(16)._AlignLeft=0"
         Splits(0)._ColumnProps(101)=   "Column(17).Width=2196"
         Splits(0)._ColumnProps(102)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(103)=   "Column(17)._WidthInPix=2117"
         Splits(0)._ColumnProps(104)=   "Column(17)._ColStyle=131585"
         Splits(0)._ColumnProps(105)=   "Column(17).Order=49"
         Splits(0)._ColumnProps(106)=   "Column(17)._AlignLeft=0"
         Splits(0)._ColumnProps(107)=   "Column(18).Width=1667"
         Splits(0)._ColumnProps(108)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(109)=   "Column(18)._WidthInPix=1588"
         Splits(0)._ColumnProps(110)=   "Column(18)._ColStyle=131585"
         Splits(0)._ColumnProps(111)=   "Column(18).Order=50"
         Splits(0)._ColumnProps(112)=   "Column(18)._AlignLeft=0"
         Splits(0)._ColumnProps(113)=   "Column(19).Width=2064"
         Splits(0)._ColumnProps(114)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(115)=   "Column(19)._WidthInPix=1984"
         Splits(0)._ColumnProps(116)=   "Column(19)._ColStyle=131585"
         Splits(0)._ColumnProps(117)=   "Column(19).Order=51"
         Splits(0)._ColumnProps(118)=   "Column(19)._AlignLeft=0"
         Splits(0)._ColumnProps(119)=   "Column(20).Width=1217"
         Splits(0)._ColumnProps(120)=   "Column(20).DividerColor=0"
         Splits(0)._ColumnProps(121)=   "Column(20)._WidthInPix=1138"
         Splits(0)._ColumnProps(122)=   "Column(20)._ColStyle=131585"
         Splits(0)._ColumnProps(123)=   "Column(20).Order=52"
         Splits(0)._ColumnProps(124)=   "Column(20)._AlignLeft=0"
         Splits(0)._ColumnProps(125)=   "Column(21).Width=1693"
         Splits(0)._ColumnProps(126)=   "Column(21).DividerColor=0"
         Splits(0)._ColumnProps(127)=   "Column(21)._WidthInPix=1614"
         Splits(0)._ColumnProps(128)=   "Column(21)._ColStyle=131585"
         Splits(0)._ColumnProps(129)=   "Column(21).Order=53"
         Splits(0)._ColumnProps(130)=   "Column(21)._AlignLeft=0"
         Splits(0)._ColumnProps(131)=   "Column(22).Width=2858"
         Splits(0)._ColumnProps(132)=   "Column(22).DividerColor=0"
         Splits(0)._ColumnProps(133)=   "Column(22)._WidthInPix=2778"
         Splits(0)._ColumnProps(134)=   "Column(22)._ColStyle=131585"
         Splits(0)._ColumnProps(135)=   "Column(22).Order=54"
         Splits(0)._ColumnProps(136)=   "Column(22)._AlignLeft=0"
         Splits(0)._ColumnProps(137)=   "Column(23).Width=2725"
         Splits(0)._ColumnProps(138)=   "Column(23).DividerColor=0"
         Splits(0)._ColumnProps(139)=   "Column(23)._WidthInPix=2646"
         Splits(0)._ColumnProps(140)=   "Column(23)._ColStyle=131585"
         Splits(0)._ColumnProps(141)=   "Column(23).Order=55"
         Splits(0)._ColumnProps(142)=   "Column(23)._AlignLeft=0"
         Splits(0)._ColumnProps(143)=   "Column(24).Width=2725"
         Splits(0)._ColumnProps(144)=   "Column(24).DividerColor=0"
         Splits(0)._ColumnProps(145)=   "Column(24)._WidthInPix=2646"
         Splits(0)._ColumnProps(146)=   "Column(24)._ColStyle=131584"
         Splits(0)._ColumnProps(147)=   "Column(24).Order=57"
         Splits(0)._ColumnProps(148)=   "Column(25).Width=2037"
         Splits(0)._ColumnProps(149)=   "Column(25).DividerColor=0"
         Splits(0)._ColumnProps(150)=   "Column(25)._WidthInPix=1958"
         Splits(0)._ColumnProps(151)=   "Column(25)._ColStyle=131585"
         Splits(0)._ColumnProps(152)=   "Column(25).Order=58"
         Splits(0)._ColumnProps(153)=   "Column(25)._AlignLeft=0"
         Splits(0)._ColumnProps(154)=   "Column(26).Width=1429"
         Splits(0)._ColumnProps(155)=   "Column(26).DividerColor=0"
         Splits(0)._ColumnProps(156)=   "Column(26)._WidthInPix=1349"
         Splits(0)._ColumnProps(157)=   "Column(26)._ColStyle=131585"
         Splits(0)._ColumnProps(158)=   "Column(26).Order=59"
         Splits(0)._ColumnProps(159)=   "Column(26)._AlignLeft=0"
         Splits(0)._ColumnProps(160)=   "Column(27).Width=1640"
         Splits(0)._ColumnProps(161)=   "Column(27).DividerColor=0"
         Splits(0)._ColumnProps(162)=   "Column(27)._WidthInPix=1561"
         Splits(0)._ColumnProps(163)=   "Column(27)._ColStyle=131585"
         Splits(0)._ColumnProps(164)=   "Column(27).Order=60"
         Splits(0)._ColumnProps(165)=   "Column(27)._AlignLeft=0"
         Splits(0)._ColumnProps(166)=   "Column(28).Width=1402"
         Splits(0)._ColumnProps(167)=   "Column(28).DividerColor=0"
         Splits(0)._ColumnProps(168)=   "Column(28)._WidthInPix=1323"
         Splits(0)._ColumnProps(169)=   "Column(28)._ColStyle=131585"
         Splits(0)._ColumnProps(170)=   "Column(28).Order=61"
         Splits(0)._ColumnProps(171)=   "Column(28)._AlignLeft=0"
         Splits(0)._ColumnProps(172)=   "Column(29).Width=1535"
         Splits(0)._ColumnProps(173)=   "Column(29).DividerColor=0"
         Splits(0)._ColumnProps(174)=   "Column(29)._WidthInPix=1455"
         Splits(0)._ColumnProps(175)=   "Column(29)._ColStyle=131585"
         Splits(0)._ColumnProps(176)=   "Column(29).Order=62"
         Splits(0)._ColumnProps(177)=   "Column(29)._AlignLeft=0"
         Splits(0)._ColumnProps(178)=   "Column(30).Width=1693"
         Splits(0)._ColumnProps(179)=   "Column(30).DividerColor=0"
         Splits(0)._ColumnProps(180)=   "Column(30)._WidthInPix=1614"
         Splits(0)._ColumnProps(181)=   "Column(30)._ColStyle=131585"
         Splits(0)._ColumnProps(182)=   "Column(30).Order=63"
         Splits(0)._ColumnProps(183)=   "Column(30)._AlignLeft=0"
         Splits(0)._ColumnProps(184)=   "Column(31).Width=1905"
         Splits(0)._ColumnProps(185)=   "Column(31).DividerColor=0"
         Splits(0)._ColumnProps(186)=   "Column(31)._WidthInPix=1826"
         Splits(0)._ColumnProps(187)=   "Column(31)._ColStyle=131585"
         Splits(0)._ColumnProps(188)=   "Column(31).Order=64"
         Splits(0)._ColumnProps(189)=   "Column(31)._AlignLeft=0"
         Splits(0)._ColumnProps(190)=   "Column(32).Width=1720"
         Splits(0)._ColumnProps(191)=   "Column(32).DividerColor=0"
         Splits(0)._ColumnProps(192)=   "Column(32)._WidthInPix=1640"
         Splits(0)._ColumnProps(193)=   "Column(32)._ColStyle=131585"
         Splits(0)._ColumnProps(194)=   "Column(32).Order=65"
         Splits(0)._ColumnProps(195)=   "Column(32)._AlignLeft=0"
         Splits(0)._ColumnProps(196)=   "Column(33).Width=1931"
         Splits(0)._ColumnProps(197)=   "Column(33).DividerColor=0"
         Splits(0)._ColumnProps(198)=   "Column(33)._WidthInPix=1852"
         Splits(0)._ColumnProps(199)=   "Column(33)._ColStyle=131585"
         Splits(0)._ColumnProps(200)=   "Column(33).Order=66"
         Splits(0)._ColumnProps(201)=   "Column(33)._AlignLeft=0"
         Splits(0)._ColumnProps(202)=   "Column(34).Width=2672"
         Splits(0)._ColumnProps(203)=   "Column(34).DividerColor=0"
         Splits(0)._ColumnProps(204)=   "Column(34)._WidthInPix=2593"
         Splits(0)._ColumnProps(205)=   "Column(34)._ColStyle=131585"
         Splits(0)._ColumnProps(206)=   "Column(34).Order=67"
         Splits(0)._ColumnProps(207)=   "Column(34)._AlignLeft=0"
         Splits(0)._ColumnProps(208)=   "Column(35).Width=2593"
         Splits(0)._ColumnProps(209)=   "Column(35).DividerColor=0"
         Splits(0)._ColumnProps(210)=   "Column(35)._WidthInPix=2514"
         Splits(0)._ColumnProps(211)=   "Column(35)._ColStyle=131585"
         Splits(0)._ColumnProps(212)=   "Column(35).Order=68"
         Splits(0)._ColumnProps(213)=   "Column(35)._AlignLeft=0"
         Splits(0)._ColumnProps(214)=   "Column(36).Width=3043"
         Splits(0)._ColumnProps(215)=   "Column(36).DividerColor=0"
         Splits(0)._ColumnProps(216)=   "Column(36)._WidthInPix=2963"
         Splits(0)._ColumnProps(217)=   "Column(36)._ColStyle=131585"
         Splits(0)._ColumnProps(218)=   "Column(36).Order=69"
         Splits(0)._ColumnProps(219)=   "Column(36)._AlignLeft=0"
         Splits(0)._ColumnProps(220)=   "Column(37).Width=2725"
         Splits(0)._ColumnProps(221)=   "Column(37).DividerColor=0"
         Splits(0)._ColumnProps(222)=   "Column(37)._WidthInPix=2646"
         Splits(0)._ColumnProps(223)=   "Column(37)._ColStyle=131585"
         Splits(0)._ColumnProps(224)=   "Column(37).Order=70"
         Splits(0)._ColumnProps(225)=   "Column(37)._AlignLeft=0"
         Splits(0)._ColumnProps(226)=   "Column(38).Width=2725"
         Splits(0)._ColumnProps(227)=   "Column(38).DividerColor=0"
         Splits(0)._ColumnProps(228)=   "Column(38)._WidthInPix=2646"
         Splits(0)._ColumnProps(229)=   "Column(38)._ColStyle=131585"
         Splits(0)._ColumnProps(230)=   "Column(38).Order=71"
         Splits(0)._ColumnProps(231)=   "Column(39).Width=2725"
         Splits(0)._ColumnProps(232)=   "Column(39).DividerColor=0"
         Splits(0)._ColumnProps(233)=   "Column(39)._WidthInPix=2646"
         Splits(0)._ColumnProps(234)=   "Column(39)._ColStyle=131585"
         Splits(0)._ColumnProps(235)=   "Column(39).Order=72"
         Splits(0)._ColumnProps(236)=   "Column(40).Width=2725"
         Splits(0)._ColumnProps(237)=   "Column(40).DividerColor=0"
         Splits(0)._ColumnProps(238)=   "Column(40)._WidthInPix=2646"
         Splits(0)._ColumnProps(239)=   "Column(40)._ColStyle=131585"
         Splits(0)._ColumnProps(240)=   "Column(40).Order=73"
         Splits(0)._ColumnProps(241)=   "Column(40)._AlignLeft=0"
         Splits(0)._ColumnProps(242)=   "Column(41).Width=2725"
         Splits(0)._ColumnProps(243)=   "Column(41).DividerColor=0"
         Splits(0)._ColumnProps(244)=   "Column(41)._WidthInPix=2646"
         Splits(0)._ColumnProps(245)=   "Column(41)._ColStyle=131585"
         Splits(0)._ColumnProps(246)=   "Column(41).Order=74"
         Splits(0)._ColumnProps(247)=   "Column(41)._AlignLeft=0"
         Splits(0)._ColumnProps(248)=   "Column(42).Width=2249"
         Splits(0)._ColumnProps(249)=   "Column(42).DividerColor=0"
         Splits(0)._ColumnProps(250)=   "Column(42)._WidthInPix=2170"
         Splits(0)._ColumnProps(251)=   "Column(42)._ColStyle=131585"
         Splits(0)._ColumnProps(252)=   "Column(42).Order=75"
         Splits(0)._ColumnProps(253)=   "Column(42)._AlignLeft=0"
         Splits(0)._ColumnProps(254)=   "Column(43).Width=2725"
         Splits(0)._ColumnProps(255)=   "Column(43).DividerColor=0"
         Splits(0)._ColumnProps(256)=   "Column(43)._WidthInPix=2646"
         Splits(0)._ColumnProps(257)=   "Column(43)._ColStyle=131585"
         Splits(0)._ColumnProps(258)=   "Column(43).Order=76"
         Splits(0)._ColumnProps(259)=   "Column(43)._AlignLeft=0"
         Splits(0)._ColumnProps(260)=   "Column(44).Width=3201"
         Splits(0)._ColumnProps(261)=   "Column(44).DividerColor=0"
         Splits(0)._ColumnProps(262)=   "Column(44)._WidthInPix=3122"
         Splits(0)._ColumnProps(263)=   "Column(44)._ColStyle=131585"
         Splits(0)._ColumnProps(264)=   "Column(44).Order=77"
         Splits(0)._ColumnProps(265)=   "Column(44)._AlignLeft=0"
         Splits(0)._ColumnProps(266)=   "Column(45).Width=2646"
         Splits(0)._ColumnProps(267)=   "Column(45).DividerColor=0"
         Splits(0)._ColumnProps(268)=   "Column(45)._WidthInPix=2566"
         Splits(0)._ColumnProps(269)=   "Column(45)._ColStyle=131585"
         Splits(0)._ColumnProps(270)=   "Column(45).Order=78"
         Splits(0)._ColumnProps(271)=   "Column(45)._AlignLeft=0"
         Splits(0)._ColumnProps(272)=   "Column(46).Width=2725"
         Splits(0)._ColumnProps(273)=   "Column(46).DividerColor=0"
         Splits(0)._ColumnProps(274)=   "Column(46)._WidthInPix=2646"
         Splits(0)._ColumnProps(275)=   "Column(46)._ColStyle=131584"
         Splits(0)._ColumnProps(276)=   "Column(46).Button=1"
         Splits(0)._ColumnProps(277)=   "Column(46).Order=56"
         Splits(0)._ColumnProps(278)=   "Column(46).DropDownList=1"
         Splits(0)._ColumnProps(279)=   "Column(47).Width=2725"
         Splits(0)._ColumnProps(280)=   "Column(47).DividerColor=0"
         Splits(0)._ColumnProps(281)=   "Column(47)._WidthInPix=2646"
         Splits(0)._ColumnProps(282)=   "Column(47)._ColStyle=131585"
         Splits(0)._ColumnProps(283)=   "Column(47).Order=1"
         Splits(0)._ColumnProps(284)=   "Column(48).Width=2725"
         Splits(0)._ColumnProps(285)=   "Column(48).DividerColor=0"
         Splits(0)._ColumnProps(286)=   "Column(48)._WidthInPix=2646"
         Splits(0)._ColumnProps(287)=   "Column(48)._ColStyle=131585"
         Splits(0)._ColumnProps(288)=   "Column(48).Order=2"
         Splits(0)._ColumnProps(289)=   "Column(49).Width=2725"
         Splits(0)._ColumnProps(290)=   "Column(49).DividerColor=0"
         Splits(0)._ColumnProps(291)=   "Column(49)._WidthInPix=2646"
         Splits(0)._ColumnProps(292)=   "Column(49)._ColStyle=131585"
         Splits(0)._ColumnProps(293)=   "Column(49).Order=3"
         Splits(0)._ColumnProps(294)=   "Column(50).Width=2725"
         Splits(0)._ColumnProps(295)=   "Column(50).DividerColor=0"
         Splits(0)._ColumnProps(296)=   "Column(50)._WidthInPix=2646"
         Splits(0)._ColumnProps(297)=   "Column(50)._ColStyle=131585"
         Splits(0)._ColumnProps(298)=   "Column(50).Order=4"
         Splits(0)._ColumnProps(299)=   "Column(51).Width=2725"
         Splits(0)._ColumnProps(300)=   "Column(51).DividerColor=0"
         Splits(0)._ColumnProps(301)=   "Column(51)._WidthInPix=2646"
         Splits(0)._ColumnProps(302)=   "Column(51)._ColStyle=131585"
         Splits(0)._ColumnProps(303)=   "Column(51).Order=5"
         Splits(0)._ColumnProps(304)=   "Column(52).Width=2725"
         Splits(0)._ColumnProps(305)=   "Column(52).DividerColor=0"
         Splits(0)._ColumnProps(306)=   "Column(52)._WidthInPix=2646"
         Splits(0)._ColumnProps(307)=   "Column(52)._ColStyle=131585"
         Splits(0)._ColumnProps(308)=   "Column(52).Order=6"
         Splits(0)._ColumnProps(309)=   "Column(53).Width=2725"
         Splits(0)._ColumnProps(310)=   "Column(53).DividerColor=0"
         Splits(0)._ColumnProps(311)=   "Column(53)._WidthInPix=2646"
         Splits(0)._ColumnProps(312)=   "Column(53)._ColStyle=131585"
         Splits(0)._ColumnProps(313)=   "Column(53).Order=7"
         Splits(0)._ColumnProps(314)=   "Column(54).Width=2725"
         Splits(0)._ColumnProps(315)=   "Column(54).DividerColor=0"
         Splits(0)._ColumnProps(316)=   "Column(54)._WidthInPix=2646"
         Splits(0)._ColumnProps(317)=   "Column(54)._ColStyle=131585"
         Splits(0)._ColumnProps(318)=   "Column(54).Order=8"
         Splits(0)._ColumnProps(319)=   "Column(55).Width=2725"
         Splits(0)._ColumnProps(320)=   "Column(55).DividerColor=0"
         Splits(0)._ColumnProps(321)=   "Column(55)._WidthInPix=2646"
         Splits(0)._ColumnProps(322)=   "Column(55)._ColStyle=131585"
         Splits(0)._ColumnProps(323)=   "Column(55).Order=9"
         Splits(0)._ColumnProps(324)=   "Column(56).Width=2725"
         Splits(0)._ColumnProps(325)=   "Column(56).DividerColor=0"
         Splits(0)._ColumnProps(326)=   "Column(56)._WidthInPix=2646"
         Splits(0)._ColumnProps(327)=   "Column(56)._ColStyle=131585"
         Splits(0)._ColumnProps(328)=   "Column(56).Order=10"
         Splits(0)._ColumnProps(329)=   "Column(57).Width=2725"
         Splits(0)._ColumnProps(330)=   "Column(57).DividerColor=0"
         Splits(0)._ColumnProps(331)=   "Column(57)._WidthInPix=2646"
         Splits(0)._ColumnProps(332)=   "Column(57)._ColStyle=131585"
         Splits(0)._ColumnProps(333)=   "Column(57).Order=11"
         Splits(0)._ColumnProps(334)=   "Column(58).Width=2725"
         Splits(0)._ColumnProps(335)=   "Column(58).DividerColor=0"
         Splits(0)._ColumnProps(336)=   "Column(58)._WidthInPix=2646"
         Splits(0)._ColumnProps(337)=   "Column(58)._ColStyle=131585"
         Splits(0)._ColumnProps(338)=   "Column(58).Order=12"
         Splits(0)._ColumnProps(339)=   "Column(59).Width=2725"
         Splits(0)._ColumnProps(340)=   "Column(59).DividerColor=0"
         Splits(0)._ColumnProps(341)=   "Column(59)._WidthInPix=2646"
         Splits(0)._ColumnProps(342)=   "Column(59)._ColStyle=131585"
         Splits(0)._ColumnProps(343)=   "Column(59).Order=13"
         Splits(0)._ColumnProps(344)=   "Column(60).Width=2725"
         Splits(0)._ColumnProps(345)=   "Column(60).DividerColor=0"
         Splits(0)._ColumnProps(346)=   "Column(60)._WidthInPix=2646"
         Splits(0)._ColumnProps(347)=   "Column(60)._ColStyle=131585"
         Splits(0)._ColumnProps(348)=   "Column(60).Order=14"
         Splits(0)._ColumnProps(349)=   "Column(61).Width=2725"
         Splits(0)._ColumnProps(350)=   "Column(61).DividerColor=0"
         Splits(0)._ColumnProps(351)=   "Column(61)._WidthInPix=2646"
         Splits(0)._ColumnProps(352)=   "Column(61)._ColStyle=131585"
         Splits(0)._ColumnProps(353)=   "Column(61).Order=15"
         Splits(0)._ColumnProps(354)=   "Column(62).Width=2725"
         Splits(0)._ColumnProps(355)=   "Column(62).DividerColor=0"
         Splits(0)._ColumnProps(356)=   "Column(62)._WidthInPix=2646"
         Splits(0)._ColumnProps(357)=   "Column(62)._ColStyle=131585"
         Splits(0)._ColumnProps(358)=   "Column(62).Order=16"
         Splits(0)._ColumnProps(359)=   "Column(63).Width=2725"
         Splits(0)._ColumnProps(360)=   "Column(63).DividerColor=0"
         Splits(0)._ColumnProps(361)=   "Column(63)._WidthInPix=2646"
         Splits(0)._ColumnProps(362)=   "Column(63)._ColStyle=131585"
         Splits(0)._ColumnProps(363)=   "Column(63).Order=17"
         Splits(0)._ColumnProps(364)=   "Column(64).Width=2725"
         Splits(0)._ColumnProps(365)=   "Column(64).DividerColor=0"
         Splits(0)._ColumnProps(366)=   "Column(64)._WidthInPix=2646"
         Splits(0)._ColumnProps(367)=   "Column(64)._ColStyle=131585"
         Splits(0)._ColumnProps(368)=   "Column(64).Order=18"
         Splits(0)._ColumnProps(369)=   "Column(65).Width=2725"
         Splits(0)._ColumnProps(370)=   "Column(65).DividerColor=0"
         Splits(0)._ColumnProps(371)=   "Column(65)._WidthInPix=2646"
         Splits(0)._ColumnProps(372)=   "Column(65)._ColStyle=131585"
         Splits(0)._ColumnProps(373)=   "Column(65).Order=19"
         Splits(0)._ColumnProps(374)=   "Column(66).Width=2725"
         Splits(0)._ColumnProps(375)=   "Column(66).DividerColor=0"
         Splits(0)._ColumnProps(376)=   "Column(66)._WidthInPix=2646"
         Splits(0)._ColumnProps(377)=   "Column(66)._ColStyle=131585"
         Splits(0)._ColumnProps(378)=   "Column(66).Button=1"
         Splits(0)._ColumnProps(379)=   "Column(66).Order=20"
         Splits(0)._ColumnProps(380)=   "Column(67).Width=2725"
         Splits(0)._ColumnProps(381)=   "Column(67).DividerColor=0"
         Splits(0)._ColumnProps(382)=   "Column(67)._WidthInPix=2646"
         Splits(0)._ColumnProps(383)=   "Column(67)._ColStyle=131585"
         Splits(0)._ColumnProps(384)=   "Column(67).Order=21"
         Splits(0)._ColumnProps(385)=   "Column(68).Width=2725"
         Splits(0)._ColumnProps(386)=   "Column(68).DividerColor=0"
         Splits(0)._ColumnProps(387)=   "Column(68)._WidthInPix=2646"
         Splits(0)._ColumnProps(388)=   "Column(68)._ColStyle=131585"
         Splits(0)._ColumnProps(389)=   "Column(68).Order=22"
         Splits(0)._ColumnProps(390)=   "Column(69).Width=2725"
         Splits(0)._ColumnProps(391)=   "Column(69).DividerColor=0"
         Splits(0)._ColumnProps(392)=   "Column(69)._WidthInPix=2646"
         Splits(0)._ColumnProps(393)=   "Column(69)._ColStyle=131585"
         Splits(0)._ColumnProps(394)=   "Column(69).Order=23"
         Splits(0)._ColumnProps(395)=   "Column(70).Width=2725"
         Splits(0)._ColumnProps(396)=   "Column(70).DividerColor=0"
         Splits(0)._ColumnProps(397)=   "Column(70)._WidthInPix=2646"
         Splits(0)._ColumnProps(398)=   "Column(70)._ColStyle=131585"
         Splits(0)._ColumnProps(399)=   "Column(70).Order=24"
         Splits(0)._ColumnProps(400)=   "Column(71).Width=2725"
         Splits(0)._ColumnProps(401)=   "Column(71).DividerColor=0"
         Splits(0)._ColumnProps(402)=   "Column(71)._WidthInPix=2646"
         Splits(0)._ColumnProps(403)=   "Column(71)._ColStyle=131585"
         Splits(0)._ColumnProps(404)=   "Column(71).Order=25"
         Splits(0)._ColumnProps(405)=   "Column(72).Width=2725"
         Splits(0)._ColumnProps(406)=   "Column(72).DividerColor=0"
         Splits(0)._ColumnProps(407)=   "Column(72)._WidthInPix=2646"
         Splits(0)._ColumnProps(408)=   "Column(72)._ColStyle=131585"
         Splits(0)._ColumnProps(409)=   "Column(72).Order=26"
         Splits(0)._ColumnProps(410)=   "Column(73).Width=2725"
         Splits(0)._ColumnProps(411)=   "Column(73).DividerColor=0"
         Splits(0)._ColumnProps(412)=   "Column(73)._WidthInPix=2646"
         Splits(0)._ColumnProps(413)=   "Column(73)._ColStyle=131585"
         Splits(0)._ColumnProps(414)=   "Column(73).Order=27"
         Splits(0)._ColumnProps(415)=   "Column(74).Width=2725"
         Splits(0)._ColumnProps(416)=   "Column(74).DividerColor=0"
         Splits(0)._ColumnProps(417)=   "Column(74)._WidthInPix=2646"
         Splits(0)._ColumnProps(418)=   "Column(74)._ColStyle=131585"
         Splits(0)._ColumnProps(419)=   "Column(74).Order=28"
         Splits(0)._ColumnProps(420)=   "Column(75).Width=2725"
         Splits(0)._ColumnProps(421)=   "Column(75).DividerColor=0"
         Splits(0)._ColumnProps(422)=   "Column(75)._WidthInPix=2646"
         Splits(0)._ColumnProps(423)=   "Column(75)._ColStyle=131585"
         Splits(0)._ColumnProps(424)=   "Column(75).Order=29"
         Splits(0)._ColumnProps(425)=   "Column(76).Width=2725"
         Splits(0)._ColumnProps(426)=   "Column(76).DividerColor=0"
         Splits(0)._ColumnProps(427)=   "Column(76)._WidthInPix=2646"
         Splits(0)._ColumnProps(428)=   "Column(76)._ColStyle=131585"
         Splits(0)._ColumnProps(429)=   "Column(76).Order=30"
         Splits(0)._ColumnProps(430)=   "Column(77).Width=2725"
         Splits(0)._ColumnProps(431)=   "Column(77).DividerColor=0"
         Splits(0)._ColumnProps(432)=   "Column(77)._WidthInPix=2646"
         Splits(0)._ColumnProps(433)=   "Column(77)._ColStyle=131585"
         Splits(0)._ColumnProps(434)=   "Column(77).Order=31"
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
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   3
         FootLines       =   1
         TabAcrossSplits =   -1  'True
         TabAction       =   1
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=Arial"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1,.namedParent=29"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=265,.parent=2,.namedParent=267"
         _StyleDefs(19)  =   "FilterBarStyle:id=268,.parent=1,.namedParent=270"
         _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(23)  =   ":id=12,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(24)  =   ":id=12,.fontname=MS Sans Serif"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=266,.parent=265"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=269,.parent=268"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=56,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=53,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=54,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=55,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=60,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=57,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=58,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=59,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=64,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=61,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=62,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=63,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=68,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=65,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=66,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=67,.parent=15"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=72,.parent=11,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(55)  =   ":id=72,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(56)  =   ":id=72,.fontname=MS Sans Serif"
         _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=69,.parent=12,.bold=-1,.fontsize=825"
         _StyleDefs(58)  =   ":id=69,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(59)  =   ":id=69,.fontname=MS Sans Serif"
         _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=70,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=71,.parent=15"
         _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=76,.parent=11"
         _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=73,.parent=12"
         _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=74,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=75,.parent=15"
         _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=80,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=78,.parent=13,.alignment=2"
         _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=79,.parent=15"
         _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=84,.parent=11"
         _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=81,.parent=12"
         _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=82,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=83,.parent=15"
         _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=88,.parent=11"
         _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=85,.parent=12"
         _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=86,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=87,.parent=15"
         _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=92,.parent=11"
         _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=89,.parent=12"
         _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=90,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=91,.parent=15"
         _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=96,.parent=11"
         _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=93,.parent=12"
         _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=94,.parent=13"
         _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=95,.parent=15"
         _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=100,.parent=11"
         _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=97,.parent=12"
         _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=98,.parent=13"
         _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=99,.parent=15"
         _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=104,.parent=11"
         _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=101,.parent=12"
         _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=102,.parent=13"
         _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=103,.parent=15"
         _StyleDefs(94)  =   "Splits(0).Columns(14).Style:id=108,.parent=11"
         _StyleDefs(95)  =   "Splits(0).Columns(14).HeadingStyle:id=105,.parent=12"
         _StyleDefs(96)  =   "Splits(0).Columns(14).FooterStyle:id=106,.parent=13"
         _StyleDefs(97)  =   "Splits(0).Columns(14).EditorStyle:id=107,.parent=15"
         _StyleDefs(98)  =   "Splits(0).Columns(15).Style:id=112,.parent=11"
         _StyleDefs(99)  =   "Splits(0).Columns(15).HeadingStyle:id=109,.parent=12"
         _StyleDefs(100) =   "Splits(0).Columns(15).FooterStyle:id=110,.parent=13"
         _StyleDefs(101) =   "Splits(0).Columns(15).EditorStyle:id=111,.parent=15"
         _StyleDefs(102) =   "Splits(0).Columns(16).Style:id=116,.parent=11"
         _StyleDefs(103) =   "Splits(0).Columns(16).HeadingStyle:id=113,.parent=12"
         _StyleDefs(104) =   "Splits(0).Columns(16).FooterStyle:id=114,.parent=13"
         _StyleDefs(105) =   "Splits(0).Columns(16).EditorStyle:id=115,.parent=15"
         _StyleDefs(106) =   "Splits(0).Columns(17).Style:id=120,.parent=11"
         _StyleDefs(107) =   "Splits(0).Columns(17).HeadingStyle:id=117,.parent=12"
         _StyleDefs(108) =   "Splits(0).Columns(17).FooterStyle:id=118,.parent=13"
         _StyleDefs(109) =   "Splits(0).Columns(17).EditorStyle:id=119,.parent=15"
         _StyleDefs(110) =   "Splits(0).Columns(18).Style:id=124,.parent=11"
         _StyleDefs(111) =   "Splits(0).Columns(18).HeadingStyle:id=121,.parent=12,.bold=-1,.fontsize=825"
         _StyleDefs(112) =   ":id=121,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(113) =   ":id=121,.fontname=MS Sans Serif"
         _StyleDefs(114) =   "Splits(0).Columns(18).FooterStyle:id=122,.parent=13"
         _StyleDefs(115) =   "Splits(0).Columns(18).EditorStyle:id=123,.parent=15"
         _StyleDefs(116) =   "Splits(0).Columns(19).Style:id=128,.parent=11"
         _StyleDefs(117) =   "Splits(0).Columns(19).HeadingStyle:id=125,.parent=12"
         _StyleDefs(118) =   "Splits(0).Columns(19).FooterStyle:id=126,.parent=13"
         _StyleDefs(119) =   "Splits(0).Columns(19).EditorStyle:id=127,.parent=15"
         _StyleDefs(120) =   "Splits(0).Columns(20).Style:id=132,.parent=11"
         _StyleDefs(121) =   "Splits(0).Columns(20).HeadingStyle:id=129,.parent=12"
         _StyleDefs(122) =   "Splits(0).Columns(20).FooterStyle:id=130,.parent=13"
         _StyleDefs(123) =   "Splits(0).Columns(20).EditorStyle:id=131,.parent=15"
         _StyleDefs(124) =   "Splits(0).Columns(21).Style:id=136,.parent=11"
         _StyleDefs(125) =   "Splits(0).Columns(21).HeadingStyle:id=133,.parent=12"
         _StyleDefs(126) =   "Splits(0).Columns(21).FooterStyle:id=134,.parent=13"
         _StyleDefs(127) =   "Splits(0).Columns(21).EditorStyle:id=135,.parent=15"
         _StyleDefs(128) =   "Splits(0).Columns(22).Style:id=140,.parent=11"
         _StyleDefs(129) =   "Splits(0).Columns(22).HeadingStyle:id=137,.parent=12"
         _StyleDefs(130) =   "Splits(0).Columns(22).FooterStyle:id=138,.parent=13"
         _StyleDefs(131) =   "Splits(0).Columns(22).EditorStyle:id=139,.parent=15"
         _StyleDefs(132) =   "Splits(0).Columns(23).Style:id=144,.parent=11"
         _StyleDefs(133) =   "Splits(0).Columns(23).HeadingStyle:id=141,.parent=12"
         _StyleDefs(134) =   "Splits(0).Columns(23).FooterStyle:id=142,.parent=13"
         _StyleDefs(135) =   "Splits(0).Columns(23).EditorStyle:id=143,.parent=15"
         _StyleDefs(136) =   "Splits(0).Columns(24).Style:id=148,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(137) =   "Splits(0).Columns(24).HeadingStyle:id=145,.parent=12,.alignment=2"
         _StyleDefs(138) =   "Splits(0).Columns(24).FooterStyle:id=146,.parent=13,.alignment=2"
         _StyleDefs(139) =   "Splits(0).Columns(24).EditorStyle:id=147,.parent=15"
         _StyleDefs(140) =   "Splits(0).Columns(25).Style:id=152,.parent=11"
         _StyleDefs(141) =   "Splits(0).Columns(25).HeadingStyle:id=149,.parent=12"
         _StyleDefs(142) =   "Splits(0).Columns(25).FooterStyle:id=150,.parent=13"
         _StyleDefs(143) =   "Splits(0).Columns(25).EditorStyle:id=151,.parent=15"
         _StyleDefs(144) =   "Splits(0).Columns(26).Style:id=156,.parent=11"
         _StyleDefs(145) =   "Splits(0).Columns(26).HeadingStyle:id=153,.parent=12"
         _StyleDefs(146) =   "Splits(0).Columns(26).FooterStyle:id=154,.parent=13"
         _StyleDefs(147) =   "Splits(0).Columns(26).EditorStyle:id=155,.parent=15"
         _StyleDefs(148) =   "Splits(0).Columns(27).Style:id=160,.parent=11"
         _StyleDefs(149) =   "Splits(0).Columns(27).HeadingStyle:id=157,.parent=12"
         _StyleDefs(150) =   "Splits(0).Columns(27).FooterStyle:id=158,.parent=13"
         _StyleDefs(151) =   "Splits(0).Columns(27).EditorStyle:id=159,.parent=15"
         _StyleDefs(152) =   "Splits(0).Columns(28).Style:id=164,.parent=11"
         _StyleDefs(153) =   "Splits(0).Columns(28).HeadingStyle:id=161,.parent=12"
         _StyleDefs(154) =   "Splits(0).Columns(28).FooterStyle:id=162,.parent=13"
         _StyleDefs(155) =   "Splits(0).Columns(28).EditorStyle:id=163,.parent=15"
         _StyleDefs(156) =   "Splits(0).Columns(29).Style:id=168,.parent=11"
         _StyleDefs(157) =   "Splits(0).Columns(29).HeadingStyle:id=165,.parent=12"
         _StyleDefs(158) =   "Splits(0).Columns(29).FooterStyle:id=166,.parent=13"
         _StyleDefs(159) =   "Splits(0).Columns(29).EditorStyle:id=167,.parent=15"
         _StyleDefs(160) =   "Splits(0).Columns(30).Style:id=172,.parent=11"
         _StyleDefs(161) =   "Splits(0).Columns(30).HeadingStyle:id=169,.parent=12"
         _StyleDefs(162) =   "Splits(0).Columns(30).FooterStyle:id=170,.parent=13"
         _StyleDefs(163) =   "Splits(0).Columns(30).EditorStyle:id=171,.parent=15"
         _StyleDefs(164) =   "Splits(0).Columns(31).Style:id=176,.parent=11"
         _StyleDefs(165) =   "Splits(0).Columns(31).HeadingStyle:id=173,.parent=12"
         _StyleDefs(166) =   "Splits(0).Columns(31).FooterStyle:id=174,.parent=13"
         _StyleDefs(167) =   "Splits(0).Columns(31).EditorStyle:id=175,.parent=15"
         _StyleDefs(168) =   "Splits(0).Columns(32).Style:id=180,.parent=11"
         _StyleDefs(169) =   "Splits(0).Columns(32).HeadingStyle:id=177,.parent=12"
         _StyleDefs(170) =   "Splits(0).Columns(32).FooterStyle:id=178,.parent=13"
         _StyleDefs(171) =   "Splits(0).Columns(32).EditorStyle:id=179,.parent=15"
         _StyleDefs(172) =   "Splits(0).Columns(33).Style:id=184,.parent=11"
         _StyleDefs(173) =   "Splits(0).Columns(33).HeadingStyle:id=181,.parent=12"
         _StyleDefs(174) =   "Splits(0).Columns(33).FooterStyle:id=182,.parent=13"
         _StyleDefs(175) =   "Splits(0).Columns(33).EditorStyle:id=183,.parent=15"
         _StyleDefs(176) =   "Splits(0).Columns(34).Style:id=200,.parent=11"
         _StyleDefs(177) =   "Splits(0).Columns(34).HeadingStyle:id=197,.parent=12"
         _StyleDefs(178) =   "Splits(0).Columns(34).FooterStyle:id=198,.parent=13"
         _StyleDefs(179) =   "Splits(0).Columns(34).EditorStyle:id=199,.parent=15"
         _StyleDefs(180) =   "Splits(0).Columns(35).Style:id=204,.parent=11"
         _StyleDefs(181) =   "Splits(0).Columns(35).HeadingStyle:id=201,.parent=12"
         _StyleDefs(182) =   "Splits(0).Columns(35).FooterStyle:id=202,.parent=13"
         _StyleDefs(183) =   "Splits(0).Columns(35).EditorStyle:id=203,.parent=15"
         _StyleDefs(184) =   "Splits(0).Columns(36).Style:id=208,.parent=11"
         _StyleDefs(185) =   "Splits(0).Columns(36).HeadingStyle:id=205,.parent=12"
         _StyleDefs(186) =   "Splits(0).Columns(36).FooterStyle:id=206,.parent=13"
         _StyleDefs(187) =   "Splits(0).Columns(36).EditorStyle:id=207,.parent=15"
         _StyleDefs(188) =   "Splits(0).Columns(37).Style:id=212,.parent=11"
         _StyleDefs(189) =   "Splits(0).Columns(37).HeadingStyle:id=209,.parent=12"
         _StyleDefs(190) =   "Splits(0).Columns(37).FooterStyle:id=210,.parent=13"
         _StyleDefs(191) =   "Splits(0).Columns(37).EditorStyle:id=211,.parent=15"
         _StyleDefs(192) =   "Splits(0).Columns(38).Style:id=216,.parent=11"
         _StyleDefs(193) =   "Splits(0).Columns(38).HeadingStyle:id=213,.parent=12"
         _StyleDefs(194) =   "Splits(0).Columns(38).FooterStyle:id=214,.parent=13"
         _StyleDefs(195) =   "Splits(0).Columns(38).EditorStyle:id=215,.parent=15"
         _StyleDefs(196) =   "Splits(0).Columns(39).Style:id=220,.parent=11"
         _StyleDefs(197) =   "Splits(0).Columns(39).HeadingStyle:id=217,.parent=12"
         _StyleDefs(198) =   "Splits(0).Columns(39).FooterStyle:id=218,.parent=13"
         _StyleDefs(199) =   "Splits(0).Columns(39).EditorStyle:id=219,.parent=15"
         _StyleDefs(200) =   "Splits(0).Columns(40).Style:id=224,.parent=11"
         _StyleDefs(201) =   "Splits(0).Columns(40).HeadingStyle:id=221,.parent=12"
         _StyleDefs(202) =   "Splits(0).Columns(40).FooterStyle:id=222,.parent=13"
         _StyleDefs(203) =   "Splits(0).Columns(40).EditorStyle:id=223,.parent=15"
         _StyleDefs(204) =   "Splits(0).Columns(41).Style:id=228,.parent=11"
         _StyleDefs(205) =   "Splits(0).Columns(41).HeadingStyle:id=225,.parent=12"
         _StyleDefs(206) =   "Splits(0).Columns(41).FooterStyle:id=226,.parent=13"
         _StyleDefs(207) =   "Splits(0).Columns(41).EditorStyle:id=227,.parent=15"
         _StyleDefs(208) =   "Splits(0).Columns(42).Style:id=232,.parent=11"
         _StyleDefs(209) =   "Splits(0).Columns(42).HeadingStyle:id=229,.parent=12"
         _StyleDefs(210) =   "Splits(0).Columns(42).FooterStyle:id=230,.parent=13"
         _StyleDefs(211) =   "Splits(0).Columns(42).EditorStyle:id=231,.parent=15"
         _StyleDefs(212) =   "Splits(0).Columns(43).Style:id=236,.parent=11"
         _StyleDefs(213) =   "Splits(0).Columns(43).HeadingStyle:id=233,.parent=12"
         _StyleDefs(214) =   "Splits(0).Columns(43).FooterStyle:id=234,.parent=13"
         _StyleDefs(215) =   "Splits(0).Columns(43).EditorStyle:id=235,.parent=15"
         _StyleDefs(216) =   "Splits(0).Columns(44).Style:id=240,.parent=11"
         _StyleDefs(217) =   "Splits(0).Columns(44).HeadingStyle:id=237,.parent=12"
         _StyleDefs(218) =   "Splits(0).Columns(44).FooterStyle:id=238,.parent=13"
         _StyleDefs(219) =   "Splits(0).Columns(44).EditorStyle:id=239,.parent=15"
         _StyleDefs(220) =   "Splits(0).Columns(45).Style:id=244,.parent=11"
         _StyleDefs(221) =   "Splits(0).Columns(45).HeadingStyle:id=241,.parent=12"
         _StyleDefs(222) =   "Splits(0).Columns(45).FooterStyle:id=242,.parent=13"
         _StyleDefs(223) =   "Splits(0).Columns(45).EditorStyle:id=243,.parent=15"
         _StyleDefs(224) =   "Splits(0).Columns(46).Style:id=252,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(225) =   "Splits(0).Columns(46).HeadingStyle:id=249,.parent=12,.alignment=2"
         _StyleDefs(226) =   "Splits(0).Columns(46).FooterStyle:id=250,.parent=13,.alignment=2"
         _StyleDefs(227) =   "Splits(0).Columns(46).EditorStyle:id=251,.parent=15"
         _StyleDefs(228) =   "Splits(0).Columns(47).Style:id=44,.parent=11"
         _StyleDefs(229) =   "Splits(0).Columns(47).HeadingStyle:id=41,.parent=12"
         _StyleDefs(230) =   "Splits(0).Columns(47).FooterStyle:id=42,.parent=13"
         _StyleDefs(231) =   "Splits(0).Columns(47).EditorStyle:id=43,.parent=15"
         _StyleDefs(232) =   "Splits(0).Columns(48).Style:id=196,.parent=11"
         _StyleDefs(233) =   "Splits(0).Columns(48).HeadingStyle:id=193,.parent=12"
         _StyleDefs(234) =   "Splits(0).Columns(48).FooterStyle:id=194,.parent=13"
         _StyleDefs(235) =   "Splits(0).Columns(48).EditorStyle:id=195,.parent=15"
         _StyleDefs(236) =   "Splits(0).Columns(49).Style:id=256,.parent=11"
         _StyleDefs(237) =   "Splits(0).Columns(49).HeadingStyle:id=253,.parent=12"
         _StyleDefs(238) =   "Splits(0).Columns(49).FooterStyle:id=254,.parent=13"
         _StyleDefs(239) =   "Splits(0).Columns(49).EditorStyle:id=255,.parent=15"
         _StyleDefs(240) =   "Splits(0).Columns(50).Style:id=248,.parent=11"
         _StyleDefs(241) =   "Splits(0).Columns(50).HeadingStyle:id=245,.parent=12"
         _StyleDefs(242) =   "Splits(0).Columns(50).FooterStyle:id=246,.parent=13"
         _StyleDefs(243) =   "Splits(0).Columns(50).EditorStyle:id=247,.parent=15"
         _StyleDefs(244) =   "Splits(0).Columns(51).Style:id=274,.parent=11"
         _StyleDefs(245) =   "Splits(0).Columns(51).HeadingStyle:id=271,.parent=12"
         _StyleDefs(246) =   "Splits(0).Columns(51).FooterStyle:id=272,.parent=13"
         _StyleDefs(247) =   "Splits(0).Columns(51).EditorStyle:id=273,.parent=15"
         _StyleDefs(248) =   "Splits(0).Columns(52).Style:id=298,.parent=11"
         _StyleDefs(249) =   "Splits(0).Columns(52).HeadingStyle:id=295,.parent=12"
         _StyleDefs(250) =   "Splits(0).Columns(52).FooterStyle:id=296,.parent=13"
         _StyleDefs(251) =   "Splits(0).Columns(52).EditorStyle:id=297,.parent=15"
         _StyleDefs(252) =   "Splits(0).Columns(53).Style:id=278,.parent=11"
         _StyleDefs(253) =   "Splits(0).Columns(53).HeadingStyle:id=275,.parent=12"
         _StyleDefs(254) =   "Splits(0).Columns(53).FooterStyle:id=276,.parent=13"
         _StyleDefs(255) =   "Splits(0).Columns(53).EditorStyle:id=277,.parent=15"
         _StyleDefs(256) =   "Splits(0).Columns(54).Style:id=282,.parent=11"
         _StyleDefs(257) =   "Splits(0).Columns(54).HeadingStyle:id=279,.parent=12"
         _StyleDefs(258) =   "Splits(0).Columns(54).FooterStyle:id=280,.parent=13"
         _StyleDefs(259) =   "Splits(0).Columns(54).EditorStyle:id=281,.parent=15"
         _StyleDefs(260) =   "Splits(0).Columns(55).Style:id=294,.parent=11"
         _StyleDefs(261) =   "Splits(0).Columns(55).HeadingStyle:id=291,.parent=12"
         _StyleDefs(262) =   "Splits(0).Columns(55).FooterStyle:id=292,.parent=13"
         _StyleDefs(263) =   "Splits(0).Columns(55).EditorStyle:id=293,.parent=15"
         _StyleDefs(264) =   "Splits(0).Columns(56).Style:id=286,.parent=11"
         _StyleDefs(265) =   "Splits(0).Columns(56).HeadingStyle:id=283,.parent=12"
         _StyleDefs(266) =   "Splits(0).Columns(56).FooterStyle:id=284,.parent=13"
         _StyleDefs(267) =   "Splits(0).Columns(56).EditorStyle:id=285,.parent=15"
         _StyleDefs(268) =   "Splits(0).Columns(57).Style:id=290,.parent=11"
         _StyleDefs(269) =   "Splits(0).Columns(57).HeadingStyle:id=287,.parent=12"
         _StyleDefs(270) =   "Splits(0).Columns(57).FooterStyle:id=288,.parent=13"
         _StyleDefs(271) =   "Splits(0).Columns(57).EditorStyle:id=289,.parent=15"
         _StyleDefs(272) =   "Splits(0).Columns(58).Style:id=260,.parent=11"
         _StyleDefs(273) =   "Splits(0).Columns(58).HeadingStyle:id=257,.parent=12"
         _StyleDefs(274) =   "Splits(0).Columns(58).FooterStyle:id=258,.parent=13"
         _StyleDefs(275) =   "Splits(0).Columns(58).EditorStyle:id=259,.parent=15"
         _StyleDefs(276) =   "Splits(0).Columns(59).Style:id=264,.parent=11"
         _StyleDefs(277) =   "Splits(0).Columns(59).HeadingStyle:id=261,.parent=12"
         _StyleDefs(278) =   "Splits(0).Columns(59).FooterStyle:id=262,.parent=13"
         _StyleDefs(279) =   "Splits(0).Columns(59).EditorStyle:id=263,.parent=15"
         _StyleDefs(280) =   "Splits(0).Columns(60).Style:id=306,.parent=11"
         _StyleDefs(281) =   "Splits(0).Columns(60).HeadingStyle:id=303,.parent=12"
         _StyleDefs(282) =   "Splits(0).Columns(60).FooterStyle:id=304,.parent=13"
         _StyleDefs(283) =   "Splits(0).Columns(60).EditorStyle:id=305,.parent=15"
         _StyleDefs(284) =   "Splits(0).Columns(61).Style:id=192,.parent=11"
         _StyleDefs(285) =   "Splits(0).Columns(61).HeadingStyle:id=189,.parent=12"
         _StyleDefs(286) =   "Splits(0).Columns(61).FooterStyle:id=190,.parent=13"
         _StyleDefs(287) =   "Splits(0).Columns(61).EditorStyle:id=191,.parent=15"
         _StyleDefs(288) =   "Splits(0).Columns(62).Style:id=40,.parent=11"
         _StyleDefs(289) =   "Splits(0).Columns(62).HeadingStyle:id=37,.parent=12"
         _StyleDefs(290) =   "Splits(0).Columns(62).FooterStyle:id=38,.parent=13"
         _StyleDefs(291) =   "Splits(0).Columns(62).EditorStyle:id=39,.parent=15"
         _StyleDefs(292) =   "Splits(0).Columns(63).Style:id=188,.parent=11"
         _StyleDefs(293) =   "Splits(0).Columns(63).HeadingStyle:id=185,.parent=12"
         _StyleDefs(294) =   "Splits(0).Columns(63).FooterStyle:id=186,.parent=13"
         _StyleDefs(295) =   "Splits(0).Columns(63).EditorStyle:id=187,.parent=15"
         _StyleDefs(296) =   "Splits(0).Columns(64).Style:id=48,.parent=11"
         _StyleDefs(297) =   "Splits(0).Columns(64).HeadingStyle:id=45,.parent=12"
         _StyleDefs(298) =   "Splits(0).Columns(64).FooterStyle:id=46,.parent=13"
         _StyleDefs(299) =   "Splits(0).Columns(64).EditorStyle:id=47,.parent=15"
         _StyleDefs(300) =   "Splits(0).Columns(65).Style:id=28,.parent=11"
         _StyleDefs(301) =   "Splits(0).Columns(65).HeadingStyle:id=25,.parent=12"
         _StyleDefs(302) =   "Splits(0).Columns(65).FooterStyle:id=26,.parent=13"
         _StyleDefs(303) =   "Splits(0).Columns(65).EditorStyle:id=27,.parent=15"
         _StyleDefs(304) =   "Splits(0).Columns(66).Style:id=346,.parent=11"
         _StyleDefs(305) =   "Splits(0).Columns(66).HeadingStyle:id=343,.parent=12"
         _StyleDefs(306) =   "Splits(0).Columns(66).FooterStyle:id=344,.parent=13"
         _StyleDefs(307) =   "Splits(0).Columns(66).EditorStyle:id=345,.parent=15"
         _StyleDefs(308) =   "Splits(0).Columns(67).Style:id=342,.parent=11"
         _StyleDefs(309) =   "Splits(0).Columns(67).HeadingStyle:id=339,.parent=12"
         _StyleDefs(310) =   "Splits(0).Columns(67).FooterStyle:id=340,.parent=13"
         _StyleDefs(311) =   "Splits(0).Columns(67).EditorStyle:id=341,.parent=15"
         _StyleDefs(312) =   "Splits(0).Columns(68).Style:id=338,.parent=11"
         _StyleDefs(313) =   "Splits(0).Columns(68).HeadingStyle:id=335,.parent=12"
         _StyleDefs(314) =   "Splits(0).Columns(68).FooterStyle:id=336,.parent=13"
         _StyleDefs(315) =   "Splits(0).Columns(68).EditorStyle:id=337,.parent=15"
         _StyleDefs(316) =   "Splits(0).Columns(69).Style:id=334,.parent=11"
         _StyleDefs(317) =   "Splits(0).Columns(69).HeadingStyle:id=331,.parent=12"
         _StyleDefs(318) =   "Splits(0).Columns(69).FooterStyle:id=332,.parent=13"
         _StyleDefs(319) =   "Splits(0).Columns(69).EditorStyle:id=333,.parent=15"
         _StyleDefs(320) =   "Splits(0).Columns(70).Style:id=330,.parent=11"
         _StyleDefs(321) =   "Splits(0).Columns(70).HeadingStyle:id=327,.parent=12"
         _StyleDefs(322) =   "Splits(0).Columns(70).FooterStyle:id=328,.parent=13"
         _StyleDefs(323) =   "Splits(0).Columns(70).EditorStyle:id=329,.parent=15"
         _StyleDefs(324) =   "Splits(0).Columns(71).Style:id=326,.parent=11"
         _StyleDefs(325) =   "Splits(0).Columns(71).HeadingStyle:id=323,.parent=12"
         _StyleDefs(326) =   "Splits(0).Columns(71).FooterStyle:id=324,.parent=13"
         _StyleDefs(327) =   "Splits(0).Columns(71).EditorStyle:id=325,.parent=15"
         _StyleDefs(328) =   "Splits(0).Columns(72).Style:id=322,.parent=11"
         _StyleDefs(329) =   "Splits(0).Columns(72).HeadingStyle:id=319,.parent=12"
         _StyleDefs(330) =   "Splits(0).Columns(72).FooterStyle:id=320,.parent=13"
         _StyleDefs(331) =   "Splits(0).Columns(72).EditorStyle:id=321,.parent=15"
         _StyleDefs(332) =   "Splits(0).Columns(73).Style:id=318,.parent=11"
         _StyleDefs(333) =   "Splits(0).Columns(73).HeadingStyle:id=315,.parent=12"
         _StyleDefs(334) =   "Splits(0).Columns(73).FooterStyle:id=316,.parent=13"
         _StyleDefs(335) =   "Splits(0).Columns(73).EditorStyle:id=317,.parent=15"
         _StyleDefs(336) =   "Splits(0).Columns(74).Style:id=314,.parent=11"
         _StyleDefs(337) =   "Splits(0).Columns(74).HeadingStyle:id=311,.parent=12"
         _StyleDefs(338) =   "Splits(0).Columns(74).FooterStyle:id=312,.parent=13"
         _StyleDefs(339) =   "Splits(0).Columns(74).EditorStyle:id=313,.parent=15"
         _StyleDefs(340) =   "Splits(0).Columns(75).Style:id=350,.parent=11"
         _StyleDefs(341) =   "Splits(0).Columns(75).HeadingStyle:id=347,.parent=12"
         _StyleDefs(342) =   "Splits(0).Columns(75).FooterStyle:id=348,.parent=13"
         _StyleDefs(343) =   "Splits(0).Columns(75).EditorStyle:id=349,.parent=15"
         _StyleDefs(344) =   "Splits(0).Columns(76).Style:id=310,.parent=11"
         _StyleDefs(345) =   "Splits(0).Columns(76).HeadingStyle:id=307,.parent=12"
         _StyleDefs(346) =   "Splits(0).Columns(76).FooterStyle:id=308,.parent=13"
         _StyleDefs(347) =   "Splits(0).Columns(76).EditorStyle:id=309,.parent=15"
         _StyleDefs(348) =   "Splits(0).Columns(77).Style:id=24,.parent=11"
         _StyleDefs(349) =   "Splits(0).Columns(77).HeadingStyle:id=21,.parent=12"
         _StyleDefs(350) =   "Splits(0).Columns(77).FooterStyle:id=22,.parent=13"
         _StyleDefs(351) =   "Splits(0).Columns(77).EditorStyle:id=23,.parent=15"
         _StyleDefs(352) =   "Named:id=29:Normal"
         _StyleDefs(353) =   ":id=29,.parent=0,.alignment=2"
         _StyleDefs(354) =   "Named:id=30:Heading"
         _StyleDefs(355) =   ":id=30,.parent=29,.alignment=2,.valignment=2,.bgcolor=&H8000000F&"
         _StyleDefs(356) =   ":id=30,.fgcolor=&H80000012&,.wraptext=-1"
         _StyleDefs(357) =   "Named:id=31:Footing"
         _StyleDefs(358) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(359) =   "Named:id=32:Selected"
         _StyleDefs(360) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(361) =   "Named:id=33:Caption"
         _StyleDefs(362) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(363) =   "Named:id=34:HighlightRow"
         _StyleDefs(364) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(365) =   "Named:id=35:EvenRow"
         _StyleDefs(366) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(367) =   "Named:id=36:OddRow"
         _StyleDefs(368) =   ":id=36,.parent=29"
         _StyleDefs(369) =   "Named:id=267:RecordSelector"
         _StyleDefs(370) =   ":id=267,.parent=30"
         _StyleDefs(371) =   "Named:id=270:FilterBar"
         _StyleDefs(372) =   ":id=270,.parent=29"
      End
   End
   Begin VB.PictureBox picPrint 
      AutoRedraw      =   -1  'True
      Height          =   1365
      Index           =   0
      Left            =   10080
      ScaleHeight     =   1305
      ScaleWidth      =   1725
      TabIndex        =   20
      Top             =   6690
      Visible         =   0   'False
      Width           =   1785
   End
   Begin VB.Frame Frame3X 
      Caption         =   "Options"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   10740
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
      Begin VB.CommandButton btnExportX 
         Caption         =   "Export..."
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   2160
         Width           =   975
      End
      Begin VB.CommandButton btnGridSetupX 
         Caption         =   "Grid &Setup"
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   1560
         Width           =   975
      End
      Begin VB.CommandButton btnSamplingX 
         Caption         =   "&Sampling..."
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   960
         Width           =   975
      End
      Begin VB.CommandButton btnPlotX 
         Caption         =   "View &Graph"
         Height          =   375
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Image imgSplitter 
      Height          =   105
      Left            =   420
      MousePointer    =   7  'Size N S
      Top             =   5760
      Width           =   11295
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Enabled         =   0   'False
      Visible         =   0   'False
      Begin VB.Menu mnuFileExport 
         Caption         =   "Export"
      End
      Begin VB.Menu mnuFileGridSetup 
         Caption         =   "Grid Setup"
      End
      Begin VB.Menu mnuFileSampling 
         Caption         =   "Sampling"
      End
   End
   Begin VB.Menu mnuToolS 
      Caption         =   "Tools"
      Enabled         =   0   'False
      Visible         =   0   'False
      Begin VB.Menu mnuToolZool 
         Caption         =   "Zoom"
      End
      Begin VB.Menu mnuZoomOut 
         Caption         =   "Zoom Out"
      End
      Begin VB.Menu mnuToolSep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuToolPan 
         Caption         =   "Pan"
         Begin VB.Menu mnuToolPanLeft 
            Caption         =   "Left"
         End
         Begin VB.Menu mnuToolPanRight 
            Caption         =   "Right"
         End
         Begin VB.Menu mnuToolPanUp 
            Caption         =   "Up"
         End
         Begin VB.Menu mnuToolPanDown 
            Caption         =   "Down"
         End
      End
   End
   Begin VB.Menu mnuLog 
      Caption         =   "Log"
      Enabled         =   0   'False
      Visible         =   0   'False
      Begin VB.Menu mnuLogLoad 
         Caption         =   "Load Log"
      End
      Begin VB.Menu mnuLogDisplay 
         Caption         =   "Display"
      End
   End
End
Attribute VB_Name = "frmWLPressureData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'ARNOLD DEV REMARK
'//ARS-TASK-20111108a : Pressure data line color

'MODIFICATION NOTES:
'Tag = AS-20140421   :  remove outlier point from all existing trends

'201510212 - Erwin
'Modify, add column Delete, move all column to right one order

'20151021 - Erwin
'Add condition for Delete proc


Option Explicit

#If False Then
   Dim index
   Dim Fields
   Dim value
   Dim ID
#End If

'    sRunSeq = lCurrentLoggingRun 'rs_LoggingRuns![WRAuto]
'    sLogSeq = lCurrentLoggingSuite 'rs_LoggingRuns![WRAuto]

Private Const FORM_MIN_WIDTH = 11235
Private Const FORM_MIN_HEIGHT = 7230

Private Const PRN_DATA_CHART = 0
Private Const PRN_DATA_ONLY = 1
Private Const PRN_CHART_ONLY = 2

Private m_IsFormClosing As Boolean

Private bPressureViews As Boolean
Private m_CurViewID As String
Private m_GotProperties As Boolean

Private m_Description As String
Private m_Definitive As Boolean
Private m_DateCreated As String
Private m_UserCreated As String
Private m_DateModified As String
Private m_UserIDCreated As String

Private dblRigRT As Double
Private dblRigRT_SI As Double

Private mvarAllowDragLines As Boolean
Dim bAutoScale As Boolean

Dim bLoading As Boolean

Dim lCurrentLoggingSuite As String
Dim lCurrentLoggingRun As String
Dim lCurrentType As String 'sumber data dari wireline atau lwd (Header) untuk Pressure Data
Dim sSuiteNo As String
Dim sRunNo As String

Public sRunSeq As String
Public sLogSeq As String
Public CurrentType As String 'Type apakah sumber data dari wireline atau lwd (Header) Passing ke SetupGrid, Select Well and ViewSelect

Public lWPDAuto As String
Dim rs As ADODB.Recordset
Dim rs_Pressures As ADODB.Recordset
Dim rcSet As ADODB.Recordset
Public GridSettings As Variant

Dim rsGraph As ADODB.Recordset

'Dim db As DAO.Database
Dim DataChanged As Boolean
 
'UOM Conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim fNames() As Variant
Dim fCols() As Variant
Dim fmt() As Variant
Dim fmtTamb() As Variant
Dim fEdit As Variant

Dim mbMoving As Boolean

Dim sglSplitMinLimit As Double, sglSplitMaxLimit As Double
Dim sglGraphSplitMinLimit As Double, sglGraphSplitMaxLimit As Double

Private sngLASVersion As Double
Private sLASDelim As String
Private bLASWrap As Boolean
Private nlCurveCount As Long

Dim Xformation As XArrayDB

Dim bInTimePicker As Boolean
Private sSelectIDArr() As String
Public sSelectID As String
Public sStatusFilter As String

Private oRSSurvey As ADODB.Recordset
Private oUOMSurvey As PDSIUOM.UOM

Dim oFrmDataViewer As frmWLPressureDataViewer
   
Private m_DrawFromLoadView As Boolean

Private m_GroupSeries As Integer '0-Well,1-Suite,2-Suite,3-Run

Private m_DataHasChanged As Boolean

Private bOKToGrag As Boolean
Private bOkToDrag As Boolean
Private bWriteOK As Boolean

Private colColumnStatus() As Boolean

'Private sKey() As String

'Private Coll As New Collection

'

'Private Sub TempLog(sMsg As String)
' On Error Resume Next
'    Open "MartinLog.txt" For Append As #1
'    Print #1, sMsg
'    Close 1
'
'End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim bm As Variant
    Dim X As Variant
    'TempLog "GetUserData"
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
        bm = rs_Pressures.Bookmark
        On Error GoTo err_handler
        
        On Error Resume Next
        rs_Pressures.AbsolutePosition = index
        rs.AbsolutePosition = index
        On Error GoTo err_handler
      
        If rs_Pressures.BOF Or rs_Pressures.EOF Then
            GetUserData = Null
        Else
        
         Select Case Col
'            Case 47
'              GetUserData = rs_Pressures.fields("Run_Number").value
            Case 77
              GetUserData = rs_Pressures.Fields("Run_Number").value
            Case 0
              GetUserData = rs_Pressures!Pretest_Number
            Case 1
              GetUserData = rs_Pressures!Programmed_Number
            Case 2
              GetUserData = rs_Pressures![Mini_pretest_Number]
              
        '   UOM conversion
            'Case 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, 20, 21, 22, 23, 36, 37, 40, 41, 47, 50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 72, 73, 74, 75, 76, 48, 49, 51, 52
            Case 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, 20, 21, 22, 23, 36, 37, 40, 41, 47, 50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 75, 76, 48, 49, 51, 52
            ' Set fld = rs_Pressures.Fields(Getfld(Col))
            ' X = cu.getX(stbl, fld.Name, fld.Value)
              Set fld = rs.Fields(Getfld(Col))
              GetUserData = Format(fld.value, Getfmt(Col))
            
            'YFC 20251020 == Add Cloumn 72 InitialFormationEMW, 73 RepeatFormationEMW1, 74 RepeatFormationEMW2
            Case 72 To 74
               GetUserData = Format$(CalculateEMW(Col), "0.00")
            
            Case 78 To 82 'EMW HydroB4a,HydroB4g,FSIP,HydroAftera,HydroAfterg
               'FSIP based on TVDSS otherwise based on TVDRT
               GetUserData = Format$(CalculateEMW(Col), "0.00")
            
            '5-Pretest_Depth_TVDSS
            '9-Hydrostatic_before_psia
            Case 7
              GetUserData = rs_Pressures![FTAuto]
            Case 8
              GetUserData = _
                Format(rs_Pressures!Set_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 11
              GetUserData = _
                Format(rs_Pressures!Start_DD_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 14
              GetUserData = rs_Pressures!Time_Fill_up
            Case 17
              GetUserData = _
                Format(rs_Pressures!Start_Shut_in_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 19
              GetUserData = _
                Format(rs_Pressures!End_Shut_in_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 24
              GetUserData = rs_Pressures![Comments]
            Case 25
              GetUserData = rs_Pressures!Sample_Taken
            Case 26
              GetUserData = rs_Pressures!Gas_Point
            Case 27
              GetUserData = rs_Pressures![Gas_Series]
            Case 28
              GetUserData = rs_Pressures!Oil_Point
            Case 29
              GetUserData = rs_Pressures![Oil_Series]
            Case 30
              GetUserData = rs_Pressures!Water_Point
            Case 31
              GetUserData = rs_Pressures![Water_Series]
            Case 32
              GetUserData = rs_Pressures!Outlier_Point
            Case 33
              GetUserData = rs_Pressures![Outlier_Series]
            Case 34
              GetUserData = _
                Format(rs_Pressures!Start_Pumpout_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 35
              GetUserData = _
                Format(rs_Pressures!End_Pumpout_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
             Case 38
              GetUserData = rs_Pressures!OFA_Colour
            Case 39
              GetUserData = rs_Pressures!OFA_Fluid_Type
            Case 42
              GetUserData = rs_Pressures!Variable_Throttle
            Case 43
              GetUserData = rs_Pressures!Throttle_setting
            Case 44
              GetUserData = _
                Format(rs_Pressures!Open_To_Chamber_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 45
              GetUserData = _
                Format(rs_Pressures!Seal_Chamber_Time, "dd-Mmm-yyyy HH:mm") ' "DD-Mmm-YYYY hh:mm AM/PM")
            Case 46
               If Not IsNull(rs_Pressures.Fields("Pretest_Result").value) Then
                  GetUserData = rs_Pressures.Fields("Pretest_Result").value
               Else
                  GetUserData = ""
               End If
               
               
'              fCols = Array(3, 4, 5, 6, 9, 10, 12, 13, 15, 16, _
'               18, 20, 21, 22, 23, 36, 37, 40, 41, 47, _
'               54, 55, 56, 57, 58, 59, 60, 61, 62, 63, _
'               64, 65, 72, 73, 74, 75, 76, 50, 53)
               
'            Case 47
'               GetUserData = Format(rs_Pressures.fields("WellDeviation").value, GetfmtTamb(Col))
               
'               If Not IsNull(rs_Pressures!WellDeviation) Then
'                  GetUserData = rs_Pressures.fields("WellDeviation").value
'               Else
'                  GetUserData = ""
'               End If
               
'            Case 48
'               If Not IsNull(rs_Pressures!PretestRate1) Then
'                  GetUserData = rs_Pressures.fields("PretestRate1").value
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 49
'               If Not IsNull(rs_Pressures!PretestVol1) Then
'                  GetUserData = rs_Pressures.fields("PretestVol1").value
'               Else
'                  GetUserData = ""
'               End If
               
'            Case 50
'               If Not IsNull(rs_Pressures!PretestDuration1) Then
'                  GetUserData = Format(rs_Pressures.fields("PretestDuration1").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
               
'            Case 51
'               If Not IsNull(rs_Pressures!PretestRate2) Then
'                  GetUserData = rs_Pressures.fields("PretestRate2").value
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 52
'               If Not IsNull(rs_Pressures!PretestVol2) Then
'                  GetUserData = rs_Pressures.fields("PretestVol2").value
'               Else
'                  GetUserData = ""
'               End If
               
'            Case 53
'               If Not IsNull(rs_Pressures!PretestDuration2) Then
'                  GetUserData = Format(rs_Pressures.fields("PretestDuration2").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 54
'               If Not IsNull(rs_Pressures!AnnualPressureBefore) Then
'                  GetUserData = Format(rs_Pressures.fields("AnnualPressureBefore").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 55
'               If Not IsNull(rs_Pressures!AnnualPressureAfter) Then
'                  GetUserData = Format(rs_Pressures.fields("AnnualPressureAfter").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 56
'               If Not IsNull(rs_Pressures!InitialDrawDownPressure) Then
'                  GetUserData = Format(rs_Pressures.fields("InitialDrawDownPressure").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 57
'               If Not IsNull(rs_Pressures!RepeatDrawDownPressure1) Then
'                  GetUserData = Format(rs_Pressures.fields("RepeatDrawDownPressure1").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 58
'               If Not IsNull(rs_Pressures!RepeatDrawDownPressure2) Then
'                  GetUserData = Format(rs_Pressures.fields("RepeatDrawDownPressure2").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 59
'               If Not IsNull(rs_Pressures!TotalTestTime) Then
'                  GetUserData = Format(rs_Pressures.fields("TotalTestTime").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 60
'               If Not IsNull(rs_Pressures!TimeSinceDrilled) Then
'                  GetUserData = Format(rs_Pressures.fields("TimeSinceDrilled").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'
'
'
'           Case 61
'               If Not IsNull(rs_Pressures!MudWeight) Then
'                  GetUserData = Format(rs_Pressures.fields("MudWeight").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 62
'               If Not IsNull(rs_Pressures!FinalTemperature) Then
'                  GetUserData = Format(rs_Pressures.fields("FinalTemperature").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 63
'               If Not IsNull(rs_Pressures!SixSecSlope) Then
'                  GetUserData = Format(rs_Pressures.fields("SixSecSlope").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 64
'               If Not IsNull(rs_Pressures!ProbeOrientation) Then
'                  GetUserData = Format(rs_Pressures.fields("ProbeOrientation").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 65
'               If Not IsNull(rs_Pressures!CirculationRate) Then
'                  GetUserData = Format(rs_Pressures.fields("CirculationRate").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
               
            Case 66
               If Not IsNull(rs_Pressures!PumpStatus) Then
                  GetUserData = rs_Pressures.Fields("PumpStatus").value
               Else
                  GetUserData = ""
               End If
               
            Case 67
               If Not IsNull(rs_Pressures!TestType) Then
                  GetUserData = rs_Pressures.Fields("TestType").value
               Else
                  GetUserData = ""
               End If
               
            Case 68
               If Not IsNull(rs_Pressures!QualityBitBestTest) Then
                  GetUserData = rs_Pressures.Fields("QualityBitBestTest").value
               Else
                  GetUserData = ""
               End If
               
            Case 69
               If Not IsNull(rs_Pressures!NumberBestTest) Then
                  GetUserData = rs_Pressures.Fields("NumberBestTest").value
               Else
                  GetUserData = ""
               End If
               
            Case 70
               If Not IsNull(rs_Pressures!TestTypeRemark) Then
                  GetUserData = rs_Pressures.Fields("TestTypeRemark").value
               Else
                  GetUserData = ""
               End If
               
               
               
               
               
            Case 71
               If Not IsNull(rs_Pressures!ResultRemark) Then
                  GetUserData = rs_Pressures.Fields("ResultRemark").value
               Else
                  GetUserData = ""
               End If
               
'            Case 72
'               If Not IsNull(rs_Pressures!InitialFormationEMW) Then
'                  GetUserData = Format(rs_Pressures.fields("InitialFormationEMW").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 73
'               If Not IsNull(rs_Pressures!RepeatFormationEMW1) Then
'                  GetUserData = Format(rs_Pressures.fields("RepeatFormationEMW1").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 74
'               If Not IsNull(rs_Pressures!RepeatFormationEMW2) Then
'                  GetUserData = Format(rs_Pressures.fields("RepeatFormationEMW2").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 75
'               If Not IsNull(rs_Pressures!RepeateFormationPressure1) Then
'                  GetUserData = Format(rs_Pressures.fields("RepeateFormationPressure1").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
'
'            Case 76
'               If Not IsNull(rs_Pressures!RepeateFormationPressure2) Then
'                  GetUserData = Format(rs_Pressures.fields("RepeateFormationPressure2").value, GetfmtTamb(Col))
'               Else
'                  GetUserData = ""
'               End If
               
            Case 83
              GetUserData = rs_Pressures!WPDAuto
            Case Else
              'this should not have happened!
         End Select
        
        End If

        On Error Resume Next
        rs_Pressures.Bookmark = bm
        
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

Private Function GetDataGridIndex(ByVal ColumnName As String) As Variant()
   Dim intIndex() As Variant
   Select Case UCase$(ColumnName)
      Case "RUN_NUMBER":
         intIndex = Array(77)
      Case "PRETEST_NUMBER":
         intIndex = Array(0)
      Case "PROGRAMMED_NUMBER":
         intIndex = Array(1)
      Case "MINI_PRETEST_NUMBER":
         intIndex = Array(2)
      Case "PROGRAMMED_DEPTH_MD":
         intIndex = Array(4)
      Case "PRETEST_DEPTH_TVDSS":
         intIndex = Array(5)
      Case "PROGRAMMED_DEPTH_TVDSS":
         intIndex = Array(6)
      Case "FTAUTO":
         intIndex = Array(7)
      Case "SET_TIME":
         intIndex = Array(8)
      Case "HYDROSTATIC_BEFORE_PSIA":
         intIndex = Array(9, 78)
      Case "HYDROSTATIC_BEFORE_PSIG":
         intIndex = Array(10, 79)
      Case "START_DD_TIME":
         intIndex = Array(11)
      Case "DRAW_DOWN_VOLUME":
         intIndex = Array(12)
      Case "IFP_PSIA":
         intIndex = Array(13)
      Case "TIME_FILL_UP":
         intIndex = Array(14)
      Case "FFP_PSIA":
         intIndex = Array(15)
      Case "ISIP_PSIA":
         intIndex = Array(16)
      Case "START_SHUT_IN_TIME":
         intIndex = Array(17)
      Case "END_SHUT_IN_TIME":
         intIndex = Array(19)
      Case "HYDROSTATIC_AFTER_PSIA":
         intIndex = Array(21, 81)
      Case "HYDROSTATIC_AFTER_PSIG":
         intIndex = Array(22, 82)
      Case "MOBILITY":
         intIndex = Array(23)
      Case "COMMENTS":
         intIndex = Array(24)
      Case "SAMPLE_TAKEN":
         intIndex = Array(25)
      Case "GAS_POINT":
         intIndex = Array(26)
      Case "GAS_SERIES":
         intIndex = Array(27)
      Case "OIL_POINT":
         intIndex = Array(28)
      Case "OIL_SERIES":
         intIndex = Array(29)
      Case "WATER_POINT":
         intIndex = Array(30)
      Case "WATER_SERIES":
         intIndex = Array(31)
      Case "OUTLIER_POINT":
         intIndex = Array(32)
      Case "OUTLIER_SERIES":
         intIndex = Array(33)
      Case "START_PUMPOUT_TIME":
         intIndex = Array(34)
      Case "END_PUMPOUT_TIME":
         intIndex = Array(35)
      Case "MINIMUM_PRESSURE_PSIA":
         intIndex = Array(36)
      Case "VOLUME_PUMPED":
         intIndex = Array(37)
      Case "OFA_COLOUR":
         intIndex = Array(38)
      Case "OFA_FLUID_TYPE":
         intIndex = Array(39)
      Case "RESISTIVITY_INITIAL":
         intIndex = Array(40)
      Case "RESISTIVITY_END":
         intIndex = Array(41)
      Case "VARIABLE_THROTTLE":
         intIndex = Array(42)
      Case "THROTTLE_SETTING":
         intIndex = Array(43)
      Case "OPEN_TO_CHAMBER_TIME":
         intIndex = Array(44)
      Case "SEAL_CHAMBER_TIME":
         intIndex = Array(45)
      Case "PRETEST_RESULT":
         intIndex = Array(46)
      Case "FSIP_PSIA":
         intIndex = Array(50, 80)
      Case "PUMPSTATUS":
         intIndex = Array(66)
      Case "TESTTYPE":
         intIndex = Array(67)
      Case "QUALITYBITBESTTEST":
         intIndex = Array(68)
      Case "NUMBERBESTTEST":
         intIndex = Array(69)
      Case "TESTTYPEREMARK":
         intIndex = Array(70)
      Case "RESULTREMARK":
         intIndex = Array(71)
      Case "WPDAUTO":
         intIndex = Array(83)
      Case "PRETEST_DEPTH_MD":
         intIndex = Array(3)
      Case "GAUGE_TEMPERATURE":
         intIndex = Array(20)
      Case "WELLDEVIATION":
         intIndex = Array(47)
      Case "PRETESTRATE1":
         intIndex = Array(48)
      Case "PRETESTVOL1":
         intIndex = Array(49)
      Case "PRETESTDURATION1":
         intIndex = Array(50)
      Case "PRETESTRATE2":
         intIndex = Array(51)
      Case "PRETESTVOL2":
         intIndex = Array(52)
      Case "PRETESTDURATION2":
         intIndex = Array(53)
      Case "ANNUALPRESSUREBEFORE":
         intIndex = Array(54)
      Case "ANNUALPRESSUREAFTER":
         intIndex = Array(55)
      Case "INITIALDRAWDOWNPRESSURE":
         intIndex = Array(56)
      Case "REPEATDRAWDOWNPRESSURE1":
         intIndex = Array(57)
      Case "REPEATDRAWDOWNPRESSURE2":
         intIndex = Array(58)
      Case "TOTALTESTTIME":
         intIndex = Array(59)
      Case "TIMESINCEDRILLED":
         intIndex = Array(60)
      Case "MUDWEIGHT":
         intIndex = Array(61)
      Case "FINALTEMPERATURE":
         intIndex = Array(62)
      Case "SIXSECSLOPE":
         intIndex = Array(63)
      Case "PROBEORIENTATION":
         intIndex = Array(64)
      Case "CIRCULATIONRATE":
         intIndex = Array(65)
      Case "INITIALFORMATIONEMW":
         intIndex = Array(72)
      Case "REPEATFORMATIONEMW1":
         intIndex = Array(73)
      Case "REPEATFORMATIONEMW2":
         intIndex = Array(74)
      Case "REPEATEFORMATIONPRESSURE1":
         intIndex = Array(75)
      Case "REPEATEFORMATIONPRESSURE2":
         intIndex = Array(76)
      'Case "GAS_SERIES_NAME":
      'Case "OIL_SERIES_NAME":
      'Case "WATER_SERIES_NAME":
      'Case "OUTLIER_SERIES_NAME":
      'Case "OIL_GRADIENT":
      'Case "OIL_GRADIENT_SERIES":
      'Case "GAS_GRADIENT":
      'Case "GAS_GRADIENT_SERIES":
      'Case "WATER_GRADIENT":
      'Case "WATER_GRADIENT_SERIES":
      'Case "HYDRO_GRADIENT":
      
      Case Else:
         intIndex = Array()
   End Select
   
   GetDataGridIndex = intIndex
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

Private Function GetfmtTamb(icol As Integer) As String
  Dim i As Integer
   
  GetfmtTamb = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      GetfmtTamb = fmtTamb(i - 19)
      Exit Function
    End If
  Next
  
End Function

Private Function CheckSamples() As Long
On Error GoTo err_handler

  
' Dim dbTemp As adodb.Database
  Dim sSql As String
  Dim rpos As Long
  
  rpos = IndexFromBookmark(dbgPressures.getBookmark(0), 0)
  
  If rpos >= abs_Start Then
      rs_Pressures.AbsolutePosition = rpos
  Else
      CheckSamples = 0
      Exit Function
  End If

  CheckSamples = 0
    
  If rs_Pressures.State <> adStateOpen Then Exit Function
  If rs_Pressures.RecordCount = 0 Then Exit Function
   
   
  lWPDAuto = rs_Pressures![WPDAuto]
  
  sSql = "SELECT count([SampleNumber]) as CountOfSamples From Wireline_Sample_Table" _
      & " WHERE (Wireline_Sample_Table.WPDAuto = " & SqlChar(lWPDAuto) & ")"
    
 'Set rcSet = db.OpenRecordset(sSQL, dbOpenForwardOnly)
  Set rcSet = New ADODB.Recordset    'used by CheckSamples function
  rcSet.CursorLocation = adUseClient
  RWEB_Open
  rcSet.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rcSet.ActiveConnection = Nothing
  RWEB_Close
      
  If rcSet.EOF Then
    CheckSamples = 0
  Else
    CheckSamples = IIf(IsNull(rcSet![CountOfSamples]), 0, rcSet![CountOfSamples])
  End If
  
  rcSet.Close
  Set rcSet = Nothing
  
    
exit_function:
   RWEB_Close
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".CheckSamples"
  Resume Next 'exit_function
  
End Function


Private Function DeleteRow(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.
Dim bInTran As Boolean
Dim lErr As Long
Dim sErr As String
Dim i As Long, index As Long
Dim j As Integer

   On Error GoTo err_handler

   'Figure out which row index the bookmark refers to
   index = IndexFromBookmark(Bookmark, 0)
    
   If index < abs_Start Or index >= MaxRow + abs_Start Then
      ' Row index is invalid, so exit the delete,
      ' indicating failure.
      DeleteRow = False
      Exit Function
   End If
    
    
   rs_Pressures.AbsolutePosition = index
   rs.AbsolutePosition = index
   
   RWEB_Open
   cnRweb.BeginTrans
   bInTran = True
    
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      NavDeleteForeignKey "Wireline_Pressure_Data_Table", rs_Pressures.Fields("WPDAuto").value, 0, False, False
   End If
   
   'If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
      rs_Pressures.Delete
      rs.Delete
   'Else
   '   cnRweb.Execute "DELETE FROM Wireline_Pressure_Data_Table WHERE WPDAuto=" & SqlChar(rs_Pressures.Fields("WPDAuto").Value)
   'End If
   
   cnRweb.CommitTrans
   bInTran = False
   RWEB_Close
   


   DataChanged = True
   DoUpdateBatch

   DeleteRow = True

   'Decrement the number of rows in the dataset
   MaxRow = MaxRow - 1

   'Calibrate scroll bars based on new dataset size
   dbgPressures.ApproxCount = MaxRow
   
exit_function:
   Set rs_Pressures.ActiveConnection = Nothing
   Exit Function
  
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   If bInTran Then
      cnRweb.RollbackTrans
      bInTran = False
   End If
   
   LogError lErr, sErr, Me.Name & ".DeleteRow"
   Resume exit_function
  
End Function


Private Sub DoUpdateBatch()
On Error GoTo err_handler

    If DataChanged Then
        RWEB_Open
        Set rs_Pressures.ActiveConnection = cnRweb
        rs_Pressures.UpdateBatch
        Set rs_Pressures.ActiveConnection = Nothing
        RWEB_Close
    End If

'    btnExport.Enabled = rs_Pressures.RecordCount > 0
   tbrWireline.Buttons("Export").Enabled = rs_Pressures.RecordCount > 0
   tbrWireline.Buttons("Export").Enabled = False
   tbrWireline.Buttons("Export").Visible = False
    
'    btnPlot.Enabled = rs_Pressures.RecordCount > 0
    tbrWireline.Buttons("Graph").Enabled = rs_Pressures.RecordCount > 0
    If rs_Pressures.RecordCount = 0 Then
'      btnSampling.Enabled = False
      tbrWireline.Buttons("Sampling").Enabled = False
    End If
    
exit_sub:
   DataChanged = False
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoUpdateBatch"
   Err.Clear
   Unload Me
  
End Sub


Private Function GetNewBookmark() As Variant
    'templog "GetNewBookmark"

  Dim NewWPDAuto As String

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
    
' Add a new row to the dataset
    rs_Pressures.AddNew
    rs.AddNew

On Error Resume Next
TryAgain:
    NewWPDAuto = CreateGUID
    rs_Pressures![WPDAuto] = NewWPDAuto
    If Err.Number = -2147217887 Then
      Err.Clear
      GoTo TryAgain
    End If
    rs![WPDAuto] = NewWPDAuto
On Error GoTo err_handler
    
    rs_Pressures![WRAuto] = frmWLPressureHeader.lCurrentLoggingRun
    rs![WRAuto] = frmWLPressureHeader.lCurrentLoggingRun
    
 '  rs_Pressures![well sequence] = WellID
    rs_Pressures.Update
    rs.Update
    DoUpdateBatch
    DataChanged = True
'
' Calibrate the scroll bars based on the new dataset
' size.
    dbgPressures.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function
      
End Function
Private Sub SetupGridColumns(GridSettings As Variant)
    'templog "SetupGridColumns"
  
  Dim i As Long
  
  On Error GoTo err_handler
  
' use settings file to see what columns were previously set as hidden.
' "AppName", "Section", "Key", "Setting"
  OpenSettingsRS sLocalPath
  
  If lCurrentType = SWIRELINE Then
      GridSettings = GetSettingsFromRS(App.Title, "Pressure Data Grid", "Visible")
  ElseIf lCurrentType = SLWD Then
      GridSettings = GetSettingsFromRS(App.Title, "LWD Pressure Data Grid", "Visible")
  End If
      
      
  
      
  If IsEmpty(GridSettings) Then
     With dbgPressures
'         'Jika Setting di RWEBConfig.adtg tidak ada pressure data grid, Visible Maka Munculkan Secara Default
'         If lCurrentType = "WIRELINEP" Then
'            Call visibleGridColoumn(False)
'         ElseIf lCurrentType = "LWDP" Then
'            Call visibleGridColoumn(True)
'         End If
     
       ReDim GridSettings(0 To 3, 0 To .Columns.Count - 1)
       For i = 0 To .Columns.Count - 1
         'GridSettings(3, i) = 1                        'set visible to true
         GridSettings(2, i) = "Visible"                'key
         If lCurrentType = SWIRELINE Then
             GridSettings(1, i) = "Pressure Data Grid"
         ElseIf lCurrentType = SLWD Then
             GridSettings(1, i) = "LWD Pressure Data Grid"
         End If
         'GridSettings(1, i) = "Pressure Data Grid"     'section
         GridSettings(0, i) = App.Title                'this app
         
         If lCurrentType = SWIRELINE Then
             If (i = 1) Or (i = 2) Or (i = 4) Or (i = 6) Or (i = 9) Or (i = 10) Or (i = 11) Or (i = 12) Or (i = 13) Or (i = 14) Or (i = 15) Or _
                (i = 17) Or (i = 19) Or (i = 20) Or (i = 21) Or (i = 22) Or (i = 25) Or (i = 26) Or (i = 27) Or (i = 28) Or (i = 29) Or _
                (i = 30) Or (i = 31) Or (i = 32) Or (i = 33) Or (i = 34) Or (i = 35) Or (i = 36) Or (i = 37) Or (i = 38) Or (i = 39) Or _
                (i = 40) Or (i = 41) Or (i = 42) Or (i = 43) Or (i = 44) Or (i = 45) Or (i = 46) Or _
                (i = 78) Or (i = 79) Or (i = 80) Or (i = 81) Or (i = 82) Then
                
                '.Columns(i).Visible = True
                GridSettings(3, i) = 1
             ElseIf (i = 47) Or (i = 48) Or (i = 49) Or (i = 50) Or (i = 51) Or (i = 52) Or (i = 53) Or (i = 54) Or (i = 55) Or (i = 56) Or _
                (i = 57) Or (i = 58) Or (i = 59) Or (i = 60) Or (i = 61) Or (i = 62) Or (i = 63) Or (i = 64) Or (i = 65) Or (i = 66) Or _
                (i = 67) Or (i = 68) Or (i = 69) Or (i = 70) Or (i = 71) Or (i = 72) Or (i = 73) Or (i = 74) Or (i = 75) Or (i = 76) Then
               
               '.Columns(i).Visible = False
               GridSettings(3, i) = 0
             Else
               GridSettings(3, i) = 1
             End If
         ElseIf lCurrentType = SLWD Then
             If (i = 1) Or (i = 2) Or (i = 4) Or (i = 6) Or (i = 9) Or (i = 10) Or (i = 11) Or (i = 12) Or (i = 13) Or (i = 14) Or (i = 15) Or _
                (i = 17) Or (i = 19) Or (i = 20) Or (i = 21) Or (i = 22) Or (i = 25) Or (i = 26) Or (i = 27) Or (i = 28) Or (i = 29) Or _
                (i = 30) Or (i = 31) Or (i = 32) Or (i = 33) Or (i = 34) Or (i = 35) Or (i = 36) Or (i = 37) Or (i = 38) Or (i = 39) Or _
                (i = 40) Or (i = 41) Or (i = 42) Or (i = 43) Or (i = 44) Or (i = 45) Or (i = 46) Or _
                (i = 78) Or (i = 79) Or (i = 80) Or (i = 81) Or (i = 82) Then
                
                '.Columns(i).Visible = False
                GridSettings(3, i) = 0
             ElseIf (i = 47) Or (i = 48) Or (i = 49) Or (i = 50) Or (i = 51) Or (i = 52) Or (i = 53) Or (i = 54) Or (i = 55) Or (i = 56) Or _
                (i = 57) Or (i = 58) Or (i = 59) Or (i = 60) Or (i = 61) Or (i = 62) Or (i = 63) Or (i = 64) Or (i = 65) Or (i = 66) Or _
                (i = 67) Or (i = 68) Or (i = 69) Or (i = 70) Or (i = 71) Or (i = 72) Or (i = 73) Or (i = 74) Or (i = 75) Or (i = 76) Then
               
               '.Columns(i).Visible = True
               GridSettings(3, i) = 1
             Else
               GridSettings(3, i) = 1
             End If
         
         End If
       Next
     End With
     
     If lCurrentType = SWIRELINE Then
          UpdateSettingsInRS GridSettings, App.Title, "Pressure Data Grid", "Visible"
      ElseIf lCurrentType = SLWD Then
          UpdateSettingsInRS GridSettings, App.Title, "LWD Pressure Data Grid", "Visible"
      End If
     'UpdateSettingsInRS GridSettings, App.Title, "Pressure Data Grid", "Visible"
     SaveSettingsRS
     CloseSettingsRS
  End If
     
  With dbgPressures
     For i = 0 To .Columns.Count - 1
       If UBound(GridSettings, 2) < (.Columns.Count - 1) Then
         ReDim Preserve GridSettings(3, i)
         GridSettings(3, i) = 1                        'set visible to true
         GridSettings(2, i) = "Visible"                'key
         If lCurrentType = SWIRELINE Then
             GridSettings(1, i) = "Pressure Data Grid"
         ElseIf lCurrentType = SLWD Then
             GridSettings(1, i) = "LWD Pressure Data Grid"
         End If
         'GridSettings(1, i) = "Pressure Data Grid"     'section
         GridSettings(0, i) = App.Title                'this app
       End If
       
'       If (i = 25) Then
'         MsgBox (CStr(GridSettings(3, i)))
'       End If
       
       .Columns(i).Visible = (CLng(CStr(GridSettings(3, i))) = 1)
       
       If (i = 5) Or (i = 18) Then 'Or (i = 21) Then
         .Columns(i).Visible = True
       End If
       
      
      
      If .Columns(i).Caption = "Gas Series" Then .Columns(i).Visible = False
      If .Columns(i).Caption = "Oil Series" Then .Columns(i).Visible = False
      If .Columns(i).Caption = "Water Series" Then .Columns(i).Visible = False
      If .Columns(i).Caption = "Outlier Series" Then .Columns(i).Visible = False
'       If .Columns(i).Caption = "OFA Colour" Then .Columns(i).Visible = False
'       If .Columns(i).Caption = "OFA Fluid Type" Then .Columns(i).Visible = False
     
     Next i
  End With
  
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetupGridColumns"
  Resume Next 'exit_sub
  
End Sub

Private Function StoreUserData(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    'templog "StoreUSerData"
    On Error GoTo err_handler
    
    Dim index As Long
    Dim X As Variant
    Dim fNAME As String
    
' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData = False
    Else
       
       rs_Pressures.AbsolutePosition = index
       rs.AbsolutePosition = index
   '   rs_Pressures.Edit
     
       Select Case Col
            Case 0
              rs_Pressures!Pretest_Number = IIf(Len(Userval) = 0, Null, Userval)
            Case 1
              rs_Pressures!Programmed_Number = IIf(Len(Userval) = 0, Null, Userval)
            Case 2
              rs_Pressures![Mini_pretest_Number] = IIf(Len(Userval) = 0, Null, Left$(Userval, 5))
              
        '   UOM conversion
            'Case 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, 20, 21, 22, 23, 36, 37, 40, 41, 47, 50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 72, 73, 74, 75, 76, 48, 49, 51, 52
            Case 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, 20, 21, 22, 23, 36, 37, 40, 41, 47, 50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 75, 76, 48, 49, 51, 52
              fNAME = Getfld(Col)
              Set fld = rs_Pressures.Fields(fNAME)
              X = Userval
              If Len(Userval) = 0 Then
               rs_Pressures.Fields(fNAME).value = Null
               rs.Fields(fNAME).value = Null
              Else
               Dim aDbl As Double
               aDbl = 0
               aDbl = cu.storeY(stbl, fld.Name, X)
               rs_Pressures.Fields(fNAME).value = aDbl 'CLng(aDbl) 'cu.storeY(stbl, fld.Name, Val(X))
               rs.Fields(fNAME).value = Userval
              End If
            Case 7
              rs_Pressures![FTAuto] = IIf(Len(Userval) = 0, Null, Userval)
            Case 8
              rs_Pressures!Set_Time = IIf(Len(Userval) = 0, Null, Userval)
           
            Case 11
              rs_Pressures!Start_DD_Time = IIf(Len(Userval) = 0, Null, Userval)
            
            Case 14
              rs_Pressures!Time_Fill_up = IIf(Len(Userval) = 0, Null, Userval)
            
            Case 17
              rs_Pressures!Start_Shut_in_Time = IIf(Len(Userval) = 0, Null, Userval)
            
            Case 19
              rs_Pressures!End_Shut_in_Time = IIf(Len(Userval) = 0, Null, Userval)
      
              'rs_Pressures.Fields("").Value = IIf(Len(Userval) = 0, Null, Userval)
            Case 24
              rs_Pressures![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            Case 25
              rs_Pressures!Sample_Taken = IIf(Len(Userval) = 0, 0, Userval)
              rs!Sample_Taken = IIf(Len(Userval) = 0, 0, Userval)
            Case 26
              rs_Pressures!Gas_Point = IIf(Len(Userval) = 0, 0, Userval)
              rs!Gas_Point = IIf(Len(Userval) = 0, 0, Userval)
            Case 27
              rs_Pressures![Gas_Series] = IIf(Len(Userval) = 0, Null, Userval)
            Case 28
              rs_Pressures!Oil_Point = IIf(Len(Userval) = 0, 0, Userval)
              rs!Oil_Point = IIf(Len(Userval) = 0, 0, Userval)
            Case 29
              rs_Pressures![Oil_Series] = IIf(Len(Userval) = 0, Null, Userval)
            Case 30
              rs_Pressures!Water_Point = IIf(Len(Userval) = 0, 0, Userval)
              rs!Water_Point = IIf(Len(Userval) = 0, 0, Userval)
            Case 31
              rs_Pressures![Water_Series] = IIf(Len(Userval) = 0, Null, Userval)
            Case 32
              rs_Pressures!Outlier_Point = IIf(Len(Userval) = 0, 0, Userval)
              rs!Outlier_Point = IIf(Len(Userval) = 0, 0, Userval)
            Case 33
              rs_Pressures![Outlier_Series] = IIf(Len(Userval) = 0, Null, Userval)
            Case 34
              rs_Pressures!Start_Pumpout_Time = IIf(Len(Userval) = 0, Null, Userval)
            Case 35
              rs_Pressures!End_Pumpout_Time = IIf(Len(Userval) = 0, Null, Userval)
            Case 38
              rs_Pressures!OFA_Colour = IIf(Len(Userval) = 0, Null, Userval)
            Case 39
              rs_Pressures!OFA_Fluid_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 42
              rs_Pressures!Variable_Throttle = IIf(Len(Userval) = 0, Null, Userval)
            Case 43
              rs_Pressures!Throttle_setting = IIf(Len(Userval) = 0, Null, Userval)
            Case 44
              rs_Pressures!Open_To_Chamber_Time = IIf(Len(Userval) = 0, Null, Userval)
            Case 45
              rs_Pressures!Seal_Chamber_Time = IIf(Len(Userval) = 0, Null, Userval)
            Case 46
              rs_Pressures.Fields("Pretest_Result") = IIf(Len(Userval) = 0, "", Userval)
              
              
'            Case 47
'              rs_Pressures.fields("WellDeviation") = IIf(Len(Userval) = 0, "", Userval)
'            Case 48
'              rs_Pressures.fields("PretestRate1") = IIf(Len(Userval) = 0, "", Userval)
'            Case 49
'              rs_Pressures.fields("PretestVol1") = IIf(Len(Userval) = 0, "", Userval)
'            Case 50
'              rs_Pressures.fields("PretestDuration1") = IIf(Len(Userval) = 0, "", Userval)
'            Case 51
'              rs_Pressures.fields("PretestRate2") = IIf(Len(Userval) = 0, "", Userval)
'            Case 52
'              rs_Pressures.fields("PretestVol2") = IIf(Len(Userval) = 0, "", Userval)
'            Case 53
'              rs_Pressures.fields("PretestDuration2") = IIf(Len(Userval) = 0, "", Userval)
'            Case 54
'              rs_Pressures.fields("AnnualPressureBefore") = IIf(Len(Userval) = 0, "", Userval)
'            Case 55
'              rs_Pressures.fields("AnnualPressureAfter") = IIf(Len(Userval) = 0, "", Userval)
'            Case 56
'              rs_Pressures.fields("InitialDrawDownPressure") = IIf(Len(Userval) = 0, "", Userval)
'
'
'
'            Case 57
'              rs_Pressures.fields("RepeatDrawDownPressure1") = IIf(Len(Userval) = 0, "", Userval)
'            Case 58
'              rs_Pressures.fields("RepeatDrawDownPressure2") = IIf(Len(Userval) = 0, "", Userval)
'            Case 59
'              rs_Pressures.fields("TotalTestTime") = IIf(Len(Userval) = 0, "", Userval)
'            Case 60
'              rs_Pressures.fields("TimeSinceDrilled") = IIf(Len(Userval) = 0, "", Userval)
'            Case 61
'              rs_Pressures.fields("MudWeight") = IIf(Len(Userval) = 0, "", Userval)
'            Case 62
'              rs_Pressures.fields("FinalTemperature") = IIf(Len(Userval) = 0, "", Userval)
'            Case 63
'              rs_Pressures.fields("SixSecSlope") = IIf(Len(Userval) = 0, "", Userval)
'            Case 64
'              rs_Pressures.fields("ProbeOrientation") = IIf(Len(Userval) = 0, "", Userval)
'            Case 65
'              rs_Pressures.fields("CirculationRate") = IIf(Len(Userval) = 0, "", Userval)
            Case 66
              rs_Pressures.Fields("PumpStatus") = IIf(Len(Userval) = 0, "", Userval)
              
              
            Case 67
              rs_Pressures.Fields("TestType") = IIf(Len(Userval) = 0, "", Userval)
            Case 68
              rs_Pressures.Fields("QualityBitBestTest") = IIf(Len(Userval) = 0, "", Userval)
            Case 69
              rs_Pressures.Fields("NumberBestTest") = IIf(Len(Userval) = 0, "", Userval)
            Case 70
              rs_Pressures.Fields("TestTypeRemark") = IIf(Len(Userval) = 0, "", Userval)
            Case 71
              rs_Pressures.Fields("ResultRemark") = IIf(Len(Userval) = 0, "", Userval)
'            Case 72
'              rs_Pressures.fields("InitialFormationEMW") = IIf(Len(Userval) = 0, "", Userval)
'            Case 73
'              rs_Pressures.fields("RepeatFormationEMW1") = IIf(Len(Userval) = 0, "", Userval)
'            Case 74
'              rs_Pressures.fields("RepeatFormationEMW2") = IIf(Len(Userval) = 0, "", Userval)
'            Case 75
'              rs_Pressures.fields("RepeateFormationPressure1") = IIf(Len(Userval) = 0, "", Userval)
'            Case 76
'              rs_Pressures.fields("RepeateFormationPressure2") = IIf(Len(Userval) = 0, "", Userval)
              
            Case Else
            ' this should not have happened!
        End Select
    
        StoreUserData = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume Next 'exit_function
Resume
End Function


Private Sub btnExport_Click()
'Dim oForm As frmExport
'Dim oFormSuite As frmExportSuite
Dim bNext As Boolean
Dim sLogRunID As String

  If rs_Pressures.RecordCount = 0 Then
    MsgBox "Enter Pressure Data First.", vbExclamation + vbOKOnly
    Exit Sub
  End If

' dsPressures.UpdateRecord
  DoUpdateBatch
  
'   Set oFormSuite = New frmExportSuite
'   oFormSuite.Show vbModal, Me
'   bNext = oFormSuite.AllOK
'   sLogRunID = oFormSuite.LoggingRunID
'   Set oFormSuite = Nothing
'
'   If Not bNext Then
'      Exit Sub
'   End If
'
'   Set oForm = New frmExport
'
'
'  oForm.sTableName = "Wireline_Pressure_Data_Table"
'  oForm.sKeyField = "WRAuto"
'  'oForm.sKeyValue = SqlChar(frmWLPressureHeader.lCurrentLoggingRun)
'  oForm.sKeyValue = SqlChar(sLogRunID)
'
'   With oForm.DepthColumns
'      .Add "Pretest_Depth_MD"
'      .Add "Programmed_Depth_MD"
'      .Add "Pretest_Depth_TVDSS"
'      .Add "Programmed_Depth_TVDSS"
'   End With
'
'   With oForm.AvailableExportColumns
'      .Add "Hydrostatic_before_psia"
'      .Add "Hydrostatic_before_psig"
'      .Add "Draw_Down_Volume"
'      .Add "IFP_psia"
'      .Add "FFP_psia"
'      .Add "ISIP_psia"
'      .Add "FSIP_psia"
'      .Add "Gauge_Temperature"
'      .Add "ISIP_psia"
'      .Add "Hydrostatic_after_psia"
'      .Add "Hydrostatic_after_psig"
'      .Add "Comments"
'      .Add "Gas_Point"
'      .Add "Water_Point"
'      .Add "Outlier_Point"
'
'   End With
'
'  oForm.Caption = "Export Wireline Pressure Data"
'  'Load oForm
'
'  oForm.Show vbModal, Me
'  Set oForm = Nothing
'Exit Sub
  
'  frmSelectExportType.Show vbModal
'  Unload frmSelectExportType
  
End Sub

Private Sub btnGridSetup_Click()
  Dim i As Long
  
  If rs_Pressures.RecordCount > 0 Then DoUpdateBatch
  
    Load frmGridSetup
    frmGridSetup.Show vbModal
    
 
End Sub

Private Sub btnOK_Click()

  DoUpdateBatch

  Unload Me

'  If Not dsPressures.Recordset.EOF Then
'    dsPressures.UpdateRecord
'    Hide
'    Set Rs = Nothing
'  Else
'    Hide
'  End If

End Sub

Private Sub btnPlot_Click()
If Not rs_Pressures.EOF Then
    ShowStatus ("Loading Wireline Pressure Data chart...")
    Screen.MousePointer = vbHourglass
'    Load frmWLPressureChart
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
'    frmWLPressureChart.Show vbModal
    
Else
    MsgBox ("Enter Pressure Data First")
End If

End Sub



Private Sub btnSampling_Click()
On Error GoTo err_handler

  Dim bm As Variant
  Dim i As Integer, iresp As Integer
  Dim savemaxrow As Long
  Dim savemaxcol As Integer
  Dim X As Variant
  Dim sCap As String
  
  
  If rs_Pressures.RecordCount = 0 Then
    MsgBox "No data.", vbOKOnly
    Exit Sub
  End If

  lWPDAuto = rs_Pressures![WPDAuto]
  bm = rs_Pressures.Bookmark
  
  fEdit = Array("PreTest_Depth_MD", "FSIP_psia", "Gauge_Temperature")
  
  
  If rs_Pressures!Sample_Taken = True Then
    If CheckSamples = 0 Then
        iresp = MsgBox("Add New Sample Record?", vbYesNo + vbQuestion, "Add New")
        If iresp = vbYes Then
            Screen.MousePointer = vbHourglass
            savemaxrow = MaxRow
            savemaxcol = MaxCol
            ShowStatus ("Loading Wireline Pressure Sampling form")
            DoUpdateBatch
            Load frmWLsamples
            With frmWLsamples
            ' .Text1(1).Text = Trim(Current.Well.Name)
              .Text1(3).Text = frmWLPressureHeader.SuiteNo
              .Text1(4).Text = frmWLPressureHeader.RunNo
              .Text1(5).Text = frmWLPressureHeader.sCurrentToolString
              
            ' UOM conversions
              For i = LBound(fEdit) To UBound(fEdit)
                Set fld = rs_Pressures.Fields(fEdit(i))
                X = cu.getX(stbl, fld.Name, fld.value)
                .Text1(i + 8) = Format(X, "0.00")
                sCap = .Label1(i + 8).Caption
                .Label1(i + 8).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
                  & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
              Next
              
            ' .Text1(8).Text = IIf(IsNull(rs_Pressures![PreTest_Depth_MD]), "", rs_Pressures![PreTest_Depth_MD])
            ' .Text1(9).Text = IIf(IsNull(rs_Pressures!FSIP_psia), "", rs_Pressures!FSIP_psia)
            ' .Text1(10).Text = IIf(IsNull(rs_Pressures!Gauge_Temperature), "", rs_Pressures!Gauge_Temperature)
            End With
            
            Screen.MousePointer = vbDefault
            ShowStatus ("Ready")
            frmWLsamples.Show vbModal
            MaxRow = savemaxrow
            MaxCol = savemaxcol
        End If
    Else
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Wireline Pressure Sampling form")
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        DoUpdateBatch
        Load frmWLsamples
        With frmWLsamples
        ' .Text1(1).Text = Trim(Current.Well.Name)
          .Text1(3).Text = frmWLPressureHeader.SuiteNo
          .Text1(4).Text = frmWLPressureHeader.RunNo
          .Text1(5).Text = frmWLPressureHeader.sCurrentToolString
          
        ' UOM conversions
          For i = LBound(fEdit) To UBound(fEdit)
            Set fld = rs_Pressures.Fields(fEdit(i))
            X = cu.getX(stbl, fld.Name, fld.value)
            .Text1(i + 8) = Format(X, "0.00")
            sCap = .Label1(i + 8).Caption
            .Label1(i + 8).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
              & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          Next
                      
        ' .Text1(8).Text = IIf(IsNull(rs_Pressures![PreTest_Depth_MD]), "", rs_Pressures![PreTest_Depth_MD])
        ' .Text1(9).Text = IIf(IsNull(rs_Pressures!FSIP_psia), "", rs_Pressures!FSIP_psia)
        ' .Text1(10).Text = IIf(IsNull(rs_Pressures!Gauge_Temperature), "", rs_Pressures!Gauge_Temperature)
        
        End With
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmWLsamples.Show vbModal
        MaxRow = savemaxrow
        MaxCol = savemaxcol
    End If
    
    
  Else
    MsgBox "Point Not Selected as a Sampling Point", vbOKOnly + vbInformation, "Error"
  End If

    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnSampling_Click"
    Resume Next 'exit_sub


End Sub


Private Sub cboSortOrder_Click()
Dim lVar As Long

    If bLoading Then
        Exit Sub
    End If
    
    On Error GoTo err_handler
  
    If (rs_Pressures Is Nothing) Then
        Exit Sub
    End If
    
    If Not rs_Pressures.EOF Then
    
        lVar = cboSortOrder.ListIndex
        
        Screen.MousePointer = vbHourglass
        ShowStatus ("Resorting records...")
        
        
        Select Case lVar
            Case 0  'Pretest #
                SetupGridRecordSet , "Pretest_Number, Mini_Pretest_Number, [PreTest_Depth_TVDSS] ASC"
            Case 1  'Programmed #
                SetupGridRecordSet , "Programmed_Number"
            Case 2  'Pretest Depth (MD)
                SetupGridRecordSet , "PreTest_Depth_MD, Pretest_Number, Mini_Pretest_Number "
            Case 3  'Programmed Depth (MD)
                SetupGridRecordSet , "Programmed_Depth_MD, Pretest_Number, Mini_Pretest_Number "
            Case 4  'Pretest Depth (TVDSS)
                SetupGridRecordSet , "PreTest_Depth_TVDSS, Pretest_Number, Mini_Pretest_Number "
            Case 5  'Programmed Depth (TVDSS)
                SetupGridRecordSet , "Programmed_Depth_TVDSS, Pretest_Number, Mini_Pretest_Number "
        End Select
        
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready...")
    Else
        MsgBox "No data to sort", vbInformation + vbOKOnly
    End If

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cboSortOrder_Click"
    Resume exit_sub

End Sub


Private Sub cmdRefresh_Click()
    cboSortOrder_Click
End Sub


Private Sub dbgPressures_AfterColUpdate(ByVal ColIndex As Integer)
     'templog "AfterColUpdate"
'   Dim sValue As Double
'   Dim sCalc As Variant
'   Dim sKey As String
'   sKey = dbgPressures.Columns(83).value
   
  If dbgPressures.AddNewMode = dbgAddNewPending Then
    If Len(Trim(dbgPressures.Columns(0))) > 0 _
      And Len(Trim(dbgPressures.Columns(5))) > 0 _
    Then
      dbgPressures.Update
    End If
  ElseIf ColIndex = 25 Then
'    btnSampling.Enabled = dbgPressures.Columns(25).Value = True
    tbrWireline.Buttons("Sampling").Enabled = dbgPressures.Columns(25).value = True
    
'Dibuat secara calculate tidak insert ke dalam database
'  'YFC 20251021 === Update Field InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2
'  ElseIf ColIndex = 16 Then
'   sCalc = CalculateEMW(72)
'   If sCalc <> Empty Then
'      sValue = cu.storeY("Wireline_Pressure_Data_Table", "InitialFormationEMW", sCalc)
'      UpdateEMW "Wireline_Pressure_Data_Table", "InitialFormationEMW", sValue, sKey
'   End If
'  ElseIf ColIndex = 75 Then
'   sCalc = CalculateEMW(73)
'   If sCalc <> Empty Then
'      sValue = cu.storeY("Wireline_Pressure_Data_Table", "RepeatFormationEMW1", sCalc)
'      UpdateEMW "Wireline_Pressure_Data_Table", "RepeatFormationEMW1", sValue, sKey
'   End If
'
'  ElseIf ColIndex = 76 Then
'   sCalc = CalculateEMW(74)
'   If sCalc <> Empty Then
'      sValue = cu.storeY("Wireline_Pressure_Data_Table", "RepeatFormationEMW2", sCalc)
'      UpdateEMW "Wireline_Pressure_Data_Table", "RepeatFormationEMW2", sValue, sKey
'   End If
   
  End If
  
End Sub


Private Sub dbgPressures_AfterDelete()
   If DataChanged = True Then
      DoUpdateBatch
   End If
   DrawPressureGraph lCurrentType
   graPressure.Refresh

End Sub


Private Sub dbgPressures_AfterInsert()
   If DataChanged = True Then
      DoUpdateBatch
   End If
   DrawPressureGraph lCurrentType
   graPressure.Refresh

End Sub


Private Sub dbgPressures_AfterUpdate()
   'MsgBox "AfterUpdate"
        'templog "AfterUPdate"

   If DataChanged = True Then
      DoUpdateBatch
   End If
   DrawPressureGraph lCurrentType
   graPressure.Refresh

   LoadGammaPressureChecks
   'If graGamma.Visible Then
   '   graGamma.Refresh
   'End If
   If graGamma.Visible Then
      graGamma.YAxis.unit = graPressure.YAxis.unit
      graGamma.YAxis.MinorUnit = graPressure.YAxis.MinorUnit
      graGamma.YAxis.min = graPressure.YAxis.min
      graGamma.YAxis.Max = graPressure.YAxis.Max
      graGamma.Refresh
   End If
End Sub


Private Sub dbgPressures_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)





    'templog "BeforeColEdit"
    dtpDateTime.Visible = False


    'ColIndex = dbgPressures.Col

    If bWriteOK And modMain.blnWritePressure Then

        Select Case ColIndex
            Case 8, 11, 14, 17, 19, 34, 35, 44, 45
    '      If (Len(dbgPressures.Columns(ColIndex).Value) > 0) Then
    '        If Not IsDate(dbgPressures.Columns(ColIndex).Value) Then
    '          MsgBox "This field must have a date value", vbOKOnly, "Input Error"
    '          Cancel = True
    '        End If
    '      End If

            Dim iFactor As Long

            If ColIndex >= 34 Then
               iFactor = 2
            Else
               iFactor = 1
            End If
              'If Not dbgPressures.Splits(0).Locked Then
                'dtpDateTime.Left = dbgPressures.Splits(0).Columns(ColIndex + iFactor).Left '+ 90
                iFactor = dbgPressures.Splits(0).Columns(ColIndex).Order

'                dtpDateTime.Left = dbgPressures.Splits(0).Columns(iFactor).Left   '+ 90
'                dtpDateTime.Top = dbgPressures.RowTop(dbgPressures.row) + 400 - (Screen.TwipsPerPixelY * 2)
'                dtpDateTime.Width = dbgPressures.Splits(0).Columns(ColIndex).Width + 40

                'ARS-20120913
                dtpDateTime.Left = dbgPressures.Splits(0).Columns(ColIndex).Left   '+ 90
                dtpDateTime.Top = dbgPressures.Top + dbgPressures.RowTop(dbgPressures.row)    ' RowTop(dbgPressures.row) + 400 - (Screen.TwipsPerPixelY * 2)
                dtpDateTime.Width = dbgPressures.Splits(0).Columns(ColIndex).Width + 40
                'end of ARS-20120913

                'dtpDateTime.Value = dbgPressures.Splits(0).Columns(ColIndex).Value
                If Len(dbgPressures.Splits(0).Columns(ColIndex).value) > 0 Then
                   dtpDateTime.value = dbgPressures.Splits(0).Columns(ColIndex).value
                Else
                   dtpDateTime.value = Now
                   dtpDateTime.value = Null
                End If

                dtpDateTime.Visible = True
                dtpDateTime.TabIndex = dbgPressures.TabIndex - 1
                dtpDateTime.SetFocus

             'End If
                Cancel = True
        End Select
    End If
    
End Sub

Private Sub dbgPressures_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  
'    If Len(Trim(dbgPressures.Columns(5).value)) = 0 Then
'       MsgBox "This field " & dbgPressures.Columns(5).Caption & ", must not be empty or blank", vbOKOnly, "Input Error"
'       Cancel = True
'    Else
'       If Not IsNumeric(dbgPressures.Columns(5).value) Then
'            MsgBox "This field " & dbgPressures.Columns(5).Caption & ", must have a numeric value", vbOKOnly, "Input Error"
'            Cancel = True
'       End If
'    End If

    'templog "BeforeColUpdate"
    If Len(dbgPressures.Columns(ColIndex)) = 0 And ColIndex <> 0 And ColIndex <> 3 Then
        'Exit Sub
    End If



  Select Case ColIndex
    Case 0, 1, 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, 20, 21, 22, 23, _
      27, 29, 31, 33, 36, 37, 40, 41, 43, 47, 48, 49, 50, 51, 52, _
      53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 69, 72, _
      73, 74, 75, 76, 78, 79, 80, 81, 82
      If (Len(dbgPressures.Columns(ColIndex).value) > 0) Then
        If Not IsNumeric(dbgPressures.Columns(ColIndex)) Then
          MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
          Cancel = True
        End If
      End If

    Case 8, 11, 14, 17, 19, 34, 35, 44, 45
      If (Len(dbgPressures.Columns(ColIndex).value) > 0) Then
        If Not IsDate(dbgPressures.Columns(ColIndex).value) Then
          MsgBox "This field must have a date value", vbOKOnly, "Input Error"
          Cancel = True
        End If
      End If

    Case 25  'Sample_Taken. If there are sample results, don't allow uncheck
      If dbgPressures.Columns(25) = False Then
        If CheckSamples > 0 Then

          MsgBox "Result samples exist for this Pressure data point. " _
           & vbCr & "If you want to uncheck this record, first go to Samples " _
           & vbCr & "and delete the Sample Data", vbInformation + vbOKOnly, "Information"
          Cancel = True
          ' workaround to prevent invalid object error occurring on changing record
          dbgPressures.Columns(0).value = dbgPressures.Columns(0).value
          dbgPressures.Col = dbgPressures.LeftCol
          dbgPressures.Col = 25
        End If
      End If



    Case 26 'Gas Point - set the others false
      If dbgPressures.Columns(26) = True Then
      ' dbgPressures.Columns(26) = False
      ' dbgPressures.Columns(26).RefreshCell
        dbgPressures.Columns(28) = False
        dbgPressures.Columns(28).RefreshCell
        dbgPressures.Columns(30) = False
        dbgPressures.Columns(30).RefreshCell
        dbgPressures.Columns(32) = False
        dbgPressures.Columns(32).RefreshCell
'      Else
'        Cancel = True
      End If

    Case 28 'Oil Point - set the others false
      If dbgPressures.Columns(28) = True Then
        dbgPressures.Columns(26) = False
        dbgPressures.Columns(26).RefreshCell
      ' dbgPressures.Columns(28) = False
      ' dbgPressures.Columns(28).RefreshCell
        dbgPressures.Columns(30) = False
        dbgPressures.Columns(30).RefreshCell
        dbgPressures.Columns(32) = False
        dbgPressures.Columns(32).RefreshCell
      End If

    Case 30 'Water Point - set the others false
      If dbgPressures.Columns(30) = True Then
        dbgPressures.Columns(26) = False
        dbgPressures.Columns(26).RefreshCell
        dbgPressures.Columns(28) = False
        dbgPressures.Columns(28).RefreshCell
      ' dbgPressures.Columns(30) = False
      ' dbgPressures.Columns(30).RefreshCell
        dbgPressures.Columns(32) = False
        dbgPressures.Columns(32).RefreshCell
      End If

    Case 32 'Outlier Point - set the others false
      If dbgPressures.Columns(32) = True Then

         'AS-20140421
         Dim sPointId As String
            sPointId = dbgPressures.Columns(53).value

         Dim sKey As String
            sKey = "P" & sPointId

         If isPointInTrends(sKey) Then
'            Dim strMessage As String
'            strMessage = "Point which will be changed into an outlier being used in gradient(s)." & vbNewLine & _
'                         "Remove point and recalculate gradient(s)?"
'            If MsgBox(strMessage, vbYesNo, "Gradient Confirmation") = vbNo Then
'               Cancel = 1
'               Exit Sub
'            Else
               'AS-20140421 - remove outlier point from all existing trends
               removeOutlierFromTrends "P" & sPointId
               RecalcGradientLine "ALL"
               graPressure.Refresh
'            End If

         End If
         'end of AS-20140421

        dbgPressures.Columns(26) = False
        dbgPressures.Columns(26).RefreshCell
        dbgPressures.Columns(28) = False
        dbgPressures.Columns(28).RefreshCell
        dbgPressures.Columns(30) = False
        dbgPressures.Columns(30).RefreshCell
      ' dbgPressures.Columns(32) = False
      ' dbgPressures.Columns(32).RefreshCell
      End If
    Case Else
      '
  End Select
End Sub

Private Sub dbgPressures_BeforeDelete(Cancel As Integer)
Dim sMsg As String
  
    sMsg = "If you delete this pressure point you will also lose " _
        & vbCr & "all associated sample results." _
        & vbCr & vbCr & "Confirm delete of " _
        & "Pretest # - " & rs_Pressures!Pretest_Number _
        & " at " & Format$(rs_Pressures.Fields("Pretest_Depth_MD").value, "0.00") & " m MDRT?"

    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
        Cancel = -1
        Exit Sub
    End If
    
        
End Sub


'Private Sub dbgPressures_BeforeUpdate(Cancel As Integer)
''Stop
'End Sub

Private Sub dbgPressures_ButtonClick(ByVal ColIndex As Integer)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim sMsg As String
Static bInHere As Boolean

'20151021 - Erwin
'Add condition for Delete proc
   If ColIndex = 84 Then

    sMsg = "If you delete this pressure point you will also lose " _
        & vbCr & "all associated sample results." _
        & vbCr & vbCr & "Confirm delete of " _
        & "Pretest # - " & rs_Pressures!Pretest_Number _
        & " at " & Format$(rs_Pressures.Fields("Pretest_Depth_MD").value, "0.00") & " m MDRT?"

    If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
'        Cancel = -1
        Exit Sub
    Else
      dbgPressures.Delete
    End If


   Else

      If bInHere Then
         Exit Sub
      End If

      bInHere = True

      DoEvents

      If ColIndex <> 5 And ColIndex <> 6 Then
         GoTo exit_sub
      End If

      If Not IsNumeric(dbgPressures.Columns(ColIndex - 2).value) Then
         GoTo exit_sub
      End If

      dblMD = dbgPressures.Columns(ColIndex - 2).value

      Set oNewPoint = InterpolatePoint(dblMD)
      If Not (oNewPoint Is Nothing) Then
         dbgPressures.Columns(ColIndex).value = Format$(oNewPoint.TrueVerticalDepth - dblRigRT, "0.0")
      End If
   End If
exit_sub:
   bInHere = False

End Sub

Private Sub dbgPressures_Click()
Dim ColIndex As Long
Dim rpos As Long
Dim iFactor As Long

    'templog "Pressures_Click"
'
'    Dim intI As Integer
'    For intI = 1 To Coll.Count
'        MsgBox (Coll.Item(intI))
'    Next
'
'    Dim intJ As Integer
'    For intJ = 1 To Coll.Count
'        Coll.Remove intJ
'    Next

    If bWriteOK And modMain.blnWritePressure Then
        ColIndex = dbgPressures.Col
        Select Case ColIndex
        Case 8, 11, 14, 17, 19, 34, 35, 44, 45
    '      If (Len(dbgPressures.Columns(ColIndex).Value) > 0) Then
    '        If Not IsDate(dbgPressures.Columns(ColIndex).Value) Then
    '          MsgBox "This field must have a date value", vbOKOnly, "Input Error"
    '          Cancel = True
    '        End If
    '      End If
'        dtpDateTime.Visible = False
'        rpos = IndexFromBookmark(dbgPressures.FirstRow, 0)
'        If rpos <> -9999 Then
'            dbgPressures.Bookmark = rpos
'        End If
'
'            If ColIndex >= 34 Then
'                iFactor = 1
'            Else
'                iFactor = 0
'            End If
'            dtpDateTime.Left = dbgPressures.Splits(0).Columns(ColIndex + iFactor).Left '+ 90
'            dtpDateTime.Top = dbgPressures.RowTop(dbgPressures.row) + 400 - (Screen.TwipsPerPixelY * 2)
'            dtpDateTime.Width = dbgPressures.Splits(0).Columns(ColIndex).Width + 40
'            If Len(dbgPressures.Splits(0).Columns(ColIndex).Value) > 0 Then
'                dtpDateTime.Value = dbgPressures.Splits(0).Columns(ColIndex).Value
'            Else
'                dtpDateTime.Value = Now
'                dtpDateTime.Value = Null
'            End If
'            dtpDateTime.Visible = True
'            dtpDateTime.TabIndex = dbgPressures.TabIndex - 1
'            dtpDateTime.SetFocus
        End Select
    End If

End Sub

'Private Sub dbgPressures_ColEdit(ByVal ColIndex As Integer)
'
''Stop
'End Sub

Private Sub dbgPressures_ColMove(ByVal Position As Integer, Cancel As Integer)
    dtpDateTime.Visible = False
End Sub

Private Sub dbgPressures_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    
    dtpDateTime.Visible = False
End Sub

Private Sub dbgPressures_ComboSelect(ByVal ColIndex As Integer)
    'templog "ComboSelect"
  If ColIndex = 7 Then dbgPressures.Columns(ColIndex).Refetch
  
End Sub

Private Sub dbgPressures_Error(ByVal DataError As Integer, Response As Integer)
  If DataError = 16389 Then Response = 0  'data error generated by cancel delete
End Sub

Private Sub dbgPressures_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
'201510212 - Erwin
'Modify, add column Delete, move all column to right one order
   CellStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("imgDelete").Picture
   CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
   CellStyle.BorderSize = 0
   CellStyle.TransparentForegroundPicture = False
End Sub

Private Sub dbgPressures_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
Dim bOilPoint As Boolean
Dim bGasPoint As Boolean
Dim bWaterPoint As Boolean
Dim bOutlierPoint As Boolean
Dim bSampleTaken As Boolean
Dim bCurrentRun As Boolean

Static blnInApplyingStyle As Boolean    '//ARS-TASK-20111108a

'TempLog "FetchRowStyle"
On Error GoTo err_handler
'Here Exit sub to prevent some recursion
'Exit Sub

'//ARS-TASK-20111108a
'to prevent some recursion
    If Not blnInApplyingStyle Then
        blnInApplyingStyle = True
    Else
        Exit Sub
    End If
'end of //ARS-TASK-20111108a

  Dim rpos As Long
  rpos = IndexFromBookmark(Bookmark, 0)

' rs.Bookmark = Bookmark

  If rpos >= abs_Start Then
    rs.AbsolutePosition = rpos
    'If rpos = 50 Then Stop
  Else
    Exit Sub
  End If

   If rs.Fields("WRAuto").value = lCurrentLoggingRun Then
      bCurrentRun = True
   End If

   If Not IsNull(rs.Fields("Oil_Point").value) Then
      bOilPoint = rs.Fields("Oil_Point").value
   End If
   If Not IsNull(rs.Fields("Gas_Point").value) Then
      bGasPoint = rs.Fields("Gas_Point").value
   End If
   If Not IsNull(rs.Fields("Water_Point").value) Then
      bWaterPoint = rs.Fields("Water_Point").value
   End If
   If Not IsNull(rs.Fields("Outlier_Point").value) Then
      bOutlierPoint = rs.Fields("Outlier_Point").value
   End If
   If Not IsNull(rs.Fields("Sample_Taken").value) Then
      bSampleTaken = rs.Fields("Sample_Taken").value
   End If

   If bCurrentRun Then 'rs.Fields("WRAuto").Value = lCurrentLoggingRun Then
      If bWriteOK And modMain.blnWritePressure Then
         RowStyle.Locked = False
         dbgPressures.Style.Locked = RowStyle.Locked
      Else
         RowStyle.Locked = True
         dbgPressures.Style.Locked = RowStyle.Locked
      End If

      'If rs.AbsolutePosition <> rpos Then
      '   rs.AbsolutePosition = rpos
      'End If

'      If rs.fields("Oil_Point").value = True Then
'         RowStyle.ForeColor = &H8000&      'Dark Green
'      End If
'      If rs.fields("Gas_Point").value = True Then
'         RowStyle.ForeColor = vbRed
'      End If
'      If rs.fields("Water_Point").value = True Then
'         RowStyle.ForeColor = vbBlue
'      End If
'      If rs.fields("Outlier_Point").value = True Then
'         RowStyle.ForeColor = &H4080&
'      End If
'      If rs.fields("Sample_Taken").value = True Then
'         RowStyle.Font.Bold = True
'         RowStyle.BackColor = &H80C0FF
'      End If
   Else
      RowStyle.Locked = True
      dbgPressures.Style.Locked = RowStyle.Locked

'      If rs.fields("Oil_Point").value = True Then
'         RowStyle.ForeColor = &H8000&      'Dark Green
'      End If
'      If rs.fields("Gas_Point").value = True Then
'         RowStyle.ForeColor = vbRed
'      End If
'      If rs.fields("Water_Point").value = True Then
'         RowStyle.ForeColor = vbBlue
'      End If
'      If rs.fields("Outlier_Point").value = True Then
'         RowStyle.ForeColor = &H4080&
'      End If
'      If rs.fields("Sample_Taken").value = True Then
'         RowStyle.Font.Bold = True
'         RowStyle.BackColor = &H80C0FF
'      End If
'      'RowStyle.BackColor = vb3DFace '&HD0D0D0 '80C0FF
   End If

   If bOilPoint Then
      RowStyle.ForeColor = &H8000&      'Dark Green
   End If
   If bGasPoint Then
      RowStyle.ForeColor = vbRed
   End If
   If bWaterPoint Then
      RowStyle.ForeColor = vbBlue
   End If
   If bOutlierPoint Then
      RowStyle.ForeColor = &H4080&
   End If
   If bSampleTaken Then
      RowStyle.Font.Bold = True
      RowStyle.BackColor = &H80C0FF
   End If

   If Not bCurrentRun Then
      RowStyle.BackColor = vb3DFace '&HD0D0D0 '80C0FF
   End If

exit_sub:
    blnInApplyingStyle = False   '//ARS-TASK-20111108a
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_FetchRowStyle"
    Resume exit_sub
      
End Sub


Private Sub dbgPressures_KeyDown(KeyCode As Integer, Shift As Integer)
    'templog "KeyDown"
   If KeyCode = 17 Then
       dbgPressures.EditActive = True
   End If
End Sub

Private Sub dbgPressures_KeyPress(KeyAscii As Integer)
    'templog "KeyPress"
  If KeyAscii = 20 Then
    dbgPressures.Text = Date & " " & Time
  End If
End Sub

Private Sub dbgPressures_LostFocus()
    'templog "LostFocus"

    If dbgPressures.DataChanged Then
        On Error Resume Next

'        If Len(Trim(dbgPressures.Columns(5).Value)) = 0 Then
'            MsgBox "This field must not be empty or blank", vbOKOnly, "Input Error"
'        Else
'            If Not IsNumeric(dbgPressures.Columns(5).Value) Then
'                 MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
'            End If
'        End If

        If Not bInTimePicker Then
            dbgPressures.Update
            If Err.Number <> 0 Then
                dbgPressures.SetFocus
            End If
        End If
    End If
    bInTimePicker = False

End Sub



'Private Sub dbgPressures_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
'    If Button = vbLeftButton Then
'        If Shift = vbCtrlMask Then
'
'        End If
'    End If
'End Sub

'Private Sub dbgPressures_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
'    If Button = vbLeftButton Then
'        MsgBox ("Down")
'    End If
    
'End Sub

'Private Sub dbgPressures_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'    MsgBox ("Move")
'End Sub

'Private Sub dbgPressures_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
'    If Button = vbLeftButton Then
'        MsgBox ("Up")
'    End If
'End Sub

'Private Sub dbgPressures_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
'    If Button = vbLeftButton Then
'        Coll.Add dbgPressures.Columns(53).value
'    End If
'
'
'End Sub

'Private Sub dbgPressures_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
'
'   'This code used for drag/drop operations
'   bOkToDrag = False
'
'   If Y < dbgPressures.RowTop(0) Then
'      Exit Sub
'   End If
'
'   If Button = vbLeftButton And dbgPressures.MarqueeStyle = dbgHighlightRow Then
'      bOkToDrag = True
'   End If
'End Sub
'
'Private Sub dbgPressures_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'   'This code used for drag/drop operations
'   If bOkToDrag Then
'      If Button = vbLeftButton Then
'         'dbgPressures.OLEDrag
'      End If
'   End If
'End Sub
'
'Private Sub dbgPressures_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'   'This code used for drag/drop operations
'   bOkToDrag = False
'End Sub

'Private Sub dbgPressures_OLEStartDrag(ByVal Data As TrueDBGrid80.DataObject, AllowedEffects As Long)
'Dim lCol As Long
''MsgBox "OleStartDrag"
'Dim vData
''Set vData = Data.GetData(0)
'Dim sTxt As String
'Dim sUnitTxt As String
'Dim iOfs As Long
'Dim sCap As String
'Dim lRow As Long
'Dim oBookMark As String
'Dim sBuff As String
'Dim nCols As Long
'Dim nSelectedCount As Long
'Dim lBookMark As Long
'Dim bColVisible() As Boolean
'
'   AllowedEffects = vbDropEffectCopy
'   Data.Clear
''   Data.SetData "", vbCFText
''
''Exit Sub
'
'   If IsNull(dbgPressures.Bookmark) Then
'      bOkToDrag = False
'      Exit Sub
'   End If
'
'   Screen.MousePointer = vbHourglass
'
'   'oBookMark = dbgSurveyData.Bookmark
'
'   'Headings
'   sTxt = ""
'   sUnitTxt = ""
'
'   nCols = dbgPressures.Columns.Count - 1
'
'   ReDim bColVisible(nCols)
'
'   For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
'      If dbgPressures.Columns(lCol).Visible Then
'         bColVisible(lCol) = True
'
'         sCap = dbgPressures.Columns(lCol).Caption
'         iOfs = InStr(1, sCap, "(")
'         If iOfs > 0 Then
'            sTxt = sTxt & Trim$(Left$(sCap, iOfs - 1)) & vbTab
'            sUnitTxt = sUnitTxt & Trim$(Mid$(sCap, iOfs)) & vbTab
'         Else
'            sTxt = sTxt & sCap & vbTab
'            sUnitTxt = sUnitTxt & "" & vbTab
'         End If
'      Else
'         bColVisible(lCol) = False
'      End If
'   Next
'
'   'Trim the garbage
'   sTxt = Replace(sTxt, vbCrLf, " ")
'   sTxt = Replace(sTxt, vbCr, " ")
'
'   'Trim the garbage
'   sUnitTxt = Replace(sUnitTxt, vbCrLf, " ")
'   sUnitTxt = Replace(sUnitTxt, vbCr, " ")
'
'   sTxt = sTxt & vbCrLf
'   sTxt = sTxt & sUnitTxt & vbCrLf
'
'
'   nSelectedCount = dbgPressures.SelBookmarks.Count
'
'   'If dbgSurveyData.SelBookmarks.Count > 0 Then
'   If nSelectedCount > 0 Then
'
'      nSelectedCount = nSelectedCount - 1
'
'      For lRow = 0 To nSelectedCount 'dbgSurveyData.SelBookmarks.Count - 1
'         If lRow >= 200 Then
'            Exit For
'         End If
'         'dbgSurveyData.Bookmark = dbgSurveyData.SelBookmarks(lRow)
'
'         With rs_Pressures
'
'            lBookMark = Val(dbgPressures.SelBookmarks(lRow))
'            If .Bookmark = lBookMark - 1 Then
'               .MoveNext
'            Else
'               .Bookmark = Val(lBookMark)
'            End If
'            If rs.Bookmark = lBookMark - 1 Then
'               rs.MoveNext
'            Else
'               rs.Bookmark = Val(lBookMark)
'            End If
'
'            For lCol = 0 To nCols ' dbgSurveyData.Columns.Count - 1
'               'If dbgSurveyData.Columns(lCol).Visible Then
'               If bColVisible(lCol) Then
'
'                  sBuff = ""
'
'                  'If lCol = -1 Then
'                  '   sBuff = dbgSurveyData.Columns(lCol).Value
'                  'End If
'
'                  Select Case lCol
'                     Case 0
'                        If Not IsNull(.Fields("Pretest_Number").Value) Then
'                           sBuff = .Fields("Pretest_Number").Value
'                        End If
'                     Case 1
'                        If Not IsNull(.Fields("Programmed_Number").Value) Then
'                           sBuff = .Fields("Programmed_Number").Value
'                        End If
'                     Case 2
'                        If Not IsNull(.Fields("Mini_pretest_Number").Value) Then
'                           sBuff = .Fields("Mini_pretest_Number").Value
'                        End If
'
'                     'This next bunch uses UOM from different RecordSet
'                     Case 3 To 6, 9, 10, 12, 13, 15, 16, 18, 20 To 23, 36, 37, 40, 41
'                        If Not IsNull(rs.Fields(Getfld(CInt(lCol))).Value) Then
'                           sBuff = rs.Fields(Getfld(CInt(lCol))).Value
'                        End If
'
'
'                     Case 7
'                        sBuff = ""
'                        If Not IsNull(.Fields("FTAuto").Value) Then
'                           sBuff = GetFormationName(.Fields("FTAuto").Value)
'                        End If
'                     Case 8
'                        If Not IsNull(.Fields("Set_Time").Value) Then
'                           sBuff = Format$(.Fields("Set_Time").Value, "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 11
'                        If Not IsNull(.Fields("Start_DD_Time").Value) Then
'                           sBuff = Format$(.Fields("Start_DD_Time").Value, , "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 14
'                        If Not IsNull(.Fields("Time_Fill_Up").Value) Then
'                           sBuff = .Fields("Time_Fill_Up").Value
'                        End If
'                     Case 17
'                        If Not IsNull(.Fields("Start_Shut_in_Time").Value) Then
'                           sBuff = Format$(.Fields("Start_Shut_in_Time").Value, , "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 19
'                        If Not IsNull(.Fields("End_Shut_in_Time").Value) Then
'                           sBuff = Format$(.Fields("End_Shut_in_Time").Value, , "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 24
'                        If Not IsNull(.Fields("Comments").Value) Then
'                           sBuff = .Fields("Comments").Value
'                        End If
'                     Case 25
'                        If Not IsNull(.Fields("Sample_Taken").Value) Then
'                           sBuff = .Fields("Sample_Taken").Value
'                        End If
'                     Case 26
'                        If Not IsNull(.Fields("Gas_Point").Value) Then
'                           sBuff = .Fields("Gas_Point").Value
'                        End If
'                     Case 28
'                        If Not IsNull(.Fields("Oil_Point").Value) Then
'                           sBuff = .Fields("Oil_Point").Value
'                        End If
'                     Case 30
'                        If Not IsNull(.Fields("Water_Point").Value) Then
'                           sBuff = .Fields("Water_Point").Value
'                        End If
'                     Case 32
'                        If Not IsNull(.Fields("Outlier_Point").Value) Then
'                           sBuff = .Fields("Outlier_Point").Value
'                        End If
'                     Case 34
'                        If Not IsNull(.Fields("Start_Pumpout_Time").Value) Then
'                           sBuff = Format$(.Fields("Start_Pumpout_Time").Value, "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 35
'                        If Not IsNull(.Fields("End_Pumpout_Time").Value) Then
'                           sBuff = Format$(.Fields("End_Pumpout_Time").Value, "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 38
'                        If Not IsNull(.Fields("OFA_Colour").Value) Then
'                           sBuff = .Fields("OFA_Colour").Value
'                        End If
'                     Case 39
'                        If Not IsNull(.Fields("OFA_Fluid_Type").Value) Then
'                           sBuff = .Fields("OFA_Fluid_Type").Value
'                        End If
'                     Case 42
'                        If Not IsNull(.Fields("Variable_Throttle").Value) Then
'                           sBuff = .Fields("Variable_Throttle").Value
'                        End If
'                     Case 43
'                        If Not IsNull(.Fields("Throttle_setting").Value) Then
'                           sBuff = .Fields("Throttle_setting").Value
'                        End If
'                     Case 44
'                        If Not IsNull(.Fields("Open_To_Chamber_Time").Value) Then
'                           sBuff = Format$(.Fields("Open_To_Chamber_Time").Value, "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 45
'                        If Not IsNull(.Fields("Seal_Chamber_Time").Value) Then
'                           sBuff = Format$(.Fields("Seal_Chamber_Time").Value, "dd-Mmm-yyyy HH:mm")
'                        End If
'                     Case 46
'                        If Not IsNull(.Fields("Pretest_Result").Value) Then
'                           sBuff = .Fields("Pretest_Result").Value
'                        End If
'                     Case 47
'                        If Not IsNull(.Fields("Run_Number").Value) Then
'                           sBuff = .Fields("Run_Number").Value
'                        End If
'                     Case 48 To 52
'                        sBuff = CalculateEMW(lCol)
'
'                     Case Else
'                        sBuff = "Unused: " & lCol
'                  End Select
'
'                  sTxt = sTxt & sBuff & vbTab
'
'               'End If  'If dbgSurveyData.Columns(lCol).Visible Then
'               End If  'If bColVisible(lCol) Then
'            Next
'         End With
'
'         sTxt = sTxt & vbCrLf
'      Next
'   Else
'      For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
'         'If dbgSurveyData.Columns(lCol).Visible Then
'         If bColVisible(lCol) Then
'            sTxt = sTxt & dbgPressures.Columns(lCol).Value & vbTab
'         End If
'      Next
'   End If
'   Data.SetData sTxt, vbCFText
'
'On Error Resume Next
''   dbgSurveyData.Bookmark = oBookMark
'   Screen.MousePointer = vbDefault
'End Sub


'Private Sub getSelectedPoint(ByVal Key As String, ByVal X As Double, ByVal Y As Double, ByVal XH As Double, ByVal graPressure As PDSIGraph)
'  graPressure.SelectionPointDraw X, Y, Key, XH
'End Sub


'AS-20140421
Private Function isPointInTrends(sKey As String) As Boolean
   Dim iPoint As CSeriesPoint
   Dim iTrend As CTrend
   Dim bFound As Boolean
   
   For Each iTrend In graPressure.Trends
   
     bFound = False
     
     If iTrend.Points.Count > 0 Then
     
         For Each iPoint In iTrend.Points
            If (iPoint.Key = sKey) Then
                isPointInTrends = True
                Exit Function
            End If
         Next
         
     End If
   Next
   
   isPointInTrends = False
End Function

'AS-20140421
'remove point from all trends
Private Sub removeOutlierFromTrends(sKey As String)

   Dim iPoint As CSeriesPoint
   Dim iTrend As CTrend
   Dim bFound As Boolean
   
   For Each iTrend In graPressure.Trends
   
     bFound = False
     
     If iTrend.Points.Count > 0 Then
     
         For Each iPoint In iTrend.Points
            If (iPoint.Key = sKey) Then
                bFound = True
                Exit For
            End If
         Next
     
         If bFound Then
            iTrend.Points.Remove sKey
         End If
     
     End If
   Next
    
End Sub


Private Sub dbgPressures_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim ColIndex As Long
    'templog "RowColChange"

On Error GoTo err_handler

  Dim rpos As Long

    '----------------------------------------------------------------------------------------
    'Add YFC 20140205
    'Untuk Event Grid to Chart
    '----------------------------------------------------------------------------------------
    Dim Key As String
    Dim X, XH As Double

    If Not IsNull(dbgPressures.Columns(32).value) Then
        If dbgPressures.Columns(18).value = "" Then
            X = 0
        Else
            X = CDbl(dbgPressures.Columns(18).value)
        End If

        If dbgPressures.Columns(21).value = "" Then
            XH = 0
        Else
            XH = CDbl(dbgPressures.Columns(21).value)
        End If

        Dim sPointId As String
            sPointId = dbgPressures.Columns(53).value

        If dbgPressures.Columns(32).value = "0" Then
            Key = "P" & sPointId
        Else
            Key = "O" & sPointId

'            'AS-20140421 - remove outlier point from all existing trends
'            removeOutlierFromTrends "P" & sPointId
'            RecalcGradientLine
'            graPressure.Refresh
        End If

        'YFC20251007 Selected Point in Draw
        If Len(Trim(dbgPressures.Columns(5).value)) <> 0 Then
            graPressure.SelectionPointDraw X, CDbl(dbgPressures.Columns(5).value), Key, XH
        End If
        'graPressure.SelectionPointDraw X, CDbl(dbgPressures.Columns(5).Value), Key, XH
    End If
    '----------------------------------------------------------------------------------------





'  Dim x, XH, Y As Double
'  Dim Key As String
'
'  If dbgPressures.Columns(32).value = "0" Then
'    Key = "O" & dbgPressures.Columns(53).value
'  Else
'    Key = "P" & dbgPressures.Columns(53).value
'  End If
'
'  'Key = dbgPressures.Columns(53).value
'  If dbgPressures.Columns(18).value = "" Then
'    x = 0
'  Else
'    x = CDbl(dbgPressures.Columns(18).value)
'  End If
'
'  If dbgPressures.Columns(9).value = "" Then
'    XH = 0
'  Else
'    XH = CDbl(dbgPressures.Columns(9).value)
'  End If
'
'  Y = CDbl(dbgPressures.Columns(5).value)
'
'  graPressure.SelectionPointDraw x, Y, Key, XH

  'graPressure.UnselectAll
  'graPressure.SelectedPointsSeries.SeriesPoints.Add oSeries.x, oSeries.Y, oSeries.Key


'  Dim PDSIGraph As PDSIGraphing.PDSIGraph
'  Dim aaaa As New PDSIGraph.SelectedPointsSeries
'  Set aaaa = New PDSIGraphing.CSeries
'
'   aaaa.SeriesShapeColor = vbGreen
'   aaaa.SeriesShape = stBox
'   aaaa.SeriesShapeSize = 2
'  aaaa.SeriesPoints.Add oSeries.x, oSeries.Y, oSeries.Key


  'MsgBox (dbgPressures.Columns(53))

  rpos = IndexFromBookmark(dbgPressures.getBookmark(0), 0)

  If rpos >= abs_Start Then
      rs_Pressures.AbsolutePosition = rpos
      rs.AbsolutePosition = rpos
      'Frame2.Caption = "Pretest # - " & rs_Pressures!Pretest_Number _
    & " - " & rs_Pressures![PreTest_Depth_MD] & " m MDRT"
   '   Frame2.Caption = "Pretest # - " & rs!Pretest_Number & " - " & rs![PreTest_Depth_MD] & " " & Cu.Label("Wireline_Pressure_Data_Table", "PreTest_Depth_MD") & " MD" ' " m MDRT"
      lblPressureTest.Caption = "Pretest # - " & rs!Pretest_Number & " - " & Format(rs.Fields("Pretest_Depth_MD").value, "0.00") & " " & cu.Label("Wireline_Pressure_Data_Table", "PreTest_Depth_MD") & " MD" ' " m MDRT"
   ' btnSampling.Enabled = dbgPressures.Columns(25).Value _
      And dbgPressures.AddNewMode = dbgNoAddNew
    tbrWireline.Buttons("Sampling").Enabled = dbgPressures.Columns(25).value _
      And dbgPressures.AddNewMode = dbgNoAddNew

    dtpDateTime.Visible = False
    ColIndex = dbgPressures.Col

    If bWriteOK And modMain.blnWritePressure Then
        Select Case ColIndex
        Case 8, 11, 14, 17, 19, 34, 35, 44, 45
    '      If (Len(dbgPressures.Columns(ColIndex).Value) > 0) Then
    '        If Not IsDate(dbgPressures.Columns(ColIndex).Value) Then
    '          MsgBox "This field must have a date value", vbOKOnly, "Input Error"
    '          Cancel = True
    '        End If
    '      End If
            Dim iFactor As Long

            If ColIndex >= 34 Then
               iFactor = 2
            Else
               iFactor = 1
            End If

          'If Not dbgPressures.Style.Locked Then
          If (rs_Pressures.Fields("WRAuto").value = lCurrentLoggingRun) Then
            'dtpDateTime.Left = dbgPressures.Splits(0).Columns(ColIndex + iFactor).Left '+ 90
            'dbgPressures.Splits(0).Columns(Colindex).Order
            iFactor = dbgPressures.Splits(0).Columns(ColIndex).Order
'            dtpDateTime.Left = dbgPressures.Splits(0).Columns(iFactor).Left '+ 90
'            dtpDateTime.Top = dbgPressures.RowTop(dbgPressures.row) + 400 - (Screen.TwipsPerPixelY * 2)
'            dtpDateTime.Width = dbgPressures.Splits(0).Columns(ColIndex).Width + 40

            'ARS-20120913
            dtpDateTime.Left = dbgPressures.Splits(0).Columns(ColIndex).Left   '+ 90
            dtpDateTime.Top = dbgPressures.Top + dbgPressures.RowTop(dbgPressures.row)    ' RowTop(dbgPressures.row) + 400 - (Screen.TwipsPerPixelY * 2)
            dtpDateTime.Width = dbgPressures.Splits(0).Columns(ColIndex).Width + 40
            'end of ARS-20120913

            If Len(dbgPressures.Splits(0).Columns(ColIndex).value) > 0 Then
                dtpDateTime.value = dbgPressures.Splits(0).Columns(ColIndex).value
            Else
                dtpDateTime.value = Now
                dtpDateTime.value = Null
            End If
            dtpDateTime.Visible = True
            dtpDateTime.TabIndex = dbgPressures.TabIndex - 1
            dtpDateTime.SetFocus
          End If
        End Select
    End If

  End If


exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_RowColChange"
  Resume exit_sub

Resume
End Sub


Private Sub dbgPressures_RowResize(Cancel As Integer)
    dtpDateTime.Visible = False
End Sub

Private Sub dbgPressures_Scroll(Cancel As Integer)

    dtpDateTime.Visible = False
End Sub

Private Sub dbgPressures_SelChange(Cancel As Integer)
  Dim rpos As Long
    'templog "SelChange"

  On Error GoTo err_handler

  dbgPressures.SetFocus
  rpos = IndexFromBookmark(dbgPressures.getBookmark(0), 0)

  If rpos >= abs_Start Then _
    rs_Pressures.AbsolutePosition = rpos


exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_SelChange"
  Resume exit_sub
           
End Sub

Private Sub dbgPressures_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
    'templog "UnboundAddData"

    Dim NewVal As Variant
    Dim i As Integer, non_null As Integer

    On Error GoTo err_handler

'    If Len(Trim(dbgPressures.Columns(5).value)) = 0 Then
'       MsgBox "This field " & dbgPressures.Columns(5).Caption & ", must not be empty or blank", vbOKOnly, "Input Error"
'       Exit Sub
'    Else
'       If Not IsNumeric(dbgPressures.Columns(5).value) Then
'            MsgBox "This field " & dbgPressures.Columns(5).Caption & ", must have a numeric value", vbOKOnly, "Input Error"
'            Exit Sub
'       End If
'    End If

'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

'   Loop over all the columns of the row, storing
'   non-Null values
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            'NewVal = dbgPressures.Columns(i).DefaultValue
       Else
      '   Now store the new values.
          If Not StoreUserData(NewRowBookmark, i, NewVal) Then
          ' Storage of the data has failed.  Delete the
          ' added row using a function, DeleteRow, which
          ' takes a bookmark as an argument.  Also,
          ' indicate that the update has failed by setting
          ' RowCount to 0.
            DeleteRow NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          End If
       End If
    Next i

    rs_Pressures.Update
    rs.Update
    DataChanged = True
    DoUpdateBatch



exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_UnboundAddData"
  Resume exit_sub
  
End Sub

Private Sub dbgPressures_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub dbgPressures_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
  Dim ColIndex As Integer, j As Integer
  Dim RowsFetched As Integer, i As Long
  Dim NewPosition As Long, Bookmark As Variant

    'templog "UnboundREadDAtaEx"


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
     dbgPressures.ApproxCount = MaxRow
exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub dbgPressures_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.

    Dim i As Integer, iColsUpdated As Integer
    Dim oStyle As TrueDBGrid80.Style

    On Error GoTo err_handler

' Loop over all the columns of the row, storing
' all values
    iColsUpdated = 0
    For i = 0 To RowBuf.ColumnCount - 1
       If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, _
               RowBuf.value(0, i)) _
            Then
               RowBuf.RowCount = 0 ' Tell the grid the
               Exit Sub            ' update failed, so exit the event.
            Else
               iColsUpdated = iColsUpdated + 1
            End If
       End If
    Next i

    If iColsUpdated > 0 Then
      rs_Pressures.Update
      rs.Update
      DataChanged = True
      DoUpdateBatch
      dbgPressures.RefreshRow WriteLocation
    End If

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_UnboundWriteData"
  Resume Next 'exit_sub
      
End Sub


Private Sub dtpDateTime_Change()
    'dtpDateTime.DataChanged = True
    If Not IsNull(dtpDateTime.value) Then
        dbgPressures.Splits(0).Columns(dbgPressures.Col).value = Format(dtpDateTime.value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
    Else
        On Error Resume Next
        dbgPressures.Splits(0).Columns(dbgPressures.Col).value = ""
        On Error GoTo 0
    End If
    dtpDateTime.DataChanged = False
End Sub

Private Sub dtpDateTime_CloseUp()
    dtpDateTime.DataChanged = True
    If Not IsNull(dtpDateTime.value) Then
        dbgPressures.Splits(0).Columns(dbgPressures.Col).value = Format(dtpDateTime.value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
    Else
        On Error Resume Next
        dbgPressures.Splits(0).Columns(dbgPressures.Col).value = ""
        On Error GoTo 0
    End If
    dtpDateTime.Visible = False

End Sub

Private Sub dtpDateTime_GotFocus()
    bInTimePicker = True
    'dtpDateTime.Left = dbgPressures.Splits(0).Columns(dbgPressures.Col).Left
End Sub

Private Sub dtpDateTime_KeyPress(KeyAscii As Integer)
    dtpDateTime.DataChanged = True
End Sub

Private Sub dtpDateTime_LostFocus()
    dtpDateTime.Refresh
    dtpDateTime.Visible = False
    DoEvents
'    Debug.Print dtpDateTime.DataChanged, dtpDateTime.Value
End Sub

Private Sub dtpDateTime_Validate(Cancel As Boolean)
    If Not dtpDateTime.DataChanged Then Exit Sub
    If Not IsNull(dtpDateTime.value) Then
        dbgPressures.Splits(0).Columns(dbgPressures.Col).value = Format(dtpDateTime.value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
    Else
        On Error Resume Next
        dbgPressures.Splits(0).Columns(dbgPressures.Col).value = ""
        On Error GoTo 0
    End If
    dtpDateTime.DataChanged = False
    dtpDateTime.Visible = False

End Sub

Private Sub Form_Activate()
Static bBeenHere As Boolean
   'dbgPressures.SetFocus
   'dbgPressures.Col = 0
   'dbgPressures.Row = 0
    
    If Not bBeenHere Then
        Me.WindowState = vbMaximized
        bBeenHere = True
    End If

End Sub

Private Sub Form_Initialize()
    bWriteOK = True
End Sub

'Private Sub visibleGridColoumn(ByVal pdbgPressures As TDBGrid, ByVal bVisible As Boolean)
'   With pdbgPressures
'      'Set widths for Time/Date fields
'
'      'If (i = 5) Or (i = 18) Or (i = 21) Then
'
'      .Columns(2).Visible = Not bVisible
'      .Columns(4).Visible = Not bVisible
'      .Columns(6).Visible = Not bVisible
'      .Columns(9).Visible = Not bVisible
'      .Columns(10).Visible = Not bVisible
'      .Columns(11).Visible = Not bVisible
'      .Columns(12).Visible = Not bVisible
'      .Columns(13).Visible = Not bVisible
'
'      .Columns(14).Visible = Not bVisible
'      .Columns(15).Visible = Not bVisible
'      .Columns(16).Visible = Not bVisible
'      .Columns(17).Visible = Not bVisible
'      .Columns(19).Visible = Not bVisible
'      .Columns(20).Visible = Not bVisible
'      .Columns(22).Visible = Not bVisible
'      .Columns(25).Visible = Not bVisible
'
'      .Columns(26).Visible = Not bVisible
'      .Columns(27).Visible = Not bVisible
'      .Columns(28).Visible = Not bVisible
'      .Columns(29).Visible = Not bVisible
'      .Columns(30).Visible = Not bVisible
'      .Columns(31).Visible = Not bVisible
'      .Columns(32).Visible = Not bVisible
'      .Columns(33).Visible = Not bVisible
'      .Columns(34).Visible = Not bVisible
'      .Columns(35).Visible = Not bVisible
'
'      .Columns(36).Visible = Not bVisible
'      .Columns(37).Visible = Not bVisible
'      .Columns(38).Visible = Not bVisible
'      .Columns(39).Visible = Not bVisible
'      .Columns(40).Visible = Not bVisible
'      .Columns(41).Visible = Not bVisible
'      .Columns(42).Visible = Not bVisible
'      .Columns(43).Visible = Not bVisible
'      .Columns(44).Visible = Not bVisible
'      .Columns(45).Visible = Not bVisible
'
'      .Columns(46).Visible = Not bVisible
'
'
'
'
'
'
'      .Columns(47).Visible = bVisible
'      .Columns(48).Visible = bVisible
'      .Columns(49).Visible = bVisible
'      .Columns(50).Visible = bVisible
'      .Columns(51).Visible = bVisible
'
'      .Columns(52).Visible = bVisible
'      .Columns(53).Visible = bVisible
'      .Columns(54).Visible = bVisible
'      .Columns(55).Visible = bVisible
'      .Columns(56).Visible = bVisible
'      .Columns(57).Visible = bVisible
'      .Columns(58).Visible = bVisible
'      .Columns(59).Visible = bVisible
'      .Columns(60).Visible = bVisible
'      .Columns(61).Visible = bVisible
'
'      .Columns(62).Visible = bVisible
'      .Columns(63).Visible = bVisible
'      .Columns(64).Visible = bVisible
'      .Columns(65).Visible = bVisible
'      .Columns(66).Visible = bVisible
'      .Columns(67).Visible = bVisible
'      .Columns(68).Visible = bVisible
'      .Columns(69).Visible = bVisible
'      .Columns(70).Visible = bVisible
'      .Columns(71).Visible = bVisible
'
'      .Columns(72).Visible = bVisible
'      .Columns(73).Visible = bVisible
'      .Columns(74).Visible = bVisible
'      .Columns(75).Visible = bVisible
'      .Columns(76).Visible = bVisible
'   End With
'End Sub

Private Sub Form_Load()
  

  Dim i, icol As Integer
  Dim rsGridSetup As ADODB.Recordset
 'Dim rs_Formations As adodb.Recordset
' Dim dbGridSetup As adodb.Database
  Dim sSql As String
'x  Dim colWLP As Object
  Dim Item As TrueDBGrid80.ValueItem
  Dim cItem As TrueDBGrid80.ValueItem
  Dim sCap As String
  Dim X As Variant
   
Dim rsGradient As ADODB.Recordset
Dim oPtA As PDSIGraphing.CSeriesPoint, oPtB As PDSIGraphing.CSeriesPoint
Dim oTrend As PDSIGraphing.CTrend
Dim oColumn As TrueDBGrid80.Column
Dim oButton As MSComctlLib.Button
Dim sSetting As String
Dim oPaste As Object 'PDSIPaste.StdFunctions

On Error GoTo err_handler
    
   FontFormControls Me
   
   m_GotProperties = False
   m_CurViewID = ""
   ReleaseObject oFrmDataViewer
   
   ReleaseObject oRSSurvey
   ReleaseObject oUOMSurvey
    
   'm_GroupSeries = 0 'Default Well
   'm_GroupSeries = 1  'Default Hole
   m_GroupSeries = 3  'Update YFC20251001 Default Suite, Run
   

   ReDim sSelectIDArr(0)
   
   Me.Icon = mdiGeois.Icon
   
   bPressureViews = False
   RWEB_Open
   sSql = "SELECT * FROM WLPView"
   Set rsGridSetup = New ADODB.Recordset
   On Error Resume Next
   rsGridSetup.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   On Error GoTo err_handler
   If rsGridSetup.State <> adStateClosed Then
      bPressureViews = True
   End If
   RWEB_Close
   ReleaseObject rsGridSetup
   
   fraLegend.Caption = "" 'Legend"
   lblOilPoint.Left = (Screen.TwipsPerPixelX * 4)
   lblGasPoint.Left = lblOilPoint.Left + lblOilPoint.Width + (Screen.TwipsPerPixelX * 4)
   lblWaterPoint.Left = lblGasPoint.Left + lblGasPoint.Width + (Screen.TwipsPerPixelX * 4)
   lblOutlierPoint.Left = lblWaterPoint.Left + lblWaterPoint.Width + (Screen.TwipsPerPixelX * 4)
   lblNormalPoint.Left = lblOutlierPoint.Left + lblOutlierPoint.Width + (Screen.TwipsPerPixelX * 4)
   lblSamplePoint.Left = lblNormalPoint.Left + lblNormalPoint.Width + (Screen.TwipsPerPixelX * 4)
   fraLegend.Width = lblSamplePoint.Left + lblSamplePoint.Width + (Screen.TwipsPerPixelX * 4)
   
'"Rig_RT_Above_datum"

    bAutoScale = True
    
    bInTimePicker = False
    
   
    
    
   '201510212 - Erwin
   'Modify, add column Delete, move all column to right one order
   dbgPressures.Columns(77).Locked = False
   dbgPressures.Columns(77).FilterButton = False
   dbgPressures.Columns(77).Button = False
   dbgPressures.Columns(77).ButtonAlways = False
   dbgPressures.Columns(77).ButtonText = True
   dbgPressures.Columns(77).FetchStyle = dbgFetchCellStyleColumn
   dbgPressures.Columns(77).Width = 300
   
'   dbgPressures.Columns(47).Locked = False
'   dbgPressures.Columns(47).FilterButton = False
'   dbgPressures.Columns(47).Button = False
'   dbgPressures.Columns(47).ButtonAlways = False
'   dbgPressures.Columns(47).ButtonText = True
'   dbgPressures.Columns(47).FetchStyle = dbgFetchCellStyleColumn
'   dbgPressures.Columns(47).Width = 300
    
'  dbgPressures.Columns(47).Width = 21 * Screen.TwipsPerPixelX
'  dbgPressures.Columns(47).HeadingStyle.ForegroundPicture = mdiGeois.imlInterpolate.ListImages(1).Picture 'dbgFormation.Styles("Lesson").ForegroundPicture
'  dbgPressures.Columns(47).HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly 'dbgFormation.Styles("Lesson").ForegroundPicturePosition
'  dbgPressures.Columns(47).HeadingStyle.TransparentForegroundPicture = True
    
   dbgPressures.Columns(5).Button = True
   dbgPressures.Columns(5).ButtonAlways = False
   dbgPressures.Columns(5).ButtonPicture = mdiGeois.imlInterpolate.ListImages(2).Picture
   
   dbgPressures.Columns(6).Button = True
   dbgPressures.Columns(6).ButtonAlways = False
   dbgPressures.Columns(6).ButtonPicture = mdiGeois.imlInterpolate.ListImages(2).Picture
   
' set units conversion object
  Set cu = frmWLPressureHeader.cu
  stbl = "Wireline_Pressure_Data_Table"
   
   With dbgPressures.Splits(0)
      'Set widths for Time/Date fields
      .Columns(8).Width = 2000
      .Columns(11).Width = 2000
      .Columns(14).Width = 2000
      .Columns(17).Width = 2000
      .Columns(19).Width = 2000
      .Columns(34).Width = 2000
      .Columns(35).Width = 2000
      .Columns(44).Width = 2000
      .Columns(45).Width = 2000
      
      .Columns(8).Order = .Columns(0).Order + 1
      .Columns(3).Order = .Columns(0).Order + 2
      .Columns(5).Order = .Columns(0).Order + 3
      .Columns(7).Order = .Columns(0).Order + 4
      .Columns(75).Order = .Columns(13).Order + 1
      .Columns(76).Order = .Columns(13).Order + 2
      
      .Columns(47).Order = .Columns(45).Order + 1
      .Columns(67).Order = .Columns(47).Order + 1
      .Columns(48).Order = .Columns(47).Order + 2
      .Columns(49).Order = .Columns(48).Order + 1
      .Columns(50).Order = .Columns(49).Order + 1
      .Columns(51).Order = .Columns(50).Order + 1
      .Columns(52).Order = .Columns(51).Order + 1
      .Columns(53).Order = .Columns(52).Order + 1
      '.Columns(13).Order = .Columns(52).Order + 2
      .Columns(72).Order = .Columns(52).Order + 2
      .Columns(73).Order = .Columns(52).Order + 3
      .Columns(74).Order = .Columns(52).Order + 4
      .Columns(15).Order = .Columns(52).Order + 5
      .Columns(23).Order = .Columns(52).Order + 6
      .Columns(54).Order = .Columns(52).Order + 7
      .Columns(55).Order = .Columns(52).Order + 8
      .Columns(56).Order = .Columns(55).Order + 1
      .Columns(57).Order = .Columns(56).Order + 1
      .Columns(58).Order = .Columns(57).Order + 1
      .Columns(63).Order = .Columns(57).Order + 2
      .Columns(64).Order = .Columns(63).Order + 1
      .Columns(66).Order = .Columns(64).Order + 1
      .Columns(65).Order = .Columns(66).Order + 1
      .Columns(68).Order = .Columns(65).Order + 1
      .Columns(69).Order = .Columns(68).Order + 1
      .Columns(59).Order = .Columns(68).Order + 2
      .Columns(60).Order = .Columns(59).Order + 1
      .Columns(61).Order = .Columns(60).Order + 1
      .Columns(62).Order = .Columns(61).Order + 1
      .Columns(70).Order = .Columns(61).Order + 2
      .Columns(71).Order = .Columns(70).Order + 1
      .Columns(24).Order = .Columns(70).Order + 2
      

      
      'YFC 20251020 == Lock for coloum 72 InitialFormationEMW, 73 RepeatFormationEMW1, 74 RepeatFormationEMW2
      .Columns(72).Locked = True
      .Columns(73).Locked = True
      .Columns(74).Locked = True
      
      

      'Run #
'      Set oColumn = .Columns.Add(47)
'      .Columns(47).Order = 0
'      .Columns(47).Caption = "Run"
'      .Columns(47).Width = .Columns(0).Width
'      dbgPressures.LeftCol = 47
      
      Set oColumn = .Columns.Add(77)
      .Columns(77).Order = 0
      .Columns(77).Caption = "Run"
      .Columns(77).Width = .Columns(0).Width
      dbgPressures.LeftCol = 77
      '.LeftCol = 47
      'oColumn.L
      On Error Resume Next
         'dbgPressures.Splits(0).Columns(47).Merge = dbgMergeFree  'True
         dbgPressures.Splits(0).Columns(77).Merge = dbgMergeFree  'True
      On Error GoTo err_handler
    
'      'EMW - Hydrostatic before a
'      Set oColumn = .Columns.Add(48)
'      oColumn.Order = .Columns(9).Order + 1
'      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HB " & cu.Label(stbl, "Hydrostatic_before_psia") & "a)"
'      oColumn.Width = .Columns(9).Width
'      oColumn.Locked = True
'
'      'EMW - Hydrostatic before g
'      Set oColumn = .Columns.Add(49)
'      oColumn.Order = .Columns(10).Order + 1
'      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HB " & cu.Label(stbl, "Hydrostatic_before_psig") & "g)"
'      oColumn.Width = .Columns(10).Width
'      oColumn.Locked = True
'
'      'EMW - FSIP
'      Set oColumn = .Columns.Add(50)
'      oColumn.Order = .Columns(18).Order + 1
'      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(FSIP " & cu.Label(stbl, "FSIP_psia") & "a)"
'      'FSIP_psia
'      oColumn.Width = .Columns(18).Width
'      oColumn.Locked = True
'
'      'EMW - Hydrostatic_After_psia
'      Set oColumn = .Columns.Add(51)
'      oColumn.Order = .Columns(21).Order + 1
'      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HA " & cu.Label(stbl, "Hydrostatic_after_psia") & "a)"
'      oColumn.Width = .Columns(21).Width
'      oColumn.Locked = True
'
'      'EMW - Hydrostatic_After_psig
'      Set oColumn = .Columns.Add(52)
'      oColumn.Order = .Columns(22).Order + 1
'      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HA " & cu.Label(stbl, "Hydrostatic_after_psig") & "g)"
'      oColumn.Width = .Columns(22).Width
'      oColumn.Locked = True

      
      'EMW - Hydrostatic before a
      Set oColumn = .Columns.Add(78)
      oColumn.Order = .Columns(9).Order + 1
      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HB " & cu.Label(stbl, "Hydrostatic_before_psia") & "a)"
      oColumn.Width = .Columns(9).Width
      oColumn.Locked = True
      
      'EMW - Hydrostatic before g
      Set oColumn = .Columns.Add(79)
      oColumn.Order = .Columns(10).Order + 1
      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HB " & cu.Label(stbl, "Hydrostatic_before_psig") & "g)"
      oColumn.Width = .Columns(10).Width
      oColumn.Locked = True
    
      'EMW - FSIP
      Set oColumn = .Columns.Add(80)
      oColumn.Order = .Columns(18).Order + 1
      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(FSIP " & cu.Label(stbl, "FSIP_psia") & "a)"
      'FSIP_psia
      oColumn.Width = .Columns(18).Width
      oColumn.Locked = True
    
      'EMW - Hydrostatic_After_psia
      Set oColumn = .Columns.Add(81)
      oColumn.Order = .Columns(21).Order + 1
      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HA " & cu.Label(stbl, "Hydrostatic_after_psia") & "a)"
      oColumn.Width = .Columns(21).Width
      oColumn.Locked = True
    
      'EMW - Hydrostatic_After_psig
      Set oColumn = .Columns.Add(82)
      oColumn.Order = .Columns(22).Order + 1
      oColumn.Caption = "EMW (" & cu.Label("MUD_DATA", "MudWeight") & ")" & vbCr & "(HA " & cu.Label(stbl, "Hydrostatic_after_psig") & "g)"
      oColumn.Width = .Columns(22).Width
      oColumn.Locked = True
      

      
      'Run #
      'Set oColumn = .Columns.Add(53)
      Set oColumn = .Columns.Add(83)
'      .Columns(53).Order = 0
'      .Columns(53).Caption = "WPDAuto"
'      .Columns(53).Width = 0
'      .Columns(53).Visible = False
      
      .Columns(83).Order = 0
      .Columns(83).Caption = "WPDAuto"
      .Columns(83).Width = 0
      .Columns(83).Visible = False
      
      .Columns(5).HeadFont.Bold = True
      .Columns(18).HeadFont.Bold = True
   End With
   
   bLoading = True

'   Hook Me.hwnd
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If


sglSplitMinLimit = 2280: sglSplitMaxLimit = 5000
sglGraphSplitMinLimit = 2000: sglGraphSplitMaxLimit = 4500

picPrint(0).BorderStyle = 0
picFrame2.BorderStyle = 0

   'Setup Toolbar
   tbrWireline.Align = vbAlignTop
   tbrWireline.Appearance = cc3D
   tbrWireline.BorderStyle = ccFixedSingle
   tbrWireline.Style = tbrFlat 'tbrStandard

   tbrWireline.ImageList = imgTool
   tbrWireline.Buttons("Gamma").Image = "imgCurve"
   tbrWireline.Buttons("Gamma").Enabled = bWriteOK 'And modMain.blnWritePressure
   tbrWireline.Buttons("ZoomIn").Image = "imgZoomIn"
   tbrWireline.Buttons("UnZoom").Image = "imgZoomOut"
   tbrWireline.Buttons("Gradient").Image = "imgGradient"
   tbrWireline.Buttons("Gradient").Enabled = bWriteOK 'And modMain.blnWritePressure
   tbrWireline.Buttons("Print").Image = "imgPrint"
   tbrWireline.Buttons("OpsDiary").Image = "imgOpsDiary"
   tbrWireline.Buttons("OpsDiary").Enabled = modMain.blnReadMorningReport
      
   
   
   

   If bPressureViews Then
      tbrWireline.Buttons("Sampling").Image = "imgSample"
      tbrWireline.Buttons("GridSetup").Image = "imgGrid"
   End If
   
'If Not bPressureViews Then
   tbrWireline.Buttons("btnNewView").Enabled = bPressureViews 'False
   tbrWireline.Buttons("btnNewView").Visible = bPressureViews 'False
   tbrWireline.Buttons("btnNewView").Image = "imgNew"
   
   tbrWireline.Buttons("btnOpenView").Enabled = bPressureViews 'False
   tbrWireline.Buttons("btnOpenView").Visible = bPressureViews 'False
   tbrWireline.Buttons("btnOpenView").Image = "imgOpen"
   
   tbrWireline.Buttons("btnSaveView").Enabled = (bPressureViews And bWriteOK And objCurrentUser.HasAccess(PressureTemplateSave))  'False
   tbrWireline.Buttons("btnSaveView").Visible = (bPressureViews And bWriteOK And objCurrentUser.HasAccess(PressureTemplateSave)) 'False
   tbrWireline.Buttons("btnSaveView").Image = "imgSave"
   
   tbrWireline.Buttons("btnViewProperties").Enabled = bPressureViews 'False
   tbrWireline.Buttons("btnViewProperties").Visible = bPressureViews 'False
   tbrWireline.Buttons("btnViewProperties").Image = "imgProperties"
   
   
   tbrWireline.Buttons("WellSelect").Enabled = (bPressureViews And bWriteOK) ' And modMain.blnWritePressure) 'False
   tbrWireline.Buttons("WellSelect").Visible = bPressureViews 'False
   tbrWireline.Buttons("WellSelect").Image = "imgSelect"
   
   tbrWireline.Buttons("btnGroup").Enabled = False 'bPressureViews 'False
   tbrWireline.Buttons("btnGroup").Visible = False 'bPressureViews 'False
   tbrWireline.Buttons("btnGroup").Image = "imgGroup"
   
   tbrWireline.Buttons("btnClearGroup").Enabled = False 'bPressureViews 'False
   tbrWireline.Buttons("btnClearGroup").Visible = False 'bPressureViews 'False
   tbrWireline.Buttons("btnClearGroup").Image = "imgClearGroup"
   
   tbrWireline.Buttons("btnPointSelect").Enabled = False 'bPressureViews 'False
   tbrWireline.Buttons("btnPointSelect").Visible = False 'bPressureViews 'False
   tbrWireline.Buttons("btnPointSelect").Image = "imgSelectSeries" '"imgSelectPoint"
   
   tbrWireline.Buttons("Regression").Enabled = (bPressureViews And bWriteOK) ' And modMain.blnWritePressure) 'False
   tbrWireline.Buttons("Regression").Visible = bPressureViews 'False
   tbrWireline.Buttons("Regression").Image = "imgRegression"

   tbrWireline.Buttons("btnTextObj").Enabled = (bPressureViews And bWriteOK) ' And modMain.blnWritePressure) 'False
   tbrWireline.Buttons("btnTextObj").Visible = bPressureViews 'False
   tbrWireline.Buttons("btnTextObj").Image = "imgText"
   
   tbrWireline.Buttons("btnHorizontal").Enabled = (bPressureViews And bWriteOK) ' And modMain.blnWritePressure) 'False
   tbrWireline.Buttons("btnHorizontal").Visible = bPressureViews 'False
   tbrWireline.Buttons("btnHorizontal").Image = "imgHorizontal"
   
   tbrWireline.Buttons("btnSeriesSelect").Enabled = (bPressureViews And bWriteOK) ' And modMain.blnWritePressure) 'False
   tbrWireline.Buttons("btnSeriesSelect").Visible = bPressureViews 'False
   tbrWireline.Buttons("btnSeriesSelect").Image = "imgSelectSeries"
   
   tbrWireline.Buttons("btnDelete").Enabled = (bPressureViews And bWriteOK And objCurrentUser.HasAccess(PressureTemplateSave))
   tbrWireline.Buttons("btnDelete").Visible = bPressureViews
   tbrWireline.Buttons("btnDelete").Image = "imgDelete"
   
   tbrWireline.Buttons("btnDataView").Enabled = bPressureViews
   tbrWireline.Buttons("btnDataView").Visible = bPressureViews
   tbrWireline.Buttons("btnDataView").Image = "imgOpenBook"
   
   tbrWireline.Buttons("btnPaste").Enabled = (bPressureViews And bWriteOK And modMain.blnWritePressure)
   tbrWireline.Buttons("btnPaste").Visible = bPressureViews
   tbrWireline.Buttons("btnPaste").Image = "imgPaste"
   
   
   tbrWireline.Buttons("btnCopy").Enabled = bPressureViews
   tbrWireline.Buttons("btnCopy").Visible = bPressureViews
   tbrWireline.Buttons("btnCopy").Image = "imgCopy"
   
   tbrWireline.Buttons("btnExportGridExcel").Enabled = bPressureViews
   tbrWireline.Buttons("btnExportGridExcel").Visible = bPressureViews
   tbrWireline.Buttons("btnExportGridExcel").Image = "imgExportExcel"
   
'   tbrWireline.Buttons("btnEdit").Enabled = (bPressureViews And bWriteOK And modMain.blnWritePressure)  'False
'   tbrWireline.Buttons("btnEdit").Visible = bPressureViews 'False
'   tbrWireline.Buttons("btnEdit").Image = "imgEdit"
'
'   tbrWireline.Buttons("btnBrowse").Enabled = bPressureViews
'   tbrWireline.Buttons("btnBrowse").Visible = bPressureViews 'False
'   tbrWireline.Buttons("btnBrowse").Image = "imgBrowse"
   
   On Error Resume Next
   Set oPaste = Nothing
   Set oPaste = New PDSIPaste.StdFunctions
   If oPaste Is Nothing Then
      tbrWireline.Buttons("btnPaste").Enabled = False
   End If
   ReleaseObject oPaste
   On Error GoTo err_handler
   
   If bReplSubscription Then
      tbrWireline.Buttons("btnSync").Enabled = bPressureViews  'False
      'tbrWireline.Buttons("btnSync").Visible = bPressureViews 'False
   Else
      tbrWireline.Buttons("btnSync").Enabled = False
      'tbrWireline.Buttons("btnSync").Visible = False
   End If
   tbrWireline.Buttons("btnSync").Image = "imgLaptop"
   
   tbrWireline.Buttons("btnDiscuss").Image = "imgDiscuss"
   tbrWireline.Buttons("HideEmptyColumns").Image = "imgHideEmptyColumns"
   
   If bPressureViews Then
      graPressure.AllowDynamicSelection = True
   End If
   'btnSeriesSelect
'End If
   
   If bPressureViews Then
      For Each oButton In tbrWireline.Buttons
         'If CStr(oButton.Image) <> "" And CStr(oButton.Image) <> "0" Then
            oButton.Caption = ""
         'End If
      Next
      tbrWireline.TextAlignment = tbrTextAlignBottom
   Else
      For Each oButton In tbrWireline.Buttons
         oButton.Caption = oButton.Tag
      Next
      tbrWireline.TextAlignment = tbrTextAlignRight
   End If
   
   Frame2.BorderStyle = 0

   graGamma.Appearance = 1
   graGamma.BorderStyle = 1
   graGamma.GraphLegend.vAlign = vAlignBottom
   
   graPressure.Appearance = 1
   graPressure.BorderStyle = 1
   graPressure.TrendLabelContents = tlGradient
   'graPressure.TrendLabelUnits = Cu.Label("Wireline_Pressure_Data_Table", "FSIP_psia") & "/" & Cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS")
   graPressure.TrendLabelUnits = cu.Label("Wireline_Pressure_Gradient_Table", "Gradient")
   graPressure.InterceptUnits = cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS")
   
   'graPressure.AllowDragLines = False
   mvarAllowDragLines = bWriteOK 'And modMain.blnWritePressure  'False
   
imgSplitter.ZOrder 0
picSplitter.ZOrder 0
picSplitter.Visible = False

imgGraphSplitter.Visible = False
imgGraphSplitter.ZOrder 0
imgGraphSplitter.Move 100, 0, (Screen.TwipsPerPixelX * 5), picGraph.ScaleHeight
With imgGraphSplitter
   picGraphSplitter.Move .Left, .Top, .Width, .Height
End With
picGraphSplitter.ZOrder 0
picGraphSplitter.Visible = False

' UOM Conversion arrays:-
'  fNames = Array("Pretest_Depth_MD", "Programmed_Depth_MD", "Pretest_Depth_TVDSS", _
'    "Programmed_depth_TVDSS", "Hydrostatic_before_psia", "Hydrostatic_Before_psig", _
'    "Draw_Down_Volume", "IFP_psia", "FFP_psia", "ISIP_psia", "FSIP_psia", _
'    "Gauge_Temperature", "Hydrostatic_After_psia", "Hydrostatic_After_psig", "Mobility", _
'    "Minimum_Pressure_psia", "Volume_Pumped", "Resistivity_Initial", "Resistivity_End", _
'    "oil_gradient", "gas_gradient", "water_gradient", "hydro_gradient")
    
    '"oil_gradient", "gas_gradient", "water_gradient", "hydro_gradient",

  fNames = Array("Pretest_Depth_MD", "Programmed_Depth_MD", "Pretest_Depth_TVDSS", "Programmed_depth_TVDSS", "Hydrostatic_before_psia", "Hydrostatic_Before_psig", "Draw_Down_Volume", "IFP_psia", "FFP_psia", "ISIP_psia", _
                  "FSIP_psia", "Gauge_Temperature", "Hydrostatic_After_psia", "Hydrostatic_After_psig", "Mobility", "Minimum_Pressure_psia", "Volume_Pumped", "Resistivity_Initial", "Resistivity_End", "WellDeviation", _
                  "PretestDuration1", "PretestDuration2", "AnnualPressureBefore", "AnnualPressureAfter", "InitialDrawDownPressure", "RepeatDrawDownPressure1", "RepeatDrawDownPressure2", "TotalTestTime", "TimeSinceDrilled", "MudWeight", _
                  "FinalTemperature", "SixSecSlope", "ProbeOrientation", "CirculationRate", "InitialFormationEMW", "RepeatFormationEMW1", "RepeatFormationEMW2", "RepeateFormationPressure1", "RepeateFormationPressure2", _
                  "PretestRate1", "PretestVol1", "PretestRate2", "PretestVol2", _
                  "oil_gradient", "gas_gradient", "water_gradient", "hydro_gradient")
    
' grid columns:-
'                        3                      4                       5
' fNames = Array("Pretest_Depth_MD", "Programmed_Depth_MD", "Pretest_Depth_TVDSS", _
'                        6                      9                    10
'    "Programmed_depth_TVDSS", "Hydrostatic_before_psia", "Hydrostatic_Before_psig", _
'         12                13         15          16            18
'    "Draw_Down_Volume", "IFP_psia", "FFP_psia", "ISIP_psia", "FSIP_psia", _
'              20                 21                          22                  23
'    "Gauge_Temperature", "Hydrostatic_After_psia", "Hydrostatic_After_psig", "Mobility", _
'              36                  37                     40                     41
'    "Minimum_Pressure_psia", "Volume_Pumped", "Resistivity_Initial", "Resistivity_End", _
'     47
'"WellDeviation", _
'     54                       55                       56                      57                           58                         59                60              61             62                63
'"AnnualPressureBefore", "AnnualPressureAfter", "InitialDrawDownPressure", "RepeatDrawDownPressure1", "RepeatDrawDownPressure2", "TotalTestTime", "TimeSinceDrilled", "MudWeight", "FinalTemperature", "SixSecSlope",
'       64                   65                72                       73                      74                      75                         76
' "ProbeOrientation", "CirculationRate", "InitialFormationEMW", "RepeatFormationEMW1", "RepeatFormationEMW2", "RepeateFormationPressure1", "RepeateFormationPressure2", _
'      50                  53                48                49             51               52
'"PretestDuration1", "PretestDuration2", "PretestRate1", "PretestVol1", "PretestRate2", "PretestVol2", _

                  
'
'    "oil_gradient", "gas_gradient", "water_gradient", "hydro_gradient")
  
  
'  fCols = Array(3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, _
'    20, 21, 22, 23, 36, 37, 40, 41)                      '..grid column fields
    
  fCols = Array(3, 4, 5, 6, 9, 10, 12, 13, 15, 16, _
               18, 20, 21, 22, 23, 36, 37, 40, 41, 47, _
               50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, _
               64, 65, 72, 73, 74, 75, 76, 48, 49, 51, 52)                      '..grid column fields
                                                               
  fmt = Array("0.0", "0.0", "0.0", "0.0", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
            "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
            "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00")          '..format decimals
            
            
'  fmtTamb = Array("0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
'                  "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00")

'   fmt = Array("0.0", "0.0", "0.0", "0.0", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
'               "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
'               "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
'               "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", "0.00", _
'               "0.00")          '..format decimals
    

    With cboSortOrder
        .Clear
        .AddItem "Pretest Number"
        .AddItem "Programmed_Number"
        .AddItem "Pretest Depth (MD)"
        .AddItem "Programmed Depth (MD)"
        .AddItem "Pretest Depth (TVD" & Current.Well.ElevationCode & ")" 'SS)"
        .AddItem "Programmed Depth (TVD" & Current.Well.ElevationCode & ")" 'SS)"
        
        .ListIndex = 0
    End With
    
    lCurrentLoggingSuite = frmWLPressureHeader.lCurrentLoggingSuite
    lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
    lCurrentType = frmWLPressureHeader.lCurrentType
    CurrentType = frmWLPressureHeader.lCurrentType 'Untuk Passing di GridSetup

   sSuiteNo = IIf(IsNull(frmWLPressureHeader.SuiteNo), "", frmWLPressureHeader.SuiteNo)
   sRunNo = frmWLPressureHeader.RunNo

      ReDim sSelectIDArr(0)
      sSelectIDArr(0) = lCurrentLoggingRun
      sSelectID = lCurrentLoggingRun
      'sSelectSQL = lCurrentLoggingRun

'   If lCurrentType = "WIRELINEP" Then
'      Me.Caption = "Wireline Pressure Formation Data"
'
'      Call visibleGridColoumn(False)
'
'   ElseIf lCurrentType = "LWDP" Then
'      Me.Caption = "LWD Pressure Formation Data"
'
'      Call visibleGridColoumn(True)
'   End If
    
    SetupGridRecordSet
    
    
    
    'SetupGraphRecordSet

'    Set rs_Pressures = New ADODB.Recordset
'    Set rs = New ADODB.Recordset       'clone of rs_Pressures
'
'    sSQL = _
'      "SELECT     FTAuto, WPDAuto, WRAuto, Pretest_Number, Programmed_Number, " _
'      & "         Mini_pretest_Number, Pretest_Depth_MD, Programmed_Depth_MD, " _
'      & "         Pretest_Depth_TVDSS, Programmed_depth_TVDSS, Set_Time, " _
'      & "         Hydrostatic_before_psia, Hydrostatic_Before_psig, Start_DD_Time, " _
'      & "         Draw_Down_Volume, IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, " _
'      & "         Start_Shut_in_Time, FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
'      & "         Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, Comments, " _
'      & "         Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, " _
'      & "         Oil_Series, Oil_Series_Name, Water_Point, Water_Series, " _
'      & "         Water_Series_Name, Outlier_Point, Outlier_Series, Outlier_Series_Name, " _
'      & "         Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, " _
'      & "         Volume_Pumped, OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, " _
'      & "         Resistivity_End, Variable_Throttle, Throttle_setting, " _
'      & "         Open_To_Chamber_Time, Seal_Chamber_Time, oil_gradient, " _
'      & "         oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, " _
'      & "         water_gradient_series , hydro_gradient, Pretest_Result " _
'      & "FROM     Wireline_Pressure_Data_Table " _
'      & "WHERE    WRAuto = " & SqlChar(lCurrentLoggingRun) _
'      & "ORDER BY PreTest_Depth_TVDSS, Pretest_Number, Mini_Pretest_Number ASC" 'Pretest_Number, Mini_Pretest_Number"
'        rs_Pressures.Sort = "PreTest_Depth_TVDSS, Pretest_Number, Mini_Pretest_Number ASC"
'
'    rs_Pressures.CursorLocation = adUseClient
'    RWEB_Open
'    rs_Pressures.open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    rs_Pressures.Properties("Update Criteria") = adCriteriaKey
'    Set rs_Pressures.ActiveConnection = Nothing
'
'    'UOM clone  - display only
'    rs.open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    rs.Properties("Update Criteria") = adCriteriaKey
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
'
'    Do While Not rs.EOF
'      For i = LBound(fNames) To UBound(fNames)
'        Set fld = rs.fields(fNames(i))
'        x = cu.getX(stbl, fld.Name, fld.value)
'        rs.fields(fNames(i)).value = x
'      Next
'      rs.MoveNext
'    Loop
'
'
'    MaxRow = rs_Pressures.RecordCount
'    MaxCol = 47
'    dbgPressures.Rebind
'    If MaxRow > 0 Then
'      rs_Pressures.MoveFirst
'      dbgPressures.Bookmark = MakeBookmark(rs_Pressures.AbsolutePosition)
'    End If
  
  '---
  
' set UOM labels on grid
  For i = LBound(fCols) To UBound(fCols)
    Set fld = rs_Pressures.Fields(fNames(i))
    sCap = dbgPressures.Columns(fCols(i)).Caption
    dbgPressures.Columns(fCols(i)).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
  
   sCap = dbgPressures.Columns(5).Caption
   sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
   dbgPressures.Columns(5).Caption = sCap
  
   sCap = dbgPressures.Columns(6).Caption
   sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
   dbgPressures.Columns(6).Caption = sCap
  
  dbgPressures.FetchRowStyle = True
  
   
 'setup formations tdbgdropdown
  GetFormations Xformation, cu, "", 1
  TDBDDFormations.Array = Xformation
  TDBDDFormations.Refresh
  
  dbgPressures.Columns(7).ValueItems.Clear
  dbgPressures.Columns(7).ValueItems.Translate = True
  Set cItem = New TrueDBGrid80.ValueItem
  For i = 1 To Xformation.UpperBound(1)
    cItem.DisplayValue = Xformation(i, 1)
    cItem.value = Xformation(i, 0)
    dbgPressures.Columns(7).ValueItems.Add cItem
  Next
  
' set UOM labels on formations dropdown grid
  sCap = TDBDDFormations.Columns(4).Caption
  TDBDDFormations.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", _
      "Actual_Prognosis_MD") & Mid(sCap, InStr(sCap, "(x") + 2)
      
  sCap = TDBDDFormations.Columns(5).Caption
  TDBDDFormations.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", _
      "Actual_Prognosis_TVD") & Mid(sCap, InStr(sCap, "(x") + 2)
  
  
         
  If lCurrentType = SWIRELINE Then
      Me.Caption = "Wireline Pressure Formation Data"
   ElseIf lCurrentType = SLWD Then
      Me.Caption = "LWD Pressure Formation Data"
   End If
         
         
   SetupGridColumns GridSettings
    
  
'   If lCurrentType = "WIRELINEP" Then
'      Call visibleGridColoumnFalse
'   ElseIf lCurrentType = "LWDP" Then
'      Call visibleGridColoumn(True)
'   End If

  dbgPressures.AllowAddNew = bWriteOK And modMain.blnWritePressure
  dbgPressures.AllowDelete = bWriteOK And modMain.blnWritePressure
  dbgPressures.AllowUpdate = bWriteOK And modMain.blnWritePressure
'  btnGridSetup.Enabled = bWriteOK And modMain.blnWritePressure
  tbrWireline.Buttons("GridSetup").Enabled = bWriteOK 'And modMain.blnWritePressure

'  btnExport.Enabled = rs_Pressures.RecordCount > 0
  tbrWireline.Buttons("Export").Enabled = rs_Pressures.RecordCount > 0
  tbrWireline.Buttons("Export").Enabled = False
  tbrWireline.Buttons("Export").Visible = False
  
'  btnSampling.Enabled = False
  tbrWireline.Buttons("Sampling").Enabled = False
'  btnPlot.Enabled = rs_Pressures.RecordCount > 0f
  tbrWireline.Buttons("Graph").Enabled = rs_Pressures.RecordCount > 0
  'xCentre Me

   InitPressureGraph
   DrawPressureGraph lCurrentType
   
   OpenSettingsRS sLocalPath
   sSetting = GetSettingFromRS(App.Title, "PressureView", lCurrentLoggingRun, "")
   If sSetting <> "" Then
      m_CurViewID = sSetting
      LoadTheView
   End If
'   UpdateSettingInRS App.Title, "WellSketchZoom", HoleId, Format(sZoomFactor, "0.0")
'   SaveSettingsRS
   CloseSettingsRS
   
   
   ReadGradientInfo
   
   Me.tbrWireline.Buttons("btnDiscuss").Enabled = modMain.blnReadDiscussions
   
   
    'dbgPressures.Columns(0).Visible = False
   
   If lCurrentType = SWIRELINE Then
      tbrWireline.Buttons("OpsDiary").Enabled = True
   ElseIf lCurrentType = SLWD Then
      tbrWireline.Buttons("OpsDiary").Enabled = False
   End If
   
'   dbgPressures.Columns(13).Order = dbgPressures.Columns(52).Order + 2
'   dbgPressures.Columns(1).Order = dbgPressures.Columns(52).Order + 2
   
   'dbgPressures.Columns(13).Order = 53
   
   'dbgPressures.Columns(66).DropDownList = True
   
exit_sub:
    RWEB_Close
    bLoading = False
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next 'exit_sub
  
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim lRes As Long
   If Not bPressureViews Then
      SaveGradientInfo
   End If
   
   If (UnloadMode = vbFormControlMenu) Or (UnloadMode = vbFormCode) Then '(0 or 1)
      m_IsFormClosing = True
      SaveView True
      If m_DataHasChanged Then
         lRes = MessageBox(Me.hwnd, "Data has changed." & vbCr & vbCr & "Do you wish to save this Pressure View?", "View changed", vbQuestion + vbYesNoCancel)
         
         If lRes = vbCancel Then
            m_IsFormClosing = False
            Cancel = True
            Exit Sub
         End If
         
         If lRes = vbYes Then
            SaveView
         End If
      End If
   End If
      
   m_IsFormClosing = False

End Sub


Private Sub Form_Resize()
Dim sCtrlTop As Double
Dim lTop As Double
Dim sng_Top As Double

   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If
    
   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then
         Me.Height = FORM_MIN_HEIGHT
      End If
   End If
   
   'If Me.Width > Frame1.Width * 2 Then
       'Frame3.Move Me.Width - Frame1.Width - 200, Frame3.Top, Frame3.Width, Frame3.Height
      
      If tbrWireline.Visible = True Then
         sCtrlTop = tbrWireline.Top + tbrWireline.Height - (Screen.TwipsPerPixelY * 5)
      Else
         sCtrlTop = 0
      End If
      
     ' btnPlot.Move btnPlot.Left, (Screen.TwipsPerPixelY * 10) + (Screen.TwipsPerPixelY * 8)
     ' btnSampling.Move btnSampling.Left, btnPlot.Top + btnPlot.Height + (Screen.TwipsPerPixelY * 8)
     ' btnGridSetup.Move btnSampling.Left, btnSampling.Top + btnSampling.Height + (Screen.TwipsPerPixelY * 8)
     ' btnExport.Move btnExport.Left, btnGridSetup.Top + btnGridSetup.Height + (Screen.TwipsPerPixelY * 8)
      
     ' Frame3.Move Me.ScaleWidth - Frame1.Width - (Screen.TwipsPerPixelX * 5), sCtrlTop + (Screen.TwipsPerPixelY * 8), Frame3.Width, btnExport.Top + btnExport.Height + (Screen.TwipsPerPixelY * (8 + 2))  ', Frame3.Top, Frame3.Width, Frame3.Height
      
             
      'Frame1.Move Me.Width - Frame1.Width - 200, Frame1.Top, Frame1.Width, Frame1.Height
      'Frame1.Move Me.Width - Frame1.Width - 200, Frame3.Top + Frame3.Height + (Screen.TwipsPerPixelY * 5) ', Frame1.Top, Frame1.Width, Frame1.Height
      'Frame1.Move Me.ScaleWidth - Frame1.Width - (Screen.TwipsPerPixelX * 5), Frame3.Top + Frame3.Height + (Screen.TwipsPerPixelY * 5), Frame1.Width, Label5.Top + Label5.Height + (Screen.TwipsPerPixelY * (8 + 2))    ', Frame1.Top, Frame1.Width, Frame1.Height
'Frame1.Move Me.ScaleWidth - Frame1.Width - (Screen.TwipsPerPixelX * 5), sCtrlTop + (Screen.TwipsPerPixelY * 8), Frame1.Width, Label5.Top + Label5.Height + (Screen.TwipsPerPixelY * (8 + 2))     ', Frame1.Top, Frame1.Width, Frame1.Height
      
      'btnOk.Move Me.Width - btnOk.Width - 400, Me.Height - btnOk.Height - 600, btnOk.Width, btnOk.Height
      'btnOk.Move Me.Width - btnOk.Width - 400, Me.Height - btnOk.Height - 600 ', btnOk.Width, btnOk.Height
     ' btnOk.Move Me.Width - btnOk.Width - 400, Frame1.Top + Frame1.Height + (Screen.TwipsPerPixelY * 8) ' Me.Height - btnOk.Height - 600 ', btnOk.Width, btnOk.Height

      'Frame2.Move 100, Frame2.Top, Me.Width - Frame1.Width - 400, Me.Height - 600
'Frame2.Move (Screen.TwipsPerPixelX * 5), sCtrlTop + (Screen.TwipsPerPixelY * 8), Frame1.Left - (Screen.TwipsPerPixelX * 10) ',  btnOk.Top + btnOk.Height
'Frame2.Move (Screen.TwipsPerPixelX * 5), sCtrlTop + (Screen.TwipsPerPixelY * 8), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10) ',  btnOk.Top + btnOk.Height
Frame2.Move (Screen.TwipsPerPixelX * 1), sCtrlTop + (Screen.TwipsPerPixelY * 8), Me.ScaleWidth - (Screen.TwipsPerPixelX * 2) ',  btnOk.Top + btnOk.Height
      picFrame2.Move 0, 0, Frame2.Width, cboSortOrder.Height
      picFrame2.Height = cboSortOrder.Height 'optSortOrder(0).Height
      cboSortOrder.Top = 0 'optSortOrder(0).Top = 0 'Screen.TwipsPerPixelY * 5
      
      lblSort.Top = cboSortOrder.Top + (cboSortOrder.Height - lblSort.Height) / 2
      
      cmdRefresh.Top = cboSortOrder.Top
      cmdRefresh.Height = cboSortOrder.Height
      cmdRefresh.Left = cboSortOrder.Left + cboSortOrder.Width + (Screen.TwipsPerPixelX * 10)
      
      'fraLegend.Left = cmdRefresh.Left + cmdRefresh.Width + (Screen.TwipsPerPixelX * 100)
      'fraLegend.Left = picFrame2.ScaleWidth - fraLegend.Width
      
      If (picFrame2.ScaleWidth - fraLegend.Width) < (cmdRefresh.Left + cmdRefresh.Width + (Screen.TwipsPerPixelX * 10)) Then
         fraLegend.Left = cmdRefresh.Left + cmdRefresh.Width + (Screen.TwipsPerPixelX * 10)
      Else
         fraLegend.Left = picFrame2.ScaleWidth - fraLegend.Width
      End If
      
      'optSortOrder(1).Top = 0 'Screen.TwipsPerPixelY * 5
      lblPressureTest.Left = 0
      'lblPressureTest.Top = optSortOrder(0).Top + (Screen.TwipsPerPixelY * 2) '+ (optSortOrder(0).Height - lblPressureTest.Height) / 2
      lblPressureTest.Top = cboSortOrder.Top + (Screen.TwipsPerPixelY * 2) '+ (optSortOrder(0).Height - lblPressureTest.Height) / 2
      
      
      'dbgPressures.Move dbgPressures.Left, dbgPressures.Top, Me.Width - Frame1.Width - 650, Me.Height - 1300
      'dbgPressures.Move (Screen.TwipsPerPixelX * 5), dbgPressures.Top, Frame2.Width - (Screen.TwipsPerPixelX * 10), Frame2.Height - dbgPressures.Top - (Screen.TwipsPerPixelY * 5)
      'sng_Top = lblPressureTest.Top + lblPressureTest.Height + (Screen.TwipsPerPixelY * 4)
      sng_Top = picFrame2.Top + picFrame2.Height + (Screen.TwipsPerPixelY * 4)
      dbgPressures.Move 0, sng_Top, Frame2.Width, Frame2.Height - sng_Top '- (Screen.TwipsPerPixelY * 2)
      
      'Top=(Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8))
      
      With imgSplitter
         .Move 0, (Frame2.Top + Frame2.Height), Me.ScaleWidth, (Screen.TwipsPerPixelY * 4)
         .MousePointer = vbSizeNS
         picSplitter.Move .Left, .Top, .Width, .Height
      End With
      
SizeControls imgSplitter.Top, imgGraphSplitter.Left
Exit Sub
      
      'picGraph.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
      picGraph.Move (Screen.TwipsPerPixelX * 5), imgSplitter.Top + imgSplitter.Height, Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
      
      With picGraph
         If Not graGamma.Visible Then
            'graPressure.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
            graPressure.Move .ScaleLeft, .ScaleTop, .ScaleWidth - (Screen.TwipsPerPixelX * 0), .ScaleHeight - (Screen.TwipsPerPixelY * 0)
         Else
            'graGamma.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), graGamma.Width, Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
            'graPressure.Move graGamma.Left + graGamma.Width, (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - graGamma.Width - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
            graGamma.Move .ScaleLeft, .ScaleTop, graGamma.Width, .ScaleHeight
            graPressure.Move graGamma.Left + graGamma.Width, .ScaleTop, .ScaleWidth - graGamma.Width, .ScaleHeight
            
            'graGamma.Refresh
         End If
      End With
   'End If
  'End If
       
End Sub

Public Sub Close_DataViewer()
   ReleaseObject oFrmDataViewer
End Sub


Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
    
   If Not (oFrmDataViewer Is Nothing) Then
      Unload oFrmDataViewer
   End If
   
   ReleaseObject oFrmDataViewer
   
   DoEvents
   
   ReleaseObject oRSSurvey
   ReleaseObject oUOMSurvey
    
   If Not rcSet Is Nothing Then
      rcSet.Close
      Set rcSet = Nothing
   End If
   
   If Not rs_Pressures Is Nothing Then
      rs_Pressures.Close
      Set rs_Pressures = Nothing
   End If
    
   Unhook
  
   frmWLPressureHeader.Enabled = True
   frmWLPressureHeader.SetFocus
End Sub


Private Sub graGamma_ConfigurationChanged()
   
    Call graGamma_ScaleChanged

End Sub

Private Sub graGamma_ScaleChanged()
   With graPressure
      .YAxis.min = graGamma.YAxis.min
      .YAxis.Max = graGamma.YAxis.Max
      .YAxis.unit = graGamma.YAxis.unit
      .YAxis.MinorUnit = graGamma.YAxis.MinorUnit
      
      .Refresh
   End With
End Sub

Private Sub graGamma_ZoomScaleChanged()
   
   With graGamma
      .XAxis.min = .ZoomXAxis.min
      .XAxis.Max = .ZoomXAxis.Max
      .XAxis.unit = .ZoomXAxis.unit
      .XAxis.MinorUnit = .ZoomXAxis.MinorUnit

      .YAxis.min = .ZoomYAxis.min
      .YAxis.Max = .ZoomYAxis.Max
      .YAxis.unit = .ZoomYAxis.unit
      .YAxis.MinorUnit = .ZoomYAxis.MinorUnit

      .Refresh
   End With

   Call graGamma_ScaleChanged
End Sub

Private Sub graPressure_ConfigurationChanged()
   
   graPressure.ClearTools
   graPressure.UnselectAll
   
On Error Resume Next
   graPressure.Trends.Remove "xxGradxx"
'On Error GoTo err_handler
   
   RecalcGradientLine "ALL"
'   With graGamma
'
'      'X Axis
'      .XAxis.ShowGridlines = graPressure.XAxis.ShowGridlines
'      .XAxis.ShowMinorGridlines = graPressure.XAxis.ShowMinorGridlines
'      .XAxis.MinorAxisColor = graPressure.XAxis.MinorAxisColor
'      .XAxis.MinorAxisLineStyle = graPressure.XAxis.MinorAxisLineStyle
'      .XAxis.MinorAxisTickMark = graPressure.XAxis.MinorAxisTickMark
'
'      .XAxis.AxisColor = graPressure.XAxis.AxisColor
'      .XAxis.AxisLineStyle = graPressure.XAxis.AxisLineStyle
'      .XAxis.AxisTickMark = graPressure.XAxis.AxisTickMark
'
'      .XAxis.Font.Bold = graPressure.XAxis.Font.Bold
'      .XAxis.Font.Color = graPressure.XAxis.Font.Color
'      .XAxis.Font.FontName = graPressure.XAxis.Font.FontName
'      .XAxis.Font.Italic = graPressure.XAxis.Font.Italic
'      .XAxis.Font.Size = graPressure.XAxis.Font.Size
'      .XAxis.Font.Strikethru = graPressure.XAxis.Font.Strikethru
'      .XAxis.Font.Underline = graPressure.XAxis.Font.Underline
'
'      'Y Axis
'      .YAxis.min = graPressure.YAxis.min
'      .YAxis.Max = graPressure.YAxis.Max
'      .YAxis.Unit = graPressure.YAxis.Unit
'      .YAxis.MinorUnit = graPressure.YAxis.MinorUnit
'
'      .YAxis.ShowGridlines = graPressure.YAxis.ShowGridlines
'      .YAxis.ShowMinorGridlines = graPressure.YAxis.ShowMinorGridlines
'      .YAxis.AxisColor = graPressure.YAxis.AxisColor
'      .YAxis.AxisLineStyle = graPressure.YAxis.AxisLineStyle
'      .YAxis.AxisTickMark = graPressure.YAxis.AxisTickMark
'      .YAxis.MinorAxisColor = graPressure.YAxis.MinorAxisColor
'      .YAxis.MinorAxisLineStyle = graPressure.YAxis.MinorAxisLineStyle
'      .YAxis.MinorAxisTickMark = graPressure.YAxis.MinorAxisTickMark
'      .YAxis.Reverse = graPressure.YAxis.Reverse
'
'      .YAxis.Font.Bold = graPressure.YAxis.Font.Bold
'      .YAxis.Font.Color = graPressure.YAxis.Font.Color
'      .YAxis.Font.FontName = graPressure.YAxis.Font.FontName
'      .YAxis.Font.Italic = graPressure.YAxis.Font.Italic
'      .YAxis.Font.Size = graPressure.YAxis.Font.Size
'      .YAxis.Font.Strikethru = graPressure.YAxis.Font.Strikethru
'      .YAxis.Font.Underline = graPressure.YAxis.Font.Underline
'
'      With .YAxisLabel
'         .Caption = graPressure.YAxisLabel.Caption
'         .Visible = graPressure.YAxisLabel.Visible
'         With .Font
'            .Bold = graPressure.YAxisLabel.Font.Bold
'            .Color = graPressure.YAxisLabel.Font.Color
'            .FontName = graPressure.YAxisLabel.Font.FontName
'            .Italic = graPressure.YAxisLabel.Font.Italic
'            .Size = graPressure.YAxisLabel.Font.Size
'            .Strikethru = graPressure.YAxisLabel.Font.Strikethru
'            .Underline = graPressure.YAxisLabel.Font.Underline
'         End With
'      End With
'
'      With .XAxisLabel
'         .Caption = graPressure.XAxisLabel.Caption ' sPlotItemName(0) ' "CGR"
'         .Visible = True
'         With .Font
'            .Bold = graPressure.XAxisLabel.Font.Bold
'            .Color = graPressure.XAxisLabel.Font.Color
'            .FontName = graPressure.XAxisLabel.Font.FontName
'            .Italic = graPressure.XAxisLabel.Font.Italic
'            .Size = graPressure.XAxisLabel.Font.Size
'            .Strikethru = graPressure.XAxisLabel.Font.Strikethru
'            .Underline = graPressure.XAxisLabel.Font.Underline
'         End With
'      End With
'
'      .ChartBackColor = graPressure.ChartBackColor
'
'      .Refresh
'   End With
End Sub

Private Sub graPressure_ScaleChanged()
'   With graPressure
'      .XAxis.min = .ZoomXAxis.min
'      .XAxis.Max = .ZoomXAxis.Max
'      .XAxis.Unit = .ZoomXAxis.Unit
'      .XAxis.MinorUnit = .ZoomXAxis.MinorUnit
'
'      .YAxis.min = .ZoomYAxis.min
'      .YAxis.Max = .ZoomYAxis.Max
'      .YAxis.Unit = .ZoomYAxis.Unit
'      .YAxis.MinorUnit = .ZoomYAxis.MinorUnit
'
'      .Refresh
'   End With
   
   
   With graGamma
      .YAxis.min = graPressure.YAxis.min
      .YAxis.Max = graPressure.YAxis.Max
      .YAxis.unit = graPressure.YAxis.unit
      .YAxis.MinorUnit = graPressure.YAxis.MinorUnit
      
      .Refresh
   End With
End Sub


'Private Sub graPressure_SelectedPointChanged()
'    Dim rs As ADODB.Recordset
'    Dim oSeries As PDSIGraphing.CSeriesPoint
'    Dim intI As Integer
'    Dim index As Integer
'    Dim Key As String
'    Dim KeySeries As String
'
'    If graPressure.SelectedPointsSeries.SeriesPoints.Count > 0 Then
'        Set rs = New ADODB.Recordset
'        Set rs = GetRecorsetSelectedPoint
'        If rs.RecordCount > 0 Then
'            rs.MoveFirst
'            For intI = 0 To rs.RecordCount - 1
'                Key = rs.fields("WPDAuto").value
'                index = intI + 1
'                For Each oSeries In graPressure.SelectedPointsSeries.SeriesPoints
'                    KeySeries = Mid(oSeries.Key, 2, Len(oSeries.Key))
'                    If Key = KeySeries Then
'                        dbgPressures.SelBookmarks.Add CStr(index)
'                        Exit For
'                    End If
'                Next
'                rs.MoveNext
'            Next
'        End If
'    Else
'        dbgPressures.SelBookmarks.Clear
'    End If
'End Sub

'--------------------------------------------------------------------------------
'Add YFC 20140205
'Get Point Exclude Outlier
'--------------------------------------------------------------------------------
Private Function GetRecorsetSelectedPoint() As ADODB.Recordset
    Dim rs_Pressures As ADODB.Recordset
    Dim sSql As String
    
    If lCurrentType = SWIRELINE Then
         sSql = _
           " SELECT WPDAuto " _
           & " FROM     (Wireline_Pressure_Data_Table INNER JOIN Wireline_Run_Table ON Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto) "
         sSql = sSql & " WHERE Wireline_Pressure_Data_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
         sSql = sSql & " ORDER BY Wireline_Run_Table.Seq,Pretest_Number, Mini_Pretest_Number"
    ElseIf lCurrentType = SLWD Then
         sSql = _
           " SELECT WPDAuto " _
           & " FROM     (Wireline_Pressure_Data_Table INNER JOIN LWD_HEADER ON Wireline_Pressure_Data_Table.WRAuto=LWD_HEADER.LWDHeader_ID) "
         sSql = sSql & " WHERE Wireline_Pressure_Data_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
         sSql = sSql & " ORDER BY Pretest_Number, Mini_Pretest_Number"
    End If
    
    ReleaseObject rs_Pressures
    Set rs_Pressures = New ADODB.Recordset
    rs_Pressures.CursorLocation = adUseClient
    RWEB_Open
    rs_Pressures.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Pressures.ActiveConnection = Nothing
    RWEB_Close
    
    Set GetRecorsetSelectedPoint = rs_Pressures
End Function
'--------------------------------------------------------------------------------


'--------------------------------------------------------------------------------
'Add YFC 20140205
'Event Selected Point Chart to Grid
'--------------------------------------------------------------------------------
Private Sub graPressure_SelectedPointChanged(ByVal bManual As Boolean, ByVal Shift As Integer)
    Dim rs As ADODB.Recordset
    Dim oSeries As PDSIGraphing.CSeriesPoint
    Dim intI As Integer
    Dim index As Integer
    Dim Key As String
    Dim KeySeries As String
    
    If bManual Then
        dbgPressures.SelBookmarks.Clear
    ElseIf Shift <> vbCtrlMask Then
        dbgPressures.SelBookmarks.Clear
    End If
    
    
'    If bManual Then
'        frmWLPressureDataViewer.dbgDataView.SelBookmarks.Clear
'    ElseIf Shift <> vbCtrlMask Then
'        frmWLPressureDataViewer.dbgDataView.SelBookmarks.Clear
'    End If

    If graPressure.SelectedPointsSeries.SeriesPoints.Count > 0 Then
        Set rs = New ADODB.Recordset
        Set rs = GetRecorsetSelectedPoint
        If rs.RecordCount > 0 Then
            index = 0
            rs.MoveFirst
            For intI = 0 To rs.RecordCount - 1
                Key = rs.Fields("WPDAuto").value
                index = intI + 1
                For Each oSeries In graPressure.SelectedPointsSeries.SeriesPoints
                    KeySeries = Mid(oSeries.Key, 2, Len(oSeries.Key))
                    If Key = KeySeries Then
                        dbgPressures.SelBookmarks.Add CStr(index)
                        Exit For
                    End If
                Next
                rs.MoveNext
            Next
            
'            index = 0
'            rs.MoveFirst
'            For intI = 0 To rs.RecordCount - 1
'             Key = rs.Fields("WPDAuto").value
'             index = intI + 1
'             For Each oSeries In graPressure.SelectedPointsSeries.SeriesPoints
'                 KeySeries = Mid(oSeries.Key, 2, Len(oSeries.Key))
'                 If Key = KeySeries Then
'                     frmWLPressureDataViewer.dbgDataView.SelBookmarks.Add CStr(index)
'                     Exit For
'                 End If
'             Next
'             rs.MoveNext
'            Next
            
        End If
    Else
        dbgPressures.SelBookmarks.Clear
        'frmWLPressureDataViewer.dbgDataView.SelBookmarks.Clear
    End If
End Sub
'--------------------------------------------------------------------------------


Private Sub graPressure_ZoomScaleChanged()
   With graPressure
      .XAxis.min = .ZoomXAxis.min
      .XAxis.Max = .ZoomXAxis.Max
      .XAxis.unit = .ZoomXAxis.unit
      .XAxis.MinorUnit = .ZoomXAxis.MinorUnit
      
      .YAxis.min = .ZoomYAxis.min
      .YAxis.Max = .ZoomYAxis.Max
      .YAxis.unit = .ZoomYAxis.unit
      .YAxis.MinorUnit = .ZoomYAxis.MinorUnit
      
      .Refresh
   End With
   
   Call graPressure_ScaleChanged
   
   'With graGamma
   '   .YAxis.min = graPressure.YAxis.min
   '   .YAxis.Max = graPressure.YAxis.Max
   '   .YAxis.Unit = graPressure.YAxis.Unit
   '   .YAxis.MinorUnit = graPressure.YAxis.MinorUnit
   '
   '   .Refresh
   'End With
End Sub

Private Sub imgGraphSplitter_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   With imgGraphSplitter
      picGraphSplitter.Move .Left, .Top, .Width, .Height
   End With
   picGraphSplitter.Visible = True
   picGraphSplitter.ZOrder 0
   mbMoving = True
End Sub


Private Sub imgGraphSplitter_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim sglPos As Double

   If mbMoving Then
      sglPos = X + imgGraphSplitter.Left
      If sglPos < sglGraphSplitMinLimit Then
         picGraphSplitter.Left = sglGraphSplitMinLimit
      ElseIf sglPos > sglGraphSplitMaxLimit Then
         picGraphSplitter.Left = sglGraphSplitMaxLimit
      Else
         picGraphSplitter.Left = sglPos
      End If
   End If
End Sub


Private Sub imgGraphSplitter_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   picGraphSplitter.Visible = False
   mbMoving = False
   SizeControls imgSplitter.Top, picGraphSplitter.Left
End Sub


Private Sub imgSplitter_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   picSplitter.Visible = True
   mbMoving = True
End Sub


Private Sub imgSplitter_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim sglPos As Double
   
   If mbMoving Then
      sglPos = Y + imgSplitter.Top
      If sglPos < sglSplitMinLimit Then
         picSplitter.Top = sglSplitMinLimit
      ElseIf sglPos > Me.Height - sglSplitMaxLimit Then
         picSplitter.Top = Me.Height - sglSplitMaxLimit
      Else
         picSplitter.Top = sglPos
      End If
   End If
End Sub


Private Sub imgSplitter_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   picSplitter.Visible = False
   mbMoving = False
   SizeControls picSplitter.Top, imgGraphSplitter.Left
End Sub


Private Sub InitPressureGraph()
  Dim objChartHelper As New CChartHelper
  objChartHelper.InitPressureGraph m_Description, m_UserCreated, m_DateCreated, m_DateModified, graPressure, mvarAllowDragLines, _
    cu, graGamma
  
  Set objChartHelper = Nothing
  End Sub

Private Sub DrawPressureGraph(Optional ByVal pCurrentType As String = SWIRELINE)
  Dim objChartHelper As New CChartHelper
  objChartHelper.DrawPressureGraph Me.Name, cu, graPressure, lCurrentLoggingRun, sStatusFilter, m_GroupSeries, sSuiteNo, _
    sRunNo, m_Description, m_UserCreated, m_DateCreated, m_DateModified, m_DrawFromLoadView, graGamma, bAutoScale, sSelectIDArr, pCurrentType
  
  Set objChartHelper = Nothing

End Sub

Private Sub tbrWireline_ButtonClick(ByVal Button As MSComctlLib.Button)
Static bInHere As Boolean
Dim oButton As MSComctlLib.Button
'Dim frm As frmDiscussion
Dim ofrmSelect As frmWLPressureViewSelect
Dim lRes As Long

   If bInHere Then
      Exit Sub
   End If
   bInHere = True
   
   On Error Resume Next
   dbgPressures.Update
   
   On Error GoTo err_handler
   
   graPressure.ClearTools
   For Each oButton In tbrWireline.Buttons
      If oButton.Key <> Button.Key Then
         If oButton.Style = tbrCheck And oButton.value = tbrPressed Then
            oButton.value = tbrUnpressed
         End If
      End If
   Next
   
   DoEvents
   'If Button.Key <> "btnPointSelect" Then
   '   graPressure.ClearTools
   '   tbrWireline.Buttons("btnPointSelect").Value = tbrUnpressed
   'End If
   
   Select Case Button.Key
      
      Case "btnPaste"
         PasteFromClipboard

      Case "Gamma"
         LoadGammaRayData
      
      Case "ZoomIn"
         frmWLPressureData.graPressure.SelectZoomTool
         bAutoScale = False

      Case "UnZoom"
         'graPressure.XAxis.min = 0 'graPressure.XAxis.min - 0 'graPressure.XAxis.Unit
         ''graPressure.XAxis.Max = graPressure.XAxis.Max - graPressure.XAxis.Unit
         'graPressure.XAxis.Unit = (graPressure.XAxis.Max - graPressure.XAxis.min) / 10
         'graPressure.XAxis.MinorUnit = graPressure.XAxis.Unit / 5
         'graPressure.Refresh
         'Exit Sub
         
'         graPressure.XAxis.min = 1100
'         graPressure.XAxis.Max = 1500 '1450
'         graPressure.XAxis.Unit = (graPressure.XAxis.Max - graPressure.XAxis.min) / 10
'         graPressure.XAxis.MinorUnit = graPressure.XAxis.Unit / 5
         
'         graPressure.YAxis.min = 2600
'         graPressure.YAxis.Max = 2850
'         graPressure.YAxis.Unit = (graPressure.YAxis.Max - graPressure.YAxis.min) / 10
'         graPressure.YAxis.MinorUnit = graPressure.YAxis.Unit / 5
   
         bAutoScale = True
         ScalePressureGraph
         graPressure.Refresh
         
         Call graPressure_ScaleChanged
   
      Case "Gradient"
         frmWLPressureData.graPressure.SelectGradientTool
         
      Case "Sampling"
         Call btnSampling_Click
         
      Case "Graph"
         Call btnPlot_Click
         
      Case "Export"
         Call btnExport_Click
         
      Case "GridSetup"
         Call btnGridSetup_Click
         
      Case "Print"
         PrintPressure PRN_DATA_CHART
   
      Case "OpsDiary"
         Call OpsDiary
         
      Case "WellSelect"
         Call SelectGraphWells
         
      Case "btnGroup"
         If Button.value = tbrUnpressed Then
            graPressure.ClearTools
            Button.value = tbrUnpressed
         Else
            graPressure.SelectGroupSelectionTool
            'tbrWireline.Buttons("btnSeriesSelect").Value = tbrUnpressed
            'tbrWireline.Buttons("btnPointSelect").Value = tbrUnpressed
         End If
         
      Case "Regression"
         'Call AddRegressionLine
         graPressure.SelectedPointRegression
      
      Case "btnNewView"
         SaveView True
         If m_DataHasChanged Then
            lRes = MsgBox("Data has changed." & vbCr & vbCr & "Do you wish to save this Pressure View?", vbQuestion + vbYesNoCancel, "View Changed")
            If lRes = vbCancel Then
               GoTo exit_sub
            End If
            
            If lRes = vbYes Then
               SaveView
            End If
         End If
         
         NewView
         graPressure.InitGraph
         InitPressureGraph
         bAutoScale = True
         m_DateModified = ""
   ReDim sSelectIDArr(0)
         
         DrawPressureGraph lCurrentType
         graPressure.Refresh
         SyncGamma
         
      Case "btnOpenView"
         SaveView True
         If m_DataHasChanged Then
            lRes = MsgBox("Data has changed." & vbCr & vbCr & "Do you wish to save this Pressure View?", vbQuestion + vbYesNoCancel, "View Changed")
            If lRes = vbCancel Then
               GoTo exit_sub
            End If
            
            If lRes = vbYes Then
               SaveView
            End If
         End If
         LoadView
         
      Case "btnSaveView"
         If m_CurViewID <> "" And (gUserID <> m_UserIDCreated) Then
            m_CurViewID = ""
            m_GotProperties = False
            m_Definitive = False
            m_DateCreated = ""
            m_UserCreated = ""
            m_DateModified = ""
         End If
         SaveView
         
      Case "btnViewProperties"
         ViewProperties
   
      Case "btnClearGroup"
         graPressure.UnselectAll
         graPressure.Refresh
         
      Case "btnPointSelect"
         'Button.Style = tbrCheck
         'Button.MixedState = False
         'Button.Style = tbrButtonGroup
         
         If Button.value = tbrUnpressed Then
            graPressure.ClearTools
            Button.value = tbrUnpressed
         Else
            graPressure.SelectSelectionTool
            
            'tbrWireline.Buttons("btnGroup").Value = tbrUnpressed
            'tbrWireline.Buttons("btnSeriesSelect").Value = tbrUnpressed
         End If
         
      Case "btnSeriesSelect"
         If Button.value = tbrUnpressed Then
            graPressure.ClearTools
            Button.value = tbrUnpressed
         Else
            graPressure.SelectSeriesSelectionTool
            'tbrWireline.Buttons("btnGroup").Value = tbrUnpressed
            'tbrWireline.Buttons("btnPointSelect").Value = tbrUnpressed
         End If
      
      Case "btnTextObj"
         graPressure.SelectTextTool
   
      Case "btnHorizontal"
         graPressure.SelectLineTool_Horizontal
   
      Case "btnDelete"
         SaveView True
         If m_DataHasChanged Then
            lRes = MsgBox("Data has changed." & vbCr & vbCr & "Do you wish to save this Pressure View?", vbQuestion + vbYesNoCancel, "View Changed")
            If lRes = vbCancel Then
               GoTo exit_sub
            End If
            
            If lRes = vbYes Then
               SaveView
            End If
         End If
         
         Set ofrmSelect = New frmWLPressureViewSelect
         ofrmSelect.DeleteMode = True
         ofrmSelect.RunID = lCurrentLoggingRun
         ofrmSelect.CurrentView = m_CurViewID
         
         ofrmSelect.Show vbModal, Me
         
         If ofrmSelect.CurrentViewDeleted Then
            bInHere = False
            Call tbrWireline_ButtonClick(tbrWireline.Buttons("btnNewView"))
            ReleaseObject ofrmSelect
         End If
         
      Case "btnDiscuss"
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Loading Discussion Form...")
'
'         Set frm = New frmDiscussion
'
'         frm.LinkModule = Pretest
'
'         frm.Show vbModal, Me
         Discussions Pretest
   
      Case "btnDataView"
         If oFrmDataViewer Is Nothing Then
            Set oFrmDataViewer = New frmWLPressureDataViewer
            oFrmDataViewer.sMustSelectID = lCurrentLoggingRun
            Load oFrmDataViewer
            oFrmDataViewer.Show vbModeless, frmWLPressureHeader ', Me
         Else
            oFrmDataViewer.SetFocus
         End If
   
      Case "btnSync"
         SaveView True
         If m_DataHasChanged Then
            lRes = MsgBox("Data has changed." & vbCr & vbCr & "Do you wish to save this Pressure View?", vbQuestion + vbYesNoCancel, "View Changed")
            If lRes = vbCancel Then
               GoTo exit_sub
            End If
            
            If lRes = vbYes Then
               SaveView
            End If
         End If
         DoSynchronize
   
'      Case "btnEdit":
'         dbgPressures.MultiSelect = dbgMultiSelectNone
'         dbgPressures.AllowAddNew = bWriteOK And modMain.blnWritePressure
'         dbgPressures.AllowDelete = bWriteOK And modMain.blnWritePressure
'         dbgPressures.AllowUpdate = bWriteOK And modMain.blnWritePressure
'
'         dbgPressures.MarqueeStyle = dbgFloatingEditor
'         Do While dbgPressures.SelBookmarks.Count > 0
'            dbgPressures.SelBookmarks.Remove 0
'         Loop
'
'      Case "btnBrowse":
'         dbgPressures.MultiSelect = dbgMultiSelectExtended
'         dbgPressures.AllowAddNew = False
'         dbgPressures.AllowDelete = False
'         dbgPressures.AllowUpdate = False
'
'         dbgPressures.MarqueeStyle = dbgHighlightRow
   
      Case "btnCopy":
         dbgPressures.Update
         CopyPressuresToClipboard
      Case "HideEmptyColumns":
         ShowHideEmptyColumns (tbrWireline.Buttons("HideEmptyColumns").value = tbrUnpressed)
         
      Case "btnExportGridExcel"
         Dim sExportFileName As String
         sExportFileName = "Pressure_Pretest_Data"
         Call ConvertGridToExcel(Me, dbgPressures, sLocalPath, sExportFileName)
   
   End Select
   
exit_sub:
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
'   ReleaseObject frm
   ReleaseObject ofrmSelect
   bInHere = False
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub ShowHideEmptyColumns(ByVal Show As Boolean)
   If rs_Pressures Is Nothing Then
      Exit Sub
   End If
   
   If rs_Pressures.RecordCount = 0 Then
      Exit Sub
   End If
   
   Dim intIdx As Integer
   Dim intGridColumnIdx() As Variant
   Dim strColumnName As String
   For intIdx = 0 To rs_Pressures.Fields.Count - 1
      strColumnName = rs_Pressures.Fields(intIdx).Name
      If colColumnStatus(intIdx) Then 'If all empty
         intGridColumnIdx = GetDataGridIndex(rs_Pressures.Fields(intIdx).Name)
         Dim intStart, intEnd As Integer
         intEnd = UBound(intGridColumnIdx)
         If intEnd > -1 Then
         intStart = LBound(intGridColumnIdx)
            Dim intCounter As Integer
            For intCounter = intStart To intEnd
               dbgPressures.Columns(intGridColumnIdx(intCounter)).Visible = Show
            Next
         End If
      End If
   Next intIdx

End Sub


Private Function GetSurveyPointBelowMD(ByVal dblDepth As Double, Optional ByVal szSurveyID As String = "", Optional ByVal IsReversed As Boolean = False) As cSurveyPoint
Dim dblDepth_baseUOM As Double
Dim sSql As String

Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim sDefinitiveID As String
Dim sngNorthingFactor As Double

   On Error GoTo err_handler

   If oUOMSurvey Is Nothing Then
      Set oUOMSurvey = New PDSIUOM.UOM
      oUOMSurvey.connectionString = cnRweb.connectionString
      oUOMSurvey.Load oUOMSurvey.connectionString, Cur_DisplayUnit
   End If
   
   dblDepth_baseUOM = oUOMSurvey.storeY("Dir_Survey_Station", "Survey_Depth", dblDepth)

   sDefinitiveID = szSurveyID

   If oRSSurvey Is Nothing Then
      sSql = "SELECT * FROM Dir_Survey_Station "
      sSql = sSql & " WHERE Dir_Survey_ID = " & SqlChar(sDefinitiveID)
      sSql = sSql & " AND (Survey_Point_Type_ID <> " & SqlChar("Int")
      sSql = sSql & " OR Survey_Point_Type_ID IS NULL)"
      sSql = sSql & " ORDER BY Survey_Depth"
      Set oRSSurvey = New ADODB.Recordset
      RWEB_Open
      oRSSurvey.open sSql, cnRweb
      Set oRSSurvey.ActiveConnection = Nothing
   End If
   
   RWEB_Close
   
   If IsReversed Then
      oRSSurvey.MoveFirst
   End If
   oRSSurvey.Find "Survey_Depth>" & Format(dblDepth_baseUOM, "0.000"), , adSearchForward
   
   If (Not oRSSurvey.BOF) And (Not oRSSurvey.EOF) Then
      
      If dblDepth_baseUOM = oRSSurvey.Fields("Survey_Depth").value Then '//??? Why would you need this??
         oRSSurvey.MoveNext
         If oRSSurvey.EOF Then
            oRSSurvey.MovePrevious
         End If
      End If
      
      Set oPointBelow = New PDSISCALC.cSurveyPoint
      
      oPointBelow.MeasuredDepth = oUOMSurvey.getX("Dir_Survey_Station", "Survey_Depth", oRSSurvey.Fields("Survey_Depth").value)
      oPointBelow.Inclination = oUOMSurvey.getX("Dir_Survey_Station", "Inclination", oRSSurvey.Fields("Inclination").value)
      oPointBelow.Azimuth = oUOMSurvey.getX("Dir_Survey_Station", "Azimuth", oRSSurvey.Fields("Azimuth").value)
      If Not IsNull(oRSSurvey.Fields("TVDRT").value) Then
         oPointBelow.TrueVerticalDepth = oUOMSurvey.getX("Dir_Survey_Station", "TVDRT", oRSSurvey.Fields("TVDRT").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Vert_Section").value) Then
         oPointBelow.VerticalSection = oUOMSurvey.getX("Dir_Survey_Station", "Vert_Section", oRSSurvey.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(oRSSurvey.Fields("Local_Y").value) Then
         oPointBelow.NorthSouth = oUOMSurvey.getX("Dir_Survey_Station", "Local_Y", oRSSurvey.Fields("Local_Y").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Local_X").value) Then
         oPointBelow.EastWest = oUOMSurvey.getX("Dir_Survey_Station", "Local_X", oRSSurvey.Fields("Local_X").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Walk_Rate").value) Then
         oPointBelow.TurnRate = oUOMSurvey.getX("Dir_Survey_Station", "Walk_Rate", oRSSurvey.Fields("Walk_Rate").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Build_Rate").value) Then
         oPointBelow.BuildRate = oUOMSurvey.getX("Dir_Survey_Station", "Build_Rate", oRSSurvey.Fields("Build_Rate").value)
      End If
      If Not IsNull(oRSSurvey.Fields("DLS").value) Then
         oPointBelow.DogLegSeverity = oUOMSurvey.getX("Dir_Survey_Station", "DLS", oRSSurvey.Fields("DLS").value)
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_Y").value) Then
         oPointBelow.Northing = oRSSurvey.Fields("UTM_Y").value
         If oPointBelow.Northing < 0 Then
            oPointBelow.Northing = Abs(oPointBelow.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_X").value) Then
         oPointBelow.Easting = oRSSurvey.Fields("UTM_X").value
      End If
   End If
   
   'Point Above
'   oRS.Find "Survey_Depth<" & dblDepth_baseUOM, , adSearchBackward
'   If (Not oRS.BOF) And (Not oRS.EOF) Then
'   End If

exit_function:
   Set GetSurveyPointBelowMD = oPointBelow
   'ReleaseObject oRS
   'ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
   LogError Err.Number, Err.Description, "GetSurveyPointBelowMD"
   Resume exit_function
Resume
  
End Function


Private Function GetSurveyPointAboveMD(ByVal dblDepth As Double, Optional ByVal szSurveyID As String = "", Optional ByVal IsReversed As Boolean = False) As cSurveyPoint
Dim dblDepth_baseUOM As Double
Dim sSql As String

Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim sDefinitiveID As String
Dim sngNorthingFactor As Double

   On Error GoTo err_handler
   
   If oUOMSurvey Is Nothing Then
      Set oUOMSurvey = New PDSIUOM.UOM
      oUOMSurvey.connectionString = cnRweb.connectionString
      oUOMSurvey.Load oUOMSurvey.connectionString, Cur_DisplayUnit
   End If
   
   dblDepth_baseUOM = oUOMSurvey.storeY("Dir_Survey_Station", "Survey_Depth", dblDepth)

   sDefinitiveID = szSurveyID
   
   If oRSSurvey Is Nothing Then
      sSql = "SELECT * FROM Dir_Survey_Station "
      sSql = sSql & " WHERE Dir_Survey_ID = " & SqlChar(sDefinitiveID)
      sSql = sSql & " AND (Survey_Point_Type_ID <> " & SqlChar("Int")
      sSql = sSql & " OR Survey_Point_Type_ID IS NULL)"
      sSql = sSql & " ORDER BY Survey_Depth"
      Set oRSSurvey = New ADODB.Recordset
      RWEB_Open
      oRSSurvey.open sSql, cnRweb
      Set oRSSurvey.ActiveConnection = Nothing
   End If
   
   RWEB_Close

   'Point Below
   oRSSurvey.Find "Survey_Depth>" & Format(dblDepth_baseUOM, "0.000"), , adSearchForward
   
   If (Not oRSSurvey.BOF) And (Not oRSSurvey.EOF) Then
      If dblDepth_baseUOM = oRSSurvey.Fields("Survey_Depth").value Then
         oRSSurvey.MoveNext
         If oRSSurvey.EOF Then
            oRSSurvey.MovePrevious
         End If
      End If
   End If
   
   'Point Above
   oRSSurvey.Find "Survey_Depth<=" & Format(dblDepth_baseUOM, "0.000"), , adSearchBackward

   If (Not oRSSurvey.BOF) And (Not oRSSurvey.EOF) Then
   
      Set oPointAbove = New PDSISCALC.cSurveyPoint

      oPointAbove.MeasuredDepth = oUOMSurvey.getX("Dir_Survey_Station", "Survey_Depth", oRSSurvey.Fields("Survey_Depth").value)
      
      oPointAbove.Inclination = oUOMSurvey.getX("Dir_Survey_Station", "Inclination", oRSSurvey.Fields("Inclination").value)
      oPointAbove.Azimuth = oUOMSurvey.getX("Dir_Survey_Station", "Azimuth", oRSSurvey.Fields("Azimuth").value)
      If Not IsNull(oRSSurvey.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = oUOMSurvey.getX("Dir_Survey_Station", "TVDRT", oRSSurvey.Fields("TVDRT").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = oUOMSurvey.getX("Dir_Survey_Station", "Vert_Section", oRSSurvey.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(oRSSurvey.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = oUOMSurvey.getX("Dir_Survey_Station", "Local_Y", oRSSurvey.Fields("Local_Y").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Local_X").value) Then
         oPointAbove.EastWest = oUOMSurvey.getX("Dir_Survey_Station", "Local_X", oRSSurvey.Fields("Local_X").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = oUOMSurvey.getX("Dir_Survey_Station", "Walk_Rate", oRSSurvey.Fields("Walk_Rate").value)
      End If
      If Not IsNull(oRSSurvey.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = oUOMSurvey.getX("Dir_Survey_Station", "Build_Rate", oRSSurvey.Fields("Build_Rate").value)
      End If
      If Not IsNull(oRSSurvey.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = oUOMSurvey.getX("Dir_Survey_Station", "DLS", oRSSurvey.Fields("DLS").value)
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_Y").value) Then
         oPointAbove.Northing = oRSSurvey.Fields("UTM_Y").value
         If oPointAbove.Northing < 0 Then
            oPointAbove.Northing = Abs(oPointAbove.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(oRSSurvey.Fields("UTM_X").value) Then
         oPointAbove.Easting = oRSSurvey.Fields("UTM_X").value
      End If
   End If
   
exit_function:
   Set GetSurveyPointAboveMD = oPointAbove
   'ReleaseObject oRS
   'ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
   LogError Err.Number, Err.Description, "GetSurveyPointAboveMD"
   Resume exit_function
Resume
   
End Function


Private Function GetSurveyHeader(Optional ByVal szSurveyID As String = "") As String
Dim ors As ADODB.Recordset
Dim sSql As String
Dim oUOM As PDSIUOM.UOM
Dim dblVertSectionAzimuth As Double
Dim dblDogLegDistance As Double

   On Error GoTo err_handler

   Set oUOM = New PDSIUOM.UOM
   oUOM.connectionString = cnRweb.connectionString
   oUOM.Load oUOM.connectionString, Cur_DisplayUnit

   sSql = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date,Definitive_Survey,CL_for_DogLeg,Vert_Sect_Plane"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Well_ID = " & SqlChar(Current.Well.ID)
   sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
   If szSurveyID <> "" Then
      sSql = sSql & " AND Dir_Survey_ID=" & SqlChar(szSurveyID)
   Else
      sSql = sSql & " AND Definitive_Survey <> 0"
      sSql = sSql & " AND Definitive_Survey IS NOT NULL"
   End If
   
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb
   Set ors.ActiveConnection = Nothing
   RWEB_Close

   If ors.State <> adStateOpen Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      'Set InterpolatePoint = Nothing
      GoTo exit_function
   End If

   If ors.EOF And ors.BOF Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      'Set InterpolatePoint = Nothing
      GoTo exit_function
   End If

   GetSurveyHeader = ors.Fields("Dir_Survey_ID").value
   
   If Not IsNull(ors.Fields("Vert_Sect_Plane").value) Then
      dblVertSectionAzimuth = oUOM.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", ors.Fields("Vert_Sect_Plane").value)
   End If
   If Not IsNull(ors.Fields("CL_for_DogLeg").value) Then
      dblDogLegDistance = oUOM.getX("Dir_Survey_Hdr", "CL_for_DogLeg", ors.Fields("CL_for_DogLeg").value)
   End If

   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals

   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      .VerticalSectionAzimuth = dblVertSectionAzimuth
      '.DogLegDistance = 0 '30
      .DogLegDistance = dblDogLegDistance
      
      .DogLegUnit = 0   'm
      If oUOM.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
         .DogLegDistance = 100
      Else
         .DogLegDistance = 30
      End If
   End With

exit_function:
   ReleaseObject ors
   ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
   LogError Err.Number, Err.Description, "GetSurveyHeader"
   Resume exit_function
Resume


End Function


Private Function InterpolatePointZZ(ByVal dblDepth As Double, Optional ByVal szSurveyID As String = "", Optional ByVal bBypassMessages As Boolean = False) As cSurveyPoint
Dim dblDepth_baseUOM As Double
Dim ors As ADODB.Recordset
Dim sSql As String

Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint

Dim sDefinitiveID As String
Dim dblVertSectionAzimuth As Double
Dim dblDogLegDistance As Double
Dim oUOM As PDSIUOM.UOM
Dim sngNorthingFactor As Single

   On Error GoTo err_handler

   g_InterpolateError = ""
   
   Set oUOM = New PDSIUOM.UOM
   oUOM.connectionString = cnRweb.connectionString
   oUOM.Load oUOM.connectionString, Cur_DisplayUnit
   
   dblDepth_baseUOM = oUOM.storeY("Dir_Survey_Station", "Survey_Depth", dblDepth)
   
   sSql = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date,Definitive_Survey,CL_for_DogLeg,Vert_Sect_Plane"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Well_ID = " & SqlChar(Current.Well.ID)
   sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
   If szSurveyID <> "" Then
      sSql = sSql & " AND Dir_Survey_ID=" & SqlChar(szSurveyID)
   Else
      sSql = sSql & " AND Definitive_Survey <> 0"
      sSql = sSql & " AND Definitive_Survey IS NOT NULL"
   End If
   
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If ors.State <> adStateOpen Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      'Set InterpolatePoint = Nothing
      GoTo exit_function
   End If
   
   If ors.EOF And ors.BOF Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      'Set InterpolatePoint = Nothing
      GoTo exit_function
   End If
   
   sDefinitiveID = ors.Fields("Dir_Survey_ID").value
   If Not IsNull(ors.Fields("Vert_Sect_Plane").value) Then
      dblVertSectionAzimuth = oUOM.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", ors.Fields("Vert_Sect_Plane").value)
   End If
   If Not IsNull(ors.Fields("CL_for_DogLeg").value) Then
      dblDogLegDistance = oUOM.getX("Dir_Survey_Hdr", "CL_for_DogLeg", ors.Fields("CL_for_DogLeg").value)
   End If

   sSql = "SELECT * FROM Dir_Survey_Station "
   sSql = sSql & " WHERE Dir_Survey_ID = " & SqlChar(sDefinitiveID)
   sSql = sSql & " AND (Survey_Point_Type_ID <> " & SqlChar("Int")
   sSql = sSql & " OR Survey_Point_Type_ID IS NULL)"
   sSql = sSql & " ORDER BY Survey_Depth"
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oPointBelow = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      .VerticalSectionAzimuth = dblVertSectionAzimuth
      '.DogLegDistance = 0 '30
      .DogLegDistance = dblDogLegDistance
      
      .DogLegUnit = 0   'm
      If oUOM.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
         .DogLegDistance = 100
      Else
         .DogLegDistance = 30
      End If
   End With
   
   'Point Below
   ors.Find "Survey_Depth>" & dblDepth_baseUOM, , adSearchForward
   If (Not ors.BOF) And (Not ors.EOF) Then
      oPointBelow.MeasuredDepth = oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value)
      oPointBelow.Inclination = oUOM.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointBelow.Azimuth = oUOM.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointBelow.TrueVerticalDepth = oUOM.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointBelow.VerticalSection = oUOM.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointBelow.NorthSouth = oUOM.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointBelow.EastWest = oUOM.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointBelow.TurnRate = oUOM.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointBelow.BuildRate = oUOM.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointBelow.DogLegSeverity = oUOM.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointBelow.Northing = ors.Fields("UTM_Y").value
         If oPointBelow.Northing < 0 Then
            oPointBelow.Northing = Abs(oPointBelow.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointBelow.Easting = ors.Fields("UTM_X").value
      End If
   End If
   
   'Point Above
   ors.Find "Survey_Depth<" & dblDepth_baseUOM, , adSearchBackward
   If (Not ors.BOF) And (Not ors.EOF) Then
      oPointAbove.MeasuredDepth = oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value)
      oPointAbove.Inclination = oUOM.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointAbove.Azimuth = oUOM.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = oUOM.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = oUOM.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = oUOM.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointAbove.EastWest = oUOM.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = oUOM.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = oUOM.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = oUOM.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointAbove.Northing = ors.Fields("UTM_Y").value
         If oPointAbove.Northing < 0 Then
            oPointAbove.Northing = Abs(oPointAbove.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointAbove.Easting = ors.Fields("UTM_X").value
      End If
   End If
   
   If Interpolate(dblDepth, 0, oPointAbove, oPointBelow, oNewPoint) <> 0 Then
      g_InterpolateError = "Not able to calculate TVD from entered MD"
      If Not bBypassMessages Then
         MsgBox g_InterpolateError
      End If
      Set InterpolatePointZZ = Nothing
   Else
      oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
      Set InterpolatePointZZ = oNewPoint
   End If
   
'   'The following code Interpolates MD using TVD
'   If oPointAbove.TrueVerticalDepth < oPointBelow.TrueVerticalDepth Then
'      If Interpolate(dblDepth, 1, oPointAbove, oPointBelow, oNewPoint) <> 0 Then
'         g_InterpolateError = "Not able to calculate TVD from entered MD"
'         If Not bBypassMessages Then
'            MsgBox g_InterpolateError
'         End If
'         Set InterpolatePoint = Nothing
'      Else
'         Set InterpolatePoint = oNewPoint
'      End If
'   Else
'      If Interpolate(dblDepth, 1, oPointBelow, oPointAbove, oNewPoint) <> 0 Then
'         g_InterpolateError = "Not able to calculate TVD from entered MD"
'         If Not bBypassMessages Then
'            MsgBox g_InterpolateError
'         End If
'         Set InterpolatePoint = Nothing
'      Else
'         Set InterpolatePoint = oNewPoint
'      End If
'   End If
   
   
exit_function:
   ReleaseObject ors
   ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
   LogError Err.Number, Err.Description, "InterpolatePoint"
   Resume exit_function
Resume


End Function

Private Sub LoadGammaRayData()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean

Dim sTxt As String
Dim sTxtExt As String
Dim sDepth As Double
Dim sGammaRay As Double
Dim sCurveVal As String

Dim iOfs As Integer
Dim iStart As Integer

Dim oSeries As PDSIGraphing.CSeries
Dim oPresSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint

Dim iPlotValue() As Integer
Dim sDepthUnit As String
Dim dRTElevation As Double
Dim iLoop As Long
Dim bNoPlotData As Boolean
Dim frmLASSelect As frmLASLogSelect
Dim sLASFile As String
Dim dConvFactor As Double
Dim sPlotItemName() As String
Dim lVar As Long

Dim sDelim As String

Dim bConvertToTVD As Boolean
Dim oPointAbove As cSurveyPoint
Dim oPointBelow As cSurveyPoint
Dim oSvyPoint As cSurveyPoint
Dim sSurveyID As String
Dim dblMinX As Double
Dim dblMaxX As Double
Dim bGotMin As Boolean
Dim bStartSetupGammaDisplay As Boolean
Dim cu As PDSIUOM.UOM
Dim rs As ADODB.Recordset
Dim sSql As String
Dim X As Variant
Dim sCurveVals() As String
Dim bStepDirection As Boolean

   On Error GoTo err_handler
   
'Check the RT Elevation Value is valid first before loading LAS Data. PB 25th May 2006
   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT Rig_RT_above_Datum FROM Well_Table " _
       & " WHERE Seq = " & SqlChar(Current.Well.ID)
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   'rs_WDS.Properties("Update Criteria") = adCriteriaKey
   If rs.RecordCount = 0 Then
       MsgBox "Unexpected error.  No data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
       GoTo exit_sub
   End If
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs.Fields("Rig_RT_above_Datum"))
   If IsNull(X) Then
        MsgBox "This well's RT Elevation value is set to Null.  Please enter a valid value first via the Well Edit Screen.", vbInformation + vbOKOnly, "Error - Null Value"
        GoTo exit_sub
   End If
   
'   iPlotValue = 2
   
   dlgLASSelect.FileName = ""
   dlgLASSelect.Filter = "LAS (*.las)|*.las"
   dlgLASSelect.ShowOpen
   
   sLASFile = dlgLASSelect.FileName
   
   If sLASFile = "" Then
      Exit Sub
   End If
   
   Set frmLASSelect = New frmLASLogSelect
   frmLASSelect.LASFile = sLASFile  'App.Path & "\test.las"
   Load frmLASSelect
   
   frmLASSelect.Show vbModal, Me
   
   If frmLASSelect.AllOK Then
      iPlotValue = frmLASSelect.PlotItems
      sDepthUnit = frmLASSelect.DepthUnit
      dRTElevation = frmLASSelect.RTElevation
      sPlotItemName = frmLASSelect.PlotItemNames
   
      sngLASVersion = frmLASSelect.LASVersion
      sLASDelim = frmLASSelect.LASDelim
      bLASWrap = frmLASSelect.LASWrap
      If bLASWrap And (sngLASVersion >= 3) Then
         bLASWrap = False
      End If
      If frmLASSelect.LASStepDir > 0 Then
         bStepDirection = True ' Direction of LAS data Increases with Depth
      Else
         bStepDirection = False ' Direction of LAS data is negative deepest to shallowest in the las file
      End If
      bConvertToTVD = frmLASSelect.ConvertToTVD
      nlCurveCount = frmLASSelect.CurveCount
   Else
      Set frmLASSelect = Nothing
      Exit Sub
   End If
   
   Set frmLASSelect = Nothing
   
   If bConvertToTVD Then
      sSurveyID = GetSurveyHeader
   End If
   
   
   If UCase(sLASDelim) = "COMMA" Then
      sDelim = ","
   ElseIf UCase(sLASDelim) = "TAB" Then
      sDelim = vbTab
   ElseIf UCase(sLASDelim) = "SPACE" Then
      sDelim = " "
   Else
      sDelim = " "
   End If
   
Screen.MousePointer = vbHourglass
DoEvents

   '1m = 3.28083989501312 ft

    dConvFactor = 1
    
   'Metre -> Feet
   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "F" Then
      If UCase(Left$(sDepthUnit, 1)) = "M" Then
         dConvFactor = CDbl(3.28083989501312)
      End If
   End If
   
   'Feet -> Metre
   If UCase(Left$(cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS"), 1)) = "M" Then
      If UCase(Left$(sDepthUnit, 1)) = "F" Then
         dConvFactor = 1 / CDbl(3.28083989501312)
      End If
   End If
   
   Set oFS = New Scripting.FileSystemObject
   'Set oTS = oFS.OpenTextFile(App.Path & "\test.las", ForReading)
   Set oTS = oFS.OpenTextFile(sLASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   Dim strDepthWithoutTVD As String
   
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then
            bInAsciiLog = True
            bInVersion = False
            bInParameter = False
            bInCurve = False
            
            
'            If graGamma.Series.Count > 0 Then
'               Set oSeries = graGamma.Series(1)
'               oSeries.SeriesLabel = sPlotItemName
'               Do While oSeries.SeriesPoints.Count > 0
'                  oSeries.SeriesPoints.Remove 1
'               Loop
'            Else
'               Set oSeries = graGamma.Series.Add(sPlotItemName, "") '"CGR", "")
'               'oSeries.SeriesShape = stLine
'               'oSeries.SeriesShapeSize = 1
'               'oSeries.SeriesShapeColor = vbBlue
'            End If
            
            
            If graGamma.Series.Count > 0 Then
               Do While graGamma.Series.Count > 0
                  graGamma.Series.Remove 1
               Loop
            End If
            
            For lVar = 0 To UBound(sPlotItemName)
               Set oSeries = graGamma.Series.Add(sPlotItemName(lVar), "") '"CGR", "")
               
               oSeries.ShowLine = True
               Select Case lVar
                  Case 0: oSeries.LineColor = vbBlue
                  Case 1: oSeries.LineColor = vbGreen
                  Case 2: oSeries.LineColor = vbMagenta
                  Case 3: oSeries.LineColor = vbYellow
                  Case 4: oSeries.LineColor = vbRed
               End Select
               oSeries.LineStyle = vbSolid
               oSeries.LineSize = 1
               
               oSeries.ShowMarkers = False
               'oSeries.SeriesShape = stLine
               'oSeries.SeriesShapeSize = 1
               'oSeries.SeriesShapeColor = vbBlue
            
               oSeries.ScaleMinX = 0
               oSeries.ScaleMaxX = 200
            Next
            
         ElseIf Left$(sTxt, 2) = "~V" Then
            bInVersion = True
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~P" Then
            bInParameter = True
            bInVersion = False
            bInAsciiLog = False
            bInCurve = False
         ElseIf Left$(sTxt, 2) = "~C" Then
            bInCurve = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         Else
            bInCurve = False
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If 'If bInCommand Then
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
'            Debug.Print sTxt
         End If
         
         If bInParameter Then
'            Debug.Print sTxt
         End If
         
         If bInCurve Then
'            Debug.Print sTxt
         End If
         
         'If bInAsciiLog Then
         If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
            'Stop
            'find first field - DEPTH
            If bLASWrap Then
               'Try to build single line from multiple lines
               Do While InStr(1, sTxt, sDelim & sDelim) > 0
                  sTxt = Replace(sTxt, sDelim & sDelim, sDelim)
               Loop
               
               sCurveVals = Split(sTxt, sDelim)
               
               Do While (UBound(sCurveVals) + 1) < nlCurveCount
                  'Read next line and append
                  If oTS.AtEndOfStream Then
                     Exit Do
                  End If
                  sTxtExt = ""
                  sTxtExt = oTS.ReadLine
                  sTxt = sTxt & sDelim & sTxtExt
               
                  Do While InStr(1, sTxt, sDelim & sDelim) > 0
                     sTxt = Replace(sTxt, sDelim & sDelim, sDelim)
                  Loop
                  
                  sCurveVals = Split(sTxt, sDelim)
               Loop
               
            End If
            
            iStart = 1
            iOfs = InStr(iStart, sTxt, sDelim)
            Do While iOfs = iStart
               iStart = iStart + 1
               iOfs = InStr(iStart, sTxt, sDelim)
            Loop
            If iOfs > 0 Then  'Check if actually have a depth field (otherwise ignore this data line)
               sDepth = val(Left$(sTxt, iOfs - 1))
               
'   If sDepth = 2002.6 Then
'      Stop
'   End If
               sTxt = Mid$(sTxt, iOfs)
               
               sDepth = (sDepth * dConvFactor)
               If Not bConvertToTVD Then
                  sDepth = sDepth - dRTElevation
               End If
               
               If bConvertToTVD Then '// And bStepDirection Then
   '               ReleaseObject oPointAbove
   '               ReleaseObject oPointBelow
   '               ReleaseObject oSvyPoint
   
                  If (oPointAbove Is Nothing) Then
                     Set oPointAbove = GetSurveyPointAboveMD(sDepth, sSurveyID, Not bStepDirection)
                  End If
                  If (oPointBelow Is Nothing) Then
                     Set oPointBelow = GetSurveyPointBelowMD(sDepth, sSurveyID, Not bStepDirection)
                  End If
                  
                  If Not (oPointAbove Is Nothing) And Not (oPointBelow Is Nothing) Then
                     'Since we never reset these variables, check whether both points are still valid
                     If oPointBelow.MeasuredDepth <= sDepth Or oPointAbove.MeasuredDepth >= sDepth Then
                        Set oPointAbove = GetSurveyPointAboveMD(sDepth, sSurveyID, Not bStepDirection)
                        Set oPointBelow = GetSurveyPointBelowMD(sDepth, sSurveyID, Not bStepDirection)
                     End If
                  End If
                  
                  'If point above and below available, calculate TVD
                  If Not (oPointAbove Is Nothing) And Not (oPointBelow Is Nothing) Then
                     Set oSvyPoint = New PDSISCALC.cSurveyPoint
                     If Interpolate(sDepth, 0, oPointAbove, oPointBelow, oSvyPoint) <> 0 Then
                        Set oSvyPoint = Nothing
                        g_InterpolateError = "Not able to calculate TVD from entered MD"
                        'If Not bBypassMessages Then
                            'MsgBox g_InterpolateError 'Remarked by DI, get all "uncalculated depth" and show message later (instead of one by one)
                        'End If
                        'Set InterpolatePointZZ = Nothing
                        If strDepthWithoutTVD <> "" Then
                           strDepthWithoutTVD = strDepthWithoutTVD & ", "
                        End If
                        strDepthWithoutTVD = strDepthWithoutTVD & sDepth
                     Else
                        'oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
                        'Set InterpolatePointZZ = oNewPoint
                     End If
                  Else
                     Set oSvyPoint = Nothing
                  End If
                  
                  'Set oSvyPoint = InterpolatePoint(sDepth)
                  
                  If Not (oSvyPoint Is Nothing) Then
                     sDepth = oSvyPoint.TrueVerticalDepth
                     sDepth = sDepth - dRTElevation
      '               If sDepth > 8550 Then
      '                  Stop
      '               End If
                  End If
                  
                  DoEvents
              ' ElseIf bConvertToTVD And Not bStepDirection Then
               '   MsgBox "Cannot convert to TVD as LAS file Depth Direction is reversed", vbInformation, "LAS Import"
                '  GoTo exit_sub
               End If
               'find second field - CGR
               
               
   '            'Skip to plot data
   '            For iLoop = 2 To (iPlotValue(0) - 1)
   '               'If iPlotValue = 2 Then
   '                  iStart = 1
   '                  iOfs = InStr(iStart, sTxt, sDelim)
   '                  Do While iOfs = iStart And iOfs <> 0
   '                     iStart = iStart + 1
   '                     iOfs = InStr(iStart, sTxt, sDelim)
   '                  Loop
   '                  'sGammaRay = Val(Left$(sTxt, iOfs - 1))
   '                  If iOfs <> 0 Then
   '                     sTxt = Mid$(sTxt, iOfs)
   '                  Else
   '                     bNoPlotData = True
   '                     Exit For
   '                  End If
   '               'End If
   '            Next
   '
   '            'Should now be at plot data
   '            'If Not bNoPlotData Then
   '            If Not bNoPlotData Or (iLoop = iPlotValue(0)) Then
   '               iStart = 1
   '               iOfs = InStr(iStart, sTxt, sDelim)
   '               Do While iOfs = iStart And iOfs <> 0
   '                  iStart = iStart + 1
   '                  iOfs = InStr(iStart, sTxt, sDelim)
   '               Loop
   '               If iOfs <> 0 Then
   '                  On Error Resume Next
   '                  sGammaRay = Val(Left$(sTxt, iOfs - 1))
   '                  sTxt = Mid$(sTxt, iOfs)
   '                  On Error GoTo 0
   '               Else
   '                  On Error Resume Next
   '                  sGammaRay = Val(sTxt)
   '                  On Error GoTo 0
   '               End If
   '
   '               oSeries.SeriesPoints.Add sGammaRay, sDepth
   '            End If
               
               If bConvertToTVD And (oSvyPoint Is Nothing) Then
                  'Do nothing
                  'exit loop
               Else
                  For lVar = 0 To UBound(iPlotValue)
                     'If sDepth = 4094 Then Stop
                     sCurveVal = GetCurveValue(iPlotValue(lVar) + 1, sTxt, sDelim)
                     If sCurveVal <> "" Then
                        On Error Resume Next
                        sGammaRay = val(sCurveVal)
                        'On Error GoTo 0
                        On Error GoTo err_handler
                        graGamma.Series(lVar + 1).SeriesPoints.Add sGammaRay, sDepth
                     End If
                  Next
              
               End If
            End If   'If iOfs > 0 Then
         
         End If   'If bInAsciiLog And (Trim$(sTxt) <> "") And (Not bInComment) Then
      
      End If
   
   Loop
   
   LoadGammaPressureChecks
   
   
StartSetupGammaDisplay:
   bStartSetupGammaDisplay = True
   
   With graGamma
      .AllowConfiguration = False
      .AllowConfigurationSeries = True
      
      .NoRightMargin = True
      .MultiScale = True
      
      .Series(1).ScaleMinX = 0
      .Series(1).ScaleMaxX = 200
      
      With .XAxis
         .min = 0
         .Max = 200
         .ShowGridlines = graPressure.XAxis.ShowGridlines 'True
         .ShowMinorGridlines = graPressure.XAxis.ShowMinorGridlines 'True 'False
         .unit = .Max
         .MinorUnit = 100
         .MinorAxisColor = graPressure.XAxis.MinorAxisColor
         .MinorAxisLineStyle = graPressure.XAxis.MinorAxisLineStyle
         .MinorAxisTickMark = graPressure.XAxis.MinorAxisTickMark
         
         .AxisColor = graPressure.XAxis.AxisColor
         .AxisLineStyle = graPressure.XAxis.AxisLineStyle
         .AxisTickMark = graPressure.XAxis.AxisTickMark
         
         With .Font
            .Bold = graPressure.XAxis.Font.Bold
            .Color = graPressure.XAxis.Font.Color
            .FontName = graPressure.XAxis.Font.FontName
            .Italic = graPressure.XAxis.Font.Italic
            .Size = graPressure.XAxis.Font.Size
            .Strikethru = graPressure.XAxis.Font.Strikethru
            .Underline = graPressure.XAxis.Font.Underline
         End With
      End With
      
      With .YAxis
         .min = graPressure.YAxis.min
         .Max = graPressure.YAxis.Max
         .ShowGridlines = graPressure.YAxis.ShowGridlines
         .ShowMinorGridlines = graPressure.YAxis.ShowMinorGridlines
         .unit = graPressure.YAxis.unit
         .MinorUnit = graPressure.YAxis.MinorUnit
         .AxisColor = graPressure.YAxis.AxisColor
         .AxisLineStyle = graPressure.YAxis.AxisLineStyle
         .AxisTickMark = graPressure.YAxis.AxisTickMark
         .MinorAxisColor = graPressure.YAxis.MinorAxisColor
         .MinorAxisLineStyle = graPressure.YAxis.MinorAxisLineStyle
         .MinorAxisTickMark = graPressure.YAxis.MinorAxisTickMark
         .Reverse = graPressure.YAxis.Reverse
         With .Font
            .Bold = graPressure.YAxis.Font.Bold
            .Color = graPressure.YAxis.Font.Color
            .FontName = graPressure.YAxis.Font.FontName
            .Italic = graPressure.YAxis.Font.Italic
            .Size = graPressure.YAxis.Font.Size
            .Strikethru = graPressure.YAxis.Font.Strikethru
            .Underline = graPressure.YAxis.Font.Underline
         End With
      End With
      
      With .YAxisLabel
         .Caption = graPressure.YAxisLabel.Caption
         .Visible = graPressure.YAxisLabel.Visible
         With .Font
            .Bold = graPressure.YAxisLabel.Font.Bold
            .Color = graPressure.YAxisLabel.Font.Color
            .FontName = graPressure.YAxisLabel.Font.FontName
            .Italic = graPressure.YAxisLabel.Font.Italic
            .Size = graPressure.YAxisLabel.Font.Size
            .Strikethru = graPressure.YAxisLabel.Font.Strikethru
            .Underline = graPressure.YAxisLabel.Font.Underline
         End With
      End With
      
      With .XAxisLabel
         .Caption = "" 'sPlotItemName(0) ' "CGR"
         .Visible = True
         With .Font
            .Bold = graPressure.XAxisLabel.Font.Bold
            .Color = graPressure.XAxisLabel.Font.Color
            .FontName = graPressure.XAxisLabel.Font.FontName
            .Italic = graPressure.XAxisLabel.Font.Italic
            .Size = graPressure.XAxisLabel.Font.Size
            .Strikethru = graPressure.XAxisLabel.Font.Strikethru
            .Underline = graPressure.XAxisLabel.Font.Underline
         End With
      End With
      
      With .ChartLabel
         .Visible = graPressure.ChartLabel.Visible  'False
         With .Font
            .FontName = graPressure.ChartLabel.Font.FontName
            .Color = graPressure.ChartLabel.Font.Color
            .Bold = graPressure.ChartLabel.Font.Bold
            .Italic = graPressure.ChartLabel.Font.Italic
            .Size = graPressure.ChartLabel.Font.Size
            .Strikethru = graPressure.ChartLabel.Font.Strikethru
            .Underline = graPressure.ChartLabel.Font.Underline
         End With
      End With
   End With
   
   With graPressure
      With .YAxis
         '.ShowGridlines = False
         '.ShowMinorGridlines = False
         .AxisTickMark = tmNone
         .MinorAxisTickMark = tmNone
         .ShowScale = False
      End With
      
      .YAxisLabel.Visible = False
   End With
   
   'graGamma.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), graGamma.Width, Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
   'graGamma.Visible = True
   'graPressure.Move graGamma.Left + graGamma.Width, (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - graGamma.Width - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
   
   With picGraph
      'graGamma.Visible = True
      imgGraphSplitter.Visible = True
      imgGraphSplitter.ZOrder 0
      imgGraphSplitter.Left = graGamma.Width
      
      'If Not graGamma.Visible Then
      '   'graPressure.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
      '   graPressure.Move .ScaleLeft, .ScaleTop, .ScaleWidth - (Screen.TwipsPerPixelX * 0), .ScaleHeight - (Screen.TwipsPerPixelY * 0)
      'Else
         'graGamma.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), graGamma.Width, Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
         'graPressure.Move graGamma.Left + graGamma.Width, (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - graGamma.Width - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
         graGamma.Move .ScaleLeft, .ScaleTop, graGamma.Width, .ScaleHeight
         'graGamma.Visible = True
         
         imgGraphSplitter.ZOrder 0
         imgGraphSplitter.Visible = True
         imgGraphSplitter.Height = picGraph.Height
         imgGraphSplitter.Width = (Screen.TwipsPerPixelX * 4)
         'picGraph.Line (imgGraphSplitter.Left, imgGraphSplitter.Top)-(imgGraphSplitter.Left + imgGraphSplitter.Width, imgGraphSplitter.Height)
         'picGraph.Line (imgGraphSplitter.Left - 100, imgGraphSplitter.Top)-(imgGraphSplitter.Left + imgGraphSplitter.Width, imgGraphSplitter.Height), vbBlack
         'graPressure.Move graGamma.Left + graGamma.Width, .ScaleTop, .ScaleWidth - graGamma.Width, .ScaleHeight
         graPressure.Move imgGraphSplitter.Left + imgGraphSplitter.Width, .ScaleTop, .ScaleWidth - imgGraphSplitter.Width - imgGraphSplitter.Left, .ScaleHeight
      'End If
   End With
   
   graPressure.AllowSync = True
   Set graPressure.SyncGraph = graGamma.MeReference
   
   For Each oSeries In graGamma.Series
      If Not oSeries.SpecialSeries Then
         If oSeries.SeriesPoints.Count > 0 Then
         '   dblMinX = oSeries.SeriesPoints(1).X
         '   dblMaxX = dblMinX
            dblMinX = 9999999
            dblMaxX = -9999999
         Else
            dblMinX = 0
            dblMaxX = 0
         End If
         
         For Each oPoint In oSeries.SeriesPoints
            If oPoint.X <> -999.25 Then
               If oPoint.X < dblMinX Then
                  dblMinX = oPoint.X
               End If
               If oPoint.X > dblMaxX Then
                  dblMaxX = oPoint.X
               End If
            End If
         Next
         
         If dblMinX = 9999999 Then
            dblMinX = 0
            dblMaxX = 0
         End If
         
         oSeries.ScaleMinX = dblMinX
         oSeries.ScaleMaxX = dblMaxX
      End If
   Next
   
   If strDepthWithoutTVD <> "" Then
      MsgBox "Cannot calculate TVD for these depth: " & vbCrLf & strDepthWithoutTVD, vbExclamation
   End If
   
exit_sub:
'   ReleaseObject cSurveyPoint
'   ReleaseObject cSurveyPoint
'   ReleaseObject cSurveyPoint
   ReleaseObject rs
   ReleaseObject cu
   If bStartSetupGammaDisplay Then
      graGamma.Refresh
      graGamma.Visible = True
   End If
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, "LoadGammaRayData"
   
   If Not bStartSetupGammaDisplay Then
      Resume StartSetupGammaDisplay
   End If
   
   Resume exit_sub
Resume
End Sub


Private Sub SyncGamma()
  Dim objChartHelper As New CChartHelper
  objChartHelper.SyncGamma graGamma, graPressure
  
  Set objChartHelper = Nothing

End Sub

Private Sub LoadGammaPressureChecks()
Dim oSeries As PDSIGraphing.CSeries
Dim oPresSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim rsPresClone As ADODB.Recordset

   On Error GoTo err_handler
   
   If graGamma.Series.Count < 1 Then
      Exit Sub
   End If

'   If graGamma.Series.Count > 1 Then
'      Set oSeries = graGamma.Series(graGamma.Series.Count)  'Last series
'      Do While oSeries.SeriesPoints.Count > 0
'         oSeries.SeriesPoints.Remove 1
'      Loop
'   Else
'      Set oSeries = graGamma.Series.Add("Pressure", ""  )
'   End If
   
Set rsPresClone = rs.Clone 'rs_Pressures.Clone
If Not (rsPresClone.EOF And rsPresClone.BOF) Then
   rsPresClone.MoveFirst
End If
   'If graPressure.Series.Count > 0 Then
   If Not rsPresClone.EOF Then
      'Find the current run pressure series
      
      'Set oPresSeries = graPressure.Series(1) ' "Pressure")
      
      On Error Resume Next
      Set oSeries = graGamma.Series("PressureCheck")
      On Error GoTo err_handler
      
      If oSeries Is Nothing Then
         Set oSeries = graGamma.Series.Add("Pressure", "", "PressureCheck")
         With oSeries
            .SeriesShape = stTickYAxis
            .SeriesShapeColor = vbRed 'oPresSeries.SeriesShapeColor
            .SeriesShapeSize = 2 'oPresSeries.SeriesShapeSize ' + 1
            .ShowMarkers = True
            .ShowLine = False
            .ScaleMinX = 0
            .ScaleMaxX = 0
         End With
      End If
      
      oSeries.SpecialSeries = True
      
      With oSeries.SeriesPoints
         Do While Not rsPresClone.EOF
            If (Not IsNull(rsPresClone.Fields("FSIP_psia").value)) And (Not IsNull(rsPresClone.Fields("Pretest_Depth_TVDSS").value)) Then
               .Add rsPresClone.Fields("FSIP_psia").value, rsPresClone.Fields("Pretest_Depth_TVDSS").value
            End If
            rsPresClone.MoveNext
         Loop
         'For Each oPoint In oPresSeries.SeriesPoints
         '   .Add oPoint.X, oPoint.Y
         'Next
      End With
   End If

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".LoadGammaPressureChecks()"
   Resume exit_sub
Resume
End Sub


Private Sub SizeControls(ByVal sSplit As Single, ByVal sGraphSplit As Single)
Dim sCtrlTop As Double
Dim sng_Top As Double

      If tbrWireline.Visible = True Then
         sCtrlTop = tbrWireline.Top + tbrWireline.Height - (Screen.TwipsPerPixelY * 5)
      Else
         sCtrlTop = 0
      End If

      With imgSplitter
         If sSplit > Me.Height - sglSplitMaxLimit Then
            sSplit = Me.Height - sglSplitMaxLimit
         ElseIf sSplit < sglSplitMinLimit Then
            sSplit = sglSplitMinLimit
         End If
         .Move 0, sSplit, Me.ScaleWidth, (Screen.TwipsPerPixelY * 4)
         .MousePointer = vbSizeNS
         picSplitter.Move .Left, .Top, .Width, .Height
      End With
      
'Frame2.Move (Screen.TwipsPerPixelX * 5), sCtrlTop + (Screen.TwipsPerPixelY * 8), Frame1.Left - (Screen.TwipsPerPixelX * 10), imgSplitter.Top - (sCtrlTop + (Screen.TwipsPerPixelY * 8)) ',  btnOk.Top + btnOk.Height
'Frame2.Move (Screen.TwipsPerPixelX * 5), sCtrlTop + (Screen.TwipsPerPixelY * 8), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), imgSplitter.Top - (sCtrlTop + (Screen.TwipsPerPixelY * 8))  ',  btnOk.Top + btnOk.Height
Frame2.Move (Screen.TwipsPerPixelX * 1), sCtrlTop + (Screen.TwipsPerPixelY * 8), Me.ScaleWidth - (Screen.TwipsPerPixelX * 2), imgSplitter.Top - (sCtrlTop + (Screen.TwipsPerPixelY * 8))  ',  btnOk.Top + btnOk.Height
      'sng_Top = lblPressureTest.Top + lblPressureTest.Height + (Screen.TwipsPerPixelX * 4)
      sng_Top = picFrame2.Top + picFrame2.Height + (Screen.TwipsPerPixelY * 4)
      dbgPressures.Move 0, sng_Top, Frame2.Width, Frame2.Height - sng_Top - (Screen.TwipsPerPixelY * 1)
      
      'picGraph.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
      'picGraph.Move (Screen.TwipsPerPixelX * 5), imgSplitter.Top + imgSplitter.Height, Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (imgSplitter.Top + imgSplitter.Height) - (Screen.TwipsPerPixelY * 5)
      'picGraph.Move (Screen.TwipsPerPixelX * 1), imgSplitter.Top + imgSplitter.Height, Me.ScaleWidth - (Screen.TwipsPerPixelX * 2), Me.ScaleHeight - (imgSplitter.Top + imgSplitter.Height) - (Screen.TwipsPerPixelY * 5)
      picGraph.Move (Screen.TwipsPerPixelX * 1), imgSplitter.Top + imgSplitter.Height, Me.ScaleWidth - (Screen.TwipsPerPixelX * 2), Me.ScaleHeight - (imgSplitter.Top + imgSplitter.Height) - (Screen.TwipsPerPixelY * 1)
      
      With picGraph
         If Not graGamma.Visible Then
            'graPressure.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
            graPressure.Move .ScaleLeft, .ScaleTop, .ScaleWidth - (Screen.TwipsPerPixelX * 0), .ScaleHeight - (Screen.TwipsPerPixelY * 0)
         Else
            'graGamma.Move (Screen.TwipsPerPixelX * 5), (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), graGamma.Width, Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
            'graPressure.Move graGamma.Left + graGamma.Width, (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)), Me.ScaleWidth - graGamma.Width - (Screen.TwipsPerPixelX * 10), Me.ScaleHeight - (Frame2.Top + Frame2.Height + (Screen.TwipsPerPixelY * 8)) - (Screen.TwipsPerPixelY * 5)
            'graGamma.Move .ScaleLeft, .ScaleTop, graGamma.Width, .ScaleHeight
            'graPressure.Move graGamma.Left + graGamma.Width, .ScaleTop, .ScaleWidth - graGamma.Width, .ScaleHeight
            
            'graGamma.Move .ScaleLeft, .ScaleTop, graGamma.Width, .ScaleHeight
            graGamma.Move .ScaleLeft, .ScaleTop, sGraphSplit, .ScaleHeight
            'graGamma.Visible = True
            
            'imgGraphSplitter.Height = picGraph.ScaleHeight
            'imgGraphSplitter.Width = (Screen.TwipsPerPixelX * 4)
            imgGraphSplitter.Move sGraphSplit, .ScaleTop, (Screen.TwipsPerPixelX * 4), .ScaleHeight
            'picGraph.Line (imgGraphSplitter.Left, imgGraphSplitter.Top)-(imgGraphSplitter.Left + imgGraphSplitter.Width, imgGraphSplitter.Height)
            'picGraph.Line (imgGraphSplitter.Left - 100, imgGraphSplitter.Top)-(imgGraphSplitter.Left + imgGraphSplitter.Width, imgGraphSplitter.Height), vbBlack
            'graPressure.Move graGamma.Left + graGamma.Width, .ScaleTop, .ScaleWidth - graGamma.Width, .ScaleHeight
            graPressure.Move imgGraphSplitter.Left + imgGraphSplitter.Width, .ScaleTop, .ScaleWidth - imgGraphSplitter.Width - imgGraphSplitter.Left, .ScaleHeight
            
            'graGamma.Refresh
         End If
      End With

End Sub

Private Sub tbrWireline_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
Dim savemaxrow As Long
Dim savemaxcol As Long
Dim ofrmGrad As frmWLPressureGradients

   Select Case ButtonMenu.Key
      Case "GammaDisplay"
         If graGamma.Series.Count = 0 Then
            LoadGammaRayData
            Exit Sub
         End If
         graGamma.Visible = Not graGamma.Visible
         With graPressure
            With .YAxis
               '.ShowGridlines = False
               '.ShowMinorGridlines = False
               .AxisTickMark = tmNone
               .MinorAxisTickMark = tmNone
               .ShowScale = Not graGamma.Visible 'False
               
            End With
               
            .YAxisLabel.Visible = Not graGamma.Visible 'False
            
         End With

         SizeControls imgSplitter.Top, imgGraphSplitter.Left
         
   
      Case "GammaLoad"
         LoadGammaRayData
   
      Case "PrintDataOnly"
         PrintPressure PRN_DATA_ONLY
      
      Case "PrintChartOnly"
         PrintPressure PRN_CHART_ONLY
   
      Case "PrintSample"
         PrintSample
         
      Case "PrintSampleDetailed"
         PrintSampleDetailed
         
      Case "GradientData"
        
         If Not bPressureViews Then
'            SaveGradientInfo
'
'            sRunSeq = ""
'            savemaxrow = MaxRow
'            savemaxcol = MaxCol
'            sRunSeq = lCurrentLoggingRun 'rs_LoggingRuns![WRAuto]
'            sLogSeq = lCurrentLoggingSuite 'rs_LoggingRuns![WRAuto]
'            Screen.MousePointer = vbHourglass
'            ShowStatus ("Loading Wireline Pressure Gradients for  " & Trim(Current.Well.Name) & "...")
'            Load frmWLPressureGradient
'            ShowStatus ("")
'            Screen.MousePointer = vbDefault
'            frmWLPressureGradient.Show vbModal
'
'            ShowStatus ("")
'            MaxRow = savemaxrow
'            MaxCol = savemaxcol
'
'            ReleaseObject frmWLPressureGradient
'
'            ReadGradientInfo
'            graPressure.Refresh
         Else
            Set ofrmGrad = New frmWLPressureGradients
            Set ofrmGrad.oOrigTrends = graPressure.Trends
            ofrmGrad.InitForm
            ofrmGrad.Show vbModal, Me
            
            If ofrmGrad.ReturnOK Then
               graPressure.Refresh
            End If
            
         End If
         
      Case "btnmSave"
         If m_CurViewID <> "" And (gUserID <> m_UserIDCreated) Then
            m_CurViewID = ""
            m_GotProperties = False
            m_Definitive = False
            m_DateCreated = ""
            m_UserCreated = ""
            m_DateModified = ""
         End If
         SaveView

      Case "btnmSaveAs"
         m_CurViewID = ""
         m_GotProperties = False
         m_Definitive = False
         m_DateCreated = ""
         m_UserCreated = ""
         m_DateModified = ""
         SaveView
   End Select

   ReleaseObject ofrmGrad
End Sub

'YFC 20251021 === Method Update
Private Sub UpdateEMW(ByVal sTable As String, ByVal sField As String, ByVal sValue As Double, ByVal sKey As String)
   Dim sSql As String
   sSql = "Update " & sTable & " Set " & sField & " = " & sValue & " Where WPDAuto = " & SqlChar(sKey)
   RWEB_Open
   If sSql <> "" Then
      cnRweb.Execute sSql
   End If
   RWEB_Close
End Sub



Private Sub SaveGradientInfo()
Dim oTrend As PDSIGraphing.CTrend
Dim sSql As String
Dim lOldCursor As Long

    lOldCursor = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    If dbgPressures.DataChanged Then dbgPressures.Update
    
   DoUpdateBatch
  
   If bPressureViews Then
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
    Screen.MousePointer = vbHourglass
   
   RWEB_Open

   For Each oTrend In graPressure.Trends
      sSql = ""
      If oTrend.Visible Then
         If oTrend.Key = "" Then
            sSql = "INSERT INTO Wireline_Pressure_Gradient_Table (WPGAuto,WRAuto,HoleID,WellID,DepthStart,PressureStart,DepthEnd,PressureEnd,Gradient) " _
               & " VALUES ( "
            sSql = sSql & SqlChar(CreateGUID)                  'WPGAuto
            sSql = sSql & "," & SqlChar(frmWLPressureHeader.lCurrentLoggingRun)    'WRAuto
            sSql = sSql & "," & SqlChar(Current.Well.HoleID)                'Sidetrack-HoleID
            sSql = sSql & "," & SqlChar(Current.Well.ID)                'Well-Seq
            sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oTrend.PointA.Y)      'DepthStart
            sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", oTrend.PointA.X)   'PressureStart
            sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthEnd", oTrend.PointB.Y)        'DepthEnd
            sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureEnd", oTrend.PointB.X)     'PressureEnd
            sSql = sSql & "," & cu.storeY("Wireline_Pressure_Gradient_Table", "Gradient", oTrend.Gradient)        'Gradient
            sSql = sSql & ")"
         Else
            If oTrend.Moved Then
                sSql = "UPDATE Wireline_Pressure_Gradient_Table SET " _
                   & " DepthStart=" & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", oTrend.PointA.Y) _
                   & ",PressureStart=" & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", oTrend.PointA.X) _
                   & ",DepthEnd=" & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthEnd", oTrend.PointB.Y) _
                   & ",PressureEnd=" & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureEnd", oTrend.PointB.X) _
                   & ",Gradient=" & cu.storeY("Wireline_Pressure_Gradient_Table", "Gradient", oTrend.Gradient) _
                   & " WHERE WPGAuto=" & SqlChar(oTrend.Key)
            End If
         End If
      Else
         If oTrend.Key <> "" Then
            sSql = "DELETE Wireline_Pressure_Gradient_Table " _
               & " WHERE WPGAuto=" & SqlChar(oTrend.Key)
         End If
      End If
      
      If sSql <> "" Then
         cnRweb.Execute sSql
      End If
   Next
   
exit_sub:
   
   RWEB_Close
    Screen.MousePointer = lOldCursor
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SaveGradientInfo"
   Err.Clear
   Resume exit_sub
Resume
End Sub


Private Sub ReadGradientInfo()
Dim oPtA As PDSIGraphing.CSeriesPoint
Dim oPtB As PDSIGraphing.CSeriesPoint
Dim sSql As String
Dim rsGradient As ADODB.Recordset
Dim oTrend As PDSIGraphing.CTrend
Dim lOldCursor As Long

Dim sCurrentRunID As String
Dim nSeries As Long
Dim lVar As Long
Dim sSelectSQL As String

   sCurrentRunID = ""
   nSeries = 0

   lOldCursor = Screen.MousePointer
   Screen.MousePointer = vbHourglass


   On Error GoTo err_handler

   If bPressureViews Then
      GoTo exit_sub
   End If

   Do While graPressure.Trends.Count > 0
      graPressure.Trends.Remove 1
   Loop

   sSql = "SELECT WPGAuto,Wireline_Pressure_Gradient_Table.WRAuto,DepthStart,PressureStart,DepthEnd,PressureEnd,Gradient"
   sSql = sSql & " FROM     (Wireline_Pressure_Gradient_Table " 'Wireline_Pressure_Data_Table "
   sSql = sSql & "   INNER JOIN Wireline_Run_Table ON Wireline_Pressure_Gradient_Table.WRAuto=Wireline_Run_Table.WRAuto) "
   sSql = sSql & "   INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto "
   'sSQL = sSQL & "         AND Wireline_Header_Table.WHAuto=" & SqlChar(lCurrentLoggingSuite)
   For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
      If Len(sSelectIDArr(lVar)) <> 0 Then
         If Len(sSelectSQL) <> 0 Then
            sSelectSQL = sSelectSQL & ","
         End If
         sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
      End If
   Next lVar
   If Len(sSelectSQL) <> 0 Then
      sSql = sSql & " WHERE Wireline_Run_Table.WRAuto IN (" & sSelectSQL & ")"
   Else
      sSql = sSql & " WHERE Wireline_Run_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
   End If
   sSql = sSql & " ORDER BY Wireline_Header_Table.WHAuto,Wireline_Run_Table.Seq"
    
    RWEB_Open
    Set rsGradient = New ADODB.Recordset
    
    rsGradient.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    'rs_Pressures.Properties("Update Criteria") = adCriteriaKey
    Set rsGradient.ActiveConnection = Nothing
    RWEB_Close
        
   If rsGradient.State <> adStateClosed Then
      Do While Not rsGradient.EOF
         Set oPtA = New PDSIGraphing.CSeriesPoint
         Set oPtB = New PDSIGraphing.CSeriesPoint
          
         oPtA.X = cu.getX("Wireline_Pressure_Gradient_Table", "PressureStart", rsGradient.Fields("PressureStart").value)
         oPtA.Y = cu.getX("Wireline_Pressure_Gradient_Table", "DepthStart", rsGradient.Fields("DepthStart").value)
         oPtB.X = cu.getX("Wireline_Pressure_Gradient_Table", "PressureEnd", rsGradient.Fields("PressureEnd").value)
         oPtB.Y = cu.getX("Wireline_Pressure_Gradient_Table", "DepthEnd", rsGradient.Fields("DepthEnd").value)
         Set oTrend = graPressure.Trends.Add(oPtA, oPtB, True, "", rsGradient.Fields("WPGAuto").value)
         oTrend.Gradient = cu.getX("Wireline_Pressure_Gradient_Table", "Gradient", rsGradient.Fields("Gradient").value)
         oTrend.Caption = Trim$(Format$(oTrend.Gradient, "0.000") & " " & graPressure.TrendLabelUnits)
         
'         oTrend.ShowEquation = True
'         oTrend.ShowRSquared = True
'
'         oTrend.LineStyle = vbDot
'         oTrend.Color = vbGreen
         
         If rsGradient.Fields("WRAuto").value <> frmWLPressureHeader.lCurrentLoggingRun Then
            'nSeries = nSeries + 1
            'sCurrentRunID = rsGradient.Fields("WRAuto").Value
         'End If
            'oTrend.Color = vbRed
            'oTrend.Font.Color = vbRed
            'Select Case nSeries
            '   Case 1: oTrend.Color = vbRed
            '   Case 2: oTrend.Color = vbGreen
            '   Case 3: oTrend.Color = vbBlue
            '   Case 4: oTrend.Color = vbMagenta
            '   Case 5: oTrend.Color = vbCyan
            '   Case 6: oTrend.Color = vbYellow
            '   Case Else
            '      oTrend.Color = vbRed
            'End Select
            oTrend.Color = &H808080
            oTrend.Enabled = False
         End If
         oTrend.Font.Color = oTrend.Color
          
         rsGradient.MoveNext
      Loop
   End If
   Set rsGradient = Nothing

exit_sub:
   Screen.MousePointer = lOldCursor
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ReadGradientInfo"
   Resume exit_sub

End Sub


Private Sub ScalePressureGraph()

  Dim objChartHelper As New CChartHelper
  objChartHelper.ScalePressureGraph bAutoScale, graPressure
  
  Set objChartHelper = Nothing
End Sub


Private Sub PrintSample()
Dim sSql As String

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Sampling Data Report...")
    
    sSql = "{Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun)
    frmCRViewer.ReportName = "WPSample.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Sample Report"
    If frmCRViewer.Retval = ok Then
        frmCRViewer.Show vbModal
    End If
    
   Unload frmCRViewer
   ReleaseObject frmCRViewer
   
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault

End Sub


Private Sub PrintPressure(ByVal iOption As Integer)
Dim i As Integer
Dim sMsg As String
Dim sSql As String
Dim lCurrentLoggingRun As Long
Dim fLastCasing As Double
         
   Screen.MousePointer = vbHourglass
   
   If iOption = PRN_DATA_CHART Or iOption = PRN_CHART_ONLY Then
      Load picPrint(1)
      Load picPrint(2)
       
      Load graPrint(1)
      With graPrint(1)
         .InitGraph
         
         .BorderStyle = 0
         .BackColor = graPressure.BackColor  'vbWhite
         .BackColor = graPressure.BackColor
         .ChartBackColor = graPressure.ChartBackColor
         .ChartBorderColor = graPressure.ChartBorderColor
         .AllowDragLines = graPressure.AllowDragLines
         .NoRightMargin = graPressure.NoRightMargin
      
         .TrendLabelContents = graPressure.TrendLabelContents
         .TrendLabelUnits = graPressure.TrendLabelUnits
         .InterceptUnits = graPressure.InterceptUnits
         
         Set .Series = graPressure.Series
         Set .TextObjects = graPressure.TextObjects
         Set .Trends = graPressure.Trends
         Set .LineObjects = graPressure.LineObjects
         
         Set .XAxis = graPressure.XAxis
         Set .YAxis = graPressure.YAxis
         Set .XAxisLabel = graPressure.XAxisLabel
         Set .YAxisLabel = graPressure.YAxisLabel
         Set .ChartLabel = graPressure.ChartLabel
         Set .DefaultTrend = graPressure.DefaultTrend
         Set .GraphLegend = graPressure.GraphLegend
         Set .GraphText = graPressure.GraphText
         Set .InterceptFont = graPressure.InterceptFont
         
         .Text_Author = graPressure.Text_Author
         .Text_Created = graPressure.Text_Created
         .Text_Modified = graPressure.Text_Modified
         .Text_Suite = graPressure.Text_Suite
         .Text_ViewTitle = graPressure.Text_ViewTitle
         .Text_WellPath = graPressure.Text_WellPath
         .ShowInterceptPoint = graPressure.ShowInterceptPoint
         .ShowInterceptDepth = graPressure.ShowInterceptDepth
         
      End With
       
      Load graPrint(2)
      With graPrint(2)
         .InitGraph
         
         .BorderStyle = 0
         .BackColor = graGamma.BackColor  'vbWhite
         .BackColor = graGamma.BackColor
         .ChartBackColor = graGamma.ChartBackColor
         .ChartBorderColor = graGamma.ChartBorderColor
         .AllowDragLines = graGamma.AllowDragLines
         .NoRightMargin = graGamma.NoRightMargin
      
         .TrendLabelContents = graGamma.TrendLabelContents
         .TrendLabelUnits = graGamma.TrendLabelUnits
         .InterceptUnits = graGamma.InterceptUnits
          
         Set .Series = graGamma.Series
         Set .Trends = graGamma.Trends
         Set .XAxis = graGamma.XAxis
         Set .YAxis = graGamma.YAxis
         Set .XAxisLabel = graGamma.XAxisLabel
         Set .YAxisLabel = graGamma.YAxisLabel
         Set .ChartLabel = graGamma.ChartLabel
         Set .DefaultTrend = graGamma.DefaultTrend
         Set .GraphLegend = graGamma.GraphLegend
         Set .GraphText = graGamma.GraphText
         Set .InterceptFont = graGamma.InterceptFont
         .MultiScale = graGamma.MultiScale
      End With
   End If

   If iOption = PRN_DATA_CHART Or iOption = PRN_DATA_ONLY Then
      ShowStatus ("Loading Wireline Pressure Data Report...")
      Screen.MousePointer = vbHourglass
      sSql = ""
      sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") " _
             & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingSuite) & ") " _
             & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingRun) & ") "
      frmCRViewer.ReportName = "WLPressures.rpt"
      frmCRViewer.RecordSelectionFormula = sSql
      If iOption = PRN_DATA_CHART Then
         frmCRViewer.SuppressPressureGraph = False 'Data & Chart
      Else
         frmCRViewer.SuppressPressureGraph = True  'Data only
      End If
      Load frmCRViewer
      frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Data Report"
      If frmCRViewer.Retval = ok Then
          frmCRViewer.Show vbModal
      End If
   End If
   
   If iOption = PRN_CHART_ONLY Then
      ShowStatus ("Loading Wireline Pressure Data Report...")
      Screen.MousePointer = vbHourglass
      sSql = ""
      sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") " _
             & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingSuite) & ") " _
             & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingRun) & ") "
      frmCRViewer.ReportName = "WLPressures_Chart.rpt"
      frmCRViewer.RecordSelectionFormula = sSql
      Load frmCRViewer
      frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Chart Report"
      If frmCRViewer.Retval = ok Then
          frmCRViewer.Show vbModal
      End If
   End If
    
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   
   If iOption = PRN_DATA_CHART Or iOption = PRN_CHART_ONLY Then
      Unload graPrint(2)
      Unload graPrint(1)
      
      Unload picPrint(2)
      Unload picPrint(1)
   End If
   
   Unload frmCRViewer
   
   ReleaseObject frmCRViewer
   
   Screen.MousePointer = vbDefault
End Sub


Private Sub OpsDiary()
Dim dDate As Date
Dim savemaxrow As Long
Dim savemaxcol As Integer
    
    On Error GoTo err_handler
    
    DoUpdateBatch  'update pending changes
    
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    sRunSeq = lCurrentLoggingRun 'rs_LoggingRuns![WRAuto]
    sLogSeq = lCurrentLoggingSuite 'rs_LoggingRuns![WRAuto]
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Operations for  " & Trim(Current.Well.Name) & "...")
    Load frmWLOps
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmWLOps.Show vbModal
    ShowStatus ("")
    MaxRow = savemaxrow
    MaxCol = savemaxcol
    
  
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".OpsDiary"
    Resume exit_sub
End Sub


'YFC20251006 Original Setup Grid Recordset di update untuk digabung LWD Pressure and Wireline Pressure
Private Sub SetupGridRecordSet(Optional RecordId As String = "", Optional sSortOrder As String = "")
Dim sSql As String
Dim i As Integer
Dim X As Variant
Dim lVar As Long
Dim sSelectSQL As String

    On Error GoTo err_handler

   'RecordId = ""

   dblRigRT = 0
   dblRigRT_SI = 0

   sSql = "SELECT Rig_RT_Above_datum "  'Northing,Easting,
   sSql = sSql & " FROM Well_Table "
   sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
   ReleaseObject rs
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close

   If rs.RecordCount > 0 Then
      If rs.State = adStateOpen Then
         If Not IsNull(rs.Fields("Rig_RT_Above_datum").value) Then
            dblRigRT_SI = rs.Fields("Rig_RT_Above_datum").value
            dblRigRT = cu.getX("Well_Table", "Rig_RT_Above_datum", dblRigRT_SI)
         Else
            MsgBox "Rig RT Elevation value is missing.  Please correct this in the Well Edit Screen.", vbInformation + vbOKOnly, "Warning - Null Value"
         End If
      End If
   End If


   If lCurrentType = SWIRELINE Then
      sSql = _
        " SELECT FTAuto, WPDAuto, Wireline_Pressure_Data_Table.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,  " _
        & " Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS, " _
        & " Programmed_depth_TVDSS, Set_Time, Hydrostatic_before_psia, " _
        & " Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume, " _
        & " IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time, " _
        & " FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
        & " Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, Wireline_Pressure_Data_Table.Comments, " _
        & " Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, Oil_Series, Oil_Series_Name, " _
        & " Water_Point, Water_Series, Water_Series_Name, Outlier_Point, " _
        & " Outlier_Series, Outlier_Series_Name, " _
        & " Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped, " _
        & " OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle, " _
        & " Throttle_setting, Open_To_Chamber_Time, " _
        & " Seal_Chamber_Time, oil_gradient, " _
        & " oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series, " _
        & " hydro_gradient, Pretest_Result, Run_Number, " _
        & " WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure, " _
        & " RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate, " _
        & " PumpStatus, TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 " _
        & " FROM     (Wireline_Pressure_Data_Table INNER JOIN Wireline_Run_Table ON Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto) "
   ElseIf lCurrentType = SLWD Then
      sSql = _
        " SELECT FTAuto, WPDAuto, A.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,  " _
        & " Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS, " _
        & " Programmed_depth_TVDSS, Set_Time, Hydrostatic_before_psia, " _
        & " Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume, " _
        & " IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time, " _
        & " FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
        & " Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, A.Comments, " _
        & " Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, Oil_Series, Oil_Series_Name, " _
        & " Water_Point, Water_Series, Water_Series_Name, Outlier_Point, " _
        & " Outlier_Series, Outlier_Series_Name, " _
        & " Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped, " _
        & " OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle, " _
        & " Throttle_setting, Open_To_Chamber_Time, " _
        & " Seal_Chamber_Time, oil_gradient, " _
        & " oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series, " _
        & " hydro_gradient, Pretest_Result, RunNo as Run_Number, " _
        & " WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure, " _
        & " RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate, " _
        & " PumpStatus, TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 " _
        & " FROM     (Wireline_Pressure_Data_Table A INNER JOIN LWD_HEADER B ON A.WRAuto=B.LWDHeader_ID) "
   End If

   'sSQL = sSQL & " WHERE    WRAuto = " & SqlChar(lCurrentLoggingRun)
'   For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'      If Len(sSelectIDArr(lVar)) <> 0 Then
'         If Len(sSelectSQL) <> 0 Then
'            sSelectSQL = sSelectSQL & ","
'         End If
'         sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'      End If
'   Next lVar
'   If Len(sSelectSQL) <> 0 Then
'      sSQL = sSQL & " WHERE Wireline_Pressure_Data_Table.WRAuto IN (" & sSelectSQL & ")"
'   Else
    If lCurrentType = SWIRELINE Then
      sSql = sSql & " WHERE Wireline_Pressure_Data_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
    ElseIf lCurrentType = SLWD Then
      sSql = sSql & " WHERE A.WRAuto = " & SqlChar(lCurrentLoggingRun)
    End If

'   End If

      'sSelectIDArr(0) = lCurrentLoggingRun
      'sSelectID = lCurrentLoggingRun

    If sSortOrder = "" Then
        If lCurrentType = SWIRELINE Then
            sSql = sSql & " ORDER BY Wireline_Run_Table.Seq,Pretest_Number, Mini_Pretest_Number"
        ElseIf lCurrentType = SLWD Then
            sSql = sSql & " ORDER BY Pretest_Number, Mini_Pretest_Number"
        End If
    Else
        sSql = sSql & " ORDER BY " & sSortOrder
    End If


    ReleaseObject rs_Pressures
    ReleaseObject rs

    Set rs_Pressures = New ADODB.Recordset
    Set rs = New ADODB.Recordset       'clone of rs_Pressures

    rs_Pressures.CursorLocation = adUseClient
    RWEB_Open
    rs_Pressures.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    'rs_LoggingRuns.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
    rs_Pressures.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
    rs_Pressures.Properties.Item("Update Criteria") = adCriteriaKey
    'rs_Pressures.Sort = sSort
    Set rs_Pressures.ActiveConnection = Nothing

    If rs_Pressures.RecordCount > 0 Then
      colColumnStatus = GetColumnEmptyStatus(rs_Pressures)
    End If

    'UOM clone  - display only
    rs.CursorLocation = adUseClient
    rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
    rs.Properties("Update Criteria") = adCriteriaKey
    'rs.Sort = sSort
    Set rs.ActiveConnection = Nothing
    RWEB_Close

'   'UOM
'   Do While Not rs.EOF
'      For i = LBound(fNames) To UBound(fNames)
'          Set fld = rs.Fields(fNames(i))
'          X = cu.getX(stbl, fld.Name, fld.Value)
'          rs.Fields(fNames(i)).Value = X
'      Next
'      rs.MoveNext
'   Loop

   'UOM - faster (process column by column)
   For i = LBound(fNames) To UBound(fNames)
      On Error Resume Next
      rs.MoveFirst
      On Error GoTo err_handler

      Do While Not rs.EOF
         Set fld = rs.Fields(fNames(i))
         X = cu.getX(stbl, fld.Name, fld.value)
         rs.Fields(fNames(i)).value = X
         rs.MoveNext
      Loop
   Next

    MaxRow = rs_Pressures.RecordCount
    'MaxCol = 48
    'MaxCol = 78
    MaxCol = dbgPressures.Columns.Count

    dbgPressures.ReBind
    If MaxRow > 0 Then
        'If RecordId <> "" Then
        '    rs_LoggingRuns.MoveFirst
        '    rs_LoggingRuns.Find "WHAuto = " & sqlchar(RecordId)
        '    If rs_LoggingRuns.EOF Then rs_LoggingRuns.MoveLast
        'Else
            rs_Pressures.MoveFirst
        'End If
        dbgPressures.Bookmark = MakeBookmark(rs_Pressures.AbsolutePosition)
    End If

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub

End Sub

''YFC20251006 Update Add Kondisi Query Wireline and LWD di gabung
'Private Sub SetupGridRecordSet(Optional RecordId As String = "", Optional sSortOrder As String = "", Optional sMustSelectID As String = "")
'Dim sSql As String
'Dim i As Integer
'Dim X As Variant
'Dim lVar As Long
'Dim sSelectSQL As String
'
'    On Error GoTo err_handler
'
'   'RecordId = ""
'
'   dblRigRT = 0
'   dblRigRT_SI = 0
'
'   sSql = "SELECT Rig_RT_Above_datum "  'Northing,Easting,
'   sSql = sSql & " FROM Well_Table "
'   sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
'   ReleaseObject rs
'   Set rs = New ADODB.Recordset
'   rs.CursorLocation = adUseClient
'   RWEB_Open
'   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'
'   If rs.RecordCount > 0 Then
'      If rs.State = adStateOpen Then
'         If Not IsNull(rs.Fields("Rig_RT_Above_datum").value) Then
'            dblRigRT_SI = rs.Fields("Rig_RT_Above_datum").value
'            dblRigRT = cu.getX("Well_Table", "Rig_RT_Above_datum", dblRigRT_SI)
'         Else
'            MsgBox "Rig RT Elevation value is missing.  Please correct this in the Well Edit Screen.", vbInformation + vbOKOnly, "Warning - Null Value"
'         End If
'      End If
'   End If
'
'   If sMustSelectID = "" Then
'      If lCurrentType = SWIRELINE Then
'         sSql = _
'           " SELECT FTAuto, WPDAuto, Wireline_Pressure_Data_Table.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,  " _
'           & " Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS, " _
'           & " Programmed_depth_TVDSS, Set_Time, Hydrostatic_before_psia, " _
'           & " Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume, " _
'           & " IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time, " _
'           & " FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
'           & " Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, Wireline_Pressure_Data_Table.Comments, " _
'           & " Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, Oil_Series, Oil_Series_Name, " _
'           & " Water_Point, Water_Series, Water_Series_Name, Outlier_Point, " _
'           & " Outlier_Series, Outlier_Series_Name, " _
'           & " Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped, " _
'           & " OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle, " _
'           & " Throttle_setting, Open_To_Chamber_Time, " _
'           & " Seal_Chamber_Time, oil_gradient, " _
'           & " oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series, " _
'           & " hydro_gradient, Pretest_Result, Run_Number, " _
'           & " WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure, " _
'           & " RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate, " _
'           & " PumpStatus, TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 " _
'           & " FROM     (Wireline_Pressure_Data_Table INNER JOIN Wireline_Run_Table ON Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto) "
'      ElseIf lCurrentType = SLWD Then
'         sSql = _
'           " SELECT FTAuto, WPDAuto, A.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,  " _
'           & " Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS, " _
'           & " Programmed_depth_TVDSS, Set_Time, Hydrostatic_before_psia, " _
'           & " Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume, " _
'           & " IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time, " _
'           & " FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
'           & " Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, A.Comments, " _
'           & " Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, Oil_Series, Oil_Series_Name, " _
'           & " Water_Point, Water_Series, Water_Series_Name, Outlier_Point, " _
'           & " Outlier_Series, Outlier_Series_Name, " _
'           & " Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped, " _
'           & " OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle, " _
'           & " Throttle_setting, Open_To_Chamber_Time, " _
'           & " Seal_Chamber_Time, oil_gradient, " _
'           & " oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series, " _
'           & " hydro_gradient, Pretest_Result, RunNo as Run_Number, " _
'           & " WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure, " _
'           & " RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate, " _
'           & " PumpStatus, TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 " _
'           & " FROM     (Wireline_Pressure_Data_Table A INNER JOIN LWD_HEADER B ON A.WRAuto=B.LWDHeader_ID) "
'      End If
'
'      If lCurrentType = SWIRELINE Then
'         sSql = sSql & " WHERE Wireline_Pressure_Data_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      ElseIf lCurrentType = SLWD Then
'         sSql = sSql & " WHERE A.WRAuto = " & SqlChar(lCurrentLoggingRun)
'      End If
'
'      If sSortOrder = "" Then
'           If lCurrentType = SWIRELINE Then
'               sSql = sSql & " ORDER BY Wireline_Run_Table.Seq,Pretest_Number, Mini_Pretest_Number"
'           ElseIf lCurrentType = SLWD Then
'               sSql = sSql & " ORDER BY Pretest_Number, Mini_Pretest_Number"
'           End If
'      Else
'           sSql = sSql & " ORDER BY " & sSortOrder
'      End If
'   Else
'         sSql = "(SELECT FTAuto, WPDAuto, WPD.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,   Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS,  Programmed_depth_TVDSS"
'         sSql = sSql & ", Set_Time, Hydrostatic_before_psia,  Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume,  IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time"
'         sSql = sSql & ", FSIP_psia, End_Shut_in_Time, Gauge_Temperature,  Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, WPD.Comments,  Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name"
'         sSql = sSql & ", Oil_Point, Oil_Series, Oil_Series_Name,  Water_Point, Water_Series, Water_Series_Name, Outlier_Point,  Outlier_Series, Outlier_Series_Name,  Start_Pumpout_Time"
'         sSql = sSql & ", End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped,  OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle,  Throttle_setting, Open_To_Chamber_Time"
'         sSql = sSql & ", Seal_Chamber_Time, oil_gradient,  oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series,  hydro_gradient, Pretest_Result, Run_Number"
'         sSql = sSql & ", WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure"
'         sSql = sSql & ", RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate,  PumpStatus"
'         sSql = sSql & ", TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2"
'         sSql = sSql & " FROM     (Wireline_Pressure_Data_Table WPD "
'         sSql = sSql & "   INNER JOIN Wireline_Run_Table WRT ON WPD.WRAuto=WRT.WRAuto) "
'         sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WRT.WHAuto=WH.WHAuto "
'         sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID"
'         sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
'
'         For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'            If Len(sSelectIDArr(lVar)) <> 0 Then
'               If Len(sSelectSQL) <> 0 Then
'                  sSelectSQL = sSelectSQL & ","
'               End If
'               sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'            End If
'         Next lVar
'         If Len(sSelectSQL) <> 0 Then
'            sSql = sSql & " WHERE WRT.WRAuto IN (" & sSelectSQL & ")"
'         End If
'
'         If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
'            If Len(sSelectSQL) <> 0 Then
'               sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'               If sMustSelectID <> "" Then
'                  sSql = sSql & " OR WRT.WRAuto=" & SqlChar(sMustSelectID)
'               End If
'            Else
'               sSql = sSql & " WHERE WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'               If sMustSelectID <> "" Then
'                  sSql = sSql & " OR WRT.WRAuto=" & SqlChar(sMustSelectID)
'               End If
'            End If
'         End If
'
'         sSql = sSql & ") UNION ALL ("
'
'         'sSql = sSql & " ORDER BY W.Well,W.Seq,ST.ko_depth,WH.WHAuto,WRT.Seq, Pretest_Number"
'
'         sSql = sSql & "SELECT FTAuto, WPDAuto, WPD.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,   Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS,  Programmed_depth_TVDSS"
'         sSql = sSql & ", Set_Time, Hydrostatic_before_psia,  Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume,  IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time"
'         sSql = sSql & ", FSIP_psia, End_Shut_in_Time, Gauge_Temperature,  Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, WPD.Comments,  Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name"
'         sSql = sSql & ", Oil_Point, Oil_Series, Oil_Series_Name,  Water_Point, Water_Series, Water_Series_Name, Outlier_Point,  Outlier_Series, Outlier_Series_Name,  Start_Pumpout_Time"
'         sSql = sSql & ", End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped,  OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle,  Throttle_setting, Open_To_Chamber_Time"
'         sSql = sSql & ", Seal_Chamber_Time, oil_gradient,  oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series,  hydro_gradient, Pretest_Result, convert(nvarchar(15),RunNo) as Run_Number"
'         sSql = sSql & ", WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure"
'         sSql = sSql & ", RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate,  PumpStatus"
'         sSql = sSql & ", TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 "
'         sSql = sSql & " FROM     Wireline_Pressure_Data_Table WPD "
'         sSql = sSql & "   INNER JOIN LWD_Header WH ON WPD.WRAuto=WH.LWDHeader_ID  "
'         sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.Hole_ID = ST.HoleID  "
'         sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq"
'
'         For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'            If Len(sSelectIDArr(lVar)) <> 0 Then
'               If Len(sSelectSQL) <> 0 Then
'                  sSelectSQL = sSelectSQL & ","
'               End If
'               sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'            End If
'         Next lVar
'         If Len(sSelectSQL) <> 0 Then
'            sSql = sSql & " WHERE WPD.WRAuto IN (" & sSelectSQL & ")"
'         End If
'
'         If sStatusFilter <> "" And sStatusFilter <> "<Not Filtered>" Then
'            If Len(sSelectSQL) <> 0 Then
'               sSql = sSql & " AND WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'               If sMustSelectID <> "" Then
'                  sSql = sSql & " OR WPD.WRAuto=" & SqlChar(sMustSelectID)
'               End If
'            Else
'               sSql = sSql & " WHERE WPD.Pretest_Result=" & SqlChar(sStatusFilter)
'               If sMustSelectID <> "" Then
'                  sSql = sSql & " OR WPD.WRAuto=" & SqlChar(sMustSelectID)
'               End If
'            End If
'         End If
'
'         sSql = sSql & " ) "
'         sSql = sSql & " ORDER BY Run_Number, Pretest_Number "
'   End If
'
'
'
'   ReleaseObject rs_Pressures
'   ReleaseObject rs
'
'   Set rs_Pressures = New ADODB.Recordset
'   Set rs = New ADODB.Recordset       'clone of rs_Pressures
'
'   rs_Pressures.CursorLocation = adUseClient
'   RWEB_Open
'   rs_Pressures.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'   rs_Pressures.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
'   rs_Pressures.Properties.Item("Update Criteria") = adCriteriaKey
'   Set rs_Pressures.ActiveConnection = Nothing
'
'   If rs_Pressures.RecordCount > 0 Then
'      colColumnStatus = GetColumnEmptyStatus(rs_Pressures)
'   End If
'
'   'UOM clone  - display only
'   rs.CursorLocation = adUseClient
'   rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'   rs.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
'   rs.Properties("Update Criteria") = adCriteriaKey
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'
'
'   'UOM - faster (process column by column)
'   For i = LBound(fNames) To UBound(fNames)
'      On Error Resume Next
'      rs.MoveFirst
'      On Error GoTo err_handler
'
'      Do While Not rs.EOF
'         Set fld = rs.Fields(fNames(i))
'         X = cu.getX(stbl, fld.Name, fld.value)
'         rs.Fields(fNames(i)).value = X
'         rs.MoveNext
'      Loop
'   Next
'
'   MaxRow = rs_Pressures.RecordCount
'   MaxCol = dbgPressures.Columns.Count
'
'   'dbgPressures.ClearFields
'   dbgPressures.ReBind
'   If MaxRow > 0 Then
'      rs_Pressures.MoveFirst
'      dbgPressures.Bookmark = MakeBookmark(rs_Pressures.AbsolutePosition)
'   End If
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
'    Resume exit_sub
'
'End Sub


'Private Sub xxxPasteFromClipboard()
'Dim oPasteForm As frmWLPastePressure
'
''   If MsgBox("New Feature under construction" & vbCrLf & vbCrLf & "Do you wish to Paste from the Clipboard?", vbQuestion + vbYesNo) = vbYes Then
'
'      Set oPasteForm = New frmWLPastePressure
'      oPasteForm.szLoggingRunID = frmWLPressureHeader.lCurrentLoggingRun
'      oPasteForm.Show vbModal, Me
'
'      SetupGridRecordSet
'      DrawPressureGraph
'      graPressure.Refresh
''   End If
'
'exit_sub:
'   ReleaseObject oPasteForm
'   Exit Sub
'
'err_handler:
'   Resume Next
'Resume
'
'End Sub

Private Sub PasteFromClipboard()
Dim oPaste As PDSIPaste.StdFunctions

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oPaste = New PDSIPaste.StdFunctions
   
   oPaste.connectionString = cnRweb.connectionString
   oPaste.HoleID = Current.Well.HoleID              '"{674F6A02-6335-45B0-8E86-0B8BD6972811}"
   oPaste.PasteCaption = "Pressure Data"
   oPaste.UnitStr = Cur_DisplayUnit    '"ImperialUnits_Id"
   oPaste.WellID = Current.Well.ID              '"{A7BC1442-49E6-44AC-BB36-34E92E061E3E}"
   
   oPaste.DataTable = "Wireline_Pressure_Data_Table"
   oPaste.PKeyName = "WPDAuto"
   oPaste.FKeyID = lCurrentLoggingRun  '"{53A2B8F1-FE73-411A-970A-6848FAD3265D}"
   oPaste.FKeyName = "WRAuto"
   
   oPaste.InitGlobals
   
   'Fill data definition
   With oPaste
'      .AddColumnDef "Pretest_Number", "Pretest Number", False, False, False
'      .AddColumnDef "Programmed_Number", "Prog. Number", False, False, False
'      .AddColumnDef "Mini_pretest_Number", "Mini Pretest Number", False, False, True, 5
'      .AddColumnDef "Pretest_Depth_MD", "Pretest Depth (x {MD})", True, False, False
'      .AddColumnDef "Programmed_Depth_MD", "Prog. Depth (x {MD})", True, False, False
'      .AddColumnDef "Pretest_Depth_TVDSS", "Pretest Depth (x {TVDxx})", True, False, False
'      .AddColumnDef "Programmed_depth_TVDSS", "Prog. Depth (x {TVDxx})", True, False, False
'      .AddColumnDef "Set_Time", "Set Time", False, True, False
'      .AddColumnDef "Hydrostatic_before_psia", "Hydrostatic Before (x{a})", True, False, False
'      .AddColumnDef "Hydrostatic_Before_psig", "Hydrostatic Before (x{g})", True, False, False
'      .AddColumnDef "Start_DD_Time", "Start Draw Down Time", False, True, False
'      .AddColumnDef "Draw_Down_Volume", "Draw Down Volume (x)", True, False, False
'      .AddColumnDef "IFP_psia", "IFP (x{a})", True, False, False
'      .AddColumnDef "Time_Fill_up", "Time Fill Up", False, True, False
'      .AddColumnDef "FFP_psia", "FFP (x{a})", True, False, False
'      .AddColumnDef "ISIP_psia", "ISIP (x{a})", True, False, False
'      .AddColumnDef "Start_Shut_in_Time", "Start Shut in Time", False, True, False
'      .AddColumnDef "FSIP_psia", "FSIP (x{a})", True, False, False
'      .AddColumnDef "End_Shut_in_Time", "End Shut in Time", False, True, False
'      .AddColumnDef "Gauge_Temperature", "Gauge Temp. (x)", True, False, False
'      .AddColumnDef "Hydrostatic_After_psia", "Hydrostatic After (x{a})", True, False, False
'      .AddColumnDef "Hydrostatic_After_psig", "Hydrostatic After (x{g})", True, False, False
'      .AddColumnDef "Mobility", "Mobility (x)", True, False, False
'      .AddColumnDef "Comments", "Comments", False, False, True, 0
'      .AddColumnDef "Sample_Taken", "Sample Taken", False, False, False, bIsBool:=True
'      .AddColumnDef "Gas_Point", "Gas Point", False, False, False, bIsBool:=True
'      .AddColumnDef "Oil_Point", "Oil Point", False, False, False, bIsBool:=True
'      .AddColumnDef "Water_Point", "Water Point", False, False, False, bIsBool:=True
'      .AddColumnDef "Outlier_Point", "Outlier Point", False, False, False, bIsBool:=True
'      .AddColumnDef "Start_Pumpout_Time", "Start Pumpout Time", False, True, False
'      .AddColumnDef "End_Pumpout_Time", "End Pumpout Time", False, True, False
'      .AddColumnDef "Minimum_Pressure_psia", "Minimum Pressure (x{a})", True, False, False
'      .AddColumnDef "Volume_Pumped", "Volume Pumped (x)", True, False, False
'      .AddColumnDef "OFA_Colour", "OFA Colour", False, False, True, 1
'      .AddColumnDef "OFA_Fluid_Type", "OFA Fluid Type", False, False, True, 1
'      .AddColumnDef "Resistivity_Initial", "Resistivity Initial (x)", True, False, False
'      .AddColumnDef "Resistivity_End", "Resistivity End (x)", True, False, False
'      .AddColumnDef "Variable_Throttle", "Variable Throttle", False, False, False, bIsBool:=True
'      .AddColumnDef "Throttle_setting", "Throttle Setting", False, False, False
'      .AddColumnDef "Open_To_Chamber_Time", "Open To Chamber Time", False, True, False
'      .AddColumnDef "Seal_Chamber_Time", "Seal Chamber Time", False, True, False
'
'
'      .AddColumnDef "WellDeviation", "Well Deviation (x)", True, False, False
'      .AddColumnDef "PretestRate1", "Pretest Rate 1 (x)", True, False, False
'      .AddColumnDef "PretestVol1", "Pretest Volume 1 (x)", True, False, False
'      .AddColumnDef "PretestDuration1", "Pretest Duration 1 (x)", True, False, False
'      .AddColumnDef "PretestRate2", "Pretest Rate 2 (x)", True, False, False
'      .AddColumnDef "PretestVol2", "Pretest Volume 2 (x)", True, False, False
'      .AddColumnDef "PretestDuration2", "Pretest Duration 2 (x)", True, False, False
'      .AddColumnDef "AnnualPressureBefore", "Annular Pressure Before (x)", True, False, False
'      .AddColumnDef "AnnualPressureAfter", "Annular Pressure After (x)", True, False, False
'      .AddColumnDef "InitialDrawDownPressure", "Initial Draw Down Pressure (x)", True, False, False
'
'      .AddColumnDef "RepeatDrawDownPressure1", "Repeat Draw Down Pressure 1 (x)", True, False, False
'      .AddColumnDef "RepeatDrawDownPressure2", "Repeat Draw Down Pressure 2 (x)", True, False, False
'      .AddColumnDef "TotalTestTime", "Total Test Time (x)", True, False, False
'      .AddColumnDef "TimeSinceDrilled", "Time Since Drilled (x)", True, False, False
'      .AddColumnDef "MudWeight", "Mud Weight (x)", True, False, False
'      .AddColumnDef "FinalTemperature", "Final Temperature (x)", True, False, False
'      .AddColumnDef "SixSecSlope", "6 Sec Slope (x)", True, False, False
'      .AddColumnDef "ProbeOrientation", "Probe Orientation (x)", True, False, False
'      .AddColumnDef "CirculationRate", "Circulation Rate (x)", True, False, False
'      .AddColumnDef "PumpStatus", "Pump Status", False, False, True, 10
'
'      .AddColumnDef "TestType", "Test Type", False, False, True
'      .AddColumnDef "QualityBitBestTest", "Quality Bit Best Test", False, False, True
'      .AddColumnDef "NumberBestTest", "Number Best Test", False, False, False
'      .AddColumnDef "TestTypeRemark", "Test Type Remark", False, False, True
'      .AddColumnDef "ResultRemark", "Result Remark", False, False, True
'      .AddColumnDef "InitialFormationEMW", "Initial Formation EMW (x)", True, False, False
'      .AddColumnDef "RepeatFormationEMW1", "Repeat Formation EMW 1 (x)", True, False, False
'      .AddColumnDef "RepeatFormationEMW2", "Repeat Formation EMW 2 (x)", True, False, False
'      .AddColumnDef "RepeateFormationPressure1", "Repeat Formation Pressure 1 (x)", True, False, False
'      .AddColumnDef "RepeateFormationPressure2", "Repeat Formation Pressure 2 (x)", True, False, False
'
      
      
      
      
      
      
      
      
      
      .AddColumnDef "AnnualPressureAfter", "Annular Pressure After (x)", True, False, False
      .AddColumnDef "AnnualPressureBefore", "Annular Pressure Before (x)", True, False, False
      .AddColumnDef "CirculationRate", "Circulation Rate (x)", True, False, False
      .AddColumnDef "Comments", "Comments", False, False, True, 0
      .AddColumnDef "Draw_Down_Volume", "Draw Down Volume (x)", True, False, False
      .AddColumnDef "End_Pumpout_Time", "End Pumpout Time", False, True, False
      .AddColumnDef "End_Shut_in_Time", "End Shut in Time", False, True, False
      .AddColumnDef "FFP_psia", "FFP (x{a})", True, False, False
      .AddColumnDef "FinalTemperature", "Final Temperature (x)", True, False, False
      .AddColumnDef "FSIP_psia", "FSIP (x{a})", True, False, False
      .AddColumnDef "Gas_Point", "Gas Point", False, False, False, bIsBool:=True
      .AddColumnDef "Gauge_Temperature", "Gauge Temp. (x)", True, False, False
      .AddColumnDef "Hydrostatic_After_psia", "Hydrostatic After (x{a})", True, False, False
      .AddColumnDef "Hydrostatic_After_psig", "Hydrostatic After (x{g})", True, False, False
      .AddColumnDef "Hydrostatic_before_psia", "Hydrostatic Before (x{a})", True, False, False
      .AddColumnDef "Hydrostatic_Before_psig", "Hydrostatic Before (x{g})", True, False, False
      .AddColumnDef "IFP_psia", "IFP (x{a})", True, False, False
      .AddColumnDef "InitialDrawDownPressure", "Initial Draw Down Pressure (x)", True, False, False
      .AddColumnDef "InitialFormationEMW", "Initial Formation EMW (x)", True, False, False
      .AddColumnDef "ISIP_psia", "ISIP (x{a})", True, False, False
      .AddColumnDef "Mini_pretest_Number", "Mini Pretest Number", False, False, True, 5
      .AddColumnDef "Minimum_Pressure_psia", "Minimum Pressure (x{a})", True, False, False
      .AddColumnDef "Mobility", "Mobility (x)", True, False, False
      .AddColumnDef "MudWeight", "Mud Weight (x)", True, False, False
      .AddColumnDef "NumberBestTest", "Number Best Test", False, False, False
      .AddColumnDef "OFA_Colour", "OFA Colour", False, False, True, 1
      .AddColumnDef "OFA_Fluid_Type", "OFA Fluid Type", False, False, True, 1
      .AddColumnDef "Oil_Point", "Oil Point", False, False, False, bIsBool:=True
      .AddColumnDef "Open_To_Chamber_Time", "Open To Chamber Time", False, True, False
      .AddColumnDef "Outlier_Point", "Outlier Point", False, False, False, bIsBool:=True
      .AddColumnDef "Pretest_Depth_MD", "Pretest Depth (x {MD})", True, False, False
      .AddColumnDef "Pretest_Depth_TVDSS", "Pretest Depth (x {TVDxx})", True, False, False
      .AddColumnDef "Pretest_Number", "Pretest Number", False, False, False
      .AddColumnDef "PretestDuration1", "Pretest Duration 1 (x)", True, False, False
      .AddColumnDef "PretestDuration2", "Pretest Duration 2 (x)", True, False, False
      .AddColumnDef "PretestRate1", "Pretest Rate 1 (x)", True, False, False
      .AddColumnDef "PretestRate2", "Pretest Rate 2 (x)", True, False, False
      .AddColumnDef "PretestVol1", "Pretest Volume 1 (x)", True, False, False
      .AddColumnDef "PretestVol2", "Pretest Volume 2 (x)", True, False, False
      .AddColumnDef "ProbeOrientation", "Probe Orientation (x)", True, False, False
      .AddColumnDef "Programmed_Depth_MD", "Prog. Depth (x {MD})", True, False, False
      .AddColumnDef "Programmed_depth_TVDSS", "Prog. Depth (x {TVDxx})", True, False, False
      .AddColumnDef "Programmed_Number", "Prog. Number", False, False, False
      .AddColumnDef "PumpStatus", "Pump Status", False, False, True, 10
      .AddColumnDef "QualityBitBestTest", "Quality Bit Best Test", False, False, True
      .AddColumnDef "RepeatDrawDownPressure1", "Repeat Draw Down Pressure 1 (x)", True, False, False
      .AddColumnDef "RepeatDrawDownPressure2", "Repeat Draw Down Pressure 2 (x)", True, False, False
      .AddColumnDef "RepeateFormationPressure1", "Repeat Formation Pressure 1 (x)", True, False, False
      .AddColumnDef "RepeateFormationPressure2", "Repeat Formation Pressure 2 (x)", True, False, False
      .AddColumnDef "RepeatFormationEMW1", "Repeat Formation EMW 1 (x)", True, False, False
      .AddColumnDef "RepeatFormationEMW2", "Repeat Formation EMW 2 (x)", True, False, False
      .AddColumnDef "Resistivity_End", "Resistivity End (x)", True, False, False
      .AddColumnDef "Resistivity_Initial", "Resistivity Initial (x)", True, False, False
      .AddColumnDef "ResultRemark", "Result Remark", False, False, True
      .AddColumnDef "Sample_Taken", "Sample Taken", False, False, False, bIsBool:=True
      .AddColumnDef "Seal_Chamber_Time", "Seal Chamber Time", False, True, False
      .AddColumnDef "Set_Time", "Set Time", False, True, False
      .AddColumnDef "SixSecSlope", "6 Sec Slope (x)", True, False, False
      .AddColumnDef "Start_DD_Time", "Start Draw Down Time", False, True, False
      .AddColumnDef "Start_Pumpout_Time", "Start Pumpout Time", False, True, False
      .AddColumnDef "Start_Shut_in_Time", "Start Shut in Time", False, True, False
      .AddColumnDef "TestType", "Test Type", False, False, True
      .AddColumnDef "TestTypeRemark", "Test Type Remark", False, False, True
      .AddColumnDef "Throttle_setting", "Throttle Setting", False, False, False
      .AddColumnDef "Time_Fill_up", "Time Fill Up", False, True, False
      .AddColumnDef "TimeSinceDrilled", "Time Since Drilled (x)", True, False, False
      .AddColumnDef "TotalTestTime", "Total Test Time (x)", True, False, False
      .AddColumnDef "Variable_Throttle", "Variable Throttle", False, False, False, bIsBool:=True
      .AddColumnDef "Volume_Pumped", "Volume Pumped (x)", True, False, False
      .AddColumnDef "Water_Point", "Water Point", False, False, False, bIsBool:=True
      .AddColumnDef "WellDeviation", "Well Deviation (x)", True, False, False


      
      
      
      
   End With
   
   oPaste.InitFormSize (mdiGeois.Width * 0.9), (mdiGeois.Height * 0.9)
   
   oPaste.Paste

   SetupGridRecordSet
   DrawPressureGraph lCurrentType
   graPressure.Refresh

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


Private Sub tbrWireline_DblClick()

   'Load frmWLPressureDataViewer
   'frmWLPressureDataViewer.Show ' vbModal    ', Me.pa
'   RecalcGradientLine
   
'Exit Sub
'   If dbgPressures.MultiSelect <> dbgMultiSelectExtended Then
'      dbgPressures.MultiSelect = dbgMultiSelectExtended
'      dbgPressures.MarqueeStyle = dbgHighlightRow
'
'      dbgPressures.AllowAddNew = False
'      dbgPressures.AllowDelete = False
'      dbgPressures.AllowUpdate = False
'   Else
'      dbgPressures.MultiSelect = dbgMultiSelectNone
'      dbgPressures.MarqueeStyle = dbgFloatingEditor
'      Do While dbgPressures.SelBookmarks.Count > 0
'         dbgPressures.SelBookmarks.Remove 0
'      Loop
'
'      dbgPressures.AllowAddNew = bWriteOK And modMain.blnWritePressure
'      dbgPressures.AllowDelete = bWriteOK And modMain.blnWritePressure
'      dbgPressures.AllowUpdate = bWriteOK And modMain.blnWritePressure
'
'   End If
End Sub

Private Sub RecalcGradientLine(lCurrentType As String)
  Dim objChartHelper As New CChartHelper
  objChartHelper.RecalcGradientLine Me.Name, m_GroupSeries, graPressure, cu, lCurrentType
  
  Set objChartHelper = Nothing
End Sub


Private Sub SelectGraphWells()
Dim oSelectWell As frmWLPressureSelectWell
Dim lOldMaxRow As Long
Dim lOldMaxCol As Long
Dim bRefreshData As Boolean
'Dim sSelectID As String

Dim oCU As PDSIUOM.UOM

'Dim dblXArr() As Double, dblYArr() As Double
'Dim lRow As Long
'Dim nSelectedCount As Long
'Dim lBookMark As Long
'
'ReDim dblXArr(0)
'ReDim dblYArr(0)
'
'Dim sSlope As Double
'Dim sGradient As Double
'Dim sYSection As Double
'Dim dblRSqrd As Double
'
'Dim sMinX As Double
'Dim sMaxX As Double
'
'Dim sXVar As Double
'Dim sYVar As Double
   
   Screen.MousePointer = vbHourglass
   
   lOldMaxRow = MaxRow
   lOldMaxCol = MaxCol
   
   'Load frmWLPressureSelect
   Set oSelectWell = New frmWLPressureSelectWell
'   oSelectWell.lCurrentLoggingSuite = lCurrentLoggingSuite
'   oSelectWell.lCurrentLoggingRun = lCurrentLoggingRun
   
   If UBound(sSelectIDArr) >= 0 Then
      If sSelectIDArr(0) = "" Then
         oSelectWell.SelectID = lCurrentLoggingRun
      '      oSelectWell.SelectID = lCurrentLoggingRun
      Else
         oSelectWell.SelectID = Join(sSelectIDArr, ",")
      End If
      'End If
   Else
      oSelectWell.SelectID = lCurrentLoggingRun
   End If
   
   oSelectWell.sMustSelectID = lCurrentLoggingRun
   oSelectWell.GroupSeries = m_GroupSeries
   oSelectWell.Show vbModal, Me
   
   Screen.MousePointer = vbHourglass
   
   If oSelectWell.ok Then
      
      m_GroupSeries = oSelectWell.GroupSeries
      sStatusFilter = oSelectWell.sStatusFilter
      
      bRefreshData = True
      sSelectID = oSelectWell.SelectID
      sSelectIDArr = Split(sSelectID, ",")
      
      'SetupGridRecordSet "", "", lCurrentLoggingRun
      
      
      
      
      
      'YFC20251006 Remark Karena Tidak Dimunculkan di frmViewer Lagi
      If oFrmDataViewer Is Nothing Then
         Set oFrmDataViewer = New frmWLPressureDataViewer
         oFrmDataViewer.sMustSelectID = lCurrentLoggingRun

         Load oFrmDataViewer
         'oFrmDataViewer.StartUpPosition = AlignmentConstants.vbCenter
         'oFrmDataViewer.Height = 300
         'oFrmDataViewer.Width = 400
         oFrmDataViewer.Show vbModeless, frmWLPressureHeader ', Me
      Else
         oFrmDataViewer.sMustSelectID = lCurrentLoggingRun
         oFrmDataViewer.GetData
      End If
      
   Else
      'ReDim sSelectIDArr(0)
   End If
   
   Screen.MousePointer = vbHourglass
   ReleaseObject oSelectWell
   DoEvents
   
   MaxRow = lOldMaxRow
   MaxCol = lOldMaxCol
   
   
   If bRefreshData Then
      'SetupGridRecordSet
      'SetupGraphRecordSet
      graPressure.UnselectAll
      
      DrawPressureGraph "ALL" 'lCurrentType
      ReadGradientInfo
      graPressure.Refresh
   End If
   
   
exit_sub:
   Screen.MousePointer = vbDefault
   ReleaseObject oSelectWell
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SelectGraphWells()"
   Resume exit_sub:
End Sub

Private Sub AddRegressionLine()
Dim lOldMaxRow As Long
Dim lOldMaxCol As Long
Dim bRefreshData As Boolean
Dim sSelectID As String

Dim dblXArr() As Double, dblYArr() As Double
Dim lRow As Long
Dim nSelectedCount As Long
Dim lBookMark As Long

ReDim dblXArr(0)
ReDim dblYArr(0)

Dim sSlope As Double
Dim sGradient As Double
Dim sYSection As Double
Dim dblRSqrd As Double

Dim sMinX As Double
Dim sMaxX As Double

Dim sXVar As Double
Dim sYVar As Double
'Exit Sub
   If dbgPressures.MultiSelect = dbgMultiSelectExtended Then
      'x=TVDSS
      
      nSelectedCount = dbgPressures.SelBookmarks.Count - 1
      
      For lRow = 0 To nSelectedCount 'dbgSurveyData.SelBookmarks.Count - 1
         'If lRow >= 200 Then
         '   Exit For
         'End If
         'dbgSurveyData.Bookmark = dbgSurveyData.SelBookmarks(lRow)

         With rs_Pressures
            lBookMark = val(dbgPressures.SelBookmarks(lRow))
            If .Bookmark = lBookMark - 1 Then
               .MoveNext
            Else
               .Bookmark = val(lBookMark)
            End If
            
            If Not (IsNull(rs_Pressures.Fields("Pretest_Depth_TVDSS").value)) And (Not IsNull(rs_Pressures.Fields("FSIP_psia").value)) Then
               
               ReDim Preserve dblXArr(UBound(dblXArr) + 1)
               ReDim Preserve dblYArr(UBound(dblYArr) + 1)
               
               sYVar = cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", rs_Pressures.Fields("Pretest_Depth_TVDSS").value)
               sXVar = cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", rs_Pressures.Fields("FSIP_psia").value)
               
               dblYArr(UBound(dblYArr) - 1) = sYVar
               dblXArr(UBound(dblXArr) - 1) = sXVar

               If UBound(dblYArr) = 1 Then
                  sMinX = sXVar
                  sMaxX = sMinX
               Else
                  If sXVar < sMinX Then
                     sMinX = sXVar
                  End If
                  If sXVar > sMaxX Then
                     sMaxX = sXVar
                  End If
               End If
            End If
         End With
         
      Next
   
      If UBound(dblXArr) > 0 Then
         ReDim Preserve dblXArr(UBound(dblXArr) - 1)
         ReDim Preserve dblYArr(UBound(dblYArr) - 1)
      End If
      
      'sGradient = Intercept(dblYArr, dblXArr, sSlope)
      LinRegsngArr_RSQR dblXArr, dblYArr, sSlope, sYSection, dblRSqrd
      
Dim oTrendA As CSeriesPoint
Dim oTrendB As CSeriesPoint
Dim oTrend As CTrend

         Set oTrendA = New CSeriesPoint
         Set oTrendB = New CSeriesPoint
      
         'oTrendA.X = sMinX - 0.1 'oSeries.SeriesPoints(1).X - 0.1
         oTrendA.X = sMinX '- (sMinX * 0.005)
         oTrendA.Y = oTrendA.X * sSlope + sYSection 'sGradient
         
         'oTrendB.X = sMaxX + 0.5 'oSeries.SeriesPoints(2).X + 0.5
         oTrendB.X = sMaxX '+ (sMaxX * 0.005)
         oTrendB.Y = oTrendB.X * sSlope + sYSection 'sGradient
         
'         graHorner.Trends.Add oTrendA, oTrendB, True, ""  ' "Horner"
'         graHorner.Trends(1).Color = oSeries.TrendlineColor 'vbGreen
'         graHorner.Trends(1).Size = oSeries.TrendlineSize
         
         Set oTrend = graPressure.Trends.Add(oTrendA, oTrendB, True, "Regression")
         
         oTrend.ForecastForward = 1000
         oTrend.Enabled = False
         'oTrend.ForecastBackward
         oTrend.Gradient = 1 / sSlope
         'oTrend.l
         oTrend.Caption = Format$(oTrend.Gradient, "0.000") & " " & graPressure.TrendLabelUnits
         oTrend.Color = vbGreen
         
         graPressure.Refresh
   End If

End Sub


'Private Sub SetupGraphRecordSet(Optional RecordId As String = "", Optional sSortOrder As String = "")
'Dim sSql As String
'Dim i As Integer
'Dim X As Variant
'Dim lVar As Long
'Dim sSelectSQL As String
'
'   On Error GoTo err_handler
'
'
'   If lCurrentType = "WIRELINEP" Then
'      sSql = _
'         " SELECT FTAuto, WPDAuto, Wireline_Pressure_Data_Table.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,  " _
'         & " Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS, " _
'         & " Programmed_depth_TVDSS, Set_Time, Hydrostatic_before_psia, " _
'         & " Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume, " _
'         & " IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time, " _
'         & " FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
'         & " Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, Wireline_Pressure_Data_Table.Comments, " _
'         & " Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, Oil_Series, Oil_Series_Name, " _
'         & " Water_Point, Water_Series, Water_Series_Name, Outlier_Point, " _
'         & " Outlier_Series, Outlier_Series_Name, " _
'         & " Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped, " _
'         & " OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle, " _
'         & " Throttle_setting, Open_To_Chamber_Time, " _
'         & " Seal_Chamber_Time, oil_gradient, " _
'         & " oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series, " _
'         & " hydro_gradient, Pretest_Result, Run_Number " _
'         & " WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure, " _
'         & " RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate, " _
'         & " PumpStatus, TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 " _
'         & " FROM     (Wireline_Pressure_Data_Table INNER JOIN Wireline_Run_Table ON Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto) "
'   ElseIf lCurrentType = "LWDP" Then
'      sSql = _
'        " SELECT FTAuto, WPDAuto, A.WRAuto, Pretest_Number, Programmed_Number, Mini_pretest_Number,  " _
'        & " Pretest_Depth_MD, Programmed_Depth_MD, Pretest_Depth_TVDSS, " _
'        & " Programmed_depth_TVDSS, Set_Time, Hydrostatic_before_psia, " _
'        & " Hydrostatic_Before_psig, Start_DD_Time, Draw_Down_Volume, " _
'        & " IFP_psia, Time_Fill_up, FFP_psia, ISIP_psia, Start_Shut_in_Time, " _
'        & " FSIP_psia, End_Shut_in_Time, Gauge_Temperature, " _
'        & " Hydrostatic_After_psia, Hydrostatic_After_psig, Mobility, A.Comments, " _
'        & " Sample_Taken, Gas_Point, Gas_Series, Gas_Series_Name, Oil_Point, Oil_Series, Oil_Series_Name, " _
'        & " Water_Point, Water_Series, Water_Series_Name, Outlier_Point, " _
'        & " Outlier_Series, Outlier_Series_Name, " _
'        & " Start_Pumpout_Time, End_Pumpout_Time, Minimum_Pressure_psia, Volume_Pumped, " _
'        & " OFA_Colour, OFA_Fluid_Type, Resistivity_Initial, Resistivity_End, Variable_Throttle, " _
'        & " Throttle_setting, Open_To_Chamber_Time, " _
'        & " Seal_Chamber_Time, oil_gradient, " _
'        & " oil_gradient_series, gas_gradient, gas_gradient_series, water_gradient, water_gradient_series, " _
'        & " hydro_gradient, Pretest_Result, RunNo as Run_Number, " _
'        & " WellDeviation, PretestRate1, PretestVol1, PretestDuration1, PretestRate2, PretestVol2, PretestDuration2, AnnualPressureBefore, AnnualPressureAfter, InitialDrawDownPressure, " _
'        & " RepeatDrawDownPressure1, RepeatDrawDownPressure2, TotalTestTime, TimeSinceDrilled, MudWeight, FinalTemperature, SixSecSlope, ProbeOrientation, CirculationRate, " _
'        & " PumpStatus, TestType, QualityBitBestTest, NumberBestTest, TestTypeRemark, ResultRemark, InitialFormationEMW, RepeatFormationEMW1, RepeatFormationEMW2, RepeateFormationPressure1, RepeateFormationPressure2 " _
'        & " FROM     (Wireline_Pressure_Data_Table A INNER JOIN LWD_HEADER B ON A.WRAuto=B.LWDHeader_ID) "
'   End If
'
'   'sSQL = sSQL & " WHERE    WRAuto = " & SqlChar(lCurrentLoggingRun)
'   For lVar = LBound(sSelectIDArr) To UBound(sSelectIDArr)
'      If Len(sSelectIDArr(lVar)) <> 0 Then
'         If Len(sSelectSQL) <> 0 Then
'            sSelectSQL = sSelectSQL & ","
'         End If
'         sSelectSQL = sSelectSQL & SqlChar(sSelectIDArr(lVar))
'      End If
'   Next lVar
'
'
''   If lCurrentType = "WIRELINEP" Then
''   Else
''   End If
'   If Len(sSelectSQL) <> 0 Then
'      sSql = sSql & " WHERE Wireline_Pressure_Data_Table.WRAuto IN (" & sSelectSQL & ")"
'   Else
'      sSql = sSql & " WHERE Wireline_Pressure_Data_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
'   End If
'
'    If sSortOrder = "" Then
'        If lCurrentType = "WIRELINEP" Then
'            sSql = sSql & " ORDER BY Wireline_Run_Table.Seq,Pretest_Number, Mini_Pretest_Number"
'        ElseIf lCurrentType = "LWDP" Then
'            sSql = sSql & " ORDER BY Pretest_Number, Mini_Pretest_Number"
'        End If
'    Else
'        sSql = sSql & " ORDER BY " & sSortOrder
'    End If
'
'
'sSql = " SELECT  WP.Project_Name,W.Well, WH.Dates, WH.Suite, WR.Seq,WR.Run_Number, WR.Tool_String,"
'sSql = sSql & " WH.WHAuto, WR.WRAuto, W.Seq, ST.HoleID, ST.ParentHoleId,ST.WellType,ST.Sidetrack,W.Project_ID"
'sSql = sSql & " FROM Wireline_Header_Table WH INNER JOIN Wireline_Run_Table WR ON WH.WHAuto = WR.WHAuto "
'sSql = sSql & "   INNER JOIN Wireline_Pressure_Data_Table WPD ON WPD.WRAuto = WR.WRAuto "
'sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID "
'sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq "
'sSql = sSql & "   INNER JOIN Well_Projects WP ON W.Project_ID = WP.Project_ID"
'sSql = sSql & " GROUP BY WP.Project_Name,W.Well, WH.Dates, WH.Suite, WR.Seq,WR.Run_Number, WR.Tool_String, WH.WHAuto, WR.WRAuto,"
'sSql = sSql & "   W.Seq , ST.HoleId, ST.ParentHoleID, ST.WellType, ST.Sidetrack, W.Project_ID"
'
'sSql = sSql & " ORDER BY WP.Project_Name,W.Well,WH.Suite, WR.Seq, WR.Run_Number"
'
'
'    ReleaseObject rsGraph
'
'    Set rsGraph = New ADODB.Recordset
'
'    rsGraph.CursorLocation = adUseClient
'    RWEB_Open
'    rsGraph.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    'rs_LoggingRuns.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
''    rs_Pressures.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
''    rs_Pressures.Properties.Item("Update Criteria") = adCriteriaKey
'    'rs_Pressures.Sort = sSort
'    Set rsGraph.ActiveConnection = Nothing
'
'    RWEB_Close
'
'    Do While Not rsGraph.EOF
'        For i = LBound(fNames) To UBound(fNames)
'            Set fld = rsGraph.fields(fNames(i))
'            X = cu.getX(stbl, fld.Name, fld.value)
'            rs.fields(fNames(i)).value = X
'        Next
'        rsGraph.MoveNext
'    Loop
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".SetupGraphRecordet"
'    Resume exit_sub
'
'End Sub




Private Function GetCurveValue(ByVal lCurveItem As Long, ByVal sTxt As String, ByVal sDelim As String) As String
Dim lStart As Long
Dim lOfs As Long
Dim lLoop As Long
Dim bNoPlotData As Boolean

   'Skip to plot data
   For lLoop = 2 To lCurveItem - 1
      lStart = 1
      lOfs = InStr(lStart, sTxt, sDelim)
      Do While lOfs = lStart And lOfs <> 0
         lStart = lStart + 1
         lOfs = InStr(lStart, sTxt, sDelim)
      Loop
      
      If lOfs <> 0 Then
         sTxt = Mid$(sTxt, lOfs)
      Else
         bNoPlotData = True
         Exit For
      End If
   Next

   'Should now be at plot data
   'If Not bNoPlotData Then
   If Not bNoPlotData Or (lLoop = lCurveItem) Then
      lStart = 1
      lOfs = InStr(lStart, sTxt, sDelim)
      Do While lOfs = lStart And lOfs <> 0
         lStart = lStart + 1
         lOfs = InStr(lStart, sTxt, sDelim)
      Loop
      If lOfs <> 0 Then
         On Error Resume Next
         'sGammaRay = Val(Left$(sTxt, lOfs - 1))
         GetCurveValue = Left$(sTxt, lOfs - 1)
         'sTxt = Mid$(sTxt, lOfs)
         On Error GoTo 0
      Else
         'sGammaRay = Val(sTxt)
         GetCurveValue = sTxt
      End If
         
      'oSeries.SeriesPoints.Add sGammaRay, sDepth
   End If

End Function

Private Sub NewView()
  Dim objChartHelper As New CChartHelper
  objChartHelper.NewView m_CurViewID, m_GroupSeries, graPressure, m_GotProperties, m_Description, m_Definitive, m_DateCreated, m_UserCreated, graGamma
  
  Set objChartHelper = Nothing
End Sub

Private Sub LoadTheView()
  Dim objChartHelper As New CChartHelper
  objChartHelper.LoadTheView lCurrentLoggingRun, m_CurViewID, Me.Name, sStatusFilter, m_GotProperties, m_Description, m_Definitive, _
    m_DateCreated, m_UserCreated, m_UserIDCreated, m_DateModified, m_GroupSeries, sSelectID, graPressure, cu, m_DrawFromLoadView, _
    graGamma, bAutoScale, sSuiteNo, sRunNo, sSelectIDArr, lCurrentType
  
  Set objChartHelper = Nothing

End Sub

Private Sub LoadView()
  Dim objChartHelper As New CChartHelper
  
  Dim Loading As Boolean
  
  objChartHelper.LoadView lCurrentLoggingRun, graPressure, m_CurViewID, m_GroupSeries, m_GotProperties, m_Description, m_Definitive, _
    m_DateCreated, m_UserCreated, graGamma, m_DateModified, mvarAllowDragLines, cu, Me, sStatusFilter, m_UserIDCreated, sSelectID, _
    m_DrawFromLoadView, bAutoScale, sSuiteNo, sRunNo, sSelectIDArr, Loading, lCurrentType
  
  Set objChartHelper = Nothing
End Sub

Private Sub ViewProperties()
  Dim objChartHelper As New CChartHelper
  objChartHelper.ViewProperties Me, m_Description, m_Definitive, m_DateCreated, m_UserCreated, m_DateModified, m_GotProperties, True
  
  Set objChartHelper = Nothing
End Sub

Private Sub SaveView(Optional bPreProcess As Boolean = False)
  Dim objChartHelper As New CChartHelper
  objChartHelper.SaveView Me, lCurrentLoggingRun, m_CurViewID, Me.Name, m_DataHasChanged, m_UserIDCreated, m_GotProperties, m_Description, _
    m_Definitive, m_GroupSeries, sStatusFilter, graPressure, cu, m_DateCreated, m_UserCreated, m_DateModified, m_IsFormClosing, _
    mvarAllowDragLines, graGamma, sSelectID, m_DrawFromLoadView, bAutoScale, sSuiteNo, sRunNo, sSelectIDArr, True, bPreProcess, lCurrentType

  Set objChartHelper = Nothing
End Sub

Private Sub UpdateBatchObject(obj As ADODB.Recordset)
   If obj.State <> adStateClosed Then
      RWEB_Open
      Set obj.ActiveConnection = cnRweb
      obj.UpdateBatch
      RWEB_Close
   End If
End Sub


Private Sub UpdateField(ByVal ors As ADODB.Recordset, sFldName As String, vPropVal As Variant, bChangedFlag As Boolean)
Dim oField As ADODB.Field

   Set oField = ors.Fields(sFldName)
   
   If oField.Type = adBoolean Then
      
      If Not IsNull(oField.value) Then
         If oField.value <> 0 Then
            If Not vPropVal Then
               oField.value = vPropVal
               bChangedFlag = True
            End If
         Else
            If vPropVal Then
               oField.value = vPropVal
               bChangedFlag = True
            End If
         End If
      Else
         oField.value = vPropVal
         bChangedFlag = True
      End If
   
   Else
      If Not IsNull(oField.value) Then
         If oField.Type = adDouble Then
            'If sFldName = "Slope" Then
            '   If Format(oField.Value, "0.00") <> Format(vPropVal, "0.00") Then
            '      oField.Value = vPropVal
            '      bChangedFlag = True
            '   End If
            'Else
               If Format(oField.value, "0.00000") <> Format(vPropVal, "0.00000") Then
                  oField.value = vPropVal
                  bChangedFlag = True
               End If
            'End If
         Else
            If oField.value <> vPropVal Then
               oField.value = vPropVal
               bChangedFlag = True
            End If
         End If
      Else
         oField.value = vPropVal
         bChangedFlag = True
      End If
  
   End If
End Sub


Private Sub DoSynchronizeaa()
Dim objServer As SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
Dim sJobID As String
Dim sLogin As String
Dim sPassword As String
Dim sMsg As String

   Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
   sServer = cnRweb.Properties("Data Source")
   sSubscriberDB = cnRweb.Properties("Initial Catalog")
   
   sLogin = cnRweb.Properties("User ID").value         ' (RWEB_Login)
   sPassword = cnRweb.Properties("Password").value     ' (power)
   
   'objServer.Connect sServer, "RWEB_Login", "power"
   objServer.Connect sServer, sLogin, sPassword
   
   If objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions.Count <= 0 Then
      MsgBox "This Database is not a Subscriber in a Replication strategy.", vbInformation
      GoTo exit_sub
   End If
   
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Synchronization Form...")
   Load frmSync
   'frmDetailedCuttings.InitialiseAdd
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   frmSync.Show vbModal, Me

   DoEvents
   
   If CheckDBVersion Then
      
'      If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
'         frmSelectWell.ReLoad
'      Else
'         ShowWellPanel
'      End If
'
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetWellData
'            .GetFormationData
'            .GetCasingData
'            .GetPlugData
'            .GetTargetData
'
'            .GetLoggingData
'            .GetCoringData
'            .GetCuttingsData
'            .GetGasData
'            .GetBitRunData
'            .GetLWDData
'            .GetMudData
'
'            .GetLessonData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
   Else
      sMsg = "The R-WEB database version you have connected to is not compatible with this version of the R-WEB software." & vbCr & vbCr _
         & vbTab & "Database Version: " & vbTab & Format(DBVer_Major) & "." & Format(DBVer_Minor) & "." & Format(DBVer_Build) & vbCr _
         & vbTab & "R-WEB Version: " & vbTab & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision) & vbCr & vbCr _
         & "This application will now close."
      
      MsgBox sMsg, vbExclamation + vbOK, "Incompatible Database Version"
'      EndCrypKey
      End
   End If
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

exit_sub:
   ReleaseObject objServer
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoSynchronize"
   Resume exit_sub

End Sub

'
'Mudweights using FSIP calculated on TVDSS
'Mudweights using Hydrostatics calculated on TVDRT
'
Private Function CalculateEMW(ByVal icol As Long) As Variant
Dim CalcVar As Variant
Dim dblPressure As Double
Dim dblDepth As Double
Dim dblMudWeight As Double
Dim sDepthName As String
Dim sPressureName As String

   sDepthName = "Pretest_Depth_TVDSS"
   Select Case icol
      'YFC 20251020 == Add Cloumn 72 InitialFormationEMW, 73 RepeatFormationEMW1, 74 RepeatFormationEMW2
      Case 72: sPressureName = "ISIP_psia"
      Case 73: sPressureName = "RepeateFormationPressure1"
      Case 74: sPressureName = "RepeateFormationPressure2"
      
      Case 78: sPressureName = "Hydrostatic_before_psia"
      Case 79: sPressureName = "Hydrostatic_before_psig" 'RT
      Case 80: sPressureName = "FSIP_psia"
      Case 81: sPressureName = "Hydrostatic_After_psia"
      Case 82: sPressureName = "Hydrostatic_After_psig"
      Case Else
         GoTo exit_function
   End Select
   
   If IsNull(rs_Pressures.Fields(sDepthName).value) Or IsNull(rs_Pressures.Fields(sPressureName).value) Then
      GoTo exit_function
   Else
      'Convert Pa (SI) to psi
      dblPressure = rs_Pressures.Fields(sPressureName).value / 6894.76
      
      'Convert m (SI) to ft
      dblDepth = rs_Pressures.Fields(sDepthName).value / 0.3048
      
      If icol <> 50 Then
         'Add RT elevation
         dblDepth = dblDepth + (dblRigRT_SI / 0.3048)
      End If
      
      If dblDepth <> 0 Then
         dblMudWeight = dblPressure / (dblDepth * 0.052)
      End If
      
      'convert ppg to kg/m3 (SI)
      dblMudWeight = dblMudWeight * 119.826
      
      'Return in display units
      CalcVar = cu.getX("MUD_DATA", "MudWeight", dblMudWeight)
   End If

exit_function:
   CalculateEMW = CalcVar
   Exit Function
   
err_handler:
   CalcVar = Null
   Resume exit_function
   
End Function


Private Function GetFormationName(ByVal sFTAuto As String) As String
Dim sSql As String
Dim sFormationName As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sFormationName = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT Formation_Name "
   sSql = sSql & " FROM LU_Formations INNER JOIN Well_Formation_Tops_Table "
   sSql = sSql & " ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID "
   sSql = sSql & " WHERE FTAuto = " & SqlChar(sFTAuto)
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Formation_Name").value) Then
         sFormationName = rsTemp.Fields("Formation_Name").value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetFormationName = sFormationName
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetFormationName"
   Resume exit_function
   
End Function


Private Sub CopyPressuresToClipboard()
Dim lCol As Long
Dim vData
Dim sTxt As String
Dim sUnitTxt As String
Dim iOfs As Long
Dim sCap As String
Dim lRow As Long
Dim oBookMark As String
Dim sBuff As String
Dim nCols As Long
Dim nSelectedCount As Long
Dim lBookMark As Long
Dim bColVisible() As Boolean
Dim oColumnsInVisibleOrder As Collection
Dim lColOrder As Long
Dim lActualCol As Long

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   
   Set oColumnsInVisibleOrder = New Collection
   'oColl.Add
   
   nCols = dbgPressures.Columns.Count
   
   
   For lCol = 0 To nCols - 1
      For lColOrder = 0 To nCols - 1
         If dbgPressures.Splits(0).Columns(lColOrder).Order = lCol Then
            oColumnsInVisibleOrder.Add lColOrder
            Exit For
         End If
      Next
   Next
   
   
   Clipboard.Clear

'   If IsNull(dbgPressures.Bookmark) Then
'      bOkToDrag = False
'      Exit Sub
'   End If
   
   
   'oBookMark = dbgSurveyData.Bookmark
   
   'Headings
   sTxt = ""
   sUnitTxt = ""
   
   nCols = dbgPressures.Columns.Count - 1
   
   ReDim bColVisible(nCols)
   
   For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
      lActualCol = oColumnsInVisibleOrder(lCol + 1)
      
      If lActualCol <> 83 And lActualCol <> 84 Then
           If dbgPressures.Columns(lActualCol).Visible Then 'lCol
               bColVisible(lActualCol) = True    'lCol
               
               sCap = dbgPressures.Columns(lActualCol).Caption 'lCol
               iOfs = InStr(1, sCap, "(")
               If iOfs > 0 Then
                  sTxt = sTxt & Trim$(Left$(sCap, iOfs - 1)) & vbTab
                  sUnitTxt = sUnitTxt & Trim$(Mid$(sCap, iOfs)) & vbTab
               Else
                  sTxt = sTxt & sCap & vbTab
                  sUnitTxt = sUnitTxt & "" & vbTab
               End If
               
               
            Else
               bColVisible(lActualCol) = False  'lCol
            End If
      End If
         
      
   Next
   
   'Trim the garbage
   sTxt = Replace(sTxt, vbCrLf, " ")
   sTxt = Replace(sTxt, vbCr, " ")
   
   'Trim the garbage
   sUnitTxt = Replace(sUnitTxt, vbCrLf, " ")
   sUnitTxt = Replace(sUnitTxt, vbCr, " ")
   
   sTxt = sTxt & vbCrLf
   sTxt = sTxt & sUnitTxt & vbCrLf
   
      
   'nSelectedCount = dbgPressures.SelBookmarks.Count
'   If (Not rs_Pressures.BOF) And (Not rs_Pressures.EOF) Then
'   'nSelectedCount = MaxRow - 1 'dbgPressures.SelBookmarks.Count
'      rs_Pressures.MoveFirst
'   End If
   
   On Error Resume Next
   rs_Pressures.MoveFirst
   On Error GoTo err_handler
   
   'If dbgSurveyData.SelBookmarks.Count > 0 Then
   'If nSelectedCount > 0 Then
      
   '   nSelectedCount = nSelectedCount - 1
      
   Do While Not rs_Pressures.EOF
      'For lRow = 0 To nSelectedCount 'dbgSurveyData.SelBookmarks.Count - 1
'         If lRow >= 200 Then
'            Exit For
'         End If
         'dbgSurveyData.Bookmark = dbgSurveyData.SelBookmarks(lRow)
         
         With rs_Pressures
         
            'lBookMark = Val(dbgPressures.SelBookmarks(lRow))
'            lBookMark = Val(dbgPressures.RowBookmark(lRow))
'            If .Bookmark = lBookMark - 1 Then
'               .MoveNext
'            Else
'               .Bookmark = Val(lBookMark)
'            End If
'            If rs.Bookmark = lBookMark - 1 Then
'               rs.MoveNext
'            Else
'               rs.Bookmark = Val(lBookMark)
'            End If
            
            'Sync Record Pointers in recordsets
            rs.Bookmark = .Bookmark
            
            
            For lCol = 0 To nCols ' dbgSurveyData.Columns.Count - 1
               'If dbgSurveyData.Columns(lCol).Visible Then
               lActualCol = oColumnsInVisibleOrder(lCol + 1)
               If bColVisible(lActualCol) Then 'lCol
               
                  
               
                  sBuff = ""
                  
                  'If lCol = -1 Then
                  '   sBuff = dbgSurveyData.Columns(lCol).Value
                  'End If
                  
                  Select Case lActualCol
                     Case 0
                        If Not IsNull(.Fields("Pretest_Number").value) Then
                           sBuff = .Fields("Pretest_Number").value
                        Else
                           sBuff = ""
                        End If
                     Case 1
                        If Not IsNull(.Fields("Programmed_Number").value) Then
                           sBuff = .Fields("Programmed_Number").value
                        Else
                           sBuff = ""
                        End If
                     Case 2
                        If Not IsNull(.Fields("Mini_pretest_Number").value) Then
                           sBuff = .Fields("Mini_pretest_Number").value
                        Else
                           sBuff = ""
                        End If
                        
                     'This next bunch uses UOM from different RecordSet
                     'Case 3 To 6, 9, 10, 12, 13, 15, 16, 18, 20 To 23, 36, 37, 40, 41, 47, 50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 72, 73, 74, 75, 76, 48, 49, 51, 52
                     Case 3 To 6, 9, 10, 12, 13, 15, 16, 18, 20 To 23, 36, 37, 40, 41, 47, 50, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65, 76, 48, 49, 51, 52
                        If Not IsNull(rs.Fields(Getfld(CInt(lActualCol))).value) Then
                           sBuff = rs.Fields(Getfld(CInt(lActualCol))).value
                        Else
                           sBuff = ""
                        End If
                        
                        
                     Case 7
                        sBuff = ""
                        If Not IsNull(.Fields("FTAuto").value) Then
                           sBuff = GetFormationName(.Fields("FTAuto").value)
                        Else
                           sBuff = ""
                        End If
                     Case 8
                        If Not IsNull(.Fields("Set_Time").value) Then
                           sBuff = Format$(.Fields("Set_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 11
                        If Not IsNull(.Fields("Start_DD_Time").value) Then
                           sBuff = Format$(.Fields("Start_DD_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 14
                        If Not IsNull(.Fields("Time_Fill_Up").value) Then
                           sBuff = Format$(.Fields("Time_Fill_Up").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 17
                        If Not IsNull(.Fields("Start_Shut_in_Time").value) Then
                           sBuff = Format$(.Fields("Start_Shut_in_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 19
                        If Not IsNull(.Fields("End_Shut_in_Time").value) Then
                           sBuff = Format$(.Fields("End_Shut_in_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 24
                        If Not IsNull(.Fields("Comments").value) Then
                           sBuff = .Fields("Comments").value
                        Else
                           sBuff = ""
                        End If
                     Case 25
                        If Not IsNull(.Fields("Sample_Taken").value) Then
                           sBuff = .Fields("Sample_Taken").value
                        Else
                           sBuff = ""
                        End If
                     Case 26
                        If Not IsNull(.Fields("Gas_Point").value) Then
                           sBuff = .Fields("Gas_Point").value
                        Else
                           sBuff = ""
                        End If
                     Case 28
                        If Not IsNull(.Fields("Oil_Point").value) Then
                           sBuff = .Fields("Oil_Point").value
                        Else
                           sBuff = ""
                        End If
                     Case 30
                        If Not IsNull(.Fields("Water_Point").value) Then
                           sBuff = .Fields("Water_Point").value
                        Else
                           sBuff = ""
                        End If
                     Case 32
                        If Not IsNull(.Fields("Outlier_Point").value) Then
                           sBuff = .Fields("Outlier_Point").value
                        Else
                           sBuff = ""
                        End If
                     Case 34
                        If Not IsNull(.Fields("Start_Pumpout_Time").value) Then
                           sBuff = Format$(.Fields("Start_Pumpout_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 35
                        If Not IsNull(.Fields("End_Pumpout_Time").value) Then
                           sBuff = Format$(.Fields("End_Pumpout_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 38
                        If Not IsNull(.Fields("OFA_Colour").value) Then
                           sBuff = .Fields("OFA_Colour").value
                        Else
                           sBuff = ""
                        End If
                     Case 39
                        If Not IsNull(.Fields("OFA_Fluid_Type").value) Then
                           sBuff = .Fields("OFA_Fluid_Type").value
                        Else
                           sBuff = ""
                        End If
                     Case 42
                        If Not IsNull(.Fields("Variable_Throttle").value) Then
                           sBuff = .Fields("Variable_Throttle").value
                        Else
                           sBuff = ""
                        End If
                     Case 43
                        If Not IsNull(.Fields("Throttle_setting").value) Then
                           sBuff = .Fields("Throttle_setting").value
                        Else
                           sBuff = ""
                        End If
                     Case 44
                        If Not IsNull(.Fields("Open_To_Chamber_Time").value) Then
                           sBuff = Format$(.Fields("Open_To_Chamber_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 45
                        If Not IsNull(.Fields("Seal_Chamber_Time").value) Then
                           sBuff = Format$(.Fields("Seal_Chamber_Time").value, "dd-Mmm-yyyy HH:mm")
                        Else
                           sBuff = ""
                        End If
                     Case 46
                        If Not IsNull(.Fields("Pretest_Result").value) Then
                           sBuff = .Fields("Pretest_Result").value
                        Else
                           sBuff = ""
                        End If
                        
                        
'                     Case 47
'                        If Not IsNull(.fields("WellDeviation").value) Then
'                           sBuff = .fields("WellDeviation").value
'                        Else
'                           sBuff = ""
'                        End If
                       
'                     Case 48
'                        If Not IsNull(rs_Pressures!PretestRate1) Then
'                           sBuff = .fields("PretestRate1").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 49
'                        If Not IsNull(rs_Pressures!PretestVol1) Then
'                           sBuff = .fields("PretestVol1").value
'                        Else
'                           sBuff = ""
'                        End If
                        
'                     Case 50
'                        If Not IsNull(rs_Pressures!PretestDuration1) Then
'                           sBuff = .fields("PretestDuration1").value
'                        Else
'                           sBuff = ""
'                        End If
                        
'                     Case 51
'                        If Not IsNull(rs_Pressures!PretestRate2) Then
'                           sBuff = .fields("PretestRate2").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 52
'                        If Not IsNull(rs_Pressures!PretestVol2) Then
'                           sBuff = .fields("PretestVol2").value
'                        Else
'                           sBuff = ""
'                        End If
                        
'                     Case 53
'                        If Not IsNull(rs_Pressures!PretestDuration2) Then
'                           sBuff = .fields("PretestDuration2").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 54
'                        If Not IsNull(rs_Pressures!AnnualPressureBefore) Then
'                           sBuff = .fields("AnnualPressureBefore").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 55
'                        If Not IsNull(rs_Pressures!AnnualPressureAfter) Then
'                           sBuff = .fields("AnnualPressureAfter").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 56
'                        If Not IsNull(rs_Pressures!InitialDrawDownPressure) Then
'                           sBuff = .fields("InitialDrawDownPressure").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 57
'                        If Not IsNull(rs_Pressures!RepeatDrawDownPressure1) Then
'                           sBuff = .fields("RepeatDrawDownPressure1").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 58
'                        If Not IsNull(rs_Pressures!RepeatDrawDownPressure2) Then
'                           sBuff = .fields("RepeatDrawDownPressure2").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 59
'                        If Not IsNull(rs_Pressures!TotalTestTime) Then
'                           sBuff = .fields("TotalTestTime").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 60
'                        If Not IsNull(rs_Pressures!TimeSinceDrilled) Then
'                           sBuff = .fields("TimeSinceDrilled").value
'                        Else
'                           sBuff = ""
'                        End If
'
'
'
'
'                    Case 61
'                        If Not IsNull(rs_Pressures!MudWeight) Then
'                           sBuff = .fields("MudWeight").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 62
'                        If Not IsNull(rs_Pressures!FinalTemperature) Then
'                           sBuff = .fields("FinalTemperature").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 63
'                        If Not IsNull(rs_Pressures!SixSecSlope) Then
'                           sBuff = .fields("SixSecSlope").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 64
'                        If Not IsNull(rs_Pressures!ProbeOrientation) Then
'                           sBuff = .fields("ProbeOrientation").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 65
'                        If Not IsNull(rs_Pressures!CirculationRate) Then
'                           sBuff = .fields("CirculationRate").value
'                        Else
'                           sBuff = ""
'                        End If
                        
                     Case 66
                        If Not IsNull(rs_Pressures!PumpStatus) Then
                           sBuff = .Fields("PumpStatus").value
                        Else
                           sBuff = ""
                        End If
                        
                     Case 67
                        If Not IsNull(rs_Pressures!TestType) Then
                           sBuff = .Fields("TestType").value
                        Else
                           sBuff = ""
                        End If
                        
                     Case 68
                        If Not IsNull(rs_Pressures!QualityBitBestTest) Then
                           sBuff = .Fields("QualityBitBestTest").value
                        Else
                           sBuff = ""
                        End If
                        
                     Case 69
                        If Not IsNull(rs_Pressures!NumberBestTest) Then
                           sBuff = .Fields("NumberBestTest").value
                        Else
                           sBuff = ""
                        End If
                        
                     Case 70
                        If Not IsNull(rs_Pressures!TestTypeRemark) Then
                           sBuff = .Fields("TestTypeRemark").value
                        Else
                           sBuff = ""
                        End If
                        
                        
                        
                        
                        
                     Case 71
                        If Not IsNull(rs_Pressures!ResultRemark) Then
                           sBuff = .Fields("ResultRemark").value
                        Else
                           sBuff = ""
                        End If
                        
                      'YFC 20251020 == Add Cloumn 72 InitialFormationEMW, 73 RepeatFormationEMW1, 74 RepeatFormationEMW2
                      Case 72 To 74
                        sBuff = CalculateEMW(lActualCol)
                        
'                     Case 72
'                        If Not IsNull(rs_Pressures!InitialFormationEMW) Then
'                           sBuff = .fields("InitialFormationEMW").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 73
'                        If Not IsNull(rs_Pressures!RepeatFormationEMW1) Then
'                           sBuff = .fields("RepeatFormationEMW1").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 74
'                        If Not IsNull(rs_Pressures!RepeatFormationEMW2) Then
'                           sBuff = .fields("RepeatFormationEMW2").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 75
'                        If Not IsNull(rs_Pressures!RepeateFormationPressure1) Then
'                           sBuff = .fields("RepeateFormationPressure1").value
'                        Else
'                           sBuff = ""
'                        End If
'
'                     Case 76
'                        If Not IsNull(rs_Pressures!RepeateFormationPressure2) Then
'                           sBuff = .fields("RepeateFormationPressure2").value
'                        Else
'                           sBuff = ""
'                        End If
                        
'                     Case 83
'                        If Not IsNull(.fields("WPDAuto").value) Then
'                           sBuff = .fields("WPDAuto").value
'                        Else
'                           sBuff = ""
'                        End If
                     Case 77
                        If Not IsNull(.Fields("Run_Number").value) Then
                           sBuff = .Fields("Run_Number").value
                        Else
                           sBuff = ""
                        End If
                     Case 78 To 82
                        sBuff = CalculateEMW(lActualCol)
                        
                     Case Else
                        sBuff = "Unused: " & lActualCol
                  End Select
                  
                  sTxt = sTxt & sBuff & vbTab
               
               'End If  'If dbgSurveyData.Columns(lCol).Visible Then
               End If  'If bColVisible(lCol) Then
            Next
         End With
         
         sTxt = sTxt & vbCrLf
      'Next
'   Else
'      For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
'         'If dbgSurveyData.Columns(lCol).Visible Then
'         If bColVisible(lCol) Then
'            sTxt = sTxt & dbgPressures.Columns(lCol).Value & vbTab
'         End If
'      Next
'   End If
      rs_Pressures.MoveNext
   Loop
   
   Clipboard.Clear
   Clipboard.SetText sTxt

exit_sub:

On Error Resume Next
'   dbgSurveyData.Bookmark = oBookMark
   ReleaseObject oColumnsInVisibleOrder
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CopyPressuresToClipboard()"
   Resume exit_sub
Resume
End Sub

Private Sub PrintSampleDetailed()
Dim sSql As String

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Sampling Detailed Data Report...")
    
    sSql = "{Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun)
    frmCRViewer.ReportName = "WPSample_Detailed.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Sample Report"
    If frmCRViewer.Retval = ok Then
        frmCRViewer.Show vbModal
    End If
    
   Unload frmCRViewer
   ReleaseObject frmCRViewer
   
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault

End Sub

Private Sub SelectRow()
    
    Me.dbgPressures.RowBookmark 2
End Sub

