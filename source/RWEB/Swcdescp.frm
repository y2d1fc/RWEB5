VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmSWC 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sidewall Cores"
   ClientHeight    =   9915
   ClientLeft      =   405
   ClientTop       =   1920
   ClientWidth     =   11520
   ControlBox      =   0   'False
   HelpContextID   =   7
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9915
   ScaleWidth      =   11520
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin TrueDBGrid80.TDBDropDown TDBDDFormations 
      Height          =   2535
      Left            =   1380
      TabIndex        =   2
      Top             =   1140
      Width           =   8265
      _ExtentX        =   14579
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
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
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
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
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
   Begin VB.Frame frameLithologies 
      Caption         =   "SWC Number 1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   4335
      Left            =   135
      TabIndex        =   33
      Top             =   5505
      Width           =   11295
      Begin VB.TextBox txtDummy 
         Height          =   375
         Left            =   9840
         TabIndex        =   114
         TabStop         =   0   'False
         Text            =   "Text1"
         Top             =   3000
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton btnOK 
         Caption         =   "&Close"
         Height          =   375
         Left            =   9930
         TabIndex        =   115
         Top             =   3720
         Width           =   1155
      End
      Begin VB.CommandButton btnAddLith 
         Caption         =   "Add &Tab"
         Height          =   375
         Left            =   9930
         TabIndex        =   110
         Top             =   240
         Width           =   1155
      End
      Begin VB.CommandButton btnDeleteLith 
         Caption         =   "D&elete Tab"
         Height          =   375
         Left            =   9930
         TabIndex        =   111
         Top             =   720
         Width           =   1155
      End
      Begin VB.CommandButton btnViewAbbs 
         Caption         =   "A&bbrev."
         Height          =   375
         Left            =   9930
         TabIndex        =   113
         Top             =   2280
         Width           =   1155
      End
      Begin TabDlg.SSTab tabLithology 
         Height          =   3975
         Left            =   120
         TabIndex        =   35
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   6
         TabHeight       =   529
         TabCaption(0)   =   "Tab 0"
         TabPicture(0)   =   "Swcdescp.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label9"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label6(0)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label7(0)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label8(0)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "dbLith(0)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "dbLithQual(0)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "cmbFluorescencePc(0)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "chkAutoText(0)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "btnLithCancel(0)"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "btnLithOK(0)"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "txtDescription(0)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "txtFluorescence(0)"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "cmbPC(0)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).ControlCount=   13
         TabCaption(1)   =   "Tab 1"
         TabPicture(1)   =   "Swcdescp.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label6(1)"
         Tab(1).Control(1)=   "Label7(1)"
         Tab(1).Control(2)=   "Label6(6)"
         Tab(1).Control(3)=   "Label8(6)"
         Tab(1).Control(4)=   "dbLith(1)"
         Tab(1).Control(5)=   "dbLithQual(1)"
         Tab(1).Control(6)=   "cmbFluorescencePc(1)"
         Tab(1).Control(7)=   "txtDescription(1)"
         Tab(1).Control(8)=   "btnLithOK(1)"
         Tab(1).Control(9)=   "btnLithCancel(1)"
         Tab(1).Control(10)=   "chkAutoText(1)"
         Tab(1).Control(11)=   "cmbPC(1)"
         Tab(1).Control(12)=   "txtFluorescence(1)"
         Tab(1).ControlCount=   13
         TabCaption(2)   =   "Tab 2"
         TabPicture(2)   =   "Swcdescp.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "cmbPC(2)"
         Tab(2).Control(1)=   "chkAutoText(2)"
         Tab(2).Control(2)=   "btnLithCancel(2)"
         Tab(2).Control(3)=   "btnLithOK(2)"
         Tab(2).Control(4)=   "txtDescription(2)"
         Tab(2).Control(5)=   "txtFluorescence(2)"
         Tab(2).Control(6)=   "cmbFluorescencePc(2)"
         Tab(2).Control(7)=   "dbLithQual(2)"
         Tab(2).Control(8)=   "dbLith(2)"
         Tab(2).Control(9)=   "Label7(2)"
         Tab(2).Control(10)=   "Label8(2)"
         Tab(2).Control(11)=   "Label6(2)"
         Tab(2).ControlCount=   12
         TabCaption(3)   =   "Tab 3"
         TabPicture(3)   =   "Swcdescp.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "cmbPC(3)"
         Tab(3).Control(1)=   "chkAutoText(3)"
         Tab(3).Control(2)=   "btnLithCancel(3)"
         Tab(3).Control(3)=   "btnLithOK(3)"
         Tab(3).Control(4)=   "txtDescription(3)"
         Tab(3).Control(5)=   "txtFluorescence(3)"
         Tab(3).Control(6)=   "cmbFluorescencePc(3)"
         Tab(3).Control(7)=   "dbLithQual(3)"
         Tab(3).Control(8)=   "dbLith(3)"
         Tab(3).Control(9)=   "Label7(3)"
         Tab(3).Control(10)=   "Label8(3)"
         Tab(3).Control(11)=   "Label6(3)"
         Tab(3).ControlCount=   12
         TabCaption(4)   =   "Tab 4"
         TabPicture(4)   =   "Swcdescp.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "txtFluorescence(4)"
         Tab(4).Control(1)=   "cmbPC(4)"
         Tab(4).Control(2)=   "chkAutoText(4)"
         Tab(4).Control(3)=   "btnLithCancel(4)"
         Tab(4).Control(4)=   "btnLithOK(4)"
         Tab(4).Control(5)=   "txtDescription(4)"
         Tab(4).Control(6)=   "txterrortextbox(4)"
         Tab(4).Control(7)=   "cmbFluorescencePc(4)"
         Tab(4).Control(8)=   "dbLithQual(4)"
         Tab(4).Control(9)=   "dbLith(4)"
         Tab(4).Control(10)=   "Label8(1)"
         Tab(4).Control(11)=   "Label7(4)"
         Tab(4).Control(12)=   "Label8(4)"
         Tab(4).Control(13)=   "Label6(4)"
         Tab(4).ControlCount=   14
         TabCaption(5)   =   "Tab 5"
         TabPicture(5)   =   "Swcdescp.frx":008C
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "cmbPC(5)"
         Tab(5).Control(1)=   "chkAutoText(5)"
         Tab(5).Control(2)=   "btnLithCancel(5)"
         Tab(5).Control(3)=   "btnLithOK(5)"
         Tab(5).Control(4)=   "txtDescription(5)"
         Tab(5).Control(5)=   "txtFluorescence(5)"
         Tab(5).Control(6)=   "cmbFluorescencePc(5)"
         Tab(5).Control(7)=   "dbLithQual(5)"
         Tab(5).Control(8)=   "dbLith(5)"
         Tab(5).Control(9)=   "Label7(5)"
         Tab(5).Control(10)=   "Label8(5)"
         Tab(5).Control(11)=   "Label6(5)"
         Tab(5).ControlCount=   12
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   61
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   0
            ItemData        =   "Swcdescp.frx":00A8
            Left            =   4800
            List            =   "Swcdescp.frx":00AA
            TabIndex        =   38
            Top             =   840
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   48
            Top             =   2880
            Width           =   9015
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   43
            Top             =   1440
            Width           =   9015
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   0
            Left            =   8280
            TabIndex        =   40
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   0
            Left            =   8280
            TabIndex        =   41
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   0
            Left            =   8160
            TabIndex        =   46
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   1
            ItemData        =   "Swcdescp.frx":00AC
            Left            =   -70200
            List            =   "Swcdescp.frx":00AE
            TabIndex        =   51
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   1
            Left            =   -66840
            TabIndex        =   59
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   1
            Left            =   -66720
            TabIndex        =   54
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   1
            Left            =   -66720
            TabIndex        =   53
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   56
            Top             =   1440
            Width           =   9015
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   97
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   2
            ItemData        =   "Swcdescp.frx":00B0
            Left            =   -70200
            List            =   "Swcdescp.frx":00B2
            TabIndex        =   64
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   2
            Left            =   -66840
            TabIndex        =   71
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   2
            Left            =   -66720
            TabIndex        =   67
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   2
            Left            =   -66720
            TabIndex        =   66
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   69
            Top             =   1440
            Width           =   9015
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   73
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   3
            ItemData        =   "Swcdescp.frx":00B4
            Left            =   -70200
            List            =   "Swcdescp.frx":00B6
            TabIndex        =   76
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   3
            Left            =   -66840
            TabIndex        =   83
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   3
            Left            =   -66720
            TabIndex        =   79
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   3
            Left            =   -66720
            TabIndex        =   78
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   81
            Top             =   1440
            Width           =   9015
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   85
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   4
            ItemData        =   "Swcdescp.frx":00B8
            Left            =   -70200
            List            =   "Swcdescp.frx":00BA
            TabIndex        =   88
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   4
            Left            =   -66840
            TabIndex        =   95
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            BackColor       =   &H00808000&
            Caption         =   "Cancel"
            Height          =   325
            Index           =   4
            Left            =   -66720
            TabIndex        =   91
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            BackColor       =   &H00808000&
            Caption         =   "OK"
            Height          =   325
            Index           =   4
            Left            =   -66720
            TabIndex        =   90
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   93
            Top             =   1440
            Width           =   9015
         End
         Begin VB.TextBox txterrortextbox 
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   116
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   5
            ItemData        =   "Swcdescp.frx":00BC
            Left            =   -70200
            List            =   "Swcdescp.frx":00BE
            TabIndex        =   100
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   5
            Left            =   -66840
            TabIndex        =   107
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   5
            Left            =   -66720
            TabIndex        =   103
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   5
            Left            =   -66720
            TabIndex        =   102
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   105
            Top             =   1440
            Width           =   9015
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   109
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   3
            Left            =   -70200
            TabIndex        =   82
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   0
            ItemData        =   "Swcdescp.frx":00C0
            Left            =   4800
            List            =   "Swcdescp.frx":00C2
            TabIndex        =   44
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   1
            Left            =   -70200
            TabIndex        =   57
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   2
            Left            =   -70200
            TabIndex        =   70
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   4
            Left            =   -70200
            TabIndex        =   94
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   5
            Left            =   -70200
            TabIndex        =   106
            Top             =   2520
            Width           =   735
         End
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   0
            Left            =   240
            TabIndex        =   36
            Top             =   840
            Width           =   2055
            _ExtentX        =   3625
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   0
            Left            =   2400
            TabIndex        =   37
            Top             =   840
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   1
            Left            =   -74760
            TabIndex        =   49
            Top             =   840
            Width           =   2055
            _ExtentX        =   3625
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   1
            Left            =   -72600
            TabIndex        =   50
            Top             =   840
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   2
            Left            =   -74760
            TabIndex        =   62
            Top             =   840
            Width           =   2055
            _ExtentX        =   3625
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   2
            Left            =   -72600
            TabIndex        =   63
            Top             =   840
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   3
            Left            =   -74760
            TabIndex        =   74
            Top             =   840
            Width           =   2055
            _ExtentX        =   3625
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   3
            Left            =   -72600
            TabIndex        =   75
            Top             =   840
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   4
            Left            =   -74760
            TabIndex        =   86
            Top             =   840
            Width           =   2055
            _ExtentX        =   3625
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   4
            Left            =   -72600
            TabIndex        =   87
            Top             =   840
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   5
            Left            =   -74760
            TabIndex        =   98
            Top             =   840
            Width           =   2055
            _ExtentX        =   3625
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   5
            Left            =   -72600
            TabIndex        =   99
            Top             =   840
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
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   6
            Left            =   -74760
            TabIndex        =   60
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   6
            Left            =   -69360
            TabIndex        =   58
            Top             =   2520
            Width           =   255
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   47
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   42
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   0
            Left            =   5640
            TabIndex        =   39
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   -74760
            TabIndex        =   55
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   -74760
            TabIndex        =   96
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   -74760
            TabIndex        =   68
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   -74760
            TabIndex        =   72
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   -74760
            TabIndex        =   80
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   -74760
            TabIndex        =   84
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   -74760
            TabIndex        =   92
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   -74760
            TabIndex        =   117
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   -74760
            TabIndex        =   104
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   -74760
            TabIndex        =   108
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   1
            Left            =   -69360
            TabIndex        =   52
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   2
            Left            =   -69360
            TabIndex        =   65
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   3
            Left            =   -69360
            TabIndex        =   77
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   4
            Left            =   -69360
            TabIndex        =   89
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   5
            Left            =   -69360
            TabIndex        =   101
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label9 
            Caption         =   "%"
            Height          =   255
            Left            =   5640
            TabIndex        =   45
            Top             =   2565
            Width           =   255
         End
      End
      Begin TabDlg.SSTab tabNoLithologies 
         Height          =   3975
         Left            =   120
         TabIndex        =   34
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   1
         TabHeight       =   529
         TabCaption(0)   =   "No Lithologies"
         TabPicture(0)   =   "Swcdescp.frx":00C4
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).ControlCount=   0
      End
      Begin VB.Label txtTotal 
         Alignment       =   2  'Center
         Caption         =   "(Total = 100%)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   615
         Left            =   9750
         TabIndex        =   112
         Top             =   1320
         Width           =   1515
      End
   End
   Begin VB.Frame frameCuttings 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5310
      Left            =   120
      TabIndex        =   0
      ToolTipText     =   "Click coloured headings to sort"
      Top             =   120
      Width           =   11295
      Begin VB.CommandButton cmdExportToExcel 
         Height          =   375
         Left            =   10305
         MaskColor       =   &H00FF00FF&
         Picture         =   "Swcdescp.frx":00E0
         Style           =   1  'Graphical
         TabIndex        =   118
         Top             =   3570
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton btnPaste 
         Caption         =   "&Paste"
         Height          =   375
         Left            =   9930
         TabIndex        =   13
         Top             =   3120
         Width           =   1155
      End
      Begin VB.CommandButton btnOpsDiary 
         Caption         =   "&Ops Diary..."
         Height          =   375
         Left            =   9930
         TabIndex        =   11
         Top             =   2160
         Width           =   1155
      End
      Begin VB.CommandButton btnMoveShots 
         Caption         =   "&Move"
         Height          =   375
         Left            =   9930
         TabIndex        =   7
         ToolTipText     =   "Move shot data to another logging run"
         Top             =   1200
         Width           =   1155
      End
      Begin VB.Frame frameQuery 
         Caption         =   "Filter criteria"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   105
         TabIndex        =   14
         Top             =   3975
         Visible         =   0   'False
         Width           =   11055
         Begin VB.ComboBox cmbQPCOperator2 
            Height          =   315
            ItemData        =   "Swcdescp.frx":0395
            Left            =   5280
            List            =   "Swcdescp.frx":03A2
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   720
            Width           =   1380
         End
         Begin VB.ComboBox cmbQpc2 
            Height          =   315
            ItemData        =   "Swcdescp.frx":03C9
            Left            =   6780
            List            =   "Swcdescp.frx":03CB
            TabIndex        =   28
            Top             =   720
            Width           =   615
         End
         Begin VB.CommandButton btnHideQry 
            Caption         =   "&Hide..."
            Height          =   375
            Left            =   8460
            TabIndex        =   31
            Top             =   720
            Width           =   1155
         End
         Begin VB.TextBox txtQTop 
            Height          =   285
            Left            =   1920
            TabIndex        =   16
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox txtQBottom 
            Height          =   285
            Left            =   2880
            TabIndex        =   18
            Top             =   240
            Width           =   615
         End
         Begin VB.ComboBox cmbQPCOperator 
            Height          =   315
            ItemData        =   "Swcdescp.frx":03CD
            Left            =   1320
            List            =   "Swcdescp.frx":03DA
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   720
            Width           =   1695
         End
         Begin VB.CommandButton btnQuery 
            Caption         =   "&Query"
            Height          =   375
            Left            =   9810
            TabIndex        =   30
            Top             =   240
            Width           =   1155
         End
         Begin VB.CommandButton btnReset 
            Caption         =   "&Reset"
            Height          =   375
            Left            =   9810
            TabIndex        =   32
            Top             =   720
            Width           =   1155
         End
         Begin VB.ComboBox cmbQPC 
            Height          =   315
            Left            =   3120
            TabIndex        =   24
            Top             =   720
            Width           =   615
         End
         Begin TrueDBGrid80.TDBGrid dbQQual 
            Height          =   315
            Left            =   4440
            TabIndex        =   20
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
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
         Begin TrueDBGrid80.TDBGrid dbQLith 
            Height          =   315
            Left            =   6300
            TabIndex        =   21
            Top             =   240
            Width           =   1875
            _ExtentX        =   3307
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
         Begin VB.Label Label11 
            Caption         =   "and Fluorescence"
            Height          =   255
            Left            =   3960
            TabIndex        =   26
            Top             =   780
            Width           =   1350
         End
         Begin VB.Label Label10 
            Caption         =   "%"
            Height          =   255
            Left            =   7440
            TabIndex        =   29
            Top             =   780
            Width           =   255
         End
         Begin VB.Label Label1 
            Caption         =   "Show only intervals from"
            Height          =   255
            Left            =   120
            TabIndex        =   15
            Top             =   300
            Width           =   1815
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "to"
            Height          =   375
            Left            =   2520
            TabIndex        =   17
            Top             =   300
            Width           =   375
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "containing"
            Height          =   270
            Left            =   3480
            TabIndex        =   19
            Top             =   300
            Width           =   975
         End
         Begin VB.Label Label4 
            Caption         =   "with percentage"
            Height          =   255
            Left            =   120
            TabIndex        =   22
            Top             =   780
            Width           =   1215
         End
         Begin VB.Label Label5 
            Caption         =   "%"
            Height          =   255
            Left            =   3720
            TabIndex        =   25
            Top             =   780
            Width           =   255
         End
      End
      Begin VB.CommandButton cmdImportLAS 
         Caption         =   "Import LAS..."
         Height          =   375
         Left            =   9930
         TabIndex        =   9
         ToolTipText     =   "Import GR, Sonic and Caliper information from LAS file"
         Top             =   1680
         Width           =   1155
      End
      Begin VB.CommandButton btnExport 
         Caption         =   "Export"
         Enabled         =   0   'False
         Height          =   375
         Left            =   9930
         TabIndex        =   8
         ToolTipText     =   "Export Grid Data to HTML Format"
         Top             =   1710
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.CommandButton btnInsertShot 
         Caption         =   "Insert Shot"
         Enabled         =   0   'False
         Height          =   375
         Left            =   9930
         TabIndex        =   10
         Top             =   1965
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.CommandButton btnFilter 
         Caption         =   "&Filter Query"
         Height          =   375
         Left            =   9930
         TabIndex        =   12
         Top             =   2640
         Width           =   1155
      End
      Begin VB.CommandButton btnDeleteShots 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   9930
         TabIndex        =   4
         Top             =   240
         Width           =   1155
      End
      Begin VB.CommandButton btnEditShots 
         Caption         =   "&Edit..."
         Height          =   375
         Left            =   9930
         TabIndex        =   6
         Top             =   690
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.CommandButton btnAddShots 
         Caption         =   "&Add New..."
         Height          =   375
         Left            =   9930
         TabIndex        =   3
         Top             =   210
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.CommandButton btnCopyShots 
         Caption         =   "&Copy"
         Height          =   375
         Left            =   9930
         TabIndex        =   5
         Top             =   720
         Width           =   1155
      End
      Begin TrueDBGrid80.TDBGrid dbgShots 
         Height          =   1695
         Left            =   135
         TabIndex        =   1
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   2990
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Shot Number"
         Columns(0).DataField=   "Shot Number"
         Columns(0).DataWidth=   23
         Columns(0).NumberFormat=   "General Number"
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "SWC Number"
         Columns(1).DataField=   "SWC Number"
         Columns(1).DataWidth=   23
         Columns(1).NumberFormat=   "General Number"
         Columns(1).ConvertEmptyCell=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "SWC Depth (x)"
         Columns(2).DataField=   "SWC Depth"
         Columns(2).DataWidth=   23
         Columns(2).ConvertEmptyCell=   1
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Formation"
         Columns(3).DataField=   "FTAuto"
         Columns(3).DataWidth=   255
         Columns(3).DropDown=   "TDBDDFormations"
         Columns(3).DropDown.vt=   8
         Columns(3).ConvertEmptyCell=   1
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   1
         Columns(4)._MaxComboItems=   7
         Columns(4).ValueItems(0)._DefaultItem=   0
         Columns(4).ValueItems(0).Value=   "Combo"
         Columns(4).ValueItems(0).Value.vt=   8
         Columns(4).ValueItems(0).DisplayValue=   "Combo"
         Columns(4).ValueItems(0).DisplayValue.vt=   8
         Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(1)._DefaultItem=   0
         Columns(4).ValueItems(1).Value=   "Hard Rock - Std"
         Columns(4).ValueItems(1).Value.vt=   8
         Columns(4).ValueItems(1).DisplayValue=   "Hard Rock - Std"
         Columns(4).ValueItems(1).DisplayValue.vt=   8
         Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(2)._DefaultItem=   0
         Columns(4).ValueItems(2).Value=   "Hard Rock - Pineapple"
         Columns(4).ValueItems(2).Value.vt=   8
         Columns(4).ValueItems(2).DisplayValue=   "Hard Rock - Pineapple"
         Columns(4).ValueItems(2).DisplayValue.vt=   8
         Columns(4).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(3)._DefaultItem=   0
         Columns(4).ValueItems(3).Value=   "California Soft"
         Columns(4).ValueItems(3).Value.vt=   8
         Columns(4).ValueItems(3).DisplayValue=   "California Soft"
         Columns(4).ValueItems(3).DisplayValue.vt=   8
         Columns(4).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(4)._DefaultItem=   0
         Columns(4).ValueItems(4).Value=   "Texas Soft"
         Columns(4).ValueItems(4).Value.vt=   8
         Columns(4).ValueItems(4).DisplayValue=   "Texas Soft"
         Columns(4).ValueItems(4).DisplayValue.vt=   8
         Columns(4).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(5)._DefaultItem=   0
         Columns(4).ValueItems(5).Value=   "Universal"
         Columns(4).ValueItems(5).Value.vt=   8
         Columns(4).ValueItems(5).DisplayValue=   "Universal"
         Columns(4).ValueItems(5).DisplayValue.vt=   8
         Columns(4).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(6)._DefaultItem=   0
         Columns(4).ValueItems(6).Value=   "Unspecified"
         Columns(4).ValueItems(6).Value.vt=   8
         Columns(4).ValueItems(6).DisplayValue=   "Unspecified"
         Columns(4).ValueItems(6).DisplayValue.vt=   8
         Columns(4).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems.Count=   7
         Columns(4).Caption=   "Bullet Type"
         Columns(4).DataField=   "Bullet Type"
         Columns(4).DataWidth=   255
         Columns(4).ConvertEmptyCell=   1
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   1
         Columns(5)._MaxComboItems=   5
         Columns(5).ValueItems(0)._DefaultItem=   0
         Columns(5).ValueItems(0).Value=   "No Ring"
         Columns(5).ValueItems(0).Value.vt=   8
         Columns(5).ValueItems(0).DisplayValue=   "No Ring"
         Columns(5).ValueItems(0).DisplayValue.vt=   8
         Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(1)._DefaultItem=   0
         Columns(5).ValueItems(1).Value=   "Small"
         Columns(5).ValueItems(1).Value.vt=   8
         Columns(5).ValueItems(1).DisplayValue=   "Small"
         Columns(5).ValueItems(1).DisplayValue.vt=   8
         Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(2)._DefaultItem=   0
         Columns(5).ValueItems(2).Value=   "Medium"
         Columns(5).ValueItems(2).Value.vt=   8
         Columns(5).ValueItems(2).DisplayValue=   "Medium"
         Columns(5).ValueItems(2).DisplayValue.vt=   8
         Columns(5).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(3)._DefaultItem=   0
         Columns(5).ValueItems(3).Value=   "Large"
         Columns(5).ValueItems(3).Value.vt=   8
         Columns(5).ValueItems(3).DisplayValue=   "Large"
         Columns(5).ValueItems(3).DisplayValue.vt=   8
         Columns(5).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(4)._DefaultItem=   0
         Columns(5).ValueItems(4).Value=   "Unspecified"
         Columns(5).ValueItems(4).Value.vt=   8
         Columns(5).ValueItems(4).DisplayValue=   "Unspecified"
         Columns(5).ValueItems(4).DisplayValue.vt=   8
         Columns(5).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems.Count=   5
         Columns(5).Caption=   "Ring Size"
         Columns(5).DataField=   "Ring Size"
         Columns(5).DataWidth=   255
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Charge Size (x)"
         Columns(6).DataField=   "Charge Size"
         Columns(6).DataWidth=   23
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   1
         Columns(7)._MaxComboItems=   5
         Columns(7).ValueItems(0)._DefaultItem=   0
         Columns(7).ValueItems(0).Value=   "Low Temp"
         Columns(7).ValueItems(0).Value.vt=   8
         Columns(7).ValueItems(0).DisplayValue=   "Low Temp"
         Columns(7).ValueItems(0).DisplayValue.vt=   8
         Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(7).ValueItems(1)._DefaultItem=   0
         Columns(7).ValueItems(1).Value=   "High Temp"
         Columns(7).ValueItems(1).Value.vt=   8
         Columns(7).ValueItems(1).DisplayValue=   "High Temp"
         Columns(7).ValueItems(1).DisplayValue.vt=   8
         Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(7).ValueItems(2)._DefaultItem=   0
         Columns(7).ValueItems(2).Value=   "Unspecified"
         Columns(7).ValueItems(2).Value.vt=   8
         Columns(7).ValueItems(2).DisplayValue=   "Unspecified"
         Columns(7).ValueItems(2).DisplayValue.vt=   8
         Columns(7).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(7).ValueItems.Count=   3
         Columns(7).Caption=   "Charge Type"
         Columns(7).DataField=   "Charge Type"
         Columns(7).DataWidth=   255
         Columns(7).ConvertEmptyCell=   1
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "GR (API)"
         Columns(8).DataField=   "GR"
         Columns(8).DataWidth=   23
         Columns(8).NumberFormat=   "General Number"
         Columns(8).ConvertEmptyCell=   1
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Sonic (x)"
         Columns(9).DataField=   "Sonic Delta t"
         Columns(9).DataWidth=   23
         Columns(9).ConvertEmptyCell=   1
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Caliper Size (x)"
         Columns(10).DataField=   "Caliper Size"
         Columns(10).DataWidth=   23
         Columns(10).ConvertEmptyCell=   1
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   129
         Columns(11)._MaxComboItems=   5
         Columns(11).ValueItems(0)._DefaultItem=   0
         Columns(11).ValueItems(0).Value=   "No Lithologies"
         Columns(11).ValueItems(0).Value.vt=   8
         Columns(11).ValueItems(0).DisplayValue=   "No Lithologies"
         Columns(11).ValueItems(0).DisplayValue.vt=   8
         Columns(11).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(1)._DefaultItem=   0
         Columns(11).ValueItems(1).Value=   "Anhydrite"
         Columns(11).ValueItems(1).Value.vt=   8
         Columns(11).ValueItems(1).DisplayValue=   ""
         Columns(11).ValueItems(1).DisplayValue.vt=   8
         Columns(11).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(2)._DefaultItem=   0
         Columns(11).ValueItems(2).Value=   "Basalt"
         Columns(11).ValueItems(2).Value.vt=   8
         Columns(11).ValueItems(2).DisplayValue=   "Basalt"
         Columns(11).ValueItems(2).DisplayValue.vt=   8
         Columns(11).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(3)._DefaultItem=   0
         Columns(11).ValueItems(3).Value=   "Breccia"
         Columns(11).ValueItems(3).Value.vt=   8
         Columns(11).ValueItems(3).DisplayValue=   "Breccia"
         Columns(11).ValueItems(3).DisplayValue.vt=   8
         Columns(11).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(4)._DefaultItem=   0
         Columns(11).ValueItems(4).Value=   "Calcarenite"
         Columns(11).ValueItems(4).Value.vt=   8
         Columns(11).ValueItems(4).DisplayValue=   "Calcarenite"
         Columns(11).ValueItems(4).DisplayValue.vt=   8
         Columns(11).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(5)._DefaultItem=   0
         Columns(11).ValueItems(5).Value=   "Calcilutite"
         Columns(11).ValueItems(5).Value.vt=   8
         Columns(11).ValueItems(5).DisplayValue=   "Calcilutite"
         Columns(11).ValueItems(5).DisplayValue.vt=   8
         Columns(11).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(6)._DefaultItem=   0
         Columns(11).ValueItems(6).Value=   "Calcisiltite"
         Columns(11).ValueItems(6).Value.vt=   8
         Columns(11).ValueItems(6).DisplayValue=   "Calcisiltite"
         Columns(11).ValueItems(6).DisplayValue.vt=   8
         Columns(11).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(7)._DefaultItem=   0
         Columns(11).ValueItems(7).Value=   "Chert"
         Columns(11).ValueItems(7).Value.vt=   8
         Columns(11).ValueItems(7).DisplayValue=   "Chert"
         Columns(11).ValueItems(7).DisplayValue.vt=   8
         Columns(11).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(8)._DefaultItem=   0
         Columns(11).ValueItems(8).Value=   "Claystone"
         Columns(11).ValueItems(8).Value.vt=   8
         Columns(11).ValueItems(8).DisplayValue=   "Claystone"
         Columns(11).ValueItems(8).DisplayValue.vt=   8
         Columns(11).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(9)._DefaultItem=   0
         Columns(11).ValueItems(9).Value=   "Coal"
         Columns(11).ValueItems(9).Value.vt=   8
         Columns(11).ValueItems(9).DisplayValue=   "Coal"
         Columns(11).ValueItems(9).DisplayValue.vt=   8
         Columns(11).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(10)._DefaultItem=   0
         Columns(11).ValueItems(10).Value=   "Conglomerate"
         Columns(11).ValueItems(10).Value.vt=   8
         Columns(11).ValueItems(10).DisplayValue=   "Conglomerate"
         Columns(11).ValueItems(10).DisplayValue.vt=   8
         Columns(11).ValueItems(10)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(11)._DefaultItem=   0
         Columns(11).ValueItems(11).Value=   "Coquina"
         Columns(11).ValueItems(11).Value.vt=   8
         Columns(11).ValueItems(11).DisplayValue=   "Coquina"
         Columns(11).ValueItems(11).DisplayValue.vt=   8
         Columns(11).ValueItems(11)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(12)._DefaultItem=   0
         Columns(11).ValueItems(12).Value=   "Dolerite"
         Columns(11).ValueItems(12).Value.vt=   8
         Columns(11).ValueItems(12).DisplayValue=   "Dolerite"
         Columns(11).ValueItems(12).DisplayValue.vt=   8
         Columns(11).ValueItems(12)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(13)._DefaultItem=   0
         Columns(11).ValueItems(13).Value=   "Dolomite"
         Columns(11).ValueItems(13).Value.vt=   8
         Columns(11).ValueItems(13).DisplayValue=   "Dolomite"
         Columns(11).ValueItems(13).DisplayValue.vt=   8
         Columns(11).ValueItems(13)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(14)._DefaultItem=   0
         Columns(11).ValueItems(14).Value=   "Gypsum"
         Columns(11).ValueItems(14).Value.vt=   8
         Columns(11).ValueItems(14).DisplayValue=   "Gypsum"
         Columns(11).ValueItems(14).DisplayValue.vt=   8
         Columns(11).ValueItems(14)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(15)._DefaultItem=   0
         Columns(11).ValueItems(15).Value=   "Halite"
         Columns(11).ValueItems(15).Value.vt=   8
         Columns(11).ValueItems(15).DisplayValue=   "Halite"
         Columns(11).ValueItems(15).DisplayValue.vt=   8
         Columns(11).ValueItems(15)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(16)._DefaultItem=   0
         Columns(11).ValueItems(16).Value=   "Limestone"
         Columns(11).ValueItems(16).Value.vt=   8
         Columns(11).ValueItems(16).DisplayValue=   "Limestone"
         Columns(11).ValueItems(16).DisplayValue.vt=   8
         Columns(11).ValueItems(16)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(17)._DefaultItem=   0
         Columns(11).ValueItems(17).Value=   "Marl"
         Columns(11).ValueItems(17).Value.vt=   8
         Columns(11).ValueItems(17).DisplayValue=   "Marl"
         Columns(11).ValueItems(17).DisplayValue.vt=   8
         Columns(11).ValueItems(17)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(18)._DefaultItem=   0
         Columns(11).ValueItems(18).Value=   "Metasediments"
         Columns(11).ValueItems(18).Value.vt=   8
         Columns(11).ValueItems(18).DisplayValue=   "Metasediments"
         Columns(11).ValueItems(18).DisplayValue.vt=   8
         Columns(11).ValueItems(18)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(19)._DefaultItem=   0
         Columns(11).ValueItems(19).Value=   "Mudstone"
         Columns(11).ValueItems(19).Value.vt=   8
         Columns(11).ValueItems(19).DisplayValue=   "Mudstone"
         Columns(11).ValueItems(19).DisplayValue.vt=   8
         Columns(11).ValueItems(19)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(20)._DefaultItem=   0
         Columns(11).ValueItems(20).Value=   "Sandstone"
         Columns(11).ValueItems(20).Value.vt=   8
         Columns(11).ValueItems(20).DisplayValue=   "Sandstone"
         Columns(11).ValueItems(20).DisplayValue.vt=   8
         Columns(11).ValueItems(20)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(21)._DefaultItem=   0
         Columns(11).ValueItems(21).Value=   "Shale"
         Columns(11).ValueItems(21).Value.vt=   8
         Columns(11).ValueItems(21).DisplayValue=   "Shale"
         Columns(11).ValueItems(21).DisplayValue.vt=   8
         Columns(11).ValueItems(21)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(22)._DefaultItem=   0
         Columns(11).ValueItems(22).Value=   "Siltstone"
         Columns(11).ValueItems(22).Value.vt=   8
         Columns(11).ValueItems(22).DisplayValue=   "Siltstone"
         Columns(11).ValueItems(22).DisplayValue.vt=   8
         Columns(11).ValueItems(22)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(23)._DefaultItem=   0
         Columns(11).ValueItems(23).Value=   "Volcanics"
         Columns(11).ValueItems(23).Value.vt=   8
         Columns(11).ValueItems(23).DisplayValue=   "Volcanics"
         Columns(11).ValueItems(23).DisplayValue.vt=   8
         Columns(11).ValueItems(23)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems.Count=   24
         Columns(11).Caption=   "Expected Lithology"
         Columns(11).DataField=   "Expected Lithology"
         Columns(11).DataWidth=   255
         Columns(11).ConvertEmptyCell=   1
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Summary"
         Columns(12).DataField=   "Summary"
         Columns(12).DataWidth=   50
         Columns(12).ConvertEmptyCell=   1
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   1
         Columns(13)._MaxComboItems=   3
         Columns(13).ValueItems(0)._DefaultItem=   0
         Columns(13).ValueItems(0).Value=   "Palynology"
         Columns(13).ValueItems(0).Value.vt=   8
         Columns(13).ValueItems(0).DisplayValue=   "Palynology"
         Columns(13).ValueItems(0).DisplayValue.vt=   8
         Columns(13).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(13).ValueItems(1)._DefaultItem=   0
         Columns(13).ValueItems(1).Value=   "Evaluation"
         Columns(13).ValueItems(1).Value.vt=   8
         Columns(13).ValueItems(1).DisplayValue=   "Evaluation"
         Columns(13).ValueItems(1).DisplayValue.vt=   8
         Columns(13).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(13).ValueItems(2)._DefaultItem=   0
         Columns(13).ValueItems(2).Value=   "Other"
         Columns(13).ValueItems(2).Value.vt=   8
         Columns(13).ValueItems(2).DisplayValue=   "Other"
         Columns(13).ValueItems(2).DisplayValue.vt=   8
         Columns(13).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(13).ValueItems.Count=   3
         Columns(13).Caption=   "Shot Type"
         Columns(13).DataField=   "Shot Type"
         Columns(13).DataWidth=   255
         Columns(13).ConvertEmptyCell=   1
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Wire Length (x)"
         Columns(14).DataField=   "Wire Length"
         Columns(14).DataWidth=   23
         Columns(14).ConvertEmptyCell=   1
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Tension Pull (x)"
         Columns(15).DataField=   "Tension Pull"
         Columns(15).DataWidth=   23
         Columns(15).ConvertEmptyCell=   1
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   1
         Columns(16)._MaxComboItems=   5
         Columns(16).ValueItems(0)._DefaultItem=   0
         Columns(16).ValueItems(0).Value=   "Bought"
         Columns(16).ValueItems(0).Value.vt=   8
         Columns(16).ValueItems(0).DisplayValue=   "Bought"
         Columns(16).ValueItems(0).DisplayValue.vt=   8
         Columns(16).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(16).ValueItems(1)._DefaultItem=   0
         Columns(16).ValueItems(1).Value=   "Lost In Hole"
         Columns(16).ValueItems(1).Value.vt=   8
         Columns(16).ValueItems(1).DisplayValue=   "Lost In Hole"
         Columns(16).ValueItems(1).DisplayValue.vt=   8
         Columns(16).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(16).ValueItems(2)._DefaultItem=   0
         Columns(16).ValueItems(2).Value=   "Empty"
         Columns(16).ValueItems(2).Value.vt=   8
         Columns(16).ValueItems(2).DisplayValue=   "Empty"
         Columns(16).ValueItems(2).DisplayValue.vt=   8
         Columns(16).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(16).ValueItems(3)._DefaultItem=   0
         Columns(16).ValueItems(3).Value=   "Misfire"
         Columns(16).ValueItems(3).Value.vt=   8
         Columns(16).ValueItems(3).DisplayValue=   "Misfire"
         Columns(16).ValueItems(3).DisplayValue.vt=   8
         Columns(16).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(16).ValueItems(4)._DefaultItem=   0
         Columns(16).ValueItems(4).Value=   "Rejected"
         Columns(16).ValueItems(4).Value.vt=   8
         Columns(16).ValueItems(4).DisplayValue=   "Rejected"
         Columns(16).ValueItems(4).DisplayValue.vt=   8
         Columns(16).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(16).ValueItems.Count=   5
         Columns(16).Caption=   "Result"
         Columns(16).DataField=   "Result"
         Columns(16).DataWidth=   255
         Columns(16).ConvertEmptyCell=   1
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "Rec. Length (x)"
         Columns(17).DataField=   "Recovery Length"
         Columns(17).DataWidth=   23
         Columns(17).ConvertEmptyCell=   1
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   1
         Columns(18)._MaxComboItems=   5
         Columns(18).ValueItems(0)._DefaultItem=   0
         Columns(18).ValueItems(0).Value=   "No Recovery"
         Columns(18).ValueItems(0).Value.vt=   8
         Columns(18).ValueItems(0).DisplayValue=   "No Recovery"
         Columns(18).ValueItems(0).DisplayValue.vt=   8
         Columns(18).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems(1)._DefaultItem=   0
         Columns(18).ValueItems(1).Value=   "Very Poor"
         Columns(18).ValueItems(1).Value.vt=   8
         Columns(18).ValueItems(1).DisplayValue=   "Very Poor"
         Columns(18).ValueItems(1).DisplayValue.vt=   8
         Columns(18).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems(2)._DefaultItem=   0
         Columns(18).ValueItems(2).Value=   "Poor"
         Columns(18).ValueItems(2).Value.vt=   8
         Columns(18).ValueItems(2).DisplayValue=   "Poor"
         Columns(18).ValueItems(2).DisplayValue.vt=   8
         Columns(18).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems(3)._DefaultItem=   0
         Columns(18).ValueItems(3).Value=   "Fair"
         Columns(18).ValueItems(3).Value.vt=   8
         Columns(18).ValueItems(3).DisplayValue=   "Fair"
         Columns(18).ValueItems(3).DisplayValue.vt=   8
         Columns(18).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems(4)._DefaultItem=   0
         Columns(18).ValueItems(4).Value=   "Good"
         Columns(18).ValueItems(4).Value.vt=   8
         Columns(18).ValueItems(4).DisplayValue=   "Good"
         Columns(18).ValueItems(4).DisplayValue.vt=   8
         Columns(18).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems(5)._DefaultItem=   0
         Columns(18).ValueItems(5).Value=   "Very Good"
         Columns(18).ValueItems(5).Value.vt=   8
         Columns(18).ValueItems(5).DisplayValue=   "Very Good"
         Columns(18).ValueItems(5).DisplayValue.vt=   8
         Columns(18).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems(6)._DefaultItem=   0
         Columns(18).ValueItems(6).Value=   "Excellent"
         Columns(18).ValueItems(6).Value.vt=   8
         Columns(18).ValueItems(6).DisplayValue=   "Excellent"
         Columns(18).ValueItems(6).DisplayValue.vt=   8
         Columns(18).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
         Columns(18).ValueItems.Count=   7
         Columns(18).Caption=   "Recovery Quality"
         Columns(18).DataField=   "Recovery Quality"
         Columns(18).DataWidth=   255
         Columns(18).ConvertEmptyCell=   1
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "Comments"
         Columns(19).DataField=   "Comments"
         Columns(19).DataWidth=   65535
         Columns(19).ConvertEmptyCell=   1
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   20
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   2
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=20"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1376"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1296"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(8)=   "Column(0).ButtonHeader=1"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=1455"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1376"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(15)=   "Column(1)._AlignLeft=0"
         Splits(0)._ColumnProps(16)=   "Column(2).Width=1640"
         Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=1561"
         Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(22)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(23)=   "Column(2).ButtonHeader=1"
         Splits(0)._ColumnProps(24)=   "Column(3).Width=3122"
         Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=3043"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=131584"
         Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(30)=   "Column(4).Width=2699"
         Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=2619"
         Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=131584"
         Splits(0)._ColumnProps(35)=   "Column(4).Button=1"
         Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(37)=   "Column(5).Width=2011"
         Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=1931"
         Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=131584"
         Splits(0)._ColumnProps(42)=   "Column(5).Button=1"
         Splits(0)._ColumnProps(43)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(44)=   "Column(6).Width=2143"
         Splits(0)._ColumnProps(45)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(46)=   "Column(6)._WidthInPix=2064"
         Splits(0)._ColumnProps(47)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(48)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(49)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(50)=   "Column(6)._AlignLeft=0"
         Splits(0)._ColumnProps(51)=   "Column(7).Width=2117"
         Splits(0)._ColumnProps(52)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(7)._WidthInPix=2037"
         Splits(0)._ColumnProps(54)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(55)=   "Column(7)._ColStyle=131584"
         Splits(0)._ColumnProps(56)=   "Column(7).Button=1"
         Splits(0)._ColumnProps(57)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(58)=   "Column(8).Width=1508"
         Splits(0)._ColumnProps(59)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(60)=   "Column(8)._WidthInPix=1429"
         Splits(0)._ColumnProps(61)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(62)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(63)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(64)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(65)=   "Column(9).Width=1746"
         Splits(0)._ColumnProps(66)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(67)=   "Column(9)._WidthInPix=1667"
         Splits(0)._ColumnProps(68)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(69)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(70)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(71)=   "Column(9)._AlignLeft=0"
         Splits(0)._ColumnProps(72)=   "Column(10).Width=1693"
         Splits(0)._ColumnProps(73)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(74)=   "Column(10)._WidthInPix=1614"
         Splits(0)._ColumnProps(75)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(76)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(77)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(78)=   "Column(10)._AlignLeft=0"
         Splits(0)._ColumnProps(79)=   "Column(11).Width=2963"
         Splits(0)._ColumnProps(80)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(81)=   "Column(11)._WidthInPix=2884"
         Splits(0)._ColumnProps(82)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(83)=   "Column(11)._ColStyle=131584"
         Splits(0)._ColumnProps(84)=   "Column(11).Button=1"
         Splits(0)._ColumnProps(85)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(86)=   "Column(12).Width=8149"
         Splits(0)._ColumnProps(87)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(88)=   "Column(12)._WidthInPix=8070"
         Splits(0)._ColumnProps(89)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(90)=   "Column(12)._ColStyle=131584"
         Splits(0)._ColumnProps(91)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(92)=   "Column(13).Width=1931"
         Splits(0)._ColumnProps(93)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(94)=   "Column(13)._WidthInPix=1852"
         Splits(0)._ColumnProps(95)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(96)=   "Column(13)._ColStyle=131584"
         Splits(0)._ColumnProps(97)=   "Column(13).Button=1"
         Splits(0)._ColumnProps(98)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(99)=   "Column(14).Width=1588"
         Splits(0)._ColumnProps(100)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(101)=   "Column(14)._WidthInPix=1508"
         Splits(0)._ColumnProps(102)=   "Column(14)._EditAlways=0"
         Splits(0)._ColumnProps(103)=   "Column(14)._ColStyle=131585"
         Splits(0)._ColumnProps(104)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(105)=   "Column(14)._AlignLeft=0"
         Splits(0)._ColumnProps(106)=   "Column(15).Width=1773"
         Splits(0)._ColumnProps(107)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(108)=   "Column(15)._WidthInPix=1693"
         Splits(0)._ColumnProps(109)=   "Column(15)._EditAlways=0"
         Splits(0)._ColumnProps(110)=   "Column(15)._ColStyle=131585"
         Splits(0)._ColumnProps(111)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(112)=   "Column(15)._AlignLeft=0"
         Splits(0)._ColumnProps(113)=   "Column(16).Width=2593"
         Splits(0)._ColumnProps(114)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(115)=   "Column(16)._WidthInPix=2514"
         Splits(0)._ColumnProps(116)=   "Column(16)._EditAlways=0"
         Splits(0)._ColumnProps(117)=   "Column(16)._ColStyle=131584"
         Splits(0)._ColumnProps(118)=   "Column(16).Button=1"
         Splits(0)._ColumnProps(119)=   "Column(16).Order=17"
         Splits(0)._ColumnProps(120)=   "Column(17).Width=1958"
         Splits(0)._ColumnProps(121)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(122)=   "Column(17)._WidthInPix=1879"
         Splits(0)._ColumnProps(123)=   "Column(17)._EditAlways=0"
         Splits(0)._ColumnProps(124)=   "Column(17)._ColStyle=131585"
         Splits(0)._ColumnProps(125)=   "Column(17).Order=18"
         Splits(0)._ColumnProps(126)=   "Column(17)._AlignLeft=0"
         Splits(0)._ColumnProps(127)=   "Column(18).Width=2275"
         Splits(0)._ColumnProps(128)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(129)=   "Column(18)._WidthInPix=2196"
         Splits(0)._ColumnProps(130)=   "Column(18)._EditAlways=0"
         Splits(0)._ColumnProps(131)=   "Column(18)._ColStyle=131584"
         Splits(0)._ColumnProps(132)=   "Column(18).Button=1"
         Splits(0)._ColumnProps(133)=   "Column(18).Order=19"
         Splits(0)._ColumnProps(134)=   "Column(19).Width=5265"
         Splits(0)._ColumnProps(135)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(136)=   "Column(19)._WidthInPix=5186"
         Splits(0)._ColumnProps(137)=   "Column(19)._EditAlways=0"
         Splits(0)._ColumnProps(138)=   "Column(19)._ColStyle=131584"
         Splits(0)._ColumnProps(139)=   "Column(19).Order=20"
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.alignment=2,.bold=0,.fontsize=825"
         _StyleDefs(9)   =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1,.bgcolor=&H80000005&,.fgcolor=&HFF0000&,.bold=0"
         _StyleDefs(15)  =   ":id=7,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(16)  =   ":id=7,.fontname=MS Sans Serif"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=141,.parent=2,.namedParent=143"
         _StyleDefs(21)  =   "FilterBarStyle:id=144,.parent=1,.namedParent=146"
         _StyleDefs(22)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=15,.parent=7,.bgcolor=&H80000005&,.bold=0,.fontsize=825"
         _StyleDefs(29)  =   ":id=15,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(30)  =   ":id=15,.fontname=MS Sans Serif"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=142,.parent=141"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=145,.parent=144"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=64,.parent=11"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=61,.parent=12,.bgcolor=&H80000001&"
         _StyleDefs(38)  =   ":id=61,.fgcolor=&H80000014&"
         _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=62,.parent=13"
         _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=63,.parent=15"
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=68,.parent=11"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=65,.parent=12"
         _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=66,.parent=13"
         _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=67,.parent=15"
         _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=72,.parent=11"
         _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=69,.parent=12,.bgcolor=&H80000001&"
         _StyleDefs(47)  =   ":id=69,.fgcolor=&H80000014&"
         _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=70,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=71,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=132,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=129,.parent=12,.alignment=2"
         _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=130,.parent=13,.alignment=2"
         _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=131,.parent=15"
         _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=76,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=73,.parent=12,.alignment=2"
         _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=74,.parent=13,.alignment=2"
         _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=75,.parent=15"
         _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=80,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=78,.parent=13,.alignment=2"
         _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=79,.parent=15"
         _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=84,.parent=11"
         _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=81,.parent=12"
         _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=82,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=83,.parent=15"
         _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=136,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=133,.parent=12,.alignment=2"
         _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=134,.parent=13,.alignment=2"
         _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=135,.parent=15"
         _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=88,.parent=11"
         _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=85,.parent=12"
         _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=86,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=87,.parent=15"
         _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=92,.parent=11"
         _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=89,.parent=12"
         _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=90,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=91,.parent=15"
         _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=96,.parent=11"
         _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=93,.parent=12"
         _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=94,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=95,.parent=15"
         _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=100,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=97,.parent=12,.alignment=2"
         _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=98,.parent=13,.alignment=2"
         _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=99,.parent=15"
         _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=140,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=137,.parent=12,.alignment=2"
         _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=138,.parent=13,.alignment=2"
         _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=139,.parent=15"
         _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=104,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=101,.parent=12,.alignment=2"
         _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=102,.parent=13,.alignment=2"
         _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=103,.parent=15"
         _StyleDefs(94)  =   "Splits(0).Columns(14).Style:id=108,.parent=11"
         _StyleDefs(95)  =   "Splits(0).Columns(14).HeadingStyle:id=105,.parent=12"
         _StyleDefs(96)  =   "Splits(0).Columns(14).FooterStyle:id=106,.parent=13"
         _StyleDefs(97)  =   "Splits(0).Columns(14).EditorStyle:id=107,.parent=15"
         _StyleDefs(98)  =   "Splits(0).Columns(15).Style:id=112,.parent=11"
         _StyleDefs(99)  =   "Splits(0).Columns(15).HeadingStyle:id=109,.parent=12"
         _StyleDefs(100) =   "Splits(0).Columns(15).FooterStyle:id=110,.parent=13"
         _StyleDefs(101) =   "Splits(0).Columns(15).EditorStyle:id=111,.parent=15"
         _StyleDefs(102) =   "Splits(0).Columns(16).Style:id=116,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(103) =   "Splits(0).Columns(16).HeadingStyle:id=113,.parent=12,.alignment=2"
         _StyleDefs(104) =   "Splits(0).Columns(16).FooterStyle:id=114,.parent=13,.alignment=2"
         _StyleDefs(105) =   "Splits(0).Columns(16).EditorStyle:id=115,.parent=15"
         _StyleDefs(106) =   "Splits(0).Columns(17).Style:id=120,.parent=11"
         _StyleDefs(107) =   "Splits(0).Columns(17).HeadingStyle:id=117,.parent=12"
         _StyleDefs(108) =   "Splits(0).Columns(17).FooterStyle:id=118,.parent=13"
         _StyleDefs(109) =   "Splits(0).Columns(17).EditorStyle:id=119,.parent=15"
         _StyleDefs(110) =   "Splits(0).Columns(18).Style:id=124,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(111) =   "Splits(0).Columns(18).HeadingStyle:id=121,.parent=12,.alignment=2"
         _StyleDefs(112) =   "Splits(0).Columns(18).FooterStyle:id=122,.parent=13,.alignment=2"
         _StyleDefs(113) =   "Splits(0).Columns(18).EditorStyle:id=123,.parent=15"
         _StyleDefs(114) =   "Splits(0).Columns(19).Style:id=128,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(115) =   "Splits(0).Columns(19).HeadingStyle:id=125,.parent=12,.alignment=2"
         _StyleDefs(116) =   "Splits(0).Columns(19).FooterStyle:id=126,.parent=13,.alignment=2"
         _StyleDefs(117) =   "Splits(0).Columns(19).EditorStyle:id=127,.parent=15"
         _StyleDefs(118) =   "Named:id=29:Normal"
         _StyleDefs(119) =   ":id=29,.parent=0,.alignment=2"
         _StyleDefs(120) =   "Named:id=30:Heading"
         _StyleDefs(121) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(122) =   ":id=30,.wraptext=-1"
         _StyleDefs(123) =   "Named:id=31:Footing"
         _StyleDefs(124) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(125) =   "Named:id=32:Selected"
         _StyleDefs(126) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(127) =   "Named:id=33:Caption"
         _StyleDefs(128) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(129) =   "Named:id=34:HighlightRow"
         _StyleDefs(130) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(131) =   "Named:id=35:EvenRow"
         _StyleDefs(132) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(133) =   "Named:id=36:OddRow"
         _StyleDefs(134) =   ":id=36,.parent=29"
         _StyleDefs(135) =   "Named:id=143:RecordSelector"
         _StyleDefs(136) =   ":id=143,.parent=30"
         _StyleDefs(137) =   "Named:id=146:FilterBar"
         _StyleDefs(138) =   ":id=146,.parent=29"
      End
   End
End
Attribute VB_Name = "frmSWC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const SYNCHRONIZE = &H100000
Const WAIT_TIMEOUT = &H102&

Private Declare Function OpenProcess Lib "Kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function CloseHandle Lib "Kernel32" (ByVal hObject As Long) As Long
Private Declare Function WaitForSingleObject Lib "Kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

Public sReportText As String
Private sSQL_Shot As String
Private Const MAXTABS = 6
Private Const TBWIDTH1 = 9015
Private Const TBWIDTH2 = 9015
Private Const NOLITHTEXT = "<no lithologies>"
Private Const ANYLITHTEXT = "<any lithology>"
Private Const ANYQUALTEXT = "<any qualifier>"
Private Const NODESCRIPTIONTEXT = ""
Private Const ASABOVETEXT = "as above"
Private bAllowEditing As Boolean            ' This form is used for editing (not just display)
Private dDate As Date                       ' Date of current cutting
'Public lCurrentLoggingSuite As Long         ' Currentlogging suite.
Public lcurrentshot As Long                 ' Current SWC Shot Seq
Public lCurrentSWCRun As String
Private Retval As Integer
Public bInsertSWCShot As Boolean
Private bFirstTime As Boolean               ' = not(any existing cuttings)
Private iNTabs As Integer                   ' Number of tabs for this cutting
Private bEditTab As Boolean                 ' Are we editing a lith tab?
Private bLithologyNeedsValidation As Boolean ' Has the current lithology has been changed?
Private bCurrentlyValidating As Boolean     ' Are we currently validating a tab?
Private bIgnoreRowChange As Boolean         ' Should the dbg RowChange be ignored?
Private bIgnoreAutoTextClick As Boolean     ' Should the autotext check be ignored?
Private bIgnoreUpdates As Boolean           ' Should general updates be allowed?
Private bNewQuery As Boolean                ' There is a new query ready to be activated
Private sOldSql As String                   ' record source sql string
'Private bFirstGotFocus As Boolean          ' Has the form had the focus before?
Private bForcingAddCutting As Boolean       ' Are we forcing the user to add a cutting?
Private Q1 As String, Q2 As String, Q3 As String    ' These are the strings relating to
Private Q4 As String, Q5 As String, Q6 As String    ' the last valid query
Private Q7 As String, Q8 As String
Private OldPC As Integer

Private CancelOK As Boolean
Public rsFound As ADODB.Recordset               'Automatic abbreviation filler
Private rsLitho_Dictionary As ADODB.Recordset   'translates lithology codes
Private bEditOK As Boolean

Dim cFirstRow As Variant                        'current first visible grid row
Dim cLeftCol As Integer                         'current leftmost grid column

Dim rs_Shots As ADODB.Recordset, rs_SWCLithologies As ADODB.Recordset

Private lCurrentLoggingSuite As String


'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim DataChanged As Boolean
Dim iCurrentLith As Integer
Dim xLith(5) As XArrayDB
Dim xLithQual(5) As XArrayDB
Dim xQLith As XArrayDB
Dim xQQual As XArrayDB

Public sRunSeq As String
Public sLogSeq As String

Private Function DeleteRow(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, index As Long
    Dim j As Integer

' Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
    
    rs_Shots.AbsolutePosition = index
    
    
 '  delete dependent lithologies
    Set rs_SWCLithologies = rs_Shots.Fields("Lithologies").value
    Do While Not rs_SWCLithologies.EOF
      rs_SWCLithologies.Delete
      rs_SWCLithologies.MoveNext
    Loop
       
    RWEB_Open
    Set rs_SWCLithologies.ActiveConnection = cnRweb
    rs_SWCLithologies.UpdateBatch
    Set rs_SWCLithologies.ActiveConnection = Nothing
         
    rs_Shots.Delete
    Set rs_Shots.ActiveConnection = cnRweb
    rs_Shots.UpdateBatch
    Set rs_Shots.ActiveConnection = Nothing
    RWEB_Close
   
    dbgShots.DataChanged = False
    
    DeleteRow = True
    
' Calibrate scroll bars based on new dataset size
    dbgShots.ApproxCount = MaxRow
    
exit_function:
   RWEB_Close
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
  Resume exit_function
  
End Function


Private Sub DoBatchUpdate()

    On Error GoTo err_handler
  
    If bWriteOK And modMain.blnWritePSWC And DataChanged Then
        RWEB_Open
        Set rs_Shots.ActiveConnection = cnRweb
        rs_Shots.UpdateBatch
        Set rs_Shots.ActiveConnection = Nothing
        If rs_SWCLithologies.State = adStateOpen Then
            Set rs_SWCLithologies.ActiveConnection = cnRweb
            rs_SWCLithologies.UpdateBatch
            Set rs_SWCLithologies.ActiveConnection = Nothing
        End If
        RWEB_Close
        DataChanged = False
    End If
    
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
    Resume exit_sub
                
    
End Sub

Private Function GetNewBookmark() As Variant

  Dim iNextSeq As Long
  Dim NewSWCAuto As String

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
'   On Error Resume Next
'   rs_Shots.MoveLast
'   On Error GoTo err_handler
'   If Not rs_Shots.EOF Then
'     iNextSeq = rs_Shots![Seq] + 1
'   Else
'     iNextSeq = 1
'   End If
    
    rs_Shots.AddNew
    
On Error Resume Next
TryAgain:
  NewSWCAuto = CreateGUID
  rs_Shots![SWCAuto] = NewSWCAuto
  If Err.Number = -2147217887 Then
    Err.Clear
    GoTo TryAgain
  End If
On Error GoTo err_handler
    
'   rs_Shots![HoleId] = HoleId
'   rs_Shots![Seq] = iNextSeq
    rs_Shots![WRAuto] = lCurrentSWCRun
    rs_Shots.Update
'
' Calibrate the scroll bars based on the new dataset
' size.
    dbgShots.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function
      
End Function

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
   Dim index As Long, bm As Variant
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
        bm = rs_Shots.Bookmark
        On Error GoTo err_handler
        
        rs_Shots.AbsolutePosition = index
     
        Select Case Col
            Case 0
              GetUserData = rs_Shots!Shot_Number
            Case 1
              GetUserData = rs_Shots!SWC_Number
            Case 2
              Set fld = rs_Shots.Fields("SWC_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 3
              GetUserData = rs_Shots![FTAuto]
            Case 4
              GetUserData = rs_Shots!Bullet_Type
            Case 5
              GetUserData = rs_Shots!Ring_Size
            Case 6
              Set fld = rs_Shots.Fields("Charge_Size")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 7
              GetUserData = rs_Shots!Charge_Type
            Case 8
              GetUserData = rs_Shots![GR]
            Case 9
              Set fld = rs_Shots.Fields("Sonic_Delta_t")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
            Case 10
              Set fld = rs_Shots.Fields("Caliper_Size")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              End If
            Case 11
              GetUserData = rs_Shots!Expected_Lithology
            Case 12
              GetUserData = rs_Shots![Summary]
            Case 13
              GetUserData = rs_Shots!Shot_Type
            Case 14
              Set fld = rs_Shots.Fields("Wire_Length")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              End If
            Case 15
              Set fld = rs_Shots.Fields("Tension_Pull")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 16
              GetUserData = rs_Shots![result]
            Case 17
              Set fld = rs_Shots.Fields("Recovery_Length")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              End If
            Case 18
              GetUserData = rs_Shots!Recovery_Quality
            Case 19
              GetUserData = rs_Shots![Comments]
            Case Else
            ' this should not have happened!
        End Select
        
        On Error Resume Next
        rs_Shots.Bookmark = bm
        
    End If
    
    
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserDdata"
   End If
   Resume exit_function
  
End Function

Public Sub Initialise(bEdit As Boolean)
' bEdit = TRUE ;    Allow cuttings/liths to be edited
' bEdit = FALSE;    Don't allow cuttings/liths to be edited
'                   (when adding to reports, ferinstance)
Dim iWidth As Integer
Dim i As Integer
Dim icount As Integer
Dim ColIndex As Variant
Dim X As Integer
Dim cItem As TrueDBGrid80.ValueItem

    On Error GoTo err_handler

    dbgShots.Height = frameCuttings.Height - dbgShots.Top - (Screen.TwipsPerPixelY * 8) '3015
    dbgShots.Splits(0).ScrollBars = dbgAutomatic
 '  Set SWC Shots Frame Properties
    frameCuttings.Caption = "SWC Shots"
    frameCuttings.ForeColor = &H12&
                    
   'Call SetupResult(lstLists(20))
   'Call SetupRecovery(lstLists(22))
   'Call SetupFormationTops(lstLists(7))
    
  ' Setup all lithology tabs
    For i = 0 To MAXTABS - 1
        'cmbLith(i).Clear
        InitGridCombo dbLith(i)
        'cmbLithQual(i).Clear
        InitGridCombo dbLithQual(i)
        
        cmbPC(i).Clear
        cmbFluorescencePc(i).Clear                      ' Added By PB on the 23/7/97
    '   Call SetupLithologyCombo(cmbLith(i))     ' set up separately,
    '   Call SetupLithQualCombo(cmbLithQual(i))  ' below
        cmbPC(i).AddItem "Total"
        Call SetupPCCombo(cmbPC(i))
        Call SetupFluorescencePC(cmbFluorescencePc(i))  ' Added By PB on the 23/7/97
        
        ' ** BUGFIX ** Ensure that all tabs aren't invisible
        If i = 0 Then
            tabLithology.TabVisible(0) = True
        Else
            tabLithology.TabVisible(i) = False
        End If
    Next i
    
    InitGridCombo dbQQual
    InitGridCombo dbQLith
 
 '  setup lithology combos
 '  filter on lithology
    rsLitho_Dictionary.Filter = "Litho_Type_Id = 4 or Litho_Type_Id = 40"
    'For i = 0 To MAXTABS - 1
    '   rsLitho_Dictionary.MoveFirst
    '   cmbLith(i).Column() = rsLitho_Dictionary.GetRows
    'Next
    
    Set cItem = New TrueDBGrid80.ValueItem
    
    rsLitho_Dictionary.MoveFirst
    Do While Not rsLitho_Dictionary.EOF
        cItem.value = rsLitho_Dictionary!Litho_ID
        cItem.DisplayValue = rsLitho_Dictionary!Long_Desc
        
        For i = 0 To MAXTABS - 1
            dbLith(i).Columns(0).ValueItems.Add cItem
        Next
        
        dbQLith.Columns(0).ValueItems.Add cItem
        
        rsLitho_Dictionary.MoveNext
    Loop
    
    'cmbQLith.Clear
    'rsLitho_Dictionary.MoveFirst
    'cmbQLith.Column() = rsLitho_Dictionary.GetRows
    
 '  setup Lithology_Qualifier combos
 '  filter on Lithology_Qualifier
    rsLitho_Dictionary.Filter = "Litho_Type_Id = 38"
    'For i = 0 To MAXTABS - 1
    '   rsLitho_Dictionary.MoveFirst
    '   cmbLithQual(i).Column() = rsLitho_Dictionary.GetRows
    'Next
    
    Set cItem = New TrueDBGrid80.ValueItem
    
    rsLitho_Dictionary.MoveFirst
    Do While Not rsLitho_Dictionary.EOF
        cItem.value = rsLitho_Dictionary!Litho_ID
        cItem.DisplayValue = rsLitho_Dictionary!Long_Desc
        
        For i = 0 To MAXTABS - 1
            dbLithQual(i).Columns(0).ValueItems.Add cItem
        Next
        
        dbQQual.Columns(0).ValueItems.Add cItem
        
        rsLitho_Dictionary.MoveNext
    Loop
    
    'cmbQQual.Clear
    'rsLitho_Dictionary.MoveFirst
    'cmbQQual.Column() = rsLitho_Dictionary.GetRows
    
    For i = 0 To MAXTABS - 1
        Set xLith(i) = New XArrayDB
        xLith(i).ReDim 0, 0, 0, 0
        Set dbLith(i).Array = xLith(i)
        dbLith(i).ReBind
    
        Set xLithQual(i) = New XArrayDB
        xLithQual(i).ReDim 0, 0, 0, 0
        Set dbLithQual(i).Array = xLithQual(i)
        dbLithQual(i).ReBind
    Next
    
    
        
  ' Setup the Query frame
    cItem.value = ANYLITHTEXT
    cItem.DisplayValue = ANYLITHTEXT
    
    cmbQPC.Clear
    'cmbQLith.AddItem ANYLITHTEXT
    'cmbQLith.Text = ANYLITHTEXT
    dbQLith.Columns(0).ValueItems.Add cItem
    
    Set xQLith = New XArrayDB
    xQLith.ReDim 0, 0, 0, 0
    xQLith(0, 0) = ANYLITHTEXT
    Set dbQLith.Array = xQLith
    dbQLith.ReBind
    
    cItem.value = ANYQUALTEXT
    cItem.DisplayValue = ANYQUALTEXT
    
    'cmbQQual.AddItem ANYQUALTEXT
    'cmbQQual.Text = ANYQUALTEXT
    cItem.value = ANYQUALTEXT
    cItem.DisplayValue = ANYQUALTEXT
    dbQQual.Columns(0).ValueItems.Add cItem
    
    Set xQQual = New XArrayDB
    xQQual.ReDim 0, 0, 0, 0
    xQQual(0, 0) = ANYQUALTEXT
    Set dbQQual.Array = xQQual
    dbQQual.ReBind
    
    cmbQPC.Text = "0"
    cmbQpc2.Text = "0"
  ' Call SetupLithologyCombo(cmbQLith)
  ' Call SetupLithQualCombo(cmbQQual)
    Call SetupPCCombo(cmbQPC)
    Call SetupPCCombo(cmbQpc2)
    cmbQPCOperator.Clear
    cmbQPCOperator2.Clear
    cmbQPCOperator.AddItem "greater than"
    cmbQPCOperator.AddItem "equal to"
    cmbQPCOperator.AddItem "less than"
    cmbQPCOperator.Text = "greater than"
    cmbQPCOperator2.AddItem "greater than"
    cmbQPCOperator2.AddItem "equal to"
    cmbQPCOperator2.AddItem "less than"
    cmbQPCOperator2.Text = "greater than"
    txtQTop.Text = "0"
    txtQBottom.Text = ""
    bNewQuery = False
    btnQuery.Enabled = bNewQuery
    Q1 = txtQTop.Text
    Q2 = txtQBottom.Text
    Q3 = dbQQual.Text
    Q4 = dbQLith.Text
    Q5 = cmbQPCOperator.Text
    Q6 = cmbQPC.Text
    Q7 = cmbQPCOperator2.Text
    Q8 = cmbQpc2.Text
    ' Initialise Booleans
    bAllowEditing = bEdit
    bEditTab = False
    bLithologyNeedsValidation = False
    bCurrentlyValidating = False
    bIgnoreRowChange = False
    bIgnoreAutoTextClick = False
    bIgnoreUpdates = False
 '  bFirstGotFocus = False
    bForcingAddCutting = False
    AddTabDisableControls (False)
    UpdateLithologies
    sReportText = ""
    
 '  Forces user to select from the list
    ColIndex = Array(3, 4, 5, 7, 11, 13, 16, 18)
    For X = 0 To 7
      dbgShots.Columns(X).DropDownList = True
    Next X
    
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Initialise"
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

    On Error GoTo err_handler
    
    Dim index As Long
    
' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData = False
    Else
      If rs_Shots.State = adStateOpen Then
       rs_Shots.AbsolutePosition = index
   '   rs_Shots.Edit
     
       Select Case Col
            Case 0
              rs_Shots!Shot_Number = IIf(Len(Userval) = 0, Null, Userval)
            Case 1
              rs_Shots!SWC_Number = IIf(Len(Userval) = 0, Null, Userval)
            Case 2
              Set fld = rs_Shots.Fields("SWC_Depth")
              rs_Shots.Fields("SWC_Depth").value = cu.storeY(stbl, fld.Name, Userval)
            Case 3
              rs_Shots![FTAuto] = IIf(Len(Userval) = 0, Null, Userval)
            Case 4
              rs_Shots!Bullet_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 5
              rs_Shots!Ring_Size = IIf(Len(Userval) = 0, Null, Userval)
            Case 6
              Set fld = rs_Shots.Fields("Charge_Size")
              rs_Shots.Fields("Charge_Size").value = cu.storeY(stbl, fld.Name, Userval)
            Case 7
              rs_Shots!Charge_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 8
              rs_Shots![GR] = IIf(Len(Userval) = 0, Null, Userval)
            Case 9
              Set fld = rs_Shots.Fields("Sonic_Delta_t")
              rs_Shots.Fields("Sonic_Delta_t").value = cu.storeY(stbl, fld.Name, Userval)
            Case 10
              Set fld = rs_Shots.Fields("Caliper_Size")
              rs_Shots.Fields("Caliper_Size").value = cu.storeY(stbl, fld.Name, Userval)
            Case 11
              rs_Shots!Expected_Lithology = IIf(Len(Userval) = 0, Null, Userval)
            Case 12
              rs_Shots![Summary] = IIf(Len(Userval) = 0, Null, Userval)
            Case 13
              rs_Shots!Shot_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 14
              Set fld = rs_Shots.Fields("Wire_Length")
              rs_Shots.Fields("Wire_Length").value = cu.storeY(stbl, fld.Name, Userval)
            Case 15
              Set fld = rs_Shots.Fields("Tension_Pull")
              rs_Shots.Fields("Tension_Pull").value = cu.storeY(stbl, fld.Name, Userval)
            Case 16
              rs_Shots![result] = IIf(Len(Userval) = 0, Null, Userval)
            Case 17
              Set fld = rs_Shots.Fields("Recovery_Length")
              rs_Shots.Fields("Recovery_Length").value = cu.storeY(stbl, fld.Name, Userval)
            Case 18
              rs_Shots!Recovery_Quality = IIf(Len(Userval) = 0, Null, Userval)
            Case 19
              rs_Shots![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            Case Else
            ' this should not have happened!
        End Select
      Else
         'MsgBox "closed"
         
      End If   'If rs_Shots.State = adStateOpen Then
      StoreUserData = True
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume exit_function
      
End Function
Private Sub UpdateLithologies()

' Updates the lithology tabs
    
On Error GoTo err_handler

     Dim lcurrentshot As String
     Dim sSql As String
     
'    Dim dDate As Date

    If rs_Shots.RecordCount = 0 Then
        ' No cuttings or lithologies
        Call NoLithologiestoDisplay
        ControlsChanged Me, False
        Exit Sub
    End If
   
    
    
    lcurrentshot = rs_Shots![SWCAuto]
        
    'dDate = rs_Shots![Date]
    
    
    
 '  sSQL = " SELECT SWC_Descriptions_Table.* FROM ((Wireline_Header_Table INNER JOIN Wireline_Run_Table " _
 '  & " ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN SWC_Shot_Table ON " _
 '  & " Wireline_Run_Table.WRAuto = SWC_Shot_Table.WRAuto) INNER JOIN SWC_Descriptions_Table ON " _
 '  & " SWC_Shot_Table.SWCAuto = SWC_Descriptions_Table.SWCAuto " _
 '  & " Where (((Wireline_Header_Table.[Well Sequence]) = " & WellID & ")" _
 '  & " And ((Wireline_Run_Table.WHAuto) = " & lCurrentLoggingSuite & ")" _
 '  & " And ((SWC_Shot_Table.WRAuto) = " & lCurrentSWCRun & ")" _
 '  & " And ((SWC_Descriptions_Table.SWCAuto) = " & lCurrentShot & "))" _
 '  & " ORDER BY SWC_Descriptions_Table.Sequence "
 '
 '  Set rs_SWCLithologies = db.OpenRecordset(sSQL, dbOpenDynaset)
 '
 '  On Error Resume Next
 '  rs_SWCLithologies.MoveLast
 '  On Error GoTo err_handler
    
    If (rs_SWCLithologies.RecordCount = 0) Then
        btnDeleteLith.Enabled = False
    Else
        If bAllowEditing And bWriteOK And modMain.blnWritePSWC Then
            btnDeleteLith.Enabled = True
        Else
            btnDeleteLith.Enabled = False
        End If
    End If
    
    SetupLithTabs
    ControlsChanged Me, False
    
   Call tabLithology_Click(tabLithology.Tab)
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateLithologies"
  Resume Next 'exit_sub
        
End Sub

Private Sub SetupCuttingsButtons()
    
   On Error GoTo err_handler
    
   btnOpsDiary.Enabled = modMain.blnReadMorningReport
   btnPaste.Enabled = bWriteOK And modMain.blnWritePSWC
    
   If rs_Shots.EOF Then
      ' No SWC
      btnDeleteShots.Enabled = False
      btnMoveShots.Enabled = False
      btnCopyShots.Enabled = False
      'btnEditShots.Enabled = False
      btnAddLith.Enabled = False
      btnDeleteLith.Enabled = False
      'btnInsertShot.Enabled = False
   Else
      'Some SWC
      If bAllowEditing Then
         btnDeleteShots.Enabled = bWriteOK And modMain.blnWritePSWC
         btnCopyShots.Enabled = bWriteOK And modMain.blnWritePSWC
         btnMoveShots.Enabled = bWriteOK And modMain.blnWritePSWC
         'btnEditShots.Enabled = True
         btnAddLith.Enabled = bWriteOK And modMain.blnWritePSWC
         btnDeleteLith.Enabled = bWriteOK And modMain.blnWritePSWC
         'btnInsertShot.Enabled = True
      Else
         btnDeleteShots.Enabled = False
         btnMoveShots.Enabled = False
         btnCopyShots.Enabled = False
         'btnEditShots.Enabled = False
         btnAddLith.Enabled = False
         btnDeleteLith.Enabled = False
         'btnInsertShot.Enabled = False
      End If
   End If
    
   If bAllowEditing Then
      cmdImportLAS.Enabled = bWriteOK And modMain.blnWritePSWC
   Else
      cmdImportLAS.Enabled = False
   End If
    
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SetupCuttingsButtons"
   Resume exit_sub
End Sub


Private Sub SetupPCCombo(c As Control)
    
    On Error Resume Next
    With c
        .AddItem "0"
        .AddItem "1"
        .AddItem "2"
        .AddItem "3"
        .AddItem "4"
        .AddItem "5"
        .AddItem "6"
        .AddItem "7"
        .AddItem "8"
        .AddItem "9"
        .AddItem "10"
        .AddItem "20"
        .AddItem "30"
        .AddItem "40"
        .AddItem "50"
        .AddItem "60"
        .AddItem "70"
        .AddItem "80"
        .AddItem "90"
        .AddItem "100"
    End With
End Sub
Private Sub SetupFluorescencePC(c As Control)
    
    On Error Resume Next
    With c
        .AddItem "0"
        .AddItem "Nil Dir"
        .AddItem "Trace"
        .AddItem "1"
        .AddItem "2"
        .AddItem "3"
        .AddItem "4"
        .AddItem "5"
        .AddItem "6"
        .AddItem "7"
        .AddItem "8"
        .AddItem "9"
        .AddItem "10"
        .AddItem "20"
        .AddItem "30"
        .AddItem "40"
        .AddItem "50"
        .AddItem "60"
        .AddItem "70"
        .AddItem "80"
        .AddItem "90"
        .AddItem "100"
    End With
End Sub
Private Sub AddTabDisableControls(b As Boolean)
    ' Enables/Disables controls when Add Tab is
    ' pressed
    ' TRUE = adding tab
    ' FALSE = allow all controls
   
   On Error GoTo err_handler
   
    Dim bTF As Boolean
    Dim OldbTF As Boolean
    Dim i As Integer
    
    bTF = Not (b)
    frameCuttings.Enabled = bTF
    frameQuery.Enabled = bTF
    
    ' The following are always off if editing isn't allowed
    If Not (bAllowEditing) Then
        OldbTF = bTF
        bTF = False
    End If
    btnAddShots.Enabled = IIf(bTF, bTF And bWriteOK And modMain.blnWritePSWC, bTF)
    btnEditShots.Enabled = bTF
    btnDeleteShots.Enabled = bTF
    btnMoveShots.Enabled = bTF
    btnCopyShots.Enabled = bTF
    btnAddLith.Enabled = bTF
    btnDeleteLith.Enabled = bTF
    If Not (bAllowEditing) Then
        bTF = OldbTF
    End If
    
    If bTF Then
        btnQuery.Enabled = bNewQuery
    Else
        btnQuery.Enabled = False
    End If
    btnReset.Enabled = bTF
    txtQTop.Enabled = bTF
    txtQBottom.Enabled = bTF
    dbQQual.Enabled = bTF
    dbQLith.Enabled = bTF
    cmbQPCOperator.Enabled = bTF
    cmbQPC.Enabled = bTF
    
    dbgShots.Enabled = bTF

    btnOK.Enabled = bTF

    bEditTab = b
    
'   disable previous screen tabs
    For i = 0 To iNTabs - 1
      tabLithology.TabEnabled(i) = bTF
    Next
    
    ' If there are no shots, then disable a few buttons
    If rs_Shots.EOF Then
        SetupCuttingsButtons
    End If
    
exit_sub:
  Exit Sub
   
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".AddTabDisableControls"
  Resume exit_sub
      

End Sub
Private Sub SetupLithTabs()
    
On Error GoTo err_handler
   
    Dim i As Integer
    Dim j As Integer
    Dim iPCSum As Integer
    Dim sQual As String
    Dim sQualifier As String
    Dim lBackColour As Long
    Dim bLocked As Boolean
    Dim N As Long
    
  ' Sets up the lithology tabs from rs_SWCLithologies recordset.  Assume
  ' only the first MAXTABS are relevant (!)
  ' Move to the first lithology
     
    On Error Resume Next
    rs_SWCLithologies.MoveFirst
    On Error GoTo err_handler
    
    bEditOK = bWriteOK And modMain.blnWritePSWC 'And HoleId = rs_Cuttings!HoleId
  
    i = 0
    iPCSum = 0
    If (rs_SWCLithologies.EOF) Then
      ' No lithologies to display
        NoLithologiestoDisplay
        Exit Sub
    End If
    
  ' Now fill the lithology tabs
    tabNoLithologies.Visible = True
    tabLithology.Visible = False
    i = 0
    Do While (Not (rs_SWCLithologies.EOF) And (i < MAXTABS))
        tabLithology.TabVisible(i) = True
        
        xLithQual(i)(0, 0) = ""
        If Not IsNull(rs_SWCLithologies.Fields("Lithology_Qualifier").value) Then
            xLithQual(i)(0, 0) = rs_SWCLithologies.Fields("Lithology_Qualifier").value
        End If
        dbLithQual(i).ReBind
        
        'sQual = ""
        'cmbLithQual(i).ListIndex = -1
        'If Not IsNull(rs_SWCLithologies!Lithology_Qualifier) Then
        '  For n = 0 To cmbLithQual(i).ListCount - 1
        '    If cmbLithQual(i).Column(2, n) = rs_SWCLithologies!Lithology_Qualifier Then
        '      cmbLithQual(i).ListIndex = n
        '      Exit For
        '    End If
        '  Next
        'End If
        
        xLith(i)(0, 0) = ""
        If Not IsNull(rs_SWCLithologies.Fields("Lithology").value) Then
            xLith(i)(0, 0) = rs_SWCLithologies.Fields("Lithology").value
        End If
        dbLith(i).ReBind
        
        'cmbLith(i).ListIndex = -1
        'If Not IsNull(rs_SWCLithologies![Lithology]) Then
        '  For n = 0 To cmbLith(i).ListCount - 1
        '    If cmbLith(i).Column(2, n) = rs_SWCLithologies![Lithology] Then
        '      cmbLith(i).ListIndex = n
        '      Exit For
        '    End If
        '  Next
        'End If
            
       
          
        If Not IsNull(rs_SWCLithologies!Lithology_PC) Then
          cmbPC(i).Text = rs_SWCLithologies!Lithology_PC
        Else
          cmbPC(i).Text = ""
        End If
        If rs_SWCLithologies!Fluorescence_PC = 0.1 Then
            cmbFluorescencePc(i).Text = "Trace"
        ElseIf rs_SWCLithologies!Fluorescence_PC = -1 Then
            cmbFluorescencePc(i).Text = "Nil Dir"
        Else
            If (Not IsNull(rs_SWCLithologies!Fluorescence_PC)) Then
              cmbFluorescencePc(i).Text = rs_SWCLithologies!Fluorescence_PC
            Else
              cmbFluorescencePc(i).Text = ""
            End If
        End If
        If Not IsNull(rs_SWCLithologies!Lithology_PC) Then
          iPCSum = iPCSum + rs_SWCLithologies!Lithology_PC
        End If
        
        UpdateTabCaption i
        
        txtDescription(i).Text = "" & rs_SWCLithologies![Descriptions]
        txtFluorescence(i).Text = "" & rs_SWCLithologies![Fluorescence]
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        SetTabStatus (i)
        If bAllowEditing Then
            lBackColour = IIf(bEditOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
            bLocked = IIf(bEditOK, False, True)
            dbLithQual(i).Columns(0).BackColor = lBackColour
            dbLithQual(i).Columns(0).Locked = bLocked
            dbLith(i).Columns(0).BackColor = lBackColour
            dbLith(i).Columns(0).Locked = bLocked
            cmbPC(i).BackColor = lBackColour
            cmbPC(i).Locked = bLocked
            cmbFluorescencePc(i).BackColor = lBackColour
            cmbFluorescencePc(i).Locked = bLocked
            txtDescription(i).Width = TBWIDTH2
            txtFluorescence(i).Width = TBWIDTH2
            'btnAddReport(i).Visible = False
'            btnAddReportB(i).Visible = False
            chkAutoText(i).Enabled = bEditOK
            dbLith(i).Enabled = bEditOK
            dbLithQual(i).Enabled = bEditOK
            cmbPC(i).Enabled = bEditOK
            cmbFluorescencePc(i).Enabled = bEditOK         'Modified by PB on the 23/7/97; by DF-J on 01/01/01
            txtDescription(i).Locked = bLocked
            txtFluorescence(i).Locked = bLocked
            txtDescription(i).BackColor = lBackColour
            txtFluorescence(i).BackColor = lBackColour
            chkAutoText(i).Enabled = bEditOK
        Else
            txtDescription(i).Width = TBWIDTH1
            txtFluorescence(i).Width = TBWIDTH1
            'btnAddReport(i).Visible = True
'            btnAddReportB(i).Visible = True
            chkAutoText(i).Enabled = False
            dbLith(i).Enabled = False
            dbLithQual(i).Enabled = False
            cmbPC(i).Enabled = False
            cmbFluorescencePc(i).Enabled = False        'Modified by PB on the 23/7/97
            txtDescription(i).Locked = True
            txtFluorescence(i).Locked = True
            txtDescription(i).BackColor = lBackColour
            txtFluorescence(i).BackColor = lBackColour
            chkAutoText(i).Enabled = False
        End If
        i = i + 1
        rs_SWCLithologies.MoveNext
    Loop
    iNTabs = i
    ' Clear left-over tabs
    For i = iNTabs To MAXTABS - 1
        dbLith(i).Columns(0).value = ""
        dbLithQual(i).Columns(0).value = ""
        cmbPC(i).Text = ""
        cmbFluorescencePc(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        tabLithology.TabVisible(i) = False
        If bAllowEditing Then
            txtDescription(i).Width = TBWIDTH2
            txtFluorescence(i).Width = TBWIDTH2
'            btnAddReportB(i).Visible = False
        Else
            txtDescription(i).Width = TBWIDTH1
            txtFluorescence(i).Width = TBWIDTH1
'            btnAddReportB(i).Visible = True
        End If
        
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
'         chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
'         btnAddReport(i).Enabled = False
         cmbFluorescencePc(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
'         btnAddReportB(i).Enabled = False
         chkAutoText(i).Enabled = False
        
    Next i
    
    btnAddLith.Enabled = (bWriteOK And modMain.blnWritePSWC) And (rs_SWCLithologies.RecordCount < MAXTABS)
    UpdateSumTotal
    
    tabLithology.Visible = True
    tabNoLithologies.Visible = False
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetupLithTabs"
  Resume Next 'exit_sub
            
End Sub

Private Sub NoLithologiestoDisplay()
    Dim i As Integer
    
    On Error GoTo err_handler
    
    tabNoLithologies.Visible = True
    tabLithology.Visible = False
    btnDeleteLith.Enabled = False

    iNTabs = 0
    For i = 0 To MAXTABS - 1
        If i = 0 Then
            tabLithology.TabVisible(i) = True
        Else
            tabLithology.TabVisible(i) = False
        End If
        dbLith(i).Columns(0).value = ""
        dbLithQual(i).Columns(0).value = ""
        cmbPC(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
    Next
    UpdateSumTotal
      
exit_sub:
  Exit Sub
   
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".NoLithologiestoDisplay"
  Resume exit_sub
          
End Sub
Private Function UpdateSumTotal(Optional iIgnoreThis) As Integer
    
    Dim ipc As Integer
    Dim bDontAddAll As Boolean
    
    On Error GoTo err_handler
    
    If rs_Shots.EOF Or dbgShots.AddNewMode <> dbgNoAddNew Then
        ' No cuttings
        txtTotal.Caption = ""
        UpdateSumTotal = 0
        Exit Function
    End If
    
    ' Sum PCs for all lithologies
  ' Move to the first lithology
    On Error Resume Next
        rs_SWCLithologies.MoveFirst
    On Error GoTo err_handler
    If IsMissing(iIgnoreThis) Then
        bDontAddAll = False
    Else
        bDontAddAll = True
    End If
    
    ipc = 0
    If rs_SWCLithologies.State = adStateOpen Then
      Do While Not (rs_SWCLithologies.EOF)
          If Not (bDontAddAll) Then
              ipc = ipc + CInt(rs_SWCLithologies!Lithology_PC)
          ElseIf ((rs_SWCLithologies![Seq] - 1) <> Int(iIgnoreThis)) Then
              ipc = ipc + CInt(rs_SWCLithologies!Lithology_PC)
          End If
          rs_SWCLithologies.MoveNext
      Loop
    End If
    
    On Error Resume Next
    rs_SWCLithologies.MoveFirst
    
    ' Put this sum on the form
    If Not (bDontAddAll) Then
        txtTotal.Caption = "(Total = " & Trim(Int(ipc)) & "%)"
        If Int(ipc) = 100 Then
            txtTotal.ForeColor = &H8000&
        Else
            txtTotal.ForeColor = &HC0&
        End If
    End If
    
    UpdateSumTotal = Int(ipc)
      
exit_function:
  Exit Function
  
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateSumTotal"
  Resume exit_function
      
End Function
Private Sub btnAddLith_Click()
  ' Adds a lithology.  Lithology is validated by
  ' pressing OK and deleted by hitting CANCEL
    
    On Error GoTo err_handler
    
    Dim sMsg As String
    Dim i As Integer
    
    If rs_Shots.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
  ' Lithology validates OK...
  
  ' Maximum lithologies yet?
    If (iNTabs >= MAXTABS) Then
        sMsg = "Can't have more than " _
        & Str$(MAXTABS) & " lithologies"
        i = MsgBox(sMsg, vbExclamation + vbOKOnly, "Can't Add Tab")
        Exit Sub
    End If
  
  ' Add the new tab
    tabNoLithologies.Visible = False
    tabLithology.Visible = True
    tabLithology.TabVisible(iNTabs) = True
    tabLithology.Tab = iNTabs
    tabLithology.Caption = "New Lithology"
    chkAutoText(iNTabs).value = CHECKED
    btnLithOK(iNTabs).Visible = True
    btnLithCancel(iNTabs).Visible = True
    
  ' Clear the previous contents
    dbLith(iNTabs).Columns(0).value = ""
    dbLithQual(iNTabs).Columns(0).value = ""
    cmbPC(iNTabs).Text = ""
    cmbFluorescencePc(iNTabs).Text = 0
    txtDescription(iNTabs).Text = ""
    txtFluorescence(iNTabs).Text = ""
    tabLithology.TabPicture(iNTabs) = Nothing
    ControlsChanged Me, True
    
       
   ' Only the tabs OK and Cancel buttons are enabled
   AddTabDisableControls (True)
   
   dbLithQual(iNTabs).Enabled = dbLithQual(iNTabs).Visible
   dbLith(iNTabs).Enabled = dbLith(iNTabs).Visible
   cmbPC(iNTabs).Enabled = cmbPC(iNTabs).Visible
'   chkUseDescription(iNTabs).Enabled = chkUseDescription(iNTabs).Visible
   btnLithOK(iNTabs).Enabled = btnLithOK(iNTabs).Visible
   btnLithCancel(iNTabs).Enabled = btnLithCancel(iNTabs).Visible
   txtDescription(iNTabs).Enabled = txtDescription(iNTabs).Visible
'   btnAddReport(iNTabs).Enabled = btnAddReport(iNTabs).Visible
   cmbFluorescencePc(iNTabs).Enabled = cmbFluorescencePc(iNTabs).Visible
   chkAutoText(iNTabs).Enabled = chkAutoText(iNTabs).Visible
   txtFluorescence(iNTabs).Enabled = txtFluorescence(iNTabs).Visible
'   btnAddReportB(iNTabs).Enabled = btnAddReportB(iNTabs).Visible
   
   dbLith(iNTabs).SetFocus
     
exit_sub:
  Exit Sub
   
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAddLith_Click"
  Resume exit_sub
      
End Sub








Private Sub btnAddShots_Click()
'MM 22/02/01
'    Dim rsClone As DAO.Recordset
'    Dim bNoPrevious As Boolean
'    Dim lNextSeq, lHeaderSequence As Long
'    Dim sSQL As String
'    On Error Resume Next
'
'  ' Add Shots
'    If bInsertSWCShot = True Then
'        frmSWCShotsAE.InitialiseInsert
'    Else
'        frmSWCShotsAE.InitialiseAdd
'    End If
'  ' Set initial textboxes here
''   Set rsClone = dsCuttings.Recordset.Clone
'    If dsShots.Recordset.EOF Then
'        bNoPrevious = True
'    End If
'
'    Set rsClone = Workspaces(0).OpenDatabase(sdbpathname).OpenRecordset("SELECT SWC_Shot_Table.* FROM (Wireline_Header_Table INNER JOIN " _
'    & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = " _
'    & " Wireline_Run_Table.WHAuto) INNER JOIN SWC_Shot_Table ON " _
'    & " Wireline_Run_Table.WRAuto = SWC_Shot_Table.WRAuto " _
'    & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
'    & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
'    & " AND ((SWC_Shot_Table.WRAuto)= " & lCurrentSWCRun & "))" _
'    & " ORDER BY SWC_Shot_Table.SWC_Number")
''
'
'    If rsClone.EOF Then
'        lSequence = 1
'    Else
'        rsClone.MoveLast
'        lSequence = rsClone![Sequence] + 1
'    End If
'
'    If Not (bNoPrevious) Then
'        ' Get data from Current Shot - there's at least one shot
'        frmSWCShotsAE.txtSWCShotNumber.Text = rsClone!Shot_Number + 1
'        frmSWCShotsAE.txtSWCNumber.Text = rsClone!SWC_Number + 1
'        frmSWCShotsAE.txtSWCDepth.Text = ""
'        frmSWCShotsAE.txtSWCComments.Text = ""
'    Else
'        ' this is the first shot when added to the dataset
'        frmSWCShotsAE.txtSWCShotNumber.Text = "1"
'        frmSWCShotsAE.txtSWCNumber.Text = "1"
'        frmSWCShotsAE.txtSWCDepth.Text = ""
'        frmSWCShotsAE.txtSWCComments.Text = ""
'    End If
'    Set rsClone = Nothing
'
'    ' Show the form
'    frmSWCShotsAE.Show vbModal
'
'    If frmSWCShotsAE.RetVal = OK Then
'        ' Add the data in here
'
'        ' First get the next sequence number
'        sSQL = "SELECT * FROM SWC_Shot_Table WHERE [Well Sequence] = " _
'          & Str$(WellID) & " AND [Header Sequence] = " & Str$(lCurrentLoggingSuite) _
'          & " AND [Run Sequence] = " & lCurrentSWCRun & " ORDER BY [Sequence]"
'        Set rsClone = Workspaces(0).OpenDatabase(sdbpathname).OpenRecordset(sSQL)
'        If rsClone.EOF Then
'            lNextSeq = 1
'        Else
'            On Error Resume Next
'                rsClone.MoveLast
'                lNextSeq = rsClone![Sequence] + 1
'            On Error GoTo 0
'        End If
'        ' Create the record
'        rs_Shots.AddNew
'        rs_Shots![WRAuto] = lCurrentSWCRun
'        rs_Shots![well sequence] = Str$(WellID)
'        rs_Shots![Header Sequence] = lCurrentLoggingSuite
'        rs_Shots![Run Sequence] = lCurrentSWCRun
'        rs_Shots![Sequence] = lNextSeq
'        rs_Shots!Shot_Number = frmSWCShotsAE.txtSWCShotNumber.Text
'        rs_Shots!SWC_Number = frmSWCShotsAE.txtSWCNumber.Text
'        rs_Shots!SWC_Depth = frmSWCShotsAE.txtSWCDepth.Text
'        rs_Shots![Comments] = frmSWCShotsAE.txtSWCComments.Text
'        rs_Shots!Bullet_Type = frmSWCShotsAE.cmbBulletType.Text
'        rs_Shots!Ring_Size = frmSWCShotsAE.cmbRingSize.Text
'        rs_Shots!Charge_Type = frmSWCShotsAE.txtSWCChargeType.Text
'        rs_Shots!Charge_Size = Val(frmSWCShotsAE.txtSWCChargeSize.Text)
'        rs_Shots!Wire_Length = Val(frmSWCShotsAE.txtSWCWireLength.Text)
'        rs_Shots![Formation] = frmSWCShotsAE.cmbFormations.Text
'        rs_Shots!Expected_Lithology = frmSWCShotsAE.cmbExpectedLithology.Text
'        rs_Shots!Shot_Type = frmSWCShotsAE.cmbShotType.Text
'        rs_Shots![GR] = Val(frmSWCShotsAE.txtSWCGR.Text)
'        rs_Shots!Sonic_Delta_t = Val(frmSWCShotsAE.txtSWCSonic.Text)
'        rs_Shots!Caliper_Size = Val(frmSWCShotsAE.txtSWCHoleSize.Text)
'        rs_Shots!Tension_Pull = Val(frmSWCShotsAE.txtSWCTensionPull.Text)
'        rs_Shots!Recovery_Length = Val(frmSWCShotsAE.txtSWCRecoveryLength.Text)
'        rs_Shots!Recovery_Quality = frmSWCShotsAE.cmbRecoveryQuality.Text
'        rs_Shots![result] = frmSWCShotsAE.cmbResult.Text
'        On Error Resume Next
'            dsShots.Recordset.Update
'            dsShots.Refresh
'            dsShots.Recordset.FindFirst "Sequence = " & Str$(lNextSeq)
'        On Error GoTo 0
'        Set rsClone = Nothing
'
'    ElseIf frmSWCShotsAE.RetVal = Cancel Then
'        ' User has pressed cancel.  IF there are no
'        ' SWC already, then dump the screen
'        If dsShots.Recordset.EOF Then
'            Hide
'        End If
'        Exit Sub
'    End If
'    ' Enable buttons
'    SetupCuttingsButtons
'endSub:
'
End Sub


Private Sub btnCopyShots_Click()
   
    On Error GoTo 0 'err_handler
    
    Dim sSql As String
    Dim iNextSeq As Long
    Dim fLastShotNumber As Double
    Dim rsClone As ADODB.Recordset
    Dim bLastRecord As Boolean
    Dim fLastSWCNumber As Double
    Dim lcurrentshot As String
    Dim rpos As Long
    Dim NewSWCAuto As String
    Dim bm As Variant
       
    ' Ignore this if no record is selected
    If rs_Shots.EOF Then
        Exit Sub
    End If
    
        
'   update any pending edits
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        iCurrentLith = tabLithology.Tab
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
    
    Screen.MousePointer = vbHourglass
    
    lcurrentshot = rs_Shots.Fields("SWCAuto").value
    rpos = rs_Shots.AbsolutePosition
    bm = rs_Shots.Bookmark

    
    rs_Shots.Bookmark = bm
    lcurrentshot = rs_Shots.Fields("SWCAuto").value
    rpos = rs_Shots.AbsolutePosition
    rs_Shots.MoveLast
    bLastRecord = (rs_Shots.AbsolutePosition = rpos)
           
   'Get the Next Sequence Number.
 '  iNextSeq = rs_Shots.Fields("[Sequence] + 1
    fLastShotNumber = IIf(IsNull(rs_Shots.Fields("Shot_Number").value), 0, rs_Shots.Fields("Shot_Number").value)
    fLastSWCNumber = IIf(IsNull(rs_Shots.Fields("SWC_Number").value), 0, rs_Shots.Fields("SWC_Number").value)
    
      
  ' Copy the details of this cutting, changing the depths
    rs_Shots.AbsolutePosition = rpos
    Set rsClone = rs_Shots.Clone
    rsClone.Bookmark = rs_Shots.Bookmark
    rs_Shots.AddNew
             
On Error Resume Next
TryAgain:

        NewSWCAuto = CreateGUID
        rs_Shots.Fields("SWCAuto").value = NewSWCAuto
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAgain
        End If
     
On Error GoTo err_handler
    
    
    
'   rs_Shots![well sequence] = rsClone![well sequence]
'   rs_Shots![Header Sequence] = rsClone![Header Sequence]
'   rs_Shots![Run Sequence] = rsClone![Run Sequence]
    rs_Shots.Fields("WRAuto").value = rsClone.Fields("WRAuto").value
'   rs_Shots![Sequence] = iNextSeq
    rs_Shots.Fields("Shot_Number").value = fLastShotNumber + 1
    rs_Shots.Fields("SWC_Number").value = fLastSWCNumber + 1
    rs_Shots.Fields("SWC_Depth").value = cu.storeY("SWC_Shot_Table", "SWC_Depth", 9999.9) '9999.9
    rs_Shots.Fields("Bullet_Type").value = rsClone.Fields("Bullet_Type").value
    rs_Shots.Fields("Ring_Size").value = rsClone.Fields("Ring_Size").value
    rs_Shots.Fields("Charge_Size").value = rsClone.Fields("Charge_Size").value
    rs_Shots.Fields("GR").value = rsClone.Fields("GR").value
    rs_Shots.Fields("Sonic_Delta_t").value = rsClone.Fields("Sonic_Delta_t").value
    rs_Shots.Fields("Caliper_Size").value = rsClone.Fields("Caliper_Size").value
    rs_Shots.Fields("Expected_Lithology").value = rsClone.Fields("Expected_Lithology").value
    rs_Shots.Fields("Shot_Type").value = rsClone.Fields("Shot_Type").value
    rs_Shots.Fields("Wire_Length").value = rsClone.Fields("Wire_Length").value
    rs_Shots.Fields("Tension_Pull").value = rsClone.Fields("Tension_Pull").value
    rs_Shots.Fields("result").value = rsClone.Fields("result").value
    rs_Shots.Fields("Recovery_Length").value = rsClone.Fields("Recovery_Length").value
    rs_Shots.Fields("Recovery_Quality").value = rsClone.Fields("Recovery_Quality").value
    rs_Shots.Fields("Comments").value = ""
    rs_Shots.Fields("FTAuto").value = rsClone.Fields("FTAuto").value
    rs_Shots.Fields("Charge_Type").value = rsClone.Fields("Charge_Type").value
    rs_Shots.Fields("Summary").value = rsClone.Fields("Summary").value
    rs_Shots.Update
    
    
    RWEB_Open
    Set rs_Shots.ActiveConnection = cnRweb
    rs_Shots.UpdateBatch adAffectAllChapters
    Set rs_Shots.ActiveConnection = Nothing
    RWEB_Close
    
        
    rs_Shots.Bookmark = bm   'rs_Shots.LastModified
    Set rsClone = rs_Shots.Fields("Lithologies").value
    
    
  ' Copy all lithologies
  ' sSQL = "SELECT SWC_Descriptions_Table.* " _
  '   & " FROM ((Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
  '   & "Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN " _
  '   & " SWC_Shot_Table ON Wireline_Run_Table.WRAuto = SWC_Shot_Table.WRAuto) INNER JOIN " _
  '   & " SWC_Descriptions_Table ON SWC_Shot_Table.SWCAuto = SWC_Descriptions_Table.SWCAuto " _
  '   & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
  '   & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
  '   & " AND ((SWC_Shot_Table.WRAuto)= " & lCurrentSWCRun & ")" _
  '   & " AND ((SWC_Descriptions_Table.SWCAuto)= " & lCurrentShot & "))" _
  '   & " ORDER BY SWC_Descriptions_Table.[Sequence]"
  ' Debug.Print sSQL
       
  ' Set rsClone = db.OpenRecordset(sSQL, dbOpenForwardOnly)
    
    Do While Not (rsClone.EOF)
      rs_SWCLithologies.AddNew
      
      On Error Resume Next
TryAndTryAgain:

      rs_SWCLithologies.Fields("SWCDAuto").value = CreateGUID
      If Err.Number = -2147217887 Then
        Err.Clear
        GoTo TryAndTryAgain
      End If
     
      On Error GoTo err_handler
      
      
      
  '   rs_SWCLithologies![well sequence] = rsClone![well sequence]
  '   rs_SWCLithologies![Header Sequence] = rsClone![Header Sequence]
  '   rs_SWCLithologies![Run Sequence] = rsClone![Run Sequence]
  '   rs_SWCLithologies![Shot Sequence] = iNextSeq
      rs_SWCLithologies.Fields("SWCAuto").value = NewSWCAuto
      rs_SWCLithologies.Fields("Seq").value = rsClone.Fields("Seq").value
      rs_SWCLithologies.Fields("Lithology").value = rsClone.Fields("Lithology").value
      rs_SWCLithologies.Fields("Lithology_Qualifier").value = rsClone.Fields("Lithology_Qualifier").value
      rs_SWCLithologies.Fields("Lithology_PC").value = rsClone.Fields("Lithology_PC").value
      rs_SWCLithologies.Fields("Fluorescence_PC").value = rsClone.Fields("Fluorescence_PC").value
      If bLastRecord Then
        If (rsClone.Fields("Descriptions").value = NODESCRIPTIONTEXT) Then
          rs_SWCLithologies.Fields("Descriptions").value = NODESCRIPTIONTEXT
        Else
          rs_SWCLithologies.Fields("Descriptions").value = ASABOVETEXT
        End If
        If (rsClone.Fields("Fluorescence").value = NODESCRIPTIONTEXT) Then
          rs_SWCLithologies.Fields("Fluorescence").value = NODESCRIPTIONTEXT
        Else
          rs_SWCLithologies.Fields("Fluorescence").value = Empty
        End If
      Else
        rs_SWCLithologies.Fields("Descriptions").value = rsClone.Fields("Descriptions").value
        rs_SWCLithologies.Fields("Fluorescence").value = rsClone.Fields("Fluorescence").value
      End If
                   
      rs_SWCLithologies.Update
      rsClone.MoveNext
    
    Loop
      
      
    rsClone.Close
    Set rsClone = Nothing
      
    rs_Shots.MoveLast
    Set rs_SWCLithologies = rs_Shots.Fields("Lithologies").value
    RWEB_Open
    Set rs_SWCLithologies.ActiveConnection = cnRweb
    rs_SWCLithologies.UpdateBatch
    Set rs_SWCLithologies.ActiveConnection = Nothing
      
    Set rs_Shots.ActiveConnection = cnRweb
    rs_Shots.Close
    rs_Shots.open
    Set rs_Shots.ActiveConnection = Nothing
    RWEB_Close
    
    rs_Shots.MoveLast
    Set rs_SWCLithologies = rs_Shots.Fields("Lithologies").value
    
    MaxRow = rs_Shots.RecordCount
    dbgShots.ReBind
    If rs_Shots.AbsolutePosition >= abs_Start Then
      rs_Shots.MoveLast
      dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
      dbgShots.LeftCol = cLeftCol
      dbgShots.Col = cLeftCol
    End If
    
    
    SetupCuttingsButtons
    UpdateSummaryField

exit_sub:
    Screen.MousePointer = vbDefault
   RWEB_Close
  Exit Sub
  
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnCopyShots_Click"
  Resume Next 'exit_sub
  
End Sub



Private Sub btnDeleteLith_Click()
Dim N As Long, i As Long
Dim s As String
Dim iCurrLith As Integer
Dim icol As Integer
    
    On Error GoTo err_handler
    
    If rs_Shots.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
    ' Lithology validates OK... ' Let's delete this lithology' First, confirm
    s = "Delete this Lithology?" & vbCrLf & vbCrLf
    s = s & """" & tabLithology.TabCaption(tabLithology.Tab) & """"

    If MsgBox(s, vbExclamation + vbYesNo, "Cuttings Description Header") <> vbYes Then
        Exit Sub
    End If
    
    ' Delete the lithology
    iCurrLith = tabLithology.Tab
    s = "Seq = " & Str$(iCurrLith + 1)
    rs_SWCLithologies.MoveFirst
    rs_SWCLithologies.Find s
    
    ' Couldn't find the lithology which matched this tab
    If rs_SWCLithologies.EOF Then
        MsgBox "Lithology Sequence Error", vbExclamation + vbOKOnly, "Cuttings Description Header"
        Exit Sub
    End If
    rs_SWCLithologies.Delete
    ' Renumber the lithologies.  Lithologies are ORDERed in the
    '   recordset by [Sequence].  The current record is now the
    '   first after the deleted lithology
 
    N = rs_SWCLithologies.RecordCount
     
    If N > 0 Then
        rs_SWCLithologies.MoveFirst
        For i = 1 To N
        '   rs_SWCLithologies.Edit
            rs_SWCLithologies![Seq] = i
            rs_SWCLithologies.Update
            rs_SWCLithologies.MoveNext
        Next i
    End If
    
    DataChanged = True
    SetupLithTabs
    UpdateSummaryField
    UpdateSumTotal
    DoBatchUpdate
    icol = dbgShots.Col
    dbgShots.ReBind
    dbgShots.LeftCol = cLeftCol
    dbgShots.Col = icol
    bLithologyNeedsValidation = False
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnDeleteLith_Click"
  Resume exit_sub
    

End Sub

Private Sub btnDeleteShots_Click()

Dim sMsg As String
Dim i As Integer
Dim fThisShot As Long
Dim lThisSWCShot As Long
Dim lCurrentShotNumber As Long
Dim lCurrentSWCNumber As Long
Dim rpos As Long
Dim bm_next As Variant
Dim lErr As Long
Dim sErr As String
Dim bInTrans As Boolean
Dim icol As Integer

Dim bHasShotNo As Boolean
Dim bHasSWCNo As Boolean

    On Error GoTo err_handler
    
    
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      If Not (ValidateLithology) Then
          Exit Sub
      Else
          WriteThisLithology (tabLithology.Tab)
          UpdateSummaryField
          UpdateSumTotal
          DoBatchUpdate
      End If
    End If
    
    
    rpos = IndexFromBookmark(dbgShots.GetBookmark(0), 0)
    'lCurrentShotNumber = rs_Shots!Shot_Number
    If rpos >= abs_Start Then
        sMsg = "Delete SWC Shot "
        If Not IsNull(rs_Shots.Fields("Shot_Number").value) Or Not IsNull(rs_Shots.Fields("SWC_Number").value) Then
          sMsg = sMsg & "("
        End If
        If Not IsNull(rs_Shots.Fields("Shot_Number").value) Then
          sMsg = sMsg & "Shot #: " & rs_Shots.Fields("Shot_Number").value
        End If
        If Not IsNull(rs_Shots.Fields("SWC_Number").value) Then
          If Not IsNull(rs_Shots.Fields("Shot_Number").value) Then
            sMsg = sMsg & ", "
          End If
          sMsg = sMsg & "SWC #: " & rs_Shots.Fields("SWC_Number").value
        End If
        If Not IsNull(rs_Shots.Fields("Shot_Number").value) Or Not IsNull(rs_Shots.Fields("SWC_Number").value) Then
          sMsg = sMsg & ")"
        End If
        
        If Not IsNull(rs_Shots.Fields("SWC_Depth").value) Then
          sMsg = sMsg _
            & " at " & Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs_Shots.Fields("SWC_Depth").value), "0.00") '& " and associated lithologies?"
        End If
        sMsg = sMsg & " and associated lithologies?"
        i = MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete Shot?")
        If i = vbNo Then
            Exit Sub
        End If
                
    Screen.MousePointer = vbHourglass
                
        rs_Shots.AbsolutePosition = rpos
      
      
        'delete dependent lithologies
        RWEB_Open
        'xSet rs_SWCLithologies = rs_Shots.Fields("Lithologies").Value
        'xIf rs_SWCLithologies.RecordCount > 0 Then
            'x'rs_SWCLithologies.Close
            'cnRweb.Execute "Delete From SWC_Descriptions_Table where SWCAuto = " & SqlChar(rs_Shots!SWCAuto)
        'xEnd If
       
        'xcnRweb.Execute "Delete From SWC_Shot_Table WHERE SWCAuto = " & SqlChar(rs_Shots!SWCAuto)
           
        cnRweb.BeginTrans
        bInTrans = True
        
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            NavDeleteForeignKey "SWC_Shot_Table", rs_Shots.Fields("SWCAuto").value, 0, False, True
         Else
            cnRweb.Execute "Delete From SWC_Shot_Table WHERE SWCAuto = " & SqlChar(rs_Shots.Fields("SWCAuto").value)
         End If
        cnRweb.CommitTrans
        bInTrans = False
        
        Set rs_Shots.ActiveConnection = cnRweb
        rs_Shots.Close
        rs_Shots.open
        Set rs_Shots.ActiveConnection = Nothing
        RWEB_Close
    
        icol = dbgShots.Col
        MaxRow = rs_Shots.RecordCount
        dbgShots.ReBind
        If rs_Shots.RecordCount > 0 Then
            If MaxRow < rpos Then
              rs_Shots.MoveLast
              dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
            Else
              dbgShots.ApproxCount = MaxRow
            End If
            
            ' rs_SWCLithologies points to the lithologies
            ' Move to the first lithology
            ' fThisShot = rs_Shots![Sequence]
            On Error Resume Next
            lThisSWCShot = 0
            lThisSWCShot = rs_Shots!Shot_Number
            On Error GoTo err_handler
            
            UpdateLithologies
            
        End If
     
        SetupCuttingsButtons
        dbgShots.LeftCol = cLeftCol
        dbgShots.Col = icol
     
   ' Else
   '   tabNoLithologies.Visible = True
   '   tabLithology.Visible = False
   '   bForcingAddCutting = True
   '   btnAddShots.SetFocus
   '   SendKeys "~"
   ' End If
  
    End If
    
exit_sub:
    Set rs_Shots.ActiveConnection = Nothing
    RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans = True Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnDeleteShots_Click"
    Resume Next 'exit_sub

End Sub

Private Sub btnEditShots_Click()
'   Dim rsClone As DAO.Recordset
'   Dim bNoPrevious As Boolean
'   Dim lThisSeq As Long
'   Dim sSQL As String
'   Dim dDateBefore As Date
'   Dim dDateAfter As Date
'
'   ' Edit cutting
'   frmSWCShotsAE.InitialiseEdit
'
'   Call SetupLithologyCombo(frmSWCShotsAE.cmbExpectedLithology)
'
'
' ' Set initial textboxes here
'   frmSWCShotsAE.txtSWCShotNumber.Text = rs_Shots!Shot_Number
'   frmSWCShotsAE.txtSWCNumber.Text = rs_Shots!SWC_Number
'   frmSWCShotsAE.txtSWCDepth.Text = rs_Shots!SWC_Depth
'   frmSWCShotsAE.cmbBulletType.Text = rs_Shots!Bullet_Type
'   frmSWCShotsAE.cmbRingSize.Text = "" & rs_Shots!Ring_Size
'   frmSWCShotsAE.txtSWCChargeType.Text = rs_Shots!Charge_Type
'   frmSWCShotsAE.txtSWCChargeSize.Text = "" & rs_Shots!Charge_Size
'   frmSWCShotsAE.txtSWCWireLength.Text = "" & rs_Shots!Wire_Length
'   frmSWCShotsAE.cmbFormations.Text = rs_Shots![Formation]
'   frmSWCShotsAE.cmbShotType.Text = "" & rs_Shots!Shot_Type
'   frmSWCShotsAE.cmbExpectedLithology.Text = "" & rs_Shots!Expected_Lithology
'   frmSWCShotsAE.txtSWCGR.Text = "" & rs_Shots![GR]
'   frmSWCShotsAE.txtSWCSonic.Text = "" & rs_Shots!Sonic_Delta_t
'   frmSWCShotsAE.txtSWCHoleSize.Text = "" & rs_Shots!Caliper_Size
'   frmSWCShotsAE.txtSWCTensionPull.Text = "" & rs_Shots!Tension_Pull
'   frmSWCShotsAE.txtSWCRecoveryLength.Text = "" & rs_Shots!Recovery_Length
'   frmSWCShotsAE.cmbRecoveryQuality.Text = "" & rs_Shots!Recovery_Quality
'   frmSWCShotsAE.cmbResult.Text = "" & rs_Shots![result]
'   frmSWCShotsAE.txtSWCComments.Text = "" & rs_Shots![Comments]
'   lThisSeq = rs_Shots![Sequence]
'
'   ' Show the form
'   frmSWCShotsAE.Show vbModal
'
'   If frmSWCShotsAE.RetVal = OK Then
'       ' Add the data in here
'
'       dsShots.Recordset.Edit
'       rs_Shots!Shot_Number = frmSWCShotsAE.txtSWCShotNumber.Text
'       rs_Shots!SWC_Number = frmSWCShotsAE.txtSWCNumber.Text
'       rs_Shots!SWC_Depth = frmSWCShotsAE.txtSWCDepth.Text
'       rs_Shots!Bullet_Type = frmSWCShotsAE.cmbBulletType.Text
'       rs_Shots!Ring_Size = Val(frmSWCShotsAE.cmbRingSize.Text)
'       rs_Shots!Charge_Type = frmSWCShotsAE.txtSWCChargeType.Text
'       rs_Shots!Charge_Size = Val(frmSWCShotsAE.txtSWCChargeSize.Text)
'       rs_Shots!Wire_Length = Val(frmSWCShotsAE.txtSWCWireLength.Text)
'       rs_Shots![Formation] = frmSWCShotsAE.cmbFormations.Text
'       rs_Shots!Shot_Type = frmSWCShotsAE.cmbShotType.Text
 '      rs_Shots!Expected_Lithology = frmSWCShotsAE.cmbExpectedLithology.Text
'       rs_Shots![GR] = Val(frmSWCShotsAE.txtSWCGR.Text)
'       rs_Shots!Sonic_Delta_t = Val(frmSWCShotsAE.txtSWCSonic.Text)
'       rs_Shots!Caliper_Size = Val(frmSWCShotsAE.txtSWCHoleSize.Text)
'       rs_Shots!Tension_Pull = Val(frmSWCShotsAE.txtSWCTensionPull.Text)
'       rs_Shots!Recovery_Length = Val(frmSWCShotsAE.txtSWCRecoveryLength.Text)
'       rs_Shots!Recovery_Quality = frmSWCShotsAE.cmbRecoveryQuality.Text
'       rs_Shots![result] = frmSWCShotsAE.cmbResult.Text
'       rs_Shots![Comments] = frmSWCShotsAE.txtSWCComments.Text
'       lThisSeq = rs_Shots![Sequence]
'
'       On Error Resume Next
'           dsShots.Recordset.Update
'           dsShots.Refresh
'           dsShots.Recordset.FindFirst "Sequence = " & Str$(lThisSeq)
'           'HighLightCurrentGridRow
'       On Error GoTo 0
'
'   End If


End Sub

Private Sub btnExport_Click()

Dim sExportFileName As String
Dim sCurrentSuite As String
Dim sCurrentRun As String
Dim lCurrentLoggingRun As String
Dim i As Integer

On Error GoTo err_handler

If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
  iCurrentLith = tabLithology.Tab
  ' There's a lithology that needs validation
  If Not (ValidateLithology) Then
      Exit Sub
  Else
      WriteThisLithology (tabLithology.Tab)
      UpdateSummaryField
      UpdateSumTotal
      DoBatchUpdate
  End If
End If


'Load frmExport
'frmExport.Show vbModal, Me
'Set frmExport = Nothing
'Exit Sub

'Exports Table to HTML Table which can then be imported into Excel
'Exports Table to HTML Table which can then be imported into Excel
'lCurrentLoggingRun = frmSWCMain.dsSWCLoggingRuns.Recordset![WRAuto]
'lCurrentLoggingRun = frmSWCMain.lCurrentLoggingRun
'sCurrentSuite = frmSWCMain.lSuite
'sCurrentRun = frmSWCMain.lRun
'sExportFileName = Trim(Current.Well.Name) & "_Suite-" & sCurrentSuite & "_Run-" & sCurrentRun & "_SWC_Data"
'i = MsgBox("Data will be exported to " & vbCr & vbLf & App.Path & "\" & sExportFileName & ".html", vbOKCancel, "Export To HTML")
'
''On Error GoTo Errorh
''Exports Table to HTML Table which can then be imported into Excel
'If i = vbYes Then
'    Screen.MousePointer = vbHourglass
'        dbgShots.ExportToFile App.Path & _
'                    "\SWCShotTable.html", False
'    Screen.MousePointer = vbNormal
'End If


'Errorh:
'MsgBox "The Following error has occured" & vbCr & vbLf _
'        & Err.Number & " - " & Err.Description, vbOKOnly + vbCritical, "Error"
'Screen.MousePointer = vbNormal

    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
  Resume exit_sub

End Sub

Private Sub btnFilter_Click()
   If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      If Not (ValidateLithology) Then
         Exit Sub
      Else
         WriteThisLithology (tabLithology.Tab)
         UpdateSummaryField
         UpdateSumTotal
         DoBatchUpdate
      End If
   End If

   'dbgShots.Height = 1695
   dbgShots.Height = frameCuttings.Height - dbgShots.Top - frameQuery.Height - (Screen.TwipsPerPixelY * 10)  '3015

   btnFilter.Visible = False
   'btnInsertShot.Visible = False
   frameQuery.Visible = True
End Sub

Private Sub btnHideQry_Click()
   frameQuery.Visible = False
   btnFilter.Visible = True
   'btnInsertShot.Visible = True
   'dbgShots.Height = 3015
   dbgShots.Height = frameCuttings.Height - dbgShots.Top - (Screen.TwipsPerPixelY * 8) '3015

   dbgShots.LeftCol = cLeftCol
   dbgShots.FirstRow = cFirstRow
End Sub


Private Sub btnInsertShot_Click()

'On Error GoTo err_handler
'
'    Dim rsClone As DAO.Recordset
'    Dim sBM As String
'    Dim lCurrentSWCDepth As Long
'    Dim lCurrentSWCNumber As Long
'    Dim lCurrentShotNumber As Long
'    Dim lNextSWCDepth As Long
'    Dim lNextSWCNumber As Long
'    Dim lNextShotNumber As Long
'    Dim sSMessage As String
'    Dim iResponse As Integer
'    Dim bNoPrevious As Boolean
'    Dim lNextSeq, lHeaderSequence As Long
'    Dim sSQL As String

'    bInsertShot = True
'    sBM = rs_Shots.Bookmark
'    lCurrentSWCDepth = rs_Shots!SWC_Depth
'    lCurrentSWCShot = rs_Shots!SWC_Number
'    lCurrentShotNumber = rs_Shots!Shot_Number
'    On Error Resume Next
'    rs_Shots.MoveNext
'    On Error GoTo err_handler
'
'    If Not rs_Shots.EOF Then
'        lNextSWCDepth = rs_Shots!SWC_Depth
'        lNextSWCNumber = rs_Shots!SWC_Number
'        lNextShotNumber = rs_Shots!Shot_Number
'        sMessage = "Do you want to insert a SWC between " & vbCrLf & _
'                lCurrentSWCDepth & " and " & lNextSWCDepth & " ?"
'        iResponse = MsgBox(sMessage, vbYesNo + vbInformation, "Insert SWC Shot")
'        If iResponse = vbYes Then
'            bInsertSWCShot = True
'            'btnAddShots.Value = True
'        Else
'            bInsertSWCShot = False
'            Exit Sub
'        End If
'    Else
'        sMessage = "Use Add Shots Button to Append a Shot. "
'        iResponse = MsgBox(sMessage, vbOK + vbInformation, "Insert SWC Shot")
'        dsShots.Recordset.Bookmark = sBM
'        Exit Sub
 '   End If
'
'    Load frmSWCShotsAE
'    frmSWCShotsAE.InitialiseInsert
'
'  ' Set initial textboxes here
'    bNoPrevious = True
'
'    If Not (bNoPrevious) Then
'        ' Get data from Current Shot - there's at least one shot
'        frmSWCShotsAE.txtSWCShotNumber.Text = lNextShotNumber
'        frmSWCShotsAE.txtSWCNumber.Text = lNextSWCNumber
'        frmSWCShotsAE.txtSWCDepth.Text = ""
'        frmSWCShotsAE.txtSWCComments.Text = ""
'    Else
'        ' this is the first shot when added to the dataset
'        frmSWCShotsAE.txtSWCShotNumber.Text = "1"
'        frmSWCShotsAE.txtSWCNumber.Text = "1"
'        frmSWCShotsAE.txtSWCDepth.Text = ""
'        frmSWCShotsAE.txtSWCComments.Text = ""
'    End If
'
    ' Show the form
'    frmSWCShotsAE.Show vbModal
'
'    If frmSWCShotsAE.RetVal = OK Then
'        ' Add the data in here
        
        ' First get the next sequence number
'        sSQL = "SELECT Max([Sequence] as MaxOfSequence FROM SWC_Shot_Table WHERE [Well Sequence] = " _
'          & Str$(WellID) & " AND [Header Sequence] = " & Str$(lCurrentLoggingSuite) _
'          & "AND [Run Sequence] = " & Str$(lCurrentSWCRun)
'        Set rsClone = db.OpenRecordset(sSQL, dbOpenForwardOnly)
'        If rsClone.EOF Then
'            lNextSeq = 1
'        Else
'            lNextSeq = rsClone![MaxOfSequence] + 1
'            On Error GoTo 0
'        End If
'        rsClone.Close
'        Set rsClone = Nothing
'
      ' Create the record
'        rs_Shots.AddNew
'        rs_Shots![well sequence] = Str$(WellID)
'        rs_Shots![Header Sequence] = lCurrentLoggingSuite
 '       rs_Shots![Run Sequence] = lCurrentSWCRun
 '       rs_Shots![Sequence] = lNextSeq
 '       rs_Shots!Shot_Number = frmSWCShotsAE.txtSWCShotNumber.Text
  '      rs_Shots!SWC_Number = frmSWCShotsAE.txtSWCNumber.Text
'        rs_Shots!SWC_Depth = frmSWCShotsAE.txtSWCDepth.Text
 '       rs_Shots![Comments] = frmSWCShotsAE.txtSWCComments.Text
 '       rs_Shots!Bullet_Type = frmSWCShotsAE.cmbBulletType.Text
 '       rs_Shots!Ring_Size = frmSWCShotsAE.cmbRingSize.Text
 '       rs_Shots!Charge_Type = frmSWCShotsAE.txtSWCChargeType.Text
 '       rs_Shots!Charge_Size = frmSWCShotsAE.txtSWCChargeSize.Text
 '       rs_Shots!Wire_Length = frmSWCShotsAE.txtSWCWireLength.Text
 '       rs_Shots![Formation] = frmSWCShotsAE.cmbFormations.Text
 '       rs_Shots!Expected_Lithology = frmSWCShotsAE.cmbExpectedLithology.Text
 '       rs_Shots!Shot_Type = frmSWCShotsAE.cmbShotType.Text
 '       rs_Shots!Sonic_Delta_t = frmSWCShotsAE.txtSWCSonic.Text
 '       rs_Shots!Caliper_Size = frmSWCShotsAE.txtSWCHoleSize.Text
 '       rs_Shots!Tension_Pull = frmSWCShotsAE.txtSWCTensionPull.Text
 '       rs_Shots!Recovery_Length = frmSWCShotsAE.txtSWCRecoveryLength.Text
 '       rs_Shots!Recovery_Quality = frmSWCShotsAE.cmbRecoveryQuality.Text
 '       rs_Shots![result] = frmSWCShotsAE.cmbResult.Text

       'Renumber The shots below the insertion point.
 '       rs_Shots.Update  'Updates the inserted record
        
        'Set Recordsets to same inserted shot.
 '       sSQL = "SELECT * FROM SWC_Shot_Table WHERE [Well Sequence] = " _
 '               & Str$(WellID) & " AND [Header Sequence] = " & Str$(lCurrentLoggingSuite) _
 '               & "AND [Run Sequence] = " & Str$(lCurrentSWCRun) & " ORDER BY Shot_Number"
 '       Set rsClone = db.OpenRecordset(sSQL, dbOpenDynaset)
 '       rsClone.MoveFirst
 '       lCurrentShotNumber = 1
 '       lCurrentSWCNumber = 1
 '       Do While Not rsClone.EOF
 '               rsClone.Edit
 '               rsClone!Shot_Number = lCurrentShotNumber
 '               rsClone!SWC_Number = lCurrentSWCNumber
 '               rsClone.Update
 '               lCurrentSWCNumber = lCurrentSWCNumber + 1
 '               lCurrentShotNumber = lCurrentShotNumber + 1
 '               rsClone.MoveNext
 '       Loop
        
 '       Set rs_Shots = rsClone
 '       MaxRow = rs_Shots.RecordCount
 '       dbgShots.Rebind
 '       rs_Shots.FindFirst "Sequence = " & Str$(lNextSeq)
 '       If Not rs_Shots.EOF Then _
 '         dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition - abs_Start)
 '       rsClone.Close
 '       Set rsClone = Nothing
        
 '   ElseIf frmSWCShotsAE.RetVal = Cancel Then
        ' User has pressed cancel.  IF there are no
        ' SWC already, then dump the screen
 '       If rs_Shots.EOF Then
 '           Unload Me
 '       End If
 '       Exit Sub
 '   End If
  ' Enable buttons
 ''   SetupCuttingsButtons
    
  ' Force add lithology always
  '  bForcingAddCutting = False
 '  timSlowDown.Interval = 50
 '  timSlowDown.Enabled = True
'endSub:

'exit_sub:
'  Exit Sub
  
'err_handler:
'  MsgBox "Please contact PDSI.  Error " & Err.Number & " from frmSWC.btnInsertShot_Click: " & Err.Description, vbOKOnly, "Unexpected Error"
'  App.LogEvent "Error " & Err.Number & " from frmSWC.btnInsertShot_Click:  " & Err.Description
'  Resume exit_sub
    
End Sub
Private Sub btnLithCancel_Click(index As Integer)

    Dim i As Integer
  
    ' If we're editing a tab, then remove that tab
    If bEditTab Then
    
        ' AddTabDisableControls must be before
        ' the tab visible stuff to avoid acting
        ' on the tab_click event!
        AddTabDisableControls (False)
        If (iNTabs = 0) Then
            tabLithology.Visible = False
            tabNoLithologies.Visible = True
        Else
            bLithologyNeedsValidation = False
            tabLithology.TabVisible(iNTabs) = False
        End If
    End If
    
'   enable remaining tabs
    For i = 0 To iNTabs
      tabLithology.TabEnabled(i) = True
    Next
    
    bLithologyNeedsValidation = False
    CancelOK = False
      
End Sub





Private Sub btnLithCancel_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  CancelOK = True
End Sub

Private Sub btnLithOK_Click(index As Integer)
    
    Dim s As String
    Dim sQual As String
    Dim i As Integer
    Dim lcurrentshot As String
    Dim icol As Integer
    
    On Error GoTo err_handler

    If ValidateLithology Then
'        If Len(cmbLithQual(iNTabs).Text) > 0 Then
'        '   cmbLithQual(iNTabs).SelStart = 0
'        '   cmbLithQual(iNTabs).SelLength = 5
'            sQual = Mid(cmbLithQual(iNTabs).Column(0), 5) & "."
'        Else
'            sQual = ""
'        End If
'        tabLithology.TabCaption(iNTabs) = sQual & " " & cmbLith(iNTabs).Column(0) & " " & cmbPC(iNTabs).Text & " %"
        bEditTab = False
        AddTabDisableControls (False)
        btnLithOK(iNTabs).Visible = False
        btnLithCancel(iNTabs).Visible = False
        lcurrentshot = rs_Shots.Fields("SWCAuto").value
        rs_SWCLithologies.AddNew
      
        On Error Resume Next
TryAndTryAgain:

      rs_SWCLithologies.Fields("SWCDAuto").value = CreateGUID
      If Err.Number = -2147217887 Then
        Err.Clear
        GoTo TryAndTryAgain
      End If
     
      On Error GoTo err_handler
        
        
        
     '  rs_SWCLithologies![well sequence] = WellID
     '  rs_SWCLithologies![Header Sequence] = lCurrentLoggingSuite
     '  rs_SWCLithologies![Run Sequence] = lCurrentSWCRun
     '  rs_SWCLithologies![Shot Sequence] = lCurrentShot
        rs_SWCLithologies.Fields("SWCAuto").value = lcurrentshot
        rs_SWCLithologies.Fields("Seq").value = iNTabs + 1
        rs_SWCLithologies.Fields("Lithology").value = dbLith(iNTabs).Columns(0).value
        If dbLithQual(iNTabs).Columns(0).value <> "" Then
            rs_SWCLithologies.Fields("Lithology_Qualifier").value = dbLithQual(iNTabs).Columns(0).value
        Else
            rs_SWCLithologies.Fields("Lithology_Qualifier").value = Null
        End If
        rs_SWCLithologies.Fields("Lithology_PC").value = cmbPC(iNTabs).Text
        
        If Not (IsNull(cmbFluorescencePc(iNTabs).Text)) Then
          If val(cmbFluorescencePc(iNTabs).Text) > 0 Then
              rs_SWCLithologies!Fluorescence_PC = val(cmbFluorescencePc(iNTabs).Text)
          ElseIf (cmbFluorescencePc(iNTabs).Text) = "Nil Dir" Then
              rs_SWCLithologies!Fluorescence_PC = -1
          ElseIf (cmbFluorescencePc(iNTabs).Text) = "Trace" Then
              rs_SWCLithologies!Fluorescence_PC = 0.1
          Else
              rs_SWCLithologies!Fluorescence_PC = 0
          End If
        End If
        
        s = txtDescription(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_SWCLithologies.Fields("Descriptions").value = ""
        Else
            rs_SWCLithologies.Fields("Descriptions").value = s
        End If
        s = txtFluorescence(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_SWCLithologies.Fields("Fluorescence").value = ""
        Else
            rs_SWCLithologies.Fields("Fluorescence").value = s
        End If
        rs_SWCLithologies.Update
        DataChanged = True
   '    rs_SWCLithologies.Bookmark = rs_SWCLithologies.LastModified
        btnAddLith.Enabled = rs_SWCLithologies.RecordCount < MAXTABS
        
        iNTabs = iNTabs + 1
        UpdateSummaryField
        UpdateSumTotal
        DoBatchUpdate
        icol = dbgShots.Col
        dbgShots.ReBind
        dbgShots.LeftCol = cLeftCol
        dbgShots.FirstRow = cFirstRow
        dbgShots.Col = icol
        bLithologyNeedsValidation = False
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnLithOK_Click"
  Resume Next 'exit_sub
    

End Sub


Private Sub btnMoveShots_Click()

Dim sMsg As String
Dim i As Integer
Dim fThisShot As Long
Dim lThisSWCShot As Long
Dim lCurrentShotNumber As Long
Dim lCurrentSWCNumber As Long
Dim rpos As Long
Dim bm_next As Variant
Dim lErr As Long
Dim sErr As String
Dim bInTrans As Boolean
Dim icol As Integer

Dim sSql As String
Dim SWCSelect As frmSWCSelect
Dim rsTemp As ADODB.Recordset
Dim bShotDataExists As Boolean
Dim bDeleteShots As Boolean
Dim lMsgResult As VbMsgBoxResult

Dim oMaxCol As Long
Dim oMaxRow As Long

    On Error GoTo err_handler
    
    
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      If Not (ValidateLithology) Then
          Exit Sub
      Else
          WriteThisLithology (tabLithology.Tab)
          UpdateSummaryField
          UpdateSumTotal
          DoBatchUpdate
      End If
    End If
    
    oMaxCol = MaxCol
    oMaxRow = MaxRow
    
    Set SWCSelect = New frmSWCSelect
    SWCSelect.Show vbModal, Me

    MaxCol = oMaxCol
    MaxRow = oMaxRow

    bShotDataExists = False
    bDeleteShots = False
    
    If SWCSelect.bOK Then
        RWEB_Open
        sSql = "SELECT COUNT(*) FROM SWC_Shot_Table WHERE WRAuto=" & SqlChar(SWCSelect.s_Select_LoggingRun)
        Set rsTemp = New ADODB.Recordset
        rsTemp.open sSql, cnRweb
        If rsTemp.State = adStateOpen Then
            If Not IsNull(rsTemp.Fields(0).value) Then
                If rsTemp.Fields(0).value > 0 Then
                    bShotDataExists = True
                End If
            End If
        End If
        
        If Not (rsTemp Is Nothing) Then
            If rsTemp.State <> adStateClosed Then
                rsTemp.Close
            End If
        End If
        ReleaseObject rsTemp
        RWEB_Close
        
        If bShotDataExists Then
            lMsgResult = MsgBox("Shot data exists for the selected Logging Run." & vbCrLf & vbCrLf & "Do you want to overwrite the existing shot data?", vbQuestion + vbYesNoCancel)
            If lMsgResult = vbCancel Then
                GoTo exit_sub
            End If
            
            If lMsgResult = vbNo Then
                lMsgResult = MsgBox("Shot data exists for the selected Logging Run." & vbCrLf & vbCrLf & "Do you want to append to the existing shot data?", vbQuestion + vbYesNoCancel)
                If lMsgResult = vbCancel Or lMsgResult = vbNo Then
                    GoTo exit_sub
                End If
            Else
                bDeleteShots = True
            End If
        End If
        
        lMsgResult = MsgBox("The moving of the Shot Data process is irreversible." & vbCrLf & vbCrLf & "Are you sure you want to proceed?", vbQuestion + vbYesNoCancel)
        
        If lMsgResult = vbYes Then
            
            Screen.MousePointer = vbHourglass
            
            RWEB_Open
            
            cnRweb.BeginTrans
            bInTrans = True
            
            If bDeleteShots = True Then
                sSql = " DELETE FROM SWC_Shot_Table WHERE WRAuto=" & SqlChar(SWCSelect.s_Select_LoggingRun)
                cnRweb.Execute sSql
            End If
            
            sSql = " UPDATE SWC_Shot_Table SET WRAuto=" & SqlChar(SWCSelect.s_Select_LoggingRun) & " WHERE WRAuto=" & SqlChar(lCurrentSWCRun)
            'MsgBox sSQL
            
            cnRweb.Execute sSql
            
            cnRweb.CommitTrans
            
            bInTrans = False
            
            RWEB_Close
            
            Screen.MousePointer = vbDefault
            
            Unload Me
        End If
    
    End If
    
    
    
exit_sub:
    'ReleaseObject SWCSelect
    On Error Resume Next
    'Set rs_Shots.ActiveConnection = Nothing
    'RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans = True Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnMoveShots_Click"
    Resume Next '  exit_sub

End Sub


Private Sub btnOK_Click()

    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      If Not (ValidateLithology) Then
          Exit Sub
      Else
          WriteThisLithology (tabLithology.Tab)
          UpdateSummaryField
          UpdateSumTotal
          DoBatchUpdate
      End If
    End If
    
    Unload Me
    
End Sub


Private Sub btnOpsDiary_Click()
   OpsDiary
End Sub

Private Sub btnPaste_Click()

'Dim sLines() As String
'Dim slineCols() As String
'Dim lVar As Long

         PasteFromClipboard

'   If Clipboard.GetFormat(vbCFText) Then
'      sLines = Split(Clipboard.GetText, vbCr)
'
'      For lVar = LBound(sLines) To UBound(sLines)
'         slineCols = Split(sLines(lVar), vbTab)
'         If UBound(slineCols) >= 2 Then
'            'MsgBox "Pasted"
'            'RWEB_Open
'            rs_Shots.AddNew
'            rs_Shots.Fields("WRAuto").Value = lCurrentSWCRun
'
'            If IsNumeric(slineCols(0)) Then
'               rs_Shots.Fields("Shot_Number").Value = slineCols(0)
'            End If
'            If IsNumeric(slineCols(1)) Then
'               rs_Shots.Fields("SWC_Number").Value = slineCols(1)
'            End If
'            If IsNumeric(slineCols(2)) Then
'               rs_Shots.Fields("SWC_Depth").Value = slineCols(2)
'            End If
'            rs_Shots.Update
'            MaxRow = MaxRow + 1
'         End If
'      Next
'
'      DataChanged = True
'      DoBatchUpdate
'
'    dbgShots.ApproxCount = MaxRow
'      dbgShots.Rebind
'   End If
End Sub

Private Sub btnQuery_Click()
'Dim sSQL As String
Dim sSub As String
Dim sSubSub As String
Dim sSub3 As String
'Dim sOldSql As String
Dim i As Integer
Dim f As Double
Dim sFilterLith As String
Dim sFilterCore As String
Dim SaveFilter As String
Dim rs_TempLith As ADODB.Recordset
Dim NoLithologyMatches As Boolean
Dim sComma As String

   'sOldSQL = dsShots.RecordSource
    On Error GoTo err_handler
    
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      If Not (ValidateLithology) Then
          Exit Sub
      Else
          WriteThisLithology (tabLithology.Tab)
          UpdateSummaryField
          UpdateSumTotal
          DoBatchUpdate
          dbgShots.ReBind
          dbgShots.FirstRow = cFirstRow
          dbgShots.LeftCol = cLeftCol
      End If
    End If
    
    
    
    NoLithologyMatches = False
    SaveFilter = rs_Shots.Filter
    If Len(SaveFilter) = 1 Then SaveFilter = ""
    
  ' Make the textbox values nice
    txtQTop.Text = MakeNice(txtQTop.Text)
    txtQBottom.Text = MakeNice(txtQBottom.Text)
'    If (cmbQQual.Text <> ANYQUALTEXT) Then
'        cmbQQual.Text = MakeNice(cmbQQual.Text)
'    End If
'    If (cmbQLith.Text <> ANYLITHTEXT) Then
'        cmbQLith.Text = MakeNice(cmbQLith.Text)
'    End If
    cmbQPC.Text = MakeNice(cmbQPC.Text)
    cmbQpc2.Text = MakeNice(cmbQpc2.Text)
'   sSQL = ""
'   sSQL = "SELECT SWC_Shot_Table.* FROM (Wireline_Header_Table INNER JOIN " _
'           & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN" _
'           & " (SWC_Shot_Table INNER JOIN SWC_Descriptions_Table ON SWC_Shot_Table.SWCAuto = " _
'           & " SWC_Descriptions_Table.SWCAuto) ON Wireline_Run_Table.WRAuto = SWC_Shot_Table.WRAuto" _
'           & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
'           & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
'           & " AND ((SWC_Shot_Table.WRAuto)= " & lCurrentSWCRun & ")"
'   ' Add the lithology query if necessary
    
 
    If dbQQual.Text = "" Then
        dbQQual.Text = ANYQUALTEXT
    End If
    If dbQLith.Text = "" Then
        dbQLith.Text = ANYLITHTEXT
    End If
 
    If Not (dbQLith.Text = ANYLITHTEXT _
        And dbQQual.Text = ANYQUALTEXT _
        And cmbQPCOperator = "greater than" _
        And cmbQPC = "0" _
        And cmbQPCOperator2.Text = "greater than" _
        And cmbQpc2.Text = "0") Then
        'sSQL = sSQL & " AND ([SWCAuto] IN"
        'sSQL = sSQL & " (SELECT [SWCAuto] FROM SWC_Descriptions_Table"
        sSub = ""
        'sExisting = sSQL
        If (dbQQual.Text <> ANYQUALTEXT) Then
            'sSub = QAppend(sSub, "((Lithology_Qualifier) = " & sqlchar(cmbQQual.Text ) & ")")
            sSub = sSub & "(Lithology_Qualifier = " & SqlChar(dbQQual.Columns(0).value) & ")"
        End If
        If (dbQLith.Text <> ANYLITHTEXT) Then
            'sSub = QAppend(sSub, "(([Lithology]) = " & sqlchar(cmbQLith.Text) & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            If dbQLith.Text = "NoLithologies" Then
                sSub = sSub & " ([Lithology] IS NULL)"
            Else
                sSub = sSub & " ([Lithology] = " & SqlChar(dbQLith.Columns(0).value) & ")"
            End If
        End If
        If (cmbQPCOperator = "less than") Then
            sSubSub = " < "
        ElseIf (cmbQPCOperator = "equal to") Then
            sSubSub = " = "
        Else
            sSubSub = " > "
        End If
        
        'Fluorescence Operator
        If (cmbQPCOperator2 = "less than") Then
            sSub3 = " < "
        ElseIf (cmbQPCOperator2 = "equal to") Then
            sSub3 = " = "
        Else
            sSub3 = " > "
        End If
       
        If Not (sSubSub = " > " And S2D(cmbQPC.Text) = 0) Then
            'sSub = QAppend(sSub, "((Lithology_PC) " & sSubSub & cmbQPC.Text & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " ((Lithology_PC) " & sSubSub & cmbQPC.Text & ")"
        End If
        If Not (sSub3 = " > " And S2D(cmbQpc2.Text) = 0) Then
            'sSub = QAppend(sSub, "((Fluorescence_PC) " & sSub3 & cmbQpc2.Text & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " ((Fluorescence_PC) " & sSub3 & cmbQpc2.Text & ")"
        End If
        
        If Len(sSub) > 0 Then
        '  Debug.Print sSQL
        '  sSQL = sSQL & sSub
           sFilterLith = sSub
        End If
        'sSQL = sSQL & ")"
 '      Debug.Print sSQL
    End If
    ' Add the cuttings query
    'If bNewQuery Then
        f = -1#
        sFilterCore = ""
        If (IsValidDouble(txtQTop.Text) And txtQTop.Text <> "") Then
            If (S2D(txtQTop.Text) >= 0#) Then
                f = S2D(txtQTop.Text)
                'sSQL = QAppend(sSQL, "((SWC_Depth) >= " & txtQTop.Text & ")")
                'sSQL = sSQL & " AND ((SWC_Depth) >= " & txtQTop.Text & ")"
                'Debug.Print sSQL
                sFilterCore = QAppend(sFilterCore, "(SWC_Depth >= " & txtQTop.Text & ") ")
            End If
        End If
        If (IsValidDouble(txtQBottom.Text) And txtQBottom.Text <> "") Then
            If (S2D(txtQBottom.Text) >= 0#) Then
                If (f >= 0#) And (f > S2D(txtQBottom.Text)) Then
                    i = MsgBox("Invalid Filter Criteria." & vbCrLf _
                        & "Bottom_Depth must be deeper than Top_Depth", _
                        vbOKOnly + vbExclamation, "Invalid Filter Criteria")
                        Exit Sub
                End If
                    'sSQL = QAppend(sSQL, "((SWC_Depth) <= " & txtQBottom.Text & ")")
                    'sSQL = sSQL & " AND ((SWC_Depth) <= " & txtQBottom.Text & ")"
                    sFilterCore = QAppend(sFilterCore, "(SWC_Depth <= " & txtQBottom.Text & ")")
            End If
        End If
 '      sSQL = sSQL & ") ORDER BY SWC_Number"
 '      Debug.Print sSQL
 '   Else
  '      sSQL = sOldSql
  '  End If

'
'   Set rs_Shots = db.OpenRecordset(sSQL, dbOpenDynaset)
'   sSQL_Shot = sSQL
'   On Error Resume Next
'   rs_Shots.MoveLast
'   On Error GoTo err_handler
    
    rs_Shots.Filter = sFilterCore
    If rs_Shots.RecordCount = 0 Then GoTo DoReset
    
    Set rs_TempLith = New ADODB.Recordset
    
    sSub = ""
    sComma = ""
    Do While Not rs_Shots.EOF
      Set rs_TempLith = rs_Shots.Fields("Lithologies").value
      rs_TempLith.Filter = sFilterLith
      If rs_TempLith.RecordCount > 0 Then
        sSub = sSub & sComma & SqlChar(rs_TempLith![SWCAuto])
        sComma = " OR SWCAuto= "
      End If
      rs_Shots.MoveNext
    Loop
    If Len(sSub) > 0 Then
      NoLithologyMatches = False
      If sFilterCore <> "" Then
        sFilterCore = sFilterCore & " AND "
      End If
      sFilterCore = sFilterCore & " [SWCAuto] = " & sSub
      rs_Shots.Filter = sFilterCore
    Else
      NoLithologyMatches = True
    End If
    
    
    
    
    
DoReset:
     If (rs_Shots.RecordCount = 0 Or NoLithologyMatches) Then
        ' There are no records in this query, revert to old query
        i = MsgBox("There are no cuttings that match this filter criteria." & _
            vbCr & "The last filter criteria will be used.", _
            vbExclamation + vbOKOnly, "Cuttings Filter Criteria")
  '     sSQL = sOldSql
  '     sSQL_Shot = sSQL
  '     Set rs_Shots = db.OpenRecordset(sSQL, dbOpenDynaset)
  '     sSQL_Shot = sSQL
  '     On Error Resume Next
  '     rs_Shots.MoveLast
  '     On Error GoTo err_handler
       
        rs_Shots.Filter = SaveFilter
       
        MaxRow = rs_Shots.RecordCount
        dbgShots.ReBind
        If MaxRow > 0 Then
          rs_Shots.MoveLast
          dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
        End If
        'frameCuttings.Caption = "Cuttings Intervals"
        txtQTop.Text = Q1
        txtQBottom.Text = Q2
        dbQQual.Columns(0).value = Q3
        dbQLith.Columns(0).value = Q4
        cmbQPCOperator.Text = Q5
        cmbQPC.Text = Q6
        cmbQPCOperator2.Text = Q7
        cmbQpc2.Text = Q8

    Else
        i = rs_Shots.RecordCount
        MaxRow = i
        dbgShots.ReBind
        dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
        frameCuttings.ForeColor = &HFF&
        frameCuttings.Caption = "SWC Shots - " & i & "  Filter Criteria Active"
        Q1 = txtQTop.Text
        Q2 = txtQBottom.Text
        Q3 = dbQQual.Text
        Q4 = dbQLith.Text
        Q5 = cmbQPCOperator.Text
        Q6 = cmbQPC.Text
        Q7 = cmbQPCOperator2.Text
        Q8 = cmbQpc2.Text
    End If
    
    SetupLithTabs
    btnQuery.Enabled = False
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnQuery_Click"
  Resume exit_sub
    
End Sub



Private Sub btnreset_Click()
   
Dim icount As Integer, sSql As String
    
    On Error GoTo err_handler
    
    dbQLith.Columns(0).value = ANYLITHTEXT
    dbQQual.Columns(0).value = ANYQUALTEXT
    cmbQPC.Text = "0"
    cmbQpc2.Text = "0"
    cmbQPCOperator.Text = "greater than"
    cmbQPCOperator2.Text = "greater than"
    txtQTop.Text = "0"
    txtQBottom.Text = ""
    Q1 = txtQTop.Text
    Q2 = txtQBottom.Text
    Q3 = dbQQual.Text
    Q4 = dbQLith.Text
    Q5 = cmbQPCOperator.Text
    Q6 = cmbQPC.Text
    Q7 = cmbQPCOperator2.Text
    Q8 = cmbQpc2.Text
    
             
 '  sSQL = " SELECT SWC_Shot_Table.* FROM (Wireline_Header_Table" _
 '    & " INNER JOIN Wireline_Run_Table ON Wireline_Header_Table.WHAuto = " _
 '    & " Wireline_Run_Table.WHAuto) INNER JOIN SWC_Shot_Table ON " _
 '    & " Wireline_Run_Table.WRAuto = SWC_Shot_Table.WRAuto " _
 '    & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
 '    & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
 '    & " AND ((SWC_Shot_Table.WRAuto)= " & lCurrentSWCRun & "))" _
 '    & " ORDER BY SWC_Shot_Table.SWC_Number"
 '  Set rs_Shots = db.OpenRecordset(sSQL, dbOpenDynaset)
 
    rs_Shots.Filter = ""
 
    bNewQuery = False
    If Not (rs_Shots.EOF) Then
       Call btnQuery_Click
       ' btnQuery.SetFocus
       ' SendKeys "~"
    End If
    
    bNewQuery = False
    frameCuttings.ForeColor = &H12&
    btnQuery.Enabled = bNewQuery
    frameCuttings.Caption = "SWC Intervals"
    icount = rs_Shots.RecordCount
    frameCuttings.Caption = "SWC Shots  - " & Str$(icount)
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnreset_Click"
  Resume exit_sub
      
End Sub

Private Sub btnViewAbbs_Click()
  If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      If Not (ValidateLithology) Then
          Exit Sub
      Else
          WriteThisLithology (tabLithology.Tab)
          UpdateSummaryField
          UpdateSumTotal
          DoBatchUpdate
      End If
    End If
    
  frmAbbreviations.Show vbModal
  
End Sub



Private Sub cmbFluorescencePc_Change(index As Integer)
  cmbFluorescencePc(index).DataChanged = True
End Sub

Private Sub cmbFluorescencePc_GotFocus(index As Integer)
  bLithologyNeedsValidation = True
End Sub


Private Sub cmbFluorescencePc_LostFocus(index As Integer)
Dim i As Integer
    i = index
    SetTabStatus (i)
End Sub



Private Sub cmbPC_Change(index As Integer)
    Dim ipc As Integer
    Dim temp As Variant
    Dim s As String
    
    If tabLithology.Visible = False Then Exit Sub
    cmbPC(index).DataChanged = True
    temp = cmbPC(index).Text
    If IsNumeric(cmbPC(index)) Or Len(cmbPC(index)) > 0 Then
        cmbPC(index).Text = temp
        UpdateTabCaption index
    Else
        MsgBox "Enter a Number or Select Total"
    End If
End Sub
Private Sub cmbPC_Click(index As Integer)
On Error GoTo err_handler

    Dim ipc As Integer, itpc As Integer
    Dim temp As Variant
    Dim sQual As String
    Dim sTabCaption As String
    Dim i As Integer, ist As Integer, slen As Integer
    
    If IsNumeric(cmbPC(index)) Then ipc = val(cmbPC(index))
    temp = cmbPC(index)
    If temp = "Total" Then
        ' pc = 100 - SUM(all pcs for these lithologies)
        ipc = 100 - UpdateSumTotal(tabLithology.Tab)
        If (ipc > 100) Or (ipc < 0) Then
            ipc = 0
        End If
'        cmbPC(Index).AddItem ipc
'        Temp = cmbPC(Index).ListIndex = 12
'        cmbPC(Index).ItemData(12) = ipc
'        Temp = cmbPC(Index).ItemData(12)
        txtDummy.Text = Trim$(Format$(ipc)) 'Temp
        cmbPC(index).Text = Trim$(Format$(ipc))
'        cmbPC(Index).RemoveItem 12
    End If
    
'   update total caption
    itpc = val(Mid(txtTotal, InStr(txtTotal, "=") + 1, InStr(txtTotal, "%") - 1)) + ipc - OldPC
    txtTotal.Caption = "(Total = " & Trim(Int(itpc)) & "%)"
    If Int(itpc) = 100 Then
       txtTotal.ForeColor = &H8000&
    Else
       txtTotal.ForeColor = &HC0&
    End If
    
    OldPC = ipc
    
'   update tab caption
    UpdateTabCaption index



    'sTabCaption = tabLithology.TabCaption(Index)
    'If Right(sTabCaption, 1) = "%" Then
    '  slen = Len(sTabCaption)
    '  For i = 1 To Len(sTabCaption)
    '    ist = slen - i - 2
    '    If Mid(sTabCaption, ist, 1) = " " Then Exit For
    '  Next
    '  sTabCaption = Mid(sTabCaption, 1, ist - 1) & Str(OldPC) & " %"
    '  tabLithology.TabCaption(Index) = sTabCaption
    'End If
         
    bLithologyNeedsValidation = True
    txtDescription(index).SetFocus
    
        
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmbPC_Click"
  Resume exit_sub
      
End Sub

Private Sub cmbPC_GotFocus(index As Integer)
  OldPC = val(cmbPC(index))
  bLithologyNeedsValidation = True
End Sub

Private Sub cmbPC_LostFocus(index As Integer)
If cmbPC(index).Text = "Total" Then
    cmbPC(index).Text = val(txtDummy.Text)
End If

End Sub



Private Sub cmbPC_Validate(index As Integer, Cancel As Boolean)
  If Len(cmbPC(index)) = 0 Then
    MsgBox "Field must be greater than or equal to zero"
    cmbPC(index).SetFocus
  End If
End Sub


Private Sub cmbQPC_Change()
        ' Enable the query button and ' perform on-the-fly validation
    If Not (bIgnoreUpdates) Then
        bIgnoreUpdates = True
        If Not (cmbQPC.Text = MakeNumber(cmbQPC.Text)) Then
            Call RemoveNonNumber(cmbQPC)
        Else
            bNewQuery = True
            btnQuery.Enabled = True
        End If
        bIgnoreUpdates = False
    End If
    cmbQPC.DataChanged = True

End Sub
Private Sub cmbQPC_Click()
    bNewQuery = True
    btnQuery.Enabled = True

End Sub
Private Sub cmbQPC_GotFocus()
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
End Sub
Private Sub cmbQpc2_Change()
    ' Enable the query button and
    ' perform on-the-fly validation
    If Not (bIgnoreUpdates) Then
        bIgnoreUpdates = True
        If Not (cmbQpc2.Text = MakeNumber(cmbQpc2.Text)) Then
            Call RemoveNonNumber(cmbQpc2)
        Else
            bNewQuery = True
            btnQuery.Enabled = True
        End If
        bIgnoreUpdates = False
    End If
    cmbQpc2.DataChanged = True

End Sub
Private Sub cmbQpc2_Click()
    bNewQuery = True
    btnQuery.Enabled = True

End Sub
Private Sub cmbQpc2_GotFocus()
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
End Sub
Private Sub cmbQPCOperator_Change()
    bNewQuery = True
    btnQuery.Enabled = True
    cmbQPCOperator.DataChanged = True

End Sub
Private Sub cmbQPCOperator_Click()
    bNewQuery = True
    btnQuery.Enabled = True
End Sub
Private Sub cmbQPCOperator_GotFocus()
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
End Sub
Private Sub cmbQPCOperator2_Change()
    bNewQuery = True
    btnQuery.Enabled = True
    cmbQPCOperator2.DataChanged = True
End Sub
Private Sub cmbQPCOperator2_Click()
    bNewQuery = True
    btnQuery.Enabled = True
End Sub
Private Sub cmbQPCOperator2_GotFocus()
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
End Sub


Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "PSWC_Header"
   Call ConvertGridToExcel(Me, dbgShots, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdImportLAS_Click()
  Dim sCommand As String
  Dim pid As Long
  Dim sPath As String
  Dim icol As Integer
  
  If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
    iCurrentLith = tabLithology.Tab
    ' There's a lithology that needs validation
    If Not (ValidateLithology) Then
      Exit Sub
    Else
      WriteThisLithology (tabLithology.Tab)
      UpdateSummaryField
      UpdateSumTotal
      DoBatchUpdate
    End If
  End If
  
  
  sPath = "d:\development\utilities\Las"
' sPath = "'C:\Program Files\Microsoft Visual Studio\VB98\VB6.EXE'" _
'   & " /run d:\development\utilities\Las\lasmain.vbp"
 'sPath = app.path
  
  sCommand = sPath & "\LASMain.exe " _
    & " /cmd /DisplayUnit " & Cur_DisplayUnit _
    & " /Operation Import /Section SWC /WellID " & Current.Well.ID _
    & " /HoleID " & Current.Well.HoleID _
    & " /RunID " & lCurrentSWCRun
  
'  cmdImportLAS.Enabled = False
'  frmSWC.Enabled = False
'  pid = Shell(sCommand, vbNormalFocus)
'  If pid <> 0 Then
'    WaitForTermination pid
'  End If
'  frmSWC.Enabled = True
'  cmdImportLAS.Enabled = True
   
   'Load frmLASImport
ReDim sColumnNames(3)
   sColumnNames(1) = "GR"
   sColumnNames(2) = "Sonic_Delta_t"
   sColumnNames(3) = "Caliper_Size"
   frmLASImport.sColumnNames = Join(sColumnNames, "~")

ReDim sColumnNameDescriptions(3)
   sColumnNameDescriptions(1) = dbgShots.Columns(8).Caption
   sColumnNameDescriptions(2) = dbgShots.Columns(9).Caption
   sColumnNameDescriptions(3) = dbgShots.Columns(10).Caption
   frmLASImport.sColumnNameDescriptions = Join(sColumnNameDescriptions, "~")
   
   frmLASImport.Show vbModal, Me
   
   DoEvents
   Set frmLASImport = Nothing
   
  
' reset tdbgrid
  Screen.MousePointer = vbHourglass
  rs_Shots.Close
  RWEB_Open
  rs_Shots.ActiveConnection = cnRweb
  rs_Shots.open
  rs_Shots.ActiveConnection = Nothing
  RWEB_Close

  icol = dbgShots.Col
  MaxRow = rs_Shots.RecordCount
  dbgShots.ReBind
  If MaxRow > 0 Then
    rs_Shots.MoveLast
    dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
    Set rs_SWCLithologies = rs_Shots("Lithologies").value
    rs_SWCLithologies.Properties("Update Criteria") = adCriteriaKey
  End If
  
  dbgShots.Splits(0).ScrollBars = dbgAutomatic
  dbgShots.LeftCol = cLeftCol
  dbgShots.FirstRow = cFirstRow
  dbgShots.Col = icol
  
  
  Screen.MousePointer = vbNormal
  
  dbgShots.SetFocus
    
End Sub

Private Sub dbgShots_AfterColUpdate(ByVal ColIndex As Integer)
  If dbgShots.AddNewMode = dbgAddNewPending Then
    If Len(Trim(dbgShots.Columns(0))) > 0 _
      And Len(Trim(dbgShots.Columns(0))) > 0 _
    Then
      dbgShots.Update
    End If
  End If
End Sub

Private Sub dbgShots_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  
  If Len(dbgShots.Columns(ColIndex)) = 0 And ColIndex <> 0 _
    And ColIndex <> 1 _
  Then Exit Sub
  
  Select Case ColIndex
    Case 0, 1, 2, 6, 8, 9, 10, 14, 15, 17
      If Not IsNumeric(dbgShots.Columns(ColIndex)) Then
        MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
        Cancel = True
      End If
    Case Else
      '
  End Select
End Sub

Private Sub dbgShots_BeforeDelete(Cancel As Integer)
  Dim sMsg As String, i As Integer
  Dim lCurrentShotNumber As Long
  
  lCurrentShotNumber = rs_Shots!Shot_Number
   
  sMsg = "Delete SWC Shot " & lCurrentShotNumber _
   & " at " & Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs_Shots.Fields("SWC_Depth").value), "0.00") & " and associated lithologies?"
  i = MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete Shot?")
  
  If i = vbNo Then Cancel = -1
  
End Sub





Private Sub dbgShots_Click()
  On Error GoTo err_handler
    
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        iCurrentLith = tabLithology.Tab
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
            dbgShots.ReBind
            dbgShots.FirstRow = cFirstRow
            dbgShots.LeftCol = cLeftCol
        End If
    End If
    
   
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgShots_GotFocus"
  Resume exit_sub
End Sub

Private Sub dbgShots_ComboSelect(ByVal ColIndex As Integer)
  dbgShots.RefetchCol (ColIndex)
End Sub

Private Sub dbgShots_DragOver(Source As Control, X As Single, Y As Single, State As Integer)
Me.MousePointer = vbNoDrop
End Sub

Private Sub dbgShots_FirstRowChange(ByVal SplitIndex As Integer)
  cFirstRow = dbgShots.FirstRow
End Sub

Private Sub dbgShots_HeadClick(ByVal ColIndex As Integer)
On Error GoTo err_handler

  Dim bm As Variant
  
  If dbgShots.DataChanged Then dbgShots.Update
  If rs_Shots.EOF And rs_Shots.BOF Then
      GoTo exit_sub
  End If
  bm = rs_Shots.Bookmark
  
  Select Case ColIndex
    Case 0
     'sSQL_Shot = Mid(sSQL_Shot, 1, InStr(sSQL_Shot, "ORDER BY") - 1) _
     '  & " ORDER BY SWC_Shot_Table.SWC_Number"
     rs_Shots.Sort = "SWC_Number ASC"
    Case 2
    ' sSQL_Shot = Mid(sSQL_Shot, 1, InStr(sSQL_Shot, "ORDER BY") - 1) _
    '   & " ORDER BY SWC_Shot_Table.SWC_Depth"
      rs_Shots.Sort = "SWC_Depth ASC"
    Case Else
      Exit Sub
  End Select
    
    
'  lKey = rs_Shots![SWCAuto]
'  Set rs_Shots = db.OpenRecordset(sSQL_Shot, dbOpenDynaset)
'  dbgShots.Rebind
'  rs_Shots.FindFirst "[SWCAuto]=" & lKey
'  If rs_Shots.NoMatch = False Then
'    dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition - abs_Start)
'  End If
    
  dbgShots.ReBind
  rs_Shots.Bookmark = bm
  dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
     
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgShots_HeadClick"
  Resume exit_sub
Resume
End Sub


Private Sub dbgShots_LeftColChange(ByVal SplitIndex As Integer)
  cLeftCol = dbgShots.LeftCol
End Sub

Private Sub dbgShots_LostFocus()
  If dbgShots.DataChanged Then dbgShots.Update
  cFirstRow = dbgShots.FirstRow
End Sub



Private Sub dbgShots_OLEDragDrop(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
'MsgBox "Hello"
End Sub

Private Sub dbgShots_OLEDragOver(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
'Me.MousePointer = vbNoDrop
End Sub

Private Sub dbgShots_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

    Dim rpos As Long
    Dim xBottom As Variant
    Dim bSetLith As Boolean
  
    If dbgShots.AddNewMode <> dbgNoAddNew Then
      Call NoLithologiestoDisplay
      btnAddLith.Enabled = False
      frameLithologies.Caption = ""
      Exit Sub
    End If
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgShots.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
    ' store any changes pending to lithologies in previous cuttings record
      If rs_SWCLithologies.State = adStateOpen Then
         If rs_SWCLithologies.BOF = False _
           And rs_SWCLithologies.EOF = False _
         Then
           If rs_SWCLithologies.Status >= adRecNew _
             And rs_SWCLithologies.Status < adRecUnmodified _
           Then
             RWEB_Open
             Set rs_SWCLithologies.ActiveConnection = cnRweb
             rs_SWCLithologies.UpdateBatch
             Set rs_SWCLithologies.ActiveConnection = Nothing
             RWEB_Close
           End If
         End If
      End If
   
     
      bSetLith = IsNull(LastRow)
      If Not bSetLith Then bSetLith = rpos <> CLng(val(LastRow))
      If bSetLith Then
      
        rs_Shots.AbsolutePosition = rpos
        Set rs_SWCLithologies = rs_Shots("Lithologies").value
        rs_SWCLithologies.Properties("Update Criteria") = adCriteriaKey
      
        SetupCuttingsButtons
      
        If Not (rs_Shots.RecordCount = 0) Then
          If IsNull(rs_Shots!Shot_Number) Or IsNull(rs_Shots!SWC_Depth) Then
            frameLithologies.Caption = "Invalid Shot or Depth Values"
            frameCuttings.Caption = "Invalid Shot or Depth Values"
          Else
            Set fld = rs_Shots.Fields("SWC_Depth")
            xBottom = cu.getX(stbl, fld.Name, fld.value)
             
            frameLithologies.Caption = "SWC Shot " _
              & Trim(Str$(rs_Shots!Shot_Number)) _
              & "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
                
            frameCuttings.Caption = "SWC Shot " _
              & Trim(Str$(rs_Shots!Shot_Number)) _
              & "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
  
          End If
        Else
          frameLithologies.Caption = "Lithology Tabs - No Lithologies"
        End If
      
        UpdateLithologies 'dbgshots
      End If
    End If
     
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_RowColChange"
  Resume exit_sub
Resume
End Sub

Private Sub dbgShots_SelChange(Cancel As Integer)
' 'Call HighlightGridRow(dbgShots, dsShots)
' 'Cancel = True
'  Dim rpos As Long
'
'  On Error GoTo err_handler
'
  
  
  dbgShots.SetFocus
  
  
  
'  rpos = IndexFromBookmark(dbgShots.GetBookmark(0), 0)
'
'  If rpos >= abs_Start Then _
'    rs_Shots.AbsolutePosition = rpos
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".dbgShots_SelChange"
'  Resume exit_sub
'
End Sub

Private Sub dbgShots_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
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
        
    Dim NewVal As Variant
    Dim i As Integer, icount As Integer
    
On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark()

' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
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
            NewVal = dbgShots.Columns(i).defaultValue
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
            Exit Sub             ' It failed, so exit the event.
          Else
            icount = icount + 1  ' It worked, so count the columns updated
          End If
       End If
    Next i
 
    
    If icount > 0 Then
      rs_Shots.Update
      DataChanged = True
      DoBatchUpdate
    End If
    
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgShots_UnboundAddData"
  Resume exit_sub
  
End Sub

Private Sub dbgShots_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub dbgShots_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
  dbgShots.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_UnboundReadDataEx"
  Resume exit_sub
  
End Sub


Private Sub dbgShots_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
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
    
    Dim i As Integer, icount As Integer
    
On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, _
               RowBuf.value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
               Exit Sub              ' update failed, so exit the event.
            Else
               icount = icount + 1   ' count the number of columns updated
            End If
        End If
    Next i
    
    If icount > 0 Then
      rs_Shots.Update
      DataChanged = True
      DoBatchUpdate
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgShots_UnboundWriteData"
  Resume exit_sub
      
End Sub


Private Sub dbLith_Change(index As Integer)
  dbLith(index).DataChanged = True
End Sub

Private Sub dbLith_ComboSelect(index As Integer, ByVal ColIndex As Integer)
    UpdateTabCaption index
End Sub


Private Sub dbLith_GotFocus(index As Integer)
    If tabLithology.TabCaption(index) = "New Lithology" Then
        bLithologyNeedsValidation = False
    Else
        bLithologyNeedsValidation = True
    End If
    CancelOK = False
End Sub


Private Sub dbLith_Validate(index As Integer, Cancel As Boolean)
    If Not Me.Visible Then Exit Sub
    
    If CancelOK Then
        btnLithCancel(index).SetFocus
        SendKeys "~"
        'ElseIf IsNull(cmblith(Index)) Then
    ElseIf IsNull(dbLith(index).Columns(0).value) Then
        MsgBox "You must select a lithology from the dropdown list."
        Cancel = True
    ElseIf Trim$(dbLith(index).Columns(0).value) = "" Then
        MsgBox "You must select a lithology from the dropdown list."
        Cancel = True
    End If
End Sub


Private Sub dbLithQual_Change(index As Integer)
  dbLithQual(index).DataChanged = True
End Sub

Private Sub dbLithQual_ComboSelect(index As Integer, ByVal ColIndex As Integer)
    UpdateTabCaption index
End Sub


Private Sub dbLithQual_GotFocus(index As Integer)
    If tabLithology.TabCaption(index) = "New Lithology" Then
        bLithologyNeedsValidation = False
    Else
        bLithologyNeedsValidation = True
    End If
End Sub


Private Sub dbQLith_Change()
  dbQLith.DataChanged = True
End Sub

Private Sub dbQLith_ComboSelect(ByVal ColIndex As Integer)
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub dbQLith_GotFocus()
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        iCurrentLith = tabLithology.Tab
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
End Sub


Private Sub dbQQual_Change()
  dbQQual.DataChanged = True
End Sub

Private Sub dbQQual_ComboSelect(ByVal ColIndex As Integer)
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub dbQQual_GotFocus()
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        iCurrentLith = tabLithology.Tab
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
End Sub


Private Sub Form_Activate()
      
  If rs_Shots.RecordCount = 0 Then
  '  No cuttings, go automatically to the add screen
     bForcingAddCutting = True
  End If
        
End Sub


Private Sub Form_Load()
Dim sSQL_Lith As String
Dim sSQL_Head As String
Dim sSQL_Shape As String
Dim Xformation As XArrayDB
Dim i As Long, j As Long
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem
Dim sCap As String
    

  
  On Error GoTo err_handler

   FontFormControls Me
   
  lCurrentLoggingSuite = frmSWCMain.lCurrentLoggingSuite
  lCurrentSWCRun = frmSWCMain.lCurrentLoggingRun
  
    
' set units conversion object
  Set cu = frmSWCMain.cu
  stbl = "SWC_Shot_Table"
        
  
' fetch Autotext recordset
  sSql = "SELECT SCID, Shortcut, Expansion FROM ShortCut_Table"
  Set rsFound = New ADODB.Recordset
  rsFound.CursorLocation = adUseClient
  RWEB_Open
  Set rsFound.ActiveConnection = cnRweb
  Set frmCurLitho = Me  ' enables auto text edit form to work on current recordset
  rsFound.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rsFound("SCID").Properties("Optimize") = True
  rsFound("ShortCut").Properties("Optimize") = True
  rsFound("Expansion").Properties("Optimize") = True
  rsFound.Sort = "ShortCut ASC"
  Set rsFound.ActiveConnection = Nothing
  RWEB_Close
     
' setup lithology lookups
  SetLitho_Dictionary rsLitho_Dictionary
  

  dbgShots.Splits(0).ScrollBars = dbgAutomatic
  
 'setup formations tdbgdropdown
  GetFormations Xformation, cu, "", 1
  TDBDDFormations.Array = Xformation
  TDBDDFormations.Refresh
  dbgShots.Columns(3).ValueItems.Clear
  dbgShots.Columns(3).ValueItems.Translate = True
  
  Set cItem = New TrueDBGrid80.ValueItem
  For i = 1 To Xformation.UpperBound(1)
    cItem.DisplayValue = Xformation(i, 1)
    cItem.value = Xformation(i, 0)
    dbgShots.Columns(3).ValueItems.Add cItem
  Next
  
  SetupGridRecordSet
  
'
' set units labels on grid-column headings
'
' SWC Depth
  Set fld = rs_Shots.Fields("SWC_Depth")
  sCap = dbgShots.Columns(2).Caption
  dbgShots.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Sonic interval transit time
  Set fld = rs_Shots.Fields("Sonic_Delta_t")
  sCap = dbgShots.Columns(9).Caption
  dbgShots.Columns(9).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
        
' Charge Size
  Set fld = rs_Shots.Fields("Charge_Size")
  sCap = dbgShots.Columns(6).Caption
  dbgShots.Columns(6).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
        
' Caliper Size
  Set fld = rs_Shots.Fields("Caliper_Size")
  sCap = dbgShots.Columns(10).Caption
  dbgShots.Columns(10).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
                
' Wire Length
  Set fld = rs_Shots.Fields("Wire_Length")
  sCap = dbgShots.Columns(14).Caption
  dbgShots.Columns(14).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
                    
' Tension Pull
  Set fld = rs_Shots.Fields("Tension_Pull")
  sCap = dbgShots.Columns(15).Caption
  dbgShots.Columns(15).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Recovery_Length
  Set fld = rs_Shots.Fields("Recovery_Length")
  sCap = dbgShots.Columns(17).Caption
  dbgShots.Columns(17).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

    
  
' set UOM labels on formations dropdown grid
  sCap = TDBDDFormations.Columns(4).Caption
  TDBDDFormations.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", _
      "Actual_Prognosis_MD") & Mid(sCap, InStr(sCap, "(x") + 2)
      
  sCap = TDBDDFormations.Columns(5).Caption
  TDBDDFormations.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", _
      "Actual_Prognosis_TVD") & Mid(sCap, InStr(sCap, "(x") + 2)
      
    
  dbgShots.AllowAddNew = bWriteOK And modMain.blnWritePSWC
  dbgShots.AllowDelete = False 'bWriteOK
  dbgShots.AllowUpdate = bWriteOK And modMain.blnWritePSWC
  
     
  frameCuttings.Caption = "SWC Shots - " & MaxRow
  SetupCuttingsButtons
  frmSWC.tabLithology.Tabs = 6
  
    
    
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next 'exit_sub
    
End Sub







Private Sub Form_Unload(Cancel As Integer)
  
  On Error Resume Next

  If Not rs_SWCLithologies Is Nothing Then
    rs_SWCLithologies.Close
    Set rs_SWCLithologies = Nothing
  End If
  If Not rs_Shots Is Nothing Then
    rs_Shots.Close
    Set rs_Shots = Nothing
  End If
  If Not rsLitho_Dictionary Is Nothing Then
    rsLitho_Dictionary.Close
    Set rsLitho_Dictionary = Nothing
  End If
  If Not rsFound Is Nothing Then
    rsFound.Close
    Set rsFound = Nothing
  End If
  
' dbAutoText.Close
' Set dbAutoText = Nothing

End Sub







Sub WaitForTermination(pid As Long)
   
    Dim phnd As Long, res As Long
   
 
    phnd = OpenProcess(SYNCHRONIZE, 0, pid)
    
    Do While True
        res = WaitForSingleObject(phnd, 0)
        If res <> WAIT_TIMEOUT Then
          Exit Do
        End If
        
        DoEvents
    Loop
    
    Call CloseHandle(phnd)
    
End Sub

Private Sub WriteThisLithology(iCurrTab As Integer)
  
  ' Writes the current tab to the database
   
    
    Dim i As Integer
    Dim s As String
    
    On Error GoTo err_handler
    
 '  iCurrTab = tabLithology.Tab
    s = "Seq = " & Str$(iCurrTab + 1)
    rs_SWCLithologies.MoveFirst
    rs_SWCLithologies.Find s
    
    DataChanged = False
    
    If Not (rs_SWCLithologies.EOF) Then
      ' We've got a match
      ' rs_SWCLithologies.Edit
      

      
'       If dbLith(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_SWCLithologies.Fields("Lithology"), _
          dbLith(iCurrTab).Columns(0).value) _
        Then
          rs_SWCLithologies![Lithology] = dbLith(iCurrTab).Columns(0).value
          DataChanged = True
        End If
          
'       If dbLithQual(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_SWCLithologies.Fields("Lithology_Qualifier"), _
           dbLithQual(iCurrTab).Columns(0).value) _
        Then
          If dbLithQual(iCurrTab).Columns(0).value <> "" Then
            rs_SWCLithologies!Lithology_Qualifier = dbLithQual(iCurrTab).Columns(0).value
          Else
            rs_SWCLithologies!Lithology_Qualifier = Null
          End If
          DataChanged = True
        End If
        
        If cmbPC(iCurrTab).DataChanged Then
          rs_SWCLithologies!Lithology_PC = cmbPC(iCurrTab).Text
          DataChanged = True
        End If
          
        
        
        'Modified by PB on the 24/7/97
        If cmbFluorescencePc(iCurrTab).DataChanged Then
          If Not (IsNull(cmbFluorescencePc(iCurrTab).Text)) Then
            If val(cmbFluorescencePc(iCurrTab).Text) > 0 Then
                rs_SWCLithologies!Fluorescence_PC = val(cmbFluorescencePc(iCurrTab).Text)
            ElseIf (cmbFluorescencePc(iCurrTab).Text) = "Nil Dir" Then
                rs_SWCLithologies!Fluorescence_PC = -1
            ElseIf (cmbFluorescencePc(iCurrTab).Text) = "Trace" Then
                rs_SWCLithologies!Fluorescence_PC = 0.1
            Else
                rs_SWCLithologies!Fluorescence_PC = 0
            End If
          End If
          DataChanged = True
        End If
             
        s = txtDescription(iCurrTab).Text
        If txtDescription(iCurrTab).DataChanged Then
          If Not (Len(s) > 0) Then
              rs_SWCLithologies![Descriptions] = " "
          Else
              rs_SWCLithologies![Descriptions] = s
          End If
          DataChanged = True
        End If
        
        s = txtFluorescence(iCurrTab).Text
        If txtFluorescence(iCurrTab).DataChanged Then
          If Not (Len(s) > 0) Then
            rs_SWCLithologies![Fluorescence] = " "
          Else
            rs_SWCLithologies![Fluorescence] = s
          End If
          DataChanged = True
        End If
        
        i = iCurrTab
        SetTabStatus (i)
        
        If DataChanged Then rs_SWCLithologies.Update
        
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".WriteThisLithology"
  Resume Next 'exit_sub
      
End Sub


Private Sub HandleAutoText(txtbox As Control)
Dim iCursor As Integer, iOffset As Integer
Dim cThisChar As String
Dim sMacro As String
'Dim rsFound As DAO.Recordset
'Dim sSQL As String
Dim sExpansion As String
Dim bFoundEntry As Boolean

    On Error GoTo err_handler
    
    ' Given a textbox control, this Sub finds the last potential shortcut, searches for it in
    '   the AutoText database, and replaces the shortcut with it's expansion

    ' Pick up the potential shortcut by finding the preceding whitespace
    iCursor = txtbox.SelStart
    iOffset = 0
    
    If iCursor = 0 Then Exit Sub
    
    cThisChar = Mid$(txtbox.Text, iCursor - iOffset, 1)
    While (((iCursor - iOffset) > 0) And Not (IsWhiteSpace(cThisChar)))
    iOffset = iOffset + 1
        If ((iCursor - iOffset) > 0) Then
            If ((cThisChar = ",") Or (cThisChar = ".")) Then  'Modified by PB on the 15/6/97
                    Exit Sub
            End If
            cThisChar$ = Mid$(txtbox.Text, iCursor - iOffset, 1)
        End If
    Wend
    sMacro = Mid$(txtbox.Text, iCursor - iOffset + 1, iOffset)
    
    ' Check if this is suitable for a shortcut (ie len>0 and no punctuation)
    If (Len(sMacro) > 0) And (InStr(sMacro, "'") = 0) Then
    
      ' Find the shortcut in the list if possible
      ' sSQL = "SELECT * FROM ShortCut_Table WHERE [Shortcut] = " & sqlchar(sMacro)
      ' Set rsFound = dbAutoText.OpenRecordset(sSQL, dbOpenForwardOnly)
      
        rsFound.Filter = "Shortcut =" & SqlChar(sMacro)
      
      If rsFound.RecordCount > 0 Then
         bFoundEntry = False
         
         'Perform case sensitive check
         Do While Not rsFound.EOF
            If (sMacro = rsFound.Fields("Shortcut").value) Then
               sExpansion = rsFound.Fields("Expansion").value
                            
               bFoundEntry = True
               Exit Do
            End If   'Right case
            rsFound.MoveNext
         Loop
         
         'Now case in-sensitive check
         If Not bFoundEntry Then
            rsFound.MoveFirst
            sExpansion = rsFound.Fields("Expansion").value
         End If
                         
         ' Replace the shortcut with the expansion
         txtbox.Text = Left$(txtbox.Text, iCursor - iOffset) _
            & sExpansion _
            & Right$(txtbox.Text, Len(txtbox.Text) - iCursor)
                         
         ' Put the insertion pointer back in its right place!
         txtbox.SelStart = iCursor - iOffset + Len(sExpansion)
      End If      ' Found a match
        
     '  rsFound.Close
     '  Set rsFound = Nothing
        
    End If      ' string is suitable
    

exit_sub:
    On Error Resume Next
    rsFound.Filter = ""
    On Error GoTo 0
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleAutoText"
  Resume Next 'exit_sub
          

End Sub
Private Function QAppend(sExisting As String, sAdd As String) As String
    ' Used to make up the query string, adding the word AND
    ' as appropriate

    If (Len(sExisting) > 0) Then
        QAppend = sExisting & " AND "
    End If
    QAppend = QAppend & sAdd
End Function


Private Sub RemoveNonNumber(c As Control)
Dim iCur As Integer
    
    On Error GoTo err_handler
    
    iCur = c.SelStart
    'c.Text = left$(c.Text, Len(c.Text) - 1)
    c.Text = MakeNumber(c.Text)
    If iCur > 0 Then
        c.SelStart = iCur - 1
    Else
        c.SelStart = 0
    End If

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".RemoveNonNumber"
    Resume exit_sub
      
End Sub


Private Sub UpdateTabCaption(index As Integer)
Dim s As String, lIndex As Long
Dim sQual As String
Dim sLith As String
    
   sQual = Trim(dbLithQual(index).Columns(0).value)
    sLith = Trim(dbLith(index).Columns(0).value)
    
    If sQual <> "" Then
        rsLitho_Dictionary.Filter = "[Litho_Id] = " & sQual
        s = Left(rsLitho_Dictionary!Long_Desc, 5) & " "
    End If
    
    If sLith <> "" Then
        rsLitho_Dictionary.Filter = "[Litho_Id] = " & sLith
        s = s & rsLitho_Dictionary!Long_Desc & " "
    End If
 
  
    s = s & cmbPC(index) & "%"
    
    tabLithology.TabCaption(index) = s
  
End Sub


Private Function ValidateLithology() As Boolean
  ' Validate the current lithology
    
    Dim sValidate As String
    
    Dim i As Integer
    Dim sQual As String
    
    On Error GoTo err_handler
    
    bLithologyNeedsValidation = False
 '  iCurrentLith = tabLithology.Tab
    
    sValidate = ""
    
  ' Mandatory fields
    If dbLith(iCurrentLith).Columns(0).value = "" Then
        sValidate = "Lithology" & VMANDATORY
        Call MoveToTextBox(dbLith(iCurrentLith))
        
    ElseIf Not (Len(cmbPC(iCurrentLith).Text) > 0) Then
        sValidate = "Lithology_PC" & VMANDATORY
        Call MoveToTextBox(cmbPC(iCurrentLith))
    
   'String lengths not too long
  ' ElseIf (Len(cmbLith(iCurrentLith).Text) > 25) Then
  '     sValidate = "Lithology Field should be 25 characters or less"
  '     Call MoveToTextBox(cmbLith(iCurrentLith))
  ' ElseIf (Len(cmbLithQual(iCurrentLith).Text) > 25) Then
  '     sValidate = "Lithology_Qualifier Field should be 25 characters or less"
  '     Call MoveToTextBox(cmbLithQual(iCurrentLith))
    
  ' Double fields contain long data only
    ElseIf Not (IsValidDouble(cmbPC(iCurrentLith).Text)) Then
        sValidate = "Lithology %" & VNOTDOUBLE
        Call MoveToTextBox(cmbPC(iCurrentLith))
        
    ElseIf Not (IsValidDouble(cmbFluorescencePc(iCurrentLith).Text)) Then
        If Not ((cmbFluorescencePc(iCurrentLith).Text) = "Nil Dir" _
            Or (cmbFluorescencePc(iCurrentLith).Text) = "Trace") Then
                sValidate = "Fluorescence %" & VNOTVALIDTEXT
                Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
        Else
            If Not (S2D(cmbFluorescencePc(iCurrentLith).Text) >= 0# And _
                S2D(cmbFluorescencePc(iCurrentLith).Text) <= 100#) Then
                    sValidate = "Fluorescence %" & VOUTOFRANGE
                    Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
            Else
                If Not ((cmbFluorescencePc(iCurrentLith).Text) = "Nil Dir" _
                        Or (cmbFluorescencePc(iCurrentLith).Text) = "Trace") Then
                        sValidate = "Lithology %" & VNOTDOUBLE
                        Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
                End If
            End If
        End If
        
    
    ' Double fields contain positive data only
    ElseIf Not (S2D(cmbPC(iCurrentLith).Text) >= 0#) Then
        sValidate = "Lithology % should be greater than zero"
        Call MoveToTextBox(cmbPC(iCurrentLith))
        
    ElseIf Not (S2D(cmbFluorescencePc(iCurrentLith).Text) >= 0# And S2D(cmbFluorescencePc(iCurrentLith).Text) <= 100#) Then
        sValidate = "Fluorescence %" & VOUTOFRANGE
        Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
        
    End If
    
    If sValidate = "" Then
        ' No validation errors
        ValidateLithology = True
        bLithologyNeedsValidation = False
        'If Len(cmbLithQual(iCurrentLith).Text) > 0 Then
        '    cmbLithQual(iCurrentLith).SelStart = 0
        '    cmbLithQual(iCurrentLith).SelLength = 5
        '    sQual = cmbLithQual(iCurrentLith).SelText & "."
        'Else
        '    sQual = ""
        'End If
        'tabLithology.TabCaption(iCurrentLith) = sQual & " " & _
        '    cmbLith(iCurrentLith).Text & " " & _
        '    cmbPC(iCurrentLith).Text & " %"
            
'        AddUpdateLithology (iCurrentLith)
    Else
        i = MsgBox(sValidate, vbExclamation + vbOKOnly, "Lithology Validation Error")
        ValidateLithology = False
        bLithologyNeedsValidation = True
    End If

exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ValidateLithology"
  Resume exit_function
  
End Function







Private Sub tabLithology_Click(PreviousTab As Integer)
On Error GoTo err_handler
    
     Dim i As Integer
      
'     For i = 0 To 5
'       If tabLithology.TabEnabled(i) = False Then Exit Sub
'     Next
      
    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = PreviousTab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (PreviousTab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
   
    iCurrentLith = tabLithology.Tab
    
    cmbPC(tabLithology.Tab).SelLength = 0
    cmbFluorescencePc(tabLithology.Tab).SelLength = 0
   
   'Disable PreviousTab controls
   For i = 0 To 5
      If i <> tabLithology.Tab Then
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
'         chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
'         btnAddReport(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
'         btnAddReportB(i).Enabled = False
      End If
   Next
   
   'Enable current tab controls
   
   dbLithQual(tabLithology.Tab).Enabled = dbLithQual(tabLithology.Tab).Visible
   dbLith(tabLithology.Tab).Enabled = dbLith(tabLithology.Tab).Visible
   cmbPC(tabLithology.Tab).Enabled = cmbPC(tabLithology.Tab).Visible
'   chkUseDescription(tabLithology.Tab).Enabled = chkUseDescription(tabLithology.Tab).Visible
   btnLithOK(tabLithology.Tab).Enabled = btnLithOK(tabLithology.Tab).Visible
   btnLithCancel(tabLithology.Tab).Enabled = btnLithCancel(tabLithology.Tab).Visible
   txtDescription(tabLithology.Tab).Enabled = txtDescription(tabLithology.Tab).Visible
'   btnAddReport(tabLithology.Tab).Enabled = btnAddReport(tabLithology.Tab).Visible
   cmbFluorescencePc(tabLithology.Tab).Enabled = cmbFluorescencePc(tabLithology.Tab).Visible
   chkAutoText(tabLithology.Tab).Enabled = bEditOK  'bWriteOK 'chkAutoText(tabLithology.Tab).Visible
   txtFluorescence(tabLithology.Tab).Enabled = txtFluorescence(tabLithology.Tab).Visible
'   btnAddReportB(tabLithology.Tab).Enabled = btnAddReportB(tabLithology.Tab).Visible

   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".tabLithology_Click"
  Resume Next 'exit_sub

End Sub



Private Sub tabLithology_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  CancelOK = False
End Sub

Private Sub txtDescription_GotFocus(index As Integer)
  If tabLithology.TabCaption(index) = "New Lithology" Then
    bLithologyNeedsValidation = False
  Else
    bLithologyNeedsValidation = True
  End If
End Sub

Private Sub txtDescription_KeyPress(index As Integer, KeyAscii As Integer)

    If (chkAutoText(index).value = CHECKED) And ((KeyAscii = 32) Or (KeyAscii = 44) Or (KeyAscii = 46)) Then
        Call HandleAutoText(txtDescription(index))
    End If      ' Checked and lastchar=<space> or <,> or <.>
End Sub
Private Sub txtDescription_LostFocus(index As Integer)
Dim i As Integer
i = index
SetTabStatus (i)
End Sub




Private Sub txtFluorescence_GotFocus(index As Integer)
  If tabLithology.TabCaption(index) = "New Lithology" Then
    bLithologyNeedsValidation = False
  Else
    bLithologyNeedsValidation = True
  End If
End Sub

Private Sub txtFluorescence_KeyPress(index As Integer, KeyAscii As Integer)
    If (chkAutoText(index).value = CHECKED) And ((KeyAscii = 32) Or (KeyAscii = 44) Or (KeyAscii = 46)) Then
        Call HandleAutoText(txtFluorescence(index))
    End If      ' Checked and lastchar=<space> OR <,> OR <.>
End Sub
Private Sub UpdateSummaryField()
    ' Update the one-line summary field
    ' in the cuttings interval
    
    Dim s As String
    Dim L As Integer
    Dim bFirst As Boolean
    Dim SFL As String
    Dim bm As Variant
    
    On Error GoTo err_handler
    
    If Not DataChanged Then Exit Sub
    
    
    ' Move to the first lithology
    On Error Resume Next
        rs_SWCLithologies.MoveFirst
    On Error GoTo err_handler

    If Not (rs_SWCLithologies.EOF) Then
        s = ""
        bFirst = True
        SFL = ""
        Do Until (rs_SWCLithologies.EOF)
            If Not (bFirst) Then
                s = s & ", "
            End If
            bFirst = False
            If IsNumeric(rs_SWCLithologies!Fluorescence_PC) Then
              SFL = Str(rs_SWCLithologies!Fluorescence_PC)
            End If
            If SFL = Str(0.1) Then
                SFL = "Trace"
            Else
                SFL = SFL & "%"
            End If
            If rs_SWCLithologies!Fluorescence_PC > 0 Then
                If Not IsNull(rs_SWCLithologies!Lithology_Qualifier) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_SWCLithologies!Lithology_Qualifier
                    s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_SWCLithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_SWCLithologies!Lithology_PC)) _
                    & "%" & " (FL " & SFL & ")"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_SWCLithologies![Lithology]
                    s = s & Trim(rsLitho_Dictionary!Long_Desc) & " " & Trim(Str$(rs_SWCLithologies!Lithology_PC)) _
                    & "%" & " (FL " & SFL & ")"
                End If
            Else
                If Not IsNull(rs_SWCLithologies!Lithology_Qualifier) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_SWCLithologies!Lithology_Qualifier
                    s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_SWCLithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_SWCLithologies!Lithology_PC)) _
                    & "%"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_SWCLithologies![Lithology]
                    s = s & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_SWCLithologies!Lithology_PC)) _
                    & "%"
                End If
            End If
            
            rs_SWCLithologies.MoveNext
            
        Loop
    
        rs_SWCLithologies.MoveFirst
        
    Else
        s = NOLITHTEXT
    End If
    
    If Not (rs_Shots.EOF) Then
        bm = rs_Shots.Bookmark
    '   rs_Shots.Edit
        L = rs_Shots.Fields("Summary").DefinedSize
        If (Len(s) > L - 3) Then
            s = Left$(s, L - 3) & "..."
        End If
        rs_Shots![Summary] = s
        rs_Shots.Update
      
        rs_Shots.Bookmark = bm 'rs_Shots.LastModified
       
        dbgShots.RefetchRow (MakeBookmark(rs_Shots.AbsolutePosition))
        
        DoEvents
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateSummaryField"
  Resume Next 'exit_sub
  
End Sub
Private Sub txtFluorescence_LostFocus(index As Integer)
Dim i As Integer
i = index
SetTabStatus (i)

End Sub



Private Sub txtQBottom_Change()
    
    On Error GoTo err_handler
    
    ' Enable the query button and
    ' perform on-the-fly validation
    If Not (bIgnoreUpdates) Then
        bIgnoreUpdates = True
        If Not (txtQBottom.Text = MakeNumber(txtQBottom.Text)) Then
            Call RemoveNonNumber(txtQBottom)
        Else
            bNewQuery = True
            btnQuery.Enabled = True
        End If
        bIgnoreUpdates = False
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".txtQBottom_Change"
  Resume exit_sub
          
End Sub
Private Sub txtQBottom_GotFocus()

    On Error GoTo err_handler

    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".txtQBottom_GotFocus"
    Resume exit_sub
               
End Sub


Private Sub txtQTop_Change()
    
    On Error GoTo err_handler
    
    ' Enable the query button and
    ' perform on-the-fly validation
    If Not (bIgnoreUpdates) Then
        bIgnoreUpdates = True
        If Not (txtQTop.Text = MakeNumber(txtQTop.Text)) Then
            Call RemoveNonNumber(txtQTop)
        Else
            bNewQuery = True
            btnQuery.Enabled = True
        End If
        bIgnoreUpdates = False
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".txtQTop_Change"
  Resume exit_sub
           
End Sub
Private Sub txtQTop_GotFocus()

    On Error GoTo err_handler

    If bLithologyNeedsValidation And bWriteOK And modMain.blnWritePSWC Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".txtQTop_Change"
  Resume exit_sub

End Sub
Private Sub SetTabStatus(i As Integer)

' Checks the status of the tabs and loads the appropriate Picture for that tab

On Error GoTo err_handler

    'tabLithology.TabPicture(i) = Nothing
    If S2D(cmbFluorescencePc(i).Text) > 0 And (Len(txtDescription(i).Text) <= 15 Or txtDescription(i).Text = "as above") Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(1).Picture   'LoadPicture("Show.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) > 0 And (Len(txtDescription(i).Text) > 15) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(6).Picture   'LoadPicture("StarShow.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) = 0 And (Len(txtDescription(i).Text) > 15) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(3).Picture   'LoadPicture("Star.bmp")
    Else
        tabLithology.TabPicture(i) = Nothing
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetTabStatus"
  Resume exit_sub
       
End Sub
'Private Sub SetupResult(C As Control)
'On Error Resume Next
'    C.AddItem "Bought"
'    C.AddItem "Rejected"
'    C.AddItem "Empty"
'    C.AddItem "Lost In Hole"
'    C.AddItem "Misfire"
'
'End Sub
'Private Sub SetupRecovery(C As Control)
'On Error Resume Next
'    C.AddItem "No Recovery"
'    C.AddItem "Very Poor"
'    C.AddItem "Poor"
'    C.AddItem "Fair"
'    C.AddItem "Good"
'    C.AddItem "Very Good"
'    C.AddItem "Excellent"
'
'End Sub

'Private Sub SetupFormationTops(C As Control)
'On Error Resume Next
'    If Not rs_Formations.EOF Then
'        rs_Formations.MoveFirst
'        Do While Not rs_Formations.EOF
'            C.AddItem rs_Formations![Formation Name]
'            rs_Formations.MoveNext
'        Loop
'    End If
'End Sub
'Private Sub HighLightCurrentGridRow()
 '   Dim I As Integer
 '   Dim BM As String
   
    ' Clear the list of bookmarks
 '   For I = 0 To dbgShots.SelBookmarks.Count - 1
 '       dbgShots.SelBookmarks.Remove (I)
 '   Next I
    
    ' Add the current row to the bookmarks
    ' dbgShots.SelBookmarks.Add (dbgShots.Bookmark)
    'dbgShots.SelBookmarks.Add dsShots.Recordset.Bookmark
    
    ' Kill off that pesky cursor
 '   dbgShots.Col = 0
    
    ' Do things if there is a current cutting
 '   If Not (dsShots.Recordset.EOF) Then
  '      btnEditShots.Enabled = True
  '      btnDeleteShots.Enabled = True
  '      btnCopyShots.Enabled = True
  '      ' Set the lithology frame caption
  '      ' Changed By PB on the 7/5/97
  '      frameLithologies.Caption = _
  '          "SWC_Number " & _
  '          Trim(Str$(rs_Shots!SWC_Number)) & _
  '          " at " & Trim(Str$(rs_Shots!SWC_Depth))
  '
  '  Else
  '      btnEditShots.Enabled = False
  '      btnDeleteShots.Enabled = False
  '      btnCopyShots.Enabled = False
  '      ' Set the lithology frame caption
  '      ' Changed by PB on the 7/5/97
  '      frameLithologies.Caption = "No SWC Shots"
  '
  '  End If
  '  UpdateLithologies
'End Sub


Private Sub OpsDiary()
Dim dDate As Date
Dim savemaxrow As Long
Dim savemaxcol As Integer
    
    On Error GoTo err_handler
    
    DoBatchUpdate   'update pending changes
    
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    sRunSeq = lCurrentSWCRun  'rs_LoggingRuns![WRAuto]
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

Private Sub PasteFromClipboard()
Dim oPaste As PDSIPaste.StdFunctions

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oPaste = New PDSIPaste.StdFunctions
   
   oPaste.connectionString = cnRweb.connectionString
   oPaste.HoleID = Current.Well.HoleID              '"{674F6A02-6335-45B0-8E86-0B8BD6972811}"
   oPaste.PasteCaption = "Sidewall Cores"
   oPaste.UnitStr = Cur_DisplayUnit    '"ImperialUnits_Id"
   oPaste.WellID = Current.Well.ID              '"{A7BC1442-49E6-44AC-BB36-34E92E061E3E}"
   
   oPaste.DataTable = "SWC_Shot_Table"
   oPaste.PKeyName = "SWCAuto"
   oPaste.FKeyID = lCurrentSWCRun   '"{53A2B8F1-FE73-411A-970A-6848FAD3265D}"
   oPaste.FKeyName = "WRAuto"
   
   oPaste.InitGlobals
   
   'Fill data definition
   With oPaste
      .AddColumnDef "Shot_Number", "Shot Number", False, False, False
      .AddColumnDef "SWC_Number", "SWC Number", False, False, False
      .AddColumnDef "SWC_Depth", "SWC Depth (x {MD})", True, False, False
      .AddColumnDef "Bullet_Type", "Bullet Type", False, False, True, 25
      .AddColumnDef "Ring_Size", "Ring Size", False, False, True, 15
      .AddColumnDef "Charge_Size", "Charge Size (x)", True, False, False
      .AddColumnDef "Charge_Type", "Charge Type", False, False, True, 25
      
      .AddColumnDef "GR", "GR (GR)", False, False, False
      .AddColumnDef "Sonic_delta_t", "Sonic (x)", True, False, False
      .AddColumnDef "Caliper_Size", "Caliper Size (x)", True, False, False
      .AddColumnDef "Expected_Lithology", "Expected Lithology", False, False, True, 50
      '.AddColumnDef "Summary", "Summary", False, False, True, 50
      .AddColumnDef "Shot_Type", "Shot Type", False, False, True, 25
      
      .AddColumnDef "Wire_Length", "Wire Length (x)", True, False, False
      .AddColumnDef "Tension_Pull", "Tension Pull (x)", True, False, False

      .AddColumnDef "Result", "Result", False, False, True, 25

      .AddColumnDef "Recovery_Length", "Rec. Length (x)", True, False, False
      .AddColumnDef "Recovery_Quality", "Recovery Quality", False, False, True, 25
      .AddColumnDef "Comments", "Comments", False, False, True
      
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


Private Sub SetupGridRecordSet()
Dim sSQL_Lith As String
Dim sSQL_Head As String
Dim sSQL_Shape As String

  On Error GoTo err_handler
  
   ' The following 3 sql statements form a hierarchical recordset to hold
   ' swc core shots with their associated lithologies:-
   '
   sSQL_Head = "SELECT SWCAuto, WRAuto, Shot_Number, SWC_Number, SWC_Depth, " _
    & "Bullet_Type, Ring_Size, Charge_Size, GR, Sonic_Delta_t, Caliper_Size, " _
    & "Expected_Lithology, Shot_Type, Wire_Length, Tension_Pull, Result, " _
    & "Recovery_Length, Recovery_Quality, Comments, FTAuto, Charge_Type, " _
    & "Summary From SWC_Shot_Table WHERE (WRAuto = " & SqlChar(lCurrentSWCRun) & ") " _
    & " ORDER BY SWC_Shot_Table.SWC_Number"

    
  sSQL_Lith = "SELECT SWCDAuto, SWCAuto, Seq, Lithology, Lithology_PC, " _
   & "Descriptions, Fluorescence, Fluorescence_PC, Lithology_Qualifier " _
   & "From SWC_Descriptions_Table ORDER BY Seq "
 
    
  sSQL_Shape = "SHAPE {" & sSQL_Head & "} AS Core " _
    & "APPEND ({" & sSQL_Lith & "} AS Lithologies " _
    & "RELATE SWCAuto to SWCAuto) AS Lithologies "
    
  Set rs_Shots = New ADODB.Recordset
  rs_Shots.CursorLocation = adUseClient
  RWEB_Open
  rs_Shots.open sSQL_Shape, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Shots.Properties("Update Criteria") = adCriteriaKey
  Set rs_Shots.ActiveConnection = Nothing
  rs_Shots.Fields("SWC_Number").Properties("Optimize") = True
  rs_Shots.Fields("SWC_Depth").Properties("Optimize") = True
  RWEB_Close

  Set rs_SWCLithologies = New ADODB.Recordset
  rs_SWCLithologies.CursorLocation = adUseClient
  
  If (rs_Shots.EOF) Then bFirstTime = True
    
' setup tdbgrid
  MaxRow = rs_Shots.RecordCount
  MaxCol = 20
  dbgShots.ReBind
  If MaxRow > 0 Then
    rs_Shots.MoveLast
    dbgShots.Bookmark = MakeBookmark(rs_Shots.AbsolutePosition)
    Set rs_SWCLithologies = rs_Shots("Lithologies").value
    rs_SWCLithologies.Properties("Update Criteria") = adCriteriaKey
  End If
  
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordSet()"
    Resume Next 'exit_sub
End Sub
