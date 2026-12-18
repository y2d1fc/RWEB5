VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmRSWC 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Rotary Sidewall Cores"
   ClientHeight    =   9330
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11520
   HelpContextID   =   8
   Icon            =   "frmRSWC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9330
   ScaleWidth      =   11520
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin TrueDBGrid80.TDBDropDown TDBDDFormations 
      Height          =   2595
      Left            =   660
      TabIndex        =   2
      Top             =   690
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   4577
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
      ListField       =   "Depth Prognosis MD"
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
      Left            =   120
      TabIndex        =   27
      Top             =   5010
      Width           =   11295
      Begin VB.CommandButton btnViewAbbs 
         Caption         =   "A&bbrev."
         Height          =   375
         Left            =   9960
         TabIndex        =   105
         Top             =   2280
         Width           =   1095
      End
      Begin VB.CommandButton btnDeleteLith 
         Caption         =   "D&elete Tab"
         Height          =   375
         Left            =   9960
         TabIndex        =   103
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton btnAddLith 
         Caption         =   "Add &Tab"
         Height          =   375
         Left            =   9960
         TabIndex        =   102
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton btnOK 
         Caption         =   "&Close"
         Height          =   375
         Left            =   9960
         TabIndex        =   107
         Top             =   3720
         Width           =   1095
      End
      Begin VB.TextBox txtDummy 
         Height          =   375
         Left            =   9840
         TabIndex        =   106
         TabStop         =   0   'False
         Text            =   "Text1"
         Top             =   3000
         Visible         =   0   'False
         Width           =   375
      End
      Begin TabDlg.SSTab tabLithology 
         Height          =   3975
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   6
         TabHeight       =   529
         TabCaption(0)   =   "Tab 0"
         TabPicture(0)   =   "frmRSWC.frx":000C
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label8(0)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label7(0)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label6(0)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label9"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "dbLith(0)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "dbLithQual(0)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "cmbPC(0)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "txtFluorescence(0)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "txtDescription(0)"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "btnLithOK(0)"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "btnLithCancel(0)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "chkAutoText(0)"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "cmbFluorescencePc(0)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).ControlCount=   13
         TabCaption(1)   =   "Tab 1"
         TabPicture(1)   =   "frmRSWC.frx":0028
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "cmbFluorescencePc(1)"
         Tab(1).Control(1)=   "txtDescription(1)"
         Tab(1).Control(2)=   "btnLithOK(1)"
         Tab(1).Control(3)=   "btnLithCancel(1)"
         Tab(1).Control(4)=   "chkAutoText(1)"
         Tab(1).Control(5)=   "cmbPC(1)"
         Tab(1).Control(6)=   "txtFluorescence(1)"
         Tab(1).Control(7)=   "dbLithQual(1)"
         Tab(1).Control(8)=   "dbLith(1)"
         Tab(1).Control(9)=   "Label6(1)"
         Tab(1).Control(10)=   "Label7(1)"
         Tab(1).Control(11)=   "Label6(6)"
         Tab(1).Control(12)=   "Label8(6)"
         Tab(1).ControlCount=   13
         TabCaption(2)   =   "Tab 2"
         TabPicture(2)   =   "frmRSWC.frx":0044
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "cmbFluorescencePc(2)"
         Tab(2).Control(1)=   "txtFluorescence(2)"
         Tab(2).Control(2)=   "txtDescription(2)"
         Tab(2).Control(3)=   "btnLithOK(2)"
         Tab(2).Control(4)=   "btnLithCancel(2)"
         Tab(2).Control(5)=   "chkAutoText(2)"
         Tab(2).Control(6)=   "cmbPC(2)"
         Tab(2).Control(7)=   "dbLithQual(2)"
         Tab(2).Control(8)=   "dbLith(2)"
         Tab(2).Control(9)=   "Label6(2)"
         Tab(2).Control(10)=   "Label8(2)"
         Tab(2).Control(11)=   "Label7(2)"
         Tab(2).ControlCount=   12
         TabCaption(3)   =   "Tab 3"
         TabPicture(3)   =   "frmRSWC.frx":0060
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "cmbFluorescencePc(3)"
         Tab(3).Control(1)=   "txtFluorescence(3)"
         Tab(3).Control(2)=   "txtDescription(3)"
         Tab(3).Control(3)=   "btnLithOK(3)"
         Tab(3).Control(4)=   "btnLithCancel(3)"
         Tab(3).Control(5)=   "chkAutoText(3)"
         Tab(3).Control(6)=   "cmbPC(3)"
         Tab(3).Control(7)=   "dbLithQual(3)"
         Tab(3).Control(8)=   "dbLith(3)"
         Tab(3).Control(9)=   "Label6(3)"
         Tab(3).Control(10)=   "Label8(3)"
         Tab(3).Control(11)=   "Label7(3)"
         Tab(3).ControlCount=   12
         TabCaption(4)   =   "Tab 4"
         TabPicture(4)   =   "frmRSWC.frx":007C
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "cmbFluorescencePc(4)"
         Tab(4).Control(1)=   "txterrortextbox(4)"
         Tab(4).Control(2)=   "txtDescription(4)"
         Tab(4).Control(3)=   "btnLithOK(4)"
         Tab(4).Control(4)=   "btnLithCancel(4)"
         Tab(4).Control(5)=   "chkAutoText(4)"
         Tab(4).Control(6)=   "cmbPC(4)"
         Tab(4).Control(7)=   "txtFluorescence(4)"
         Tab(4).Control(8)=   "dbLithQual(4)"
         Tab(4).Control(9)=   "dbLith(4)"
         Tab(4).Control(10)=   "Label6(4)"
         Tab(4).Control(11)=   "Label8(4)"
         Tab(4).Control(12)=   "Label7(4)"
         Tab(4).Control(13)=   "Label8(1)"
         Tab(4).ControlCount=   14
         TabCaption(5)   =   "Tab 5"
         TabPicture(5)   =   "frmRSWC.frx":0098
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "cmbFluorescencePc(5)"
         Tab(5).Control(1)=   "txtFluorescence(5)"
         Tab(5).Control(2)=   "txtDescription(5)"
         Tab(5).Control(3)=   "btnLithOK(5)"
         Tab(5).Control(4)=   "btnLithCancel(5)"
         Tab(5).Control(5)=   "chkAutoText(5)"
         Tab(5).Control(6)=   "cmbPC(5)"
         Tab(5).Control(7)=   "dbLithQual(5)"
         Tab(5).Control(8)=   "dbLith(5)"
         Tab(5).Control(9)=   "Label6(5)"
         Tab(5).Control(10)=   "Label8(5)"
         Tab(5).Control(11)=   "Label7(5)"
         Tab(5).ControlCount=   12
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   5
            Left            =   -70200
            TabIndex        =   98
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   4
            Left            =   -70200
            TabIndex        =   86
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   2
            Left            =   -70200
            TabIndex        =   62
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   1
            Left            =   -70200
            TabIndex        =   49
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   0
            ItemData        =   "frmRSWC.frx":00B4
            Left            =   4800
            List            =   "frmRSWC.frx":00B6
            TabIndex        =   37
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   3
            Left            =   -70200
            TabIndex        =   74
            Top             =   2520
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   101
            Top             =   2880
            Width           =   9015
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   97
            Top             =   1440
            Width           =   9015
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   5
            Left            =   -66720
            TabIndex        =   94
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   5
            Left            =   -66720
            TabIndex        =   95
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   5
            Left            =   -66960
            TabIndex        =   99
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   5
            ItemData        =   "frmRSWC.frx":00B8
            Left            =   -70200
            List            =   "frmRSWC.frx":00BA
            TabIndex        =   92
            Top             =   840
            Width           =   735
         End
         Begin VB.TextBox txterrortextbox 
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   89
            Top             =   2880
            Width           =   9015
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   85
            Top             =   1440
            Width           =   9015
         End
         Begin VB.CommandButton btnLithOK 
            BackColor       =   &H00808000&
            Caption         =   "OK"
            Height          =   325
            Index           =   4
            Left            =   -66720
            TabIndex        =   82
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            BackColor       =   &H00808000&
            Caption         =   "Cancel"
            Height          =   325
            Index           =   4
            Left            =   -66720
            TabIndex        =   83
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   4
            Left            =   -66960
            TabIndex        =   87
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   4
            ItemData        =   "frmRSWC.frx":00BC
            Left            =   -70200
            List            =   "frmRSWC.frx":00BE
            TabIndex        =   80
            Top             =   840
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   77
            Top             =   2880
            Width           =   9015
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   73
            Top             =   1440
            Width           =   9015
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   3
            Left            =   -66720
            TabIndex        =   70
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   3
            Left            =   -66720
            TabIndex        =   71
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   3
            Left            =   -66960
            TabIndex        =   75
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   3
            ItemData        =   "frmRSWC.frx":00C0
            Left            =   -70200
            List            =   "frmRSWC.frx":00C2
            TabIndex        =   68
            Top             =   840
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   65
            Top             =   2880
            Width           =   9015
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   61
            Top             =   1440
            Width           =   9015
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   2
            Left            =   -66720
            TabIndex        =   58
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   2
            Left            =   -66720
            TabIndex        =   59
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   2
            Left            =   -66840
            TabIndex        =   63
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   2
            ItemData        =   "frmRSWC.frx":00C4
            Left            =   -70200
            List            =   "frmRSWC.frx":00C6
            TabIndex        =   56
            Top             =   840
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   109
            Top             =   2880
            Width           =   9015
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   48
            Top             =   1440
            Width           =   9015
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   1
            Left            =   -66720
            TabIndex        =   45
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   1
            Left            =   -66720
            TabIndex        =   46
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   1
            Left            =   -66840
            TabIndex        =   51
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   1
            ItemData        =   "frmRSWC.frx":00C8
            Left            =   -70200
            List            =   "frmRSWC.frx":00CA
            TabIndex        =   43
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   0
            Left            =   8160
            TabIndex        =   38
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   0
            Left            =   8280
            TabIndex        =   34
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   0
            Left            =   8280
            TabIndex        =   33
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   36
            Top             =   1440
            Width           =   9015
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   40
            Top             =   2880
            Width           =   9015
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   0
            ItemData        =   "frmRSWC.frx":00CC
            Left            =   4800
            List            =   "frmRSWC.frx":00CE
            TabIndex        =   31
            Top             =   840
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   53
            Top             =   2880
            Width           =   9015
         End
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   0
            Left            =   240
            TabIndex        =   29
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
            TabIndex        =   30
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   1
            Left            =   -74760
            TabIndex        =   41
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
            TabIndex        =   42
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   2
            Left            =   -74760
            TabIndex        =   54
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
            TabIndex        =   55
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   3
            Left            =   -74760
            TabIndex        =   66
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
            TabIndex        =   67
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   4
            Left            =   -74760
            TabIndex        =   78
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
            TabIndex        =   79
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   5
            Left            =   -74760
            TabIndex        =   90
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
            TabIndex        =   91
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
         Begin VB.Label Label9 
            Caption         =   "%"
            Height          =   255
            Left            =   5640
            TabIndex        =   111
            Top             =   2565
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   5
            Left            =   -69360
            TabIndex        =   93
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   4
            Left            =   -69360
            TabIndex        =   81
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   3
            Left            =   -69360
            TabIndex        =   69
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   2
            Left            =   -69360
            TabIndex        =   57
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   1
            Left            =   -69360
            TabIndex        =   44
            Top             =   885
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
            Index           =   5
            Left            =   -74760
            TabIndex        =   100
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
            TabIndex        =   96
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
            TabIndex        =   88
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
            TabIndex        =   84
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
            TabIndex        =   76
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
            TabIndex        =   72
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
            TabIndex        =   64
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
            TabIndex        =   60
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
            TabIndex        =   110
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
            Index           =   1
            Left            =   -74760
            TabIndex        =   47
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   0
            Left            =   5640
            TabIndex        =   32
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
            Index           =   0
            Left            =   240
            TabIndex        =   35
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
            Index           =   0
            Left            =   240
            TabIndex        =   39
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   6
            Left            =   -69360
            TabIndex        =   50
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
            Index           =   6
            Left            =   -74760
            TabIndex        =   52
            Top             =   2640
            Width           =   2055
         End
      End
      Begin TabDlg.SSTab tabNoLithologies 
         Height          =   3975
         Left            =   120
         TabIndex        =   112
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   1
         TabHeight       =   529
         TabCaption(0)   =   "No Lithologies"
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).ControlCount=   0
      End
      Begin VB.Label txtTotal 
         Alignment       =   2  'Center
         Caption         =   "(Total = 100%)"
         BeginProperty Font 
            Name            =   "Tahoma"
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
         TabIndex        =   104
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
      Height          =   4845
      Left            =   120
      TabIndex        =   0
      ToolTipText     =   "Click coloured headings to sort"
      Top             =   15
      Width           =   11295
      Begin VB.CommandButton cmdExportToExcel 
         Height          =   375
         Left            =   10305
         MaskColor       =   &H00FF00FF&
         Picture         =   "frmRSWC.frx":00D0
         Style           =   1  'Graphical
         TabIndex        =   113
         Top             =   1200
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton btnOpsDiary 
         Caption         =   "&Ops Diary..."
         Height          =   375
         Left            =   9960
         TabIndex        =   6
         Top             =   1680
         Width           =   1095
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
         Left            =   120
         TabIndex        =   8
         Top             =   3495
         Visible         =   0   'False
         Width           =   11055
         Begin VB.ComboBox cmbQPC 
            Height          =   315
            Left            =   3120
            TabIndex        =   18
            Top             =   720
            Width           =   615
         End
         Begin VB.CommandButton btnReset 
            Caption         =   "&Reset"
            Height          =   375
            Left            =   9840
            TabIndex        =   26
            Top             =   720
            Width           =   1095
         End
         Begin VB.CommandButton btnQuery 
            Caption         =   "&Query"
            Height          =   375
            Left            =   9840
            TabIndex        =   24
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cmbQPCOperator 
            Height          =   315
            ItemData        =   "frmRSWC.frx":0385
            Left            =   1320
            List            =   "frmRSWC.frx":0392
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   720
            Width           =   1695
         End
         Begin VB.TextBox txtQBottom 
            Height          =   285
            Left            =   2880
            TabIndex        =   12
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox txtQTop 
            Height          =   285
            Left            =   1920
            TabIndex        =   10
            Top             =   240
            Width           =   615
         End
         Begin VB.CommandButton btnHideQry 
            Caption         =   "&Hide..."
            Height          =   375
            Left            =   8400
            TabIndex        =   25
            Top             =   720
            Width           =   1215
         End
         Begin VB.ComboBox cmbQpc2 
            Height          =   315
            ItemData        =   "frmRSWC.frx":03B9
            Left            =   6780
            List            =   "frmRSWC.frx":03BB
            TabIndex        =   22
            Top             =   720
            Width           =   615
         End
         Begin VB.ComboBox cmbQPCOperator2 
            Height          =   315
            ItemData        =   "frmRSWC.frx":03BD
            Left            =   5280
            List            =   "frmRSWC.frx":03CA
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   720
            Width           =   1380
         End
         Begin TrueDBGrid80.TDBGrid dbQQual 
            Height          =   315
            Left            =   4500
            TabIndex        =   14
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
            Left            =   6360
            TabIndex        =   15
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
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "%"
            Height          =   195
            Left            =   3750
            TabIndex        =   19
            Top             =   780
            Width           =   120
         End
         Begin VB.Label Label4 
            Caption         =   "with percentage"
            Height          =   255
            Left            =   120
            TabIndex        =   16
            Top             =   780
            Width           =   1215
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "containing"
            Height          =   270
            Left            =   3480
            TabIndex        =   13
            Top             =   300
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "to"
            Height          =   375
            Left            =   2520
            TabIndex        =   11
            Top             =   300
            Width           =   375
         End
         Begin VB.Label Label1 
            Caption         =   "Show only intervals from"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   300
            Width           =   1815
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "%"
            Height          =   195
            Left            =   7440
            TabIndex        =   23
            Top             =   780
            Width           =   120
         End
         Begin VB.Label Label11 
            Caption         =   "and Fluorescence"
            Height          =   255
            Left            =   3960
            TabIndex        =   20
            Top             =   780
            Width           =   1350
         End
      End
      Begin VB.CommandButton btnCopyShots 
         Caption         =   "&Copy"
         Height          =   375
         Left            =   9960
         TabIndex        =   4
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton btnEditShots 
         Caption         =   "&Edit..."
         Height          =   375
         Left            =   9960
         TabIndex        =   108
         Top             =   720
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton btnDeleteShots 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   9960
         TabIndex        =   3
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton btnFilter 
         Caption         =   "&Filter Query"
         Height          =   375
         Left            =   9960
         TabIndex        =   7
         Top             =   2520
         Width           =   1095
      End
      Begin VB.CommandButton btnExport 
         Caption         =   "Export"
         Height          =   375
         Left            =   9960
         TabIndex        =   5
         ToolTipText     =   "Export Grid Data to HTML Format"
         Top             =   1200
         Visible         =   0   'False
         Width           =   1095
      End
      Begin TrueDBGrid80.TDBGrid dbgRcores 
         Height          =   1695
         Left            =   120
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
         Columns(0).Caption=   "Core Number"
         Columns(0).DataField=   "coreno"
         Columns(0).DataWidth=   23
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Core Depth  (x)  "
         Columns(1).DataField=   "core_Depth"
         Columns(1).DataWidth=   23
         Columns(1).ConvertEmptyCell=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Coring   Time    (x)  "
         Columns(2).DataField=   "Coring_time"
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
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Summary"
         Columns(4).DataField=   "summary"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   7
         Columns(5).Caption=   " Bit   Travel   (x)"
         Columns(5).DataField=   "Bit_travel"
         Columns(5).DataWidth=   255
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "% Cut"
         Columns(6).DataField=   "pc_cut"
         Columns(6).DataWidth=   255
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Cut    Length  (x)"
         Columns(7).DataField=   "cut_length"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Recovery Length  (x)"
         Columns(8).DataField=   "rec_length"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   1
         Columns(9)._MaxComboItems=   5
         Columns(9).ValueItems(0)._DefaultItem=   0
         Columns(9).ValueItems(0).Value=   "No Recovery"
         Columns(9).ValueItems(0).Value.vt=   8
         Columns(9).ValueItems(0).DisplayValue=   "No Recovery"
         Columns(9).ValueItems(0).DisplayValue.vt=   8
         Columns(9).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(9).ValueItems(1)._DefaultItem=   0
         Columns(9).ValueItems(1).Value=   "Poor"
         Columns(9).ValueItems(1).Value.vt=   8
         Columns(9).ValueItems(1).DisplayValue=   "Poor"
         Columns(9).ValueItems(1).DisplayValue.vt=   8
         Columns(9).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(9).ValueItems(2)._DefaultItem=   0
         Columns(9).ValueItems(2).Value=   "Fair"
         Columns(9).ValueItems(2).Value.vt=   8
         Columns(9).ValueItems(2).DisplayValue=   "Fair"
         Columns(9).ValueItems(2).DisplayValue.vt=   8
         Columns(9).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(9).ValueItems(3)._DefaultItem=   0
         Columns(9).ValueItems(3).Value=   "Good"
         Columns(9).ValueItems(3).Value.vt=   8
         Columns(9).ValueItems(3).DisplayValue=   "Good"
         Columns(9).ValueItems(3).DisplayValue.vt=   8
         Columns(9).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(9).ValueItems(4)._DefaultItem=   0
         Columns(9).ValueItems(4).Value=   "Very Good"
         Columns(9).ValueItems(4).Value.vt=   8
         Columns(9).ValueItems(4).DisplayValue=   "Very Good"
         Columns(9).ValueItems(4).DisplayValue.vt=   8
         Columns(9).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(9).ValueItems(5)._DefaultItem=   0
         Columns(9).ValueItems(5).Value=   "Excellent"
         Columns(9).ValueItems(5).Value.vt=   8
         Columns(9).ValueItems(5).DisplayValue=   "Excellent"
         Columns(9).ValueItems(5).DisplayValue.vt=   8
         Columns(9).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
         Columns(9).ValueItems.Count=   6
         Columns(9).Caption=   "Recovery Quality"
         Columns(9).DataField=   "rec_quality"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   4
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Separator Disk Used?"
         Columns(10).DataField=   "sep_disk"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Separator Disk Type"
         Columns(11).DataField=   "sep_disk_type"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Comments"
         Columns(12).DataField=   "comments"
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   13
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   2
         Splits(0).Size  =   510
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=13"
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
         Splits(0)._ColumnProps(16)=   "Column(1).ButtonHeader=1"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=1640"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1561"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(23)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(24)=   "Column(3).Width=3466"
         Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=3387"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=131584"
         Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(30)=   "Column(3).DropDownList=1"
         Splits(0)._ColumnProps(31)=   "Column(4).Width=7382"
         Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=7303"
         Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=131584"
         Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(37)=   "Column(5).Width=1614"
         Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=1535"
         Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(43)=   "Column(6).Width=1244"
         Splits(0)._ColumnProps(44)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(6)._WidthInPix=1164"
         Splits(0)._ColumnProps(46)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(48)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(49)=   "Column(7).Width=1535"
         Splits(0)._ColumnProps(50)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(7)._WidthInPix=1455"
         Splits(0)._ColumnProps(52)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(54)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(55)=   "Column(8).Width=1693"
         Splits(0)._ColumnProps(56)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(8)._WidthInPix=1614"
         Splits(0)._ColumnProps(58)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(60)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(61)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(62)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(64)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(65)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(66)=   "Column(9).Button=1"
         Splits(0)._ColumnProps(67)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(68)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(69)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(70)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(71)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(72)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(73)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(74)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(75)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(76)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(77)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(78)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(79)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(80)=   "Column(12).Width=5318"
         Splits(0)._ColumnProps(81)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(82)=   "Column(12)._WidthInPix=5239"
         Splits(0)._ColumnProps(83)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(84)=   "Column(12)._ColStyle=131584"
         Splits(0)._ColumnProps(85)=   "Column(12).Order=13"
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
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.alignment=2,.bold=-1,.fontsize=825"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=179,.parent=2,.namedParent=181"
         _StyleDefs(21)  =   "FilterBarStyle:id=182,.parent=1,.namedParent=184"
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
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=180,.parent=179"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=183,.parent=182"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=64,.parent=11"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=61,.parent=12,.bgcolor=&H80000001&"
         _StyleDefs(38)  =   ":id=61,.fgcolor=&H80000014&"
         _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=62,.parent=13"
         _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=63,.parent=15"
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=68,.parent=11"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=65,.parent=12,.bgcolor=&H80000001&"
         _StyleDefs(43)  =   ":id=65,.fgcolor=&H80000014&"
         _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=66,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=67,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=72,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=69,.parent=12,.bgcolor=&H80000016&"
         _StyleDefs(48)  =   ":id=69,.fgcolor=&H80000012&"
         _StyleDefs(49)  =   "Splits(0).Columns(2).FooterStyle:id=70,.parent=13"
         _StyleDefs(50)  =   "Splits(0).Columns(2).EditorStyle:id=71,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(3).Style:id=132,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(52)  =   "Splits(0).Columns(3).HeadingStyle:id=129,.parent=12,.alignment=2"
         _StyleDefs(53)  =   "Splits(0).Columns(3).FooterStyle:id=130,.parent=13,.alignment=2"
         _StyleDefs(54)  =   "Splits(0).Columns(3).EditorStyle:id=131,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(4).Style:id=168,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(56)  =   "Splits(0).Columns(4).HeadingStyle:id=165,.parent=12,.alignment=2"
         _StyleDefs(57)  =   "Splits(0).Columns(4).FooterStyle:id=166,.parent=13,.alignment=2"
         _StyleDefs(58)  =   "Splits(0).Columns(4).EditorStyle:id=167,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(5).Style:id=76,.parent=11,.alignment=2,.locked=0"
         _StyleDefs(60)  =   "Splits(0).Columns(5).HeadingStyle:id=73,.parent=12,.alignment=2"
         _StyleDefs(61)  =   "Splits(0).Columns(5).FooterStyle:id=74,.parent=13,.alignment=2"
         _StyleDefs(62)  =   "Splits(0).Columns(5).EditorStyle:id=75,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(6).Style:id=80,.parent=11,.alignment=2,.locked=0"
         _StyleDefs(64)  =   "Splits(0).Columns(6).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(65)  =   "Splits(0).Columns(6).FooterStyle:id=78,.parent=13,.alignment=2"
         _StyleDefs(66)  =   "Splits(0).Columns(6).EditorStyle:id=79,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(7).Style:id=144,.parent=11"
         _StyleDefs(68)  =   "Splits(0).Columns(7).HeadingStyle:id=141,.parent=12"
         _StyleDefs(69)  =   "Splits(0).Columns(7).FooterStyle:id=142,.parent=13"
         _StyleDefs(70)  =   "Splits(0).Columns(7).EditorStyle:id=143,.parent=15"
         _StyleDefs(71)  =   "Splits(0).Columns(8).Style:id=148,.parent=11"
         _StyleDefs(72)  =   "Splits(0).Columns(8).HeadingStyle:id=145,.parent=12"
         _StyleDefs(73)  =   "Splits(0).Columns(8).FooterStyle:id=146,.parent=13"
         _StyleDefs(74)  =   "Splits(0).Columns(8).EditorStyle:id=147,.parent=15"
         _StyleDefs(75)  =   "Splits(0).Columns(9).Style:id=152,.parent=11"
         _StyleDefs(76)  =   "Splits(0).Columns(9).HeadingStyle:id=149,.parent=12"
         _StyleDefs(77)  =   "Splits(0).Columns(9).FooterStyle:id=150,.parent=13"
         _StyleDefs(78)  =   "Splits(0).Columns(9).EditorStyle:id=151,.parent=15"
         _StyleDefs(79)  =   "Splits(0).Columns(10).Style:id=156,.parent=11"
         _StyleDefs(80)  =   "Splits(0).Columns(10).HeadingStyle:id=153,.parent=12"
         _StyleDefs(81)  =   "Splits(0).Columns(10).FooterStyle:id=154,.parent=13"
         _StyleDefs(82)  =   "Splits(0).Columns(10).EditorStyle:id=155,.parent=15"
         _StyleDefs(83)  =   "Splits(0).Columns(11).Style:id=160,.parent=11"
         _StyleDefs(84)  =   "Splits(0).Columns(11).HeadingStyle:id=157,.parent=12"
         _StyleDefs(85)  =   "Splits(0).Columns(11).FooterStyle:id=158,.parent=13"
         _StyleDefs(86)  =   "Splits(0).Columns(11).EditorStyle:id=159,.parent=15"
         _StyleDefs(87)  =   "Splits(0).Columns(12).Style:id=164,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(88)  =   "Splits(0).Columns(12).HeadingStyle:id=161,.parent=12,.alignment=2"
         _StyleDefs(89)  =   "Splits(0).Columns(12).FooterStyle:id=162,.parent=13,.alignment=2"
         _StyleDefs(90)  =   "Splits(0).Columns(12).EditorStyle:id=163,.parent=15"
         _StyleDefs(91)  =   "Named:id=29:Normal"
         _StyleDefs(92)  =   ":id=29,.parent=0,.alignment=2"
         _StyleDefs(93)  =   "Named:id=30:Heading"
         _StyleDefs(94)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(95)  =   ":id=30,.wraptext=-1"
         _StyleDefs(96)  =   "Named:id=31:Footing"
         _StyleDefs(97)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(98)  =   "Named:id=32:Selected"
         _StyleDefs(99)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(100) =   "Named:id=33:Caption"
         _StyleDefs(101) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(102) =   "Named:id=34:HighlightRow"
         _StyleDefs(103) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(104) =   "Named:id=35:EvenRow"
         _StyleDefs(105) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(106) =   "Named:id=36:OddRow"
         _StyleDefs(107) =   ":id=36,.parent=29"
         _StyleDefs(108) =   "Named:id=181:RecordSelector"
         _StyleDefs(109) =   ":id=181,.parent=30"
         _StyleDefs(110) =   "Named:id=184:FilterBar"
         _StyleDefs(111) =   ":id=184,.parent=29"
      End
   End
End
Attribute VB_Name = "frmRSWC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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
'Public lCurrentLoggingSuite As Long        ' Currentlogging suite.
Public lcurrentshot As String               ' Current SWC Shot sequence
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
'Private bFirstGotFocus As Boolean            ' Has the form had the focus before?
Private bForcingAddCutting As Boolean       ' Are we forcing the user to add a cutting?
Private Q1 As String, Q2 As String, Q3 As String    ' These are the strings relating to
Private Q4 As String, Q5 As String, Q6 As String    ' the last valid query
Private Q7 As String, Q8 As String
Private OldPC As Integer

Private CancelOK As Boolean
Private bEditOK As Boolean
Private lCurrentLoggingSuite As String
Dim rs_RCores As ADODB.Recordset, rs_RSWCLithologies As ADODB.Recordset
'Dim db As DAO.Database, dbAutoText As DAO.Database
Public rsFound As ADODB.Recordset           'Automatic abbreviation filler
Dim rsLitho_Dictionary As ADODB.Recordset   'translates lithology codes

Dim DataChanged As Boolean
Dim cFirstRow As Variant                        'current first visible grid row
Dim cLeftCol As Integer                         'current leftmost grid column


'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim iCurrentLith As Integer

Dim xLith(5) As XArrayDB
Dim xLithQual(5) As XArrayDB
Dim xQLith As XArrayDB
Dim xQQual As XArrayDB

Dim bInRest As Boolean
Dim bInReset As Boolean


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
    
    rs_RCores.AbsolutePosition = index
    
     
 '  delete dependent lithologies
    Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
    Do While Not rs_RSWCLithologies.EOF
      rs_RSWCLithologies.Delete
      rs_RSWCLithologies.MoveNext
    Loop
       
    RWEB_Open
    Set rs_RSWCLithologies.ActiveConnection = cnRweb
    rs_RSWCLithologies.UpdateBatch
    Set rs_RSWCLithologies.ActiveConnection = Nothing
         
    rs_RCores.Delete
    Set rs_RCores.ActiveConnection = cnRweb
    rs_RCores.UpdateBatch
    Set rs_RCores.ActiveConnection = Nothing
    RWEB_Close
    
    DeleteRow = True
    
' Calibrate scroll bars based on new dataset size
    dbgRcores.ApproxCount = MaxRow
    
exit_function:
   RWEB_Close
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
  Resume exit_function
  
End Function


Private Sub DoBatchUpdate()
    On Error GoTo err_handler
   
    If bWriteOK And modMain.blnWriteRSWC And DataChanged Then
      RWEB_Open
      Set rs_RCores.ActiveConnection = cnRweb
      rs_RCores.UpdateBatch
      Set rs_RCores.ActiveConnection = Nothing
      If rs_RSWCLithologies.State = adStateOpen Then
        Set rs_RSWCLithologies.ActiveConnection = cnRweb
        rs_RSWCLithologies.UpdateBatch
        Set rs_RSWCLithologies.ActiveConnection = Nothing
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

  Dim newMCAuto As String
' Dim iNextSeq As Long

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
' On Error Resume Next
' rs_RCores.MoveLast
' On Error GoTo err_handler
' If Not rs_RCores.EOF Then
'   iNextSeq = rs_RCores![Sequence] + 1
' Else
'   iNextSeq = 1
' End If
    
  rs_RCores.AddNew
  
On Error Resume Next
TryAgain:
  newMCAuto = CreateGUID
  rs_RCores![MCAuto] = newMCAuto
  If Err.Number = -2147217887 Then
    Err.Clear
    GoTo TryAgain
  End If
On Error GoTo err_handler
  
  rs_RCores![WRAuto] = lCurrentSWCRun
  rs_RCores.Update
'
' Calibrate the scroll bars based on the new dataset
' size.
    dbgRcores.ApproxCount = MaxRow
    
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
        bm = rs_RCores.Bookmark
        On Error GoTo err_handler
        
        rs_RCores.AbsolutePosition = index
     
        Select Case Col
            Case 0: GetUserData = rs_RCores![CoreNo]
            
            Case 1
              Set fld = rs_RCores.Fields("core_depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
              
            Case 2
              Set fld = rs_RCores.Fields("coring_time")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
              
            Case 3: GetUserData = rs_RCores![FTAuto]
            Case 4: GetUserData = rs_RCores![Summary]
            
            Case 5
              Set fld = rs_RCores.Fields("bit_travel")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              End If
              
            Case 6: GetUserData = rs_RCores.Fields("pc_cut").value
              
            Case 7
              Set fld = rs_RCores.Fields("cut_length")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              End If
              
            Case 8
              Set fld = rs_RCores.Fields("rec_length")
              X = cu.getX(stbl, fld.Name, fld.value)
              If Trim(cu.Label) = "mm" Then
                GetUserData = IIf(IsNull(X), Null, Format(X, "0"))
              Else
                GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              End If
            
            Case 9: GetUserData = rs_RCores![rec_quality]
            Case 10: GetUserData = rs_RCores![sep_disk]
            Case 11: GetUserData = rs_RCores![sep_disk_type]
            Case 12: GetUserData = rs_RCores![Comments]
            Case Else
            ' this should not have happened!
        End Select
        
        On Error Resume Next
        rs_RCores.Bookmark = bm
        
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


Public Sub Initialise(bEdit As Boolean)
' bEdit = TRUE ;    Allow cuttings/liths to be edited
' bEdit = FALSE;    Don't allow cuttings/liths to be edited
'                   (when adding to reports, ferinstance)
'Dim iWidth As Integer
Dim i As Integer
Dim icount As Integer
Dim ColIndex As Variant
Dim X As Integer
Dim cItem As TrueDBGrid80.ValueItem
            
    On Error GoTo err_handler

    'dbgRcores.Height = 3015
    dbgRcores.Height = frameCuttings.Height - dbgRcores.Top - (Screen.TwipsPerPixelY * 8) '3015
    dbgRcores.Splits(0).ScrollBars = dbgAutomatic
 '  Set SWC Shots Frame Properties
    frameCuttings.Caption = "SWC Shots"
    frameCuttings.ForeColor = &H12&
                    
    
  ' Setup all lithology tabs
    For i = 0 To MAXTABS - 1
        'cmblith(i).Clear
        InitGridCombo dbLith(i)
        'cmbLithQual(i).Clear
        InitGridCombo dbLithQual(i)
        
        cmbPC(i).Clear
        cmbFluorescencePc(i).Clear                      ' Added By PB on the 23/7/97
     '  following combos now set up in separate loops
     '  Call SetupLithologyCombo(cmblith(i))
     '  Call SetupLithQualCombo(cmbLithQual(i))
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
    
    InitGridCombo dbQLith
    InitGridCombo dbQQual
    
    'Allow to change for Filter
    dbQLith.AllowUpdate = True
    dbQQual.AllowUpdate = True
    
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
'   Call SetupLithologyCombo(cmbQLith)
'   Call SetupLithQualCombo(cmbQQual)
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
    'ColIndex = Array(8)
    'For X = 0 To 7
      dbgRcores.Columns(9).DropDownList = True
    'Next X
    
  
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

    
    
    Dim index As Long
    
    
    On Error GoTo err_handler
    
' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData = False
    Else
       
       rs_RCores.AbsolutePosition = index
    '  rs_RCores.Edit
     
       Select Case Col
            Case 0
              rs_RCores![CoreNo] = IIf(Len(Userval) = 0, Null, Userval)
            Case 1
              Set fld = rs_RCores.Fields("core_Depth")
              rs_RCores.Fields("core_Depth").value = cu.storeY(stbl, fld.Name, Userval)
            Case 2
              Set fld = rs_RCores.Fields("Coring_time")
              rs_RCores.Fields("Coring_time").value = cu.storeY(stbl, fld.Name, Userval)
            Case 3
              rs_RCores![FTAuto] = IIf(Len(Userval) = 0, Null, Userval)
            Case 4
              rs_RCores![Summary] = IIf(Len(Userval) = 0, Null, Userval)
            Case 5
              Set fld = rs_RCores.Fields("bit_travel")
              rs_RCores.Fields("bit_travel").value = cu.storeY(stbl, fld.Name, Userval)
            Case 6
              rs_RCores![pc_cut] = IIf(Len(Userval) = 0, Null, Userval)
            Case 7
              Set fld = rs_RCores.Fields("cut_length")
              rs_RCores.Fields("cut_length").value = cu.storeY(stbl, fld.Name, Userval)
            Case 8
              Set fld = rs_RCores.Fields("rec_length")
              rs_RCores.Fields("rec_length").value = cu.storeY(stbl, fld.Name, Userval)
            Case 9
              rs_RCores![rec_quality] = IIf(Len(Userval) = 0, Null, Userval)
            Case 10
              rs_RCores![sep_disk] = IIf(Len(Userval) = 0, Null, Userval)
            Case 11
              rs_RCores![sep_disk_type] = IIf(Len(Userval) = 0, Null, Userval)
            Case 12
              rs_RCores![Comments] = IIf(Len(Userval) = 0, Null, Userval)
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
      
End Function
Private Sub UpdateLithologies()

' Updates the lithology tabs
    
On Error GoTo err_handler

'    Dim lCurrentShot As string
     Dim sSql As String
     
'    Dim dDate As Date

    If rs_RCores.RecordCount = 0 Then
        ' No cuttings or lithologies
        Call NoLithologiestoDisplay
        Exit Sub
    End If
   
    
    
     lcurrentshot = rs_RCores![MCAuto]
     
    'dDate = rs_RCores![Date]
    'sSQL = " SELECT tblMCoreDescriptions.*,"
    '        & " FROM tblMcores INNER JOIN tblMCoreDescriptions ON tblMcores.MCAuto = " _
    '        & " tblMCoreDescriptions.MCAuto " _
    '        & " WHERE (((tblMcores.WRAUto)= " & lCurrentSWCRun & "))" _
    '        & " ORDER BY tblMCoreDescriptions.Sequence"

    
    
  ' sSQL = " SELECT [tblMCoreDescriptions].* FROM ((Wireline_Header_Table INNER JOIN Wireline_Run_Table " _
  '     & " ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN [tblMCores] ON " _
  '     & " Wireline_Run_Table.WRAuto = [tblMCores].WRAuto) INNER JOIN [tblMCoreDescriptions] ON " _
  '     & " [tblMCores].MCAuto = [tblMCoreDescriptions].MCAuto " _
  '     & " Where (((Wireline_Header_Table.[Well Sequence]) = " & WellID & ")" _
  '     & " And ((Wireline_Run_Table.WHAuto) = " & lCurrentLoggingSuite & ")" _
  '     & " And (([tblMCores].WRAuto) = " & lCurrentSWCRun & ")" _
  '     & " And (([tblMCoreDescriptions].MCAuto) = " & lCurrentShot & "))" _
  '     & " ORDER BY [tblMCoreDescriptions].Sequence "
    
  ' Set rs_RSWCLithologies = db.OpenRecordset(sSQL, dbOpenDynaset)
    
  ' On Error Resume Next
  ' rs_RSWCLithologies.MoveLast
  ' On Error GoTo err_handler
    
    If (rs_RSWCLithologies.RecordCount = 0) Then
        btnDeleteLith.Enabled = False
    Else
        If bAllowEditing And bWriteOK And modMain.blnWriteRSWC Then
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
  Resume exit_sub
        
End Sub

Private Sub SetupCuttingsButtons()
    
    On Error GoTo err_handler
    
    ' ## Only enable button if user has morning report read access
   btnOpsDiary.Enabled = modMain.blnReadMorningReport
    
    If rs_RCores.RecordCount = 0 Then
      ' No SWC
        btnDeleteShots.Enabled = False
        btnCopyShots.Enabled = False
      ' btnEditShots.Enabled = False
        btnAddLith.Enabled = False
        btnDeleteLith.Enabled = False
      ' btnInsertShot.Enabled = False
    Else
      ' Some SWC
        If bAllowEditing Then
            btnDeleteShots.Enabled = bWriteOK And modMain.blnWriteRSWC
            btnCopyShots.Enabled = bWriteOK And modMain.blnWriteRSWC
        '   btnEditShots.Enabled = writeok
            btnAddLith.Enabled = bWriteOK And modMain.blnWriteRSWC
            btnDeleteLith.Enabled = bWriteOK And modMain.blnWriteRSWC
        '   btnInsertShot.Enabled = True
        Else
            btnDeleteShots.Enabled = False
            btnCopyShots.Enabled = False
        '   btnEditShots.Enabled = False
            btnAddLith.Enabled = False
            btnDeleteLith.Enabled = False
       '    btnInsertShot.Enabled = False
        End If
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
    
    btnExport.Enabled = rs_RCores.RecordCount > 0
    
    ' The following are always off if editing isn't allowed
    If Not (bAllowEditing) Then
        OldbTF = bTF
        bTF = False
    End If
    btnEditShots.Enabled = IIf(bTF, bTF And bWriteOK And modMain.blnWriteRSWC, bTF)
    btnDeleteShots.Enabled = bTF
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
    
    dbgRcores.Enabled = bTF

    btnOK.Enabled = bTF

    bEditTab = b
    
'   disable previous screen tabs
    For i = 0 To iNTabs - 1
      tabLithology.TabEnabled(i) = bTF
    Next
    
    ' If there are no shots, then disable a few buttons
    If rs_RCores.EOF Then
        SetupCuttingsButtons
    End If
    
exit_sub:
  Exit Sub
   
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".AddTabDisableControls"
  Resume Next 'exit_sub
      

End Sub
Private Sub SetupLithTabs()
    
On Error GoTo err_handler
   
    Dim i As Integer
    Dim j As Integer
    Dim N As Integer
    Dim iPCSum As Integer
    Dim lBackColour As Long
    Dim bLocked As Boolean
    
  ' Sets up the lithology tabs from rs_RSWCLithologies recordset.  Assume
  ' only the first MAXTABS are relevant (!)
  ' Move to the first lithology
     
    On Error Resume Next
    rs_RSWCLithologies.MoveFirst
    On Error GoTo err_handler
    
    bEditOK = bWriteOK And modMain.blnWriteRSWC 'And HoleId = rs_Cuttings!HoleId
    
    i = 0
    iPCSum = 0
    If (rs_RSWCLithologies.RecordCount = 0) Then
      ' No lithologies to display
        NoLithologiestoDisplay
        Exit Sub
    End If
    
  ' Now fill the lithology tabs
    tabNoLithologies.Visible = True
    tabLithology.Visible = False
    i = 0
    Do While (Not (rs_RSWCLithologies.EOF) And (i < MAXTABS))
        tabLithology.TabVisible(i) = True
        
        xLith(i)(0, 0) = ""
        If Not IsNull(rs_RSWCLithologies.Fields("Lithology").value) Then
            xLith(i)(0, 0) = rs_RSWCLithologies.Fields("Lithology").value
        End If
        dbLith(i).ReBind
        
        'cmbLith(i).ListIndex = -1
        'If Not IsNull(rs_RSWCLithologies![Lithology]) Then
        '  For n = 0 To cmbLith(i).ListCount - 1
        '    If cmbLith(i).Column(2, n) = rs_RSWCLithologies![Lithology] Then
        '      cmbLith(i).ListIndex = n
        '      Exit For
        '    End If
        '  Next
        'End If
        
        xLithQual(i)(0, 0) = ""
        If Not IsNull(rs_RSWCLithologies.Fields("Lithology_Qualifier").value) Then
            xLithQual(i)(0, 0) = rs_RSWCLithologies.Fields("Lithology_Qualifier").value
        End If
        dbLithQual(i).ReBind
        
        'cmbLithQual(i).ListIndex = -1
        'If Not IsNull(rs_RSWCLithologies!Lithology_Qualifier) Then
        '  For n = 0 To cmbLithQual(i).ListCount - 1
        '    If cmbLithQual(i).Column(2, n) = rs_RSWCLithologies!Lithology_Qualifier Then
        '      cmbLithQual(i).ListIndex = n
        '      Exit For
        '    End If
        '  Next
        'End If
          
        
        If Not IsNull(rs_RSWCLithologies!Lithology_PC) Then
          cmbPC(i).Text = rs_RSWCLithologies!Lithology_PC
        Else
          cmbPC(i).Text = ""
        End If
        If rs_RSWCLithologies!Fluorescence_PC = 0.1 Then
            cmbFluorescencePc(i).Text = "Trace"
        ElseIf rs_RSWCLithologies!Fluorescence_PC = -1 Then
            cmbFluorescencePc(i).Text = "Nil Dir"
        Else
            If (Not IsNull(rs_RSWCLithologies!Fluorescence_PC)) Then
              cmbFluorescencePc(i).Text = rs_RSWCLithologies!Fluorescence_PC
            Else
              cmbFluorescencePc(i).Text = ""
            End If
        End If
        If Not IsNull(rs_RSWCLithologies!Lithology_PC) Then
          iPCSum = iPCSum + rs_RSWCLithologies!Lithology_PC
        End If
       
        UpdateTabCaption i
           
        txtDescription(i).Text = "" & rs_RSWCLithologies![Descriptions]
        txtFluorescence(i).Text = "" & rs_RSWCLithologies![Fluorescence]
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        SetTabStatus (i)
        If bAllowEditing Then
          ' Set editing properties here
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
            'btnAddReportB(i).Visible = False
            chkAutoText(i).Enabled = bEditOK
            dbLith(i).Enabled = bEditOK
            dbLithQual(i).Enabled = bEditOK
            cmbPC(i).Enabled = bEditOK
            cmbFluorescencePc(i).Enabled = bEditOK         'Modified by PB on the 23/7/97; by DF-J on 01/01/01
            txtDescription(i).Locked = bLocked
            txtDescription(i).BackColor = lBackColour
            txtFluorescence(i).Locked = bLocked
            txtFluorescence(i).BackColor = lBackColour
        Else
            txtDescription(i).Width = TBWIDTH1
            txtFluorescence(i).Width = TBWIDTH1
            'btnAddReport(i).Visible = True
            'btnAddReportB(i).Visible = True
            chkAutoText(i).Enabled = False
            dbLith(i).Enabled = False
            dbLithQual(i).Enabled = False
            cmbPC(i).Enabled = False
            cmbFluorescencePc(i).Enabled = False        'Modified by PB on the 23/7/97
            txtDescription(i).Locked = True
            txtDescription(i).BackColor = lBackColour
            txtFluorescence(i).Locked = True
            txtFluorescence(i).BackColor = lBackColour
        End If
        i = i + 1
        rs_RSWCLithologies.MoveNext
    Loop
    iNTabs = i
    ' Clear left-over tabs
    For i = iNTabs To MAXTABS - 1
        dbLith(i).Columns(0).Text = ""
        dbLithQual(i).Columns(0).Text = ""
        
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
            'btnAddReportB(i).Visible = False
        Else
            txtDescription(i).Width = TBWIDTH1
            txtFluorescence(i).Width = TBWIDTH1
            'btnAddReportB(i).Visible = True
        End If
        
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
         'chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
         'btnAddReport(i).Enabled = False
         cmbFluorescencePc(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
         'btnAddReportB(i).Enabled = False
        
    Next i
    
    btnAddLith.Enabled = (bWriteOK And modMain.blnWriteRSWC) And (rs_RSWCLithologies.RecordCount < MAXTABS)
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
        dbLith(i).Columns(0).Text = ""
        dbLithQual(i).Columns(0).Text = ""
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
    
   If rs_RCores.EOF Then
        ' No cuttings
        txtTotal.Caption = ""
        UpdateSumTotal = 0
        Exit Function
    End If
    
    ' Sum PCs for all lithologies
  ' Move to the first lithology
    On Error Resume Next
        rs_RSWCLithologies.MoveFirst
    On Error GoTo err_handler
    If IsMissing(iIgnoreThis) Then
        bDontAddAll = False
    Else
        bDontAddAll = True
    End If
    
    ipc = 0
    If rs_RSWCLithologies.State = adStateOpen Then
      Do While Not (rs_RSWCLithologies.EOF)
          If Not (bDontAddAll) Then
              ipc = ipc + CInt(rs_RSWCLithologies!Lithology_PC)
          ElseIf ((rs_RSWCLithologies![Seq] - 1) <> Int(iIgnoreThis)) Then
              ipc = ipc + CInt(rs_RSWCLithologies!Lithology_PC)
          End If
          rs_RSWCLithologies.MoveNext
      Loop
    End If
    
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
      
    On Error Resume Next
    rs_RSWCLithologies.MoveFirst
        
exit_function:
  Exit Function
  
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateSumTotal"
  Resume Next 'exit_function
      
End Function
Private Sub btnAddLith_Click()
  ' Adds a lithology.  Lithology is validated by
  ' pressing OK and deleted by hitting CANCEL
    
    On Error GoTo err_handler
    
    Dim sMsg As String
    Dim i As Integer
    
    If rs_RCores.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation Then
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
    dbLith(iNTabs).Columns(0).Text = ""
    dbLithQual(iNTabs).Columns(0).Text = ""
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
   'chkUseDescription(iNTabs).Enabled = chkUseDescription(iNTabs).Visible
   btnLithOK(iNTabs).Enabled = btnLithOK(iNTabs).Visible
   btnLithCancel(iNTabs).Enabled = btnLithCancel(iNTabs).Visible
   txtDescription(iNTabs).Enabled = txtDescription(iNTabs).Visible
   'btnAddReport(iNTabs).Enabled = btnAddReport(iNTabs).Visible
   cmbFluorescencePc(iNTabs).Enabled = cmbFluorescencePc(iNTabs).Visible
   chkAutoText(iNTabs).Enabled = chkAutoText(iNTabs).Visible
   txtFluorescence(iNTabs).Enabled = txtFluorescence(iNTabs).Visible
   'btnAddReportB(iNTabs).Enabled = btnAddReportB(iNTabs).Visible
    
   dbLith(iNTabs).SetFocus
     
exit_sub:
  Exit Sub
   
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAddLith_Click"
  Resume exit_sub
      
End Sub

Private Sub btnCopyShots_Click()
   
    On Error GoTo err_handler
    
    Dim sSql As String
    Dim iNextSeq As Long
    Dim fLastShotNumber As Double
 '  Dim rs_Write As adodb.Recordset
    Dim rs_Read As ADODB.Recordset
    Dim bLastRecord As Boolean
    Dim fLastRSWCDepth As Double
    Dim lcurrentshot As String
    Dim newMCAuto As String
    Dim rpos As Long
 '  Dim lCloneCurrentShot As Long
    Dim sSummary As String
    Dim temp As Long
    Dim intCount As Integer
    Dim icount As Long
    Dim save_bm As Variant
    Dim NewLithologies As Variant
    Dim i As Long
    
    
  ' exit if no data
    If rs_RCores.RecordCount = 0 Then
        Exit Sub
    End If
    
'   update pending edits
    DoBatchUpdate
    
    Screen.MousePointer = vbHourglass
    
    lcurrentshot = rs_RCores.Fields("MCAuto").value
    sSummary = "" & rs_RCores.Fields("Summary").value
    rpos = rs_RCores.AbsolutePosition
    save_bm = rs_RCores.Bookmark
    rs_RCores.MoveLast
    bLastRecord = (rs_RCores.AbsolutePosition = rpos)
           
   'Get the Next Sequence Number.
    'iNextSeq = rs_RCores![Sequence] + 1
    fLastShotNumber = IIf(IsNull(rs_RCores.Fields("coreno").value), 0, rs_RCores.Fields("coreno").value)
    fLastRSWCDepth = IIf(IsNull(rs_RCores.Fields("Core_Depth").value), 0, rs_RCores.Fields("Core_Depth").value)
    
    sSql = "Select * from [tblMCores] " _
      & "Where [MCAuto] = " & SqlChar(lcurrentshot)
      
    Set rs_Read = New ADODB.Recordset   'db.OpenRecordset(sSQL, dbOpenForwardOnly)
    RWEB_Open
    rs_Read.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_Read.ActiveConnection = Nothing
    RWEB_Close
    
  ' Copy the details of this cutting, changing the depths
    With rs_RCores
        .AddNew
        
On Error Resume Next
TryAgain:

        newMCAuto = CreateGUID
        !MCAuto = newMCAuto
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAgain
        End If
     
On Error GoTo err_handler
        
        .Fields("WRAuto").value = rs_Read.Fields("WRAuto").value
        .Fields("coreno").value = fLastShotNumber + 1
        .Fields("Core_Depth").value = cu.storeY("tblMcores", "Core_Depth", 9999.9) '9999.9
        .Fields("FTAuto").value = rs_Read.Fields("FTAuto").value
        .Fields("Summary").value = rs_Read.Fields("Summary").value
        .Fields("Coring_time").value = rs_Read.Fields("Coring_time").value
        .Fields("bit_travel").value = rs_Read.Fields("bit_travel").value
        .Fields("pc_cut").value = rs_Read.Fields("pc_cut").value
        .Fields("cut_length").value = rs_Read.Fields("cut_length").value
        .Fields("rec_length").value = rs_Read.Fields("rec_length").value
        .Fields("rec_quality").value = rs_Read.Fields("rec_quality").value
        .Fields("sep_disk").value = rs_Read.Fields("sep_disk").value
        .Fields("sep_disk_type").value = rs_Read.Fields("sep_disk_type").value
        .Fields("Comments").value = ""
        .Update
        
     End With
     
     
     RWEB_Open
     Set rs_RCores.ActiveConnection = cnRweb
     rs_RCores.UpdateBatch adAffectAllChapters
     Set rs_RCores.ActiveConnection = Nothing
     RWEB_Close
        
     rs_Read.Close
     Set rs_Read = Nothing
     
     rs_RCores.Bookmark = save_bm
     Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
  '              0,        1,      2,        3,           4,
  '     SELECT MCDAuto, MCAuto, Sequence, Lithology, Lithology_PC, " _
  '          5,            6,            7,                 8,
  '  & "Description, Fluorescence, Fluorescence_PC, Lithology_Qualifier " _
  '  & "FROM tblMCoreDescriptions ORDER BY Sequence
        
     NewLithologies = Empty
     If rs_RSWCLithologies.RecordCount > 0 Then
        NewLithologies = rs_RSWCLithologies.GetRows
     End If
     icount = rs_RSWCLithologies.RecordCount
     intCount = 0
    
     If icount > 0 Then
       rs_RCores.MoveLast
       
       Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
       
       With rs_RSWCLithologies
       For i = 0 To icount - 1
         intCount = intCount + 1
         .AddNew
         
         On Error Resume Next
TryAndTryAgain:

        .Fields("MCDAuto").value = CreateGUID
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAndTryAgain
        End If
        On Error GoTo err_handler
         
         
       ' ![Date] = Date
         .Fields("Seq").value = NewLithologies(2, i)
         .Fields("Lithology").value = NewLithologies(3, i)
         !Lithology_Qualifier = NewLithologies(8, i)
         !Lithology_PC = NewLithologies(4, i)
         !Fluorescence_PC = NewLithologies(7, i)
  '      !Use_for_Report = 0
         
         If bLastRecord Then
            If (NewLithologies(5, i) = NODESCRIPTIONTEXT Or _
                NewLithologies(5, i) = "<None>") Then
              .Fields("Descriptions").value = NODESCRIPTIONTEXT
            Else
              .Fields("Descriptions").value = ASABOVETEXT
            End If
            If (NewLithologies(6, i) = NODESCRIPTIONTEXT Or _
                NewLithologies(6, i) = "<None>") Then
               .Fields("Fluorescence").value = NODESCRIPTIONTEXT
            Else
               .Fields("Fluorescence").value = Empty
            End If
         Else
            .Fields("Descriptions").value = NewLithologies(5, i)
            .Fields("Fluorescence").value = NewLithologies(6, i)
         End If
         .Update
         
       Next
       End With
       
     End If
      
     rs_RCores.MoveLast
     Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
     RWEB_Open
     Set rs_RSWCLithologies.ActiveConnection = cnRweb
     rs_RSWCLithologies.UpdateBatch
     Set rs_RSWCLithologies.ActiveConnection = Nothing
      
     Set rs_RCores.ActiveConnection = cnRweb
     rs_RCores.Close
     rs_RCores.open
     Set rs_RCores.ActiveConnection = Nothing
     RWEB_Close
    
     rs_RCores.MoveLast
     Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
    
      
    
    
     UpdateLithologies
     MaxRow = rs_RCores.RecordCount
     dbgRcores.ReBind
  '  rs_RCores.Bookmark = rs_RCores.LastModified
     If rs_RCores.RecordCount > 0 Then
       rs_RCores.MoveLast
       dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition)
       dbgRcores.LeftCol = cLeftCol
       dbgRcores.Col = cLeftCol
     End If
     SetupCuttingsButtons
     UpdateSummaryField

exit_sub:
   RWEB_Close
    Screen.MousePointer = vbDefault
  Exit Sub
  
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnCopyShots_Click"
  Resume Next 'exit_sub
  
End Sub
Private Sub btnCopyShots_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...   ' ...Event handler here

End Sub
Private Sub btnDeleteLith_Click()
    Dim i As Integer
    Dim s As String
    Dim iCurrLith As Integer
    Dim N As Long
    Dim icol As Integer
    
    On Error GoTo err_handler
    
    If rs_RCores.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation Then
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
    s = "Delete this Lithology?" & vbCr & vbCr
    s = s & """" & tabLithology.TabCaption(tabLithology.Tab) & """"

    i = MsgBox(s, vbExclamation + vbYesNo, _
                "Cuttings Description Header")
    If (i <> vbYes) Then
        Exit Sub
    End If
    
    ' Delete the lithology
    iCurrLith = tabLithology.Tab
    s = "Seq = " & Str$(iCurrLith + 1)
    rs_RSWCLithologies.MoveFirst
    rs_RSWCLithologies.Find s
    
    ' Couldn't find the lithology which matched this tab
    If rs_RSWCLithologies.EOF Then
        i = MsgBox("Lithology Sequence Error", vbExclamation + vbOKOnly, _
                    "Cuttings Description Header")
        Exit Sub
    End If
    rs_RSWCLithologies.Delete
    ' Renumber the lithologies.  Lithologies are ORDERed in the
    '   recordset by [Sequence].  The current record is now the
    '   first after the deleted lithology
 
    N = rs_RSWCLithologies.RecordCount
     
    If N > 0 Then
        rs_RSWCLithologies.MoveFirst
        For i = 1 To N
        '   rs_RSWCLithologies.Edit
            rs_RSWCLithologies![Seq] = i
            rs_RSWCLithologies.Update
            rs_RSWCLithologies.MoveNext
        Next i
    End If
    
    DataChanged = True
    SetupLithTabs
    UpdateSummaryField
    UpdateSumTotal
    DoBatchUpdate
    icol = dbgRcores.Col
    dbgRcores.ReBind
    dbgRcores.LeftCol = cLeftCol
    dbgRcores.Col = icol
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
Dim lCurrentShotNumber As Variant
Dim lCurrentSWCNumber As Long
Dim rpos As Long
Dim lErr As Long
Dim sErr As String
Dim bInTrans As Boolean
Dim icol As Integer

    On Error GoTo err_handler
    
    If bLithologyNeedsValidation Then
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
    
    rpos = IndexFromBookmark(dbgRcores.GetBookmark(0), 0)
    lCurrentShotNumber = rs_RCores![CoreNo]
    If rpos >= abs_Start Then
        If Not IsNull(lCurrentShotNumber) And Not IsNull(rs_RCores![Core_Depth]) Then
            sMsg = "Delete SWC Shot " & lCurrentShotNumber _
                & " at " & Format(cu.getX("tblMCores", "Core_Depth", rs_RCores.Fields("Core_Depth").value), "0.00") & " and associated lithologies?"
            i = MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete Shot?")
            If i = vbNo Then
                Exit Sub
            End If
        End If
      
    Screen.MousePointer = vbHourglass
      
        rs_RCores.AbsolutePosition = rpos
    
       
        'delete dependent lithologies
        RWEB_Open
        Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
        If rs_RSWCLithologies.RecordCount > 0 Then
           cnRweb.Execute "Delete from tblMCoreDescriptions where MCAuto = " & SqlChar(rs_RCores!MCAuto)
        End If
        
        cnRweb.Execute "Delete from tblMCores where MCAuto = " & SqlChar(rs_RCores!MCAuto)
       
'       cnRweb.BeginTrans
'       bInTrans = True
'
'       NavDeleteForeignKey "tblMCores", rs_RCores.Fields("MCAuto").Value, 0, False, True
'
'       cnRweb.CommitTrans
'       bInTrans = False
        
        Set rs_RCores.ActiveConnection = cnRweb
        rs_RCores.Close
        rs_RCores.open
        Set rs_RCores.ActiveConnection = Nothing
        RWEB_Close
     
        icol = dbgRcores.Col
        MaxRow = rs_RCores.RecordCount
        dbgRcores.ReBind
        If rs_RCores.RecordCount > 0 Then
           If MaxRow < rpos Then
             rs_RCores.MoveLast
             dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition)
           Else
             dbgRcores.ApproxCount = MaxRow
           End If
           
         
            ' rs_RSWCLithologies points to the lithologies
            ' Move to the first lithology
            On Error Resume Next
            fThisShot = rs_RCores![CoreNo]
            lThisSWCShot = rs_RCores![CoreNo]
            On Error GoTo err_handler
            
            UpdateLithologies
        
        End If
     
        SetupCuttingsButtons
        dbgRcores.LeftCol = cLeftCol
        dbgRcores.Col = icol
     
     
    ' Else
    '   tabNoLithologies.Visible = True
    '   tabLithology.Visible = False
    '   bForcingAddCutting = True
    '   btnAddShots.SetFocus
    '   SendKeys "~"
    ' End If
  
    End If
    
exit_sub:
    Set rs_RCores.ActiveConnection = Nothing
    RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    LogError lErr, sErr, Me.Name & ".btnDeleteShots_Click"
    Resume Next 'exit_sub

End Sub


Private Sub btnEditShots_Click()
 '  Dim rsClone As adodb.Recordset
 '  Dim bNoPrevious As Boolean
 '  Dim lThisSeq As Long
 '  Dim sSQL As String
 '  Dim dDateBefore As Date
 '  Dim dDateAfter As Date
 '
    ' Edit cutting
 '  frmRSWCShotsAE.InitialiseEdit
 '
 '  Call SetupLithologyCombo(frmRSWCShotsAE.cmbExpectedLithology)
 '
 '
 '' Set initial textboxes here
 '  frmRSWCShotsAE.txtSWCShotNumber.Text = rs_RCores!Shot_Number
 '  frmRSWCShotsAE.txtSWCNumber.Text = rs_RCores!SWC_Number
 '  frmRSWCShotsAE.txtSWCDepth.Text = rs_RCores!SWC_Depth
 '  frmRSWCShotsAE.cmbBulletType.Text = rs_RCores!Bullet_Type
 '  frmRSWCShotsAE.cmbRingSize.Text = "" & rs_RCores!Ring_Size
 '  frmRSWCShotsAE.txtSWCChargeType.Text = rs_RCores!Charge_Type
 '  frmRSWCShotsAE.txtSWCChargeSize.Text = "" & rs_RCores!Charge_Size
 '  frmRSWCShotsAE.txtSWCWireLength.Text = "" & rs_RCores!Wire_Length
 '  frmRSWCShotsAE.cmbFormations.Text = rs_RCores![Formation]
 '  frmRSWCShotsAE.cmbShotType.Text = "" & rs_RCores!Shot_Type
 '  frmRSWCShotsAE.cmbExpectedLithology.Text = "" & rs_RCores!Expected_Lithology
 '  frmRSWCShotsAE.txtSWCGR.Text = "" & rs_RCores![GR]
 '  frmRSWCShotsAE.txtSWCSonic.Text = "" & rs_RCores!Sonic_Delta_t
 '  frmRSWCShotsAE.txtSWCHoleSize.Text = "" & rs_RCores!Caliper_Size
 '  frmRSWCShotsAE.txtSWCTensionPull.Text = "" & rs_RCores!Tension_Pull
 '  frmRSWCShotsAE.txtSWCRecoveryLength.Text = "" & rs_RCores!Recovery_Length
 '  frmRSWCShotsAE.cmbRecoveryQuality.Text = "" & rs_RCores!Recovery_Quality
 '  frmRSWCShotsAE.cmbResult.Text = "" & rs_RCores![result]
 '  frmRSWCShotsAE.txtSWCComments.Text = "" & rs_RCores![Comments]
 '  lThisSeq = rs_RCores![Sequence]
 '
    ' Show the form
 '  frmRSWCShotsAE.Show vbModal
    
 '  If frmRSWCShotsAE.RetVal = OK Then
        ' Add the data in here
        
 '      dsShots.Recordset.Edit
 '      rs_RCores!Shot_Number = frmRSWCShotsAE.txtSWCShotNumber.Text
 '      rs_RCores!SWC_Number = frmRSWCShotsAE.txtSWCNumber.Text
 '      rs_RCores!SWC_Depth = frmRSWCShotsAE.txtSWCDepth.Text
 '      rs_RCores!Bullet_Type = frmRSWCShotsAE.cmbBulletType.Text
 '      rs_RCores!Ring_Size = Val(frmRSWCShotsAE.cmbRingSize.Text)
 '      rs_RCores!Charge_Type = frmRSWCShotsAE.txtSWCChargeType.Text
 '      rs_RCores!Charge_Size = Val(frmRSWCShotsAE.txtSWCChargeSize.Text)
 '      rs_RCores!Wire_Length = Val(frmRSWCShotsAE.txtSWCWireLength.Text)
 '      rs_RCores![Formation] = frmRSWCShotsAE.cmbFormations.Text
 '      rs_RCores!Shot_Type = frmRSWCShotsAE.cmbShotType.Text
 '      rs_RCores!Expected_Lithology = frmRSWCShotsAE.cmbExpectedLithology.Text
 '      rs_RCores![GR] = Val(frmRSWCShotsAE.txtSWCGR.Text)
 '      rs_RCores!Sonic_Delta_t = Val(frmRSWCShotsAE.txtSWCSonic.Text)
 '      rs_RCores!Caliper_Size = Val(frmRSWCShotsAE.txtSWCHoleSize.Text)
 '      rs_RCores!Tension_Pull = Val(frmRSWCShotsAE.txtSWCTensionPull.Text)
 '      rs_RCores!Recovery_Length = Val(frmRSWCShotsAE.txtSWCRecoveryLength.Text)
 '      rs_RCores!Recovery_Quality = frmRSWCShotsAE.cmbRecoveryQuality.Text
 '      rs_RCores![result] = frmRSWCShotsAE.cmbResult.Text
 '      rs_RCores![Comments] = frmRSWCShotsAE.txtSWCComments.Text
 '      lThisSeq = rs_RCores![Sequence]
 '
 '      On Error Resume Next
 '          dsShots.Recordset.Update
 '          dsShots.Refresh
 '          dsShots.Recordset.FindFirst "Sequence = " & Str$(lThisSeq)
 '          'HighLightCurrentGridRow
 '      On Error GoTo 0
 '
 '  End If
 '

End Sub

Private Sub btnExport_Click()
Dim sExportFileName As String
Dim sCurrentSuite As String
Dim sCurrentRun As String
Dim lCurrentLoggingRun As String
Dim datetime As String

datetime = Format(Now, "yyyyMMddhhmmss")

'Dim i As Integer


On Error GoTo err_handler

DoBatchUpdate

'Exports Table to HTML Table which can then be imported into Excel
'Exports Table to HTML Table which can then be imported into Excel
'lCurrentLoggingRun = frmRSWCMain.dsSWCLoggingRuns.Recordset![WRAuto]
lCurrentLoggingRun = frmRSWCMain.lCurrentLoggingRun
sCurrentSuite = frmRSWCMain.lSuite
sCurrentRun = frmRSWCMain.lRun
'sExportFileName = Trim(Current.Well.Name) & "_Suite-" & sCurrentSuite & "_Run-" & sCurrentRun & "_SWC_Data" & datetime
sExportFileName = "Rotary_Sidewall_Cores_" & datetime

''i = MsgBox("Data will be exported to " & vbCr & vbLf & App.Path & "\" & sExportFileName & ".html", vbOKCancel, "Export To HTML")
'i = MsgBox("Data will be exported to " & vbCr & vbLf & sLocalPath & sExportFileName & ".html", vbOKCancel, "Export To HTML")


Call ConvertGridToExcel(Me, dbgRcores, sLocalPath, sExportFileName)


'Dim userResponse As VbMsgBoxResult
'' Display the message box with a prompt, Yes/No buttons, and a title
'userResponse = MsgBox("Data will be exported to " & vbCr & vbLf & sLocalPath & sExportFileName & ".xlsx", vbYesNo + vbQuestion, "Export To HTML")
'
'' Check the user's response
'If userResponse = vbYes Then
'   Screen.MousePointer = vbHourglass
'   dbgRcores.ExportToFile sLocalPath & "RSWCShotTable.xlsx", False
'   Screen.MousePointer = vbDefault
'End If

 
        
''On Error GoTo Errorh
''Exports Table to HTML Table which can then be imported into Excel
'If i = vbYes Then
'   Screen.MousePointer = vbHourglass
'   'dbgRcores.ExportToFile App.Path & "\RSWCShotTable.html", False
'   dbgRcores.ExportToFile sLocalPath & "RSWCShotTable.html", False
'   Screen.MousePointer = vbDefault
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
   'dbgRcores.Height = 1695
   dbgRcores.Height = frameCuttings.Height - dbgRcores.Top - frameQuery.Height - (Screen.TwipsPerPixelY * 10)  '3015
   btnFilter.Visible = False
   'btnInsertShot.Visible = False
   frameQuery.Visible = True
   frameQuery.Enabled = frameQuery.Visible
End Sub

Private Sub btnHideQry_Click()
   frameQuery.Visible = False
   frameQuery.Enabled = frameQuery.Visible
   btnFilter.Visible = True
   'btnInsertShot.Visible = True
   dbgRcores.Height = 3015
   
   dbgRcores.Height = frameCuttings.Height - dbgRcores.Top - (Screen.TwipsPerPixelY * 8) '3015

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
Dim i As Integer ', n As Integer
Dim icol As Integer
    
    On Error GoTo err_handler

    If ValidateLithology Then
'        n = cmbLithQual(iNTabs).ListIndex
'        If n >= 0 Then
'          ' cmbLithQual(iNTabs).SelStart = 0
'          ' cmbLithQual(iNTabs).SelLength = 5
'            sQual = Left(cmbLithQual(iNTabs).Column(0, n), 5) & "."
'        Else
'            sQual = ""
'        End If
'        n = cmbLith(iNTabs).ListIndex

      ' UpdateTabCaption iNTabs

        bEditTab = False
        AddTabDisableControls (False)
        btnLithOK(iNTabs).Visible = False
        btnLithCancel(iNTabs).Visible = False
        lcurrentshot = rs_RCores![MCAuto]
        rs_RSWCLithologies.AddNew
          
        On Error Resume Next
TryAndTryAgain:

        rs_RSWCLithologies.Fields("MCDAuto").value = CreateGUID
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAndTryAgain
        End If
        On Error GoTo err_handler
        
        
        rs_RSWCLithologies![MCAuto] = lcurrentshot
        rs_RSWCLithologies![Seq] = iNTabs + 1
        rs_RSWCLithologies![Lithology] = dbLith(iNTabs).Columns(0).value
        If dbLithQual(iNTabs).Columns(0).value <> "" Then
            rs_RSWCLithologies!Lithology_Qualifier = dbLithQual(iNTabs).Columns(0).value
        Else
            rs_RSWCLithologies!Lithology_Qualifier = Null
        End If
        

        
        rs_RSWCLithologies!Lithology_PC = cmbPC(iNTabs).Text
        
          If Not (IsNull(cmbFluorescencePc(iNTabs).Text)) Then
            If val(cmbFluorescencePc(iNTabs).Text) > 0 Then
                rs_RSWCLithologies!Fluorescence_PC = val(cmbFluorescencePc(iNTabs).Text)
            ElseIf (cmbFluorescencePc(iNTabs).Text) = "Nil Dir" Then
                rs_RSWCLithologies!Fluorescence_PC = -1
            ElseIf (cmbFluorescencePc(iNTabs).Text) = "Trace" Then
                rs_RSWCLithologies!Fluorescence_PC = 0.1
            Else
                rs_RSWCLithologies!Fluorescence_PC = 0
            End If
          End If
        
        s = txtDescription(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_RSWCLithologies![Descriptions] = ""
        Else
            rs_RSWCLithologies![Descriptions] = s
        End If
        s = txtFluorescence(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_RSWCLithologies![Fluorescence] = ""
        Else
            rs_RSWCLithologies![Fluorescence] = s
        End If
        rs_RSWCLithologies.Update
        DataChanged = True
        
   '    rs_RSWCLithologies.Bookmark = rs_RSWCLithologies.LastModified
        btnAddLith.Enabled = rs_RSWCLithologies.RecordCount < MAXTABS
        
        iNTabs = iNTabs + 1
        UpdateSummaryField
        UpdateSumTotal
        DoBatchUpdate
        
        icol = dbgRcores.Col
        dbgRcores.ReBind
        dbgRcores.LeftCol = cLeftCol
        dbgRcores.FirstRow = cFirstRow
        dbgRcores.Col = icol
        bLithologyNeedsValidation = False

    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnLithOK_Click"
  Resume Next 'exit_sub
    

End Sub

Private Sub UpdateTabCaption(index As Integer)
Dim s As String, lIndex As Long
Dim sQual As String
Dim sLith As String
  
    'lIndex = cmbLithQual(Index).ListIndex
    'If lIndex >= 0 Then
    ' s = cmbLithQual(Index).Column(0, lIndex) & " "
    'End If
    'lIndex = cmblith(Index).ListIndex
    'If lIndex >= 0 Then
    ' s = s & cmblith(Index).Column(0, lIndex) & " "
    'End If
    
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
    
  '  lIndex = cmbPC(Index).ListIndex
  '  If lIndex >= 0 Then s = s & cmbPC(Index) & "%"
  
    s = s & cmbPC(index) & "%"
    
    tabLithology.TabCaption(index) = s
  
End Sub

Private Sub btnOK_Click()
On Error GoTo err_handler

    If bLithologyNeedsValidation Then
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
    ' Lithology validates OK...
    
  
    
    Unload Me
        
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
  Resume Next 'exit_sub
  
End Sub

Private Sub btnOpsDiary_Click()
   OpsDiary
End Sub

Private Sub btnQuery_Click()

'   Dim sSQL As String
    Dim sSub As String
    Dim sSubSub As String
    Dim sSub3 As String
'   Dim sOldSql As String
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
    
    If bLithologyNeedsValidation Then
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
    
    NoLithologyMatches = False
    SaveFilter = rs_RCores.Filter
    If Len(SaveFilter) = 1 Then SaveFilter = ""
    
  ' Make the textbox values nice
    txtQTop.Text = MakeNice(txtQTop.Text)
    txtQBottom.Text = MakeNice(txtQBottom.Text)
    'If (cmbQQual.Text <> ANYQUALTEXT) Then
    '    cmbQQual.Text = MakeNice(cmbQQual.Text)
    'End If
    'If (cmbQLith.Text <> ANYLITHTEXT) Then
    '    cmbQLith.Text = MakeNice(cmbQLith.Text)
    'End If
    cmbQPC.Text = MakeNice(cmbQPC.Text)
    cmbQpc2.Text = MakeNice(cmbQpc2.Text)
 '  sSQL = ""
 '  sSQL = "SELECT [tblMCores].* FROM (Wireline_Header_Table INNER JOIN " _
 '          & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN" _
 '          & " ([tblMCores] INNER JOIN [tblMCoreDescriptions] ON [tblMCores].MCAuto = " _
 '          & " [tblMCoreDescriptions].MCAuto) ON Wireline_Run_Table.WRAuto = [tblMCores].WRAuto" _
 '          & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
 '          & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
 '          & " AND (([tblMCores].WRAuto)= " & lCurrentSWCRun & ")"
 
    If dbQQual.Text = "" Then
        dbQQual.Text = ANYQUALTEXT
    End If
    If dbQLith.Text = "" Then
        dbQLith.Text = ANYLITHTEXT
    End If
 
 
  ' Add the lithology query if necessary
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
            'sSub = QAppend(sSub, "((Lithology_Qualifier) = " & sqlchar(cmbQQual.Text) & ")")
            sSub = sSub & "(Lithology_Qualifier = " & SqlChar(dbQQual.Columns(0).value) & ")"
        End If
        If (dbQLith.Text <> ANYLITHTEXT) Then
            'sSub = QAppend(sSub, "(([Lithology]) = " & sqlchar(cmbQLith.Text) & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            If dbQLith.Text = "NoLithologies" Then
                sSub = sSub & " (Lithology IS NULL)"
            Else
                sSub = sSub & " (Lithology = " & SqlChar(dbQLith.Columns(0).value) & ")"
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
            sSub = sSub & " (Lithology_PC " & sSubSub & cmbQPC.Text & ")"
        End If
        If Not (sSub3 = " > " And S2D(cmbQpc2.Text) = 0) Then
            'sSub = QAppend(sSub, "((Fluorescence_PC) " & sSub3 & cmbQpc2.Text & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " (Fluorescence_PC " & sSub3 & cmbQpc2.Text & ")"
        End If
        
        If Len(sSub) > 0 Then
        '    Debug.Print sSQL
        '    sSQL = sSQL & sSub
             sFilterLith = sSub
        End If
 '      sSQL = sSQL & ")"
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
                'sSQL = sSQL & " AND (([core_Depth]) >= " & txtQTop.Text & ")"
                'Debug.Print sSQL
                sFilterCore = QAppend(sFilterCore, "([core_Depth] >= " & txtQTop.Text & ") ")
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
                    'sSQL = sSQL & " AND (([core_Depth]) <= " & txtQBottom.Text & ")"
                    sFilterCore = QAppend(sFilterCore, "([core_Depth] <= " & txtQBottom.Text & ")")
            End If
        End If
 '      sSQL = sSQL & ") ORDER BY [coreno]"
 '      Debug.Print sSQL
 '   Else
  '      sSQL = sOldSql
  '  End If

'
'    Set rs_RCores = db.OpenRecordset(sSQL, dbOpenDynaset)
'    sSQL_Shot = sSQL
'    On Error Resume Next
'    rs_RCores.MoveLast
'    On Error GoTo err_handler
        
    rs_RCores.Filter = sFilterCore
    If rs_RCores.RecordCount = 0 Then GoTo DoReset
    
     
    Set rs_TempLith = New ADODB.Recordset
    
    sSub = ""
    sComma = ""
    Do While Not rs_RCores.EOF
      Set rs_TempLith = rs_RCores.Fields("Lithologies").value
      rs_TempLith.Filter = sFilterLith
      If rs_TempLith.RecordCount > 0 Then
        sSub = sSub & sComma & SqlChar(rs_TempLith![MCAuto])
        sComma = " OR MCAuto= "
      End If
      rs_RCores.MoveNext
    Loop
    If Len(sSub) > 0 Then
        NoLithologyMatches = False
        If sFilterCore <> "" Then
            sFilterCore = sFilterCore & " AND "
        End If
        sFilterCore = sFilterCore & " [MCAuto] = " & sSub
        rs_RCores.Filter = sFilterCore
    Else
      NoLithologyMatches = True
    End If
    
    
    
    
    
DoReset:
    If (rs_RCores.RecordCount = 0 Or NoLithologyMatches) Then
        ' There are no records in this query, revert to old query
        i = MsgBox("There are no rotary cores that match this filter criteria." & _
            vbCr & "The last filter criteria will be used.", _
            vbInformation + vbOKOnly, "Cuttings Filter Criteria")
    '   sSQL = sOldSql
    '   sSQL_Shot = sSQL
    '   Set rs_RCores = db.OpenRecordset(sSQL, dbOpenDynaset)
    '   sSQL_Shot = sSQL
    '   On Error Resume Next
    '   rs_RCores.MoveLast
    '   On Error GoTo err_handler
       
        rs_RCores.Filter = SaveFilter
       
        MaxRow = rs_RCores.RecordCount
        dbgRcores.ReBind
        If MaxRow > 0 Then
          rs_RCores.MoveLast
          dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition)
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
        i = rs_RCores.RecordCount
        MaxRow = i
        dbgRcores.ReBind
        rs_RCores.MoveFirst
        dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition)
        frameCuttings.ForeColor = &HFF&
        frameCuttings.Caption = "Rotary Cores - " & i & "  Filter Criteria Active"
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
  Resume Next 'exit_sub
    
End Sub

Private Sub btnQuery_GotFocus()
If bInReset Then
   Exit Sub
End If
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
        'iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub
Private Sub btnreset_Click()
    
    Dim icount As Integer, sSql As String
    
    On Error GoTo err_handler
    
   bInReset = True
   
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            bInReset = False
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
    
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
    
             
 '  sSQL = " SELECT [tblMCores].* FROM (Wireline_Header_Table" _
 '    & " INNER JOIN Wireline_Run_Table ON Wireline_Header_Table.WHAuto = " _
 '    & " Wireline_Run_Table.WHAuto) INNER JOIN [tblMcores] ON " _
 '    & " Wireline_Run_Table.WRAuto = [tblMCores].WRAuto " _
 '    & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
 '    & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
 '    & " AND (([tblMCores].WRAuto)= " & lCurrentSWCRun & "))" _
 '    & " ORDER BY [tblMCores].[coreno]"
 '  Set rs_RCores = db.OpenRecordset(sSQL, dbOpenDynaset)
 
    bNewQuery = False
    rs_RCores.Filter = ""
    
    If Not (rs_RCores.RecordCount = 0) Then
        Call btnQuery_Click
'        btnQuery.SetFocus
'        SendKeys "~"
    End If
    
    bNewQuery = False
    frameCuttings.ForeColor = &H12&
    btnQuery.Enabled = bNewQuery
    frameCuttings.Caption = "Rotary Mechanical Cores"
    icount = rs_RCores.RecordCount
    frameCuttings.Caption = "Rotary Mechanical Cores  - " & Str$(icount)
    
exit_sub:
   bInReset = False
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnreset_Click"
  Resume exit_sub
      
End Sub
Private Sub btnreset_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
    ' Lithology validates OK...' ...Event handler here
End Sub
Private Sub btnViewAbbs_Click()
  If bLithologyNeedsValidation Then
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
On Error GoTo err_handler

    Dim ipc As Integer
    Dim temp As Variant
    Dim s As String
    
    If tabLithology.Visible = False Then Exit Sub
    
    temp = cmbPC(index).Text
    If IsNumeric(cmbPC(index)) Or Len(cmbPC(index)) > 0 Then
        cmbPC(index).Text = temp
        UpdateTabCaption index
    Else
        MsgBox "Enter a Number or Select Total"
    End If
    
    cmbPC(index).DataChanged = True
        
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmbPC_Change"
  Resume exit_sub
          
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
        'cmbPC(Index).AddItem ipc
        'Temp = cmbPC(Index).ListIndex = 12
        'cmbPC(Index).ItemData(12) = ipc
        'Temp = cmbPC(Index).ItemData(12)
        txtDummy.Text = Trim$(Format$(ipc)) 'Temp
        cmbPC(index).Text = Trim$(Format$(ipc))
        'cmbPC(Index).RemoveItem 12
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

    If bLithologyNeedsValidation Then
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

    bNewQuery = True
    btnQuery.Enabled = True

End Sub
Private Sub cmbQPC_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'        End If
'    End If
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

    If bLithologyNeedsValidation Then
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
    
    bNewQuery = True
    btnQuery.Enabled = True

End Sub
Private Sub cmbQpc2_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
End Sub
Private Sub cmbQPCOperator_Change()
    bNewQuery = True
    btnQuery.Enabled = True
    cmbQPCOperator.DataChanged = True
End Sub
Private Sub cmbQPCOperator_Click()
    If bLithologyNeedsValidation Then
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
    
    bNewQuery = True
    btnQuery.Enabled = True
    
End Sub
Private Sub cmbQPCOperator_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
End Sub
Private Sub cmbQPCOperator2_Change()
    bNewQuery = True
    btnQuery.Enabled = True
    cmbQPCOperator2.DataChanged = True
End Sub
Private Sub cmbQPCOperator2_Click()
    If bLithologyNeedsValidation Then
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

    bNewQuery = True
    btnQuery.Enabled = True
    
End Sub
Private Sub cmbQPCOperator2_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
End Sub



Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "RSWC_Header"
   Call ConvertGridToExcel(Me, dbgRcores, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgRcores_AfterColUpdate(ByVal ColIndex As Integer)
  If dbgRcores.AddNewMode = dbgAddNewPending Then
    If Len(Trim(dbgRcores.Columns(0))) > 0 And _
      Len(Trim(dbgRcores.Columns(1))) > 0 _
    Then
      dbgRcores.Update
    End If
  End If
End Sub

Private Sub dbgRCores_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  
  If Len(dbgRcores.Columns(ColIndex)) = 0 And ColIndex <> 0 _
  Then Exit Sub
  
  Select Case ColIndex
    Case 0, 1, 2, 5, 6, 7, 8
      If Not IsNumeric(dbgRcores.Columns(ColIndex)) Then
        MsgBox "This field must have a numeric value", vbOKOnly, "Input Error"
        Cancel = True
      End If
    Case Else
      '
  End Select
End Sub

Private Sub dbgRCores_BeforeDelete(Cancel As Integer)
  Dim sMsg As String, i As Integer
  Dim lCurrentShotNumber As Long
    
  lCurrentShotNumber = rs_RCores![CoreNo]
   
  sMsg = "Delete R-SWC Core " & lCurrentShotNumber _
   & " at " & Format(cu.getX("tblMCores", "Core_Depth", rs_RCores.Fields("Core_Depth").value), "0.00") & " and associated lithologies?"
  i = MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete Shot?")
  
  If i = vbNo Then Cancel = -1
  
End Sub

Private Sub dbgRcores_Click()
On Error GoTo err_handler
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
            dbgRcores.ReBind
            dbgRcores.FirstRow = cFirstRow
            dbgRcores.LeftCol = cLeftCol
        End If
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_Click"
  Resume exit_sub
    
End Sub

Private Sub dbgRcores_ComboSelect(ByVal ColIndex As Integer)
  dbgRcores.RefetchCol (ColIndex)
End Sub

Private Sub dbgRcores_FirstRowChange(ByVal SplitIndex As Integer)
  cFirstRow = dbgRcores.FirstRow
End Sub

Private Sub dbgRCores_GotFocus()
'On Error GoTo err_handler
'
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'            dbgRcores.Rebind
'        End If
'    End If
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_GotFocus"
'  Resume exit_sub
'
End Sub




Private Sub dbgRCores_HeadClick(ByVal ColIndex As Integer)
On Error GoTo err_handler

  Dim bm As Variant
  
  If rs_RCores.RecordCount = 0 Then Exit Sub
  bm = rs_RCores.Bookmark
  
  If dbgRcores.DataChanged Then dbgRcores.Update
  
  Select Case ColIndex
    Case 0
    ' sSQL_Shot = Mid(sSQL_Shot, 1, InStr(sSQL_Shot, "ORDER BY") - 1) _
    '   & " ORDER BY [tblMCores].[coreno]"
      rs_RCores.Sort = "[coreno] ASC"
    Case 1
    ' sSQL_Shot = Mid(sSQL_Shot, 1, InStr(sSQL_Shot, "ORDER BY") - 1) _
    '   & " ORDER BY [tblMCores].[core_depth]"
      rs_RCores.Sort = "[core_depth] ASC"
    Case Else
      Exit Sub
  End Select
    
    
  
' Set rs_RCores = db.OpenRecordset(sSQL_Shot, dbOpenDynaset)
  dbgRcores.ReBind
  rs_RCores.Bookmark = bm
  dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition)
  
' rs_RCores.FindFirst "[MCAuto]=" & lKey
' If rs_RCores.NoMatch = False Then
'   dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition - abs_Start)
'  End If
    
     
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_HeadClick"
  Resume exit_sub
        
End Sub


Private Sub dbgRcores_LeftColChange(ByVal SplitIndex As Integer)
  cLeftCol = dbgRcores.LeftCol
End Sub

Private Sub dbgRCores_LostFocus()
On Error GoTo err_handler
  
  If dbgRcores.DataChanged Then dbgRcores.Update
  cFirstRow = dbgRcores.FirstRow
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_LostFocus"
  Resume exit_sub

End Sub

Private Sub dbgRCores_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

Dim rpos As Long
Dim xBottom As Variant
Dim bSetLith As Boolean
    
    On Error GoTo err_handler
    
    If dbgRcores.AddNewMode <> dbgNoAddNew Then
      Call NoLithologiestoDisplay
      btnAddLith.Enabled = False
      frameLithologies.Caption = ""
      Exit Sub
    End If
    
    rpos = IndexFromBookmark(dbgRcores.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
    ' store any changes pending to lithologies in previous cuttings record
      If rs_RSWCLithologies.State = adStateOpen Then
         If rs_RSWCLithologies.BOF = False _
           And rs_RSWCLithologies.EOF = False _
         Then
           If rs_RSWCLithologies.Status >= adRecNew _
             And rs_RSWCLithologies.Status < adRecUnmodified _
           Then
             RWEB_Open
             Set rs_RSWCLithologies.ActiveConnection = cnRweb
             rs_RSWCLithologies.UpdateBatch
             Set rs_RSWCLithologies.ActiveConnection = Nothing
             RWEB_Close
           End If
         End If
      End If
   
      bSetLith = IsNull(LastRow)
      If Not bSetLith Then
         bSetLith = rpos <> CLng(val(LastRow))
      End If
      If bSetLith Then
      
        rs_RCores.AbsolutePosition = rpos
        Set rs_RSWCLithologies = rs_RCores.Fields("Lithologies").value
        rs_RSWCLithologies.Properties("Update Criteria") = adCriteriaKey
      
        SetupCuttingsButtons
      
        If Not (rs_RCores.RecordCount = 0) Then
          If IsNull(rs_RCores![CoreNo]) Or IsNull(rs_RCores![Core_Depth]) Then
            frameLithologies.Caption = "Invalid Core or Depth Values"
            frameCuttings.Caption = "Invalid Core or Depth Values"
          Else
            
           Set fld = rs_RCores.Fields("core_Depth")
           xBottom = cu.getX(stbl, fld.Name, fld.value)
             
           frameLithologies.Caption = "Rotary Core " _
             & Trim(Str$(rs_RCores![CoreNo])) _
             & "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
                
           frameCuttings.Caption = "Rotary Core " _
             & Trim(Str$(rs_RCores![CoreNo])) _
             & "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
          
          End If
        Else
          frameLithologies.Caption = "Lithology Tabs - No Lithologies"
        End If
      
        UpdateLithologies 'dbgRCores
      
      End If
      
    End If
     
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_RowColChange"
  Resume Next 'exit_sub
  
End Sub

Private Sub dbgRCores_SelChange(Cancel As Integer)
 'Call HighlightGridRow(dbgRCores, dsShots)
 'Cancel = True
'  Dim rpos As Long
'
'  On Error GoTo err_handler
'
  
  
   dbgRcores.SetFocus
  
  
'  rpos = IndexFromBookmark(dbgRcores.GetBookmark(0), 0)
'
'  If rpos >= abs_Start Then _
'    rs_RCores.AbsolutePosition = rpos
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_SelChange"
'  Resume exit_sub
           
End Sub

Private Sub dbgRCores_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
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
            NewVal = dbgRcores.Columns(i).defaultValue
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
      rs_RCores.Update
      DataChanged = True
      DoBatchUpdate
    End If
    
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_UnboundAddData"
  Resume exit_sub
  
End Sub

Private Sub dbgRCores_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub dbgRCores_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
              
  dbgRcores.ApproxCount = MaxRow
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub dbgRCores_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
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
    
    Dim i As Integer
    Dim icount As Long
    
On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' Null values
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, _
               RowBuf.value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
               Exit Sub            ' update failed, so exit the event.
            Else
               icount = icount + 1 ' count the number of columns updated
            End If
        End If
    Next i
    
    If icount > 0 Then
      rs_RCores.Update
      DataChanged = True
      DoBatchUpdate
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgRCores_UnboundWriteData"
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

Private Sub dbQLith_Click()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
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

Private Sub dbQLith_ComboSelect(ByVal ColIndex As Integer)
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub dbQLith_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
End Sub


Private Sub dbQQual_Change()

  dbQQual.DataChanged = True
  
End Sub

Private Sub dbQQual_Click()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
        End If
    End If
End Sub

Private Sub dbQQual_ComboSelect(ByVal ColIndex As Integer)
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub dbQQual_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
End Sub


Private Sub Form_Activate()
      
  If rs_RCores.RecordCount = 0 Then
  '  No cuttings, go automatically to the add screen
     bForcingAddCutting = True
  End If
        
End Sub

Private Sub Form_Load()
  
  On Error GoTo err_handler
  
  Dim sSql As String
  Dim sSQL_Lith As String
  Dim sSQL_Head As String
  Dim sSQL_Shape As String
 
  Dim Xformation As XArrayDB
  Dim i As Long, j As Long
  Dim cItem As TrueDBGrid80.ValueItem
  Dim sCap As String
    
  FontFormControls Me
  
' set units conversion object
  Set cu = frmRSWCMain.cu
  stbl = "tblMCores"
  
  
  lCurrentLoggingSuite = frmRSWCMain.rs_RSWCLoggingSuite![WHAuto]
  lCurrentSWCRun = frmRSWCMain.rs_RSWCLoggingSuite![WRAuto]
  
  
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

' setup lithology lookups:-
  SetLitho_Dictionary rsLitho_Dictionary



' The following 3 sql statements form a hierarchical recordset to hold
' cuttings intervals with their associated lithologies:-
'
  sSQL_Head = "SELECT MCAuto, WRAUto, coreno, core_depth, FTAuto, summary, " _
    & " coring_time, bit_travel, pc_cut, cut_length, rec_length, rec_quality, " _
    & " sep_disk, sep_disk_type , Comments From tblMcores " _
    & " WHERE (WRAuto = " & SqlChar(lCurrentSWCRun) & ") " _
    & " ORDER BY tblMCores.coreno"
    
  sSQL_Lith = "SELECT MCDAuto, MCAuto, Seq, Lithology, Lithology_PC, " _
    & " Descriptions, Fluorescence, Fluorescence_PC, Lithology_Qualifier " _
    & " FROM tblMCoreDescriptions ORDER BY Seq "
    
  sSQL_Shape = "SHAPE {" & sSQL_Head & "} AS Core " _
    & "APPEND ({" & sSQL_Lith & "} AS Lithologies " _
    & "RELATE MCAuto to MCAuto) AS Lithologies "
    
  Set rs_RCores = New ADODB.Recordset
  rs_RCores.CursorLocation = adUseClient
  RWEB_Open
  rs_RCores.open sSQL_Shape, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_RCores.Properties("Update Criteria") = adCriteriaKey
  Set rs_RCores.ActiveConnection = Nothing
  rs_RCores.Fields("coreno").Properties("Optimize") = True
  rs_RCores.Fields("core_depth").Properties("Optimize") = True
  RWEB_Close
  
   
  Set rs_RSWCLithologies = New ADODB.Recordset
  rs_RSWCLithologies.CursorLocation = adUseClient
  

' setup tdbgrid
  MaxRow = rs_RCores.RecordCount
  MaxCol = 13
  dbgRcores.ReBind
  If MaxRow > 0 Then
    rs_RCores.MoveLast
     Set rs_RSWCLithologies = rs_RCores("Lithologies").value
     rs_RSWCLithologies.Properties("Update Criteria") = adCriteriaKey
     dbgRcores.Bookmark = MakeBookmark(rs_RCores.AbsolutePosition)
  End If
  
  dbgRcores.AllowUpdate = bWriteOK And modMain.blnWriteRSWC
  dbgRcores.AllowAddNew = bWriteOK And modMain.blnWriteRSWC
  dbgRcores.AllowDelete = False 'bWriteOK
  btnDeleteShots.Enabled = bWriteOK And modMain.blnWriteRSWC
  btnCopyShots.Enabled = bWriteOK And modMain.blnWriteRSWC
  
  dbgRcores.Splits(0).ScrollBars = dbgAutomatic
 
 'setup formations tdbgdropdown
  GetFormations Xformation, cu, "", 1
  TDBDDFormations.Array = Xformation
  TDBDDFormations.Refresh
  dbgRcores.Columns(3).ValueItems.Clear
  dbgRcores.Columns(3).ValueItems.Translate = True
  
  Set cItem = New TrueDBGrid80.ValueItem
  For i = 1 To Xformation.UpperBound(1)
    cItem.DisplayValue = Xformation(i, 1)
    cItem.value = Xformation(i, 0)
    dbgRcores.Columns(3).ValueItems.Add cItem
  Next
        
'
' set units labels on grid-column headings
'
' core depth
  Set fld = rs_RCores.Fields("core_depth")
  sCap = dbgRcores.Columns(1).Caption
  dbgRcores.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' core time
  Set fld = rs_RCores.Fields("coring_time")
  sCap = dbgRcores.Columns(2).Caption
  dbgRcores.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Bit travel
  Set fld = rs_RCores.Fields("bit_travel")
  sCap = dbgRcores.Columns(5).Caption
  dbgRcores.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Cut Length
  Set fld = rs_RCores.Fields("cut_length")
  sCap = dbgRcores.Columns(7).Caption
  dbgRcores.Columns(7).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
' Recovery Length
  Set fld = rs_RCores.Fields("rec_length")
  sCap = dbgRcores.Columns(8).Caption
  dbgRcores.Columns(8).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
    
  frameCuttings.Caption = "Rotary Cores - " & MaxRow
  SetupCuttingsButtons
  frmRSWC.tabLithology.Tabs = 6
  
   
' set UOM labels on formations dropdown grid
  sCap = TDBDDFormations.Columns(4).Caption
  TDBDDFormations.Columns(4).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", _
      "Actual_Prognosis_MD") & Mid(sCap, InStr(sCap, "(x") + 2)
      
  sCap = TDBDDFormations.Columns(5).Caption
  TDBDDFormations.Columns(5).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label("Well_Formation_Tops_Table", _
      "Actual_Prognosis_TVD") & Mid(sCap, InStr(sCap, "(x") + 2)
  
 
  
  'xCentre Me
  
  ' ## Module security
  Me.btnOpsDiary.Enabled = modMain.blnReadMorningReport
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
    
End Sub







Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

  If Not rs_RSWCLithologies Is Nothing Then
    rs_RSWCLithologies.Close
    Set rs_RSWCLithologies = Nothing
  End If
  If Not rs_RCores Is Nothing Then
    rs_RCores.Close
    Set rs_RCores = Nothing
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







Private Sub WriteThisLithology(iCurrTab As Integer)
  
  ' Writes the current tab to the database
   
    
    Dim i As Integer
    Dim s As String
    
    On Error GoTo err_handler
    
 '  iCurrTab = tabLithology.Tab
    s = "Seq = " & Str$(iCurrTab + 1)
    rs_RSWCLithologies.MoveFirst
    rs_RSWCLithologies.Find s
    
    DataChanged = False
    
    If Not (rs_RSWCLithologies.EOF) Then
      


      
'       If dbLith(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_RSWCLithologies.Fields("Lithology"), _
          dbLith(iCurrTab).Columns(0).value) _
        Then
          rs_RSWCLithologies![Lithology] = dbLith(iCurrTab).Columns(0).value
          DataChanged = True
        End If
        
'       If dbLithQual(iCurrTab).DataChanged Then
        'If Grid_DataChanged(rs_RSWCLithologies.Fields("Lithology_Qualifier"), _
          CInt(dbLithQual(iCurrTab).Columns(0).Value))
        If Grid_DataChanged(rs_RSWCLithologies.Fields("Lithology_Qualifier"), _
          dbLithQual(iCurrTab).Columns(0).value) _
        Then
          If dbLithQual(iCurrTab).Columns(0).value <> "" Then
              rs_RSWCLithologies!Lithology_Qualifier = dbLithQual(iCurrTab).Columns(0).value
          Else
              rs_RSWCLithologies!Lithology_Qualifier = Null
          End If
          DataChanged = True
        End If
        
        If cmbPC(iCurrTab).DataChanged Then
          rs_RSWCLithologies!Lithology_PC = cmbPC(iCurrTab).Text
          DataChanged = True
        End If
        
       
        
       'Modified by pb
        If cmbFluorescencePc(iCurrTab).DataChanged Then
          If Not (IsNull(cmbFluorescencePc(iCurrTab).Text)) Then
            If val(cmbFluorescencePc(iCurrTab).Text) > 0 Then
                rs_RSWCLithologies!Fluorescence_PC = val(cmbFluorescencePc(iCurrTab).Text)
            ElseIf (cmbFluorescencePc(iCurrTab).Text) = "Nil Dir" Then
                rs_RSWCLithologies!Fluorescence_PC = -1
            ElseIf (cmbFluorescencePc(iCurrTab).Text) = "Trace" Then
                rs_RSWCLithologies!Fluorescence_PC = 0.1
            Else
                rs_RSWCLithologies!Fluorescence_PC = 0
            End If
          End If
          DataChanged = True
        End If
        
        s = txtDescription(iCurrTab).Text
        If txtDescription(iCurrTab).DataChanged Then
          If Not (Len(s) > 0) Then
            rs_RSWCLithologies![Descriptions] = ""
          Else
            rs_RSWCLithologies![Descriptions] = s
          End If
          DataChanged = True
        End If
        
        s = txtFluorescence(iCurrTab).Text
        If txtFluorescence(iCurrTab).DataChanged Then
          If Not (Len(s) > 0) Then
              rs_RSWCLithologies![Fluorescence] = " "
          Else
              rs_RSWCLithologies![Fluorescence] = s
          End If
          DataChanged = True
        End If
        
        If DataChanged Then rs_RSWCLithologies.Update
     
        
        i = iCurrTab
        SetTabStatus (i)
        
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
' Dim rsFound As DAO.Recordset
' Dim sSQL As String,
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
            End If
            rsFound.MoveNext
         Loop
      
         'Perform case in-sensitive check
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
                
      ' rsFound.Close
      ' Set rsFound = Nothing
        
    End If      ' string is suitable
    

exit_sub:
    On Error Resume Next
    rsFound.Filter = ""
    On Error GoTo 0
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleAutoText"
  Resume exit_sub
          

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
'    c.Text = left$(c.Text, Len(c.Text) - 1)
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
    If dbLith(iCurrentLith).Text = "" Then
        sValidate = "Lithology" & VMANDATORY
        Call MoveToTextBox(dbLith(iCurrentLith))
        
    ElseIf Not (Len(cmbPC(iCurrentLith).Text) > 0) Then
        sValidate = "Lithology_PC" & VMANDATORY
        Call MoveToTextBox(cmbPC(iCurrentLith))
    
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
     '  If Len(cmbLithQual(iCurrentLith).Text) > 0 Then
           'cmbLithQual(iCurrentLith).SelStart = 0
           'cmbLithQual(iCurrentLith).SelLength = 5
     '      squal = Left$(cmbLithQual(iCurrentLith), 5) & "."
     '  Else
     '      squal = ""
     '  End If
     '  tabLithology.TabCaption(iCurrentLith) = squal & " " & _
     '      cmblith(iCurrentLith).Text & " " & _
     '      cmbPC(iCurrentLith).Text & " %"
            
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
  Resume Next 'exit_function
  
End Function








Private Sub tabLithology_Click(PreviousTab As Integer)
On Error GoTo err_handler
    
     Dim i As Integer
     
'     For i = 0 To 5
'       If tabLithology.TabEnabled(i) = False Then Exit Sub
'     Next
      
    If bLithologyNeedsValidation Then
        iCurrentLith = PreviousTab
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (PreviousTab)
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
   
    
    cmbPC(tabLithology.Tab).SelLength = 0
    cmbFluorescencePc(tabLithology.Tab).SelLength = 0
    
   'Disable PreviousTab controls
   For i = 0 To 5
      If i <> tabLithology.Tab Then
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
         'chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
         'btnAddReport(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
         'btnAddReportB(i).Enabled = False
      End If
   Next
   
   'Enable current tab controls
   
   dbLithQual(tabLithology.Tab).Enabled = dbLithQual(tabLithology.Tab).Visible
   dbLith(tabLithology.Tab).Enabled = dbLith(tabLithology.Tab).Visible
   cmbPC(tabLithology.Tab).Enabled = cmbPC(tabLithology.Tab).Visible
   'chkUseDescription(tabLithology.Tab).Enabled = chkUseDescription(tabLithology.Tab).Visible
   btnLithOK(tabLithology.Tab).Enabled = btnLithOK(tabLithology.Tab).Visible
   btnLithCancel(tabLithology.Tab).Enabled = btnLithCancel(tabLithology.Tab).Visible
   txtDescription(tabLithology.Tab).Enabled = txtDescription(tabLithology.Tab).Visible
   'btnAddReport(tabLithology.Tab).Enabled = btnAddReport(tabLithology.Tab).Visible
   cmbFluorescencePc(tabLithology.Tab).Enabled = cmbFluorescencePc(tabLithology.Tab).Visible
   chkAutoText(tabLithology.Tab).Enabled = chkAutoText(tabLithology.Tab).Visible
   chkAutoText(tabLithology.Tab).Enabled = bWriteOK And modMain.blnWriteRSWC
   txtFluorescence(tabLithology.Tab).Enabled = txtFluorescence(tabLithology.Tab).Visible
   'btnAddReportB(tabLithology.Tab).Enabled = btnAddReportB(tabLithology.Tab).Visible

    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".tabLithology_Click"
  Resume exit_sub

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
        rs_RSWCLithologies.MoveFirst
    On Error GoTo err_handler

    If Not (rs_RSWCLithologies.EOF) Then
        
        s = ""
        bFirst = True
        SFL = ""
        Do Until (rs_RSWCLithologies.EOF)
            If Not (bFirst) Then
                s = s & ", "
            End If
            bFirst = False
            If IsNumeric(rs_RSWCLithologies!Fluorescence_PC) Then
              SFL = Str(rs_RSWCLithologies!Fluorescence_PC)
            End If
            If SFL = Str(0.1) Then
                SFL = "Trace"
            Else
                SFL = SFL & "%"
            End If
            If rs_RSWCLithologies!Fluorescence_PC > 0 Then
                If Not IsNull(rs_RSWCLithologies!Lithology_Qualifier) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_RSWCLithologies!Lithology_Qualifier
                    s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_RSWCLithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_RSWCLithologies!Lithology_PC)) _
                    & "%" & " (FL " & SFL & ")"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_RSWCLithologies![Lithology]
                    s = s & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_RSWCLithologies!Lithology_PC)) _
                    & "%" & " (FL " & SFL & ")"
                End If
            Else
                If Not IsNull(rs_RSWCLithologies!Lithology_Qualifier) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_RSWCLithologies!Lithology_Qualifier
                    s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_RSWCLithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_RSWCLithologies!Lithology_PC)) _
                    & "%"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_RSWCLithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_RSWCLithologies!Lithology_PC)) _
                    & "%"
                End If
            End If
            
            rs_RSWCLithologies.MoveNext
            
        Loop
        
        
        rs_RSWCLithologies.MoveFirst
        
    Else
        s = NOLITHTEXT
    End If
    
    If Not (rs_RCores.EOF) Then
    '   rs_RCores.Edit
        bm = rs_RCores.Bookmark
        L = rs_RCores.Fields("Summary").DefinedSize
        If (Len(s) > L - 3) Then
            s = Left$(s, L - 3) & "..."
        End If
        rs_RCores![Summary] = s
        rs_RCores.Update
              
        dbgRcores.RefetchRow (MakeBookmark(rs_RCores.AbsolutePosition))
        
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

Private Sub txtQBottom_Click()
 On Error GoTo err_handler
    
    If bLithologyNeedsValidation Then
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
  LogError Err.Number, Err.Description, Me.Name & ".txtQBottom_Click"
  Resume exit_sub
End Sub

Private Sub txtQBottom_GotFocus()
    
'    On Error GoTo err_handler
'
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'        End If
'    End If
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".txtQBottom_GotFocus"
'  Resume exit_sub
               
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

Private Sub txtQTop_Click()
On Error GoTo err_handler
    
    If bLithologyNeedsValidation Then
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
  LogError Err.Number, Err.Description, Me.Name & ".txtQTop_Click"
  Resume exit_sub
  
End Sub

Private Sub txtQTop_GotFocus()
    
'    On Error GoTo err_handler
'
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            DoBatchUpdate
'        End If
'    End If
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".txtQTop_GotFocus"
'  Resume exit_sub
           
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
 '   For I = 0 To dbgRCores.SelBookmarks.Count - 1
 '       dbgRCores.SelBookmarks.Remove (I)
 '   Next I
    
    ' Add the current row to the bookmarks
    ' dbgRCores.SelBookmarks.Add (dbgRCores.Bookmark)
    'dbgRCores.SelBookmarks.Add dsShots.Recordset.Bookmark
    
    ' Kill off that pesky cursor
 '   dbgRCores.Col = 0
    
    ' Do things if there is a current cutting
 '   If Not (dsShots.Recordset.EOF) Then
  '      btnEditShots.Enabled = True
  '      btnDeleteShots.Enabled = True
  '      btnCopyShots.Enabled = True
  '      ' Set the lithology frame caption
  '      ' Changed By PB on the 7/5/97
  '      frameLithologies.Caption = _
  '          "SWC_Number " & _
  '          Trim(Str$(rs_RCores!SWC_Number)) & _
  '          " at " & Trim(Str$(rs_RCores!SWC_Depth))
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


