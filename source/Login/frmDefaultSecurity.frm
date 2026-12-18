VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmDefaultSecurity 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "User's Modules Permissions"
   ClientHeight    =   5520
   ClientLeft      =   6465
   ClientTop       =   2415
   ClientWidth     =   5220
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   101
   Icon            =   "frmDefaultSecurity.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5520
   ScaleWidth      =   5220
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraGeneral 
      BorderStyle     =   0  'None
      Height          =   4245
      Left            =   150
      TabIndex        =   13
      Top             =   540
      Width           =   4935
      Begin VB.CheckBox chkBlankPwd 
         Caption         =   "&Windows Authentication Only"
         Height          =   285
         Left            =   1770
         TabIndex        =   6
         Top             =   3060
         Width           =   2505
      End
      Begin VB.TextBox txtUserName 
         Height          =   285
         Left            =   1770
         MaxLength       =   16
         TabIndex        =   0
         Top             =   360
         Width           =   3015
      End
      Begin VB.TextBox txtPassword 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1770
         MaxLength       =   8
         PasswordChar    =   "*"
         TabIndex        =   4
         Top             =   2340
         Width           =   3015
      End
      Begin VB.ComboBox cboLevel 
         Height          =   315
         Left            =   1770
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   690
         Width           =   3015
      End
      Begin VB.TextBox txtRemark 
         Height          =   285
         Left            =   1770
         MaxLength       =   50
         TabIndex        =   2
         Top             =   1050
         Width           =   3015
      End
      Begin VB.TextBox txtPassword2 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1770
         MaxLength       =   8
         PasswordChar    =   "*"
         TabIndex        =   5
         Top             =   2670
         Width           =   3015
      End
      Begin VB.TextBox txtDateCreated 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1770
         Locked          =   -1  'True
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1440
         Width           =   3015
      End
      Begin VB.Label Label1 
         Caption         =   "User Name:"
         Height          =   225
         Index           =   6
         Left            =   120
         TabIndex        =   19
         Top             =   390
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Password:"
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   18
         Top             =   2370
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Level:"
         Height          =   225
         Index           =   2
         Left            =   120
         TabIndex        =   17
         Top             =   720
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Description:"
         Height          =   225
         Index           =   3
         Left            =   120
         TabIndex        =   16
         Top             =   1080
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Confirm Password:"
         Height          =   225
         Index           =   4
         Left            =   120
         TabIndex        =   15
         Top             =   2700
         Width           =   1485
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         BorderStyle     =   6  'Inside Solid
         Index           =   1
         X1              =   120
         X2              =   4750
         Y1              =   2100
         Y2              =   2100
      End
      Begin VB.Label Label1 
         Caption         =   "Date Created:"
         Height          =   225
         Index           =   5
         Left            =   120
         TabIndex        =   14
         Top             =   1440
         Width           =   1485
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   2
         Index           =   0
         X1              =   165
         X2              =   4750
         Y1              =   2115
         Y2              =   2100
      End
   End
   Begin VB.Frame fraUserPermissions 
      BorderStyle     =   0  'None
      Height          =   4245
      Left            =   150
      TabIndex        =   26
      Top             =   540
      Visible         =   0   'False
      Width           =   4935
      Begin TrueDBGrid80.TDBGrid tdgUserPermission 
         Height          =   3975
         Left            =   60
         TabIndex        =   27
         Top             =   150
         Width           =   4785
         _ExtentX        =   8440
         _ExtentY        =   7011
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Permissions"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   16
         Columns(1)._MaxComboItems=   5
         Columns(1).ValueItems(0)._DefaultItem=   0
         Columns(1).ValueItems(0).Value=   "0"
         Columns(1).ValueItems(0).Value.vt=   8
         Columns(1).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(1).ValueItems(0).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(1).ValueItems(0).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
         Columns(1).ValueItems(0).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/"
         Columns(1).ValueItems(0).DisplayValue(3)=   "Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////////////////"
         Columns(1).ValueItems(0).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////"
         Columns(1).ValueItems(0).DisplayValue(5)=   "//////////////////////////////8/Pz8AAAA/Pz//////////////////////////////////"
         Columns(1).ValueItems(0).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////"
         Columns(1).ValueItems(0).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(1).ValueItems(0).DisplayValue(8)=   "AAA="
         Columns(1).ValueItems(0).DisplayValue.vt=   9
         Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems(1)._DefaultItem=   0
         Columns(1).ValueItems(1).Value=   "-1"
         Columns(1).ValueItems(1).Value.vt=   8
         Columns(1).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(1).ValueItems(1).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(1).ValueItems(1).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
         Columns(1).ValueItems(1).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////8AAAD///////////////////8/Pz8AAAA/"
         Columns(1).ValueItems(1).DisplayValue(3)=   "Pz////////8AAAAAAAAAAAD///////////////8/Pz8AAAA/Pz////8AAAAAAAAAAAAAAAAAAAD/"
         Columns(1).ValueItems(1).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////8AAAAAAAD///8AAAAAAAAAAAD///////8/Pz8AAAA/Pz////8A"
         Columns(1).ValueItems(1).DisplayValue(5)=   "AAD///////////8AAAAAAAAAAAD///8/Pz8AAAA/Pz////////////////////////8AAAAAAAD/"
         Columns(1).ValueItems(1).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////8AAAD///8/Pz8AAAA/Pz//////////////"
         Columns(1).ValueItems(1).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(1).ValueItems(1).DisplayValue(8)=   "AAA="
         Columns(1).ValueItems(1).DisplayValue.vt=   9
         Columns(1).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems(2)._DefaultItem=   0
         Columns(1).ValueItems(2).Value=   "2"
         Columns(1).ValueItems(2).Value.vt=   8
         Columns(1).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(1).ValueItems(2).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(1).ValueItems(2).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDA"
         Columns(1).ValueItems(2).DisplayValue(2)=   "wMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMCAgIDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/"
         Columns(1).ValueItems(2).DisplayValue(3)=   "Pz/AwMDAwMCAgICAgICAgIDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgICAgICAgICAgIDA"
         Columns(1).ValueItems(2).DisplayValue(4)=   "wMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgIDAwMCAgICAgICAgIDAwMDAwMA/Pz8AAAA/Pz/AwMCA"
         Columns(1).ValueItems(2).DisplayValue(5)=   "gIDAwMDAwMDAwMCAgICAgICAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMCAgICAgIDA"
         Columns(1).ValueItems(2).DisplayValue(6)=   "wMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMDAwMCAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDA"
         Columns(1).ValueItems(2).DisplayValue(7)=   "wMDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(1).ValueItems(2).DisplayValue(8)=   "AAA="
         Columns(1).ValueItems(2).DisplayValue.vt=   9
         Columns(1).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems(3)._DefaultItem=   0
         Columns(1).ValueItems(3).Value=   "3"
         Columns(1).ValueItems(3).Value.vt=   8
         Columns(1).ValueItems(3).DisplayValue=   ""
         Columns(1).ValueItems(3).DisplayValue.vt=   8
         Columns(1).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems.Count=   4
         Columns(1).Caption=   "Allow"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=5953"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5874"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8196"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=1852"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=1773"
         Splits(0)._ColumnProps(9)=   "Column(1).AllowSizing=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=8209"
         Splits(0)._ColumnProps(11)=   "Column(1).FetchStyle=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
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
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=64,.parent=11,.alignment=3,.locked=-1"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=61,.parent=12,.alignment=3"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=62,.parent=13,.alignment=3"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=63,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=24,.parent=11,.alignment=2,.valignment=2"
         _StyleDefs(35)  =   ":id=24,.locked=-1"
         _StyleDefs(36)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=12,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=13,.alignment=3"
         _StyleDefs(38)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=15"
         _StyleDefs(39)  =   "Named:id=29:Normal"
         _StyleDefs(40)  =   ":id=29,.parent=0"
         _StyleDefs(41)  =   "Named:id=30:Heading"
         _StyleDefs(42)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(43)  =   ":id=30,.wraptext=-1"
         _StyleDefs(44)  =   "Named:id=31:Footing"
         _StyleDefs(45)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(46)  =   "Named:id=32:Selected"
         _StyleDefs(47)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(48)  =   "Named:id=33:Caption"
         _StyleDefs(49)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(50)  =   "Named:id=34:HighlightRow"
         _StyleDefs(51)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(52)  =   "Named:id=35:EvenRow"
         _StyleDefs(53)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(54)  =   "Named:id=36:OddRow"
         _StyleDefs(55)  =   ":id=36,.parent=29"
         _StyleDefs(56)  =   "Named:id=67:RecordSelector"
         _StyleDefs(57)  =   ":id=67,.parent=30"
         _StyleDefs(58)  =   "Named:id=70:FilterBar"
         _StyleDefs(59)  =   ":id=70,.parent=29"
      End
   End
   Begin VB.Frame fraPermissions 
      BorderStyle     =   0  'None
      Height          =   4245
      Left            =   150
      TabIndex        =   11
      Top             =   540
      Visible         =   0   'False
      Width           =   4935
      Begin TrueDBGrid80.TDBGrid tdgMain 
         Height          =   3855
         Left            =   60
         TabIndex        =   12
         Top             =   330
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   6800
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Module"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   16
         Columns(1)._MaxComboItems=   5
         Columns(1).ValueItems(0)._DefaultItem=   0
         Columns(1).ValueItems(0).Value=   "0"
         Columns(1).ValueItems(0).Value.vt=   8
         Columns(1).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(1).ValueItems(0).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(1).ValueItems(0).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
         Columns(1).ValueItems(0).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/"
         Columns(1).ValueItems(0).DisplayValue(3)=   "Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////////////////"
         Columns(1).ValueItems(0).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////"
         Columns(1).ValueItems(0).DisplayValue(5)=   "//////////////////////////////8/Pz8AAAA/Pz//////////////////////////////////"
         Columns(1).ValueItems(0).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////"
         Columns(1).ValueItems(0).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(1).ValueItems(0).DisplayValue(8)=   "AAA="
         Columns(1).ValueItems(0).DisplayValue.vt=   9
         Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems(1)._DefaultItem=   0
         Columns(1).ValueItems(1).Value=   "-1"
         Columns(1).ValueItems(1).Value.vt=   8
         Columns(1).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(1).ValueItems(1).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(1).ValueItems(1).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
         Columns(1).ValueItems(1).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////8AAAD///////////////////8/Pz8AAAA/"
         Columns(1).ValueItems(1).DisplayValue(3)=   "Pz////////8AAAAAAAAAAAD///////////////8/Pz8AAAA/Pz////8AAAAAAAAAAAAAAAAAAAD/"
         Columns(1).ValueItems(1).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////8AAAAAAAD///8AAAAAAAAAAAD///////8/Pz8AAAA/Pz////8A"
         Columns(1).ValueItems(1).DisplayValue(5)=   "AAD///////////8AAAAAAAAAAAD///8/Pz8AAAA/Pz////////////////////////8AAAAAAAD/"
         Columns(1).ValueItems(1).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////8AAAD///8/Pz8AAAA/Pz//////////////"
         Columns(1).ValueItems(1).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(1).ValueItems(1).DisplayValue(8)=   "AAA="
         Columns(1).ValueItems(1).DisplayValue.vt=   9
         Columns(1).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems(2)._DefaultItem=   0
         Columns(1).ValueItems(2).Value=   "2"
         Columns(1).ValueItems(2).Value.vt=   8
         Columns(1).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(1).ValueItems(2).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(1).ValueItems(2).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDA"
         Columns(1).ValueItems(2).DisplayValue(2)=   "wMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMCAgIDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/"
         Columns(1).ValueItems(2).DisplayValue(3)=   "Pz/AwMDAwMCAgICAgICAgIDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgICAgICAgICAgIDA"
         Columns(1).ValueItems(2).DisplayValue(4)=   "wMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgIDAwMCAgICAgICAgIDAwMDAwMA/Pz8AAAA/Pz/AwMCA"
         Columns(1).ValueItems(2).DisplayValue(5)=   "gIDAwMDAwMDAwMCAgICAgICAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMCAgICAgIDA"
         Columns(1).ValueItems(2).DisplayValue(6)=   "wMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMDAwMCAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDA"
         Columns(1).ValueItems(2).DisplayValue(7)=   "wMDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(1).ValueItems(2).DisplayValue(8)=   "AAA="
         Columns(1).ValueItems(2).DisplayValue.vt=   9
         Columns(1).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems(3)._DefaultItem=   0
         Columns(1).ValueItems(3).Value=   "3"
         Columns(1).ValueItems(3).Value.vt=   8
         Columns(1).ValueItems(3).DisplayValue=   ""
         Columns(1).ValueItems(3).DisplayValue.vt=   8
         Columns(1).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems.Count=   4
         Columns(1).Caption=   "Read Access"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   16
         Columns(2)._MaxComboItems=   5
         Columns(2).ValueItems(0)._DefaultItem=   0
         Columns(2).ValueItems(0).Value=   "0"
         Columns(2).ValueItems(0).Value.vt=   8
         Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
         Columns(2).ValueItems(0).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/"
         Columns(2).ValueItems(0).DisplayValue(3)=   "Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////////////////"
         Columns(2).ValueItems(0).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////"
         Columns(2).ValueItems(0).DisplayValue(5)=   "//////////////////////////////8/Pz8AAAA/Pz//////////////////////////////////"
         Columns(2).ValueItems(0).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////"
         Columns(2).ValueItems(0).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(2).ValueItems(0).DisplayValue(8)=   "AAA="
         Columns(2).ValueItems(0).DisplayValue.vt=   9
         Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(1)._DefaultItem=   0
         Columns(2).ValueItems(1).Value=   "-1"
         Columns(2).ValueItems(1).Value.vt=   8
         Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
         Columns(2).ValueItems(1).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////8AAAD///////////////////8/Pz8AAAA/"
         Columns(2).ValueItems(1).DisplayValue(3)=   "Pz////////8AAAAAAAAAAAD///////////////8/Pz8AAAA/Pz////8AAAAAAAAAAAAAAAAAAAD/"
         Columns(2).ValueItems(1).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////8AAAAAAAD///8AAAAAAAAAAAD///////8/Pz8AAAA/Pz////8A"
         Columns(2).ValueItems(1).DisplayValue(5)=   "AAD///////////8AAAAAAAAAAAD///8/Pz8AAAA/Pz////////////////////////8AAAAAAAD/"
         Columns(2).ValueItems(1).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////8AAAD///8/Pz8AAAA/Pz//////////////"
         Columns(2).ValueItems(1).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(2).ValueItems(1).DisplayValue(8)=   "AAA="
         Columns(2).ValueItems(1).DisplayValue.vt=   9
         Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(2)._DefaultItem=   0
         Columns(2).ValueItems(2).Value=   "2"
         Columns(2).ValueItems(2).Value.vt=   8
         Columns(2).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(2).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(2).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDA"
         Columns(2).ValueItems(2).DisplayValue(2)=   "wMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMCAgIDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/"
         Columns(2).ValueItems(2).DisplayValue(3)=   "Pz/AwMDAwMCAgICAgICAgIDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgICAgICAgICAgIDA"
         Columns(2).ValueItems(2).DisplayValue(4)=   "wMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgIDAwMCAgICAgICAgIDAwMDAwMA/Pz8AAAA/Pz/AwMCA"
         Columns(2).ValueItems(2).DisplayValue(5)=   "gIDAwMDAwMDAwMCAgICAgICAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMCAgICAgIDA"
         Columns(2).ValueItems(2).DisplayValue(6)=   "wMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMDAwMCAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDA"
         Columns(2).ValueItems(2).DisplayValue(7)=   "wMDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
         Columns(2).ValueItems(2).DisplayValue(8)=   "AAA="
         Columns(2).ValueItems(2).DisplayValue.vt=   9
         Columns(2).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(3)._DefaultItem=   0
         Columns(2).ValueItems(3).Value=   "3"
         Columns(2).ValueItems(3).Value.vt=   8
         Columns(2).ValueItems(3).DisplayValue=   ""
         Columns(2).ValueItems(3).DisplayValue.vt=   8
         Columns(2).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems.Count=   4
         Columns(2).Caption=   "Write Access"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3731"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3651"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8196"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=2275"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2196"
         Splits(0)._ColumnProps(9)=   "Column(1).AllowSizing=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=8209"
         Splits(0)._ColumnProps(11)=   "Column(1).FetchStyle=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2328"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2249"
         Splits(0)._ColumnProps(16)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8209"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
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
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=64,.parent=11,.alignment=3,.locked=-1"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=61,.parent=12,.alignment=3"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=62,.parent=13,.alignment=3"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=63,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=24,.parent=11,.alignment=2,.valignment=2"
         _StyleDefs(35)  =   ":id=24,.locked=-1"
         _StyleDefs(36)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=12,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=13,.alignment=3"
         _StyleDefs(38)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(2).Style:id=28,.parent=11,.alignment=2,.valignment=2"
         _StyleDefs(40)  =   ":id=28,.locked=-1"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=12,.alignment=3"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=13,.alignment=3"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=15"
         _StyleDefs(44)  =   "Named:id=29:Normal"
         _StyleDefs(45)  =   ":id=29,.parent=0"
         _StyleDefs(46)  =   "Named:id=30:Heading"
         _StyleDefs(47)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(48)  =   ":id=30,.wraptext=-1"
         _StyleDefs(49)  =   "Named:id=31:Footing"
         _StyleDefs(50)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(51)  =   "Named:id=32:Selected"
         _StyleDefs(52)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(53)  =   "Named:id=33:Caption"
         _StyleDefs(54)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(55)  =   "Named:id=34:HighlightRow"
         _StyleDefs(56)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(57)  =   "Named:id=35:EvenRow"
         _StyleDefs(58)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(59)  =   "Named:id=36:OddRow"
         _StyleDefs(60)  =   ":id=36,.parent=29"
         _StyleDefs(61)  =   "Named:id=67:RecordSelector"
         _StyleDefs(62)  =   ":id=67,.parent=30"
         _StyleDefs(63)  =   "Named:id=70:FilterBar"
         _StyleDefs(64)  =   ":id=70,.parent=29"
      End
      Begin VB.Label lblInfo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   90
         TabIndex        =   25
         Top             =   0
         Width           =   4755
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Frame fraWindowsUser 
      BorderStyle     =   0  'None
      Height          =   4245
      Left            =   150
      TabIndex        =   20
      Top             =   540
      Visible         =   0   'False
      Width           =   4935
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add..."
         Height          =   360
         Left            =   60
         TabIndex        =   22
         Top             =   3750
         Width           =   1065
      End
      Begin VB.CommandButton cmdRemove 
         Caption         =   "&Remove"
         Height          =   360
         Left            =   1200
         TabIndex        =   21
         Top             =   3750
         Width           =   1065
      End
      Begin TrueDBGrid80.TDBGrid tdgADUsers 
         Height          =   3345
         Left            =   60
         TabIndex        =   23
         Top             =   330
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   5900
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "User Name"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Domain"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3863"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3784"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=3598"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=3519"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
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
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=37,.parent=2,.namedParent=39"
         _StyleDefs(17)  =   "FilterBarStyle:id=40,.parent=1,.namedParent=42"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=38,.parent=37"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=41,.parent=40"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0"
         _StyleDefs(40)  =   "Named:id=30:Heading"
         _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=30,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=31:Footing"
         _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=32:Selected"
         _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=33:Caption"
         _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(49)  =   "Named:id=34:HighlightRow"
         _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(51)  =   "Named:id=35:EvenRow"
         _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=36:OddRow"
         _StyleDefs(54)  =   ":id=36,.parent=29"
         _StyleDefs(55)  =   "Named:id=39:RecordSelector"
         _StyleDefs(56)  =   ":id=39,.parent=30"
         _StyleDefs(57)  =   "Named:id=42:FilterBar"
         _StyleDefs(58)  =   ":id=42,.parent=29"
      End
      Begin VB.Label Label2 
         Caption         =   "Windows Accounts that can be impersonated by this user:"
         Height          =   225
         Left            =   90
         TabIndex        =   24
         Top             =   60
         Width           =   4515
      End
   End
   Begin MSComctlLib.TabStrip tabMain 
      Height          =   4845
      Left            =   60
      TabIndex        =   7
      Top             =   120
      Width           =   5115
      _ExtentX        =   9022
      _ExtentY        =   8546
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   4
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&General"
            Key             =   "General"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Permissions"
            Key             =   "UserPermissions"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Well Permissions"
            Key             =   "WellPermissions"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Windows &Accounts"
            Key             =   "WindowsUser"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   4095
      TabIndex        =   9
      Top             =   5070
      Width           =   1065
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   360
      Left            =   2940
      TabIndex        =   8
      Top             =   5070
      Width           =   1065
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   360
      Left            =   1800
      TabIndex        =   10
      Top             =   5610
      Visible         =   0   'False
      Width           =   1245
   End
End
Attribute VB_Name = "frmDefaultSecurity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'TODO: For some security level, only read access allowed?

Option Explicit

Private Const TAB_KEY_GENERAL As String = "General"
Private Const TAB_KEY_USER_PERMISSIONS As String = "UserPermissions"
Private Const TAB_KEY_WELL_PERMISSIONS As String = "WellPermissions"
Private Const TAB_KEY_WINDOWS_USER As String = "WindowsUser"

Private mobjModuleSecurity As clsModuleSecurity
Private objModuleAccessCol As clsModuleAccessCol
Private mobjUser As clsLogin
Private objModuleCol As clsModuleCol
Private mblnIsCancel As Boolean
Private objLevels As clsSecurityLevelCol
Private objOldLogin As clsLogin
Private mobjPermissions As Collection
Private mstrInfo As String
'

'Abstract   : Initialization logic, should be called before loading this form.
Public Sub Init(ByRef User As clsLogin, ByRef Permissions As Collection, Optional Info As String)
    
    Set mobjUser = User
    Set mobjPermissions = Permissions
    mstrInfo = Info
    mobjUser.CopyTo objOldLogin
    Set objModuleCol = New clsModuleCol
    Set objLevels = New clsSecurityLevelCol
    If mobjUser.User <> "" Then
        Caption = "Properties of " + User.User
        UIHelper.DisableTextBox txtUserName
    Else
        Caption = "New User"
        UIHelper.EnableTextBox txtUserName
    End If
    
    'lblInfo.Caption = WellSelectionInfo
    If Me.TextWidth(lblInfo.Caption) > lblInfo.Width Then
        tdgMain.Top = tdgMain.Top + lblInfo.Height
        tdgMain.Height = tdgMain.Height - lblInfo.Height
        lblInfo.Height = 2 * lblInfo.Height
    End If
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mblnIsCancel
End Property

Private Sub cboLevel_Click()

    If cboLevel.ListIndex >= 0 Then
        mobjUser.SecurityLevel = objLevels.Item(cboLevel.Text)
    End If
    
End Sub

Private Sub chkBlankPwd_Click()
    
    If chkBlankPwd.Value = vbChecked Then
        If Not mobjUser.SecurityLevel Is Nothing Then
            If mobjUser.SecurityLevel.SecurityLevel = AdminMenu Then
                MsgBox "You can't disable an Admin account.", vbExclamation
                chkBlankPwd.Value = vbUnchecked
                Exit Sub
            End If
        End If
        txtPassword.Text = ""
        txtPassword2.Text = ""
        DisableTextBox txtPassword
        DisableTextBox txtPassword2
    Else
        EnableTextBox txtPassword
        EnableTextBox txtPassword2
    End If
    
End Sub

'Abstract   : Add an Active Directory user to the list.
Private Sub cmdAdd_Click()
    
    On Error GoTo ErrorHandler
    
    Dim frm As frmDlgADUser
    Set frm = New frmDlgADUser
    frm.Show vbModal, Me
    
    If Not frm.IsCancel Then
        Dim objNewUser As clsADUser
        Set objNewUser = frm.User
        mobjUser.ActiveDirectoryUser.Add objNewUser, objNewUser.UserName
'        mobjUser.ActiveDirectoryUser.Add objNewUser, objNewUser.ToString        'ARS-20120327, key changed to domain\username
        ShowActiveDirectoryUsers
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdApply_Click()
        
    On Error GoTo ErrorHandler
    
    Save
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdCancel_Click()

    objOldLogin.CopyTo mobjUser
    mblnIsCancel = True
    Unload Me
    
End Sub

Private Sub cmdOK_Click()
            
    On Error GoTo ErrorHandler
    
    If tabMain.SelectedItem.Key = TAB_KEY_GENERAL Then
        If Not IsGeneralPageValid Then
            Exit Sub
        End If
        GetUserInfo
    End If
    
    Save
    mblnIsCancel = False
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

'Abstract   : Remove an Active Directory user from list.
Private Sub cmdRemove_Click()
        
    On Error GoTo ErrorHandler
    
    If tdgADUsers.SelBookmarks.Count = 0 Then
        MsgBox "Please select one row to be deleted.", vbExclamation
        Exit Sub
    End If
    
    Dim strUser As String, objArray As XArrayDB
    Set objArray = tdgADUsers.Array
    strUser = objArray.Value(tdgADUsers.Bookmark, tdgMain.col)
    'strUser = objArray.Value(tdgADUsers.Bookmark, tdgMain.col) & "\" & objArray.Value(tdgADUsers.Bookmark, 1)   'ARS-20120327
    
    '//ARS-20120327
'    Dim objUser As clsADUser
'    Set objUser = mobjUser.ActiveDirectoryUser.Item(strUser)
    
    mobjUser.ActiveDirectoryUser.Remove strUser
    '//ShowActiveDirectoryUsers
    tdgADUsers.Delete
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub Form_Load()

    mblnIsCancel = True
    PopulateSecurityLevel
    ShowUserInfo
    PopulateWellPermissions
    lblInfo.Caption = mstrInfo
    
    If mobjUser.WellModuleAccess.Count = 0 Then
        tabMain.Tabs.Remove 2
    End If
    
#If PE Then
    Me.tdgMain.Columns(1).Visible = False
    
    tabMain.Tabs.Remove 3   'TAB_KEY_WELL_PERMISSIONS
    tabMain.Tabs.Remove 2   'TAB_KEY_USER_PERMISSIONS
#End If
End Sub

'Abstract   : Populate data grid with default module access
Private Sub PopulateWellPermissions()
    
    'define array
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, objModuleCol.Count - 1, 0, 2
    
    'populate array with module name
    Dim objModule As clsModule, i As Long
    For Each objModule In objModuleCol
        objArray(i, 0) = objModule.ModuleName
        i = i + 1
    Next objModule
    
    tdgMain.Array = objArray
    RefreshModuleAccess

End Sub

Private Sub RefreshModuleAccess()
    
    Dim objArray As XArrayDB
    Set objArray = tdgMain.Array
    
    'populate aggregated module access for each module
    Dim i As Long, objModule As clsModule
    For i = 0 To objArray.upperbound(1)
        Set objModule = objModuleCol.Item(objArray(i, 0))
        objArray(i, 1) = 3
        objArray(i, 2) = 3
        If Not mobjUser.SecurityLevel Is Nothing Then
            If mobjUser.SecurityLevel.CanRead(objModule) Then
                objArray(i, 1) = Utility.GetAggregateModuleReadAccess(mobjPermissions, objModule) '  mobjUser.GetAggregateModuleReadAccess(objModule)
            End If
            If mobjUser.SecurityLevel.CanWrite(objModule) Then
                objArray(i, 2) = Utility.GetAggregateModuleWriteAccess(mobjPermissions, objModule) 'mobjUser.GetAggregateModuleWriteAccess(objModule)
            End If
        End If
    Next i
    
    'display to grid
    tdgMain.Array = objArray
    tdgMain.ReBind
    
End Sub

'Abstract   : Save default module security to database
Private Sub Save()
    
    Dim objSecurityManager As clsSecurityManager
    Set objSecurityManager = New clsSecurityManager
    objSecurityManager.SaveOrUpdateUser mobjUser
    objSecurityManager.SavePermissions mobjPermissions

'    objSecurityManager.SaveUserPermissions mobjUser
    
End Sub

Private Sub tabMain_BeforeClick(Cancel As Integer)
    
    On Error GoTo ErrorHandler
    
    If tabMain.SelectedItem.Key = TAB_KEY_GENERAL Then
        If Not IsGeneralPageValid Then
            Cancel = 1
            Exit Sub
        End If
        GetUserInfo
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub tabMain_Click()
    
    On Error GoTo ErrorHandler
    
    fraGeneral.Visible = (tabMain.SelectedItem.Key = TAB_KEY_GENERAL)
    fraPermissions.Visible = (tabMain.SelectedItem.Key = TAB_KEY_WELL_PERMISSIONS)
    fraWindowsUser.Visible = (tabMain.SelectedItem.Key = TAB_KEY_WINDOWS_USER)
    fraUserPermissions.Visible = (tabMain.SelectedItem.Key = TAB_KEY_USER_PERMISSIONS)
    
    If tabMain.SelectedItem.Key = TAB_KEY_WELL_PERMISSIONS Then
        PopulateWellPermissions
    ElseIf tabMain.SelectedItem.Key = TAB_KEY_USER_PERMISSIONS Then
        PopulateUserPermissions
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub PopulateUserPermissions()

    'get permissions for this user
    Dim objPermissions As clsUserPermissionAccesCol
    Set objPermissions = mobjUser.UserPermissionAccessCol
    
    'define array
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, objPermissions.Count - 1, 0, 2
    
    'populate array with module name
    Dim obj As clsUserPermissionAccess, i As Long
    For Each obj In objPermissions
        objArray(i, 0) = obj.UserPermission.UserPermissionName
        objArray(i, 1) = 3
        If Not mobjUser.SecurityLevel Is Nothing Then
            If mobjUser.SecurityLevel.CanAccess(obj.UserPermission) Then
                objArray(i, 1) = obj.HasAccess()
            End If
        End If
        i = i + 1
    Next obj
    
    tdgUserPermission.Array = objArray
    tdgUserPermission.ReBind
    
End Sub

Private Sub tdgMain_Click()
    
    tdgMain.PostMsg MESSAGE_ID_CLICK
    
End Sub

'TODO: How to differentiate a disable cell?
Private Sub tdgMain_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    
    If col = 1 Or col = 2 Then
    
        'get module for this row
'        Dim objArray As XArrayDB
'        Set objArray = tdgMain.Array
'        Dim strModuleName As String
'        strModuleName = objArray.Value(Bookmark, 0)
'        Dim objModule As clsModule
'        Set objModule = objModuleCol.Item(strModuleName)

        'CellStyle.Locked = Not mobjUser.SecurityLevel.CanWrite(objModule)
        'CellStyle.BackgroundPicture = LoadResPicture(101, vbResBitmap)
        'CellStyle.BackColor = vbRed
        'CellStyle.ForegroundPicture = LoadResPicture(101, vbResBitmap)
    End If
    
End Sub

Private Sub tdgMain_PostEvent(ByVal MsgId As Integer)
    
    On Error GoTo ErrorHandler
    
    If MsgId = MESSAGE_ID_CLICK Then
        If tdgMain.col = 1 Or tdgMain.col = 2 Then
        
            Dim enmStatus As AggregateAccessStatus, enmNextStatus As AggregateAccessStatus
            Dim objArray As XArrayDB
            Set objArray = tdgMain.Array
            
            Dim strModuleName As String, objModule As clsModule
            strModuleName = objArray.Value(tdgMain.Row, 0)
            Set objModule = objModuleCol.Item(strModuleName)
            If tdgMain.col = 1 Then
                If Not mobjUser.SecurityLevel.CanRead(objModule) Then
                    Exit Sub
                End If
            Else
                If Not mobjUser.SecurityLevel.CanWrite(objModule) Then
                    Exit Sub
                End If
            End If
            
            enmStatus = objArray.Value(tdgMain.Row, tdgMain.col)
            enmNextStatus = UIHelper.GetNextCheckBoxStatus(enmStatus)
            objArray.Value(tdgMain.Row, tdgMain.col) = enmNextStatus
            
            Dim blnNewStatus As Boolean
            blnNewStatus = CBool(enmNextStatus)
            
            Dim objModuleAccessCol As clsModuleAccessCol, i As Long
            For Each objModuleAccessCol In mobjUser.WellModuleAccess
                'Set objModule = objModuleCol.Item(objArray(tdgMain.Row, 0))
                If tdgMain.col = 1 Then
                    Utility.SetAggregateModuleReadAccess mobjPermissions, objModule, blnNewStatus
'                    mobjUser.SetAggregateModuleReadAccess objModule, blnNewStatus
                    
                Else
                    Utility.SetAggregateModuleWriteAccess mobjPermissions, objModule, blnNewStatus
'                    mobjUser.SetAggregateModuleWriteAccess objModule, blnNewStatus
                End If
            Next objModuleAccessCol
            
            RefreshModuleAccess
            
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub PopulateSecurityLevel()
    
    Dim objLevel As clsSecurityLevel
    For Each objLevel In objLevels
        cboLevel.AddItem objLevel.LevelName
    Next objLevel
    
End Sub

Private Sub ShowUserInfo()
    
    txtUserName.Text = mobjUser.User
    If Not mobjUser.SecurityLevel Is Nothing Then
        UIHelper.SelectComboBoxMemberByText cboLevel, mobjUser.SecurityLevel.LevelName
    End If
    txtRemark.Text = mobjUser.Remarks
    txtDateCreated.Text = FormatDateTime(mobjUser.DateCreated, vbLongDate)
    
    If Trim$(mobjUser.Password) = "" And mobjUser.UserID <> "" Then
        chkBlankPwd.Value = vbChecked
    Else
        chkBlankPwd.Value = vbUnchecked
        txtPassword.Text = mobjUser.Password
        txtPassword2.Text = mobjUser.Password
    End If
    
    ShowActiveDirectoryUsers
    
End Sub

Private Function IsGeneralPageValid() As Boolean
    
    IsGeneralPageValid = False
    
    If Trim$(txtUserName.Text) = "" Then
        MsgBox "Please enter user name.", vbExclamation
        txtUserName.SetFocus
        Exit Function
    End If
    
    If cboLevel.ListIndex = -1 Then
        MsgBox "Please enter security level for this user.", vbExclamation
        cboLevel.SetFocus
        Exit Function
    End If
    
    If chkBlankPwd.Value <> vbChecked Then
        If Trim$(txtPassword.Text) = "" Then
            MsgBox "Please enter password.", vbExclamation
            txtPassword.SetFocus
            Exit Function
        End If
        
        If Trim$(txtPassword.Text) <> Trim$(txtPassword2.Text) Then
            MsgBox "The password was not correctly confirmed. Please ensure that the password and confirmation match exactly.", vbExclamation
            txtPassword.SetFocus
            Exit Function
        End If
    End If
    
    IsGeneralPageValid = True
    
End Function

Private Sub GetUserInfo()
    
    mobjUser.User = txtUserName.Text
    mobjUser.SecurityLevel = objLevels.Item(cboLevel.Text)
    mobjUser.Remarks = txtRemark.Text
    mobjUser.Password = txtPassword.Text
    
End Sub

Private Sub ShowActiveDirectoryUsers()
    
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, mobjUser.ActiveDirectoryUser.Count - 1, 0, 1
    
    Dim objUser As clsADUser, i As Long
    For Each objUser In mobjUser.ActiveDirectoryUser
        objArray.Value(i, 0) = objUser.UserName
        objArray.Value(i, 1) = objUser.PDC
        i = i + 1
    Next objUser
    
    tdgADUsers.Array = objArray
    tdgADUsers.ReBind
    
End Sub

Private Sub tdgUserPermission_Click()
    tdgUserPermission.PostMsg MESSAGE_ID_CLICK
End Sub

Private Sub tdgUserPermission_PostEvent(ByVal MsgId As Integer)

    If MsgId = MESSAGE_ID_CLICK Then
        If tdgUserPermission.col = 1 Then
        
            Dim enmStatus As AggregateAccessStatus, enmNextStatus As AggregateAccessStatus
            Dim objArray As XArrayDB
            Set objArray = tdgUserPermission.Array
            
            Dim strPermissionName As String, objPermissionAccess As clsUserPermissionAccess
            strPermissionName = objArray.Value(tdgUserPermission.Row, 0)
            Set objPermissionAccess = mobjUser.UserPermissionAccessCol.Item(strPermissionName)
           
            If Not mobjUser.SecurityLevel.CanAccess(objPermissionAccess.UserPermission) Then
                Exit Sub
            End If

            enmStatus = objArray.Value(tdgUserPermission.Row, tdgUserPermission.col)
            enmNextStatus = UIHelper.GetNextCheckBoxStatus(enmStatus)
            objArray.Value(tdgUserPermission.Row, tdgUserPermission.col) = enmNextStatus

            Dim blnNewStatus As Boolean
            blnNewStatus = CBool(enmNextStatus)
            objPermissionAccess.HasAccess = blnNewStatus

            PopulateUserPermissions
            
        End If
    End If
    
End Sub

Private Sub txtPassword_GotFocus()
    HilightTextBox txtPassword
End Sub

Private Sub txtPassword2_GotFocus()
    HilightTextBox txtPassword2
End Sub

Private Sub txtRemark_GotFocus()
    HilightTextBox txtRemark
End Sub

Private Sub txtUserName_GotFocus()
    HilightTextBox txtUserName
End Sub
