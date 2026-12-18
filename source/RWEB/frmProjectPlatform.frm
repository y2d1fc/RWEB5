VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmProjectPlatform 
   Caption         =   "Project & Platform List"
   ClientHeight    =   5955
   ClientLeft      =   2940
   ClientTop       =   3000
   ClientWidth     =   9735
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   100
   Icon            =   "frmProjectPlatform.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5955
   ScaleWidth      =   9735
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Enabled         =   0   'False
      Height          =   360
      Left            =   7395
      TabIndex        =   1
      Top             =   5460
      Width           =   1065
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   360
      Left            =   8520
      TabIndex        =   0
      Top             =   5460
      Width           =   1065
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4560
      Top             =   5565
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":09BA
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":0ACC
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":0E1E
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":0F30
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":1042
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":1154
            Key             =   "selected_closed"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":14A6
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmProjectPlatform.frx":15B8
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "&Apply"
      Enabled         =   0   'False
      Height          =   360
      Left            =   5460
      TabIndex        =   2
      Top             =   5460
      Width           =   1065
   End
   Begin TrueOleDBGrid80.TDBGrid tdgMain 
      Height          =   5175
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9690
      _ExtentX        =   17092
      _ExtentY        =   9128
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Project"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Platform"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   16
      Columns(2)._MaxComboItems=   5
      Columns(2).ValueItems(0)._DefaultItem=   0
      Columns(2).ValueItems(0).Value=   "0"
      Columns(2).ValueItems(0).Value.vt=   8
      Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAA5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODkAAAA5ODn/////////////////"
      Columns(2).ValueItems(0).DisplayValue(2)=   "//////////////////85ODkAAAA5ODn///////////////////////////////////85ODkAAAA5"
      Columns(2).ValueItems(0).DisplayValue(3)=   "ODn///////////////////////////////////85ODkAAAA5ODn/////////////////////////"
      Columns(2).ValueItems(0).DisplayValue(4)=   "//////////85ODkAAAA5ODn///////////////////////////////////85ODkAAAA5ODn/////"
      Columns(2).ValueItems(0).DisplayValue(5)=   "//////////////////////////////85ODkAAAA5ODn/////////////////////////////////"
      Columns(2).ValueItems(0).DisplayValue(6)=   "//85ODkAAAA5ODn///////////////////////////////////85ODkAAAA5ODn/////////////"
      Columns(2).ValueItems(0).DisplayValue(7)=   "//////////////////////85ODkAAAA5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODkA"
      Columns(2).ValueItems(0).DisplayValue(8)=   "AAA="
      Columns(2).ValueItems(0).DisplayValue.vt=   9
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "1"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAA5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODkAAAA5ODn/////////////////"
      Columns(2).ValueItems(1).DisplayValue(2)=   "//////////////////85ODkAAAA5ODn///////////8AAAD///////////////////85ODkAAAA5"
      Columns(2).ValueItems(1).DisplayValue(3)=   "ODn///////8AAAAAAAAAAAD///////////////85ODkAAAA5ODn///8AAAAAAAAAAAAAAAAAAAD/"
      Columns(2).ValueItems(1).DisplayValue(4)=   "//////////85ODkAAAA5ODn///8AAAAAAAD///8AAAAAAAAAAAD///////85ODkAAAA5ODn///8A"
      Columns(2).ValueItems(1).DisplayValue(5)=   "AAD///////////8AAAAAAAAAAAD///85ODkAAAA5ODn///////////////////////8AAAAAAAD/"
      Columns(2).ValueItems(1).DisplayValue(6)=   "//85ODkAAAA5ODn///////////////////////////8AAAD///85ODkAAAA5ODn/////////////"
      Columns(2).ValueItems(1).DisplayValue(7)=   "//////////////////////85ODkAAAA5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODkA"
      Columns(2).ValueItems(1).DisplayValue(8)=   "AAA="
      Columns(2).ValueItems(1).DisplayValue.vt=   9
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(2)._DefaultItem=   0
      Columns(2).ValueItems(2).Value=   "2"
      Columns(2).ValueItems(2).Value.vt=   8
      Columns(2).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(2).ValueItems(2).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(2).ValueItems(2).DisplayValue(1)=   "AAAAAAAhICFCQUI5ODk5ODk5ODkxMDExMDExMDEpKCk5ODkhICEAAABKSUq1trW9vr3Gx8bW19bG"
      Columns(2).ValueItems(2).DisplayValue(2)=   "x8bW19bGx8bOz87Gx8ZCQUIAAAAxMDHOz87Oz869vr3Gx8a9vr3W19a9vr3Gx8bOz84pKCkAAAAx"
      Columns(2).ValueItems(2).DisplayValue(3)=   "MDHGx8bOz87Oz87Oz87Gx8bGx8bGx8a9vr3Oz845ODkAAABCQULOz87Gx8a9vr3Gx8bOz87Oz87G"
      Columns(2).ValueItems(2).DisplayValue(4)=   "x8bOz87Oz845ODkAAAApKCnOz87Gx8bGx8bOz87Gx8bGx8bOz87Gx8bOz84pKCkAAAAxMDHGx8bG"
      Columns(2).ValueItems(2).DisplayValue(5)=   "x8bOz87W19bGx8a9vr3Oz87Gx8bW19Y5ODkAAABCQULOz869vr29vr3Oz87Oz87Gx8bGx8a9vr3G"
      Columns(2).ValueItems(2).DisplayValue(6)=   "x8YxMDEAAAApKCnGx8bW19bOz87Gx8bGx8bOz87Gx8bW19bGx8YxMDEAAABKSUq9vr3Oz87W19a9"
      Columns(2).ValueItems(2).DisplayValue(7)=   "vr29vr3Oz87Gx8bGx8a1trVKSUoAAAAxMDFKSUohICE5ODk5ODkxMDE5ODkxMDExMDFCQUIpKCkA"
      Columns(2).ValueItems(2).DisplayValue(8)=   "AAA="
      Columns(2).ValueItems(2).DisplayValue.vt=   9
      Columns(2).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(3)._DefaultItem=   0
      Columns(2).ValueItems(3).Value=   "3"
      Columns(2).ValueItems(3).Value.vt=   8
      Columns(2).ValueItems(3).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(2).ValueItems(3).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(2).ValueItems(3).DisplayValue(1)=   "AAAAAAA5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODkAAAA5ODnGx8bGx8bGx8bGx8bG"
      Columns(2).ValueItems(3).DisplayValue(2)=   "x8bGx8bGx8bGx8bGx8Y5ODkAAAA5ODnGx8bGx8bGx8aEhoTGx8bGx8bGx8bGx8bGx8Y5ODkAAAA5"
      Columns(2).ValueItems(3).DisplayValue(3)=   "ODnGx8bGx8aEhoSEhoSEhoTGx8bGx8bGx8bGx8Y5ODkAAAA5ODnGx8aEhoSEhoSEhoSEhoSEhoTG"
      Columns(2).ValueItems(3).DisplayValue(4)=   "x8bGx8bGx8Y5ODkAAAA5ODnGx8aEhoSEhoTGx8aEhoSEhoSEhoTGx8bGx8Y5ODkAAAA5ODnGx8aE"
      Columns(2).ValueItems(3).DisplayValue(5)=   "hoTGx8bGx8bGx8aEhoSEhoSEhoTGx8Y5ODkAAAA5ODnGx8bGx8bGx8bGx8bGx8bGx8aEhoSEhoTG"
      Columns(2).ValueItems(3).DisplayValue(6)=   "x8Y5ODkAAAA5ODnGx8bGx8bGx8bGx8bGx8bGx8bGx8aEhoTGx8Y5ODkAAAA5ODnGx8bGx8bGx8bG"
      Columns(2).ValueItems(3).DisplayValue(7)=   "x8bGx8bGx8bGx8bGx8bGx8Y5ODkAAAA5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODk5ODkA"
      Columns(2).ValueItems(3).DisplayValue(8)=   "AAA="
      Columns(2).ValueItems(3).DisplayValue.vt=   9
      Columns(2).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   4
      Columns(2).Caption=   "In Use"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   3
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   582
      Splits(0)._SavedRecordSelectors=   -1  'True
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=3"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=4551"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4471"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8196"
      Splits(0)._ColumnProps(5)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Merge=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=7620"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=7541"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8196"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1826"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1746"
      Splits(0)._ColumnProps(16)=   "Column(2)._ColStyle=8209"
      Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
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
      DataView        =   1
      DeadAreaBackColor=   14215660
      ScrollTrack     =   -1  'True
      RowDividerColor =   15790320
      RowSubDividerColor=   15790320
      DirectionAfterEnter=   1
      DirectionAfterTab=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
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
      _StyleDefs(16)  =   "RecordSelectorStyle:id=49,.parent=2,.namedParent=51"
      _StyleDefs(17)  =   "FilterBarStyle:id=52,.parent=1,.namedParent=54"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=50,.parent=49"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=53,.parent=52"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=3,.locked=-1"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=3,.bold=-1"
      _StyleDefs(32)  =   ":id=21,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(33)  =   ":id=21,.fontname=Tahoma"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=40,.parent=11,.alignment=3,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=37,.parent=12,.alignment=3,.bold=-1"
      _StyleDefs(38)  =   ":id=37,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(39)  =   ":id=37,.fontname=Tahoma"
      _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=38,.parent=13,.alignment=3"
      _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=39,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=44,.parent=11,.alignment=2,.valignment=2"
      _StyleDefs(43)  =   ":id=44,.locked=-1"
      _StyleDefs(44)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12,.alignment=3,.bold=-1"
      _StyleDefs(45)  =   ":id=41,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(46)  =   ":id=41,.fontname=Tahoma"
      _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13,.alignment=3"
      _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(49)  =   "Named:id=29:Normal"
      _StyleDefs(50)  =   ":id=29,.parent=0"
      _StyleDefs(51)  =   "Named:id=30:Heading"
      _StyleDefs(52)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(53)  =   ":id=30,.wraptext=-1"
      _StyleDefs(54)  =   "Named:id=31:Footing"
      _StyleDefs(55)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(56)  =   "Named:id=32:Selected"
      _StyleDefs(57)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(58)  =   "Named:id=33:Caption"
      _StyleDefs(59)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(60)  =   "Named:id=34:HighlightRow"
      _StyleDefs(61)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(62)  =   "Named:id=35:EvenRow"
      _StyleDefs(63)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(64)  =   "Named:id=36:OddRow"
      _StyleDefs(65)  =   ":id=36,.parent=29"
      _StyleDefs(66)  =   "Named:id=51:RecordSelector"
      _StyleDefs(67)  =   ":id=51,.parent=30"
      _StyleDefs(68)  =   "Named:id=54:FilterBar"
      _StyleDefs(69)  =   ":id=54,.parent=29"
   End
End
Attribute VB_Name = "frmProjectPlatform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const COL_PROJECTNAME = 0
Const COL_PLATFORMNAME = 1
Const COL_INUSE = 2
'Const COL_INUSECOUNT = 3
Const COL_PROJECTID = 3
Const COL_PLATFORMID = 4

Const VAL_FALSE = 0
Const VAL_TRUE = 1
Const VAL_FALSE_GREYED = 2
Const VAL_TRUE_GREYED = 3


Private adrPending As ADODB.Recordset
Private firstLoadValidation As Boolean

Private Sub createPendingChangesRecordset()
   Set adrPending = New ADODB.Recordset
   adrPending.CursorLocation = adUseClient
   adrPending.LockType = adLockBatchOptimistic
   
   adrPending.fields.Append "Project_ID", adGUID
   adrPending.fields.Append "Platform_ID", adGUID
   adrPending.fields.Append "InUse", adInteger
   
   adrPending.open
End Sub



Private Function getPlatformInUseCountRecordset() As ADODB.Recordset
Dim strSql As String

   strSql = "SELECT a.Platform_ID, a.Project_ID, COUNT(b.Slot_ID) AS UsedCounter " & _
            "FROM Platform_Slots b INNER JOIN " & _
            "Well_Table c ON b.Slot_ID = c.Slot_ID RIGHT OUTER JOIN " & _
            "Platforms a ON b.Platform_ID = a.Platform_ID " & _
            "Where (a.Project_ID Is Not Null) " & _
            "GROUP BY a.Platform_ID, a.Project_ID"

Dim adr As New ADODB.Recordset
   adr.CursorLocation = adUseClient
   
   RWEB_Open
   
   adr.open strSql, cnRweb, adOpenStatic, adLockReadOnly
   Set adr.ActiveConnection = Nothing
   
   RWEB_Close
   
   Set getPlatformInUseCountRecordset = adr
End Function


Private Function getProjectPlatformListRecordset() As ADODB.Recordset
Dim strSql As String
Dim adr As ADODB.Recordset

   Set adr = New ADODB.Recordset
   adr.CursorLocation = adUseClient
   
   strSql = "select a.Project_ID, a.Project_Name, b.Platform_ID, b.Platform_Name " & _
            "from Well_Projects a cross join Platforms b order by Project_Name, Platform_Name"
   
   RWEB_Open
   adr.open strSql, cnRweb, adOpenKeyset, adLockBatchOptimistic
   Set adr.ActiveConnection = Nothing
   RWEB_Close
   
   Set getProjectPlatformListRecordset = adr
End Function


Private Function validateAfterLoad() As Boolean
Dim strSql As String
Dim adrPlatform As ADODB.Recordset
Dim isDataValid As Boolean

   isDataValid = True
   
   Set adrPlatform = New ADODB.Recordset
   adrPlatform.CursorLocation = adUseClient
   
   strSql = "SELECT     dbo.Platform_Slots.Platform_ID, dbo.Well_Table.Project_ID, " & _
            "dbo.Platforms.Project_ID AS PlatformProject_ID " & _
            "FROM         dbo.Platform_Slots INNER JOIN " & _
            "dbo.Well_Table ON dbo.Platform_Slots.Slot_ID = dbo.Well_Table.Slot_ID LEFT OUTER JOIN " & _
            "dbo.Platforms ON dbo.Platform_Slots.Platform_ID = dbo.Platforms.Platform_ID"
   
   RWEB_Open
   adrPlatform.open strSql, cnRweb, adOpenKeyset, adLockReadOnly
   Set adrPlatform.ActiveConnection = Nothing
   RWEB_Close

   If (adrPlatform.RecordCount > 0) Then
   
      adrPlatform.MoveFirst
      Do While Not adrPlatform.EOF
      
         If ("" & adrPlatform("PlatformProject_ID") = "") Then
            GoTo invalidData
         Else
            If (adrPlatform("PlatformProject_ID") <> adrPlatform("Project_ID")) Then
               GoTo invalidData
            End If
         End If
         
        
         adrPlatform.MoveNext
      Loop
      
   End If
   
exit_function:
   validateAfterLoad = isDataValid
   Exit Function
   
invalidData:
   isDataValid = False
   MsgBox "Some platforms have been assigned to multiple projects. Please check your well data", vbExclamation + vbOKOnly
   GoTo exit_function

End Function

Private Function validateBeforeSave() As Boolean
Dim strSql As String
Dim adrLocal As ADODB.Recordset

   Set adrLocal = New ADODB.Recordset
   adrLocal.fields.Append "Project_ID", adGUID
   adrLocal.fields.Append "Platform_ID", adGUID
   adrLocal.fields.Append "Project_Name", adVarChar, 100
   adrLocal.fields.Append "Platform_Name", adVarChar, 100
   adrLocal.fields.Append "InUse", adBoolean
   adrLocal.open
   
   
Dim objArray As XArrayDB
   Set objArray = tdgMain.Array

'populate from datagrid, so it will be easier to manipulate
Dim intRow As Integer
   For intRow = 0 To objArray.Count(1) - 1
'         If (objArray(intRow, COL_INUSE) = VAL_TRUE Or objArray(intRow, COL_INUSE) = VAL_TRUE_GREYED) Then
            adrLocal.AddNew
            adrLocal("Project_ID") = objArray(intRow, COL_PROJECTID)
            adrLocal("Project_Name") = objArray(intRow, COL_PROJECTNAME)
            adrLocal("Platform_ID") = objArray(intRow, COL_PLATFORMID)
            adrLocal("Platform_Name") = objArray(intRow, COL_PLATFORMNAME)
            adrLocal("InUse") = (objArray(intRow, COL_INUSE) = VAL_TRUE Or objArray(intRow, COL_INUSE) = VAL_TRUE_GREYED)
            adrLocal.Update
'         End If
      Next


'get list of all platform that assigned to a project
Dim adrDB As ADODB.Recordset
   Set adrDB = New ADODB.Recordset
   adrDB.CursorLocation = adUseClient
   
   strSql = "SELECT dbo.Well_Table.Well, dbo.Well_Table.Project_ID, dbo.Platform_Slots.Platform_ID " & _
            "FROM  dbo.Well_Table inner JOIN dbo.Platform_Slots " & _
            "ON dbo.Platform_Slots.Slot_ID = dbo.Well_Table.Slot_ID " & _
            "LEFT OUTER JOIN dbo.Platforms ON dbo.Platform_Slots.Platform_ID = dbo.Platforms.Platform_ID"
   
   RWEB_Open
   adrDB.open strSql, cnRweb, adOpenKeyset, adLockOptimistic
   Set adrDB.ActiveConnection = Nothing
   RWEB_Close
   
'combine local and db data
If (adrLocal.RecordCount > 0) Then
   
   adrLocal.MoveFirst
   Do While Not adrLocal.EOF
      
      If adrLocal("InUse") Then
         adrDB.Filter = "Project_ID='" & adrLocal("Project_ID") & "' and Platform_ID='" & adrLocal("Platform_ID") & "'"
         If adrDB.RecordCount > 0 Then
            'do nothing
            'it's okay to assign a platform to a project without well using it
         Else
            adrDB.AddNew
            'adrDB("adrDB("") = adrLocal("")") = adrLocal("adrDB("") = adrLocal("")")
            adrDB("Platform_ID") = adrLocal("Platform_ID")
            adrDB.Update
         End If
      Else
         adrDB.Filter = "Project_ID='" & adrLocal("Project_ID") & "' and Platform_ID='" & adrLocal("Platform_ID") & "'"
         If adrDB.RecordCount > 0 Then
            MsgBox "Well: " & adrDB("Well") & " is using a platform that not assigned to a project"
            Exit Function
         Else
            'do nothing
         End If
      End If
   
      adrLocal.MoveNext
   Loop

   'debug print
'   adrDB.Filter = adFilterNone
'   If adrDB.RecordCount > 0 Then
'      adrDB.MoveFirst
'      Do While Not adrDB.EOF
'         Debug.Print adrDB("Well") & " - " & adrDB("Project_ID") & " - " & adrDB("Platform_ID")
'         adrDB.MoveNext
'      Loop
'   End If
End If
   
   validateBeforeSave = True
   
End Function



'Private Function validateOnlyAttachedToOneProject(pPlatformId As String, pProjectId As String) As Boolean
'Dim isDataValid As Boolean
'Dim strSql As String
'Dim adrCheck As ADODB.Recordset
'
'   isDataValid = True
'
'   Set adrCheck = New ADODB.Recordset
'   adrCheck.CursorLocation = adUseClient
'   strSql = "Select Platform_ID, Project_ID from Well_Table inner join Platform_Slots " & _
'            "on Well_Table.Slot_ID = Platform_Slots.Slot_ID " & _
'            "where Platform_ID = '" & pPlatformId & "'"
'
'   RWEB_Open
'   adrCheck.open strSql, cnRweb, adOpenKeyset, adLockReadOnly
'   Set adrCheck.ActiveConnection = Nothing
'   RWEB_Close
'
'   If (adrCheck.RecordCount > 0) Then
'
'      adrCheck.MoveFirst
'      Do While Not adrCheck.EOF
'
'         If (adrCheck("Project_ID") <> pProjectId) Then
'            GoTo invalidData
'         End If
'
'         adrCheck.MoveNext
'      Loop
'
'   End If
'
'
'exit_function:
'   validateOnlyAttachedToOneProject = isDataValid
'   Exit Function
'
'invalidData:
'   isDataValid = False
'   GoTo exit_function
'
'End Function

Private Function validateExistingData() As Boolean
'1. each platform must be referenced to one project only

Dim strSql As String
Dim adrPlatform As ADODB.Recordset
Dim adrCheck As ADODB.Recordset
Dim currentPlatformID As String
Dim currentProjectID As String
Dim isDataValid As Boolean

   isDataValid = True
   
   Set adrPlatform = New ADODB.Recordset
   adrPlatform.CursorLocation = adUseClient
   strSql = "Select Platform_ID, Project_ID from Platforms"
   RWEB_Open
   adrPlatform.open strSql, cnRweb, adOpenKeyset, adLockReadOnly
   Set adrPlatform.ActiveConnection = Nothing
   RWEB_Close

   If (adrPlatform.RecordCount > 0) Then
   
      adrPlatform.MoveFirst
      Do While Not adrPlatform.EOF
      
         currentPlatformID = adrPlatform("Platform_ID")
         currentProjectID = "" & adrPlatform("Project_ID")
      
      
         Set adrCheck = New ADODB.Recordset
         adrCheck.CursorLocation = adUseClient
         strSql = "Select Platform_ID, Project_ID from Well_Table inner join Platform_Slots " & _
                  "on Well_Table.Slot_ID = Platform_Slots.Slot_ID " & _
                  "where Platform_ID = '" & currentPlatformID & "'"
      
         RWEB_Open
         adrCheck.open strSql, cnRweb, adOpenKeyset, adLockReadOnly
         Set adrCheck.ActiveConnection = Nothing
         RWEB_Close
         
         If (adrCheck.RecordCount > 0) Then
         
            adrCheck.MoveFirst
            Do While Not adrCheck.EOF
            
               If (adrCheck("Project_ID") <> currentProjectID) Then
                  GoTo invalidData
               End If
            
               adrCheck.MoveNext
            Loop
         
         End If
      
         adrPlatform.MoveNext
         
      Loop
   End If

exitFunction:
   validateExistingData = isDataValid
   Exit Function
   
invalidData:
   isDataValid = False
   MsgBox "Some platforms have been assigned to multiple projects. Please check your well data", vbExclamation + vbOKOnly
   GoTo exitFunction
   

End Function


Private Function getMainRecordset() As ADODB.Recordset
Dim adrMain As ADODB.Recordset

   'clean up previous recordset if exist
   If Not adrMain Is Nothing Then
      If adrMain.State = adStateOpen Then
         adrMain.Close
      End If
      Set adrMain = Nothing
   End If
   
   Set adrMain = New ADODB.Recordset
   adrMain.CursorLocation = adUseClient
   adrMain.LockType = adLockBatchOptimistic
   adrMain.CursorType = adOpenKeyset
   
   'hidden field
   adrMain.fields.Append "Project_ID", adGUID
   adrMain.fields.Append "Platform_ID", adGUID
'   adrMain.fields.Append "InUseCount", adInteger
   
   'visible field
   adrMain.fields.Append "Project_Name", adVarChar, 50
   adrMain.fields.Append "Platform_Name", adVarChar, 100
   adrMain.fields.Append "InUse", adInteger
   
   adrMain.open
   Set getMainRecordset = adrMain
   
End Function

Private Sub addPendingChanges(pProjectId As String, pPlatformId As String, pInUse As Integer)
   If Not adrPending Is Nothing Then
      adrPending.Filter = "Project_ID = '" & pProjectId & "' AND Platform_ID = '" & pPlatformId & "'"
      If adrPending.RecordCount = 0 Then
         adrPending.Filter = adFilterNone
         adrPending.AddNew
         adrPending("Project_Id") = pProjectId
         adrPending("Platform_Id") = pPlatformId
         adrPending("InUse") = pInUse
         adrPending.Update
      Else
         adrPending.Delete adAffectCurrent
         adrPending.Filter = adFilterNone
      End If
   End If
   
   If IsPendingChanges Then
      cmdApply.Enabled = True
      cmdOK.Enabled = True
   Else
      cmdApply.Enabled = False
      cmdOK.Enabled = False
   End If
End Sub

Private Function IsPendingChanges() As Boolean
   If Not adrPending Is Nothing Then
      IsPendingChanges = (adrPending.RecordCount > 0)
   Else
      IsPendingChanges = False
   End If
End Function

Private Sub cmdCancel_Click()
   If (IsPendingChanges) Then
      If MsgBox("Data changes is not saved, continue?", vbExclamation + vbYesNo) = vbNo Then
         Exit Sub
      End If
   End If
   
   Unload Me
End Sub

Private Sub Form_Activate()
   If Not firstLoadValidation Then
   
'      If Not validateExistingData Then
'         cmdCancel.SetFocus

'         SendKeys "~"
'      End If
      validateAfterLoad
      firstLoadValidation = True
   End If
End Sub

Private Sub Form_Load()

   PopulateUserDataGrid

End Sub

Private Sub cmdApply_Click()
    
    On Error GoTo ErrorHandler
    
    If IsPendingChanges Then
      If Not validateBeforeSave() Then
         Exit Sub
      End If
      
      Save
      cmdApply.Enabled = False
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub


Private Sub cmdOK_Click()

    On Error GoTo ErrorHandler
    
'    Save
'    Unload Me
    
    If IsPendingChanges Then
      If Not validateBeforeSave() Then
         Exit Sub
      End If
      
      Save
    End If
    
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub PopulateUserDataGrid()
Dim adrList As ADODB.Recordset
Dim adrUse As ADODB.Recordset
Dim adrMain As ADODB.Recordset
Dim strProjectId As String
Dim strPlatformId As String
Dim intUsedCounter As Integer

    createPendingChangesRecordset
    Set adrList = getProjectPlatformListRecordset()
    Set adrUse = getPlatformInUseCountRecordset()
    Set adrMain = getMainRecordset()
    
    'copy list of project-platform
    If adrList.RecordCount > 0 Then
      adrList.MoveFirst
      Do While Not adrList.EOF
         adrMain.AddNew
         adrMain("Project_ID") = adrList("Project_ID")
         adrMain("Platform_ID") = adrList("Platform_ID")
         adrMain("Project_Name") = adrList("Project_Name")
         adrMain("Platform_Name") = adrList("Platform_Name")
         adrMain("InUse") = VAL_FALSE
         adrMain.Update
         
         adrList.MoveNext
      Loop
    End If
    
    If adrUse.RecordCount > 0 And adrMain.RecordCount > 0 Then
    
      adrUse.MoveFirst
      Do While Not adrUse.EOF
         
         strProjectId = adrUse("Project_ID")
         strPlatformId = adrUse("Platform_ID")
         intUsedCounter = adrUse("UsedCounter")
         
         adrMain.Filter = "Project_Id='" & strProjectId & "' AND Platform_ID='" & strPlatformId & "'"
         If adrMain.RecordCount > 0 Then
            adrMain.MoveFirst
            Do While Not adrMain.EOF
               adrMain("InUse") = IIf(intUsedCounter = 0, VAL_TRUE, VAL_TRUE_GREYED)
               adrMain.MoveNext
            Loop
         End If
         
         adrMain.Filter = "Project_Id<>'" & strProjectId & "' AND Platform_ID='" & strPlatformId & "'"
         If adrMain.RecordCount > 0 Then
            adrMain.MoveFirst
            Do While Not adrMain.EOF
               adrMain("InUse") = VAL_FALSE_GREYED    'IIf(intUsedCounter = 0, VAL_FALSE, VAL_FALSE_GREYED)
               adrMain.MoveNext
            Loop
         End If
      
         adrUse.MoveNext
      Loop
    
    End If
    
    adrMain.Filter = adFilterNone
    
    
    
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, 0, 0, 4

    Dim i As Long
    i = 0

   If adrMain.RecordCount > 0 Then
   
      adrMain.MoveFirst
      Do While Not adrMain.EOF
      
         PopulateXArrayDB objArray, i, adrMain
         i = i + 1
      
         adrMain.MoveNext
      Loop
   
   End If

    If i = 0 Then
        objArray.DeleteRows 0
    End If
    RefreshDataGrid objArray
    tdgMain.ReBind
End Sub



Private Sub PopulateXArrayDB(ByRef Data As XArrayDB, ByRef row As Long, ByRef List As ADODB.Recordset)
    
    If row > 0 Then
        Data.AppendRows
    End If
    
    Data.Value(row, COL_PROJECTNAME) = List("Project_Name").Value
    Data.Value(row, COL_PLATFORMNAME) = List("Platform_Name").Value
    Data.Value(row, COL_PROJECTID) = List("Project_ID").Value
    Data.Value(row, COL_PLATFORMID) = List("Platform_ID").Value
    Data.Value(row, COL_INUSE) = List("InUse").Value
    
End Sub


Private Sub tdgMain_Click()
        
    tdgMain.PostMsg 1      'just send some integer
    
End Sub


Private Sub tdgMain_PostEvent(ByVal MsgId As Integer)
        
     If MsgId = 1 Then
         Dim currentRow As Integer
         Dim currentCol As Integer
         
         currentCol = tdgMain.Col
         currentRow = tdgMain.Bookmark
         
         If currentCol <> COL_INUSE Then Exit Sub
         
         'keep bookmark to be restored later so the grid wont be scrolled automatically
         Dim varOldBookmark As Variant, varFirstRow As Variant
         varOldBookmark = tdgMain.Bookmark
         varFirstRow = tdgMain.FirstRow
         
         
         Dim objArray As XArrayDB
         Set objArray = tdgMain.Array
         
         Dim currentValue As Integer
         currentValue = objArray.Value(currentRow, currentCol)
         
         
         'greyed item cannot be clicked
         If (currentValue = VAL_FALSE_GREYED Or currentValue = VAL_TRUE_GREYED) Then Exit Sub
         
         Dim strProjectId As String
         Dim strPlatformId As String
         Dim intInUse As Integer
         
         If (currentValue = VAL_FALSE) Then
            tdgMain.Array.Value(currentRow, COL_INUSE) = VAL_TRUE
         Else
            tdgMain.Array.Value(currentRow, COL_INUSE) = VAL_FALSE
         End If
         
         strProjectId = tdgMain.Array.Value(currentRow, COL_PROJECTID)
         strPlatformId = tdgMain.Array.Value(currentRow, COL_PLATFORMID)
         intInUse = tdgMain.Array.Value(currentRow, COL_INUSE)
         
         addPendingChanges strProjectId, strPlatformId, intInUse
         updatePlatformForOtherProject strProjectId, strPlatformId, intInUse
         
         tdgMain.ReBind
         
         'restore bookmark
         tdgMain.FirstRow = varFirstRow
         tdgMain.Bookmark = varOldBookmark
     End If

End Sub

Private Sub updatePlatformForOtherProject(pProjectId As String, pPlatformId As String, pInUse As Integer)
Dim intRow As Integer
Dim intCol As Integer
Dim objArray As XArrayDB

   Set objArray = tdgMain.Array
   
   For intRow = 0 To objArray.UpperBound(1)
      If (objArray.Value(intRow, COL_PROJECTID) <> pProjectId And _
         objArray.Value(intRow, COL_PLATFORMID) = pPlatformId) Then
         
         If pInUse = VAL_FALSE Then
            objArray.Value(intRow, COL_INUSE) = VAL_FALSE
         ElseIf pInUse = VAL_TRUE Then
            objArray.Value(intRow, COL_INUSE) = VAL_FALSE_GREYED
         End If
      End If
      
   Next
   

End Sub

'TODO: Don't restore bookmark if user switch from grouping mode to plain mode
Private Sub RefreshDataGrid(ByRef Data As XArrayDB)
    

    tdgMain.Array = Data
    tdgMain.ReBind

End Sub






Private Sub Save()
Dim blnInTrx As Boolean
Dim strSql As String


    On Error GoTo errhandler
    
    If adrPending.RecordCount > 0 Then
    
      RWEB_Open
      
      cnRweb.BeginTrans
      blnInTrx = True
    
      adrPending.MoveFirst
      Do While Not adrPending.EOF
      
         If (adrPending("InUse") = 0) Then
            strSql = "update Platforms set Project_ID=null where Platform_ID='" & adrPending("Platform_ID") & "'"
         Else
            strSql = "update Platforms set Project_ID='" & adrPending("Project_ID") & "' where Platform_ID='" & adrPending("Platform_ID") & "'"
         End If
      
         cnRweb.Execute strSql
         
         adrPending.MoveNext
      Loop
      
      cnRweb.CommitTrans
      blnInTrx = False
      
      RWEB_Close
    End If
    
    adrPending.Close
    createPendingChangesRecordset
    
exitsub:
   Exit Sub
   
errhandler:
   If blnInTrx Then
      If cnRweb.State = adStateOpen Then
         cnRweb.RollbackTrans
      End If
   End If
   
   MsgBox Err.Description, vbExclamation
      
End Sub




