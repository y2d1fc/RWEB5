VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmWellModuleSecurity 
   Caption         =   "R-WEB Security"
   ClientHeight    =   6345
   ClientLeft      =   2940
   ClientTop       =   3000
   ClientWidth     =   11400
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
   Icon            =   "frmWellModuleSecurity.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   11400
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkDoGrouping 
      Caption         =   "&Group Similar Wells"
      Height          =   195
      Left            =   3180
      TabIndex        =   14
      Top             =   180
      Value           =   1  'Checked
      Width           =   1785
   End
   Begin VB.CommandButton cmdReport 
      Caption         =   "&Report..."
      Height          =   360
      Left            =   5010
      TabIndex        =   13
      Top             =   5850
      Visible         =   0   'False
      Width           =   1065
   End
   Begin TrueOleDBGrid80.TDBGrid tdgMain 
      Height          =   5175
      Left            =   3180
      TabIndex        =   12
      Top             =   480
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   9128
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "User"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Wells"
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
      Columns(2).Caption=   "Read"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   16
      Columns(3)._MaxComboItems=   5
      Columns(3).ValueItems(0)._DefaultItem=   0
      Columns(3).ValueItems(0).Value=   "0"
      Columns(3).ValueItems(0).Value.vt=   8
      Columns(3).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(3).ValueItems(0).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(3).ValueItems(0).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
      Columns(3).ValueItems(0).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/"
      Columns(3).ValueItems(0).DisplayValue(3)=   "Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////////////////"
      Columns(3).ValueItems(0).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////"
      Columns(3).ValueItems(0).DisplayValue(5)=   "//////////////////////////////8/Pz8AAAA/Pz//////////////////////////////////"
      Columns(3).ValueItems(0).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////////////8/Pz8AAAA/Pz//////////////"
      Columns(3).ValueItems(0).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
      Columns(3).ValueItems(0).DisplayValue(8)=   "AAA="
      Columns(3).ValueItems(0).DisplayValue.vt=   9
      Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(1)._DefaultItem=   0
      Columns(3).ValueItems(1).Value=   "-1"
      Columns(3).ValueItems(1).Value.vt=   8
      Columns(3).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(3).ValueItems(1).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(3).ValueItems(1).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz//////////////////"
      Columns(3).ValueItems(1).DisplayValue(2)=   "//////////////////8/Pz8AAAA/Pz////////////8AAAD///////////////////8/Pz8AAAA/"
      Columns(3).ValueItems(1).DisplayValue(3)=   "Pz////////8AAAAAAAAAAAD///////////////8/Pz8AAAA/Pz////8AAAAAAAAAAAAAAAAAAAD/"
      Columns(3).ValueItems(1).DisplayValue(4)=   "//////////8/Pz8AAAA/Pz////8AAAAAAAD///8AAAAAAAAAAAD///////8/Pz8AAAA/Pz////8A"
      Columns(3).ValueItems(1).DisplayValue(5)=   "AAD///////////8AAAAAAAAAAAD///8/Pz8AAAA/Pz////////////////////////8AAAAAAAD/"
      Columns(3).ValueItems(1).DisplayValue(6)=   "//8/Pz8AAAA/Pz////////////////////////////8AAAD///8/Pz8AAAA/Pz//////////////"
      Columns(3).ValueItems(1).DisplayValue(7)=   "//////////////////////8/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
      Columns(3).ValueItems(1).DisplayValue(8)=   "AAA="
      Columns(3).ValueItems(1).DisplayValue.vt=   9
      Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(2)._DefaultItem=   0
      Columns(3).ValueItems(2).Value=   "2"
      Columns(3).ValueItems(2).Value.vt=   8
      Columns(3).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(3).ValueItems(2).DisplayValue(0)=   "bHQAAMIBAABCTcIBAAAAAAAANgAAACgAAAALAAAACwAAAAEAGAAAAAAAjAEAAAAAAAAAAAAAAAAA"
      Columns(3).ValueItems(2).DisplayValue(1)=   "AAAAAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDA"
      Columns(3).ValueItems(2).DisplayValue(2)=   "wMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMCAgIDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/"
      Columns(3).ValueItems(2).DisplayValue(3)=   "Pz/AwMDAwMCAgICAgICAgIDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgICAgICAgICAgIDA"
      Columns(3).ValueItems(2).DisplayValue(4)=   "wMDAwMDAwMA/Pz8AAAA/Pz/AwMCAgICAgIDAwMCAgICAgICAgIDAwMDAwMA/Pz8AAAA/Pz/AwMCA"
      Columns(3).ValueItems(2).DisplayValue(5)=   "gIDAwMDAwMDAwMCAgICAgICAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMCAgICAgIDA"
      Columns(3).ValueItems(2).DisplayValue(6)=   "wMA/Pz8AAAA/Pz/AwMDAwMDAwMDAwMDAwMDAwMDAwMCAgIDAwMA/Pz8AAAA/Pz/AwMDAwMDAwMDA"
      Columns(3).ValueItems(2).DisplayValue(7)=   "wMDAwMDAwMDAwMDAwMDAwMA/Pz8AAAA/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8/Pz8A"
      Columns(3).ValueItems(2).DisplayValue(8)=   "AAA="
      Columns(3).ValueItems(2).DisplayValue.vt=   9
      Columns(3).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(3)._DefaultItem=   0
      Columns(3).ValueItems(3).Value=   "3"
      Columns(3).ValueItems(3).Value.vt=   8
      Columns(3).ValueItems(3).DisplayValue=   ""
      Columns(3).ValueItems(3).DisplayValue.vt=   8
      Columns(3).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems.Count=   4
      Columns(3).Caption=   "Write"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   582
      Splits(0)._SavedRecordSelectors=   -1  'True
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=6403"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=6324"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8196"
      Splits(0)._ColumnProps(5)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Merge=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=4445"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=4366"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8196"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1826"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1746"
      Splits(0)._ColumnProps(16)=   "Column(2)._ColStyle=8209"
      Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(18)=   "Column(3).Width=1773"
      Splits(0)._ColumnProps(19)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(3)._WidthInPix=1693"
      Splits(0)._ColumnProps(21)=   "Column(3)._ColStyle=8209"
      Splits(0)._ColumnProps(22)=   "Column(3).Order=4"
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
      _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=48,.parent=11,.alignment=2,.valignment=2"
      _StyleDefs(50)  =   ":id=48,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=45,.parent=12,.alignment=3,.bold=-1"
      _StyleDefs(52)  =   ":id=45,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(53)  =   ":id=45,.fontname=Tahoma"
      _StyleDefs(54)  =   "Splits(0).Columns(3).FooterStyle:id=46,.parent=13,.alignment=3"
      _StyleDefs(55)  =   "Splits(0).Columns(3).EditorStyle:id=47,.parent=15"
      _StyleDefs(56)  =   "Named:id=29:Normal"
      _StyleDefs(57)  =   ":id=29,.parent=0"
      _StyleDefs(58)  =   "Named:id=30:Heading"
      _StyleDefs(59)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(60)  =   ":id=30,.wraptext=-1"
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
      _StyleDefs(73)  =   "Named:id=51:RecordSelector"
      _StyleDefs(74)  =   ":id=51,.parent=30"
      _StyleDefs(75)  =   "Named:id=54:FilterBar"
      _StyleDefs(76)  =   ":id=54,.parent=29"
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete..."
      Height          =   360
      Left            =   3900
      TabIndex        =   9
      Top             =   5850
      Width           =   1065
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add..."
      Height          =   360
      Left            =   1680
      TabIndex        =   8
      Top             =   5850
      Width           =   1065
   End
   Begin VB.PictureBox picFutureWells 
      BackColor       =   &H80000005&
      Height          =   465
      Left            =   120
      ScaleHeight     =   405
      ScaleWidth      =   2895
      TabIndex        =   6
      Top             =   5190
      Width           =   2955
      Begin VB.CheckBox chkFutureWells 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   30
         TabIndex        =   7
         Top             =   60
         Width           =   285
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Future Wells"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   540
         TabIndex        =   10
         Top             =   90
         Width           =   1065
      End
      Begin VB.Image Image1 
         Height          =   240
         Left            =   270
         Picture         =   "frmWellModuleSecurity.frx":09BA
         Top             =   60
         Width           =   240
      End
   End
   Begin VB.CommandButton cmdToggleWells 
      Caption         =   "&Show Wells >>"
      Height          =   360
      Left            =   120
      TabIndex        =   5
      ToolTipText     =   "Click this button to show the well selector"
      Top             =   5850
      Width           =   1515
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "&Edit..."
      Height          =   360
      Left            =   2790
      TabIndex        =   4
      Top             =   5850
      Width           =   1065
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   360
      Left            =   9840
      TabIndex        =   2
      Top             =   5850
      Width           =   1065
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   360
      Left            =   10965
      TabIndex        =   1
      Top             =   5850
      Width           =   1065
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   6300
      Top             =   5550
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
            Picture         =   "frmWellModuleSecurity.frx":0CFC
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":0E0E
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":1160
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":1272
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":1384
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":1496
            Key             =   "selected_closed"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":17E8
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellModuleSecurity.frx":18FA
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView tvwWellSecurity 
      Height          =   4995
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   8811
      _Version        =   393217
      Indentation     =   353
      LabelEdit       =   1
      Style           =   7
      Checkboxes      =   -1  'True
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "&Apply"
      Height          =   360
      Left            =   7710
      TabIndex        =   3
      Top             =   5820
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.Label lblInfo 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label2"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3180
      TabIndex        =   11
      Top             =   150
      Visible         =   0   'False
      Width           =   8835
   End
End
Attribute VB_Name = "frmWellModuleSecurity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONTROL_DISTANCE As Long = 100
Private Const COLUMN_READ_ACCESS As Long = 2
Private Const COLUMN_WRITE_ACCESS As Long = 3
Private Const COLUMN_USER_KEY As Long = 4
Private Const COLUMN_PERMISSIONS_KEY As Long = 5
Private Const REPORT_FILE_NAME As String = "security.rpt"

Private objSecurityManager As clsSecurityManager
Private DataChanged As Boolean
Private mi_ProjectNodeCount As Integer
Private colUsers As clsLoginCol
Private objLastUpdatedUser As clsLogin
Private colLastUpdatedPermissions As Collection
Private lngWellCount As Long
Private blnLoading As Boolean
Private colRemovedWells As Collection
Private colAddedWells As Collection
Private blnIsDataGridRefreshing As Boolean
Private strLastUpdatedPermissionsKey As String
Private lngLastUpdatedRow As Long
Private blnNoNeedToSaveOnRowChanges As Boolean
'

'//ARS-20120531 ex ARS-20120430
Private blnFormResultOK As Boolean
Private blnFormResultApply As Boolean

#If PE Then

Public Property Get FormResultOK() As Boolean
    FormResultOK = blnFormResultOK
End Property

Public Property Get FormResultApply() As Boolean
    FormResultApply = blnFormResultApply
End Property

#End If
'//end of ARS-20120531 ex ARS-20120430

Private Sub SetSelectedUser(ByRef User As clsLogin, ByRef RowKey As String, Optional ByVal Selected As Boolean = False)
    
    On Error GoTo ErrorHandler
    
    Dim objArray As XArrayDB
    Set objArray = tdgMain.Array
    
    Dim intFrom As Long, intTo As Long
    intFrom = objArray.lowerbound(1)
    intTo = objArray.upperbound(1)
    
    Dim i As Integer
    For i = intFrom To intTo
        If Trim$(UCase$(User.User)) = Trim$(UCase$(objArray.Value(i, COLUMN_USER_KEY))) Then
            If Trim$(UCase$(RowKey)) = Trim$(UCase$(objArray.Value(i, COLUMN_PERMISSIONS_KEY))) Then
                tdgMain.Bookmark = i
                If Selected Then
                    tdgMain.SelBookmarks.Add i
                End If
                Exit For
            End If
        End If
    Next i

    Exit Sub
    
ErrorHandler:
    
    
End Sub

Private Sub chkDoGrouping_Click()
    
    'Save pending changes before change grouping
    If IsPendingChanges() Then
        If strLastUpdatedPermissionsKey <> "" Then
           If lngLastUpdatedRow <> -1 Then
                SaveLastUpdatedObjectAndRefreshDataGrid
                blnNoNeedToSaveOnRowChanges = True
                ResetLastUpdatedObjects
            End If
        End If
    End If
    
    PopulateUserDataGrid
    
End Sub

Private Sub chkFutureWells_Click()
    
    'UpdateWellPermissions
    ResetWellSelectionChangesCollection
    If chkFutureWells.Value = vbChecked Then
        colAddedWells.Add ""
    Else
        colRemovedWells.Add ""
    End If
    UpdateWellPermissionsForAllUser
    PopulateUserDataGrid
    
End Sub

Private Sub chkFutureWells_GotFocus()
    SaveLastUpdatedObjectAndRefreshDataGrid
End Sub

Private Sub cmdAdd_Click()

    On Error GoTo ErrorHandler
    
    Dim objUser As clsLogin, colWells As Collection
    Set objUser = New clsLogin
    Set colWells = GetWellSelection()
    objUser.SetDefaultWellPermissions colWells
    
    Dim frm As frmDefaultSecurity
    Set frm = New frmDefaultSecurity
    frm.Init objUser, objUser.WellModuleAccess, lblInfo.Caption
    frm.Show vbModal, Me
    
    If Not frm.IsCancel Then
        'RefreshPermissionsForAllUsers
        colUsers.Add objUser, objUser.UserID
        PopulateUserDataGrid
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdAdd_GotFocus()
    SaveLastUpdatedObjectAndRefreshDataGrid
End Sub

Private Sub cmdDelete_Click()

    On Error GoTo ErrorHandler
    
    If Not IsUserSelected() Then
        MsgBox "Please highlight one row to delete.", vbExclamation
        Exit Sub
    End If
    
    Dim objUser As clsLogin
    Set objUser = GetSelectedUser()
    
    If vbYes <> MsgBox("Are you sure want to delete user '" + Trim$(objUser.User) + "'?", vbQuestion + vbYesNoCancel) Then
        Exit Sub
    End If
    
    Dim objViewMngr As clsPressureViewManager
    Set objViewMngr = New clsPressureViewManager
    
    Dim blnHasView As Boolean, blnHasTemplate As Boolean
    blnHasView = objViewMngr.DoesUserHavePressureView(objUser)
    blnHasTemplate = REXHelper.DoesUserHaveRexTemplate(objUser)
    
    If blnHasView Or blnHasTemplate Then
        
        Dim strMsg As String
        strMsg = MakeDeleteMessage(objUser, blnHasView, blnHasTemplate)
        
        Dim intResult As VbMsgBoxResult
        intResult = MsgBox(strMsg, vbQuestion + vbYesNoCancel)
        
        If intResult = vbCancel Then
            Exit Sub
        ElseIf intResult = vbYes Then
            
            '// Show list of user to assign pressure view and REX template
            Dim frmUser As frmDlgSelectUser
            Set frmUser = New frmDlgSelectUser
            frmUser.Init colUsers, objUser
            frmUser.Show vbModal, Me
            If frmUser.IsCancel Then
                Set frmUser = Nothing
                Exit Sub
            End If
            
            Dim objSelectedUser As clsLogin
            Set objSelectedUser = frmUser.SelectedUser
            Set frmUser = Nothing
            
        End If
    End If
    
    '// Delete from database, collection, and datagrid
    If Not objSelectedUser Is Nothing Then
        objSecurityManager.DeleteUserAndChangeObjectsOwnership objUser, objSelectedUser
    Else
        objSecurityManager.DeleteUser objUser
    End If
    colUsers.Remove objUser.UserID
    DeleteUserFromDataGrid objUser
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Function MakeDeleteMessage(ByRef User As clsLogin, ByVal HasView As Boolean, ByVal HasTemplate As Boolean) As String

    Dim strMsg As String
    strMsg = IIf(HasView Or HasTemplate, "User '" + Trim$(User.User) + "' ", "")
    
    If HasView Then
        strMsg = strMsg + "has pressure view(s) "
        If HasTemplate Then
            strMsg = strMsg + " and "
        End If
    End If
    
    If HasTemplate Then
        strMsg = strMsg + "has REX template(s)"
    End If
    
    If strMsg <> "" Then
        strMsg = strMsg + "." + vbNewLine + _
            "Do you want to change this user's "
        If HasView Then
            strMsg = strMsg + "pressure view(s) "
            If HasTemplate Then
                strMsg = strMsg + "and "
            End If
        End If
        If HasTemplate Then
            strMsg = strMsg + "REX template(s) "
        End If
        strMsg = strMsg + "owner?"
    End If
    
    MakeDeleteMessage = strMsg
    
End Function

Private Sub cmdDelete_GotFocus()
    SaveLastUpdatedObjectAndRefreshDataGrid
End Sub

Private Sub cmdEdit_GotFocus()
    SaveLastUpdatedObjectAndRefreshDataGrid
End Sub

Private Sub cmdReport_Click()
    
    On Error GoTo ErrorHandler
    
    If Dir(gstrReportFolder & REPORT_FILE_NAME) = "" Then
        MsgBox "Couldn't find " & REPORT_FILE_NAME & ".  Reinstall this application", _
          vbOKOnly + vbExclamation, "Missing Distribution File"
        Exit Sub
    End If
    
    Dim adrWells As ADODB.Recordset, objWell As clsWellData
    Set objWell = New clsWellData
    Set adrWells = objWell.GetWellData()
    
    'Get data
    Dim adrUser As ADODB.Recordset
    Set adrUser = ReportHelper.CreateUserData(colUsers, adrWells)
    
    'Do preview
    Dim frm As frmReportViewer
    Set frm = New frmReportViewer
    frm.Init gstrReportFolder & REPORT_FILE_NAME, adrUser
    frm.Show vbModal
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdToggleWells_GotFocus()
    SaveLastUpdatedObjectAndRefreshDataGrid
End Sub

Private Sub Form_Initialize()
    
    Set objSecurityManager = New clsSecurityManager
    Set colUsers = objSecurityManager.GetAllUsers()
    HideWellSelector
    UpdateShowHideButtonCaption
    ResetLastUpdatedObjects
    
End Sub

Private Sub Form_Load()

    blnLoading = True
    PopulateWellTree
    UIHelper.CheckAllNodes tvwWellSecurity
    UpdateWellPermissions
    PopulateUserDataGrid
    blnLoading = False
    
#If PE Then
    blnFormResultOK = False
    blnFormResultApply = False

    Me.tdgMain.Columns(2).Visible = False
#End If

End Sub

Private Sub cmdApply_Click()
    
    On Error GoTo ErrorHandler
    
    '//ARS-20120531 ex ARS-20120430
    blnFormResultApply = True
    
    Save
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdCancel_Click()
            
    Unload Me
    
End Sub

Private Sub cmdEdit_Click()
    
    On Error GoTo ErrorHandler
    
    If tdgMain.Bookmark < 0 Then
        MsgBox "You have not selected any user.", vbExclamation
        Exit Sub
    End If
    
    If Not IsUserSelected() Then
        MsgBox "Please highlight one row to edit.", vbExclamation
        Exit Sub
    End If
    
    'Define selected user
    Dim objSelectedUser As clsLogin
    Set objSelectedUser = GetSelectedUser()
    
    'Show edit form
    Dim frm As frmDefaultSecurity
    Set frm = New frmDefaultSecurity
    Dim strInfo As String, colPermissions As Collection
    Set colPermissions = GetSelectedPermissions(objSelectedUser)
    strInfo = MakeWellInfoString(colPermissions)
    frm.Init objSelectedUser, colPermissions, strInfo
    frm.Show vbModal, Me
    
    'Only refresh if it changed
    If Not frm.IsCancel Then
        PopulateUserDataGrid
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdOK_Click()

    On Error GoTo ErrorHandler
    
'    Save
'    Unload Me
    
    '//ARS-20120531 ex ARS-20120430
    blnFormResultOK = True
        
    If IsPendingChanges() Then
        SavePendingChanges
        
        'flag that any data was changed
        blnFormResultApply = True
        
    End If
    
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub PopulateUserDataGrid()
    
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, 0, 0, 5
    
    Dim objUser As clsLogin, i As Long, colAllGroupedPermissions As Collection
    Dim colGroupedPermission As Collection, objPermission As clsModuleAccessCol
    Dim enmReadAccess As AggregateAccessStatus, enmWriteAccess As AggregateAccessStatus
    Dim strKey As String, colModuleAccess As Collection
    For Each objUser In colUsers
        If chkDoGrouping.Value = vbChecked Then
            Set colAllGroupedPermissions = objUser.GetGroupedWellModuleSecurity()
            If colAllGroupedPermissions.Count = 0 Then
    '            strKey = "KEY:NO-WELL"
    '            PopulateXArrayDB objArray, i, objUser, 3, 3, "<None>", strKey
    '            i = i + 1
            Else
                For Each colGroupedPermission In colAllGroupedPermissions
                    For Each objPermission In colGroupedPermission
                        enmReadAccess = objPermission.GetAggregateReadAccess()
                        enmWriteAccess = objPermission.GetAggregateWriteAccess()
                        strKey = "KEY:" + CStr(objPermission.GetReadAccess()) + CStr(objPermission.GetWriteAccess())
                        If objPermission.WellId = "" Then
                            strKey = strKey + "FUTURE_WELLS"
                        End If
                        Exit For
                    Next objPermission
                    PopulateXArrayDB objArray, i, objUser, enmReadAccess, enmWriteAccess, GetSecurityRemark(colGroupedPermission), strKey
                    i = i + 1
                Next colGroupedPermission
            End If
        Else 'Show security for each well without grouping
            Dim strWellName As String
            Set colModuleAccess = objUser.WellModuleAccess
            If colModuleAccess.Count > 0 Then
                For Each objPermission In colModuleAccess
                    strKey = ""
                    If Trim$(objPermission.WellId) = "" Then
                        strWellName = "Future Wells"
                    Else
                        strKey = objPermission.WellId
                        strWellName = GetWellName(objPermission.WellId)
                    End If
                    PopulateXArrayDB objArray, i, objUser, objPermission.GetAggregateReadAccess(), objPermission.GetAggregateWriteAccess(), strWellName, strKey
                    i = i + 1
                Next objPermission
            End If
        End If
    Next objUser
    
    If i = 0 Then
        objArray.DeleteRows 0
    End If
    RefreshDataGrid objArray

End Sub

Private Function GetWellName(ByRef WellId As String) As String
    
    On Error GoTo ErrorHandler
    
    GetWellName = tvwWellSecurity.Nodes(WellId).Text
    
    Exit Function
    
ErrorHandler:
    
End Function

Private Sub PopulateXArrayDB(ByRef Data As XArrayDB, ByRef Row As Long, ByRef User As clsLogin, ByVal ReadAccess As AggregateAccessStatus, ByVal WriteAccess As AggregateAccessStatus, ByRef Remarks As String, ByVal Key As String)
    
    If Row > 0 Then
        Data.AppendRows
    End If
    
    Data.Value(Row, 0) = User.User + " (" + User.SecurityLevel.LevelName + ")"
    '//Data.Value(Row, 1) = User.SecurityLevel.LevelName
    Data.Value(Row, 1) = Remarks
    If User.CanRead Then
        Data.Value(Row, 2) = ReadAccess
    Else
        Data.Value(Row, 2) = 3
    End If
    If User.CanWrite Then
        Data.Value(Row, 3) = WriteAccess
    Else
        Data.Value(Row, 3) = 3
    End If
    Data.Value(Row, 4) = User.User
    Data.Value(Row, 5) = Key
    
End Sub

Private Function GetSecurityRemark(ByRef Permissions As Collection) As String
            
    On Error GoTo ErrorHandler
    
    If Permissions Is Nothing Then
        GetSecurityRemark = ""
        Exit Function
    End If
    
    If Permissions.Count = 0 Then
        GetSecurityRemark = ""
        Exit Function
    End If
    
    If Permissions.Count = 1 Then
        Dim objPermission As clsModuleAccessCol
        Set objPermission = Permissions(1)
        If objPermission.WellId <> "" Then
            GetSecurityRemark = tvwWellSecurity.Nodes(objPermission.WellId).Text
        Else
            GetSecurityRemark = "Future wells"
        End If
        Exit Function
    End If
    
    GetSecurityRemark = CStr(Permissions.Count) + " wells"
    
    Exit Function
    
ErrorHandler:
    
    GetSecurityRemark = Err.Description
    
End Function

Private Sub PopulateWellTree()
    
    'Get well data
    Dim objWellData As clsWellData
    Set objWellData = New clsWellData
    Dim adrProjects As ADODB.Recordset
    Set adrProjects = objWellData.GetWellData()
    
    'Build tree using well data
    UIHelper.PopulateWellTree tvwWellSecurity, ImageList1, adrProjects
    lngWellCount = adrProjects.RecordCount
    adrProjects.Close
    Set adrProjects = Nothing
    
    'Add new well node to the tree
'    Dim objNewWell As Node
'    Set objNewWell = tvwWellSecurity.Nodes.Add("root", tvwChild, "", "NEW WELL", "closed")
'    objNewWell.Tag = "W"
'    objNewWell.Bold = True
    
End Sub

Private Sub Form_Resize()
    
    On Error Resume Next
    
    If tvwWellSecurity.Visible Then
        tdgMain.Width = ScaleWidth - tvwWellSecurity.Width - 2 * 120 - CONTROL_DISTANCE
    Else
        tdgMain.Width = ScaleWidth - 2 * 120
    End If
    
    tdgMain.Height = ScaleHeight - tdgMain.Top - 765
    tvwWellSecurity.Height = ScaleHeight - tvwWellSecurity.Top - 765 - picFutureWells.Height - CONTROL_DISTANCE
    picFutureWells.Top = tvwWellSecurity.Top + tvwWellSecurity.Height + CONTROL_DISTANCE
    
    cmdToggleWells.Top = tdgMain.Top + tdgMain.Height + 300
    cmdAdd.Top = cmdToggleWells.Top
    cmdEdit.Top = cmdToggleWells.Top
    cmdDelete.Top = cmdToggleWells.Top
    cmdReport.Top = cmdToggleWells.Top
    cmdOK.Top = cmdToggleWells.Top
    cmdCancel.Top = cmdToggleWells.Top
    cmdCancel.Left = ScaleWidth - 120 - cmdCancel.Width
    cmdOK.Left = cmdCancel.Left - cmdCancel.Width - 90
    
    lblInfo.Width = tdgMain.Width
    
End Sub

Private Sub tdgMain_Click()
        
    tdgMain.PostMsg MESSAGE_ID_CLICK
    
End Sub

Private Sub tdgMain_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    If col = 0 Then
        CellStyle.ForegroundPicture = LoadResPicture(103, vbResBitmap)
        CellStyle.ForegroundPicturePosition = dbgFPLeftOfText
'    ElseIf col = 2 Or col = 3 Then
'        If CellStyle.Value = 3 Then
'            CellStyle.Locked = True
'        Else
'            CellStyle.Locked = False
'        End If
    End If
    
End Sub

Private Sub SaveLastUpdatedObjectAndRefreshDataGrid()
    
    If IsPendingChanges() Then
        SavePendingChanges
        ResetLastUpdatedObjects
        PopulateUserDataGrid
    End If
    
End Sub

'Abstract   : Persist last changes to any row in datagrid to database.
Private Sub SavePendingChanges()
    
    objSecurityManager.SaveUserPermissions objLastUpdatedUser
    
End Sub

'Abstract   : Check whether there is any pending changes to be saved to database.s
Private Function IsPendingChanges() As Boolean
    
    On Error GoTo ErrorHandler
    
    IsPendingChanges = (Not objLastUpdatedUser Is Nothing) '//And (lngLastUpdatedRow <> -1) And (lngLastUpdatedRow <> CLng(tdgMain.Bookmark))
    
    Exit Function
    
ErrorHandler:
    
    
End Function

'Abstract   : Set last updated objects pointer to Null.
Private Sub ResetLastUpdatedObjects()

    Set objLastUpdatedUser = Nothing
    Set colLastUpdatedPermissions = Nothing
    strLastUpdatedPermissionsKey = ""
    lngLastUpdatedRow = -1
    cmdCancel.Enabled = False
    
End Sub

Private Sub tdgMain_PostEvent(ByVal MsgId As Integer)
     
    On Error GoTo ErrorHandler
    
    If MsgId = MESSAGE_ID_CLICK Then
    
        blnNoNeedToSaveOnRowChanges = False
        
        'Debug.Print "Grid clicked at Row " & CStr(tdgMain.Bookmark) & " Column " & CStr(tdgMain.col)
        If tdgMain.col = COLUMN_READ_ACCESS Or tdgMain.col = COLUMN_WRITE_ACCESS Then
            
            'if there is no well selected, do nothing
            Dim objWells As Collection
            Set objWells = GetWellSelection()
            If objWells.Count = 0 Then
                Exit Sub
            End If
            
            Dim lngCol As Long
            lngCol = tdgMain.col
                        
            'get selected user
            Dim objUser As clsLogin
            Set objUser = GetSelectedUser()
            
            If tdgMain.col = COLUMN_READ_ACCESS And Not objUser.CanRead Then
                Exit Sub
            End If
                
            If tdgMain.col = COLUMN_WRITE_ACCESS And Not objUser.CanWrite Then
                Exit Sub
            End If
            
            Dim enmStatus As AggregateAccessStatus, enmNextStatus As AggregateAccessStatus
            Dim objArray As XArrayDB, strKey As String
            Set objArray = tdgMain.Array
            
            Dim lngRow As Long
            lngRow = tdgMain.Bookmark

            strKey = objArray.Value(lngRow, COLUMN_PERMISSIONS_KEY)
            enmStatus = objArray.Value(lngRow, lngCol)
            enmNextStatus = UIHelper.GetNextCheckBoxStatus(enmStatus)
            objArray.Value(lngRow, lngCol) = enmNextStatus

            'update object here
            Dim blnNewStatus As Boolean
            blnNewStatus = CBool(enmNextStatus)
            
            If IsPendingChanges() Then
                If strLastUpdatedPermissionsKey <> "" Then
                   'If objLastUpdatedUser.UserID <> objUser.UserID Or strLastUpdatedPermissionsKey <> strKey Then
                   If lngLastUpdatedRow <> lngRow And lngLastUpdatedRow <> -1 Then
'                        SavePendingChanges
'                        ResetLastUpdatedObjects
'                        '//PopulateUserDataGrid
                        SaveLastUpdatedObjectAndRefreshDataGrid
                        blnNoNeedToSaveOnRowChanges = True
                        Set objArray = tdgMain.Array
                        
                        'Check whether key has been changes because of collapsing rows after refresh, if so just cancel last updated row
                        Dim strKeyAfterRefresh As String, objUserAfterRefresh As clsLogin
                        strKeyAfterRefresh = objArray.Value(lngRow, COLUMN_PERMISSIONS_KEY)
                        Set objUserAfterRefresh = GetSelectedUser()
                        If strKeyAfterRefresh <> strKey Or objUserAfterRefresh.UserID <> objUser.UserID Then
                            ResetLastUpdatedObjects
                            Exit Sub
                        End If
                    End If
                End If
            End If
            
            blnNoNeedToSaveOnRowChanges = True
            strLastUpdatedPermissionsKey = strKey ' GetSelectedPermissionsKey()
            Dim colGroupedPermissions As Collection
            Set colLastUpdatedPermissions = GetSelectedPermissionsByKey(objUser, strKey)
            cmdCancel.Enabled = True
            Set colGroupedPermissions = colLastUpdatedPermissions
            
            'Update permissions and refresh datagrid check boxes
            If lngCol = COLUMN_READ_ACCESS Then
                Utility.SetAggregateReadAccess colGroupedPermissions, blnNewStatus
                objArray.Value(lngRow, COLUMN_READ_ACCESS) = Utility.GetAggregateReadAccess(colGroupedPermissions)
                If objUser.CanWrite Then
                    objArray.Value(lngRow, COLUMN_WRITE_ACCESS) = Utility.GetAggregateWriteAccess(colGroupedPermissions)
                End If
            ElseIf lngCol = COLUMN_WRITE_ACCESS Then
                Utility.SetAggregateWriteAccess colGroupedPermissions, blnNewStatus
                objArray.Value(lngRow, COLUMN_READ_ACCESS) = Utility.GetAggregateReadAccess(colGroupedPermissions)
                objArray.Value(lngRow, COLUMN_WRITE_ACCESS) = Utility.GetAggregateWriteAccess(colGroupedPermissions)
            End If
            
            Set objLastUpdatedUser = objUser
            cmdCancel.Enabled = True
            strLastUpdatedPermissionsKey = strKey
            RefreshDataGrid objArray
            lngLastUpdatedRow = tdgMain.Bookmark
            
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

'TODO: Don't restore bookmark if user switch from grouping mode to plain mode
Private Sub RefreshDataGrid(ByRef Data As XArrayDB)
    
    Dim varOldBookmark As Variant, varFirstRow As Variant
    blnIsDataGridRefreshing = True
    varOldBookmark = tdgMain.Bookmark
    varFirstRow = tdgMain.FirstRow
    tdgMain.Array = Data
    tdgMain.ReBind
    tdgMain.FirstRow = varFirstRow
    tdgMain.Bookmark = varOldBookmark
    blnIsDataGridRefreshing = False
    
End Sub

Private Sub tdgMain_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    
    On Error GoTo ErrorHandler
    'Debug.Print "Last Row: " & CStr(LastRow) & " Last Col: " & CStr(LastCol) & ", Current Row: " & CStr(tdgMain.Bookmark)
   
    If LastRow <> tdgMain.Bookmark And Not blnIsDataGridRefreshing Then  'row col change

        If IsPendingChanges And Not blnNoNeedToSaveOnRowChanges Then
'            Dim strCurrentKey As String
'            strCurrentKey = GetSelectedPermissionsKey()
'            Debug.Print "Current key: " + strCurrentKey + " Last Updated: " + strLastUpdatedPermissionsKey
'            If strCurrentKey <> strLastUpdatedPermissionsKey Then
                
            'Dim objCurrentUser As clsLogin
            'Set objCurrentUser = GetSelectedUser()
            'If objLastUpdatedUser.UserID <> objCurrentUser.UserID Then
                SaveLastUpdatedObjectAndRefreshDataGrid
            'End If
'            End If
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    ResetLastUpdatedObjects
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub tvwWellSecurity_Collapse(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   
   ChangeSelectedNode Node
End Sub

Private Sub ChangeSelectedNode(newnode As Node)
   newnode.Selected = True
   If newnode.Tag = "root" Or newnode.Tag = "P" Then
      If newnode.Image = "PClosed" Then
         newnode.Image = "POpen"
      Else
         newnode.Image = "PClosed"
      End If
   End If
   
End Sub

Private Sub tvwWellSecurity_Expand(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   ChangeSelectedNode Node
End Sub

Private Sub tvwWellSecurity_GotFocus()
    
    SaveLastUpdatedObjectAndRefreshDataGrid
    
End Sub

Private Sub tvwWellSecurity_NodeCheck(ByVal Node As MSComctlLib.Node)
    
    On Error GoTo ErrorHandler
    
    Dim lbln_SetCheckedbox As Boolean
    Dim li_NodeCount As Integer
    Dim li_NodeIndex As Integer
    Dim li_CheckedCount As Integer
    Dim li_Count As Integer
    Dim lnod_X As Node
    
    If blnLoading Then
        Exit Sub
    End If
    
    MousePointer = vbHourglass
    ResetWellSelectionChangesCollection
    
   DataChanged = True
   Node.Selected = True
   Set lnod_X = Node
   
   Dim blnOldNodeStatus As Boolean
   
   If lnod_X.Tag = "root" Then
      li_NodeCount = tvwWellSecurity.Nodes.Count
      For li_Count = 1 To li_NodeCount
        blnOldNodeStatus = tvwWellSecurity.Nodes.Item(li_Count).Checked
         tvwWellSecurity.Nodes.Item(li_Count).Checked = lnod_X.Checked
         UpdateWellSelectionChanges tvwWellSecurity.Nodes.Item(li_Count), blnOldNodeStatus
      Next
      
      ' ## Indicate how many child nodes there are now
      If lnod_X.Checked = False Then
         mi_ProjectNodeCount = 0
      Else
         mi_ProjectNodeCount = tvwWellSecurity.Nodes(1).Children
      End If
      
   ElseIf lnod_X.Tag = "P" Then
      li_NodeIndex = tvwWellSecurity.SelectedItem.Index
      li_NodeCount = tvwWellSecurity.SelectedItem.Children
      
      For li_Count = (li_NodeIndex + 1) To (li_NodeIndex + li_NodeCount)
        blnOldNodeStatus = tvwWellSecurity.Nodes.Item(li_Count).Checked
         tvwWellSecurity.Nodes.Item(li_Count).Checked = lnod_X.Checked
         UpdateWellSelectionChanges tvwWellSecurity.Nodes.Item(li_Count), blnOldNodeStatus
      Next
      'Project Node
      If lnod_X.Checked = False Then
         mi_ProjectNodeCount = mi_ProjectNodeCount - 1
      Else
         mi_ProjectNodeCount = mi_ProjectNodeCount + 1
      End If
   Else
    
    'for single node, old status should be negate of current status
    blnOldNodeStatus = Not Node.Checked
        UpdateWellSelectionChanges Node, blnOldNodeStatus
        
      'if all child/well node is checked set Project node to checked
      li_NodeIndex = tvwWellSecurity.SelectedItem.Parent.Index
      li_NodeCount = tvwWellSecurity.SelectedItem.Parent.Children
      li_CheckedCount = 0
      For li_Count = (li_NodeIndex + 1) To (li_NodeIndex + li_NodeCount)
         If tvwWellSecurity.Nodes.Item(li_Count).Checked = True Then
            li_CheckedCount = li_CheckedCount + 1
         End If
         If (li_CheckedCount = li_NodeCount) Then
            tvwWellSecurity.Nodes.Item(li_NodeIndex).Checked = True
            mi_ProjectNodeCount = mi_ProjectNodeCount + 1
         Else
           'Project Node
            If tvwWellSecurity.Nodes.Item(li_NodeIndex).Checked = True Then
               mi_ProjectNodeCount = mi_ProjectNodeCount - 1
            End If
            tvwWellSecurity.Nodes.Item(li_NodeIndex).Checked = False
         End If
      Next
      
   End If
   
   'Debug.Print "Project Node Count:" & mi_ProjectNodeCount
   If mi_ProjectNodeCount = tvwWellSecurity.Nodes(1).Children Then
      tvwWellSecurity.Nodes(1).Checked = True
   Else
      tvwWellSecurity.Nodes(1).Checked = False
   End If
   
    'UpdateWellPermissions
    UpdateWellPermissionsForAllUser
    

    PopulateUserDataGrid
    
    MousePointer = vbDefault
    Debug.Print "Node checked"
    Exit Sub
    
ErrorHandler:

    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub UpdateWellPermissionsForAllUser()
    
    If colAddedWells.Count > 0 Then
        AddWellPermissionsForAllUser
    ElseIf colRemovedWells.Count > 0 Then
        RemoveWellPermissionsForAllUser
    End If
    Dim colSelectedWells As Collection
    Set colSelectedWells = GetWellSelection()
    UpdateLabelInfo colSelectedWells
    
End Sub
    
Private Sub AddWellPermissionsForAllUser()
    
    objSecurityManager.PopulateWellAccess colUsers, colAddedWells
'    Dim objUser As clsLogin, varWellID As Variant
'    For Each objUser In colUsers
'        For Each varWellID In colAddedWells
'            objUser.AddWellPermission CStr(varWellID)
'        Next varWellID
'    Next objUser
    
End Sub

Private Sub RemoveWellPermissionsForAllUser()
    
    Dim objUser As clsLogin, varWellID As Variant
    For Each objUser In colUsers
        For Each varWellID In colRemovedWells
            objUser.RemoveWellPermission CStr(varWellID)
        Next varWellID
    Next objUser
    
End Sub
    
Private Sub UpdateWellPermissions()
   
   'get selected wells
   Debug.Print "Get well collection: " + CStr(Now)
   Dim colWells As Collection
   Set colWells = GetWellSelection()
   Debug.Print "Populate well access: " + CStr(Now)
   objSecurityManager.PopulateWellAccess colUsers, colWells
   Debug.Print Now
   UpdateLabelInfo colWells
   
End Sub

Private Sub UpdateWellSelectionChanges(ByRef Node As Node, ByVal OldStatus As Boolean)
    
    If Node.Tag = "W" Then  'only care about Well
        If Node.Checked <> OldStatus Then
            If Node.Checked Then
                colAddedWells.Add Node.Key
            Else
                colRemovedWells.Add Node.Key
            End If
        End If
    End If
    
End Sub

Private Sub ResetWellSelectionChangesCollection()
    
    Set colAddedWells = New Collection
    Set colRemovedWells = New Collection
    
End Sub

Private Function GetWellSelection() As Collection
    
    Dim colWells As Collection
    Set colWells = UIHelper.GetSelectedWells(tvwWellSecurity)
    If chkFutureWells.Value = vbChecked Then
         colWells.Add ""
    End If
    Set GetWellSelection = colWells
    
End Function

Private Sub cmdToggleWells_Click()
    
    On Error GoTo ErrorHandler
    Dim objUser As clsLogin
    Set objUser = GetSelectedUser()
    
    Dim objArr As XArrayDB
    Set objArr = tdgMain.Array
    
    Dim strKey As String
    strKey = objArr.Value(tdgMain.Bookmark, COLUMN_PERMISSIONS_KEY)
    
    Dim blnHighlited As Boolean
    blnHighlited = tdgMain.SelBookmarks.Count > 0
    
    If tvwWellSecurity.Visible Then
        Dim colWells As Collection
        Set colWells = GetWellSelection()
        HideWellSelector
        If colWells.Count <> lngWellCount Or chkFutureWells.Value = vbChecked Then
            MousePointer = vbHourglass
            RefreshPermissionsForAllUsers
            MousePointer = vbDefault
        End If
    Else
        ShowWellSelector
    End If
    
    SetSelectedUser objUser, strKey, blnHighlited
    UpdateShowHideButtonCaption
    
    'Ensure controls positioned properly
    Form_Resize
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub ShowWellSelector()

    '1. Get selected permissions
    '2. For each node in tree
    '2.1 If not in permission
    '2.1.1 Turn it off
    '2.1.2 Add to colRemoved
    '3. Refresh permissions
    
    If IsUserSelected() Then
    
        Dim objUser As clsLogin
        Set objUser = GetSelectedUser()
        Dim colPermissions As Collection
        Set colPermissions = GetSelectedPermissions(objUser)
        
        Dim i As Long, lngMax As Long
        lngMax = tvwWellSecurity.Nodes.Count
        
        ResetWellSelectionChangesCollection
        
        'TODO: this is time consuming!!!
        Dim objNode As Node, objPermission As clsModuleAccessCol, lngParentIndex As Long
        Dim blnSelected As Boolean, objParent As Node
        For i = 1 To lngMax
            Set objNode = tvwWellSecurity.Nodes(i)
            If objNode.Tag = "W" Then
                blnSelected = False
                For Each objPermission In colPermissions
                    If objNode.Key = objPermission.WellId Then
                        blnSelected = True
                        Exit For
                    End If
                Next objPermission
                If Not blnSelected Then
                    objNode.Checked = False
                    colRemovedWells.Add objNode.Key
                    
                    'Also uncheck project node and root node
                    objNode.Parent.Checked = False
                    objNode.Parent.Parent.Checked = False
                End If
            End If
        Next i
        
        UpdateWellPermissionsForAllUser
        PopulateUserDataGrid
        
        'If future well row selected
        If colPermissions.Count = 1 Then
            If colPermissions(1).WellId = "" Then
                chkFutureWells.Value = vbChecked
                UpdateWellPermissionsForAllUser
                PopulateUserDataGrid
            Else
                chkFutureWells.Value = vbUnchecked
            End If
        Else
            chkFutureWells.Value = vbUnchecked
        End If
        
    End If
    
    'show well selector
    Dim lngDiff As Long
    lngDiff = picFutureWells.Width + CONTROL_DISTANCE
    
    tvwWellSecurity.Visible = True
    picFutureWells.Visible = True
    Width = Width + lngDiff
    tdgMain.Left = picFutureWells.Left + lngDiff
    cmdApply.Left = cmdApply.Left + lngDiff
    cmdOK.Left = cmdOK.Left + lngDiff
    cmdCancel.Left = cmdCancel.Left + lngDiff
    lblInfo.Left = tdgMain.Left
    chkDoGrouping.Left = lblInfo.Left
    
End Sub

Private Sub HideWellSelector()
        
    UIHelper.CheckAllNodes tvwWellSecurity
    chkFutureWells.Value = vbChecked
    
    Dim lngDiff As Long
    lngDiff = picFutureWells.Width + CONTROL_DISTANCE
    
    tvwWellSecurity.Visible = False
    picFutureWells.Visible = False
    Width = Width - lngDiff
    tdgMain.Left = picFutureWells.Left
    cmdApply.Left = cmdApply.Left - lngDiff
    cmdOK.Left = cmdOK.Left - lngDiff
    cmdCancel.Left = cmdCancel.Left - lngDiff
    lblInfo.Left = tdgMain.Left
    chkDoGrouping.Left = lblInfo.Left
    
End Sub

Private Sub UpdateShowHideButtonCaption()
    
    cmdToggleWells.Caption = IIf(tvwWellSecurity.Visible, "All Wells >>", "<< Selected Wells")
    cmdToggleWells.ToolTipText = IIf(tvwWellSecurity.Visible, "Click this button to hide the well selector", "Click this button to show the well selector")

End Sub

Private Sub Save()
    
    Dim objUser As clsLogin
    For Each objUser In colUsers
        objSecurityManager.SaveUserPermissions objUser
    Next objUser
    
End Sub

Private Function IsAnyWellSelected() As Boolean
    
    Dim objWells As Collection
    Set objWells = UIHelper.GetSelectedWells(tvwWellSecurity)
    
    If objWells.Count > 0 Then
        IsAnyWellSelected = True
        Exit Function
    End If
    
    If chkFutureWells.Value = vbChecked Then
        IsAnyWellSelected = True
        Exit Function
    End If
    
    IsAnyWellSelected = False
    
End Function

'Abstract   : Get currently active user (highlited row).
Private Function GetSelectedUser() As clsLogin
    
    Dim strUserName As String
    strUserName = GetSelectedUserName()
    Set GetSelectedUser = colUsers.GetUserByName(strUserName)
    
End Function

Private Function GetSelectedUserName() As String

    Dim objArray As XArrayDB
    Set objArray = tdgMain.Array
    GetSelectedUserName = objArray.Value(tdgMain.Bookmark, COLUMN_USER_KEY)
    
End Function

Private Function IsUserSelected() As Boolean
    
    IsUserSelected = (tdgMain.SelBookmarks.Count = 1)
    
End Function

Private Function GetSelectedPermissions(ByRef User As clsLogin) As Collection
        
    Set GetSelectedPermissions = New Collection
    
    If chkDoGrouping.Value = vbChecked Then
        Dim colAllGroupedPermissions As Collection
        Set colAllGroupedPermissions = User.GetGroupedWellModuleSecurity(False)
        If colAllGroupedPermissions.Count > 0 Then
            Dim strPermissionKey As String
            strPermissionKey = GetSelectedPermissionsKey()
            Set GetSelectedPermissions = colAllGroupedPermissions(strPermissionKey)
        End If
    Else
        Dim colPermissions As clsModuleAccessCol
        strPermissionKey = GetSelectedPermissionsKey()
        Set colPermissions = User.GetWellModuleAccess(strPermissionKey)
        If Not colPermissions Is Nothing Then
            GetSelectedPermissions.Add colPermissions
        End If
    End If
    
End Function

Private Function GetSelectedPermissionsByKey(ByRef User As clsLogin, ByRef Key As String) As Collection
    
    Set GetSelectedPermissionsByKey = New Collection
    
    If chkDoGrouping.Value = vbChecked Then
        Dim colAllGroupedPermissions As Collection
        Set colAllGroupedPermissions = User.GetGroupedWellModuleSecurity(False)
        If colAllGroupedPermissions.Count > 0 Then
            Set GetSelectedPermissionsByKey = colAllGroupedPermissions(Key)
        End If
    Else
        Dim objPermissions As clsModuleAccessCol
        Set objPermissions = User.GetWellModuleAccess(Key)
        If Not objPermissions Is Nothing Then
            GetSelectedPermissionsByKey.Add objPermissions
        End If
    End If
    
End Function

Private Function GetSelectedPermissionsKey() As String
    
    Dim objArray As XArrayDB
    Set objArray = tdgMain.Array
    GetSelectedPermissionsKey = objArray.Value(tdgMain.Bookmark, COLUMN_PERMISSIONS_KEY)
    
End Function

Private Sub RefreshPermissionsForAllUsers()
    
    Set colUsers = objSecurityManager.GetAllUsers()
    UpdateWellPermissions
    PopulateUserDataGrid
    
End Sub

Private Sub UpdateLabelInfo(ByRef Wells As Collection)
    
    Dim lngSelectedWellCount As Long
    lngSelectedWellCount = Wells.Count
    
    If lngSelectedWellCount = 0 Then
        lblInfo.Caption = " There is no well selected."
        Exit Sub
    End If
    
    If chkFutureWells.Value = vbChecked Then
        lngSelectedWellCount = lngSelectedWellCount - 1
    End If
    
    lblInfo.Caption = "" ' " These permissions will be applied to" '+ CStr(lngSelectedWellCount) + " well(s)"
    
    If lngSelectedWellCount = lngWellCount Then
        lblInfo.Caption = lblInfo.Caption + " All wells"
    ElseIf lngSelectedWellCount = 1 Then
        lblInfo.Caption = lblInfo.Caption + " " + tvwWellSecurity.Nodes.Item(Wells.Item(1)).Text
    ElseIf lngSelectedWellCount > 0 Then
        lblInfo.Caption = lblInfo.Caption + " " + CStr(lngSelectedWellCount) + " wells"
    End If
    
    If chkFutureWells.Value = vbChecked Then
        If lngSelectedWellCount > 0 Then
            lblInfo.Caption = lblInfo.Caption + " and future wells"
        Else
            lblInfo.Caption = lblInfo.Caption + " Future wells only"
        End If
    End If
    lblInfo.Caption = lblInfo.Caption  '+ "."
    Caption = lblInfo.Caption
    
End Sub

Private Function MakeWellInfoString(ByRef Permissions As Collection) As String
    
    On Error GoTo ErrorHandler
    
    If Permissions Is Nothing Then
        Exit Function
    End If
    
    Dim lngSelectedWellCount As Long
    lngSelectedWellCount = Permissions.Count
    
    If lngSelectedWellCount = 0 Then
        Exit Function
    End If
    
    MakeWellInfoString = " These permissions will be applied to"
    
    If lngSelectedWellCount = 1 Then
        Dim objPermission As clsModuleAccessCol
        Set objPermission = Permissions.Item(1)
        If objPermission.WellId = "" Then
            MakeWellInfoString = MakeWellInfoString + " " + "future wells."
        Else
            MakeWellInfoString = MakeWellInfoString + " " + tvwWellSecurity.Nodes.Item(objPermission.WellId).Text + "."
        End If
    Else
        MakeWellInfoString = MakeWellInfoString + " " + CStr(lngSelectedWellCount) + " wells."
    End If
    
    Exit Function
    
ErrorHandler:
    
    MakeWellInfoString = ""
    
End Function

Private Sub DeleteUserFromDataGrid(ByRef User As clsLogin)
    
    Dim objArray As XArrayDB
    Set objArray = tdgMain.Array
    
    Dim lngMax As Long
    lngMax = objArray.upperbound(1)
    
    Dim i As Long
    For i = lngMax To 0 Step -1
        If Trim$(UCase$(objArray.Value(i, COLUMN_USER_KEY))) = Trim$(UCase$(User.User)) Then
            objArray.DeleteRows i
        End If
    Next i
    
    tdgMain.Array = objArray
    tdgMain.ReBind
    
End Sub
