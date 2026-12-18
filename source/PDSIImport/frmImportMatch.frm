VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmImportMatch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Wizard"
   ClientHeight    =   5610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8490
   Icon            =   "frmImportMatch.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAutoMatch 
      Caption         =   "Auto Match"
      Height          =   345
      Left            =   7290
      TabIndex        =   8
      Top             =   2820
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   3450
      TabIndex        =   5
      Top             =   5190
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   1050
      TabIndex        =   4
      Top             =   5190
      Width           =   1125
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   2160
      TabIndex        =   3
      Top             =   5190
      Width           =   1125
   End
   Begin VB.PictureBox picInfo 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   885
      Left            =   0
      ScaleHeight     =   885
      ScaleWidth      =   8490
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data Matching"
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
         Left            =   360
         TabIndex        =   2
         Top             =   180
         Width           =   1260
      End
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Match the required Import Column (from the import data file) to process the R-WEB column."
         Height          =   195
         Left            =   690
         TabIndex        =   1
         Top             =   420
         Width           =   6390
      End
   End
   Begin TrueOleDBGrid80.TDBDropDown tdbddLASCurve 
      Height          =   2715
      Left            =   0
      TabIndex        =   6
      Top             =   1290
      Width           =   3945
      _ExtentX        =   6959
      _ExtentY        =   4789
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ColumnNo"
      Columns(0).DataField=   "FTAuto"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Column Name"
      Columns(1).DataField=   "Formation_Name"
      Columns(1).DataWidth=   255
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Unit"
      Columns(2).DataField=   "UserSetId"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "API"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   582
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=131584"
      Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=3757"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=3678"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=139776"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=131584"
      Splits(0)._ColumnProps(20)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(21)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(22)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(24)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._ColStyle=131584"
      Splits(0)._ColumnProps(26)=   "Column(3).Visible=0"
      Splits(0)._ColumnProps(27)=   "Column(3).Order=4"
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
      DataField       =   ""
      IntegralHeight  =   0   'False
      FetchRowStyle   =   0   'False
      AlternatingRowStyle=   0   'False
      DataMember      =   ""
      ColumnFooters   =   0   'False
      FootLines       =   1
      DeadAreaBackColor=   -2147483633
      ValueTranslate  =   0   'False
      RowDividerColor =   15790320
      RowSubDividerColor=   15790320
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
      _StyleDefs(16)  =   "RecordSelectorStyle:id=105,.parent=2,.namedParent=107"
      _StyleDefs(17)  =   "FilterBarStyle:id=108,.parent=1,.namedParent=110"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=106,.parent=105"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=109,.parent=108"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=80,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=77,.parent=12,.alignment=2"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=78,.parent=13,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=79,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=52,.parent=11,.alignment=0,.locked=-1"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=49,.parent=12,.alignment=2"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=50,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=51,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=100,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=97,.parent=12,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=98,.parent=13,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=99,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=104,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=101,.parent=12,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=102,.parent=13,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=103,.parent=15"
      _StyleDefs(46)  =   "Named:id=29:Normal"
      _StyleDefs(47)  =   ":id=29,.parent=0,.alignment=2,.locked=0"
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
      _StyleDefs(63)  =   "Named:id=107:RecordSelector"
      _StyleDefs(64)  =   ":id=107,.parent=30"
      _StyleDefs(65)  =   "Named:id=110:FilterBar"
      _StyleDefs(66)  =   ":id=110,.parent=29"
   End
   Begin TrueOleDBGrid80.TDBGrid dbgLASImport 
      Height          =   3765
      Left            =   90
      TabIndex        =   7
      Top             =   1020
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   6641
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ColumnName"
      Columns(0).DataField=   "Shot Number"
      Columns(0).DataWidth=   23
      Columns(0).NumberFormat=   "General Number"
      Columns(0).ConvertEmptyCell=   1
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "R-WEB Column Name"
      Columns(1).DataField=   "SWC Depth"
      Columns(1).DataWidth=   23
      Columns(1).ConvertEmptyCell=   1
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   17
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Import Column"
      Columns(2).DataField=   ""
      Columns(2).DataWidth=   255
      Columns(2).DropDown=   "tdbddLASCurve"
      Columns(2).DropDown.vt=   8
      Columns(2).ConvertEmptyCell=   1
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Import Unit"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   4
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Unit Match"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   5
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   2
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   582
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).ScrollBars=   2
      Splits(0).AllowRowSelect=   0   'False
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=5"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1826"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1746"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=139776"
      Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(0)._AlignLeft=0"
      Splits(0)._ColumnProps(9)=   "Column(0).ButtonHeader=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=3810"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=3731"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=139776"
      Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(16)=   "Column(1)._AlignLeft=0"
      Splits(0)._ColumnProps(17)=   "Column(1).ButtonHeader=1"
      Splits(0)._ColumnProps(18)=   "Column(2).Width=4075"
      Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=3995"
      Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=131584"
      Splits(0)._ColumnProps(23)=   "Column(2).Button=1"
      Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=2752"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=2672"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=139777"
      Splits(0)._ColumnProps(30)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(31)=   "Column(4).Width=1032"
      Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=953"
      Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=131585"
      Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   -2147483633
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
      _StyleDefs(20)  =   "RecordSelectorStyle:id=153,.parent=2,.namedParent=155"
      _StyleDefs(21)  =   "FilterBarStyle:id=156,.parent=1,.namedParent=158"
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
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=154,.parent=153"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=157,.parent=156"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=64,.parent=11,.alignment=0,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=61,.parent=12,.alignment=2"
      _StyleDefs(38)  =   ":id=61,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=62,.parent=13,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=63,.parent=15"
      _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=72,.parent=11,.alignment=0,.locked=-1"
      _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=69,.parent=12,.alignment=2"
      _StyleDefs(43)  =   ":id=69,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=70,.parent=13,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=71,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=132,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=129,.parent=12,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=130,.parent=13,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=131,.parent=15"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=148,.parent=11,.alignment=2,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=145,.parent=12,.alignment=2"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=146,.parent=13,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=147,.parent=15"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=152,.parent=11"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=149,.parent=12"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=150,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=151,.parent=15"
      _StyleDefs(58)  =   "Named:id=29:Normal"
      _StyleDefs(59)  =   ":id=29,.parent=0,.alignment=2"
      _StyleDefs(60)  =   "Named:id=30:Heading"
      _StyleDefs(61)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(62)  =   ":id=30,.wraptext=-1"
      _StyleDefs(63)  =   "Named:id=31:Footing"
      _StyleDefs(64)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(65)  =   "Named:id=32:Selected"
      _StyleDefs(66)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(67)  =   "Named:id=33:Caption"
      _StyleDefs(68)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(69)  =   "Named:id=34:HighlightRow"
      _StyleDefs(70)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(71)  =   "Named:id=35:EvenRow"
      _StyleDefs(72)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(73)  =   "Named:id=36:OddRow"
      _StyleDefs(74)  =   ":id=36,.parent=29"
      _StyleDefs(75)  =   "Named:id=155:RecordSelector"
      _StyleDefs(76)  =   ":id=155,.parent=30"
      _StyleDefs(77)  =   "Named:id=158:FilterBar"
      _StyleDefs(78)  =   ":id=158,.parent=29"
   End
End
Attribute VB_Name = "frmImportMatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIImport.StdFunctions



'Dim sArrColumns() As String
'Dim sArrUnits() As String

Private xLASImport As XArrayDB
Private xLAS As XArrayDB
Dim szTableUOM As String

Private Const DO_NOT_IMPORT = ""

Private Sub cmdAutoMatch_Click()
Dim lVar As Long
Dim lValues As Long
Dim lValue As Long
Dim szToComp As String

   On Error GoTo err_handler
StdFuncs.TraceMsg "----cmdAutoMAtch_Click() start"
   
   Screen.MousePointer = vbHourglass
   
   For lVar = 0 To xLASImport.UpperBound(1)
      For lValues = 0 To dbgLASImport.Columns(2).ValueItems.Count - 1
         If StrComp(dbgLASImport.Columns(0).CellValue(lVar), dbgLASImport.Columns(2).ValueItems(lValues).DisplayValue, vbTextCompare) = 0 Then
            dbgLASImport.Bookmark = lVar
            
            lValue = dbgLASImport.Columns(2).ValueItems(lValues).Value
            dbgLASImport.Columns(2).Value = dbgLASImport.Columns(2).ValueItems(lValues).Value
            
            'dbgLASImport.Columns(3).Value = xLAS(lValue - 1, 2)
            dbgLASImport.Columns(3).Value = xLAS(lValue, 2)
            szToComp = Trim$(dbgLASImport.Columns(3).Value)
            If Left$(szToComp, 1) = "(" And Right$(szToComp, 1) = ")" Then
               szToComp = Mid$(szToComp, 2, Len(szToComp) - 2)
               szToComp = Trim$(szToComp)
            End If

            If StrComp(szToComp, colUnits(lVar + 1), vbTextCompare) = 0 Then
               dbgLASImport.Columns(4).Value = -1
            Else
               dbgLASImport.Columns(4).Value = 0
            End If
            
            Exit For
         End If
      Next
   Next

StdFuncs.TraceMsg "----cmdAutoMAtch_Click() completed"

exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
StdFuncs.TraceMsg "----cmdAutoMAtch_Click() error"
   Resume exit_sub
End Sub

Private Sub cmdBack_Click()
StdFuncs.TraceMsg "--Data Matching <Back>"
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
StdFuncs.TraceMsg "--Data Matching <Cancel>"
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
Dim bImportDataSelected As Boolean
Dim lRow As Long
Dim lVar As Long
Dim sImportUnit As String
Dim sStoreUnit As String

'   StdFuncs.ExportOpenFile = (chkOpenFile.Value = vbChecked)
StdFuncs.TraceMsg "--Data Matching <Next>"
   
   'Check if items selected
   bImportDataSelected = False
   For lRow = 0 To xLASImport.UpperBound(1)
      'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
      If dbgLASImport.Columns(2).CellValue(lRow) <> "" Then
         bImportDataSelected = True
         Exit For
      End If
   Next
   
   If Not bImportDataSelected Then
      MsgBox "No information has been selected to import.", vbExclamation
      Exit Sub
   End If

   szTableUOM = "tblMLGasData"
   
   'Check for matched units
   For lVar = 0 To xLASImport.UpperBound(1)
      sImportUnit = "": sStoreUnit = ""
      'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)) <> "" Then
      If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
         If dbgLASImport.Columns(4).CellValue(lVar) <> -1 Then
            sImportUnit = dbgLASImport.Columns(3).CellValue(lVar)  'sArrUnits(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
            'If sColFieldNames(lVar + 1) <> "" Then
            If colFieldNames(lVar + 1) <> "" Then
               'sStoreUnit = g_CU.Label(szTableUOM, sColFieldNames(lVar + 1))
               'sStoreUnit = sColUnits(lVar + 1)
               sStoreUnit = colUnits(lVar + 1)
            End If
            If StrComp(sImportUnit, sStoreUnit, vbTextCompare) <> 0 Then
               If (sStoreUnit <> "" And sStoreUnit <> "unitless") Then
                  'MsgBox sColNames(lVar + 1) & " measure units mismatched.  If you feel the units are the same then check 'Unit Match'.", vbExclamation
                  MsgBox colNames(lVar + 1) & " measure units mismatched.  If you feel the units are the same then check 'Unit Match'.", vbExclamation
                  dbgLASImport.Row = lVar
                  dbgLASImport.SetFocus
                  Exit Sub
               End If
            End If
         End If
      End If
   Next
   
   'Get column mappings
   Set colMap = New Collection
   Set colSavedUNITMatch = New Collection
   For lVar = 0 To xLASImport.UpperBound(1)
      If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
         'colMap(lVar + 1) = Val(dbgLASImport.Columns(2).CellValue(lVar))
         colMap.Add Val(dbgLASImport.Columns(2).CellValue(lVar))
      Else
         'colMap(lVar + 1) = -1
         colMap.Add -1
      End If
      colSavedUNITMatch.Add dbgLASImport.Columns(4).CellValue(lVar)
   Next
   
   State = wzNext
   Unload Me
End Sub


Private Sub dbgLASImport_ComboSelect(ByVal ColIndex As Integer)
Dim lValue As Long
Dim szToComp As String

   On Error Resume Next
   lValue = dbgLASImport.Columns(ColIndex).Value '- 1
   On Error GoTo 0
   dbgLASImport.RefetchCol (ColIndex)
   
   If lValue <> 0 Then
'      dbgLASImport.Columns(3).Value = xLAS(lValue - 1, 2)
      dbgLASImport.Columns(3).Value = xLAS(lValue, 2)
      szToComp = Trim$(dbgLASImport.Columns(3).Value)
      If Left$(szToComp, 1) = "(" And Right$(szToComp, 1) = ")" Then
         szToComp = Mid$(szToComp, 2, Len(szToComp) - 2)
         szToComp = Trim$(szToComp)
      End If
      If StrComp(szToComp, colUnits(dbgLASImport.Row + 1), vbTextCompare) = 0 Then
         dbgLASImport.Columns(4).Value = -1
      Else
         dbgLASImport.Columns(4).Value = 0
      End If
   Else
      dbgLASImport.Columns(3).Value = ""
      dbgLASImport.Columns(4).Value = 0
   End If
   
End Sub

Private Sub Form_Load()
Dim lVar As Long
Dim lArrCnt As Long
Dim nElements As Long
Dim cItem As TrueOleDBGrid80.ValueItem
Dim bTryMatch As Boolean

'Dim lLoop As Long

'Width=7440
'Height=5910

Dim lErr As Long
Dim sErr As String
   
   On Error GoTo err_handler
StdFuncs.TraceMsg "--Data Matching form loading"

   Me.AutoRedraw = True
   
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth, picInfo.Top + picInfo.Height + Screen.TwipsPerPixelY), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth - Screen.TwipsPerPixelX, picInfo.Top + picInfo.Height), vb3DShadow
   
   cmdCancel.Top = Me.ScaleHeight - cmdCancel.Height - (Screen.TwipsPerPixelY * 10)
   cmdCancel.Left = Me.ScaleWidth - cmdCancel.Width - (Screen.TwipsPerPixelX * 10)
   
   cmdNext.Left = cmdCancel.Left - cmdNext.Width - (Screen.TwipsPerPixelX * 10)
   cmdNext.Top = cmdCancel.Top
   
   cmdBack.Left = cmdNext.Left - cmdBack.Width
   cmdBack.Top = cmdCancel.Top
  
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 13))-(Me.ScaleWidth, cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 14))-(Me.ScaleWidth - (Screen.TwipsPerPixelX * 1), cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DShadow
   
   State = wzCancel
   
   dbgLASImport.MarqueeStyle = dbgHighlightRow


   lArrCnt = colNames.Count 'UBound(sColNames)
   Set xLASImport = New XArrayDB
   xLASImport.ReDim 0, lArrCnt - 1, 0, 4

   On Error Resume Next
   For lVar = 0 To lArrCnt - 1
      xLASImport.Value(lVar, 0) = colNames(lVar + 1)
      xLASImport.Value(lVar, 1) = colDesc(lVar + 1)
      'If colMap(lVar + 1) <> -1 Then
      '   xLASImport.Value(lVar, 2) = colMap(lVar + 1)
      '   xLASImport.Value(lVar, 3) = colCurveUNIT(Val(colMap(lVar + 1)))
      '   xLASImport.Value(lVar, 4) = 1
      'Else
         xLASImport.Value(lVar, 4) = 0
      'End If
   Next lVar
   
   'Auto match from settings
   bTryMatch = True
   
   If colCurveMNEM.Count <> colSavedMNEM.Count Then
      bTryMatch = False
   End If
   
   If bTryMatch Then
      If colCurveUNIT.Count <> colSavedUNIT.Count Then
         bTryMatch = False
      End If
   End If
   
   If bTryMatch Then
      For lVar = 1 To colSavedMNEM.Count
         If StrComp(colSavedMNEM(lVar), colCurveMNEM(lVar), vbTextCompare) <> 0 Then
            bTryMatch = False
            Exit For
         End If
      Next
   End If
   
   If bTryMatch Then
      For lVar = 1 To colSavedUNIT.Count
         If StrComp(colSavedUNIT(lVar), colCurveUNIT(lVar), vbTextCompare) <> 0 Then
            bTryMatch = False
            Exit For
         End If
      Next
   End If
   
   If bTryMatch Then
      On Error Resume Next
      For lVar = 0 To lArrCnt - 1
         If colMap(lVar + 1) <> -1 Then
            xLASImport.Value(lVar, 2) = colMap(lVar + 1)
            xLASImport.Value(lVar, 3) = colCurveUNIT(Val(colMap(lVar + 1)))
            xLASImport.Value(lVar, 4) = colSavedUNITMatch(lVar + 1)
         'Else
         '   xLASImport.Value(lVar, 4) = 0
         End If
      Next lVar
   End If
   
   dbgLASImport.AnchorRightColumn = False
   dbgLASImport.Splits(0).AnchorRightColumn = False
   
   dbgLASImport.Array = xLASImport
   dbgLASImport.ReBind

   
   'nElements = UBound(sArrColumns)
   nElements = colCurveMNEM.Count
   If nElements > 0 Then
   
      Set xLAS = New XArrayDB
      
'      xLAS.ReDim 0, nElements - 1, 0, 2 '4
'      For lVar = 1 To nElements
'         xLAS.Value(lVar - 1, 0) = lVar
'         xLAS.Value(lVar - 1, 1) = colCurveMNEM(lVar) 'sArrColumns(lVar)   ' CurveMNEM(iLoop)
'
''         On Error Resume Next
'         xLAS.Value(lVar - 1, 2) = colCurveUNIT(lVar) 'sArrUnits(lVar) 'CurveUNIT(iLoop)
''         On Error GoTo err_handler
'
'         'xLAS.Value(iLoop - 1, 3) = CurveAPI(iLoop)
'         'xLAS.Value(iLoop - 1, 4) = CurveDesc(iLoop)
'      Next
      
      ' Add a record at first row
      xLAS.ReDim 0, nElements, 0, 2
      xLAS.Value(0, 0) = ""
      xLAS.Value(0, 1) = DO_NOT_IMPORT
      xLAS.Value(0, 2) = ""
            
      For lVar = 1 To nElements
         xLAS.Value(lVar, 0) = lVar
         xLAS.Value(lVar, 1) = colCurveMNEM(lVar) 'sArrColumns(lVar)   ' CurveMNEM(iLoop)
         xLAS.Value(lVar, 2) = Trim(colCurveUNIT(lVar)) 'sArrUnits(lVar) 'CurveUNIT(iLoop)  '//ARS-20110824 - add trim
      Next
      
      
      'dbgLASCurve.Array = xLAS
      'dbgLASCurve.Rebind
      
      tdbddLASCurve.Array = xLAS
      tdbddLASCurve.ReBind
      
      dbgLASImport.Columns(2).DropDownList = True
      dbgLASImport.Columns(2).Button = True
      
      dbgLASImport.Columns(2).ValueItems.Clear
      dbgLASImport.Columns(2).ValueItems.Translate = True
      dbgLASImport.Columns(2).ValueItems.Presentation = dbgComboBox

      Set cItem = New TrueOleDBGrid80.ValueItem
      
      For lVar = 0 To xLAS.UpperBound(1)
        cItem.DisplayValue = xLAS(lVar, 1)
        cItem.Value = xLAS(lVar, 0)
        dbgLASImport.Columns(2).ValueItems.Add cItem
      Next
      'tdbddLASCurve.DataField = 0
      'tdbddLASCurve.ListField = 1
      
'      For lVar = 1 To xLAS.UpperBound(1)
'        cItem.DisplayValue = xLAS(lVar, 1)
'        cItem.Value = xLAS(lVar, 0)
'        dbgLASImport.Columns(2).ValueItems.Add cItem
'      Next
      
      dbgLASImport.Columns(2).DropDownList = True
      
      dbgLASImport.Splits(0).Columns(2).Visible = True
      dbgLASImport.Splits(0).Columns(3).Visible = True
      'dbgLASImport.Splits(0).Columns(4).Visible = True
         
      dbgLASImport.AnchorRightColumn = True
         
      'OKButton.Enabled = True
      dbgLASImport.Enabled = True
      
      dbgLASImport.Row = 0
      
      If StdFuncs.ImportModule <> wzSurveyData Then
         If nElements > 0 Then
            dbgLASImport.Columns(2).Value = 1
         End If
         dbgLASImport_ComboSelect (2)
      End If
   
      dbgLASImport.MoveFirst
   
'      OKButton.Enabled = True
'      Frame2.Enabled = True
'      cmdAutoMatch.Enabled = True
'      MakeReadOnly False
   End If 'If nElements > 0 Then

StdFuncs.TraceMsg "--Data Matching form loaded"

exit_sub:
   Exit Sub
   
err_handler:
   lErr = Err.Number
   sErr = Err.Description
StdFuncs.TraceMsg "--Data Matching error: " & lErr & ": " & sErr
   
   LogError lErr, sErr, App.EXEName & "\" & Me.Name & ".Form_Load()"
   Resume exit_sub
Resume

End Sub


