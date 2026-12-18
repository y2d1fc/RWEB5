VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmInterpretiveLithology 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Interpretive Lithology"
   ClientHeight    =   4560
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10035
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4560
   ScaleWidth      =   10035
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDetail 
      Caption         =   "Interpretive Lithology Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   6000
      TabIndex        =   13
      Top             =   0
      Width           =   3960
      Begin VB.CommandButton btnCancel 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   735
         TabIndex        =   5
         Top             =   2970
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.CommandButton btnUpdate 
         Caption         =   "Update"
         Height          =   375
         Left            =   2175
         TabIndex        =   6
         Top             =   2970
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.CheckBox chkVisible 
         Alignment       =   1  'Right Justify
         Caption         =   "Visible"
         Height          =   255
         Left            =   1110
         TabIndex        =   4
         Top             =   2445
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.PictureBox picPreview 
         AutoRedraw      =   -1  'True
         AutoSize        =   -1  'True
         Height          =   660
         Left            =   1695
         ScaleHeight     =   40
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   78
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1635
         Width           =   1230
      End
      Begin VB.ComboBox cboLitho 
         Height          =   315
         Left            =   1695
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1125
         Width           =   1815
      End
      Begin VB.TextBox txtTop 
         Height          =   315
         Left            =   1695
         MaxLength       =   10
         TabIndex        =   0
         Top             =   405
         Width           =   1260
      End
      Begin VB.TextBox txtBottom 
         Height          =   315
         Left            =   1695
         MaxLength       =   10
         TabIndex        =   1
         Top             =   765
         Width           =   1245
      End
      Begin VB.ListBox lstLitho 
         Height          =   840
         Left            =   150
         TabIndex        =   17
         Top             =   2280
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Preview"
         Height          =   255
         Left            =   90
         TabIndex        =   19
         Top             =   1605
         Width           =   1530
      End
      Begin VB.Label lblTopDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Top Depth (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   16
         Top             =   465
         Width           =   1530
      End
      Begin VB.Label lblBottomDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Bottom Depth (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   15
         Top             =   795
         Width           =   1530
      End
      Begin VB.Label lblLithology 
         Alignment       =   1  'Right Justify
         Caption         =   "Lithology"
         Height          =   255
         Left            =   90
         TabIndex        =   14
         Top             =   1185
         Width           =   1530
      End
   End
   Begin VB.Frame fraGrid 
      Caption         =   "Lithology"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   75
      TabIndex        =   12
      Top             =   0
      Width           =   5895
      Begin TrueOleDBGrid80.TDBGrid dbgPreference 
         Height          =   3690
         Left            =   75
         TabIndex        =   11
         Top             =   210
         Width           =   5745
         _ExtentX        =   10134
         _ExtentY        =   6509
         _LayoutType     =   4
         _RowHeight      =   21
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Top Depth"
         Columns(0).DataField=   "TopDepth"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Bottom Depth"
         Columns(1).DataField=   "BottomDepth"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Litho_Id"
         Columns(2).DataField=   "Litho_Id"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Description"
         Columns(3).DataField=   "Description"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "COAuto"
         Columns(4).DataField=   "COAuto"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   4
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Visible"
         Columns(5).DataField=   "Visible"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Interval (x)"
         Columns(6).DataField=   "Interval"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Image"
         Columns(7).DataField=   "Image"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   8
         Splits(0)._UserFlags=   0
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=8"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).AllowSizing=0"
         Splits(0)._ColumnProps(6)=   "Column(0)._ColStyle=8196"
         Splits(0)._ColumnProps(7)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(9)=   "Column(0).Order=4"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1).AllowSizing=0"
         Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=8196"
         Splits(0)._ColumnProps(16)=   "Column(1).Visible=0"
         Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(18)=   "Column(1).Order=5"
         Splits(0)._ColumnProps(19)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=8196"
         Splits(0)._ColumnProps(25)=   "Column(2).Visible=0"
         Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(27)=   "Column(2).Order=6"
         Splits(0)._ColumnProps(28)=   "Column(3).Width=3387"
         Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=3307"
         Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(32)=   "Column(3).Order=3"
         Splits(0)._ColumnProps(33)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(37)=   "Column(4).AllowSizing=0"
         Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=8196"
         Splits(0)._ColumnProps(39)=   "Column(4).Visible=0"
         Splits(0)._ColumnProps(40)=   "Column(4).AllowFocus=0"
         Splits(0)._ColumnProps(41)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(42)=   "Column(5).Width=1058"
         Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=979"
         Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(46)=   "Column(5)._ColStyle=1"
         Splits(0)._ColumnProps(47)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(48)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(49)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(50)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(52)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._ColStyle=1"
         Splits(0)._ColumnProps(54)=   "Column(6).Order=1"
         Splits(0)._ColumnProps(55)=   "Column(7).Width=2249"
         Splits(0)._ColumnProps(56)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(7)._WidthInPix=2170"
         Splits(0)._ColumnProps(58)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(7).AllowSizing=0"
         Splits(0)._ColumnProps(60)=   "Column(7)._ColStyle=1"
         Splits(0)._ColumnProps(61)=   "Column(7).FetchStyle=1"
         Splits(0)._ColumnProps(62)=   "Column(7).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   13160660
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.locked=-1"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=54,.parent=13,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=58,.parent=13,.alignment=2"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.alignment=2"
         _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
         _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
         _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
         _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=66,.parent=13,.alignment=2"
         _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
         _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
         _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
         _StyleDefs(62)  =   "Named:id=33:Normal"
         _StyleDefs(63)  =   ":id=33,.parent=0"
         _StyleDefs(64)  =   "Named:id=34:Heading"
         _StyleDefs(65)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(66)  =   ":id=34,.wraptext=-1"
         _StyleDefs(67)  =   "Named:id=35:Footing"
         _StyleDefs(68)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(69)  =   "Named:id=36:Selected"
         _StyleDefs(70)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(71)  =   "Named:id=37:Caption"
         _StyleDefs(72)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(73)  =   "Named:id=38:HighlightRow"
         _StyleDefs(74)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(75)  =   ":id=38,.borderColor=&H80000008&"
         _StyleDefs(76)  =   "Named:id=39:EvenRow"
         _StyleDefs(77)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(78)  =   "Named:id=40:OddRow"
         _StyleDefs(79)  =   ":id=40,.parent=33"
         _StyleDefs(80)  =   "Named:id=41:RecordSelector"
         _StyleDefs(81)  =   ":id=41,.parent=34"
         _StyleDefs(82)  =   "Named:id=42:FilterBar"
         _StyleDefs(83)  =   ":id=42,.parent=33"
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   540
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   10035
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   4020
      Width           =   10035
      Begin VB.CommandButton btnDelete 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   1560
         TabIndex        =   8
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton btnAdd 
         Caption         =   "&Add New"
         Height          =   375
         Left            =   90
         TabIndex        =   7
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton btnOK 
         Caption         =   "&Close"
         Height          =   375
         Left            =   8595
         TabIndex        =   10
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton btnCancel2 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   7200
         TabIndex        =   9
         Top             =   90
         Width           =   1245
      End
   End
   Begin VB.PictureBox picImage 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      Height          =   345
      Left            =   210
      ScaleHeight     =   285
      ScaleWidth      =   510
      TabIndex        =   18
      Top             =   4890
      Visible         =   0   'False
      Width           =   570
   End
End
Attribute VB_Name = "frmInterpretiveLithology"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim adrMain As ADODB.Recordset   'actual copy of Interpretive_Lithology_Table table in database
Dim adrLocal As ADODB.Recordset  'copy version of adrMain that be used for data manipulation

'note:
'every changes in adrLocal, must be sync to adrMain
'and do updatebatch process for adrMain when closing form

Dim adrLitho As ADODB.Recordset
Dim lg As New LithoGraph

'Dim dict As LithoDictionary

Dim ThisModule As String
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim m_DataChanged As Boolean 'flag that if we need doing refreshWellSketch or not
Dim m_ShowingInProgress As Boolean

Private SelectedTopDepth As Single
Private SelectedBottomDepth As Single
Private bShowAdd As Boolean


Private Property Get DataChanged() As Boolean
   isCurrentDataChanged
   DataChanged = m_DataChanged
End Property

Private Function isCurrentDataChanged() As Boolean
   isCurrentDataChanged = txtTop.DataChanged Or txtBottom.DataChanged Or cboLitho.DataChanged Or chkVisible.DataChanged
   If isCurrentDataChanged Then
      m_DataChanged = True
      btnUpdate.Enabled = True
      btnCancel.Enabled = True
   Else
      btnUpdate.Enabled = False
      btnCancel.Enabled = False
   End If
End Function

Private Sub HandleEmptyGrid()
  On Error GoTo err_handler
  
' Handles the "empty grid = show add/edit form"
' design philosophy
   
  If (adrLocal.RecordCount = 0) And Not bShowAdd Then
    If bWriteOK And modMain.blnWriteWellMaint Then
      If (MsgBox("There are no Interpretive Lithology data. Add one?", vbYesNo, "No Interpretive Lithology") = vbYes) Then
         btnAdd.SetFocus
         SendKeys "~"
      Else
         btnOK.SetFocus
         SendKeys "~"
      End If
    Else
      MsgBox "There are no Interpretive Lithology.", vbOKOnly
      btnOK_Click
    End If
  
  Else
   
   If bShowAdd Then
      bShowAdd = False
      
      adrLocal.AddNew
   
      adrLocal("COAuto") = CreateGUID
      adrLocal("HoleId") = Current.Well.HoleID
      adrLocal("UserId") = gUserID
      adrLocal("Visible") = True
      
      showDataToForm
      DoEvents
      
      txtTop.Text = Format(SelectedTopDepth, "0.00")
      txtBottom.Text = Format(SelectedBottomDepth, "0.00")
      txtTop.DataChanged = True
      txtBottom.DataChanged = True
      
'      btnCancel.Enabled = True
'      btnUpdate.Enabled = True
      isCurrentDataChanged
      DoEvents
      
      txtTop.SetFocus
   End If
   
  End If
    
exit_sub:
  Exit Sub
    
err_handler:
  ThisModule = Me.Name & ".HandleEmptyGrid"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
End Sub


Private Sub showForm()
  Dim sSql As String
  Dim sCap As String
    
'  On Error GoTo err_handler
   
  FontFormControls Me
  
  m_DataChanged = False
  
' set units conversion object
   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
  
  Set lg.Dictionary = gObjLithoDict
  
  stbl = "Interpretive_Lithology_Table"

  SetupGridRecordSet

   'set units labels on grid-column headings
   If adrLocal Is Nothing Then
      Exit Sub
   End If

 'Top plug depth MD
  Set fld = adrLocal!TopDepth
  sCap = lblTopDepth.Caption
  lblTopDepth.Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

 'Bottom plug depth MD
  Set fld = adrLocal!BottomDepth
  sCap = lblBottomDepth.Caption
  lblBottomDepth.Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

 'Interval
  sCap = dbgPreference.Columns(6).Caption
  dbgPreference.Columns(6).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)


   setButtonState
   
'   ' setup read-write security
'   btnAdd.Enabled = bWriteOK And modMain.blnWriteWellMaint
'   btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint
  
''   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
''      btnEdit.Caption = "&View..."
''   End If
''
''   'btnEdit.Enabled = bWriteOK And modMain.blnWriteWellMaint
''   btnEdit.Enabled = True
 
''    ' ## Check module security
''    cmdLessons.Enabled = modMain.blnReadLessons
''    cmdDiscuss.Enabled = modMain.blnReadDiscussions
''    cmdDocs.Enabled = modMain.blnReadLinkedDocument
    
    
'exit_sub:
'   Exit Sub
'
'err_handler:
'   ThisModule = Me.Name & ".Form_Load"
'   'Err.Raise Err.Number, Err.Source, Err.Description
'   LogError Err.Number, Err.Description, ThisModule
'   Resume Next
End Sub

Public Sub ShowDialog(Optional pDepth As Double = -999)
'Dim dblRange As Double
Dim sCOAuto As String
               
On Error GoTo err_handler
   
   showForm
   
   If pDepth <> -999 Then
      If adrLocal.RecordCount > 0 Then
      
''         Dim adrClone As ADODB.Recordset
''         Set adrClone = adrLocal.Clone
''         adrClone.Filter = "TopDepth <= " & pDepth & " and BottomDepth >=" & pDepth
''         If Not adrClone.EOF Then
''
''            If adrClone.RecordCount > 1 Then
''               'find the smallest range
''               adrClone.Sort = "TopDepth"
''               adrClone.MoveFirst
''
''               dblRange = adrClone("BottomDepth") - adrClone("TopDepth")
''               sCOAuto = adrClone("COAuto")
''
''               Do While Not adrClone.EOF
''                  If dblRange > adrClone("BottomDepth") - adrClone("TopDepth") Then
''                     dblRange = adrClone("BottomDepth") - adrClone("TopDepth")
''                     sCOAuto = adrClone("COAuto")
''                  End If
''                  adrClone.MoveNext
''               Loop
''
''            Else
''
''               sCOAuto = adrClone("COAuto")
''
''            End If
         
            sCOAuto = GetOverlayKeyByDepth(adrLocal, pDepth)
         
            adrLocal.MoveFirst
            adrLocal.Find "COAuto=" & SqlChar(sCOAuto)
         
         
            If adrLocal.EOF Then adrLocal.MoveLast
            
         
''         End If
         
      End If
   End If
   
   'AS-20130428
   modMain.CheckInterpretiveLithology
   checkLockedStatus
   
   Me.Show vbModal


exit_sub:
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".Form_Load"
   'Err.Raise Err.Number, Err.Source, Err.Description
   LogError Err.Number, Err.Description, ThisModule
   Resume Next
End Sub

Private Sub checkLockedStatus()
'AS-20130428
Dim bIsEnabled As Boolean
Dim bIsLocked As Boolean

   If Not bInterpretiveLockCheck Then  'skip if Ops user
      Exit Sub
   End If
   
   bIsEnabled = Not bInterpretiveLithologyLocked
   bIsLocked = bInterpretiveLithologyLocked
   
   btnAdd.Visible = bIsEnabled
   btnDelete.Visible = bIsEnabled
   txtTop.Locked = bIsLocked
   txtBottom.Locked = bIsLocked
   cboLitho.Locked = bIsLocked
   btnCancel2.Visible = bIsEnabled
   
   If Not bLoginOps Then
      If bInterpretiveLithologyLocked Then
         Me.Caption = Me.Caption & " (Locked by Operations)"
      End If
   End If
End Sub

Public Sub showAdd(pTopDepth As Double, pBottomDepth As Double)
On Error GoTo err_handler
   
   showForm
   
   SelectedTopDepth = pTopDepth
   SelectedBottomDepth = pBottomDepth
   bShowAdd = True
   
   Me.Show vbModal


exit_sub:
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".Form_Load"
   'Err.Raise Err.Number, Err.Source, Err.Description
   LogError Err.Number, Err.Description, ThisModule
   Resume Next
End Sub



Private Sub refreshWellSketch()

   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
'         .GetCuttingsData
'         .GetLithoData  'ARS-20130412
'
'         oldMaxDepth = .MaxY
'         .DetermineDepthScale
'         newMaxDepth = .MaxY
'
'         If oldMaxDepth = newMaxDepth Then
'            .DrawCuttings .picSketch
            .DrawLithology .picSketch
            .DrawBitRuns .picSketch
'            .DrawHfShow .picSketch
'         Else
'            .DrawSketch .picSketch
'         End If
         
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Sub DoUpdateBatch()

'On Error GoTo err_handler

   RWEB_Open
   Set adrMain.ActiveConnection = cnRweb
   adrMain.UpdateBatch adAffectAllChapters
   Set adrMain.ActiveConnection = Nothing
   RWEB_Close
   
'exit_sub:
'   Exit Sub
'
'err_handler:
'   If Err.Number = -2147217864 Then
'      adrMain.Requery
'   End If
'   Resume Next
End Sub

Private Sub btnAdd_Click()
   'validate current record
   On Error GoTo err_handler
   
   If Not (adrLocal.BOF And adrLocal.EOF) Then
      If isCurrentDataChanged Then
         If validateForm Then
            updateCurrentRecord
            DoUpdateBatch
            
            refreshWellSketch
         Else
            Exit Sub
         End If
      End If
   End If

   adrLocal.AddNew
   
   adrLocal("COAuto") = CreateGUID
   adrLocal("HoleId") = Current.Well.HoleID
   adrLocal("UserId") = gUserID
   adrLocal("Visible") = True
   
   showDataToForm
   
   txtTop.SetFocus
   
   m_DataChanged = True
   
   setButtonState
   
   Exit Sub

err_handler:
   If Err.Number = -2147217864 Then
      MsgBox "Some records has been changed by another user, data will be refreshed", vbOKOnly + vbInformation
      'Form_Load
      
      SetupGridRecordSet
      
      m_DataChanged = True
      Resume Next
   End If
End Sub

Private Sub btnCancel_Click()
''   adrLocal.Cancel
''   showDataToForm
''   resetDataChangedState
End Sub

Private Sub setButtonState()
   ' setup read-write security
   btnAdd.Enabled = bWriteOK And modMain.blnWriteWellMaint
   btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint And (adrLocal.RecordCount > 0)
End Sub

Private Sub btnCancel2_Click()
   If isCurrentDataChanged Then
      If MsgBox("Changes of current selected data will not be saved, continue?", vbQuestion + vbYesNo, "Cancel") = vbYes Then
         Unload Me
      End If
   Else
      Unload Me
   End If
End Sub

Private Sub btnDelete_Click()
Dim strCurrentCOAuto As String
Dim Bookmark As Variant
Dim strMsg As String

   If adrLocal.RecordCount > 0 Then
      If Not (adrLocal.EOF And adrLocal.BOF) Then
         strMsg = "Delete Interpretive lithology "
         strMsg = strMsg & "'" & getLithologyName(adrLitho, CInt(adrLocal("Litho_Id"))) & "' "
         strMsg = strMsg & "at " & adrLocal("Interval") & " "
         strMsg = strMsg & cu.Label(stbl, "TopDepth") & "?"
         
         If MsgBox(strMsg, vbYesNo + vbQuestion, "Delete") = vbYes Then
            strCurrentCOAuto = adrLocal("COAuto")
            
            If adrMain.RecordCount > 0 Then
            
               adrMain.MoveFirst
               adrMain.Find "COAuto=" & SqlChar(strCurrentCOAuto)
               If Not adrMain.EOF Then
                  adrMain.Delete
                  DoUpdateBatch
                  refreshWellSketch
                  
                  m_DataChanged = True
               End If
            
            End If
            
            Bookmark = adrLocal.Bookmark
            
            adrLocal.Delete
            
            adrLocal.Bookmark = Bookmark
         End If
      End If
   End If
   
   setButtonState
End Sub

Private Sub btnOK_Click()
   Dim strValidation As String
   
   On Error GoTo err_handler
  
  'AS-20130428
   If bInterpretiveLockCheck Then
      If bInterpretiveLithologyLocked Then
         Unload Me
         Exit Sub
      End If
   End If
   
   If isCurrentDataChanged Then
      If validateForm Then
         updateCurrentRecord
         DoUpdateBatch
         
         refreshWellSketch
      Else
         Exit Sub
      End If
   End If
  
''   If DataChanged Then
''      DoUpdateBatch
''      refreshWellSketch
''   End If
   
   Unload Me
  
exit_sub:
   RWEB_Close
   Exit Sub

err_handler:
   If Err.Number = -2147217864 Then
      MsgBox "Some records has been changed by another user, data will be refreshed", vbOKOnly + vbInformation
      'Form_Load
      
      SetupGridRecordSet
      
      m_DataChanged = True
      Resume exit_sub
   End If

   ThisModule = Me.Name & ".btnOK_Click"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
    
End Sub

Private Sub SetupGridRecordSet()
   Dim sSql As String
   Dim strTemp As String
   Dim isSuccess As Boolean
   
   Dim objOverlay As LithologyOverlay
   
   On Error GoTo err_handler
   
   Set objOverlay = New LithologyOverlay
   RWEB_Open
   Set adrMain = objOverlay.GetOverlayData(cnRweb, Current.Well.HoleID, gUserID)
   RWEB_Close
   Set objOverlay = Nothing
   
   If Not gObjLithoDict Is Nothing Then
      Set adrLitho = gObjLithoDict.Items
   Else
      Err.Raise vbObjectError + 1000, "Interpretive Lithology", "Lithology Dictionary is not loaded"
   End If
   
   'get lithology list from lithology dictionary, NOT FROM LU_LITHO_DICTIONARY!
   'this means that user can only choose litho that has image data
   'construct Lithology Listbox and Combobox
   lstLitho.Clear
   cboLitho.Clear
   If adrLitho.RecordCount > 0 Then
      adrLitho.Sort = "Description"
   
      adrLitho.MoveFirst
      Do While Not adrLitho.EOF
         lstLitho.AddItem adrLitho("Code")         'Litho_Id
         cboLitho.AddItem adrLitho("Description")  'Long_Desc
         adrLitho.MoveNext
      Loop
   End If
   
   'copy data from adrMain to adrLocal
   Set adrLocal = createRecordset
   If adrMain.RecordCount > 0 Then
      adrMain.MoveFirst
      Do While Not adrMain.EOF
         adrLocal.AddNew
         
         adrLocal("COAuto") = adrMain("COAuto")
         adrLocal("HoleId") = adrMain("HoleId")
         adrLocal("UserId") = adrMain("UserId")
         adrLocal("Litho_Id") = adrMain("Lithology")
         
         Set fld = adrMain("TopDepth")
         adrLocal("TopDepth") = cu.getX(stbl, fld.Name, fld.Value)
         
         Set fld = adrMain("BottomDepth")
         adrLocal("BottomDepth") = cu.getX(stbl, fld.Name, fld.Value)
         
         adrLocal("Visible") = adrMain("Visible")
         
         'get description from adrLitho
'         If Not adrLitho Is Nothing Then
'            adrLitho.MoveFirst
'            adrLitho.Find "Code=" & adrLocal("Litho_Id")
'
'            If Not adrLitho.EOF Then
'               adrLocal("Description") = adrLitho("Description")
'            End If
'         End If
         
         adrLocal("Description") = getLithologyName(adrLitho, CInt(adrLocal("Litho_Id")))
         
         strTemp = Format(adrLocal("TopDepth"), "0.00")
         strTemp = strTemp & " - "
         strTemp = strTemp & Format(adrLocal("BottomDepth"), "0.00")
         
         adrLocal("Interval") = strTemp
         
         adrLocal.Update
         
         adrMain.MoveNext
      Loop
   End If
   
   Set dbgPreference.dataSource = adrLocal
    
exit_sub:
    Exit Sub
  
err_handler:
    'LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Err.Raise Err.Number, Err.Source, Err.Description
    Resume exit_sub
      
End Sub

Private Function getLithologyName(adr As ADODB.Recordset, code As Integer) As String
Dim strResult As String
   'get description from adrLitho
   If Not adr Is Nothing Then
      adr.MoveFirst
      adr.Find "Code=" & code
   
      If Not adrLitho.EOF Then
         strResult = adrLitho("Description")
      End If
   End If
   
   getLithologyName = strResult
End Function

Private Function updateCurrentRecord() As Boolean
Dim strTemp As String

   'update adrLocal
   adrLocal("TopDepth") = S2D(txtTop.Text)
   adrLocal("BottomDepth") = S2D(txtBottom)
   adrLocal("Litho_Id") = S2L(lstLitho.Text)
   
   strTemp = Format(adrLocal("TopDepth"), "0.00")
   strTemp = strTemp & " - "
   strTemp = strTemp & Format(adrLocal("BottomDepth"), "0.00")
   adrLocal("Interval") = strTemp
   
   If adrLitho.RecordCount > 0 Then
      adrLitho.MoveFirst
      adrLitho.Find "Code=" & adrLocal("Litho_Id")
      
      If Not adrLitho.EOF Then
         adrLocal("Description") = adrLitho("Description")
      End If
      
   End If
   
   adrLocal("Visible") = chkVisible.Value = vbChecked
   
   adrLocal.Update

   'update adrmain
   If Not (adrMain.BOF And adrMain.EOF) Then
      adrMain.MoveFirst
      adrMain.Find "COAuto=" & SqlChar(adrLocal("COAuto"))
   End If
   
   If adrMain.EOF Then
      adrMain.AddNew
      adrMain("COAuto") = adrLocal("COAuto") 'CreateGUID
      adrMain("HoleId") = adrLocal("HoleId") 'HoleID
      adrMain("UserId") = adrLocal("UserId") 'gUserID
   End If
   
   adrMain("TopDepth") = cu.storeY(stbl, "TopDepth", adrLocal("TopDepth"))
   adrMain("BottomDepth") = cu.storeY(stbl, "BottomDepth", adrLocal("BottomDepth"))
   adrMain("Lithology") = adrLocal("Litho_Id")
   adrMain("Visible") = adrLocal("Visible")
   adrMain.Update
   
   updateCurrentRecord = True
End Function

Private Sub btnUpdate_Click()

''   On Error GoTo err_handler
''
''   'validate current record
''   If Not (adrLocal.BOF And adrLocal.EOF) Then
''      If isCurrentDataChanged Then
''         'update changes of current record before adding a new record
''         If validateForm Then
''            updateCurrentRecord
''            DoUpdateBatch
''
''            refreshWellSketch
''         Else
''            Exit Sub
''         End If
''      End If
''   End If
''
''   showDataToForm
''
''   Exit Sub
''
''err_handler:
''   If Err.Number = -2147217864 Then
''      MsgBox "Some records has been changed by another user, data will be refreshed", vbOKOnly + vbInformation
''      'Form_Load
''
''      SetupGridRecordSet
''
''      m_DataChanged = True
''      Resume Next
''   End If
   
End Sub

Private Sub chkVisible_Click()
   If Not m_ShowingInProgress Then isCurrentDataChanged
End Sub


Private Sub dbgPreference_BeforeRowColChange(Cancel As Integer)
   Dim strValidation As String
   
   On Error GoTo errhandler
   
'   If Not validateForm Then
'      Cancel = 1
'      Exit Sub
'   End If
      
   If isCurrentDataChanged Then
      If validateForm Then
         updateCurrentRecord
         
         DoUpdateBatch
         refreshWellSketch
      Else
         Cancel = 1
         Exit Sub
      End If
   End If
   
exit_sub:
   Exit Sub
   
errhandler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgPreference_BeforeRowColChange"
   Cancel = 1
   Resume exit_sub
End Sub

Private Function validateForm() As Boolean
Dim strValidation As String
   If Not (adrLocal.BOF And adrLocal.EOF) Then
   
      strValidation = formValidation()
      If Trim(strValidation) <> "" Then
         MsgBox strValidation, vbOKOnly + vbExclamation
         Exit Function
      End If
   
   End If
   
   validateForm = True
End Function

Private Function formValidation() As String
   ' Plug Validation goes here
    formValidation = ""
    
    Dim lSelectedList As Integer
    lSelectedList = lstLitho.ListIndex
    
    ' Mandatory fields
    If Not (Len(txtTop.Text) > 0) Then
        formValidation = "Top Depth" & VMANDATORY
        Call MoveToTextBox(txtTop)
    ElseIf Not (IsValidDouble(txtTop.Text)) Then
        formValidation = "Top Depth" & VNOTDOUBLE
        Call MoveToTextBox(txtTop)
        
    ElseIf Not (Len(txtBottom.Text) > 0) Then
        formValidation = "Bottom Depth" & VMANDATORY
        Call MoveToTextBox(txtBottom)
    ElseIf Not (IsValidDouble(txtBottom.Text)) Then
        formValidation = "Bottom Depth" & VNOTDOUBLE
        Call MoveToTextBox(txtBottom)
        
    ElseIf (S2D(txtBottom.Text) <= S2D(txtTop.Text)) Then
        formValidation = "Bottom must be LOWER than Top"
        Call MoveToTextBox(txtBottom)
        
    ElseIf Not (lSelectedList > 0) Then
        formValidation = "Lithology" & VMANDATORY
        Call MoveToTextBox(cboLitho)
    End If
    
''    'check Unique index (HoleId + UserId + TopDepth)   --> Not used, Unique index in database has been deleted
''    Dim adrClone As ADODB.Recordset
''    Set adrClone = adrLocal.Clone
''
''    If adrClone.RecordCount > 0 Then
''      adrClone.MoveFirst
''      adrClone.Find "TopDepth=" & S2D(txtTop.Text)
''      If Not adrClone.EOF Then
''         If adrClone("COAuto") <> adrLocal("COAuto") Then
''            formValidation = "Overlay data for Top Depth is already exist"
''            Call MoveToTextBox(txtTop)
''         End If
''      End If
''
''    End If

End Function

Private Sub dbgPreference_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
On Error GoTo err_handler
    
    Dim rpos As Long
    Dim adrClone As ADODB.Recordset
    
    Dim strTemp As String
   
    rpos = val(Bookmark)
    Set adrClone = adrLocal.Clone

    adrClone.Bookmark = Bookmark

    If Col = 7 Then 'Lithology Image drawing
        If Not IsNull(adrClone.fields("Litho_Id").Value) Then
            If Not IsEmpty(adrClone.fields("Litho_Id").Value) Then
                
                lg.Tile CStr(adrClone.fields("Litho_Id")), picImage, 0, 0, picImage.Width, picImage.Height

                CellStyle.ForegroundPicture = picImage.Image
                CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
                CellStyle.TransparentForegroundPicture = False
                    
               
            End If
        End If
    End If

exit_sub:
    Exit Sub
    
err_handler:
    'LogError Err.Number, Err.Description, Me.Name & ".dbgPreference_FetchCellStyle"
    Resume exit_sub
End Sub



Private Sub dbgPreference_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  showDataToForm
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgPreference_RowColChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
End Sub

Private Sub Form_Initialize()
   SelectedTopDepth = -1
   SelectedBottomDepth = -1
End Sub

Private Sub lstLitho_Click()
   cboLitho.ListIndex = lstLitho.ListIndex
End Sub

Private Sub cboLitho_Click()
   lstLitho.ListIndex = cboLitho.ListIndex
   
   lg.Tile lstLitho.Text, picPreview, 0, 0, picPreview.Width, picPreview.Height
   
   If Not m_ShowingInProgress Then isCurrentDataChanged
   
'   If adrLocal.RecordCount > 0 Then
'      If Not (adrLocal.BOF And adrLocal.EOF) Then
'         adrLocal("Litho_Id") = lstLitho.Text
'      End If
'   End If
End Sub

Private Sub clearForm()
   fraDetail.Enabled = False
   
   txtTop.Text = ""
   txtBottom.Text = ""
   lstLitho.ListIndex = -1
   picPreview.Cls
   chkVisible.Value = vbUnchecked
End Sub

Private Sub showDataToForm()
'   On Error Resume Next

   m_ShowingInProgress = True
   
   clearForm
   
   
   If Not adrLocal Is Nothing Then
      
      If Not (adrLocal.BOF And adrLocal.EOF) Then
      
         fraDetail.Enabled = True
      
         txtTop.Text = IIf(IsNull(adrLocal("TopDepth").Value), "", Format(adrLocal("TopDepth").Value, "0.00"))
         txtBottom.Text = IIf(IsNull(adrLocal("BottomDepth").Value), "", Format(adrLocal("BottomDepth").Value, "0.00"))
         
         If CStr(adrLocal("Litho_Id")) <> "" Then
         
            lstLitho.Text = adrLocal("Litho_Id")
            lg.Tile CStr(adrLocal("Litho_Id")), picPreview, 0, 0, picPreview.Width, picPreview.Height
         
         End If
      
         chkVisible.Value = IIf(adrLocal("Visible"), vbChecked, vbUnchecked)
      
      End If
      
      resetDataChangedState
      
      m_ShowingInProgress = False
   End If
End Sub

Private Sub resetDataChangedState()
'just to reset control's datachanged state
   txtTop.DataChanged = False
   txtBottom.DataChanged = False
   cboLitho.DataChanged = False
   chkVisible.DataChanged = False
   
   btnUpdate.Enabled = False
   btnCancel.Enabled = False
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub Form_Unload(Cancel As Integer)
   If Not adrLocal Is Nothing Then
      If adrLocal.State <> adStateClosed Then
         adrLocal.Close
      End If
   End If
   Set adrLocal = Nothing
End Sub

Private Function createRecordset() As ADODB.Recordset
    Dim adr As New ADODB.Recordset
    adr.fields.Append "COAuto", adVarChar, 50
    adr.fields.Append "HoleId", adVarChar, 50
    adr.fields.Append "UserId", adVarChar, 50
    adr.fields.Append "TopDepth", adDouble
    adr.fields.Append "BottomDepth", adDouble
    adr.fields.Append "Litho_Id", adBigInt
    adr.fields.Append "Interval", adVarChar, 50       'top depth to bottom depth
    adr.fields.Append "Visible", adBoolean
    adr.fields.Append "Description", adVarChar, 100   'lithology name
    adr.fields.Append "Image", adVarChar, 1
    adr.open
    
    Set createRecordset = adr
End Function


Private Sub txtBottom_Change()
   If Not m_ShowingInProgress Then isCurrentDataChanged
End Sub

Private Sub txtBottom_GotFocus()
   txtBottom.SelStart = 0
   txtBottom.SelLength = Len(txtBottom.Text)
End Sub

'Private Sub txtBottom_LostFocus()
'   If adrLocal.RecordCount > 0 Then
'      If Not (adrLocal.BOF And adrLocal.EOF) Then
'         adrLocal("BottomDepth") = S2D(txtBottom.Text)
'      End If
'   End If
'End Sub
'
'Private Sub txtTop_LostFocus()
'   If adrLocal.RecordCount > 0 Then
'      If Not (adrLocal.BOF And adrLocal.EOF) Then
'         adrLocal("TopDepth") = S2D(txtTop.Text)
'      End If
'   End If
'End Sub
Private Sub txtTop_Change()
   If Not m_ShowingInProgress Then isCurrentDataChanged
End Sub

Private Sub txtTop_GotFocus()
   txtTop.SelStart = 0
   txtTop.SelLength = Len(txtTop.Text)
End Sub
