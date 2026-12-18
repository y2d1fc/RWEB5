VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmDocLinks 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Linked Documents"
   ClientHeight    =   5850
   ClientLeft      =   1860
   ClientTop       =   4215
   ClientWidth     =   11910
   ControlBox      =   0   'False
   HelpContextID   =   16
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5850
   ScaleWidth      =   11910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   10125
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmDocLinks.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5400
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame fraSourceView 
      Caption         =   "(S) View"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4230
      TabIndex        =   11
      Top             =   0
      Width           =   5625
      Begin VB.OptionButton optSourceView 
         Caption         =   "(S) (I) documents only"
         Height          =   405
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Value           =   -1  'True
         Width           =   3315
      End
      Begin VB.OptionButton optSourceView 
         Caption         =   "All documents for Well"
         Height          =   405
         Index           =   1
         Left            =   3480
         TabIndex        =   12
         Top             =   180
         Width           =   2115
      End
   End
   Begin VB.CommandButton cmdView 
      Caption         =   "&View Doc..."
      Height          =   375
      Left            =   7230
      TabIndex        =   10
      Top             =   5400
      Width           =   1215
   End
   Begin VB.CommandButton btnAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   3180
      TabIndex        =   8
      Top             =   5400
      Width           =   1215
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   4500
      TabIndex        =   7
      Top             =   5400
      Width           =   1215
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   5820
      TabIndex        =   6
      Top             =   5400
      Width           =   1215
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10590
      TabIndex        =   5
      Top             =   5400
      Width           =   1215
   End
   Begin VB.CommandButton btnReports 
      Caption         =   "&Reports..."
      Height          =   375
      Left            =   8550
      TabIndex        =   4
      Top             =   5400
      Width           =   1215
   End
   Begin VB.ComboBox cboSortOrder 
      Height          =   315
      Left            =   9960
      TabIndex        =   3
      Text            =   "Combo1"
      Top             =   300
      Width           =   1845
   End
   Begin VB.Frame fraDocCatTree 
      Caption         =   "Document Categories"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4725
      Left            =   90
      TabIndex        =   1
      Top             =   600
      Width           =   3015
      Begin MSComctlLib.TreeView tvwDocCats 
         Height          =   4335
         Left            =   120
         TabIndex        =   2
         Top             =   270
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   7646
         _Version        =   393217
         HideSelection   =   0   'False
         Indentation     =   353
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
      End
   End
   Begin VB.Frame fraLinkedDocs 
      Caption         =   "Linked Documents"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4725
      Left            =   3180
      TabIndex        =   0
      Top             =   600
      Width           =   8625
      Begin TrueDBGrid80.TDBGrid dbgLinkedDocs 
         Bindings        =   "frmDocLinks.frx":02B5
         Height          =   4305
         Left            =   120
         TabIndex        =   9
         Top             =   270
         Width           =   8385
         _ExtentX        =   14790
         _ExtentY        =   7594
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Hole"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Document Title"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Document Name"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Document Author"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Well"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   5
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=5"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1984"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1905"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=2"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=4577"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=4498"
         Splits(0)._ColumnProps(9)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=8192"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=3"
         Splits(0)._ColumnProps(12)=   "Column(2).Width=5106"
         Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=5027"
         Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._ColStyle=8192"
         Splits(0)._ColumnProps(17)=   "Column(2).Order=4"
         Splits(0)._ColumnProps(18)=   "Column(3).Width=5847"
         Splits(0)._ColumnProps(19)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(3)._WidthInPix=5768"
         Splits(0)._ColumnProps(21)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._ColStyle=8192"
         Splits(0)._ColumnProps(23)=   "Column(3).Order=5"
         Splits(0)._ColumnProps(24)=   "Column(4).Width=2672"
         Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=2593"
         Splits(0)._ColumnProps(27)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(4)._ColStyle=0"
         Splits(0)._ColumnProps(29)=   "Column(4).Order=1"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   2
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
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bgcolor=&H80000005&,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=80,.parent=2,.namedParent=82"
         _StyleDefs(21)  =   "FilterBarStyle:id=83,.parent=1,.namedParent=85"
         _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=81,.parent=80"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=84,.parent=83"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=75,.parent=37"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=72,.parent=38"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=73,.parent=39"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=74,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=50,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=54,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=53,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=58,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=79,.parent=37,.alignment=0,.locked=0"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=76,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=77,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=78,.parent=41"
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
         _StyleDefs(71)  =   "Named:id=71:Lesson"
         _StyleDefs(72)  =   ":id=71,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(73)  =   "Named:id=82:RecordSelector"
         _StyleDefs(74)  =   ":id=82,.parent=30"
         _StyleDefs(75)  =   "Named:id=85:FilterBar"
         _StyleDefs(76)  =   ":id=85,.parent=29"
         _StyleDefs(77)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(78)  =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(79)  =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(80)  =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(81)  =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(82)  =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(83)  =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(84)  =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(85)  =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(86)  =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(87)  =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(88)  =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(89)  =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(90)  =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(91)  =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   90
      Top             =   90
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":02D1
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":03E3
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":04F5
            Key             =   "open_selected"
            Object.Tag             =   "open_selected"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocLinks.frx":0607
            Key             =   "closed_selected"
            Object.Tag             =   "closed_selected"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmDocLinks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 16
Option Explicit

#If False Then
   Dim value
#End If

Private mvarSourceTableName As String
Private mvarSourceKeyId As String
Private mvarCurNode As Node
Private mvarSourceItem As String
Private mvarSourceTitle As String
Private mvarMode As Integer
Private mvarHoleID As String
Private mvarWellID As String

Private mvarLoading As Boolean
Private EventFiredByGridClick As Boolean

Private rs_Docs As ADODB.Recordset

Private Const C_MODE_VIEW = 0
Private Const C_MODE_EDIT = 1

Private Const C_NODE_OPENALL = "A_"
Private Const C_NODE_OPENHOLE = "H_"

Private Const C_NODE_PRIMARY = "PR_"
Private Const C_NODE_MAIN = "MA_"
Private Const C_NODE_MINOR = "MI_"
Private Const C_ROOT_NODE = "RT_"

Private Const C_IMAGE_CLOSED = "closed"
Private Const C_IMAGE_OPEN = "open"
Private Const C_IMAGE_OPEN_SELECTED = "open_selected"
Private Const C_IMAGE_CLOSED_SELECTED = "closed_selected"


Private Sub SetupButtons(ByVal DesiredMode As Integer)

    'Only allow edit mode if form is in that mode
    If DesiredMode = C_MODE_EDIT And mvarMode <> C_MODE_VIEW Then

        btnAddNew.Enabled = bWriteOK
        If bWriteOK Then
            btnEdit.Caption = "&Edit"
        Else
            btnEdit.Caption = "&View"
        End If
        btnDelete.Enabled = bWriteOK

        'Force view mode
    Else

        btnAddNew.Enabled = bWriteOK
        btnEdit.Caption = "&View"
        btnDelete.Enabled = False

    End If

End Sub

Public Property Let EditMode(vData As Integer)
    mvarMode = vData
End Property

Public Property Let SourceTitle(vData As String)
    mvarSourceTitle = vData
End Property

Public Property Let SourceItem(vData As String)
    mvarSourceItem = vData
End Property

Public Property Let Well(vData As String)
    mvarWellID = vData
End Property

Public Property Let Hole(vData As String)
    mvarHoleID = vData
End Property

Public Property Let SourceKeyId(vData As String)
    mvarSourceKeyId = vData
End Property

Public Property Let SourceTableName(vData As String)
    mvarSourceTableName = vData
End Property

Private Sub SetupGridRecordSet(Optional ByVal RecordId As String = "")
    Dim sSql As String
    Dim bShowWell As Boolean

    bShowWell = False

    'On Error GoTo err_handler


    'If mvarCurNode Is Nothing Then GoTo exit_sub

    'Clear Recordset if it is already set
    Set rs_Docs = Nothing

    'sSQL = "SELECT LD.DocID, LD.WellID, LD.HoleID, MI.CatId, MI.CatMainID, MI.CatMinorID, LD.SeqNo, " & _
            " LD.SourceID, LD.SourceName, LD.DocTitle, LD.DocName, LD.DocType," & _
            " LD.DocPath, LD.DocAuthor, LD.DocDesc, LD.DocDateCreated, S.WellType " & _
            " FROM Linked_Docs LD INNER JOIN LU_Doc_Cat_Minor MI ON LD.CatMinorId = MI.CatMinorID" & _
            "   LEFT JOIN tblSideTrack S ON LD.HoleID = S.HoleID "
    sSql = "SELECT LD.DocID, LD.WellID, LD.HoleID, MI.CatId, MI.CatMainID, MI.CatMinorID, LD.SeqNo, " & _
            " LD.SourceID, LD.SourceName, LD.DocTitle, LD.DocName, LD.DocType," & _
            " LD.DocPath, LD.DocAuthor, LD.DocDesc, LD.DocDateCreated, S.WellType, W.Well "
    'sSQL = sSQL & " FROM (tblSideTrack S INNER JOIN Well_Table W ON S.WellID = W.Seq) " _
            & " RIGHT OUTER JOIN Linked_Docs LD INNER JOIN " _
            & " LU_Doc_Cat_Minor MI ON LD.CatMinorID = MI.CatMinorID ON S.HoleID = LD.HoleID"
    sSql = sSql & " FROM ((tblSideTrack S INNER JOIN Well_Table W ON S.WellID = W.Seq) " _
            & " INNER JOIN Linked_Docs LD ON S.HoleID = LD.HoleID) " _
            & " INNER JOIN LU_Doc_Cat_Minor MI ON LD.CatMinorID = MI.CatMinorID "

    If Not mvarCurNode Is Nothing Then
        Select Case Left(mvarCurNode.Key, 3)

            Case C_ROOT_NODE 'No Where
                sSql = sSql & " WHERE LD.WellID = " & SqlChar(mvarWellID)
            Case C_NODE_PRIMARY
                sSql = sSql & " WHERE CatID = " & SqlChar(Right$(mvarCurNode.Key, Len(mvarCurNode.Key) - 5)) '3
                If Mid$(mvarCurNode.Key, 4, 2) = C_NODE_OPENHOLE Then
                    sSql = sSql & " AND LD.WellID = " & SqlChar(mvarWellID)
                Else
                    bShowWell = True
                End If
            Case C_NODE_MAIN
                sSql = sSql & " WHERE CatMainID = " & SqlChar(Right$(mvarCurNode.Key, Len(mvarCurNode.Key) - 5)) '3
                If Mid$(mvarCurNode.Key, 4, 2) = C_NODE_OPENHOLE Then
                    sSql = sSql & " AND LD.WellID = " & SqlChar(mvarWellID)
                Else
                    bShowWell = True
                End If

            Case C_NODE_MINOR
                sSql = sSql & " WHERE MI.CatMinorID = " & SqlChar(Right$(mvarCurNode.Key, Len(mvarCurNode.Key) - 5)) '3
                If Mid$(mvarCurNode.Key, 4, 2) = C_NODE_OPENHOLE Then
                    sSql = sSql & " AND LD.WellID = " & SqlChar(mvarWellID)
                Else
                    bShowWell = True
                End If

        End Select

    Else
        ' Don't return anything! - have to run an sql against grid to stop maxrow errors (crappy global!!!)
        sSql = sSql & " WHERE LD.WellID = " & SqlChar(mvarWellID)
    End If

    If mvarSourceKeyId <> "" Then
        'If Source item only then
        If optSourceView(0).value = True Then
            sSql = sSql & " AND SourceId = " & SqlChar(mvarSourceKeyId)
        End If
    End If

    'Sorting
    Select Case cboSortOrder.ListIndex
        Case 0
            sSql = sSql & " ORDER BY WellType, SeqNo"
        Case 1
            sSql = sSql & " ORDER BY DocTitle, SeqNo"
        Case 2
            sSql = sSql & " ORDER BY DocName, SeqNo"
        Case 3
            sSql = sSql & " ORDER BY DocAuthor, SeqNo"
        Case Else
            sSql = sSql & " ORDER BY SeqNo"
    End Select

    'dbgLinkedDocs.HoldFields
    'dbgLinkedDocs.ClearFields

    RWEB_Open
    Set rs_Docs = Nothing
    Set rs_Docs = New ADODB.Recordset
    rs_Docs.CursorLocation = adUseClient
    rs_Docs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    rs_Docs.ActiveConnection = Nothing
    RWEB_Close

    MaxRow = rs_Docs.RecordCount
    MaxCol = 5
    dbgLinkedDocs.ReBind

    dbgLinkedDocs.Splits(0).Columns(4).Order = 0
    dbgLinkedDocs.Splits(0).Columns(4).Visible = bShowWell
    If bShowWell Then
        dbgLinkedDocs.Splits(0).LeftCol = 4
    End If

    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Docs.MoveFirst
            rs_Docs.Find ("DocID = " & SqlChar(RecordId))
            If rs_Docs.EOF Then rs_Docs.MoveLast
        Else
            rs_Docs.MoveLast
        End If
        dbgLinkedDocs.Bookmark = MakeBookmark(rs_Docs.AbsolutePosition)
    End If


exit_sub:
    RWEB_Close
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordset"
    Resume exit_sub

End Sub

Private Sub btnAddNew_Click()
    Dim frm As frmDocLinksAE
    Dim CurDocId As String
    Dim tmpNode As Node

    On Error GoTo err_handler

    Set frm = New frmDocLinksAE
    frm.DocId = ""
    frm.Hole = Current.Well.HoleID
    frm.SourceKeyId = IIf(mvarSourceKeyId = "", mvarWellID, mvarSourceKeyId)
    frm.SourceTableName = IIf(mvarSourceTableName = "", "Well_Table", mvarSourceTableName)

    If Not mvarCurNode Is Nothing Then

        Select Case Left(mvarCurNode.Key, 3)

            Case C_ROOT_NODE 'No Where

            Case C_NODE_PRIMARY
                frm.CatId = Right(mvarCurNode.Key, Len(mvarCurNode.Key) - 5) '3

            Case C_NODE_MAIN
                frm.CatMainId = Right(mvarCurNode.Key, Len(mvarCurNode.Key) - 5) '3
                frm.CatId = Right(mvarCurNode.parent.Key, Len(mvarCurNode.parent.Key) - 5) '3

            Case C_NODE_MINOR
                frm.CatMinorId = Right(mvarCurNode.Key, Len(mvarCurNode.Key) - 5) '3
                frm.CatMainId = Right(mvarCurNode.parent.Key, Len(mvarCurNode.parent.Key) - 5) '3
                Set tmpNode = mvarCurNode.parent    '//ARS-20120605
                frm.CatId = Right(tmpNode.parent.Key, Len(tmpNode.parent.Key) - 5) '3


        End Select

    End If

    'Default mode for form is Edit so don't need to set mode
    frm.Show vbModal, Me

    If frm.DocId <> "" Then
        'Refresh Grid with new Lessons Learnt information
        CurDocId = frm.DocId

        Screen.MousePointer = vbHourglass
        EventFiredByGridClick = False
        SetupGridRecordSet (CurDocId)
        Screen.MousePointer = vbDefault
    End If

exit_sub:
    Set frm = Nothing
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddNew_Click"
    Resume exit_sub

End Sub

Private Sub btnClose_Click()
    On Error GoTo 0
    'On Error GoTo err_handler

    Unload Me

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
    Resume exit_sub

End Sub

Private Sub btnDelete_Click()

    Dim bm_next As Object
    Dim rpos As Long
    Dim nextpos As Long
    Dim sSql As String
    Dim CurDocId As String
    Dim NextDocId As String

    On Error GoTo err_handler


    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
    nextpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(-1), 0)
    If nextpos < abs_Start Then nextpos = abs_Start
    If rpos >= abs_Start Then
        If (MsgBox("Delete Document Link?", vbYesNo + vbExclamation, "Delete Document Link") = vbYes) Then
            If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, "Delete Document Link") = vbYes) Then

                Screen.MousePointer = vbHourglass
                ShowStatus ("Deleting Linked Document record...")

                rs_Docs.AbsolutePosition = rpos
                CurDocId = rs_Docs.Fields("DocID").value

                If nextpos > abs_Start Then
                    rs_Docs.AbsolutePosition = nextpos
                    NextDocId = rs_Docs.Fields("DocID").value
                End If
                sSql = "DELETE FROM Linked_Docs WHERE DocID = " & SqlChar(CurDocId)

                RWEB_Open
                cnRweb.Execute (sSql)
                RWEB_Close
                If nextpos <= abs_Start Then
                    EventFiredByGridClick = False
                    SetupGridRecordSet
                Else
                    EventFiredByGridClick = False
                    SetupGridRecordSet (NextDocId)
                End If

                Screen.MousePointer = vbDefault
                ShowStatus ("Ready")

            End If
        End If
    End If

exit_sub:
    RWEB_Close
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub

End Sub

Private Sub btnEdit_Click()
    Dim rpos As Long
    Dim CurDocId As String
    Dim frm As frmDocLinksAE

    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Docs.AbsolutePosition = rpos
        CurDocId = rs_Docs.Fields("DocID").value

        Set frm = New frmDocLinksAE

        frm.Hole = Current.Well.HoleID
        frm.DocId = CurDocId
        frm.EditMode = IIf(btnEdit.Caption = "&View", C_MODE_VIEW, C_MODE_EDIT)
        frm.SourceKeyId = IIf(mvarSourceKeyId = "", mvarWellID, mvarSourceKeyId)
        frm.SourceTableName = IIf(mvarSourceTableName = "", "Well_Table", mvarSourceTableName)

        frm.Show vbModal, Me

        If frm.DocId <> "" Then
            Screen.MousePointer = vbHourglass
            EventFiredByGridClick = False
            SetupGridRecordSet (CurDocId)
            Screen.MousePointer = vbDefault
        End If
    End If

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
    Resume exit_sub

End Sub

Private Function GetUserData(ByVal Bookmark As Variant, ByVal Col As Integer) As Variant

    Dim index As Long
    Dim savebm As Object
    Dim X As Object
    Dim fld As ADODB.Field

    On Error GoTo 0
    'On Error GoTo err_handler

    '   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)


    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else

        If rs_Docs.State <> adStateOpen Then
            GetUserData = Null
            GoTo exit_function
        End If

        On Error Resume Next
        savebm = rs_Docs.Bookmark
        On Error GoTo 0
        'On Error GoTo err_handler

        rs_Docs.AbsolutePosition = index

        Select Case Col
            Case 0: GetUserData = rs_Docs.Fields("WellType").value
            Case 1: GetUserData = rs_Docs.Fields("DocTitle").value
            Case 2: GetUserData = rs_Docs.Fields("DocName").value
            Case 3: GetUserData = rs_Docs.Fields("DocAuthor").value
            Case 4
                If Not IsNull(rs_Docs.Fields("Well").value) Then
                    GetUserData = rs_Docs.Fields("Well").value
                Else
                    GetUserData = ""
                End If
            Case Else
                'This should not happen!
                Debug.Assert (True)
        End Select

        On Error Resume Next
        rs_Docs.Bookmark = savebm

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

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub btnReports_Click()

   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   
   'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Linked_Doc_By_Category.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LinkedDocCategory LastUomFromRWeb5=ImperialUnits_Id"

   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DefaultReport=Default_Linked_Doc_By_Category.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=LinkedDocCategory"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault

'    Dim sRepFile1 As String
'    Dim sRepFile2 As String
'    sRepFile1 = "Linked_Documents_01.rpt"
'    sRepFile2 = "Linked_Documents_02.rpt"
'    If Not FileExist(sDBPath & sRepFile1) Then
'        MsgBox "Couldn't find " & sRepFile1 & ".  Reinstall this application", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'        Exit Sub
'    End If
'    If Not FileExist(sDBPath & sRepFile2) Then
'        MsgBox "Couldn't find " & sRepFile2 & ".  Reinstall this application", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'        Exit Sub
'    End If
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Document Linking Report Selection ...")
'    If DOLOAD Then
'        Load frmSelectDLReport
'    End If
'    ShowStatus ("")
'    Screen.MousePointer = vbDefault
'
'    frmSelectDLReport.Show vbModal, Me

End Sub

Private Sub cboSortOrder_Click()
    Dim rpos As Long
    Dim CurDocId As String


    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Docs.AbsolutePosition = rpos
        CurDocId = rs_Docs.Fields("DocID").value
        'Don't prevent Grid refreshing itself when loading form
        'If Not mvarLoading Then
        EventFiredByGridClick = False
        SetupGridRecordSet (CurDocId)
    End If

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Documents_Linked Document"
   Call ConvertGridToExcel(Me, dbgLinkedDocs, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdView_Click()
    Dim rpos As Long

    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Docs.AbsolutePosition = rpos

        If Len(rs_Docs.Fields("DocPath").value) = 0 Then Exit Sub

        If Not RunShellExecute("Open", rs_Docs.Fields("DocPath").value, 0&, 0&, SW_SHOWNORMAL) Then
            MsgBox "Unable to display the document using the given path. Please check it is valid.", vbInformation, "Incorrect Path"
        End If

    End If

End Sub

Private Sub dbgLinkedDocs_Click()
    EventFiredByGridClick = True
End Sub

Private Sub dbgLinkedDocs_DblClick()
    cmdView_Click
End Sub

Private Sub dbgLinkedDocs_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
    If rs_Docs.State = adStateOpen Then
        rs_Docs.AbsolutePosition = Int(Bookmark)

        If rs_Docs.Fields("HoleID") <> mvarHoleID Then
            RowStyle.BackColor = &H8000000F    'Grey
        Else
            RowStyle.BackColor = &H80000005   'Window Background
        End If
    End If
End Sub

Private Sub dbgLinkedDocs_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    Dim N As Node


    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)

    If rpos >= abs_Start Then
        If rs_Docs.State = adStateOpen Then
            rs_Docs.AbsolutePosition = rpos

            If rs_Docs.Fields("HoleID") <> mvarHoleID Then
                SetupButtons (C_MODE_VIEW)
            Else
                SetupButtons (C_MODE_EDIT)
            End If

            If EventFiredByGridClick Then
                EventFiredByGridClick = False

                On Error Resume Next
                N = tvwDocCats.Nodes(C_NODE_MINOR & C_NODE_OPENHOLE & rs_Docs.Fields("CatMinorID").value)
                If N Is Nothing Then
                    N = tvwDocCats.Nodes(C_NODE_MINOR & C_NODE_OPENALL & rs_Docs.Fields("CatMinorID").value)
                End If
                On Error GoTo err_handler

                If Not N Is Nothing Then
                    tvwDocCats.SelectedItem = N
                    ChangeSelectedNode tvwDocCats.SelectedItem
                    SetupGridRecordSet rs_Docs.Fields("DocID").value
                End If
            End If
        End If
    End If

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLinkedDocs_RowColChange"
    Resume exit_sub
End Sub

Private Sub dbgLinkedDocs_SelChange(Cancel As Integer)
    Dim rpos As Long

    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLinkedDocs.GetBookmark(0), 0)

    If rpos >= abs_Start Then rs_Docs.AbsolutePosition = rpos

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLinkedDocs_SelChange"
    Resume exit_sub


End Sub

Private Sub dbgLinkedDocs_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer
    Dim j As Integer
    Dim RowsFetched As Integer
    Dim i As Long
    Dim NewPosition As Long
    Dim Bookmark As Variant

    'On Error GoTo err_handler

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
    dbgLinkedDocs.ApproxCount = MaxRow
exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLinkedDocs_UnboundReadDataEx"
    Resume exit_sub
End Sub

Private Sub Form_Initialize()
    Set mvarCurNode = Nothing
    mvarMode = C_MODE_EDIT
End Sub

Private Sub Form_Load()
    Dim sCap As String
    
    FontFormControls Me
    
    mvarLoading = True
    
    'On Error GoTo err_handler
    Screen.MousePointer = vbHourglass

    SetupTreeView
    EventFiredByGridClick = True
    SetupGridRecordSet

    cboSortOrder.AddItem "Sort by Hole", 0
    cboSortOrder.AddItem "Sort by Title", 1
    cboSortOrder.AddItem "Sort by Name", 2
    cboSortOrder.AddItem "Sort by Author", 3
        
    cboSortOrder.ListIndex = 1

    sCap = fraSourceView.Caption
    fraSourceView.Caption = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    
    sCap = optSourceView(0).Caption
    sCap = Mid(sCap, 1, InStr(sCap, "(S") - 1) & mvarSourceTitle & Mid(sCap, InStr(sCap, "(S") + 3)
    optSourceView(0).Caption = Mid(sCap, 1, InStr(sCap, "(I") - 1) & mvarSourceItem & Mid(sCap, InStr(sCap, "(I") + 3)
    

    If mvarSourceKeyId <> "" Then
        fraSourceView.Visible = True
    Else
        fraSourceView.Visible = False
    End If
    
    SetupButtons C_MODE_EDIT
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
exit_sub:
    mvarLoading = False
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
  
End Sub


Private Sub SetupTreeView()
Dim sSql As String
Dim rs As Recordset
Dim N As Node
Dim sOpenMode As String

    'On Error GoTo err_handler
    
    Set tvwDocCats.ImageList = ImageList1
    
    sSql = "SELECT P.CatId, P.CatSeqNo, P.CatName, " & _
           " MA.CatMainId, MA.CatMainName, MA.CatMainSeqNo, " & _
           " MI.CatMinorId , MI.CatMinorName, MI.CatMinorSeqNo, P.OpenAll " & _
           " FROM (LU_Doc_Cat_Primary P left join LU_Doc_Cat_main MA on P.CatId = MA.CatId) " & _
           "   LEFT JOIN LU_Doc_Cat_Minor MI on MA.CatMainId = MI.CatMainId " & _
           " ORDER BY P.CatSeqNo,MA.CatMainSeqNo,MI.CatMinorSeqNo"
    
    RWEB_Open
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    'Setup tree
    tvwDocCats.Nodes.Clear
    
    Set N = tvwDocCats.Nodes.Add(, , C_ROOT_NODE, "All Categories", C_IMAGE_CLOSED)
    N.ExpandedImage = C_IMAGE_OPEN
    N.Expanded = True
    N.Selected = True
    
    If Not mvarSourceKeyId = "" Then
        ChangeSelectedNode tvwDocCats.SelectedItem
    End If
    
    'Add all records to tree (use resume next to handle duplicates)
    rs.MoveFirst
    While Not rs.EOF
        
        'Add Primary Doc category
        On Error Resume Next
        
        sOpenMode = C_NODE_OPENHOLE
        If Not IsNull(rs.Fields("OpenAll").value) Then
            If rs.Fields("OpenAll").value <> 0 Then
               sOpenMode = C_NODE_OPENALL
            End If
        End If
        
        Set N = tvwDocCats.Nodes.Add(C_ROOT_NODE, tvwChild, C_NODE_PRIMARY & sOpenMode & rs.Fields("CatId").value, rs.Fields("CatName").value, C_IMAGE_CLOSED)
        N.ExpandedImage = C_IMAGE_OPEN
        'Add Main Category if any
        If Not IsNull(rs.Fields("CatMainId").value) Then
            Set N = tvwDocCats.Nodes.Add(C_NODE_PRIMARY & sOpenMode & rs.Fields("CatId").value, tvwChild, C_NODE_MAIN & sOpenMode & rs.Fields("CatMainId").value, rs.Fields("CatMainName").value, C_IMAGE_CLOSED)
            N.ExpandedImage = C_IMAGE_OPEN
            'Add Minor Category if any
            If Not IsNull(rs.Fields("CatMinorId").value) Then
                Set N = tvwDocCats.Nodes.Add(C_NODE_MAIN & sOpenMode & rs.Fields("CatMainId").value, tvwChild, C_NODE_MINOR & sOpenMode & rs.Fields("CatMinorId").value, rs.Fields("CatMinorName").value, C_IMAGE_CLOSED)
                N.ExpandedImage = C_IMAGE_OPEN
            End If
        End If
        'On Error GoTo err_handler
        
        rs.MoveNext
    Wend
    
exit_sub:
    RWEB_Close
    Set rs = Nothing
    Set N = Nothing
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".SetupTreeView"
    Resume exit_sub

End Sub


Private Sub Form_Terminate()
    Set mvarCurNode = Nothing
End Sub

Private Sub optSourceView_Click(index As Integer)
    Screen.MousePointer = vbHourglass
    EventFiredByGridClick = False
    SetupGridRecordSet
    Screen.MousePointer = vbDefault
End Sub


Private Sub tvwDocCats_DblClick()
    ChangeSelectedNode tvwDocCats.SelectedItem
End Sub

Private Sub ChangeSelectedNode(newnode As Node)
    If Not mvarCurNode Is Nothing Then
        mvarCurNode.Image = C_IMAGE_CLOSED
        mvarCurNode.ExpandedImage = C_IMAGE_OPEN
    End If
    Set mvarCurNode = newnode
    If Not mvarCurNode Is Nothing Then
        mvarCurNode.Image = C_IMAGE_CLOSED_SELECTED
        mvarCurNode.ExpandedImage = C_IMAGE_OPEN_SELECTED
    End If
End Sub


Private Sub tvwDocCats_NodeClick(ByVal Node As MSComctlLib.Node)
    Dim firstnode As Boolean
    On Error GoTo err_handler
    
    If mvarCurNode Is Nothing Then
        Set mvarCurNode = Node
        firstnode = True
    ElseIf mvarCurNode.Child Is Nothing Then
        mvarCurNode.Expanded = False
    End If
    If Node.Key <> mvarCurNode.Key Or firstnode Then
        ChangeSelectedNode tvwDocCats.SelectedItem
        EventFiredByGridClick = False
        SetupGridRecordSet
        If Not Node.Expanded Then Node.Expanded = True
    End If
    
    Set mvarCurNode = Node
    
exit_sub:
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".tvwDocCats_NodeClick"
    Resume exit_sub

End Sub

Private Function bWriteOK() As Boolean
    bWriteOK = modMain.bWriteOK And modMain.blnWriteLinkedDocument
End Function
