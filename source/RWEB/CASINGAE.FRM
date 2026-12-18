VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmCasingAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Casing/Hole record"
   ClientHeight    =   6510
   ClientLeft      =   2460
   ClientTop       =   2280
   ClientWidth     =   9840
   ControlBox      =   0   'False
   HelpContextID   =   43
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6510
   ScaleWidth      =   9840
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraFITInformation 
      Caption         =   "FIT Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1500
      Left            =   90
      TabIndex        =   33
      Top             =   4245
      Width           =   9645
      Begin VB.TextBox txtTestDepthTVDRT 
         Height          =   315
         Left            =   7080
         TabIndex        =   51
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtTestDepth 
         Height          =   315
         Left            =   7080
         TabIndex        =   39
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtIntegrityPressure 
         Height          =   315
         Left            =   2190
         TabIndex        =   35
         Top             =   240
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpDateTime 
         Height          =   315
         Left            =   7080
         TabIndex        =   41
         ToolTipText     =   "Tick checkbox to select date"
         Top             =   960
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         Format          =   66519043
         CurrentDate     =   36711
      End
      Begin TrueDBGrid80.TDBGrid dbTestType 
         Height          =   315
         Left            =   2190
         TabIndex        =   37
         Top             =   600
         Width           =   2415
         _ExtentX        =   4260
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
         Splits(0).RecordSelectorWidth=   953
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   15790320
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
      Begin MSComctlLib.Toolbar tbrTestDepthTVDRT 
         Height          =   390
         Left            =   8370
         TabIndex        =   52
         Top             =   570
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin VB.Label lblTestDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Test Depth (x MDRT)"
         Height          =   285
         Left            =   4680
         TabIndex        =   50
         Top             =   330
         Width           =   2295
      End
      Begin VB.Label lblDateTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Test Date / Time"
         Height          =   270
         Left            =   5130
         TabIndex        =   40
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label lblTestDepthTVDRT 
         Alignment       =   1  'Right Justify
         Caption         =   "Test Depth (x TVDRT)"
         Height          =   270
         Left            =   4680
         TabIndex        =   38
         Top             =   645
         Width           =   2295
      End
      Begin VB.Label lblTestType 
         Alignment       =   1  'Right Justify
         Caption         =   "Test Type"
         Height          =   270
         Left            =   300
         TabIndex        =   36
         Top             =   645
         Width           =   1785
      End
      Begin VB.Label lblIntegrityPressure 
         Alignment       =   1  'Right Justify
         Caption         =   "Integrity Test (x  EMW)"
         Height          =   270
         Left            =   30
         TabIndex        =   34
         Top             =   330
         Width           =   2055
      End
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   5055
      TabIndex        =   43
      Top             =   5925
      Width           =   1215
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "Add"
      Height          =   375
      Left            =   3675
      TabIndex        =   42
      Top             =   5925
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Casing Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   9645
      Begin VB.TextBox txtCasingComments 
         Height          =   735
         Left            =   2190
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         Top             =   3240
         Width           =   7245
      End
      Begin VB.TextBox txtHoleComments 
         Height          =   315
         Left            =   7020
         MaxLength       =   65
         TabIndex        =   22
         Top             =   1080
         Width           =   2415
      End
      Begin VB.CommandButton btnBitInfo 
         Caption         =   "Hole Data from Bit Run"
         Height          =   315
         Left            =   7350
         TabIndex        =   19
         Top             =   360
         Width           =   2085
      End
      Begin VB.TextBox txtTopDepthTVDRT 
         Height          =   315
         Left            =   2190
         TabIndex        =   6
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtTopDepth 
         Height          =   315
         Left            =   2190
         TabIndex        =   4
         Top             =   720
         Width           =   1215
      End
      Begin VB.CheckBox chkOpenHole 
         Alignment       =   1  'Right Justify
         Caption         =   "Open Hole"
         Height          =   195
         Left            =   6120
         TabIndex        =   18
         Top             =   420
         Width           =   1095
      End
      Begin VB.TextBox txtHoleDepthTVDRT 
         Height          =   315
         Left            =   7020
         TabIndex        =   26
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox txtShoe 
         Height          =   315
         Left            =   2190
         TabIndex        =   8
         Top             =   1440
         Width           =   1215
      End
      Begin VB.TextBox txtHoleDepth 
         Height          =   315
         Left            =   7020
         TabIndex        =   24
         Top             =   1440
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpCsgSetDateTime 
         Height          =   315
         Left            =   2190
         TabIndex        =   16
         ToolTipText     =   "Tick checkbox to select date"
         Top             =   2880
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         Format          =   66519043
         CurrentDate     =   36711
      End
      Begin VB.TextBox txtCasingThread 
         Height          =   315
         Left            =   7020
         TabIndex        =   32
         Top             =   2880
         Width           =   2415
      End
      Begin VB.TextBox txtHoleSize 
         Height          =   315
         Left            =   7020
         TabIndex        =   21
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtShoeTVDRT 
         Height          =   315
         Left            =   2190
         TabIndex        =   10
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox txtCasingGrade 
         Height          =   315
         Left            =   7020
         TabIndex        =   30
         Top             =   2520
         Width           =   2415
      End
      Begin VB.TextBox txtCasingOD 
         Height          =   315
         Left            =   2190
         TabIndex        =   12
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox txtCasingID 
         Height          =   315
         Left            =   2190
         TabIndex        =   14
         Top             =   2520
         Width           =   1215
      End
      Begin VB.TextBox txtWeight 
         Height          =   315
         Left            =   7020
         TabIndex        =   28
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox txtString 
         Height          =   315
         Left            =   2190
         TabIndex        =   2
         Top             =   360
         Width           =   2415
      End
      Begin MSComctlLib.Toolbar tbrInterpolateTopDepth 
         Height          =   390
         Left            =   3480
         TabIndex        =   45
         Top             =   1050
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar tbrShoeTVDRT 
         Height          =   390
         Left            =   3480
         TabIndex        =   46
         Top             =   1770
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar tbrHoleDepthTVDRT 
         Height          =   390
         Left            =   8310
         TabIndex        =   47
         Top             =   1770
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   195
         Left            =   510
         TabIndex        =   49
         Top             =   3300
         Width           =   1575
      End
      Begin VB.Label lblHoleComments 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Comments"
         Height          =   285
         Left            =   5175
         TabIndex        =   48
         Top             =   1110
         Width           =   1755
      End
      Begin VB.Label lblTopDepthTVDRT 
         Alignment       =   1  'Right Justify
         Caption         =   "Top Depth (x TVDRT)"
         Height          =   285
         Left            =   270
         TabIndex        =   5
         Top             =   1125
         Width           =   1815
      End
      Begin VB.Label lblTopDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Top Depth (x MDRT)"
         Height          =   285
         Left            =   270
         TabIndex        =   3
         Top             =   765
         Width           =   1815
      End
      Begin VB.Label lblHoleDepthTVDRT 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Depth (x TVDRT)"
         Height          =   285
         Left            =   5040
         TabIndex        =   25
         Top             =   1845
         Width           =   1875
      End
      Begin VB.Label lblShoe 
         Alignment       =   1  'Right Justify
         Caption         =   "Shoe Depth (x MDRT)"
         Height          =   285
         Left            =   270
         TabIndex        =   7
         Top             =   1485
         Width           =   1815
      End
      Begin VB.Label lblHoleDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Depth (x MDRT)"
         Height          =   285
         Left            =   5040
         TabIndex        =   23
         Top             =   1485
         Width           =   1875
      End
      Begin VB.Label lblCasingThread 
         Alignment       =   1  'Right Justify
         Caption         =   "Thread Type"
         Height          =   285
         Left            =   5700
         TabIndex        =   31
         Top             =   2925
         Width           =   1215
      End
      Begin VB.Label lblCsgSetDateTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing Set Date / Time"
         Height          =   285
         Left            =   270
         TabIndex        =   15
         Top             =   2925
         Width           =   1815
      End
      Begin VB.Label lblHoleSize 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Size (x)"
         Height          =   285
         Left            =   5160
         TabIndex        =   20
         Top             =   765
         Width           =   1755
      End
      Begin VB.Label lblShoeTVDRT 
         Alignment       =   1  'Right Justify
         Caption         =   "Shoe Depth (x TVDRT)"
         Height          =   285
         Left            =   270
         TabIndex        =   9
         Top             =   1845
         Width           =   1815
      End
      Begin VB.Label lblCasingGrade 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing Grade"
         Height          =   285
         Left            =   5700
         TabIndex        =   29
         Top             =   2565
         Width           =   1215
      End
      Begin VB.Label lblCasingOD 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing OD (x)"
         Height          =   285
         Left            =   870
         TabIndex        =   11
         Top             =   2205
         Width           =   1215
      End
      Begin VB.Label lblCasingID 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing ID (x)"
         Height          =   285
         Left            =   870
         TabIndex        =   13
         Top             =   2565
         Width           =   1215
      End
      Begin VB.Label lblWeight 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing Weight (x)"
         Height          =   285
         Left            =   4980
         TabIndex        =   27
         Top             =   2205
         Width           =   1935
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing String"
         Height          =   285
         Left            =   870
         TabIndex        =   1
         Top             =   405
         Width           =   1215
      End
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Well :"
      Height          =   375
      Left            =   360
      TabIndex        =   44
      Top             =   960
      Width           =   495
   End
End
Attribute VB_Name = "frmCasingAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 43
Option Explicit


' Private
Dim isAdd As Boolean
Dim iActionx As Integer
Dim ThisModule As String
Dim cu As UOM

'20151008 Erwin
'Modify by Erwin , 8 Oktober 2015
'Show CasingID, CasingOD, HoleSize in fraction

'20151008 Erwin
'Show CasingID, CasingOD, HoleSize in fraction

'20151008 Erwin
'Remark by Erwin

' Public
' Return value = {OK,CANCEL}
Public Retval As Integer

' Casing information
Public sString As String
Public fShoe As Variant
Public fShoeTVDRT As Variant
Public fWeight As Variant
Public fCasingID As Variant
Public fCasingOD As Variant
Public fHoleSize As Variant
Public fHoleDepth As Variant
Public fHoleDepthTVDRT As Variant
Public sCasingGrade As String
Public sCasingThread As String
Public fIntegrityPressure As Variant
Public fTestDepth As Variant
Public fTestDepthTVDRT As Variant
Public sTestType As Variant
Public dTestDate As Variant   'need to be able to assign null
Public dCsgSetDate As Variant 'for use with DTPicker control

Public bOpenHole As Boolean
Public fCasingTopDepth As Variant
Public fCasingTopDepthTVDRT As Variant

Public sHoleComments As String
Public sCasingComments As String

Dim xTestType As XArrayDB
Dim bInitilised As Boolean


Public Sub InitialiseAdd()
    
    On Error GoTo err_handler
    
    Dim i As Integer
 
   bInitilised = False
   
    ' We're adding a new casing
    Retval = ok
    isAdd = True
    btnAction.Caption = "&Add"
    'iActionx = btnAction.left
    btnCancel.Visible = True
    
    frmCasingAddEdit.Caption = "Add New Casing Record"
    
    ' Display the initial information on the form
    txtString.Text = "New Casing"   'Default
    txtShoe.Text = ""
    txtShoeTVDRT.Text = ""
    txtWeight.Text = ""
    txtCasingID.Text = ""
    txtCasingOD.Text = ""
    txtHoleSize.Text = ""
    txtHoleDepth.Text = ""
    txtHoleDepthTVDRT.Text = ""
    txtCasingGrade.Text = ""
    txtCasingThread.Text = ""
    txtIntegrityPressure.Text = ""
    txtTestDepth.Text = ""
    txtTestDepthTVDRT.Text = ""
    'cboTestType.ListIndex = -1
    dtpDateTime.value = Now 'Date
    dtpCsgSetDateTime.value = Now 'Date
    'xCentre Me
    
    chkOpenHole.value = vbUnchecked
    txtTopDepth.Text = ""
    txtTopDepthTVDRT.Text = ""
    
    Set xTestType = New XArrayDB
    xTestType.ReDim 0, 0, 0, 0
    Set dbTestType.Array = xTestType
    dbTestType.ReBind 'fresh
    ControlsChanged Me, True

   Call GetBitRunDepthDetails("")
   
exit_sub:
   bInitilised = True
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".InitialiseAdd"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub


Private Sub GetBitRunDepthDetails(ByVal sBitRunID As String)
Dim ors As ADODB.Recordset
Dim sSql As String

   On Error GoTo err_handler
   
   sSql = "SELECT DepthOut,BitSize FROM BitRunData"
   If sBitRunID = "" Then
      sSql = sSql & " WHERE Hole_ID = " & SqlChar(Current.Well.HoleID)
      sSql = sSql & " ORDER BY DepthOut DESC,BitRunNo DESC "
   Else
      sSql = sSql & " WHERE BitRun_ID = " & SqlChar(sBitRunID)
   End If
   
   RWEB_Open
   Set ors = New ADODB.Recordset
   ors.CursorLocation = adUseClient
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         If Not IsNull(ors.fields("DepthOut").value) Then
            fHoleDepth = cu.getX("Well_Casing_Table", "Hole_Depth", ors.fields("DepthOut").value)
            txtHoleDepth.Text = Format(fHoleDepth, "0.0")
         End If
         
         If Not IsNull(ors.fields("BitSize").value) Then
            fHoleSize = cu.getX("Well_Casing_Table", "Hole_Size", ors.fields("BitSize").value)
            If cu.Label("Well_Casing_Table", "Hole_Size") = "mm" Then
               txtHoleSize.Text = Format(fHoleSize, "0")
            Else
               txtHoleSize.Text = Format(fHoleSize, "0.000")
            End If
         End If
      End If
   End If
   
exit_sub:
   ReleaseObject ors
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetBitRunDepthDetails()"
   Resume exit_sub
End Sub


Public Sub InitialiseEdit()

    Dim i As Long
    Dim stbl As String
    Dim strfCasingID As String
    Dim dblfCasingID As Double
    Dim strfCasingOD As String
    Dim dblfCasingOD As Double
    Dim strfHoleSize As String
    Dim dblfHoleSize As Double
    
    On Error GoTo err_handler

   bInitilised = False

    ' We're editing an existing casing
    stbl = "Well_Casing_Table"
    Retval = ok
    isAdd = False
    btnAction.Caption = "&OK"
    'iActionx = btnAction.left
    'btnAction.left = (frmCasingAddEdit.width - btnAction.width) / 2
    btnCancel.Visible = True
    frmCasingAddEdit.Caption = "Edit Existing Casing Record"
    
  ' Display the initial information on the form
    txtString.Text = sString
    
    txtTopDepth.Text = IIf(IsNull(fCasingTopDepth), "", Format(fCasingTopDepth, "0.0"))
    txtTopDepthTVDRT.Text = IIf(IsNull(fCasingTopDepthTVDRT), "", Format(fCasingTopDepthTVDRT, "0.0"))
    txtShoe.Text = IIf(IsNull(fShoe), "", Format(fShoe, "0.0"))
    
    txtShoeTVDRT.Text = IIf(IsNull(fShoeTVDRT), "", Format(fShoeTVDRT, "0.0"))
    
    txtWeight.Text = IIf(IsNull(fWeight), "", Format(fWeight, "0.00"))
    '20151008 Erwin
    'Modify by Erwin , 8 Oktober 2015
    'Show CasingID, CasingOD, HoleSize in fraction
    'txtCasingID.Text = IIf(IsNull(fCasingID), "", _
      IIf(cu.Label(stbl, "Casing_ID") = "mm", Format(fCasingID, "0"), Format(fCasingID, "0.000")))
    
    'txtCasingOD.Text = IIf(IsNull(fCasingOD), "", _
      IIf(cu.Label(stbl, "Casing_OD") = "mm", Format(fCasingOD, "0"), Format(fCasingOD, "0.000")))
      
    'txtHoleSize.Text = IIf(IsNull(fHoleSize), "", _
      IIf(cu.Label(stbl, "Hole_Size") = "mm", Format(fHoleSize, "0"), Format(fHoleSize, "0.000")))
      
    If (IsNull(fCasingID)) Then
      strfCasingID = ""
    Else
      dblfCasingID = CDbl(fCasingID)
      strfCasingID = DoubleToFraction(dblfCasingID)
    End If
      
    txtCasingID.Text = strfCasingID
    
    If (IsNull(fCasingOD)) Then
      strfCasingOD = ""
    Else
      dblfCasingOD = CDbl(fCasingOD)
      strfCasingOD = DoubleToFraction(dblfCasingOD)
    End If
    
    txtCasingOD.Text = strfCasingOD
      
    If (IsNull(fHoleSize)) Then
      strfHoleSize = ""
    Else
      dblfHoleSize = CDbl(fHoleSize)
      strfHoleSize = DoubleToFraction(dblfHoleSize)
    End If
      
    txtHoleSize.Text = strfHoleSize
      
    txtHoleDepth.Text = IIf(IsNull(fHoleDepth), "", Format(fHoleDepth, "0.0"))
    
    txtHoleDepthTVDRT.Text = IIf(IsNull(fHoleDepthTVDRT), "", Format(fHoleDepthTVDRT, "0.0"))
    
    txtCasingGrade.Text = "" & sCasingGrade
    txtCasingThread.Text = sCasingThread
    
    txtIntegrityPressure.Text = IIf(IsNull(fIntegrityPressure), "", Format(fIntegrityPressure, "0.00"))
    
    txtTestDepth.Text = IIf(IsNull(fTestDepth), "", Format(fTestDepth, "0.0"))
    
    txtTestDepthTVDRT.Text = IIf(IsNull(fTestDepthTVDRT), "", Format(fTestDepthTVDRT, "0.0"))
    
    txtCasingComments.Text = IIf(IsNull(sCasingComments), "", sCasingComments)
   
    txtHoleComments.Text = IIf(IsNull(sHoleComments), "", sHoleComments)
   
   ' If Not IsNull(sTestType) Then
   '   For i = 0 To cboTestType.ListCount - 1
   '     If cboTestType.Column(0, i) = sTestType Then
   '       cboTestType.ListIndex = i
   '       Exit For
   '     End If
   '   Next
   ' End If
    
    Set xTestType = New XArrayDB
    xTestType.ReDim 0, 0, 0, 0
    xTestType(xTestType.LowerBound(1), 0) = sTestType
    Set dbTestType.Array = xTestType
    dbTestType.ReBind 'fresh
    
    'dtpDateTime.Value = IIf(IsNull(dTestDate), Empty, dTestDate)
    'dtpCsgSetDateTime.Value = IIf(IsNull(dCsgSetDate), Empty, dCsgSetDate)
    
    If Not IsNull(dTestDate) Then
      dtpDateTime.value = dTestDate
    Else
      dtpDateTime.value = Now
      dtpDateTime.value = Null
    End If
    
    If Not IsNull(dCsgSetDate) Then
      dtpCsgSetDateTime.value = dCsgSetDate
    Else
      dtpCsgSetDateTime.value = Now
      dtpCsgSetDateTime.value = Null
    End If
    
   If bOpenHole Then
      chkOpenHole.value = vbChecked
   End If
   
   If bOpenHole And bWriteOK And modMain.blnWriteWellMaint Then
   
      txtString.Locked = True
   
      dtpCsgSetDateTime.value = Now
      dtpCsgSetDateTime.value = Null
      dtpCsgSetDateTime.Enabled = False
      
      dtpDateTime.value = Now
      dtpDateTime.value = Null
      dtpDateTime.Enabled = False
      
      txtTopDepth.Enabled = False
      txtTopDepthTVDRT.Enabled = False
      txtShoe.Enabled = False
      txtShoeTVDRT.Enabled = False
      txtCasingGrade.Enabled = False
      txtCasingID.Enabled = False
      txtCasingOD.Enabled = False
      txtTestDepth.Enabled = False
      txtCasingThread.Enabled = False
      txtIntegrityPressure.Enabled = False
      txtWeight.Enabled = False
      
      dbTestType.Enabled = False
   
      fraFITInformation.Enabled = False
      
      txtString.BackColor = vb3DFace
      txtTopDepth.BackColor = vb3DFace
      txtTopDepthTVDRT.BackColor = vb3DFace
      txtShoe.BackColor = vb3DFace
      txtShoeTVDRT.BackColor = vb3DFace
      txtCasingGrade.BackColor = vb3DFace
      txtCasingID.BackColor = vb3DFace
      txtCasingOD.BackColor = vb3DFace
      txtTestDepth.BackColor = vb3DFace
      txtCasingThread.BackColor = vb3DFace
      txtIntegrityPressure.BackColor = vb3DFace
      txtWeight.BackColor = vb3DFace
   
      dbTestType.BackColor = vb3DFace
   
      lblTopDepth.Enabled = False
      lblTopDepthTVDRT.Enabled = False
      lblShoe.Enabled = False
      lblShoeTVDRT.Enabled = False
      lblCasingGrade.Enabled = False
      lblCasingID.Enabled = False
      lblCasingOD.Enabled = False
      lblTestDepth.Enabled = False
      lblCasingThread.Enabled = False
      lblIntegrityPressure.Enabled = False
      lblWeight.Enabled = False
      lblTestType.Enabled = False
      lblDateTime.Enabled = False
      lblCsgSetDateTime.Enabled = False
   End If
   
    ControlsChanged Me, False
    
   LockFormControls Me, "EDITWELL"
   btnCancel.Enabled = True
   
exit_sub:
   bInitilised = True
   Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".InitialiseEdit"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
        
Resume Next
End Sub

Private Function ValidateCasing() As String

    Dim i As Long

    On Error GoTo err_handler
    
    ' Casing Validation goes here
    ValidateCasing = ""
    
   If chkOpenHole.value <> vbChecked Then
       ' Mandatory fields
       If Not (Len(txtString.Text) > 0) Then
           ValidateCasing = "String" & VMANDATORY
           Call MoveToTextBox(txtString)
           
       ElseIf Not (Len(txtShoe.Text) > 0) Then
            ValidateCasing = "Shoe" & VMANDATORY
            Call MoveToTextBox(txtShoe)
           
'       ElseIf Not (Len(txtWeight.Text) > 0) Then
'            ValidateCasing = "Weight" & VMANDATORY
'            Call MoveToTextBox(txtWeight)
           
'       ElseIf Not (Len(txtCasingID.Text) > 0) Then
'            ValidateCasing = "Casing_ID" & VMANDATORY
'            Call MoveToTextBox(txtCasingID)
           
'       ElseIf Not (Len(txtCasingOD.Text) > 0) Then
'            ValidateCasing = "Casing_OD" & VMANDATORY
'            Call MoveToTextBox(txtCasingOD)
           
'       ElseIf Not (Len(txtHoleSize.Text) > 0) Then
'           ValidateCasing = "Hole_Size" & VMANDATORY
'           Call MoveToTextBox(txtHoleSize)
           
           
     ' Double fields contain numeric info only
       ElseIf Not (IsValidDouble(txtTopDepth.Text)) Then
           ValidateCasing = "Top Depth (MD)" & VNOTDOUBLE
           Call MoveToTextBox(txtTopDepth)
       
       ElseIf Not (IsValidDouble(txtTopDepthTVDRT.Text)) Then
           ValidateCasing = "Top Depth (TVDRT)" & VNOTDOUBLE
           Call MoveToTextBox(txtTopDepthTVDRT)
       
       ElseIf Not (IsValidDouble(txtShoe.Text)) Then
           ValidateCasing = "Shoe Depth (MD)" & VNOTDOUBLE
           Call MoveToTextBox(txtShoe)
   
       ElseIf Not (IsValidDouble(txtShoeTVDRT.Text)) Then
           ValidateCasing = "Shoe Depth (TVDRT)" & VNOTDOUBLE
           Call MoveToTextBox(txtShoeTVDRT)
           
       ElseIf Not (IsValidDouble(txtWeight.Text)) Then
           ValidateCasing = "Weight" & VNOTDOUBLE
           Call MoveToTextBox(txtWeight)
       '20151008 Erwin
       'Remark by Erwin
       
       'ElseIf Not (IsValidDouble(txtCasingID.Text)) Then
       '    ValidateCasing = "Casing_ID" & VNOTDOUBLE
       '    Call MoveToTextBox(txtCasingID)
           
       'ElseIf Not (IsValidDouble(txtCasingOD.Text)) Then
       '    ValidateCasing = "Casing_OD" & VNOTDOUBLE
       '    Call MoveToTextBox(txtCasingOD)
           
       'ElseIf Not (IsValidDouble(txtHoleSize.Text)) Then
       '    ValidateCasing = "Hole Size" & VNOTDOUBLE
       '    Call MoveToTextBox(txtHoleSize)
       
       ElseIf Not (IsValidDouble(txtHoleDepth.Text)) Then
           ValidateCasing = "Hole Depth" & VNOTDOUBLE
           Call MoveToTextBox(txtHoleDepth)
           
       ElseIf Not (IsValidDouble(txtHoleDepthTVDRT.Text)) Then
           ValidateCasing = "Hole Depth TVDRT" & VNOTDOUBLE
           Call MoveToTextBox(txtHoleDepth)
       
       ElseIf Not (IsValidDouble(txtIntegrityPressure.Text)) Then
           ValidateCasing = "Integrity EMW" & VNOTDOUBLE
           Call MoveToTextBox(txtIntegrityPressure)
       
       ElseIf Not (IsValidDouble(txtTestDepth.Text)) Then
           ValidateCasing = "Test_Depth" & VNOTDOUBLE
           Call MoveToTextBox(txtTestDepth)
           
       ElseIf Not (IsValidDouble(txtTestDepthTVDRT.Text)) Then
           ValidateCasing = "Test Depth TVDRT" & VNOTDOUBLE
           Call MoveToTextBox(txtTestDepthTVDRT)
      
       End If
   
      '
      '   Test Casing Shoe Depth is not above Sidetrack kick-off depth
      '
      If UBound(ParentHoles, 2) > 0 Then
         For i = 1 To UBound(ParentHoles, 2)
            If Current.Well.HoleID = ParentHoles(3, i) Then
               If val(txtShoe.Text) < ParentHoles(2, i) Then
                  ValidateCasing = "Shoe cannot be above kick-off depth, of " _
                  & Trim(Str(ParentHoles(2, i)))
                  Call MoveToTextBox(txtShoe)
                  Exit For
               End If
            End If
         Next
      End If
   Else
      'Mandatory fields
'      If Not (Len(txtHoleSize.Text) > 0) Then
'         ValidateCasing = "Hole_Size" & VMANDATORY
'         Call MoveToTextBox(txtHoleSize)
      
      'Double fields contain numeric info only
      If Not (IsValidDouble(txtHoleSize.Text)) Then
         ValidateCasing = "Hole Size" & VNOTDOUBLE
         Call MoveToTextBox(txtHoleSize)
      
      ElseIf Not (IsValidDouble(txtHoleDepth.Text)) Then
         ValidateCasing = "Hole Depth" & VNOTDOUBLE
         Call MoveToTextBox(txtHoleDepth)
      
      ElseIf Not (IsValidDouble(txtHoleDepthTVDRT.Text)) Then
         ValidateCasing = "Hole Depth TVDRT" & VNOTDOUBLE
         Call MoveToTextBox(txtHoleDepth)
      End If
   End If
   
exit_function:
  Exit Function
  
err_handler:
    ThisModule = Me.Name & ".ValidateCasing"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_function
        
End Function

Private Sub btnAction_Click()
    On Error GoTo err_handler
    
    Dim sError As String
    Dim strfCasingID As String
    Dim dblfCasingID As Double
    Dim strfCasingOD As String
    Dim dblfCasingOD As Double
    Dim strfHoleSize As String
    Dim dblfHoleSize As Double
    
    ' Validate this information
    sError = ValidateCasing()
    
    If Len(sError) = 0 Then
        ' No validation errors
        sString = Trim(txtString.Text)
        fCasingTopDepth = IIf(Len(Trim(txtTopDepth.Text)) > 0, txtTopDepth.Text, Null)
        fCasingTopDepthTVDRT = IIf(Len(Trim(txtTopDepthTVDRT.Text)) > 0, txtTopDepthTVDRT.Text, Null)
        fShoe = IIf(Len(Trim(txtShoe.Text)) > 0, txtShoe.Text, Null)
        fShoeTVDRT = IIf(Len(Trim(txtShoeTVDRT.Text)) > 0, txtShoeTVDRT.Text, Null)
        fWeight = IIf(Len(Trim(txtWeight.Text)) > 0, txtWeight.Text, Null)
        '20151008 Erwin
        'Show CasingID, CasingOD, HoleSize in fraction
        fCasingID = IIf(Len(Trim(txtCasingID.Text)) > 0, txtCasingID.Text, Null)
        If (Not (IsNull(fCasingID))) Then
            strfCasingID = CStr(fCasingID)
            fCasingID = CStr(FractionToDouble(strfCasingID))
        End If
        fCasingOD = IIf(Len(Trim(txtCasingOD.Text)) > 0, txtCasingOD.Text, Null)
        If (Not (IsNull(fCasingOD))) Then
            strfCasingOD = CStr(fCasingOD)
            fCasingOD = CStr(FractionToDouble(strfCasingOD))
        End If
        fHoleSize = IIf(Len(Trim(txtHoleSize.Text)) > 0, txtHoleSize.Text, Null)
        If (Not (IsNull(fHoleSize))) Then
            strfHoleSize = CStr(fHoleSize)
            fHoleSize = CStr(FractionToDouble(strfHoleSize))
        End If
        fHoleDepth = IIf(Len(Trim(txtHoleDepth.Text)) > 0, txtHoleDepth.Text, Null)
        fHoleDepthTVDRT = IIf(Len(Trim(txtHoleDepthTVDRT.Text)) > 0, txtHoleDepthTVDRT.Text, Null)
        sCasingGrade = Trim(txtCasingGrade.Text)
        sCasingThread = Trim(txtCasingThread.Text)
        fIntegrityPressure = IIf(Len(Trim(txtIntegrityPressure.Text)) > 0, txtIntegrityPressure.Text, Null)
        fTestDepth = IIf(Len(Trim(txtTestDepth.Text)) > 0, txtTestDepth.Text, Null)
        fTestDepthTVDRT = IIf(Len(Trim(txtTestDepthTVDRT.Text)) > 0, txtTestDepthTVDRT.Text, Null)
        dTestDate = dtpDateTime.value
        dCsgSetDate = dtpCsgSetDateTime.value
        
        'If cboTestType.ListIndex >= 0 Then
        '    sTestType = cboTestType.Column(0, cboTestType.ListIndex)
        'End If
        'If dbTestType.Columns(0).Value <> "" Then
            sTestType = dbTestType.Columns(0).value
        'End If
        
        bOpenHole = (chkOpenHole.value = vbChecked)
      ' Tell the calling function everything is hunky dory
        
        sCasingComments = Trim(txtCasingComments.Text)
        sHoleComments = Trim(txtHoleComments.Text)
        
        Retval = ok
        Hide
        
    Else
        MsgBox (VERRORMSG & sError)
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnAction_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
        
End Sub


Private Sub btnBitInfo_Click()
Dim oBitSelect As frmBitRunSelect

   On Error GoTo err_handler
   Set oBitSelect = New frmBitRunSelect
   oBitSelect.Show vbModal, Me
   
   If oBitSelect.RetOK = True Then
      Call GetBitRunDepthDetails(oBitSelect.BitRunID)
   End If
   
exit_sub:
   ReleaseObject oBitSelect
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnBitInfo_Click()"
   Resume exit_sub
End Sub

Private Sub btnCancel_Click()
    Retval = Cancel
    'btnAction.left = iActionx
    Hide
End Sub
Private Sub cmbTestType_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub chkOpenHole_Click()
Dim lBackColor As Long
Dim bEnabled As Boolean

   If Not bInitilised Then
      Exit Sub
   End If

   If chkOpenHole.value = vbChecked Then
      lBackColor = vb3DFace
      txtString.Text = "OPEN HOLE"
      bEnabled = False
   Else
      lBackColor = vbWindowBackground
      bEnabled = True
   End If
   
   txtString.Locked = Not bEnabled

   dtpCsgSetDateTime.Enabled = bEnabled
   
   dtpDateTime.Enabled = bEnabled
   
   txtTopDepth.Enabled = bEnabled
   txtTopDepthTVDRT.Enabled = bEnabled
   txtShoe.Enabled = bEnabled
   txtShoeTVDRT.Enabled = bEnabled
   txtCasingGrade.Enabled = bEnabled
   txtCasingID.Enabled = bEnabled
   txtCasingOD.Enabled = bEnabled
   txtTestDepth.Enabled = bEnabled
   txtCasingThread.Enabled = bEnabled
   txtIntegrityPressure.Enabled = bEnabled
   txtWeight.Enabled = bEnabled
   
   dbTestType.Enabled = bEnabled
   fraFITInformation.Enabled = bEnabled
   
   txtString.BackColor = lBackColor
   txtTopDepth.BackColor = lBackColor
   txtTopDepthTVDRT.BackColor = lBackColor
   txtShoe.BackColor = lBackColor
   txtShoeTVDRT.BackColor = lBackColor
   txtCasingGrade.BackColor = lBackColor
   txtCasingID.BackColor = lBackColor
   txtCasingOD.BackColor = lBackColor
   txtTestDepth.BackColor = lBackColor
   txtCasingThread.BackColor = lBackColor
   txtIntegrityPressure.BackColor = lBackColor
   txtWeight.BackColor = lBackColor

   dbTestType.BackColor = lBackColor
   
   lblTopDepth.Enabled = bEnabled
   lblTopDepthTVDRT.Enabled = bEnabled
   lblShoe.Enabled = bEnabled
   lblShoeTVDRT.Enabled = bEnabled
   lblCasingGrade.Enabled = bEnabled
   lblCasingID.Enabled = bEnabled
   lblCasingOD.Enabled = bEnabled
   lblTestDepth.Enabled = bEnabled
   lblCasingThread.Enabled = bEnabled
   lblIntegrityPressure.Enabled = bEnabled
   lblWeight.Enabled = bEnabled
   lblTestType.Enabled = bEnabled
   lblDateTime.Enabled = bEnabled
   lblCsgSetDateTime.Enabled = bEnabled
   
   If Not bEnabled Then
      dtpCsgSetDateTime.value = Now
      dtpCsgSetDateTime.value = Null
   
      dtpDateTime.value = Now
      dtpDateTime.value = Null
   
      txtTopDepth.Text = ""
      txtTopDepthTVDRT.Text = ""
      txtShoe.Text = ""
      txtShoeTVDRT.Text = ""
      txtCasingGrade.Text = ""
      txtCasingID.Text = ""
      txtCasingOD.Text = ""
      txtTestDepth.Text = ""
      txtCasingThread.Text = ""
      txtIntegrityPressure.Text = ""
      txtWeight.Text = ""
      
      dbTestType.Text = ""
   End If
   
End Sub

Private Sub dbTestType_Change()
    dbTestType.DataChanged = True
End Sub

Private Sub dtpCsgSetDateTime_Change()
    dtpCsgSetDateTime.DataChanged = True
End Sub

Private Sub dtpCsgSetDateTime_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
 ' reset field to original value
    Case 27
      dtpCsgSetDateTime.value = dCsgSetDate
    Case 13
      SendKeys "{TAB}"
    Case Else
      Exit Sub
  End Select
End Sub



Private Sub dtpDateTime_Change()
    dtpDateTime.DataChanged = True
End Sub

Private Sub Form_Activate()
'  txtString.SetFocus
End Sub


Private Sub Form_Load()
  
Dim sSql As String
Dim rs_Integrity As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem
Dim ors As ADODB.Recordset

   FontFormControls Me
   
   Retval = Cancel
   
   On Error Resume Next
   tbrInterpolateTopDepth.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateTopDepth.Buttons(1).Image = 1
   'tbrInterpolateTopDepth.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   tbrShoeTVDRT.ImageList = mdiGeois.imlInterpolate
   tbrShoeTVDRT.Buttons(1).Image = 1
   'tbrShoeTVDRT.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   tbrHoleDepthTVDRT.ImageList = mdiGeois.imlInterpolate
   tbrHoleDepthTVDRT.Buttons(1).Image = 1
   'tbrHoleDepthTVDRT.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   tbrTestDepthTVDRT.ImageList = mdiGeois.imlInterpolate
   tbrTestDepthTVDRT.Buttons(1).Image = 1
   'tbrHoleDepthTVDRT.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   On Error GoTo err_handler
   
   Set cu = frmWellEdit.cu

   btnBitInfo.Enabled = False
   
   sSql = "SELECT COUNT (*) FROM BitRunData " _
      & " WHERE Hole_ID = " & SqlChar(Current.Well.HoleID)
     
   Set ors = New ADODB.Recordset
   ors.CursorLocation = adUseClient
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close

   
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         If Not IsNull(ors.fields(0).value) Then
            If ors.fields(0).value <> 0 Then
               btnBitInfo.Enabled = True
            End If
         End If
      End If
   End If
   ReleaseObject ors

' Set up the Integrity Combo-Dropdown List box.
  sSql = "SELECT Test_Type_Code, Test_Type FROM LU_IntegrityCodeTable" _
    & " Where DataSourceID = " & SqlChar(Cur_DataSource) & "ORDER BY [Seq]"
    
' Set db = OpenDatabase(sdbpathname)
' Set rs_Integrity = db.OpenRecordset(sSQL, dbOpenForwardOnly)
  Set rs_Integrity = New ADODB.Recordset
  rs_Integrity.CursorLocation = adUseClient
  RWEB_Open
  rs_Integrity.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs_Integrity.ActiveConnection = Nothing
  RWEB_Close
  
  'cboTestType.Clear
  'If rs_Integrity.RecordCount > 0 Then
  '  cboTestType.Column() = rs_Integrity.GetRows
  'End If
  InitGridCombo dbTestType
  
  dbTestType.Columns(0).ValueItems.Clear
  Set cItem = New TrueDBGrid80.ValueItem
  If rs_Integrity.RecordCount > 0 Then
    rs_Integrity.MoveFirst
    Do While Not rs_Integrity.EOF
        cItem.value = rs_Integrity!Test_Type_Code
        cItem.DisplayValue = rs_Integrity!Test_Type
        dbTestType.Columns(0).ValueItems.Add cItem
        rs_Integrity.MoveNext
    Loop
  End If
  
  rs_Integrity.Close
  ReleaseObject rs_Integrity
  
  
' db.Close
' Set db = Nothing
  
  dtpCsgSetDateTime.CustomFormat = "dd-MMM-yyyy HH:mm"
  dtpCsgSetDateTime.Format = dtpCustom
  dtpDateTime.CustomFormat = "dd-MMM-yyyy HH:mm"
  dtpDateTime.Format = dtpCustom
  
  'xCentre Me
  
exit_sub:
   ReleaseObject ors
   ReleaseObject rs_Integrity
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Unload"
   Resume Next 'exit_sub
  
End Sub




Private Sub tbrHoleDepthTVDRT_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtHoleDepth.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtHoleDepth.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtHoleDepthTVDRT.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrInterpolateTopDepth_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtTopDepth.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtTopDepth.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtTopDepthTVDRT.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrShoeTVDRT_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtShoe.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtShoe.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtShoeTVDRT.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrTestDepthTVDRT_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtTestDepth.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtTestDepth.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtTestDepthTVDRT.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub txtCasingGrade_GotFocus()
  Call SelectText(txtCasingGrade)
End Sub


Private Sub txtCasingID_GotFocus()
    Call SelectText(txtCasingID)
End Sub

Private Sub txtCasingID_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtCasingID, 6)
  End Select

End Sub


Private Sub txtCasingOD_GotFocus()
  Call SelectText(txtCasingOD)
End Sub

Private Sub txtCasingOD_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtCasingOD, 6)
  End Select
    
End Sub

Private Sub txtCasingGrade_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtCasingGrade, 25)
  End Select
    
End Sub

Private Sub txtCasingThread_GotFocus()
Call SelectText(txtCasingThread)

End Sub

Private Sub txtCasingThread_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtCasingThread, 25)
  End Select
    
End Sub

Private Sub txtHoleDepth_GotFocus()
    Call SelectText(txtHoleDepth)
End Sub


Private Sub txtHoleDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtHoleDepth, 6)
  End Select
End Sub

Private Sub txtHoleSize_GotFocus()
  Call SelectText(txtHoleSize)
End Sub

Private Sub txtHoleSize_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtHoleSize, 6)
  End Select
    
End Sub


Private Sub txtIntegrityPressure_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub txtShoe_GotFocus()
    Call SelectText(txtShoe)
End Sub

Private Sub txtShoe_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtShoe, 6)
  End Select
    
End Sub

Private Sub txtShoeTVDRT_GotFocus()
    Call SelectText(txtShoeTVDRT)
End Sub

Private Sub txtShoeTVDRT_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtShoeTVDRT, 6)
  End Select
    
End Sub

Private Sub txtString_GotFocus()
    Call SelectText(txtString)
End Sub

Private Sub txtString_KeyPress(KeyAscii As Integer)
   
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtString, 49)
  End Select
    
    

End Sub






Private Sub txtTestDepth_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub


Private Sub txtTopDepth_GotFocus()
    Call SelectText(txtTopDepth)
End Sub


Private Sub txtTopDepth_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtShoe, 6)
  End Select
End Sub

Private Sub txtTopDepthTVDRT_GotFocus()
    Call SelectText(txtTopDepthTVDRT)
End Sub

Private Sub txtTopDepthTVDRT_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtShoe, 6)
  End Select
End Sub

Private Sub txtWeight_GotFocus()
    Call SelectText(txtWeight)
End Sub

Private Sub txtWeight_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtWeight, 6)
  End Select
    
End Sub


