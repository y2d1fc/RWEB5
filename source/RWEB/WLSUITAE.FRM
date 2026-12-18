VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmLoggingSuiteAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Logging Add/ Edit"
   ClientHeight    =   7140
   ClientLeft      =   930
   ClientTop       =   2475
   ClientWidth     =   9630
   ControlBox      =   0   'False
   HelpContextID   =   41
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7140
   ScaleWidth      =   9630
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame4 
      Caption         =   "Comments"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   4905
      TabIndex        =   55
      Top             =   5445
      Width           =   4575
      Begin VB.TextBox txtComments 
         Height          =   615
         Left            =   360
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   56
         Top             =   240
         Width           =   3975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Hole Problems"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   105
      TabIndex        =   53
      Top             =   5445
      Width           =   4695
      Begin VB.TextBox txtHoleProblems 
         Height          =   615
         Left            =   360
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   54
         Top             =   240
         Width           =   3735
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4965
      TabIndex        =   58
      Top             =   6630
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   3540
      TabIndex        =   57
      Top             =   6630
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Hole Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3405
      Left            =   120
      TabIndex        =   20
      Top             =   1950
      Width           =   9375
      Begin VB.CommandButton cmdQueryDeviation 
         Caption         =   "Auto Query Deviation"
         Height          =   330
         Left            =   6450
         TabIndex        =   51
         Top             =   2850
         Width           =   1965
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   22
         Left            =   2970
         TabIndex        =   28
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   21
         Left            =   7680
         TabIndex        =   40
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   20
         Left            =   2970
         TabIndex        =   36
         Top             =   2760
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   19
         Left            =   2970
         TabIndex        =   32
         Top             =   2040
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   18
         Left            =   2970
         TabIndex        =   30
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   17
         Left            =   7680
         TabIndex        =   48
         Top             =   2040
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   16
         Left            =   7680
         TabIndex        =   46
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   15
         Left            =   7680
         TabIndex        =   44
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   12
         Left            =   2970
         TabIndex        =   34
         Top             =   2400
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   11
         Left            =   7680
         TabIndex        =   50
         Top             =   2400
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   14
         Left            =   7680
         TabIndex        =   42
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   13
         Left            =   7680
         TabIndex        =   38
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   10
         Left            =   2970
         TabIndex        =   26
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   9
         Left            =   2970
         TabIndex        =   24
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   8
         Left            =   2970
         TabIndex        =   22
         Top             =   240
         Width           =   1215
      End
      Begin MSComctlLib.Toolbar tbrInterpolateLoggersDepth 
         Height          =   390
         Left            =   4260
         TabIndex        =   62
         Top             =   1290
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
      Begin MSComctlLib.Toolbar tbrSurvey 
         Height          =   390
         Left            =   8550
         TabIndex        =   52
         Top             =   2820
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
               Object.ToolTipText     =   "Show Surveys"
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Logger's Total Depth (x TVDRT)"
         Height          =   255
         Index           =   22
         Left            =   180
         TabIndex        =   27
         Top             =   1380
         Width           =   2745
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Max BHT Temp Depth (x TVDRT)"
         Height          =   255
         Index           =   21
         Left            =   4560
         TabIndex        =   39
         Top             =   660
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Surface Temperature (x)"
         Height          =   255
         Index           =   20
         Left            =   120
         TabIndex        =   35
         Top             =   2820
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Logger's Shoe Depth (x MDRT)"
         Height          =   255
         Index           =   19
         Left            =   120
         TabIndex        =   31
         Top             =   2100
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Driller's Shoe Depth (x MDRT)"
         Height          =   255
         Index           =   18
         Left            =   120
         TabIndex        =   29
         Top             =   1740
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Seabed Temperature (x)"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   33
         Top             =   2460
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Logging Unit Type"
         Height          =   255
         Index           =   17
         Left            =   4560
         TabIndex        =   47
         Top             =   2100
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Logging Unit Number"
         Height          =   255
         Index           =   16
         Left            =   4560
         TabIndex        =   45
         Top             =   1740
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Max Deviation Depth (x MDRT)"
         Height          =   255
         Index           =   15
         Left            =   4560
         TabIndex        =   43
         Top             =   1380
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Max Hole Deviation (x)"
         Height          =   255
         Index           =   14
         Left            =   4560
         TabIndex        =   41
         Top             =   1020
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Max BHT Temp (x)"
         Height          =   255
         Index           =   13
         Left            =   4560
         TabIndex        =   37
         Top             =   300
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Survey Type"
         Height          =   255
         Index           =   11
         Left            =   4560
         TabIndex        =   49
         Top             =   2460
         Width           =   3045
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Logger's Total Depth (x MDRT)"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   25
         Top             =   1020
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Driller's Total Depth (x MDRT)"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   23
         Top             =   660
         Width           =   2805
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole Size (x)"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   21
         Top             =   300
         Width           =   2805
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "General Well Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1800
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   9375
      Begin VB.CommandButton cmdShowService 
         Height          =   255
         Left            =   3930
         Picture         =   "WLSUITAE.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1000
         UseMaskColor    =   -1  'True
         Width           =   255
      End
      Begin VB.TextBox txtService 
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   970
         Width           =   2415
      End
      Begin VB.PictureBox Picture2 
         Height          =   315
         Left            =   6480
         ScaleHeight     =   255
         ScaleWidth      =   2355
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   1330
         Width           =   2415
         Begin VB.TextBox txtLoggingAE 
            BorderStyle     =   0  'None
            Height          =   255
            Index           =   7
            Left            =   0
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   0
            Width           =   2085
         End
         Begin VB.CommandButton cmdWitness 
            Caption         =   "..."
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
            Left            =   2100
            TabIndex        =   19
            Top             =   0
            UseMaskColor    =   -1  'True
            Width           =   255
         End
      End
      Begin VB.PictureBox Picture1 
         Height          =   315
         Left            =   1800
         ScaleHeight     =   255
         ScaleWidth      =   2355
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   1330
         Width           =   2415
         Begin VB.CommandButton cmdEngineer 
            Caption         =   "..."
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
            Left            =   2100
            TabIndex        =   10
            Top             =   0
            UseMaskColor    =   -1  'True
            Width           =   255
         End
         Begin VB.TextBox txtLoggingAE 
            BorderStyle     =   0  'None
            Height          =   255
            Index           =   3
            Left            =   0
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   0
            Width           =   2085
         End
      End
      Begin MSComCtl2.DTPicker dtpLoggingAE 
         Height          =   315
         Index           =   2
         Left            =   6480
         TabIndex        =   16
         ToolTipText     =   "Tick checkbox to select date"
         Top             =   970
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   66322433
         CurrentDate     =   36710
      End
      Begin MSComCtl2.DTPicker dtpLoggingAE 
         Height          =   315
         Index           =   1
         Left            =   6480
         TabIndex        =   14
         ToolTipText     =   "Tick checkbox to select date"
         Top             =   610
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   66322433
         CurrentDate     =   36710
      End
      Begin MSComCtl2.DTPicker dtpLoggingAE 
         Height          =   315
         Index           =   0
         Left            =   1800
         TabIndex        =   2
         Top             =   240
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         Format          =   66322433
         CurrentDate     =   36710
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   4
         Left            =   6480
         MaxLength       =   25
         TabIndex        =   12
         Top             =   225
         Width           =   1215
      End
      Begin VB.TextBox txtLoggingAE 
         Height          =   315
         Index           =   1
         Left            =   1800
         TabIndex        =   4
         Top             =   610
         Width           =   2415
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Company"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   1020
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Suite Number"
         Height          =   255
         Index           =   4
         Left            =   5280
         TabIndex        =   11
         Top             =   300
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date Last Log"
         Height          =   255
         Index           =   6
         Left            =   5280
         TabIndex        =   15
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Witnesses"
         Height          =   255
         Index           =   7
         Left            =   5280
         TabIndex        =   17
         Top             =   1390
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date 1st Log"
         Height          =   255
         Index           =   5
         Left            =   5280
         TabIndex        =   13
         Top             =   670
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Engineers"
         Height          =   255
         Index           =   3
         Left            =   600
         TabIndex        =   8
         Top             =   1390
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Depth Reference"
         Height          =   255
         Index           =   1
         Left            =   135
         TabIndex        =   3
         Top             =   670
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date"
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   1
         Top             =   300
         Width           =   1095
      End
   End
   Begin TrueDBGrid80.TDBGrid dbService 
      Height          =   1725
      Left            =   0
      TabIndex        =   61
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   3043
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ContractorTypeLinkID"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Company"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Service"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   3
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   503
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=3"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=3334"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=3254"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=3334"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=3254"
      Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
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
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
      _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Named:id=29:Normal"
      _StyleDefs(43)  =   ":id=29,.parent=0"
      _StyleDefs(44)  =   "Named:id=30:Heading"
      _StyleDefs(45)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(46)  =   ":id=30,.wraptext=-1"
      _StyleDefs(47)  =   "Named:id=31:Footing"
      _StyleDefs(48)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(49)  =   "Named:id=32:Selected"
      _StyleDefs(50)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(51)  =   "Named:id=33:Caption"
      _StyleDefs(52)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(53)  =   "Named:id=34:HighlightRow"
      _StyleDefs(54)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(55)  =   "Named:id=35:EvenRow"
      _StyleDefs(56)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(57)  =   "Named:id=36:OddRow"
      _StyleDefs(58)  =   ":id=36,.parent=29"
      _StyleDefs(59)  =   "Named:id=55:RecordSelector"
      _StyleDefs(60)  =   ":id=55,.parent=30"
      _StyleDefs(61)  =   "Named:id=58:FilterBar"
      _StyleDefs(62)  =   ":id=58,.parent=29"
   End
End
Attribute VB_Name = "frmLoggingSuiteAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 41
Option Explicit


Dim isAdd As Boolean
Dim iActionx As Integer

' Public
' Return value = {OK,CANCEL}
Public Retval As Integer

' Casing information
Public dDate As Variant
Public dDateStart As Variant
Public dDateEnd As Variant
Public sSuiteID As String
Public sWirelineClassId As String
Public sWirelineSubClassId As String
Public sSuite As String, sDepthRef As String, sServiceCompany As Variant
Public sEngineers As String, sWitnesses As String, sSurveyType As String
Public sUnitNumber As String, sUnitType As String
Public sContractorService As Variant
'Public rsWirelineLogging As New ADODB.Recordset


'Public fBitsize As Variant
'Public fDrillersDepth As Variant, fDrillersShoeDepth As Variant
'Public fLoggersDepth As Variant, fLoggersShoeDepth As Variant
'Public fSeaBedTemp As Variant, fSurfaceTemp As Variant
'Public fMaxBHTTemp As Variant, fMaxBHTDepth As Variant
'Public fMaxDeviation As Variant
'Public fDeviationDepth As Variant

Private fLastCasing As Variant
Private bUsingEngineer As Boolean

Dim xServ As XArrayDB
Dim bKeepOpen As Boolean


Public Sub InitialiseAdd()
Dim i As Integer
    
    On Error GoTo err_handler

    'We're adding a new casing
    Retval = ok
    isAdd = True
    btnOK.Caption = "Add"
    iActionx = btnOK.Left
    btnCancel.Visible = True
    GetLastCasing
    frmLoggingSuiteAE.Caption = "Add New Logging Suite"
    
    'Display the initial information on the form
    For i = 0 To 17
        If i <> 0 And i <> 2 And i <> 5 And i <> 6 Then
            txtLoggingAE(i).Text = ""
        End If
    Next i
    
    dtpLoggingAE(0).value = Date
    dtpLoggingAE(1).value = Date
    dtpLoggingAE(2).value = Now 'Just to give a default
    dtpLoggingAE(2).value = Null 'Empty
    If IsNumeric(txtLoggingAE(18).Tag) Then
      txtLoggingAE(18).Text = Format$(fLastCasing, txtLoggingAE(18).Tag)
    Else
      txtLoggingAE(18).Text = Format$(fLastCasing, "0.000")
    End If
    txtLoggingAE(19).Text = ""
    txtLoggingAE(20).Text = ""
    txtLoggingAE(21).Text = ""
    txtHoleProblems.Text = ""
    txtComments.Text = ""
    
    ControlsChanged Me, True
    
    'cmdQueryDeviation.Enabled = False
    
    
  ' cboContractorName.ListIndex = -1

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseAdd"
    Resume exit_sub
    
End Sub


Public Sub InitialiseEdit()
Dim i As Integer
Dim sNAmes As Variant
Dim ifields As Variant
    
    On Error GoTo err_handler
    
    Retval = ok
    isAdd = False
    btnOK.Caption = "OK"
    iActionx = btnOK.Left
  ' btnAction.left = (frmCasingAddEdit.width - btnAction.width) / 2
    btnCancel.Visible = True
    If bWriteOK And modMain.blnWriteLogging Then
      frmLoggingSuiteAE.Caption = "Edit Existing Logging Suite"
    Else
      frmLoggingSuiteAE.Caption = "View Existing Logging Suite"
    End If
  ' Display the initial information on the form
    sNAmes = Array(dDate, dDateStart, dDateEnd, sDepthRef, sEngineers, _
      sSuite, sWitnesses, sSurveyType, sUnitNumber, sUnitType)
      
    ifields = Array(0, 1, 2, 1, 3, 4, 7, 11, 16, 17)
       
       
    For i = LBound(sNAmes) To UBound(sNAmes)
      Select Case i
        Case 0 To 2
          dtpLoggingAE(ifields(i)).value = Now  'Just to give a default
          dtpLoggingAE(ifields(i)).value = IIf(IsNull(sNAmes(i)), Empty, sNAmes(i))
        Case 3 To 10
          txtLoggingAE(ifields(i)).Text = sNAmes(i)
        End Select
    Next i

'   locate current Service Company
    If sServiceCompany <> "" Then
        i = xServ.Find(0, 0, sServiceCompany)
        If i >= 0 Then
            txtService.Text = xServ(i, 1)
            dbService.Bookmark = i
        End If
    End If
    
    ControlsChanged Me, False
    

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
    Resume exit_sub

End Sub


Private Function ValidateLoggingSuite() As String
Dim i As Integer

    On Error GoTo err_handler
    
    ValidateLoggingSuite = ""
    
    ' Mandatory fields
   ' If Not (Len(txtLoggingAE(0).Text) > 0) Then
   '     ValidateLoggingSuite = "Date" & VMANDATORY
   '     Call MoveToTextBox(txtLoggingAE(0))
   ' End If
    
    If Not (Len(txtLoggingAE(4).Text) > 0) Then
        ValidateLoggingSuite = "Suite Number" & VMANDATORY
        Call MoveToTextBox(txtLoggingAE(4))
    End If
    
    'If cboContractorName.ListIndex < 0 Then
    '    ValidateLoggingSuite = "Service Company" & VMANDATORY
    '    Call MoveToTextBox(cboContractorName)
    'End If
    If Not (Len(txtService.Text) > 0) Then
        ValidateLoggingSuite = "Service Company" & VMANDATORY
        Call MoveToTextBox(txtService)
    End If
        
    ' Double fields contain numeric info only
    For i = 8 To 10
        If Not (IsValidDouble(txtLoggingAE(i).Text)) Then
            ValidateLoggingSuite = Label1(i) & " - " & VNOTDOUBLE
            Call MoveToTextBox(txtLoggingAE(i))
        End If
    Next i
    
    For i = 12 To 16
        If Not (IsValidDouble(txtLoggingAE(i).Text)) Then
            ValidateLoggingSuite = Label1(i) & " - " & VNOTDOUBLE
            Call MoveToTextBox(txtLoggingAE(i))
        End If
    Next i
    For i = 18 To 21
        If Not (IsValidDouble(txtLoggingAE(i).Text)) Then
            ValidateLoggingSuite = Label1(i) & " - " & VNOTDOUBLE
            Call MoveToTextBox(txtLoggingAE(i))
        End If
    Next i

exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".ValidateLoggingSuite"
    Resume exit_function

End Function


Private Sub btnOK_Click()
Dim sError As String
    
    On Error GoTo err_handler
    dbService.Visible = False
    
    'Validate this information
    sError = ValidateLoggingSuite()
    
    If Len(sError) = 0 Then
        'No validation errors
        dDate = dtpLoggingAE(0).value
        dDateStart = dtpLoggingAE(1).value
        dDateEnd = dtpLoggingAE(2).value
        sSuite = Trim(txtLoggingAE(4).Text)
        sDepthRef = Trim(txtLoggingAE(1).Text)
        'sServiceCompany = cboContractorName.Column(0, cboContractorName.ListIndex)
        'sContractorService = cboContractorName.Column(1, cboContractorName.ListIndex)
        sEngineers = Trim(txtLoggingAE(3).Text)
        sWitnesses = Trim(txtLoggingAE(7).Text)
        sSurveyType = Trim(txtLoggingAE(11).Text)
        sUnitNumber = Trim(txtLoggingAE(16).Text)
        sUnitType = Trim(txtLoggingAE(17).Text)
'        sWirelineClassId = Trim(dbWirelineClass.Columns(0).value)
'        sWirelineSubClassId = Trim(dbWirelineSubClass.Columns(0).value)
        
     '  fBitsize = txtLoggingAE(8).Text
     '  fDrillersDepth = txtLoggingAE(9).Text
     '  fLoggersDepth = txtLoggingAE(10).Text
     '  fDrillersShoeDepth = txtLoggingAE(18).Text
     '  fLoggersShoeDepth = txtLoggingAE(19).Text
     '  fSeaBedTemp = txtLoggingAE(12).Text
     '  fSurfaceTemp = txtLoggingAE(20).Text
     '  fMaxBHTTemp = txtLoggingAE(13).Text
     '  fMaxBHTDepth = txtLoggingAE(21).Text
     '  fMaxDeviation = txtLoggingAE(14).Text
     '  fDeviationDepth = txtLoggingAE(15).Text
        
        'Tell the calling function everything is hunky dory
        Retval = ok
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
    Resume exit_sub

End Sub


Private Sub btnCancel_Click()
    dbService.Visible = False
    Retval = Cancel
    'btnAction.left = iActionx
    Hide
End Sub


Private Sub cmdEngineer_Click()
Dim sTxt As String
Dim a_frmPeople As frmPeople
    dbService.Visible = False
    sTxt = Trim(txtLoggingAE(3).Text)
    
    Set a_frmPeople = New frmPeople
    'Load frmPeople
    a_frmPeople.ShowPeople ptEngineer, sTxt
    
    If a_frmPeople.bPeopleOK Then
        txtLoggingAE(3).Text = a_frmPeople.sPeople
    End If
    
    If Not (a_frmPeople Is Nothing) Then
        Set a_frmPeople = Nothing
    End If
End Sub


Private Sub cmdQueryDeviation_Click()
Dim ors As ADODB.Recordset
Dim sSql As String
Dim dblMaxInclination As Double
Dim dblInclinationDepth As Double
Dim bHaveInclinationData As Boolean
Dim bHaveDepthData As Boolean
Dim dblMinDepth As Double
Dim dblMaxDepth As Double
Dim cu As PDSIUOM.UOM

   On Error GoTo err_handler
   
   If sSuiteID = "" Then
      MsgBox "No Depth data found.  Check Logging Runs", vbExclamation, "Deviation Query"
      GoTo exit_sub
   End If

   Screen.MousePointer = vbHourglass
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   
   ReleaseObject ors
   
   sSql = "SELECT MAX(Log_From_Depth) AS MaxDepth, MIN(Log_To_Depth) AS MinDepth"
   sSql = sSql & " FROM Wireline_Run_Table"
   sSql = sSql & " WHERE WHAuto=" & SqlChar(sSuiteID) ''E8B37838-D590-4327-9B97-2DC24ED8B3FF'"
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close

   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         If (Not IsNull(ors.fields("MinDepth").value)) And (Not IsNull(ors.fields("MaxDepth").value)) Then
            bHaveDepthData = True
            dblMinDepth = ors.fields("MinDepth").value
            dblMaxDepth = ors.fields("MaxDepth").value
         End If
      End If
   End If
   
   If bHaveDepthData Then
      sSql = "SELECT MAX(Inclination) MaxInc "
      sSql = sSql & " FROM Dir_Survey_Station S INNER JOIN Dir_Survey_Hdr H ON S.Dir_Survey_ID=H.Dir_Survey_ID "
      sSql = sSql & " WHERE (Definitive_Survey<>0 AND Definitive_Survey IS NOT NULL) "
      sSql = sSql & " AND Hole_ID=" & SqlChar(Current.Well.HoleID)
      sSql = sSql & " AND (Survey_Depth >= " & (dblMinDepth - 0.001)
      sSql = sSql & " AND Survey_Depth <= " & (dblMaxDepth + 0.001) & ")"
   
      ReleaseObject ors
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
   
      If ors.State = adStateOpen Then
         If Not ors.EOF Then
            If (Not IsNull(ors.fields("MaxInc").value)) Then
               bHaveInclinationData = True
               dblMaxInclination = ors.fields("MaxInc").value
               
               txtLoggingAE(14).Text = Format$(cu.getX("Dir_Survey_Station", "Inclination", dblMaxInclination), "0.00")
            End If
         End If
      End If
      
      ReleaseObject ors
      
      
      If bHaveInclinationData Then
         sSql = "SELECT Survey_Depth "
         sSql = sSql & " FROM Dir_Survey_Station S INNER JOIN Dir_Survey_Hdr H ON S.Dir_Survey_ID=H.Dir_Survey_ID "
         sSql = sSql & " WHERE (Definitive_Survey<>0 AND Definitive_Survey IS NOT NULL) "
         sSql = sSql & " AND Hole_ID=" & SqlChar(Current.Well.HoleID)
         sSql = sSql & " AND ROUND(Inclination,5)=" & Round(dblMaxInclination, 5)
         sSql = sSql & " AND (Survey_Depth >= " & (dblMinDepth - 0.001)
         sSql = sSql & " AND Survey_Depth <= " & (dblMaxDepth + 0.001) & ")"
         sSql = sSql & " ORDER BY Survey_Depth "
      
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         RWEB_Close
      
         If ors.State = adStateOpen Then
            If Not ors.EOF Then
               
               If (Not IsNull(ors.fields("Survey_Depth").value)) Then
                  dblInclinationDepth = ors.fields("Survey_Depth").value
                  
                  txtLoggingAE(15).Text = Format$(cu.getX("Dir_Survey_Station", "Survey_Depth", dblInclinationDepth), "0.00")
               Else
                  MsgBox "No Survey data found.", vbExclamation, "Deviation Query"
               End If
            Else
               MsgBox "No Survey data found.", vbExclamation, "Deviation Query"
            End If
         End If
      Else
         MsgBox "No Survey data found.", vbExclamation, "Deviation Query"
      End If
   Else
      MsgBox "No Depth data found.  Check Logging Runs", vbExclamation, "Deviation Query"
   End If
   
exit_sub:
   ReleaseObject ors
   ReleaseObject cu
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdQueryDeviation_Click()"
   Resume exit_sub
Resume
End Sub


Private Sub cmdShowService_Click()

  If dbService.Visible Then
    dbService.Visible = False
  Else
    dbService.Visible = True
    dbService.ZOrder
    dbService.SetFocus
  End If
  
End Sub


Private Sub cmdWitness_Click()
Dim sTxt As String
Dim a_frmPeople As frmPeople
    dbService.Visible = False
    sTxt = Trim(txtLoggingAE(7).Text)
    
    Set a_frmPeople = New frmPeople
    'Load frmPeople
    a_frmPeople.ShowPeople ptWitness, sTxt

    If a_frmPeople.bPeopleOK Then
        txtLoggingAE(7).Text = a_frmPeople.sPeople
    End If

    If Not (a_frmPeople Is Nothing) Then
        Set a_frmPeople = Nothing
    End If
End Sub



Private Sub dbService_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If (Not bWriteOK) Or (Not modMain.blnWriteLogging) Then Exit Sub
    
    txtService.Text = dbService.Columns(1)
    sServiceCompany = dbService.Columns(0)
    If Not bKeepOpen Then
        txtService.SetFocus
        txtService_Click
    Else
        bKeepOpen = False
    End If
End Sub


Private Sub dbService_SelChange(Cancel As Integer)
    dbService.SetFocus
End Sub


'Private Sub dbWirelineClass_LostFocus()
'   Call db_Load_WirelineSubClass(dbWirelineClass.Columns(0).value, False)
'End Sub

Private Sub dtpLoggingAE_Change(index As Integer)

  dtpLoggingAE(index).DataChanged = True

End Sub

Private Sub dtpLoggingAE_Click(index As Integer)
  dbService.Visible = False
End Sub

Private Sub Form_Click()
  dbService.Visible = False
End Sub

'Private Sub db_Load_WirelineClass()
'Dim sSql As String
'Dim rs_Recordset As ADODB.Recordset
'Dim rs_WDS As ADODB.Recordset
'Dim xProject As XArrayDB
'Dim cItem As TrueDBGrid80.ValueItem
'Dim sSelectedProject As String
'
'
'
'On Error GoTo err_handler
''   Set rs_WDS = New ADODB.Recordset
''   RWEB_Open
''   sSql = "SELECT * FROM Well_Table " _
''        & " WHERE Seq = " & SqlChar(Current.Well.ID)
''   rs_WDS.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
''   rs_WDS.Properties("Update Criteria") = adCriteriaKey
''   If rs_WDS.RecordCount = 0 Then
''        MsgBox "Unexpected error.  No data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
''        Exit Sub
''   End If
''   Set rs_WDS.ActiveConnection = Nothing
''   RWEB_Close
'
'   'Clear Recordset if it is already set
'   Set rs_Recordset = Nothing
'
'   sSql = "Select WirelineClassId, WirelineClassDescription " _
'         & "From LU_WirelineClass " _
'         & "order by WirelineClassDescription"
'
'   RWEB_Open
'   Set rs_Recordset = Nothing
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
'    dbWirelineClass.Columns(0).ValueItems.Clear
'    Set cItem = New TrueDBGrid80.ValueItem
'    rs_Recordset.MoveFirst
'    Do While Not rs_Recordset.EOF
'        cItem.value = rs_Recordset!WirelineClassId
'        cItem.DisplayValue = rs_Recordset!WirelineClassDescription
'        dbWirelineClass.Columns(0).ValueItems.Add cItem
'        rs_Recordset.MoveNext
'    Loop
'
'    Set xProject = New XArrayDB
'    xProject.ReDim 0, 0, 0, 0
'
'    'Current project
'    'If IsNull(rsWirelineLogging.fields("WirelineClassId")) Then rsWirelineLogging.fields("WirelineClassId") = dflt_Country_Id
'    If Not IsNull(sWirelineClassId) And sWirelineClassId <> "" And dbWirelineClass.Columns(0).ValueItems.Count > 0 Then
'        xProject(0, 0) = sWirelineClassId
'    End If
'
'
'
'   Set dbWirelineClass.Array = xProject
'    dbWirelineClass.ReBind
'
'   Set rs_Recordset = Nothing
'
'exit_sub:
'    RWEB_Close
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
'    Resume exit_sub
'
'End Sub
'
'
'Private Sub db_Load_WirelineSubClass(ByVal wirelineClass As String, Optional ByVal bFromLoad As Boolean = True)
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim rs_WDS As ADODB.Recordset
'   Dim xProject As XArrayDB
'   Dim cItem As TrueDBGrid80.ValueItem
'   Dim sSelectedProject As String
'
'   On Error GoTo err_handler
'   'Clear Recordset if it is already set
'   Set rs_Recordset = Nothing
'
'   sSql = " Select '{00000000-0000-0000-0000-000000000000}' as WirelineSubClassId, '' as WirelineSubClassDescription " _
'          & " Union All " _
'          & " Select WirelineSubClassId, WirelineSubClassDescription " _
'          & "From LU_WirelineSubClass Where WirelineClassId = " & SqlChar(wirelineClass) & " " _
'          & "order by WirelineSubClassDescription"
'
'   RWEB_Open
'   Set rs_Recordset = Nothing
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
'
'   dbWirelineSubClass.Columns(0).ValueItems.Clear
'   Set cItem = New TrueDBGrid80.ValueItem
'   If rs_Recordset.RecordCount > 0 Then
'      rs_Recordset.MoveFirst
'      Do While Not rs_Recordset.EOF
'          cItem.value = rs_Recordset!WirelineSubClassId
'          cItem.DisplayValue = rs_Recordset!WirelineSubClassDescription
'          dbWirelineSubClass.Columns(0).ValueItems.Add cItem
'          rs_Recordset.MoveNext
'      Loop
'   End If
'
'   Set xProject = New XArrayDB
'   xProject.ReDim 0, 0, 0, 0
'
'   'Current project
'   If Not bFromLoad Then
'      sWirelineSubClassId = "{00000000-0000-0000-0000-000000000000}"
'      dbWirelineSubClass.Columns(0).value = sWirelineSubClassId
'   End If
'   If Not IsNull(sWirelineSubClassId) And sWirelineSubClassId <> "" And dbWirelineSubClass.Columns(0).ValueItems.Count > 0 Then
'       xProject(0, 0) = sWirelineSubClassId
'   End If
'
'
'
'   Set dbWirelineSubClass.Array = xProject
'   dbWirelineSubClass.ReBind
'
'   Set rs_Recordset = Nothing
'
'exit_sub:
'   RWEB_Close
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
'   Resume exit_sub
'
'End Sub
'
'Public Sub loadComboDefault()
'   Dim lBackColour As Long
'   InitGridCombo dbWirelineClass
'   InitGridCombo dbWirelineSubClass
'
'   lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
'   dbWirelineClass.Enabled = bWriteOK
'   dbWirelineClass.BackColor = lBackColour
'
'   dbWirelineSubClass.Enabled = bWriteOK
'   dbWirelineSubClass.BackColor = lBackColour
'
'   db_Load_WirelineClass
'
'   If sWirelineClassId = "" Then
'      sWirelineClassId = "{00000000-0000-0000-0000-000000000000}"
'   End If
'
'   db_Load_WirelineSubClass (sWirelineClassId)
'End Sub


Private Sub Form_Load()
Dim sSql As String
Dim rs As ADODB.Recordset
Dim rsServ As ADODB.Recordset
Dim i As Long
Dim lBackColour As Long

   On Error Resume Next
   
   
   FontFormControls Me
    
   tbrInterpolateLoggersDepth.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateLoggersDepth.Buttons(1).Image = 1

    bKeepOpen = True

    dtpLoggingAE(0).CustomFormat = "dd-MMM-yyyy"  'hh:mm tt
    dtpLoggingAE(0).Format = dtpCustom
    dtpLoggingAE(1).CustomFormat = "dd-MMM-yyyy"   'hh:mm tt"
    dtpLoggingAE(1).Format = dtpCustom
    dtpLoggingAE(2).CustomFormat = "dd-MMM-yyyy"    'hh:mm tt"
    dtpLoggingAE(2).Format = dtpCustom
    
    With txtLoggingAE(3)    'Engineers
        .Enabled = True
        .Locked = True
        .BackColor = vb3DFace
    End With
    
    With txtLoggingAE(7)    'Witnesses
        .Enabled = True
        .Locked = True
        .BackColor = vb3DFace
    End With
    
    
    
    
    
    
    sSql = "SELECT mc.ContractorName,ct.ContractorType,ctl.ContractorTypeLinkID " _
        & " FROM (LU_MasterContractors mc " _
        & "     INNER JOIN LU_ContractorTypeLink ctl ON mc.ContractorID = ctl.ContractorID) " _
        & "     INNER JOIN LU_ContractorTypes ct ON ctl.ContractorTypeID = ct.ContractorTypeID " _
        & " ORDER BY ct.ContractorType, mc.ContractorName "

    Set rsServ = New ADODB.Recordset
    rsServ.CursorLocation = adUseClient
    RWEB_Open
    rsServ.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsServ.ActiveConnection = Nothing
    RWEB_Close
    
    Set xServ = New XArrayDB
    xServ.ReDim 0, 0, 0, 2
    
    Set dbService.Array = xServ
    
    If rsServ.State <> adStateClosed Then
        rsServ.MoveFirst
        i = 0
        Do While Not rsServ.EOF
            xServ(i, 0) = rsServ.fields("ContractorTypeLinkID").value
            xServ(i, 1) = rsServ.fields("ContractorName").value
            xServ(i, 2) = rsServ.fields("ContractorType").value
            
            rsServ.MoveNext
            If Not rsServ.EOF Then
                i = i + 1
                xServ.AppendRows 1
            End If
        Loop
    End If
    
    dbService.ReBind
    
    If rsServ.State <> adStateClosed Then
        rsServ.Close
    End If
    
    'SetContractorCbo cboContractorName
    
    dbService.Left = txtService.Left + Frame1.Left  ' + Screen.TwipsPerPixelX
    dbService.Top = txtService.Top + txtService.Height + Frame1.Top
    
    
    If Not (rsServ Is Nothing) Then
        Set rsServ = Nothing
    End If

   cmdQueryDeviation.Enabled = bWriteOK And modMain.blnWriteLogging
   
   tbrSurvey.ImageList = mdiGeois.imlInterpolate
   'tbrInterpolateSixAM.DisabledImageList = mdiGeois.imlInterpolateDisabled
   tbrSurvey.Buttons(1).Image = "imgSurvey"
   tbrSurvey.Buttons(1).Enabled = bWriteOK And modMain.blnWriteLogging

   'Security
   LockFormControls Me, "LOGGING"
   btnCancel.Enabled = True
   
End Sub


Private Sub GetLastCasing()

Dim sSql As String
Dim rsCasing As ADODB.Recordset
'Dim dbCasing As DAO.Database
'

    On Error GoTo err_handler
    'Set dbCasing = Workspaces(0).OpenDatabase(sdbpathname)
    sSql = "SELECT Max(Shoe) As MaxOfShoe" _
        & " FROM Well_Casing_Table " _
        & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
            
    'Set rsCasing = dbCasing.OpenRecordset(sSQL)
    'If Not rsCasing.EOF Then
    '    rsCasing.MoveLast
    '    fLastCasing = rsCasing![Shoe]
    'Else
    '    fLastCasing = ""
    'End If
    
    Set rsCasing = New ADODB.Recordset
    rsCasing.CursorLocation = adUseClient
    RWEB_Open
    rsCasing.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsCasing.ActiveConnection = Nothing
    RWEB_Close

    If rsCasing.RecordCount > 0 Then
        'rsCasing.MoveLast
        fLastCasing = IIf(IsNull(rsCasing!MaxOfShoe), "", frmLoggingSuite.cu.getX("Well_Casing_Table", "Shoe", rsCasing!MaxOfShoe))
    Else
        fLastCasing = ""
    End If
    
    rsCasing.Close
    Set rsCasing = Nothing
    'Set dbCasing = Nothing
    
exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetLastCasing"
    
End Sub




Private Sub Frame1_Click()
  dbService.Visible = False
End Sub

Private Sub Frame2_Click()
  dbService.Visible = False
End Sub

Private Sub Frame3_Click()
  dbService.Visible = False
End Sub

Private Sub Frame4_Click()
  dbService.Visible = False
End Sub

Private Sub Label1_Click(index As Integer)
  dbService.Visible = False
End Sub

Private Sub tbrInterpolateLoggersDepth_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtLoggingAE(10).Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtLoggingAE(10).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtLoggingAE(22).Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrSurvey_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim frm_Survey As frmSurvey
Dim bRefresh As Boolean

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Survey...")
   
   DoEvents
   
   Set frm_Survey = New frmSurvey
   
   With frm_Survey
      'If .InitForm("EDIT") = True Then
      If .InitForm = True Then
         .Show vbModal, Me
         'bRefresh = .bUpdateSketch
      End If
   End With
   
   ReleaseObject frm_Survey
   DoEvents
   
exit_sub:
   ReleaseObject frm_Survey
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".tbrSurvey_ButtonClick"
   Resume exit_sub
End Sub

Private Sub txtComments_Click()
  dbService.Visible = False
End Sub

Private Sub txtHoleProblems_Click()
  dbService.Visible = False
End Sub

Private Sub txtLoggingAE_Click(index As Integer)
  dbService.Visible = False
End Sub

Private Sub txtLoggingAE_KeyPress(index As Integer, KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyReturn
        SendKeys "{TAB}"
    Case Else
        '
    End Select
End Sub

Private Sub txtService_Click()
  dbService.Visible = False
End Sub
