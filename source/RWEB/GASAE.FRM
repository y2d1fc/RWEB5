VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGR~1.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmGasAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Gas"
   ClientHeight    =   12270
   ClientLeft      =   1575
   ClientTop       =   2520
   ClientWidth     =   15705
   HelpContextID   =   51
   Icon            =   "GASAE.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   12270
   ScaleWidth      =   15705
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Height          =   3465
      Left            =   13605
      TabIndex        =   123
      Top             =   660
      Width           =   1740
      Begin VB.OptionButton OptH2S 
         Caption         =   "H2S"
         Height          =   315
         Left            =   60
         TabIndex        =   132
         Top             =   1305
         Width           =   1005
      End
      Begin VB.OptionButton OptCO2 
         Caption         =   "CO2"
         Height          =   315
         Left            =   60
         TabIndex        =   131
         Top             =   960
         Width           =   1005
      End
      Begin VB.OptionButton OptO2 
         Caption         =   "O2"
         Height          =   315
         Left            =   60
         TabIndex        =   130
         Top             =   2670
         Width           =   1005
      End
      Begin VB.OptionButton OptN2 
         Caption         =   "N2"
         Height          =   315
         Left            =   60
         TabIndex        =   129
         Top             =   2985
         Width           =   1005
      End
      Begin VB.OptionButton OptArgon 
         Caption         =   "Argon"
         Height          =   315
         Left            =   60
         TabIndex        =   128
         Top             =   2340
         Width           =   1005
      End
      Begin VB.OptionButton OptH2 
         Caption         =   "H2"
         Height          =   315
         Left            =   60
         TabIndex        =   127
         Top             =   1995
         Width           =   1005
      End
      Begin VB.CheckBox chkTotalGasIn 
         Caption         =   "Total Gas In"
         Height          =   375
         Left            =   360
         TabIndex        =   126
         Top             =   525
         Width           =   1260
      End
      Begin VB.OptionButton optTotalGas 
         Caption         =   "Total Gas"
         Height          =   315
         Left            =   60
         TabIndex        =   125
         Top             =   210
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.OptionButton OptHe 
         Caption         =   "He"
         Height          =   315
         Left            =   60
         TabIndex        =   124
         Top             =   1650
         Width           =   1005
      End
   End
   Begin VB.VScrollBar VScroll 
      Height          =   12195
      Left            =   15405
      TabIndex        =   122
      Top             =   0
      Width           =   315
   End
   Begin VB.Frame Frame2 
      Caption         =   "Inorganic Gas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3060
      Left            =   150
      TabIndex        =   88
      Top             =   6390
      Width           =   4905
      Begin VB.TextBox txtGas 
         DataField       =   "CO2"
         Height          =   315
         Index           =   40
         Left            =   3495
         TabIndex        =   119
         Top             =   480
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   42
         Left            =   3495
         TabIndex        =   118
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   53
         Left            =   3495
         TabIndex        =   117
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   54
         Left            =   3495
         TabIndex        =   116
         Top             =   1560
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   55
         Left            =   3495
         TabIndex        =   115
         Top             =   1920
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   56
         Left            =   3495
         TabIndex        =   114
         Top             =   2280
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   57
         Left            =   3495
         TabIndex        =   113
         Top             =   2640
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "CO2"
         Height          =   315
         Index           =   39
         Left            =   2085
         TabIndex        =   112
         Top             =   495
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   41
         Left            =   2070
         TabIndex        =   111
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   48
         Left            =   2070
         TabIndex        =   110
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   49
         Left            =   2070
         TabIndex        =   109
         Top             =   1560
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   50
         Left            =   2070
         TabIndex        =   108
         Top             =   1920
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   51
         Left            =   2070
         TabIndex        =   107
         Top             =   2280
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   52
         Left            =   2070
         TabIndex        =   106
         Top             =   2640
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "CO2"
         Height          =   315
         Index           =   37
         Left            =   690
         TabIndex        =   105
         Top             =   480
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   38
         Left            =   690
         TabIndex        =   104
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   43
         Left            =   690
         TabIndex        =   103
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   44
         Left            =   690
         TabIndex        =   102
         Top             =   1560
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   45
         Left            =   690
         TabIndex        =   101
         Top             =   1920
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   46
         Left            =   690
         TabIndex        =   100
         Top             =   2280
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "H2S"
         Height          =   315
         Index           =   47
         Left            =   690
         TabIndex        =   99
         Top             =   2640
         Width           =   1245
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H00FF0000&
         Height          =   2760
         Left            =   645
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Maximum"
         Height          =   225
         Left            =   3570
         TabIndex        =   98
         Top             =   255
         Width           =   1095
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Minimum"
         Height          =   225
         Left            =   2160
         TabIndex        =   97
         Top             =   255
         Width           =   1185
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Average"
         Height          =   225
         Left            =   750
         TabIndex        =   96
         Top             =   255
         Width           =   1095
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H00000000&
         Height          =   2760
         Left            =   2040
         Top             =   240
         Width           =   1305
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H0000FF00&
         Height          =   2760
         Left            =   3450
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "H2S"
         Height          =   375
         Index           =   35
         Left            =   0
         TabIndex        =   95
         Top             =   915
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "CO2"
         Height          =   375
         Index           =   34
         Left            =   0
         TabIndex        =   94
         Top             =   555
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "He"
         Height          =   375
         Index           =   33
         Left            =   0
         TabIndex        =   93
         Top             =   1260
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "H2"
         Height          =   375
         Index           =   32
         Left            =   0
         TabIndex        =   92
         Top             =   1620
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Argon"
         Height          =   375
         Index           =   31
         Left            =   0
         TabIndex        =   91
         Top             =   1995
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "O2"
         Height          =   375
         Index           =   30
         Left            =   0
         TabIndex        =   90
         Top             =   2370
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "N2"
         Height          =   375
         Index           =   29
         Left            =   0
         TabIndex        =   89
         Top             =   2700
         Width           =   555
      End
   End
   Begin VB.PictureBox picNoGas 
      Height          =   11595
      Left            =   5070
      ScaleHeight     =   11535
      ScaleWidth      =   8385
      TabIndex        =   85
      TabStop         =   0   'False
      Top             =   60
      Width           =   8445
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Caption         =   "Gas Data can be imported by selecting the File -> Import Data -> Gas ASCII option from the R-WEB main menu."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1395
         Left            =   1950
         TabIndex        =   87
         Top             =   4680
         Width           =   4275
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "No gas data has been imported for this Morning Report interval."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1425
         Left            =   2850
         TabIndex        =   86
         Top             =   2910
         Width           =   2625
      End
   End
   Begin VB.TextBox txtRange 
      DataField       =   "Gas Top Depth"
      Height          =   285
      Index           =   1
      Left            =   13530
      TabIndex        =   79
      TabStop         =   0   'False
      ToolTipText     =   "Default from this report Lag Depth"
      Top             =   11400
      Width           =   825
   End
   Begin VB.TextBox txtRange 
      DataField       =   "Gas Top Depth"
      Height          =   285
      Index           =   0
      Left            =   13530
      TabIndex        =   78
      TabStop         =   0   'False
      ToolTipText     =   "Default from previous report Lag Depth"
      Top             =   60
      Width           =   825
   End
   Begin MSComctlLib.StatusBar sbrMorningGas 
      Height          =   315
      Left            =   9480
      TabIndex        =   76
      Top             =   11790
      Width           =   3765
      _ExtentX        =   6641
      _ExtentY        =   556
      ShowTips        =   0   'False
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
            Text            =   "XCor"
            TextSave        =   "XCor"
            Key             =   "pnlXCorLabel"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1058
            MinWidth        =   1058
            Text            =   "555.55"
            TextSave        =   "555.55"
            Key             =   "pnlXCorData"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
            Text            =   "YCor"
            TextSave        =   "YCor"
            Key             =   "pnlYCorLabel"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1349
            MinWidth        =   1235
            Text            =   "99999.99"
            TextSave        =   "99999.99"
            Key             =   "pnlYCorData"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnAddPeak 
      Caption         =   "Add &Peak"
      Height          =   375
      Left            =   390
      TabIndex        =   75
      Top             =   11790
      Width           =   1095
   End
   Begin VB.OptionButton optAlkanes 
      Caption         =   "Alkanes"
      Enabled         =   0   'False
      Height          =   315
      Left            =   11700
      TabIndex        =   74
      Top             =   11940
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Frame Frame4 
      Caption         =   "Gas Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3075
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   4905
      Begin VB.TextBox txtGas 
         DataField       =   "Gas Top Depth"
         Height          =   315
         Index           =   36
         Left            =   120
         MaxLength       =   100
         TabIndex        =   18
         Top             =   2610
         Width           =   4665
      End
      Begin MSComctlLib.Toolbar tbrMinGas 
         Height          =   285
         Left            =   4350
         TabIndex        =   11
         Top             =   1320
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   503
         ButtonWidth     =   397
         ButtonHeight    =   397
         ImageList       =   "ImageList3"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   2
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnPrevious"
               Object.ToolTipText     =   "Find previous data point"
               ImageIndex      =   1
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnNext"
               Object.ToolTipText     =   "Find next data point"
               ImageIndex      =   2
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar tbrMaxGas 
         Height          =   285
         Left            =   4350
         TabIndex        =   14
         Top             =   1665
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   503
         ButtonWidth     =   397
         ButtonHeight    =   397
         ImageList       =   "ImageList3"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   2
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnPrevious"
               Object.ToolTipText     =   "Find previous data point"
               ImageIndex      =   1
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnNext"
               Object.ToolTipText     =   "Find next data point"
               ImageIndex      =   2
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar tbrAveGas 
         Height          =   285
         Left            =   4365
         TabIndex        =   8
         Top             =   975
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   503
         ButtonWidth     =   397
         ButtonHeight    =   397
         ImageList       =   "ImageList3"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   2
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnPrevious"
               Object.ToolTipText     =   "Find previous data point"
               ImageIndex      =   1
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnNext"
               Object.ToolTipText     =   "Find next data point"
               ImageIndex      =   2
            EndProperty
         EndProperty
      End
      Begin VB.TextBox txtGas 
         DataField       =   "Total Gas"
         Height          =   315
         Index           =   21
         Left            =   3060
         TabIndex        =   13
         Top             =   1650
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "Total Gas"
         Height          =   315
         Index           =   20
         Left            =   3060
         TabIndex        =   10
         Top             =   1305
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         Height          =   315
         Index           =   2
         Left            =   4440
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtGas 
         DataField       =   "Gas Top Depth"
         Height          =   315
         Index           =   0
         Left            =   3060
         TabIndex        =   2
         Top             =   240
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "Gas Bottom Depth"
         Height          =   315
         Index           =   1
         Left            =   3060
         TabIndex        =   5
         Top             =   600
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "Total Gas"
         Height          =   315
         Index           =   3
         Left            =   3060
         TabIndex        =   7
         Top             =   960
         Width           =   1245
      End
      Begin TrueDBGrid80.TDBGrid dbGasTypes 
         Height          =   315
         Left            =   3060
         TabIndex        =   16
         Top             =   1995
         Width           =   1575
         _ExtentX        =   2778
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
         Splits(0).RecordSelectorWidth=   688
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   14215660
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
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
      Begin MSComctlLib.ImageList ImageList3 
         Left            =   60
         Top             =   1020
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   8
         ImageHeight     =   9
         MaskColor       =   16711935
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   2
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "GASAE.frx":000C
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "GASAE.frx":00C2
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar tbrRefreshInterval 
         Height          =   390
         Left            =   4350
         TabIndex        =   84
         Top             =   210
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
               Object.ToolTipText     =   "Refresh gas interval information"
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         Caption         =   "Remarks"
         Height          =   195
         Index           =   19
         Left            =   120
         TabIndex        =   17
         Top             =   2370
         Width           =   765
      End
      Begin VB.Line Line3 
         BorderColor     =   &H0000FF00&
         BorderWidth     =   2
         X1              =   2580
         X2              =   2940
         Y1              =   1785
         Y2              =   1800
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00000000&
         BorderWidth     =   2
         X1              =   2580
         X2              =   2940
         Y1              =   1425
         Y2              =   1440
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FF0000&
         BorderWidth     =   2
         X1              =   2580
         X2              =   2940
         Y1              =   1080
         Y2              =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Max Gas (x)"
         Height          =   225
         Index           =   21
         Left            =   540
         TabIndex        =   12
         Top             =   1695
         Width           =   1965
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Min Gas (x)"
         Height          =   225
         Index           =   20
         Left            =   480
         TabIndex        =   9
         Top             =   1335
         Width           =   2025
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Gas Top Depth (x MDRT)"
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   270
         Width           =   2595
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Gas Bottom Depth (x MDRT)"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   630
         Width           =   2715
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Gas Type"
         Height          =   315
         Index           =   2
         Left            =   720
         TabIndex        =   15
         Top             =   2040
         Width           =   2235
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Average Gas (x)"
         Height          =   255
         Index           =   3
         Left            =   540
         TabIndex        =   6
         Top             =   990
         Width           =   1965
      End
   End
   Begin VB.Frame Frame6 
      Caption         =   "% of Total Gas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   195
      TabIndex        =   51
      Top             =   9495
      Width           =   2925
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ratio iC5nC5 Total"
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   15
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   61
         TabStop         =   0   'False
         Top             =   1710
         Width           =   945
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ratio iC4nC4 Total"
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   14
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   1350
         Width           =   945
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ratio C3 Total"
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   13
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   990
         Width           =   945
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ratio C2 Total"
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   12
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   630
         Width           =   945
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ratio C1 Total"
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   11
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   270
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Ratio iC5+nC5/CTotal"
         Height          =   375
         Index           =   18
         Left            =   90
         TabIndex        =   60
         Top             =   1770
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Ratio iC4+nC4/CTotal"
         Height          =   375
         Index           =   17
         Left            =   120
         TabIndex        =   58
         Top             =   1425
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Ratio C3/CTotal"
         Height          =   375
         Index           =   16
         Left            =   120
         TabIndex        =   56
         Top             =   1065
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Ratio C2/CTotal"
         Height          =   375
         Index           =   15
         Left            =   120
         TabIndex        =   54
         Top             =   705
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Ratio C1/CTotal"
         Height          =   375
         Index           =   14
         Left            =   360
         TabIndex        =   52
         Top             =   330
         Width           =   1335
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "C1-C5 Alkanes (x)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3075
      Left            =   150
      TabIndex        =   19
      Top             =   3270
      Width           =   4905
      Begin VB.TextBox txtGas 
         DataField       =   "nC5"
         Height          =   315
         Index           =   10
         Left            =   660
         TabIndex        =   48
         Top             =   2640
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "iC5"
         Height          =   315
         Index           =   9
         Left            =   660
         TabIndex        =   44
         Top             =   2280
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "nC4"
         Height          =   315
         Index           =   8
         Left            =   660
         TabIndex        =   40
         Top             =   1920
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "iC4"
         Height          =   315
         Index           =   7
         Left            =   660
         TabIndex        =   36
         Top             =   1560
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C3"
         Height          =   315
         Index           =   6
         Left            =   660
         TabIndex        =   32
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C2"
         Height          =   315
         Index           =   5
         Left            =   660
         TabIndex        =   28
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C1"
         Height          =   315
         Index           =   4
         Left            =   660
         TabIndex        =   24
         Top             =   480
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C1"
         Height          =   315
         Index           =   22
         Left            =   2070
         TabIndex        =   25
         Top             =   480
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C2"
         Height          =   315
         Index           =   24
         Left            =   2070
         TabIndex        =   29
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C3"
         Height          =   315
         Index           =   26
         Left            =   2070
         TabIndex        =   33
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "iC4"
         Height          =   315
         Index           =   28
         Left            =   2070
         TabIndex        =   37
         Top             =   1560
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "nC4"
         Height          =   315
         Index           =   30
         Left            =   2070
         TabIndex        =   41
         Top             =   1920
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "iC5"
         Height          =   315
         Index           =   32
         Left            =   2085
         TabIndex        =   45
         Top             =   2280
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "nC5"
         Height          =   315
         Index           =   34
         Left            =   2070
         TabIndex        =   49
         Top             =   2640
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C1"
         Height          =   315
         Index           =   23
         Left            =   3480
         TabIndex        =   26
         Top             =   480
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C2"
         Height          =   315
         Index           =   25
         Left            =   3480
         TabIndex        =   30
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "C3"
         Height          =   315
         Index           =   27
         Left            =   3480
         TabIndex        =   34
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "iC4"
         Height          =   315
         Index           =   29
         Left            =   3480
         TabIndex        =   38
         Top             =   1560
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "nC4"
         Height          =   315
         Index           =   31
         Left            =   3480
         TabIndex        =   42
         Top             =   1920
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "iC5"
         Height          =   315
         Index           =   33
         Left            =   3480
         TabIndex        =   46
         Top             =   2280
         Width           =   1245
      End
      Begin VB.TextBox txtGas 
         DataField       =   "nC5"
         Height          =   315
         Index           =   35
         Left            =   3480
         TabIndex        =   50
         Top             =   2640
         Width           =   1245
      End
      Begin VB.Shape boxMaxAlkane 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H0000FF00&
         Height          =   2760
         Left            =   3450
         Top             =   240
         Width           =   1305
      End
      Begin VB.Shape boxMinAlkane 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H00000000&
         Height          =   2760
         Left            =   2040
         Top             =   240
         Width           =   1305
      End
      Begin VB.Shape boxAveAlkane 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H00FF0000&
         Height          =   2760
         Left            =   630
         Top             =   225
         Width           =   1305
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "nC5"
         Height          =   375
         Index           =   13
         Left            =   -30
         TabIndex        =   47
         Top             =   2700
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "iC5"
         Height          =   375
         Index           =   12
         Left            =   -30
         TabIndex        =   43
         Top             =   2370
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "nC4"
         Height          =   375
         Index           =   11
         Left            =   -30
         TabIndex        =   39
         Top             =   1995
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "iC4"
         Height          =   375
         Index           =   10
         Left            =   -30
         TabIndex        =   35
         Top             =   1620
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "C3"
         Height          =   375
         Index           =   9
         Left            =   -30
         TabIndex        =   31
         Top             =   1260
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "C2"
         Height          =   375
         Index           =   8
         Left            =   -30
         TabIndex        =   27
         Top             =   915
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "C1"
         Height          =   375
         Index           =   7
         Left            =   -30
         TabIndex        =   23
         Top             =   555
         Width           =   555
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Average"
         Height          =   225
         Left            =   750
         TabIndex        =   20
         Top             =   255
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Minimum"
         Height          =   225
         Left            =   2160
         TabIndex        =   21
         Top             =   255
         Width           =   1185
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Maximum"
         Height          =   225
         Left            =   3570
         TabIndex        =   22
         Top             =   255
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Calculated"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   3195
      TabIndex        =   62
      Top             =   9495
      Width           =   1845
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ch"
         Height          =   315
         Index           =   58
         Left            =   690
         Locked          =   -1  'True
         TabIndex        =   120
         TabStop         =   0   'False
         Top             =   1730
         Width           =   975
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Wh"
         Height          =   315
         Index           =   16
         Left            =   690
         Locked          =   -1  'True
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Bh"
         Height          =   315
         Index           =   17
         Left            =   690
         Locked          =   -1  'True
         TabIndex        =   66
         TabStop         =   0   'False
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox txtGas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         DataField       =   "Ch"
         Height          =   315
         Index           =   18
         Left            =   690
         Locked          =   -1  'True
         TabIndex        =   68
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox txtGas 
         Alignment       =   2  'Center
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   345
         Index           =   19
         Left            =   105
         TabIndex        =   69
         TabStop         =   0   'False
         Top             =   1305
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "O2/N2"
         Height          =   375
         Index           =   22
         Left            =   -30
         TabIndex        =   121
         Top             =   1770
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Wh"
         Height          =   375
         Index           =   4
         Left            =   90
         TabIndex        =   63
         Top             =   315
         Width           =   495
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Bh"
         Height          =   375
         Index           =   5
         Left            =   -30
         TabIndex        =   65
         Top             =   675
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Ch"
         Height          =   375
         Index           =   6
         Left            =   -30
         TabIndex        =   67
         Top             =   1005
         Width           =   615
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3540
      TabIndex        =   73
      Top             =   11790
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   2250
      TabIndex        =   72
      Top             =   11790
      Width           =   1095
   End
   Begin PDSIGraphing.PDSIGraph PDSIGraph1 
      Height          =   11610
      Left            =   5070
      TabIndex        =   70
      TabStop         =   0   'False
      Top             =   60
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   20479
   End
   Begin PDSIGraphing.PDSIGraph graMorningGas 
      Height          =   11625
      Left            =   9300
      TabIndex        =   71
      TabStop         =   0   'False
      Top             =   45
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   20505
   End
   Begin MSComctlLib.StatusBar sbrIntervalGas 
      Height          =   315
      Left            =   5130
      TabIndex        =   77
      Top             =   11820
      Width           =   3765
      _ExtentX        =   6641
      _ExtentY        =   556
      ShowTips        =   0   'False
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
            Text            =   "XCor"
            TextSave        =   "XCor"
            Key             =   "pnlXCorLabel"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1058
            MinWidth        =   1058
            Text            =   "555.55"
            TextSave        =   "555.55"
            Key             =   "pnlXCorData"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
            Text            =   "YCor"
            TextSave        =   "YCor"
            Key             =   "pnlYCorLabel"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1349
            MinWidth        =   1235
            Text            =   "99999.99"
            TextSave        =   "99999.99"
            Key             =   "pnlYCorData"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblPeaks 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Hide Peaks"
      Enabled         =   0   'False
      Height          =   465
      Left            =   13710
      TabIndex        =   83
      Top             =   1770
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label lblIntervals 
      Caption         =   "Intervals"
      Enabled         =   0   'False
      Height          =   285
      Left            =   13620
      TabIndex        =   82
      Top             =   2550
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Base View"
      Height          =   195
      Left            =   13530
      TabIndex        =   81
      Top             =   11190
      Width           =   750
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Top View"
      Height          =   195
      Left            =   13530
      TabIndex        =   80
      Top             =   360
      Width           =   825
   End
End
Attribute VB_Name = "frmGasAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 51
Option Explicit
Dim oCU As PDSIUOM.UOM
Dim ptA1 As CSeriesPoint
Dim ptB1 As CSeriesPoint


Const AveColour = vbBlue
Const MinColour = vbBlack
Const MaxColour = vbGreen

Dim oldPos As Integer
Dim oLineTotalGas As CLine
Dim oLineMinGas As CLine
Dim oLineMaxGas As CLine
Dim dblMinIntervalGas As Double
Dim dblMaxIntervalGas As Double
Dim bTopDepthChanged As Boolean
Dim bBottomDepthChanged As Boolean
Dim bTotalGasChanged As Boolean
Dim bMinGasChanged As Boolean
Dim bMaxGasChanged As Boolean

Dim rsAlkanesUOM As ADODB.Recordset

Public Retval As Integer
Public sMRAuto As String
Public dDate As Date

Private lOldButtonLeft As Long
Private m_PeakMode As Boolean
Public bLoadingData As Boolean

Public VarForLabelN2 As String

Dim XArr As XArrayDB

Dim dblIntervalTop As Double
Dim dblIntervalBottom As Double
Dim bPeakAdded As Boolean
Dim bGasInUnits As Boolean

Dim oPeakSeries As PDSIGraphing.CSeries

Private Declare Function GetSystemMetrics Lib "USER32" (ByVal nIndex As Long) As Long
Private Const SM_CYCAPTION = 4

Const cTotalGas As String = "Gas"
Const cTotalGasField As String = "TotalGas"
Const cHe As String = "He"
Const cH2 As String = "H2"
Const cArgon As String = "Argon"
Const cN2 As String = "N2"
Const cO2 As String = "O2"
Const cCO2 As String = "CO2"
Const cH2S As String = "H2S"

Const ctblMLGasData As String = "tblMLGasData"

Public AverageGas As Double
Public MinGas As Double
Public MaxGas As Double




Private Sub LoadGasTypes()
Dim rs_GasType As ADODB.Recordset
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem
Dim cu As PDSIUOM.UOM

   On Error GoTo err_handler

   Set cu = New PDSIUOM.UOM
   cu.Load cnRweb.connectionString, Cur_DisplayUnit
   
   If StrComp(cu.Label("Gas_Table", "Total_Gas"), "Units", vbTextCompare) = 0 Then
      bGasInUnits = True
   Else
      bGasInUnits = False
   End If
   
   sSql = "SELECT Gas_Type, Gas_Description FROM Gas_Types ORDER BY Gas_Description"

   Set rs_GasType = New ADODB.Recordset
   rs_GasType.CursorLocation = adUseClient
   RWEB_Open
   rs_GasType.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs_GasType.ActiveConnection = Nothing
   RWEB_Close
   
   If rs_GasType.RecordCount > 0 Then
      'rs_GasType.MoveFirst
      'ReDim GasTypes(0 To 1, 0 To rs_GasType.RecordCount)
      'GasTypes = rs_GasType.GetRows(rs_GasType.RecordCount)
      'cboGasTypes.Clear
      
      rs_GasType.MoveFirst
      Set cItem = New TrueDBGrid80.ValueItem
      
      'For i = 0 To UBound(GasTypes, 2)
      '  cboGasTypes.AddItem GasTypes(1, i)
      'Next
      
      Do While Not rs_GasType.EOF
         If Not IsNull(rs_GasType.Fields("Gas_Type").Value) Then
            If rs_GasType.Fields("Gas_Type").Value = "BG" Then
               If Not m_PeakMode Then
                  cItem.Value = rs_GasType.Fields("Gas_Type").Value
                  cItem.DisplayValue = rs_GasType.Fields("Gas_Description").Value
                  dbGasTypes.Columns(0).ValueItems.Add cItem
               End If
            Else
               cItem.Value = rs_GasType.Fields("Gas_Type").Value
               cItem.DisplayValue = rs_GasType.Fields("Gas_Description").Value
               dbGasTypes.Columns(0).ValueItems.Add cItem
            End If
         End If
         rs_GasType.MoveNext
      Loop
   End If
   
   rs_GasType.Close
   
   ReleaseObject rs_GasType

exit_sub:
   ReleaseObject cItem
   ReleaseObject rs_GasType
   RWEB_Close
   
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".LoadGasTypes"
   Resume Next 'exit_sub
Resume

End Sub


Public Sub InitialiseAdd(Optional ByVal AddPeak As Boolean = False)
Dim lBackColour As Long
Dim i As Integer

   On Error Resume Next
   '  Initialise
   
   m_PeakMode = AddPeak
   
graMorningGas.EnableAddPeakMenu = m_PeakMode
'PDSIGraph1.EnableAddPeakMenu = m_PeakMode
   
   If Not m_PeakMode Then
      Me.Caption = "Add Gas"
      btnOK.Caption = "Add"
      btnOK.Enabled = True
      btnOK.Visible = True
      
      btnAddPeak.Enabled = False
      btnAddPeak.Visible = False
   Else
      Me.Caption = "Add Gas Peak"
      btnOK.Enabled = False
      btnOK.Visible = False
   
      btnAddPeak.Enabled = False
      btnAddPeak.Visible = True
   
      btnCancel.Caption = "Close"
   End If
   
   btnCancel.Visible = True
   'lOldButtonLeft = btnOK.left
       
   LoadGasTypes
   
   Set XArr = New XArrayDB
   XArr.ReDim 0, 0, 0, 0
   If m_PeakMode Then
      XArr(XArr.LowerBound(1), 0) = "PK"
   Else
      XArr(XArr.LowerBound(1), 0) = "BG"
      txtGas(2).Text = "BG"
   End If
   Set dbGasTypes.Array = XArr
   dbGasTypes.ReBind 'fresh
   
   ControlsChanged Me, True

   If m_PeakMode Then
      lBackColour = NOEDIT_BACKCOLOUR
      For i = 0 To 10
         txtGas(i).Locked = True 'Not bWriteOK
         txtGas(i).BackColor = lBackColour
      Next
     
      '&H00C0E0FF&
      'For i = 11 To 18
      '   txtGas(i).Locked = True
      '   txtGas(i).BackColor = &HC0E0FF
      '   'txtGas(i).Alignment = vbRightJustify
      'Next
   
      For i = 20 To 36
         txtGas(i).Locked = True 'Not bWriteOK
         txtGas(i).BackColor = lBackColour
      Next

      'ARS-20120625 CO2 & H2S
      For i = 37 To 42
         txtGas(i).Locked = True 'Not bWriteOK
         txtGas(i).BackColor = lBackColour
      Next
      'end of ARS-20120625 CO2 & H2S
      
      'YFC 20230823 He, H2, Argon, O2, N2
      For i = 43 To 57
         txtGas(i).Locked = True 'Not bWriteOK
         txtGas(i).BackColor = lBackColour
      Next
      'End Of YFC 20230823 He, H2, Argon, O2, N2
'REMOVE ME
'      updTotalGas.Enabled = False 'bWriteOK
'      updMinGas.Enabled = False 'bWriteOK
'      updMaxGas.Enabled = False 'bWriteOK
      tbrRefreshInterval.Enabled = False
      tbrAveGas.Buttons(1).Enabled = False
      tbrAveGas.Buttons(2).Enabled = False
      
      tbrMinGas.Buttons(1).Enabled = False
      tbrMinGas.Buttons(2).Enabled = False
      
      tbrMaxGas.Buttons(1).Enabled = False
      tbrMaxGas.Buttons(2).Enabled = False
      
      tbrRefreshInterval.Buttons(1).Enabled = False
   End If
   
   InitialiseIntervalGraph
'   With PDSIGraph1
'      .InitGraph
'      .ChartLabel.Caption = "Interval Gas"
'      .YAxisLabel.Caption = "Depth (" & oCU.Label(ctblMLGasData, "LagDepthMD") & " MDRT)"
'      .XAxisLabel.Caption = "Total Gas (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
'
'      .XAxis.min = graMorningGas.XAxis.min
'      .XAxis.Max = graMorningGas.XAxis.Max
'      .YAxis.min = graMorningGas.YAxis.min
'      .YAxis.Max = graMorningGas.YAxis.Max
'
'      .XAxis.AxisColor = &H808080
'      .XAxis.ShowMinorGridlines = False
'      .XAxis.Unit = graMorningGas.XAxis.Unit
'
'      .YAxis.Reverse = True
'      .YAxis.AxisColor = &H808080 'vbBlue
'      .YAxis.Unit = graMorningGas.YAxis.Unit
'
'      .Refresh
'   End With
   PDSIGraph1.Refresh
End Sub


Public Sub InitialiseEdit()
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint
Dim dblVal As Double
Dim i As Integer

    On Error GoTo err_handler
        
   m_PeakMode = False
graMorningGas.EnableAddPeakMenu = m_PeakMode
PDSIGraph1.EnableAddPeakMenu = m_PeakMode
   
   If bWriteOK Then
      frmGasAE.Caption = "Edit Gas"
   Else
      frmGasAE.Caption = "View Gas"
   End If
   
    btnOK.Caption = "OK"
    btnCancel.Visible = True
    
    btnAddPeak.Enabled = False
    btnAddPeak.Visible = False
    
    LoadGasTypes
    
    Set XArr = New XArrayDB
    XArr.ReDim 0, 0, 0, 0
    
    XArr(XArr.LowerBound(1), 0) = txtGas(2).Text
    
    Set dbGasTypes.Array = XArr
    dbGasTypes.ReBind 'fresh
    ControlsChanged Me, False
    
    'cmbGasType.BoundText = txtGas(2).Text
    
    'lOldButtonLeft = btnOK.left
    'btnOK.left = (frmGasAE.width - btnOK.width) / 2

   'Call txtGas_Validate(0, False)
   dblIntervalTop = val(txtGas(0).Text)
   dblIntervalBottom = val(txtGas(1).Text)
   
   ShowViewWindow
   
   
   GetIntervalGraphData
   GetIntervalAlkanes
      
   ReleaseObject oLineTotalGas
   ReleaseObject oLineMinGas
   ReleaseObject oLineMaxGas
   
   bLoadingData = True
   
   If IsNumeric(txtGas(3).Text) Then
      dblVal = CDbl(txtGas(3).Text)
      ShowTotalGasLine dblVal
'      Set oPtA = New CSeriesPoint
'      Set oPtB = New CSeriesPoint
'      oPtA.X = dblVal ' + 5
'      oPtA.Y = CDbl(txtGas(0).Text)
'      oPtB.X = dblVal
'      oPtB.Y = CDbl(txtGas(1).Text)
'
'      'If oLineTotalGas Is Nothing Then
'         Set oLineTotalGas = PDSIGraph1.Lines.Add("", vbBlue, oPtA, oPtB)
'         oLineTotalGas.Size = 2
'      'Else
'      '   oLineTotalGas.PtA.X = dblVal
'      '   oLineTotalGas.PtB.X = dblVal
'      'End If
'
'      txtGas(3).Text = sngAvgGas
'      updTotalGas.min = sngMinGas
'      updTotalGas.Max = sngMaxGas
      On Error Resume Next
'REMOVE ME
'      If bGasInUnits Then
'         If dblVal < updTotalGas.min Then
'            updTotalGas.min = dblVal
'         End If
'         If dblVal > updTotalGas.Max Then
'            updTotalGas.Max = dblVal
'         End If
'         updTotalGas.Value = dblVal
'      Else
'         If (dblVal * 100) < updTotalGas.min Then
'            updTotalGas.min = dblVal * 100
'         End If
'         If (dblVal * 100) > updTotalGas.Max Then
'            updTotalGas.Max = dblVal * 100
'         End If
'         updTotalGas.Value = dblVal * 100
'      End If
   End If
   
   On Error GoTo err_handler
   If IsNumeric(txtGas(20).Text) Then
      dblVal = CDbl(txtGas(20).Text)
      ShowMinGasLine dblVal
'      Set oPtA = New CSeriesPoint
'      Set oPtB = New CSeriesPoint
'      oPtA.X = dblVal
'      oPtA.Y = CDbl(txtGas(0).Text)
'      oPtB.X = dblVal
'      oPtB.Y = CDbl(txtGas(1).Text)
'
'      Set oLineMinGas = PDSIGraph1.Lines.Add("", vbBlack, oPtA, oPtB)
'      oLineMinGas.Size = 2

      On Error Resume Next
'REMOVE ME
'      If bGasInUnits Then
'         If dblVal < updMinGas.min Then
'            updMinGas.min = dblVal
'         End If
'         If dblVal > updMinGas.Max Then
'            updMinGas.Max = dblVal
'         End If
'         updMinGas.Value = dblVal
'      Else
'         If (dblVal * 100) < updMinGas.min Then
'            updMinGas.min = dblVal * 100
'         End If
'         If (dblVal * 100) > updMinGas.Max Then
'            updMinGas.Max = dblVal * 100
'         End If
'         updMinGas.Value = dblVal * 100
'      End If
   End If
      
   On Error GoTo err_handler
   If IsNumeric(txtGas(21).Text) Then
      dblVal = CDbl(txtGas(21).Text)
      ShowMaxGasLine dblVal
'      Set oPtA = New CSeriesPoint
'      Set oPtB = New CSeriesPoint
'      oPtA.X = dblVal
'      oPtA.Y = CDbl(txtGas(0).Text)
'      oPtB.X = dblVal
'      oPtB.Y = CDbl(txtGas(1).Text)
'
'      Set oLineMaxGas = PDSIGraph1.Lines.Add("", vbGreen, oPtA, oPtB)
'      oLineMaxGas.Size = 2

      On Error Resume Next
'REMOVE ME
'      If bGasInUnits Then
'         If dblVal < updMaxGas.min Then
'            updMaxGas.min = dblVal
'         End If
'         If dblVal > updMaxGas.Max Then
'            updMaxGas.Max = dblVal
'         End If
'         updMaxGas.Value = dblVal
'      Else
'         If (dblVal * 100) < updMaxGas.min Then
'            updMaxGas.min = dblVal * 100
'         End If
'         If (dblVal * 100) > updMaxGas.Max Then
'            updMaxGas.Max = dblVal * 100
'         End If
'         updMaxGas.Value = dblVal * 100
'      End If
   End If
   On Error GoTo err_handler
   
   
   PDSIGraph1.Refresh

exit_sub:
   bLoadingData = False
  
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
   Resume exit_sub
Resume

End Sub


Private Sub btnAddPeak_Click()
Dim sSql As String
Dim sRecID As String
Dim lMaxSeq As Long
Dim ors As ADODB.Recordset
Dim lVar As Long
Dim bGoAgain As Boolean

   On Error GoTo err_handler
   
   bGoAgain = True
   
   sSql = "SELECT MAX(Seq) FROM Gas_Table"
   sSql = sSql & " WHERE MRAuto=" & SqlChar(sMRAuto)
   RWEB_Open
   Set ors = New ADODB.Recordset
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If ors.State = adStateOpen Then
      If Not IsNull(ors.Fields(0).Value) Then
         lMaxSeq = ors.Fields(0).Value
      End If
   End If
   
   ReleaseObject ors
   
   sRecID = CreateGUID
   
   sSql = "INSERT INTO Gas_Table "
   sSql = sSql & "(GAuto,MRAuto,Seq,GDate,Gas_Top_Depth,Gas_Bottom_Depth,Gas_Type"
   sSql = sSql & " ,Total_Gas,C1,C2,C3,iC4,nC4,iC5,nC5,Ratio_C1_Total,Ratio_C2_Total"
   sSql = sSql & " ,Ratio_C3_Total,Ratio_iC4nC4_Total,Ratio_iC5nC5_Total,Wh,Bh,Ch,Remarks,CO2,H2S,He,H2,Argon,O2,N2,O2_N2"
   sSql = sSql & ") "
   sSql = sSql & " VALUES ("
   sSql = sSql & SqlChar(sRecID)
   sSql = sSql & "," & SqlChar(sMRAuto)
   sSql = sSql & "," & Format$(lMaxSeq + 1, "0")
   sSql = sSql & "," & SqlChar(Format$(dDate, "dd-Mmm-yyyy")) 'Format$(lMaxSeq + 1, "0")
   sSql = sSql & "," & oCU.storeY("Gas_Table", "Gas_Top_Depth", txtGas(0).Text)
   sSql = sSql & "," & oCU.storeY("Gas_Table", "Gas_Bottom_Depth", txtGas(1).Text)
   sSql = sSql & "," & SqlChar(dbGasTypes.Columns(0).Value)
   sSql = sSql & "," & oCU.storeY("Gas_Table", "Total_Gas", AverageGas) ' txtGas(3).Text)
   If txtGas(4).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "C1", txtGas(4).Text)
   End If
   
   If txtGas(5).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "C2", txtGas(5).Text)
   End If
   
   If txtGas(6).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "C3", txtGas(6).Text)
   End If
   
   If txtGas(7).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "iC4", txtGas(7).Text)
   End If
   
   If txtGas(8).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "nC4", txtGas(8).Text)
   End If
   
   If txtGas(9).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "iC5", txtGas(9).Text)
   End If
   
   If txtGas(10).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "nC5", txtGas(10).Text)
   End If
   
   
   
   
   
   
   
   
   
   
   For lVar = 11 To 18
      '11->15 - Ratio, 16,17,18->Wh,Bh,Ch
      If Len(txtGas(lVar).Text) > 0 Then
         If IsNumeric(txtGas(lVar).Text) Then
            sSql = sSql & "," & txtGas(lVar).Text
         Else
            sSql = sSql & ",NULL"
         End If
      Else
         sSql = sSql & ",NULL"
      End If
   Next
   
   sSql = sSql & "," & SqlChar(txtGas(36).Text)    'Remarks
   
   If txtGas(37).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "CO2", txtGas(37).Text)  'CO2    'ARS-20120624 Gas Table
   End If
   
   If txtGas(38).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "H2S", txtGas(38).Text)  'H2S    'ARS-20120624
   End If
   
   
   If txtGas(43).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "He", txtGas(43).Text)  'He    'YFC-20230825
   End If
   
   If txtGas(44).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "H2", txtGas(44).Text)  'H2    'YFC-20230825
   End If
   
   If txtGas(45).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "Argon", txtGas(45).Text)  'Argon    'YFC-20230825
   End If
   
   If txtGas(46).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "O2", txtGas(46).Text)  'O2    'YFC-20230825
   End If
   
   If txtGas(47).Text = "" Then
      sSql = sSql & ", NULL"
   Else
      sSql = sSql & "," & oCU.storeY("Gas_Table", "N2", txtGas(47).Text)  'N2    'YFC-20230825
   End If
   
   
   
   
   
   
   
   'O2_N2    'YFC-20230829
   For lVar = 58 To 58
      '58 - O2/N2
      If Len(txtGas(lVar).Text) > 0 Then
         If IsNumeric(txtGas(lVar).Text) Then
            sSql = sSql & "," & txtGas(lVar).Text
         Else
            sSql = sSql & ",NULL"
         End If
      Else
         sSql = sSql & ",NULL"
      End If
   Next
   
   sSql = sSql & ")"
   RWEB_Open
   cnRweb.Execute sSql
  
   bPeakAdded = True
   Retval = (Not bPeakAdded)
   
   bGoAgain = (MsgBox("Peak Record added for Depth " & Format$(txtGas(0).Text, "0.00") & vbCr & vbCr & "Do you want to add another Peak record?", vbQuestion + vbYesNo, "Gas Peak") = vbYes)
   
   If bGoAgain Then
      bLoadingData = False 'True
      
      For lVar = 0 To 1
         txtGas(lVar).Text = ""
         txtGas(lVar).Locked = True
         txtGas(lVar).BackColor = NOEDIT_BACKCOLOUR
      Next
      

      
      'Remarks
      txtGas(36).Text = ""
      txtGas(36).Locked = True
      txtGas(36).BackColor = NOEDIT_BACKCOLOUR
      
      For lVar = 3 To 36 '10
         txtGas(lVar).Text = ""
      Next
      
      'ARS-20120625 CO2 & H2S
      For lVar = 37 To 42
         txtGas(lVar).Text = ""
      Next
      'end of ARS-20120625 CO2 & H2S
      
      'YFC 20230825 He, H2, Argon, O2, N2
      For lVar = 43 To 57
         txtGas(lVar).Text = ""
      Next
      'YFC 20230825 He, H2, Argon, O2, N2
      
'
      bLoadingData = False
      
'      For lVar = 11 To 19
'         txtGas(lVar).Text = ""
'      Next
'
'      For lVar = 11 To 35
'         txtGas(lVar).Text = ""
'      Next

'      For lVar = 58 To 58
'         txtGas(lVar).Text = ""
'      Next
'
      
      btnAddPeak.Enabled = False
   End If
   
exit_sub:
   RWEB_Close
   If Not bGoAgain Then
      Unload Me
   End If
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnAddPeak_Click()"
   Resume exit_sub
 Resume
End Sub

'Private Sub btnAutoQuery_Click()
'Dim sValidate As String
'Dim i As Long
'Dim sNAmes As Variant
'Dim sTopDepth As Single
'Dim sBottomDepth As Single
'Dim rsGasData As ADODB.Recordset
'Dim sSQL As String
'Dim cu As PDSIUOM.UOM
'
'   On Error GoTo err_handler
'
'   sNAmes = Array("Gas_Top_Depth", "Gas_Bottom_Depth")
'   Set cu = New PDSIUOM.UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load cu.ConnectionString, Cur_DisplayUnit
'
'   sValidate = ""
'
'   ' Fields 0-1 are mandatory
'   For i = 0 To 1
'      If Not (Len(txtGas(i).Text) > 0) Then
''         tabGas.Tab = 0
'         sValidate = sNAmes(i) & VMANDATORY
'         Call MoveToTextBox(txtGas(i))
'         GoTo ValidationError
'      End If
'   Next i
'
'   ' Fields (0-1) are doubles
'   For i = 0 To 1
'      If Not (IsValidDouble(txtGas(i).Text)) Or Len(txtGas(i).Text) = 0 Then
''         tabGas.Tab = 0
'         sValidate = sNAmes(i) & VNOTDOUBLE
'         Call MoveToTextBox(txtGas(i))
'         GoTo ValidationError
'      End If
'   Next i
'
'
'   'Set up the screen
'   Screen.MousePointer = vbHourglass
''   Load frmGasData
''   If frmGasData.RetVal = vbCancel Then
''      Unload frmGasData
''      Screen.MousePointer = vbDefault
''      ShowStatus ("Ready")
''   Else
''      'Call frmCuttingsHeader.Initialise(False, False)  ## see comment above
''      Screen.MousePointer = vbDefault
''      ShowStatus ("Ready")
''      frmGasData.Show vbModal
''   End If
'
'   'sSQL = "SELECT LagDepthMD,TotalGas,C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
'
'   sSQL = "SELECT MIN(TotalGas) AS MinGas, MAX(TotalGas) AS MaxGas, SUM(TotalGas) AS SumGas, COUNT(LagDepthMD) AS NumRecs" ',C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
'   sSQL = sSQL & ", MIN(C1) AS MinC1, MAX(C1) AS MaxC1, SUM(C1) AS SumC1 "
'   sSQL = sSQL & ", MIN(C2) AS MinC2, MAX(C2) AS MaxC2, SUM(C2) AS SumC2 "
'   sSQL = sSQL & ", MIN(C3) AS MinC3, MAX(C3) AS MaxC3, SUM(C3) AS SumC3 "
'   sSQL = sSQL & ", MIN(iC4) AS Min_iC4, MAX(iC4) AS Max_iC4, SUM(iC4) AS Sum_iC4 "
'   sSQL = sSQL & ", MIN(nC4) AS Min_nC4, MAX(nC4) AS Max_nC4, SUM(nC4) AS Sum_nC4 "
'   sSQL = sSQL & ", MIN(iC5) AS Min_iC5, MAX(iC5) AS Max_iC5, SUM(iC5) AS Sum_iC5 "
'   sSQL = sSQL & ", MIN(nC5) AS Min_nC5, MAX(nC5) AS Max_nC5, SUM(nC5) AS Sum_nC5 "
'   sSQL = sSQL & " FROM tblMLGasData " _
'      & " WHERE HoleId = " & SqlChar(HoleId)
'   'szSQL = szSQL & " AND TotalGas>=0"
'   sTopDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(0).Text, "0.00")) 'vDepth, "0.00"))
'   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
'     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
'   sBottomDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(1).Text, "0.00")) 'vDepth, "0.00")
'   sSQL = sSQL & " AND (LagDepthMD >= " & sTopDepth & " AND LagDepthMD <= " & sBottomDepth & ")"
'   'szSQL = szSQL & "ORDER BY LagDepthMD "
'
'   Set rsGasData = Nothing
'   Set rsGasData = New ADODB.Recordset
'   rsGasData.CursorLocation = adUseClient
'   RWEB_Open
'   rsGasData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
'   Set rsGasData.ActiveConnection = Nothing
'   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
'   RWEB_Close
'
'
'   On Error GoTo err_handler
'   If rsGasData.State = adStateOpen Then
'      If rsGasData.RecordCount = 0 Then
'         MsgBox "No records between " & frmGasAE.txtGas(0).Text _
'            & " and " & frmGasAE.txtGas(1).Text, vbInformation + vbOK, "No Data"
'         GoTo exit_sub
'      End If
'
'      'Average Gas
'      txtGas(3).Text = Format(cu.getX(ctblMLGasData, "TotalGas", rsGasData.Fields("SumGas").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(20).Text = Format(cu.getX(ctblMLGasData, "TotalGas", rsGasData.Fields("MinGas").Value), "0.00")
'      txtGas(21).Text = Format(cu.getX(ctblMLGasData, "TotalGas", rsGasData.Fields("MaxGas").Value), "0.00")
'
'      txtGas(4).Text = Format(cu.getX(ctblMLGasData, "C1", rsGasData.Fields("SumC1").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(22).Text = Format(cu.getX(ctblMLGasData, "C1", rsGasData.Fields("MinC1").Value), "0.00")
'      txtGas(23).Text = Format(cu.getX(ctblMLGasData, "C1", rsGasData.Fields("MaxC1").Value), "0.00")
'
'      txtGas(5).Text = Format(cu.getX(ctblMLGasData, "C2", rsGasData.Fields("SumC2").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(24).Text = Format(cu.getX(ctblMLGasData, "C2", rsGasData.Fields("MinC2").Value), "0.00")
'      txtGas(25).Text = Format(cu.getX(ctblMLGasData, "C2", rsGasData.Fields("MaxC2").Value), "0.00")
'
'      txtGas(6).Text = Format(cu.getX(ctblMLGasData, "C3", rsGasData.Fields("SumC3").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(26).Text = Format(cu.getX(ctblMLGasData, "C3", rsGasData.Fields("MinC3").Value), "0.00")
'      txtGas(27).Text = Format(cu.getX(ctblMLGasData, "C3", rsGasData.Fields("MaxC3").Value), "0.00")
'
'      txtGas(7).Text = Format(cu.getX(ctblMLGasData, "iC4", rsGasData.Fields("Sum_iC4").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(28).Text = Format(cu.getX(ctblMLGasData, "iC4", rsGasData.Fields("Min_iC4").Value), "0.00")
'      txtGas(29).Text = Format(cu.getX(ctblMLGasData, "iC4", rsGasData.Fields("Max_iC4").Value), "0.00")
'
'      txtGas(8).Text = Format(cu.getX(ctblMLGasData, "nC4", rsGasData.Fields("Sum_nC4").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(30).Text = Format(cu.getX(ctblMLGasData, "nC4", rsGasData.Fields("Min_nC4").Value), "0.00")
'      txtGas(31).Text = Format(cu.getX(ctblMLGasData, "nC4", rsGasData.Fields("Max_nC4").Value), "0.00")
'
'      txtGas(9).Text = Format(cu.getX(ctblMLGasData, "iC5", rsGasData.Fields("Sum_iC5").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(32).Text = Format(cu.getX(ctblMLGasData, "iC5", rsGasData.Fields("Min_iC5").Value), "0.00")
'      txtGas(33).Text = Format(cu.getX(ctblMLGasData, "iC5", rsGasData.Fields("Max_iC5").Value), "0.00")
'
'      txtGas(10).Text = Format(cu.getX(ctblMLGasData, "nC5", rsGasData.Fields("Sum_nC5").Value) / rsGasData.Fields("NumRecs").Value, "0.00")
'      txtGas(34).Text = Format(cu.getX(ctblMLGasData, "nC5", rsGasData.Fields("Min_nC5").Value), "0.00")
'      txtGas(35).Text = Format(cu.getX(ctblMLGasData, "nC5", rsGasData.Fields("Max_nC5").Value), "0.00")
'
'
'      Set XArr = New XArrayDB
'      XArr.ReDim 0, 0, 0, 0
'      txtGas(2).Text = "BG"
'      XArr(XArr.LowerBound(1), 0) = txtGas(2).Text
'
'      Set dbGasTypes.Array = XArr
'      dbGasTypes.Rebind 'fresh
'
'   Else
'      MsgBox "No records between " & frmGasAE.txtGas(0).Text _
'         & " and " & frmGasAE.txtGas(1).Text, vbInformation + vbOK, "No Data"
'      GoTo exit_sub
'   End If
'
''   sString = sString & frmMorning.sReportText
''
''   i = txtInt(6).SelStart
''   sOld = txtInt(6).Text
''   txtInt(6).Text = Left$(sOld, i) & _
''   sString & _
''   Mid$(sOld, i + 1, Len(sOld))
'
'exit_sub:
'   ShowStatus "Ready"
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'ValidationError:
'   ' A validation error has occurred
'   MsgBox (VERRORMSG & sValidate)
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".btnAutoQuery_Click"
'End Sub


Private Sub btnCancel_Click()
   If Not m_PeakMode Then
      Retval = Cancel
   Else
      Retval = (Not bPeakAdded)
   End If
    'btnOK.left = lOldButtonLeft
   Hide
End Sub


Private Sub UpdateProportions()
Dim dtotal As Double
Dim dTemp As Double
Dim dTemp2 As Double
Dim dTemp3 As Double
Dim i As Integer
Dim Wh As Double    ' Modified by PB on the 7/6/97
Dim Bh As Double
Dim ch As Double
    
   On Error Resume Next
    
    ' Updates the gas proportions
    ' Avoid divide by zero errors
    dtotal = 0
    ' Add C1 to C5
    For i = 4 To 10
        dtotal = dtotal + S2D(txtGas(i).Text)
    Next i
    
    ' Calculate Alkane Ratio's.
    If dtotal > 0# Then
        txtGas(11).Text = Format((100# * S2D(txtGas(4).Text) / dtotal), "Fixed")
        txtGas(12).Text = Format((100# * S2D(txtGas(5).Text) / dtotal), "Fixed")
        txtGas(13).Text = Format((100# * S2D(txtGas(6).Text) / dtotal), "Fixed")
        txtGas(14).Text = Format((100# * (S2D(txtGas(7).Text) + S2D(txtGas(8).Text)) / dtotal), "Fixed")
        txtGas(15).Text = Format((100# * (S2D(txtGas(9).Text) + S2D(txtGas(10).Text)) / dtotal), "Fixed")
    Else
        For i = 11 To 15
            txtGas(i).Text = ""
        Next i
    End If
    
    ' Wh = 100 * (c2+c3+c4+c5)/ctotal
    If dtotal > 0# Then
        dTemp = 0#
        For i = 5 To 10
            dTemp = dTemp + S2D(txtGas(i).Text)
        Next i
        txtGas(16).Text = Format(100# * dTemp / dtotal, "Fixed")
    Else
        txtGas(16).Text = ""
    End If
    
    ' Bh = 100* (c1+c2)/(c3+c4+c5)
    ' Modified by PB - Fomula correct by PB 25/4/97
    dTemp2 = 0#
    For i = 6 To 10
        dTemp2 = dTemp2 + S2D(txtGas(i).Text)
    Next i
    dTemp = S2D(txtGas(4).Text) + S2D(txtGas(5).Text)
    If dTemp2 > 0# Then
        'txtGas(17).Text = Format (100# * dTemp / dTemp2, "Fixed")  Removed the 100# *
        txtGas(17).Text = Format(dTemp / dTemp2, "Fixed")
    Else
        txtGas(17).Text = ""
    End If
    
    ' Ch = 100* (c4+c5)/c3
    ' Modified by PB on the 25/4/97
    dTemp2 = 0#
    For i = 7 To 10
        dTemp2 = dTemp2 + S2D(txtGas(i).Text)
    Next i
    dTemp = S2D(txtGas(6).Text)
    If dTemp > 0# Then
        'txtGas(18).Text = Format(100# * dTemp2 / dTemp, "Fixed")Removed the 100# *
        txtGas(18).Text = Format(dTemp2 / dTemp, "Fixed")
    Else
        txtGas(18).Text = ""
    End If
    
    dTemp3 = S2D(txtGas(47).Text)
    If dTemp3 > 0# Then
      Dim cu1 As UOM
      Set cu1 = New UOM
      cu1.connectionString = cnRweb.connectionString
      cu1.Load cu1.connectionString, Cur_DisplayUnit
      
'      If cu1.Label("Gas_Table", "O2_N2") = "%" Or (cu1.Label("Gas_Table", "O2_N2") = "volpercent") Then
'          txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "0.0000")
'      ElseIf cu1.Label("Gas_Table", "O2_N2") = "ppm" Then
'          txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "0")
'      Else
'          txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "0.00")
'      End If
'      'txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "Fixed")

      txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "0.00")
    Else
      txtGas(58).Text = ""
    End If
    
    'Evaluate the Results and Place into text box.
    'Modified by PB on the 7/5/97
    
    Wh = S2D(txtGas(16).Text)
    Bh = S2D(txtGas(17).Text)
    ch = S2D(txtGas(18).Text)
    
    If Wh < 0.5 And Bh > 100 Then
        txtGas(19).Text = "Dry Gas..."
    Else
        If Wh > 0.5 And Wh < 17.5 And Bh > Wh And Bh < 100 Then
            txtGas(19).Text = "Productive Gas.."
        Else
           If Wh > 0.5 And Wh < 17.5 And Bh < Wh And ch < 0.5 Then
               txtGas(19).Text = "Gas Condensate.."
           Else
               If Wh > 0.5 And Wh < 17.5 And Bh < Wh And ch > 0.5 Then
                   txtGas(19).Text = "High GOR Oil..."
               Else
                   If Wh > 17.5 And Wh < 40# And Bh < Wh And Bh > (Wh * 0.5) Then
                       txtGas(19).Text = "Productive Oil..."
                   Else
                       If Wh > 17.5 And Wh < 40# And Bh < Wh And Bh < (Wh * 0.5) Then
                           txtGas(19).Text = "Residual Oil..."
                       Else
                           txtGas(19).Text = "Water ??"
                       End If
                   End If
               End If
          End If
       End If
    End If

End Sub


Private Sub btnOK_Click()
    If ValidateGas Then
        'btnOK.left = lOldButtonLeft
        Retval = ok
        Hide
    End If
End Sub

Private Function ValidateGas() As Boolean
On Error Resume Next
    Dim sValidate As String
    Dim i As Integer
    
    Dim sNAmes As Variant
    sNAmes = Array("Gas Top Depth", "Gas Bottom Depth", _
                    "Gas Type", "Total Gas", _
                    "C1", "C2", "C3", "iC4", "nC4", _
                    "iC5", "nC5", "11", "12", "13", "14", "15", "16", "17", "18", "19", "Minimum Gas", "Maximum Gas", "Minimum C1", "Maximum C1", "Minimum C2", "Maximum C2", "Minimum C3", "Maximum C3", "Minimum iC4", "Maximum iC4", "Minimum nC4", "Maximum nC4", "Minimum iC5", "Maximum iC5", "Minimum nC5", "Maximum nC5", 58)
    
    sValidate = ""
    ValidateGas = False
    
    ' Fields 0-1 are mandatory
    For i = 0 To 1
        If Not (Len(txtGas(i).Text) > 0) Then
'            tabGas.Tab = 0
            sValidate = sNAmes(i) & VMANDATORY
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    
    ' Fields (0-1,3-18) are doubles
    For i = 0 To 1
        If Not (IsValidDouble(txtGas(i).Text)) Or Len(txtGas(i).Text) = 0 Then
'            tabGas.Tab = 0
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    For i = 3 To 18
        If Not (IsValidDouble(txtGas(i).Text)) Then
'            If i > 3 Then
'                tabGas.Tab = 1
'            Else
'                tabGas.Tab = 0
'            End If
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    
    For i = 20 To 35
        If Not (IsValidDouble(txtGas(i).Text)) Then
'            If i > 3 Then
'                tabGas.Tab = 1
'            Else
'                tabGas.Tab = 0
'            End If
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    
    'ARS-20120625 CO2 & H2S
    For i = 37 To 42
        If Not (IsValidDouble(txtGas(i).Text)) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    'end of ARS-20120625 CO2 & H2S
    
    'YFC 20230825 He, H2, Argon, O2, N2
    For i = 43 To 57
        If Not (IsValidDouble(txtGas(i).Text)) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    'end of 'YFC 20230825 He, H2, Argon, O2, N2
    
    'YFC 20230629 O2/N2
    For i = 58 To 58
        If Not (IsValidDouble(txtGas(i).Text)) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGas(i))
            GoTo ValidationError
        End If
    Next i
    
    ValidateGas = True
Exit Function
    

ValidationError:
    ' A validation error has occurred
     MsgBox (VERRORMSG & sValidate)
    ValidateGas = False
 
End Function





Private Sub chkTotalGasIn_Click()
   GetMorningReportGraphData False
   ShowViewWindow
End Sub

Private Sub dbGasTypes_ComboSelect(ByVal ColIndex As Integer)
    txtGas(2).Text = dbGasTypes.Columns(0).Value  '(0, cboGasTypes.ListIndex)
End Sub


Private Sub Form_Activate()
    txtGas(0).SetFocus
End Sub



'Private Sub Form_DblClick()
'   graMorningGas.SelectZoomTool
'End Sub

Private Sub settingSeries(ByVal graMorning As PDSIGraph, ByRef oGasSeries As PDSIGraphing.CSeries, ByVal pSeriesName As String, ByVal colour As ColorConstants)
   Set oGasSeries = graMorning.Series.Add(pSeriesName, "")
   oGasSeries.SeriesShape = stLine
   oGasSeries.SeriesShapeSize = 1
   oGasSeries.SeriesShapeColor = colour
End Sub


'Add YFC 20260128 For Flag Enable Track Scanning
Private Function getFlagForEnableTrackScanning() As Boolean
   Dim bTrackScanning As Boolean
   bTrackScanning = False
   If optTotalGas.Value = True Then
      bTrackScanning = (optTotalGas.Value = True) 'True
   ElseIf OptHe.Value = True Then
      bTrackScanning = (OptHe.Value = True) 'True
   ElseIf OptH2.Value = True Then
      bTrackScanning = (OptH2.Value = True) 'True
   ElseIf OptArgon.Value = True Then
      bTrackScanning = (OptArgon.Value = True) 'True
   ElseIf OptN2.Value = True Then
      bTrackScanning = (OptN2.Value = True) 'True
   ElseIf OptO2.Value = True Then
      bTrackScanning = (OptO2.Value = True) 'True
   ElseIf OptCO2.Value = True Then
      bTrackScanning = (OptCO2.Value = True) 'True
   ElseIf OptH2S.Value = True Then
      bTrackScanning = (OptH2S.Value = True) 'True
   End If
   getFlagForEnableTrackScanning = bTrackScanning
End Function

'Add YFC 20260128 For Get Query Total Gas Type
Private Function getQuery() As String
   Dim sSql As String
   If optTotalGas.Value = True Then
      sSql = "SELECT GDAuto,TotalGas,TotalGasIn,LagDepthMD "
   ElseIf OptHe.Value = True Then
      sSql = "SELECT GDAuto,He,TotalGas,LagDepthMD "
   ElseIf OptH2.Value = True Then
      sSql = "SELECT GDAuto,H2,TotalGas,LagDepthMD "
   ElseIf OptArgon.Value = True Then
      sSql = "SELECT GDAuto,Argon,TotalGas,LagDepthMD "
   ElseIf OptN2.Value = True Then
      sSql = "SELECT GDAuto,N2,TotalGas,LagDepthMD "
   ElseIf OptO2.Value = True Then
      sSql = "SELECT GDAuto,O2,TotalGas,LagDepthMD "
   ElseIf OptCO2.Value = True Then
      sSql = "SELECT GDAuto,CO2,TotalGas,LagDepthMD "
   ElseIf OptH2S.Value = True Then
      sSql = "SELECT GDAuto,H2S,TotalGas,LagDepthMD "
   Else
      sSql = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5,CO2,H2S,He,H2,Argon,O2,N2 "  'ARS-20120625 CO2 & H2S
   End If
   getQuery = sSql
End Function

'Add YFC 20260128 For Panel Name
Private Sub showPanelLabel(ByVal pStatusBar As StatusBar)
   With pStatusBar
      If optTotalGas.Value = True Then
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
      ElseIf OptHe.Value = True Then
         '.Panels("pnlXCorLabel").Text = cHe & " (" & oCU.Label(ctblMLGasData, cHe) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cHe) & ")"
      ElseIf OptH2.Value = True Then
         '.Panels("pnlXCorLabel").Text = cH2 & " (" & oCU.Label(ctblMLGasData, cH2) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cH2) & ")"
      ElseIf OptArgon.Value = True Then
         '.Panels("pnlXCorLabel").Text = cArgon & " (" & oCU.Label(ctblMLGasData, cArgon) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cArgon) & ")"
      ElseIf OptN2.Value = True Then
         '.Panels("pnlXCorLabel").Text = cN2 & " (" & oCU.Label(ctblMLGasData, cN2) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cN2) & ")"
      ElseIf OptO2.Value = True Then
         '.Panels("pnlXCorLabel").Text = cO2 & " (" & oCU.Label(ctblMLGasData, cO2) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cO2) & ")"
      ElseIf OptCO2.Value = True Then
         '.Panels("pnlXCorLabel").Text = cCO2 & " (" & oCU.Label(ctblMLGasData, cCO2) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cCO2) & ")"
      ElseIf OptH2S.Value = True Then
         '.Panels("pnlXCorLabel").Text = cH2S & " (" & oCU.Label(ctblMLGasData, cH2S) & ")"
         .Panels("pnlXCorLabel").Text = cTotalGas & " (" & oCU.Label(ctblMLGasData, cH2S) & ")"
      End If
   End With
End Sub

'Add YFC 20260128 For Label Name
Private Sub showPanelGraph(ByVal pGraph As PDSIGraph)
   With pGraph
      If optTotalGas.Value = True Then
         .XAxisLabel.Caption = cTotalGas & " (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
      ElseIf OptHe.Value = True Then
         .XAxisLabel.Caption = cHe & " (" & oCU.Label(ctblMLGasData, cHe) & ")"
      ElseIf OptH2.Value = True Then
         .XAxisLabel.Caption = cH2 & " (" & oCU.Label(ctblMLGasData, cH2) & ")"
      ElseIf OptArgon.Value = True Then
         .XAxisLabel.Caption = cArgon & " (" & oCU.Label(ctblMLGasData, cArgon) & ")"
      ElseIf OptN2.Value = True Then
         .XAxisLabel.Caption = cN2 & " (" & oCU.Label(ctblMLGasData, cN2) & ")"
         VarForLabelN2 = oCU.Label(ctblMLGasData, cN2)
      ElseIf OptO2.Value = True Then
         .XAxisLabel.Caption = cO2 & " (" & oCU.Label(ctblMLGasData, cO2) & ")"
      ElseIf OptCO2.Value = True Then
         .XAxisLabel.Caption = cCO2 & " (" & oCU.Label(ctblMLGasData, cCO2) & ")"
      ElseIf OptH2S.Value = True Then
         .XAxisLabel.Caption = cH2S & " (" & oCU.Label(ctblMLGasData, cH2S) & ")"
      End If
   End With
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim objColumn As TrueDBGrid80.Column
Dim lBackColour As Long
Dim viColumn As TrueDBGrid80.ValueItems
 
Set oPeakSeries = Nothing

   FontFormControls Me
   
   Set oCU = New PDSIUOM.UOM
   oCU.connectionString = cnRweb.connectionString
   oCU.Load oCU.connectionString, Cur_DisplayUnit

   tbrRefreshInterval.ImageList = mdiGeois.imlInterpolate
   tbrRefreshInterval.Buttons(1).Image = "imgRefresh"
   'tbrRefreshInterval.DisabledImageList = mdiGeois.imlInterpolateDisabled

   Retval = Cancel
   
   With sbrMorningGas
      Call showPanelLabel(sbrMorningGas)
'      .Panels("pnlXCorLabel").Text = "Gas (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
      .Panels("pnlYCorLabel").Text = "Depth (" & oCU.Label(ctblMLGasData, "LagDepthMD") & " MDRT)"
      .Panels("pnlXCorData").Text = ""
      .Panels("pnlYCorData").Text = ""
   End With
   
   With sbrIntervalGas
      Call showPanelLabel(sbrIntervalGas)
      '.Panels("pnlXCorLabel").Text = "Gas (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
      .Panels("pnlYCorLabel").Text = "Depth (" & oCU.Label(ctblMLGasData, "LagDepthMD") & " MDRT)"
      .Panels("pnlXCorData").Text = ""
      .Panels("pnlYCorData").Text = ""
   End With
   
   With PDSIGraph1
      .InitGraph
      '.EnableTrackScanning = True
      .EnableTracking = True
      
      .Series.Add "Gas", "Trend"
      .Series(1).SeriesShape = stTube 'Line
      .Series(1).SeriesShapeSize = 1
      .Series(1).SeriesShapeColor = vbRed
   
      .ChartLabel.Caption = "Interval Gas"
      .YAxisLabel.Caption = "Depth ( " & oCU.Label(ctblMLGasData, "LagDepthMD") & "MDRT)"
      
      Call showPanelGraph(PDSIGraph1)
      '.XAxisLabel.Caption = "Total Gas (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
   End With
   
   PDSIGraph1.Visible = True
   PDSIGraph1.Refresh
   

    With dbGasTypes
        .ColumnHeaders = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSizing = False
        
        .TabAction = dbgControlNavigation
        
        'Setup read-write security
        .AllowAddNew = False
        .AllowDelete = False 'bWriteOK
        .AllowUpdate = bWriteOK
        
        Do While .Columns.Count > 0 '1
            .Columns.Remove 0 '1
        Loop
        Set objColumn = .Columns.Add(.Columns.Count)
  '      Set objColumn = .Columns(0)
        
        objColumn.Visible = True
        objColumn.Locked = False 'Not .Visible
        objColumn.AllowSizing = False
        
        .Splits(0).ScrollBars = dbgNone
        .RowHeight = .Height - (Screen.TwipsPerPixelY * 3)
        .Columns(0).Width = .Width - (Screen.TwipsPerPixelX * 3)
        .RecordSelectors = False
        
        .Columns(0).DropDownList = True
        Set viColumn = .Columns(0).ValueItems
        
        viColumn.Presentation = dbgComboBox
        viColumn.Translate = True
        viColumn.MaxComboItems = 10
        viColumn.Clear
    
'        .Columns(0).ButtonAlways = True
        .ScrollBars = dbgNone
        
    End With
    
    On Error GoTo err_handler
  
    
'  Set db = DAO.OpenDatabase(sdbpathname)
'  Set rs_GasType = db.OpenRecordset(sSQL, dbOpenDynaset, dbOptimistic)
'  On Error Resume Next
'  rs_GasType.MoveLast
'  On Error GoTo err_handler
  
  
 ' db.Close
 ' Set db = Nothing
  
  'xCentre Me
    
   UpdateProportions
'  tabGas.Enabled = True
'  tabGas.Tab = 0
'  Text1(0).Visible = False
'  Text1(1).Visible = False
'  Text1(2).Visible = False
   
'   lblAveAlkane.BackColor = AveColour
'   lblMinAlkane.BackColor = MinColour
'   lblMaxAlkane.BackColor = MaxColour
   
   lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   
   For i = 0 To 1
      txtRange(i).Locked = Not bWriteOK
      txtRange(i).BackColor = lBackColour
   Next
   
   For i = 0 To 10
      txtGas(i).Locked = Not bWriteOK
      txtGas(i).BackColor = lBackColour
   Next
  
   '&H00C0E0FF&
   For i = 11 To 18
      txtGas(i).Locked = True
      txtGas(i).BackColor = &HC0E0FF
      txtGas(i).Alignment = vbRightJustify
   Next

   For i = 20 To 36
      txtGas(i).Locked = Not bWriteOK
      txtGas(i).BackColor = lBackColour
   Next

   'ARS-20120625 CO2 & H2S
   For i = 37 To 42
      txtGas(i).Locked = Not bWriteOK
      txtGas(i).BackColor = lBackColour
   Next
   'end of ARS-20120625 CO2 & H2S
   
   'YFC-20230825 He, H2, Argon, O2, N2
   For i = 43 To 57
      txtGas(i).Locked = Not bWriteOK
      txtGas(i).BackColor = lBackColour
   Next
   
   'YFC-20230829 O2/N2
   For i = 58 To 58
      txtGas(i).Locked = True
      txtGas(i).BackColor = &HC0E0FF
      txtGas(i).Alignment = vbRightJustify
   Next

'REMOVE ME
'   updTotalGas.Enabled = bWriteOK
'   updMinGas.Enabled = bWriteOK
'   updMaxGas.Enabled = bWriteOK
   'tbrAveGas.Enabled = bWriteOK
   
   tbrAveGas.Buttons(1).Enabled = bWriteOK
   tbrAveGas.Buttons(2).Enabled = bWriteOK
   
   tbrMinGas.Buttons(1).Enabled = bWriteOK
   tbrMinGas.Buttons(2).Enabled = bWriteOK
   
   tbrMaxGas.Buttons(1).Enabled = bWriteOK
   tbrMaxGas.Buttons(2).Enabled = bWriteOK
   
   tbrRefreshInterval.Buttons(1).Enabled = bWriteOK
   
'  cboGasTypes.Locked = Not bWriteOK
'  cboGasTypes.BackColor = lBackColour
  
  dbGasTypes.Columns(0).Locked = Not bWriteOK
  dbGasTypes.Columns(0).BackColor = lBackColour
  
  LoadGasTypes
  GetMorningReportGraphData
  'Call txtGas_Validate(0, False)
  
  Dim iFullFormHeigth As Integer
  Dim iDisplayHeight As Integer
   
  
   
  iFullFormHeigth = 12645 'Screen.Height
  iDisplayHeight = Screen.Height '- GetSystemMetrics(SM_CYCAPTION)

   If iDisplayHeight - 500 >= iFullFormHeigth Then
    VScroll.Visible = False
    iDisplayHeight = iFullFormHeigth
   Else
    VScroll.Visible = True
    iFullFormHeigth = 13345
    'iDisplayHeight = iFullFormHeigth + 500
   End If

  Me.Height = iDisplayHeight
  
  With VScroll
      .Height = Me.ScaleHeight
      .min = 0
      .Max = iFullFormHeigth - iDisplayHeight
      .SmallChange = Screen.TwipsPerPixelY * 10
      .LargeChange = .SmallChange
  End With
  
'  VScroll.Max = (frmGasAE.Height - Me.Height) + 500
'  VScroll.SmallChange = 50
'  VScroll.LargeChange = 100
  
exit_sub:
   'RWEB_Close
   ReleaseObject objColumn
   ReleaseObject viColumn
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume Next 'exit_sub
Resume
End Sub





Private Sub pScrollForm()
    Dim ctl As Control

    'Me.Top = 0 - VScroll.value
    
    For Each ctl In Me.Controls
       If Not (TypeOf ctl Is VScrollBar) And _
          Not (TypeOf ctl Is Line) And _
          Not (TypeOf ctl Is TextBox) And _
          Not (TypeOf ctl Is Label) And _
          Not (TypeOf ctl Is Shape) And _
          Not (TypeOf ctl Is Toolbar) And _
          Not (TypeOf ctl Is TDBGrid) And _
          Not (TypeOf ctl Is ImageList) Then
            'MsgBox (ctl.Name)
           ctl.Top = ctl.Top + oldPos - VScroll.Value
       End If

       'ctl.Top = ctl.Top + oldPos - VScroll.value
    Next

    oldPos = VScroll.Value
End Sub

Private Sub getAvgMinMaxLabel(ByVal pGasType As String)
   Label1(3) = "Average Gas (" & oCU.Label(ctblMLGasData, pGasType) & ")"
   Label1(20) = "Min Gas (" & oCU.Label(ctblMLGasData, pGasType) & ")"
   Label1(21) = "Max Gas (" & oCU.Label(ctblMLGasData, pGasType) & ")"
End Sub

Private Sub getBehaviourAvgMinMaxLabel()
   If optTotalGas.Value = True Then
     Call getAvgMinMaxLabel("TotalGasIn")
     
   ElseIf OptHe.Value = True Then
     Call getAvgMinMaxLabel(cHe)
  
   ElseIf OptH2.Value = True Then
     Call getAvgMinMaxLabel(cH2)
     
   ElseIf OptArgon.Value = True Then
     Call getAvgMinMaxLabel(cArgon)
  
   ElseIf OptN2.Value = True Then
     Call getAvgMinMaxLabel(cN2)

   ElseIf OptO2.Value = True Then
     Call getAvgMinMaxLabel(cO2)

   ElseIf OptCO2.Value = True Then
     Call getAvgMinMaxLabel(cCO2)

   ElseIf OptH2S.Value = True Then
     Call getAvgMinMaxLabel(cH2S)
   
   End If
End Sub

Private Sub RefreshMorningGraphCombination(ByVal bValue As Boolean)
'   If optTotalGas.Value = True Then
'      AverageGas =
'   End If
   chkTotalGasIn.Enabled = bValue
   Call showPanelLabel(sbrMorningGas)
   Call showPanelLabel(sbrIntervalGas)
   Call getBehaviourAvgMinMaxLabel
   RefreshMorningGraph
End Sub

Private Sub RefreshMorningGraph()
   behaviourAwalButtonGasDetail
   GetMorningReportGraphData
   'ShowViewWindow
End Sub

Private Sub OptArgon_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub OptCO2_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub OptH2_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub OptH2S_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub OptHe_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub OptN2_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub OptO2_Click()
   RefreshMorningGraphCombination False
End Sub

Private Sub VScroll_Change()
   Call pScrollForm
End Sub


Private Sub VScroll_Scroll()
   Call pScrollForm
End Sub

Private Sub Form_Resize()
   With graMorningGas
      sbrMorningGas.Move .Left, .Top + .Height, .Width
   End With
   
   With PDSIGraph1
      sbrIntervalGas.Move .Left, .Top + .Height, .Width
   End With
   
   picNoGas.Height = Me.ScaleHeight - (picNoGas.Top * 2)
End Sub

'Private Sub Frame4_DblClick()
'
'   boxAveAlkane.BorderWidth = 1 + (2 - boxAveAlkane.BorderWidth)
'   boxMinAlkane.BorderWidth = boxAveAlkane.BorderWidth
'   boxMaxAlkane.BorderWidth = boxAveAlkane.BorderWidth
'
'   boxHeadAveAlkane.BorderWidth = boxAveAlkane.BorderWidth
'   boxHeadMinAlkane.BorderWidth = boxAveAlkane.BorderWidth
'   boxHeadMaxAlkane.BorderWidth = boxAveAlkane.BorderWidth
'
'
''Dim sValidate As String
''Dim i As Long
''Dim sNAmes As Variant
''Dim sTopDepth As Single
''Dim sBottomDepth As Single
''Dim rsGasData As ADODB.Recordset
''Dim rsGasDataAverage As ADODB.Recordset
''Dim sSQL As String
''Dim sSQLAverage As String
''Dim cu As PDSIUOM.UOM
''Dim sngGas As Double
''Dim sngDepth As Double
''Dim sngMinGas As Double
''Dim sngAvgGas As Double
''Dim sngMaxGas As Double
''Dim oPoint As PDSIGraphing.CSeriesPoint
''Exit Sub
''   On Error Resume Next
''
''   sNAmes = Array("Gas_Top_Depth", "Gas_Bottom_Depth")
''
''   sValidate = ""
''
''   ' Fields 0-1 are mandatory
''   For i = 0 To 1
''      If Not (Len(txtGas(i).Text) > 0) Then
'''         tabGas.Tab = 0
''         sValidate = sNAmes(i) & VMANDATORY
''         Call MoveToTextBox(txtGas(i))
''         GoTo ValidationError
''      End If
''   Next i
''
''   ' Fields (0-1) are doubles
''   For i = 0 To 1
''      If Not (IsValidDouble(txtGas(i).Text)) Or Len(txtGas(i).Text) = 0 Then
'''         tabGas.Tab = 0
''         sValidate = sNAmes(i) & VNOTDOUBLE
''         Call MoveToTextBox(txtGas(i))
''         GoTo ValidationError
''      End If
''   Next i
''
''
''   'Set up the screen
''   Screen.MousePointer = vbHourglass
'''   Load frmGasData
'''   If frmGasData.RetVal = vbCancel Then
'''      Unload frmGasData
'''      Screen.MousePointer = vbDefault
'''      ShowStatus ("Ready")
'''   Else
'''      'Call frmCuttingsHeader.Initialise(False, False)  ## see comment above
'''      Screen.MousePointer = vbDefault
'''      ShowStatus ("Ready")
'''      frmGasData.Show vbModal
'''   End If
''
''   'sSQL = "SELECT LagDepthMD,TotalGas,C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
''   Set cu = New PDSIUOM.UOM
''   cu.ConnectionString = cnRweb.ConnectionString
''   cu.Load cu.ConnectionString, Cur_DisplayUnit
''
''   'Grab local interval graph data
''   '===============================
''
''   sSQL = "SELECT TotalGas,LagDepthMD "
''   sSQL = sSQL & " FROM tblMLGasData "
''   sSQL = sSQL & " WHERE HoleId = " & SqlChar(HoleId)
''   'szSQL = szSQL & " AND TotalGas>=0"
''   sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
''   sTopDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(0).Text, "0.00"))
''   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
''     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
''   sBottomDepth = Format(frmGasAE.txtGas(1).Text, "0.00")  'vDepth, "0.00")
''   sBottomDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(1).Text, "0.00"))
''
''   sSQL = sSQL & " AND (LagDepthMD >= " & sTopDepth & " AND LagDepthMD <= " & sBottomDepth & ")"
''   sSQL = sSQL & "ORDER BY LagDepthMD "
''
''   ReleaseObject rsGasData
''   Set rsGasData = New ADODB.Recordset
''   rsGasData.CursorLocation = adUseClient
''   RWEB_Open
''   rsGasData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
''   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
''   Set rsGasData.ActiveConnection = Nothing
''   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
''   RWEB_Close
''
''   sSQLAverage = ""
''   sSQLAverage = "SELECT AVG(TotalGas) As TGA "
''   sSQLAverage = sSQLAverage & " FROM tblMLGasData "
''   sSQLAverage = sSQLAverage & " WHERE HoleId = " & SqlChar(HoleId)
''   'szSQL = szSQL & " AND TotalGas>=0"
''   sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
''   sTopDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(0).Text, "0.00"))
''   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
''     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
''   sBottomDepth = Format(frmGasAE.txtGas(1).Text, "0.00")  'vDepth, "0.00")
''   sBottomDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(1).Text, "0.00"))
''
''   sSQLAverage = sSQLAverage & " AND (LagDepthMD >= " & sTopDepth & " AND LagDepthMD <= " & sBottomDepth & ")"
''
''   ReleaseObject rsGasDataAverage
''   Set rsGasDataAverage = New ADODB.Recordset
''   rsGasDataAverage.CursorLocation = adUseClient
''   RWEB_Open
''   rsGasDataAverage.Open sSQLAverage, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
''   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
''   Set rsGasDataAverage.ActiveConnection = Nothing
''   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
''   RWEB_Close
''
''   sngAvgGas = rsGasDataAverage.Fields("TGA").Value
''   If Not IsNull(rsGasDataAverage.Fields("TGA").Value) Then
''      sngAvgGas = Format(cu.getX(ctblMLGasData, "TotalGas", rsGasDataAverage.Fields(0).Value), "0")
''   End If
''
''   On Error GoTo err_handler
''   If rsGasData.State = adStateOpen Then
''      If rsGasData.RecordCount = 0 Then
''         MsgBox "No records between " & frmGasAE.txtGas(0).Text _
''            & " and " & frmGasAE.txtGas(1).Text, vbInformation + vbOK, "No Data"
''         GoTo exit_sub
''      End If
''         PDSIGraph1.InitGraph
''         PDSIGraph1.Series.Add "Gas", "Trend"
''         PDSIGraph1.Series(1).SeriesShape = stTube 'Line
''         PDSIGraph1.Series(1).SeriesShapeSize = 1
''         PDSIGraph1.Series(1).SeriesShapeColor = vbRed
''
''      sngGas = 0
''      If Not IsNull(rsGasData.Fields(0).Value) Then
''         sngGas = cu.getX(ctblMLGasData, "TotalGas", rsGasData.Fields(0).Value)
''      End If
''      sngMinGas = sngGas
''      sngMaxGas = sngGas
''      Do While Not rsGasData.EOF
''         If Not IsNull(rsGasData.Fields(0).Value) Then
''            sngDepth = cu.getX(ctblMLGasData, "LagDepthMD", rsGasData.Fields(1).Value)
''            'If sngDepth > 4050 Then
''            '   Stop
''            'End If
''            sngGas = rsGasData.Fields(0).Value '
''            'Debug.Print sngGas
''            PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth
''         End If
''         rsGasData.MoveNext
''      Loop
''
''      For Each oPoint In PDSIGraph1.Series(1).SeriesPoints
''         oPoint.X = cu.getX(ctblMLGasData, "TotalGas", oPoint.X)
''         If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
''         If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
''      Next
''
''      PDSIGraph1.XAxis.min = sngMinGas - 5
''      PDSIGraph1.XAxis.Max = sngMaxGas + 10
''      PDSIGraph1.XAxis.AxisColor = &H808080
''      PDSIGraph1.XAxis.ShowMinorGridlines = False
''      PDSIGraph1.XAxis.Unit = (sngMaxGas - sngMinGas) / 5
''
''      PDSIGraph1.YAxis.min = Format(frmGasAE.txtGas(0).Text, "0.00")
''      PDSIGraph1.YAxis.Max = Format(frmGasAE.txtGas(1).Text, "0.00")
''      PDSIGraph1.YAxis.Reverse = True
''      PDSIGraph1.YAxis.AxisColor = &H808080 'vbBlue
''      PDSIGraph1.YAxis.Unit = (sBottomDepth - sTopDepth) / 5
''
''
''      PDSIGraph1.TrendLabelContents = tlNothing
''
''      Do While PDSIGraph1.Trends.Count > 0
''         PDSIGraph1.Trends.Remove 1
''      Loop
''
''      Do While PDSIGraph1.Lines.Count > 0
''         PDSIGraph1.Lines.Remove 1
''      Loop
''
''
''
''      Set ptA1 = New CSeriesPoint
''      Set ptB1 = New CSeriesPoint
''      ptA1.X = sngAvgGas ' + 5
''      ptA1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
''      ptB1.X = sngAvgGas + 0.001
''      ptB1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
''
''      Set oLineTotalGas = PDSIGraph1.Lines.Add("", vbBlue, ptA1, ptB1)
''      oLineTotalGas.Size = 2
''
''      txtGas(3).Text = sngAvgGas
''      updTotalGas.min = sngMinGas
''      updTotalGas.Max = sngMaxGas
''      updTotalGas.Value = sngAvgGas
''      updTotalGas.Increment = 1
''
''      Set ptA1 = New CSeriesPoint
''      Set ptB1 = New CSeriesPoint
''      ptA1.X = sngMinGas
''      ptA1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
''      ptB1.X = sngMinGas + 0.001
''      ptB1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
''
''      Set oLineMinGas = PDSIGraph1.Lines.Add("", vbBlack, ptA1, ptB1)
''      oLineMinGas.Size = 2
''
''      txtGas(20).Text = sngMinGas
''      updMinGas.min = sngMinGas
''      updMinGas.Max = sngMaxGas
''      updMinGas.Value = sngMinGas
''      updMinGas.Increment = 1
''
''
''      Set ptA1 = New CSeriesPoint
''      Set ptB1 = New CSeriesPoint
''      ptA1.X = sngMaxGas
''      ptA1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
''      ptB1.X = sngMaxGas + 0.001
''      ptB1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
''
''      Set oLineMaxGas = PDSIGraph1.Lines.Add("", vbGreen, ptA1, ptB1)
''      oLineMaxGas.Size = 2
''
''      txtGas(21).Text = sngMaxGas
''      updMaxGas.min = sngMinGas
''      updMaxGas.Max = sngMaxGas
''      updMaxGas.Value = sngMaxGas
''      updMaxGas.Increment = 1
''
''      GetAverageAlkanes
''      'GetMinimumAlkanes
''      'GetMaximumAlkanes
''
'''
'''     PDSIGraph1.Trends.Add ptA, ptB, True, "Max"
''      PDSIGraph1.AllowDragLines = False
''      'PDSIGraph1.DefaultTrend.
''
''      'PDSIGraph
''      PDSIGraph1.Refresh
''   Else
''      MsgBox "No records between " & frmGasAE.txtGas(0).Text _
''         & " and " & frmGasAE.txtGas(1).Text, vbInformation + vbOK, "No Data"
''      GoTo exit_sub
''   End If
''
'''   sString = sString & frmMorning.sReportText
'''
'''   i = txtInt(6).SelStart
'''   sOld = txtInt(6).Text
'''   txtInt(6).Text = Left$(sOld, i) & _
'''   sString & _
'''   Mid$(sOld, i + 1, Len(sOld))
''
''exit_sub:
''   ReleaseObject oPoint
''   ReleaseObject rsGasData
''   ShowStatus "Ready"
''   Screen.MousePointer = vbDefault
''   Exit Sub
''
''ValidationError:
''   ' A validation error has occurred
''   MsgBox (VERRORMSG & sValidate)
''
''err_handler:
''   LogError Err.Number, Err.Description, Me.Name & ".btnAutoQuery_Click"
''   Resume exit_sub
''   Resume
'End Sub


Private Sub getFillGasPeakTextBox(ByRef ptxtGas As TextBox, ByVal rsGasData As Recordset, ByVal pGasType As String)
   'YFC 20230825 He, H2, Argon, O2, N2
   Dim sngGas As Double
   sngGas = 0
   If Not IsNull(rsGasData.Fields(pGasType).Value) Then
      sngGas = oCU.getX(ctblMLGasData, pGasType, rsGasData.Fields(pGasType).Value)
   End If
   If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
      ptxtGas.Text = Format$(sngGas, "0.0000")
   Else
      ptxtGas.Text = Format$(sngGas, "0.00")
   End If
End Sub

Private Sub AddPeakRecord(ByVal sPointId As String)
Dim rsGasData As ADODB.Recordset
Dim sSql As String
Dim sngGas As Double
Dim sngDepth As Double
Dim lVar As Long

   On Error GoTo err_handler

   If Not m_PeakMode Then
      GoTo exit_sub
   End If
   
            
            Screen.MousePointer = vbHourglass
            
'            For lVar = 0 To 1
'               txtGas(lVar).Text = ""
'            Next
'
'            For lVar = 3 To 10
'               txtGas(lVar).Text = ""
'            Next
'
'            For lVar = 11 To 19
'               txtGas(lVar).Text = ""
'            Next
'
'            For lVar = 11 To 36
'               txtGas(lVar).Text = ""
'            Next
'
'            'ARS-20120625 CO2 & H2S
'            For lVar = 37 To 42
'               txtGas(lVar).Text = ""
'            Next
'            'end of ARS-20120625 CO2 & H2S
'
'            'YFC 20230825 He, H2, Argon, O2, N2
'            For lVar = 43 To 57
'               txtGas(lVar).Text = ""
'            Next
'            'end of YFC 20230825 He, H2, Argon, O2, N2
'
'            'YFC 20230828 O2_N2
'            For lVar = 58 To 58
'               txtGas(lVar).Text = ""
'            Next
            
            btnAddPeak.Enabled = False
            
            'Grab Gas Point data
            '====================
            'sSQL = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5 "
            'sSql = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5,CO2,H2S "    'ARS-20120625 CO2 & H2S
            sSql = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5,CO2,H2S,He,H2,Argon,O2,N2 "    'ARS-20120625 CO2 & H2S
            sSql = sSql & " FROM tblMLGasData "
            sSql = sSql & " WHERE GDAuto = " & SqlChar(sPointId)
            'sSQL = sSQL & " WHERE HoleId = " & SqlChar(graMorningGas.TrackPoint.Key)
            
            ReleaseObject rsGasData
            Set rsGasData = New ADODB.Recordset
            rsGasData.CursorLocation = adUseClient
            RWEB_Open
            rsGasData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
            Set rsGasData.ActiveConnection = Nothing
            RWEB_Close
   
            If rsGasData.State = adStateOpen Then
               If Not rsGasData.EOF Then
               
                  'sPointID = rsGasData.Fields("GDAuto").Value
                  sngGas = 0
                  If Not IsNull(rsGasData.Fields("LagDepthMD").Value) Then
                     sngDepth = oCU.getX(ctblMLGasData, "LagDepthMD", rsGasData.Fields("LagDepthMD").Value)
                     txtGas(0).Text = Format$(sngDepth, "0.00")
                     txtGas(1).Text = Format$(sngDepth, "0.00")
                  End If
         
                  If optTotalGas.Value = True Then
                     sngGas = 0
                     If Not IsNull(rsGasData.Fields(cTotalGasField).Value) Then
                        sngGas = oCU.getX(ctblMLGasData, "TotalGas", rsGasData.Fields(cTotalGasField).Value)
                        txtGas(3).Text = Format$(sngGas, "0.00")
                        AverageGas = sngGas
                     End If
                  End If
                  
                  'txtGas(20).Text = Format$(sngGas, "0.00")
                  'txtGas(21).Text = Format$(sngGas, "0.00")
                  
                  If optTotalGas.Value = True Then
                     Call getFillGasPeakTextBox(txtGas(4), rsGasData, "C1")
                     Call getFillGasPeakTextBox(txtGas(5), rsGasData, "C2")
                     Call getFillGasPeakTextBox(txtGas(6), rsGasData, "C3")
                     Call getFillGasPeakTextBox(txtGas(7), rsGasData, "iC4")
                     Call getFillGasPeakTextBox(txtGas(8), rsGasData, "nC4")
                     Call getFillGasPeakTextBox(txtGas(9), rsGasData, "iC5")
                     Call getFillGasPeakTextBox(txtGas(10), rsGasData, "nC5")
                     
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("C1").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "C1", rsGasData.Fields("C1").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(4).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(4).Text = Format$(sngGas, "0.00")
'                     End If
            
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("C2").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "C2", rsGasData.Fields("C2").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(5).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(5).Text = Format$(sngGas, "0.00")
'                     End If
                     
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("C3").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "C3", rsGasData.Fields("C3").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(6).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(6).Text = Format$(sngGas, "0.00")
'                     End If
'
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("iC4").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "iC4", rsGasData.Fields("iC4").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(7).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(7).Text = Format$(sngGas, "0.00")
'                     End If
'
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("nC4").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "nC4", rsGasData.Fields("nC4").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(8).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(8).Text = Format$(sngGas, "0.00")
'                     End If
'
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("iC5").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "iC5", rsGasData.Fields("iC5").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(9).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(9).Text = Format$(sngGas, "0.00")
'                     End If
'
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields("nC5").Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "nC5", rsGasData.Fields("nC5").Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(10).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(10).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptHe.Value = True Then
                     'YFC 20230825 He, H2, Argon, O2, N2
                     Call getFillGasPeakTextBox(txtGas(43), rsGasData, cHe)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cHe).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "He", rsGasData.Fields(cHe).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(43).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(43).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptH2.Value = True Then
                     Call getFillGasPeakTextBox(txtGas(44), rsGasData, cH2)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cH2).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "H2", rsGasData.Fields(cH2).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(44).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(44).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptArgon.Value = True Then
                     Call getFillGasPeakTextBox(txtGas(45), rsGasData, cArgon)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cArgon).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "Argon", rsGasData.Fields(cArgon).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(45).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(45).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptN2.Value = True Then
                     Call getFillGasPeakTextBox(txtGas(47), rsGasData, cN2)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cN2).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "N2", rsGasData.Fields(cN2).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(47).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(47).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptO2.Value = True Then
                     Call getFillGasPeakTextBox(txtGas(46), rsGasData, cO2)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cO2).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "O2", rsGasData.Fields(cO2).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(46).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(46).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptCO2.Value = True Then
                     'ARS-20120625 CO2 & H2S
                     Call getFillGasPeakTextBox(txtGas(37), rsGasData, cCO2)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cCO2).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "CO2", rsGasData.Fields(cCO2).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(37).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(37).Text = Format$(sngGas, "0.00")
'                     End If
                  ElseIf OptH2S.Value = True Then
                     Call getFillGasPeakTextBox(txtGas(38), rsGasData, cH2S)
'                     sngGas = 0
'                     If Not IsNull(rsGasData.Fields(cH2S).Value) Then
'                        sngGas = oCU.getX(ctblMLGasData, "H2S", rsGasData.Fields(cH2S).Value)
'                     End If
'                     If oCU.Label = "%" Or (oCU.Label = "volpercent") Then
'                        txtGas(38).Text = Format$(sngGas, "0.0000")
'                     Else
'                        txtGas(38).Text = Format$(sngGas, "0.00")
'                     End If
                  End If
                  
                  
                  
                  UpdateProportions
                  
                  txtGas(0).Locked = False
                  txtGas(0).BackColor = EDIT_BACKCOLOUR
                  txtGas(1).Locked = False
                  txtGas(1).BackColor = EDIT_BACKCOLOUR
                  
                  txtGas(36).Locked = False
                  txtGas(36).BackColor = EDIT_BACKCOLOUR
                  
                  btnAddPeak.Enabled = True
                  
               End If   'If Not rsGasData.EOF Then
            End If   'If rsGasData.State = adStateOpen Then
exit_sub:
   ReleaseObject rsGasData
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".AddPeakRecord()"
   Resume exit_sub
  Resume

End Sub




'Private Sub Frame4_DblClick()
'Dim lVar As Long
'   On Error Resume Next
'   For lVar = 0 To Me.Controls.Count
'      Me.Controls(lVar).Font.Name = "MS Sans Serif"
'   Next
'End Sub

'Private Sub Frame5_DblClick()
''   boxAveAlkane.Visible = Not boxAveAlkane.Visible
''   boxMinAlkane.Visible = Not boxMinAlkane.Visible
''   boxMaxAlkane.Visible = Not boxMaxAlkane.Visible
''
''   boxHeadAveAlkane.Visible = Not boxHeadAveAlkane.Visible
''   boxHeadMinAlkane.Visible = Not boxHeadMinAlkane.Visible
''   boxHeadMaxAlkane.Visible = Not boxHeadMaxAlkane.Visible
'
'Dim lVar As Long
'   On Error Resume Next
'   For lVar = 0 To Me.Controls.Count
'
'      Me.Controls(lVar).Font.Name = "Tahoma"
'   Next
'End Sub

Private Sub graMorningGas_AddPeak()
   On Error GoTo err_handler
  
   If m_PeakMode Then
      If Not (graMorningGas.TrackPoint Is Nothing) Then
         With graMorningGas.TrackPoint
            'MsgBox "Point (" & .X & "," & .Y & ")" & vbCr & "ID " & .Key, vbInformation
         End With
         
         If graMorningGas.TrackPoint.Key <> "" Then
            
            'sPointID = graMorningGas.TrackPoint.Key 'rsGasData.Fields("GDAuto").Value
            AddPeakRecord graMorningGas.TrackPoint.Key
         
         End If   'If graMorningGas.TrackPoint.Key <> "" Then

      End If   'If Not (graMorningGas.TrackPoint Is Nothing) Then
   End If   'If m_PeakMode Then

exit_sub:
   'ReleaseObject rsGasData
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".graMorningGas_AddPeak()"
   Resume exit_sub
  Resume

End Sub

Private Sub graMorningGas_RightClick()
''Dim rsGasData As ADODB.Recordset
''Dim sSQL As String
''Dim sngGas As Single
''Dim sngDepth As Single
''Dim sPointID As String
''
''Dim lVar As Long
'
'   On Error GoTo err_handler
'
'   If m_PeakMode Then
'      If Not (graMorningGas.TrackPoint Is Nothing) Then
'         With graMorningGas.TrackPoint
'            'MsgBox "Point (" & .X & "," & .Y & ")" & vbCr & "ID " & .Key, vbInformation
'         End With
'
'         If graMorningGas.TrackPoint.Key <> "" Then
'
'            'sPointID = graMorningGas.TrackPoint.Key 'rsGasData.Fields("GDAuto").Value
'            AddPeakRecord graMorningGas.TrackPoint.Key
'
'         End If   'If graMorningGas.TrackPoint.Key <> "" Then
'
'      End If   'If Not (graMorningGas.TrackPoint Is Nothing) Then
'   End If   'If m_PeakMode Then
'
'exit_sub:
'   'ReleaseObject rsGasData
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".graMorningGas_RightClick()"
'   Resume exit_sub
'  Resume
End Sub

Private Sub graMorningGas_Tracking(ByVal xCor As Double, ByVal yCor As Double)
   'sbrMorningGas.Panels("pnlXCorData").Text = Format$(xCor, "0.00")
   'sbrMorningGas.Panels("pnlYCorData").Text = Format$(yCor, "0.00")
   On Error Resume Next
   sbrMorningGas.Panels("pnlXCorData").Text = Format$(graMorningGas.TrackPoint.X, "0.00")
   sbrMorningGas.Panels("pnlYCorData").Text = Format$(graMorningGas.TrackPoint.Y, "0.00")
   
End Sub

Private Sub graMorningGas_ZoomCancelled()
'If lblPeaks.BorderStyle = 0 Then
   graMorningGas.SelectZoomTool
'End If
End Sub

'Private Sub graMorningGas_ScaleChanged()
'Dim dblYMin As Double
'Dim dblYMax As Double
'
'   dblYMin = graMorningGas.YAxis.min
'   dblYMax = graMorningGas.YAxis.Max
'   GetMorningReportGraphData
'
'   txtGas(0).Text = dblYMin
'   txtGas(1).Text = dblYMax
'
'   Call txtGas_Validate(0, False)
'
'   Call Frame4_DblClick
'
'   graMorningGas.SelectZoomTool
'End Sub



Private Sub behaviourAwalButtonGasDetail()
   txtGas(0).Text = ""
   txtGas(1).Text = ""
   If Not m_PeakMode Then
      txtGas(3).Text = ""
   End If
   txtGas(20).Text = ""
   txtGas(21).Text = ""
   
'   AverageGas = 0
'   MinGas = 0
'   MaxGas = 0
   
   Do While graMorningGas.Lines.Count > 0
      graMorningGas.Lines.Remove 1
   Loop
   
   With PDSIGraph1
      .InitGraph
      .EnableTracking = True
      
      .Series.Add "Gas", "Trend"
      .Series(1).SeriesShape = stTube 'Line
      .Series(1).SeriesShapeSize = 1
      .Series(1).SeriesShapeColor = vbRed
   
      .ChartLabel.Caption = "Interval Gas"
      .YAxisLabel.Caption = "Depth ( " & oCU.Label(ctblMLGasData, "LagDepthMD") & "MDRT)"
      
      Call showPanelGraph(PDSIGraph1)
   End With
   
   PDSIGraph1.Refresh
End Sub


Private Sub graMorningGas_ZoomScaleChanged()
Dim dblYMin As Double
Dim dblYMax As Double

   dblYMin = graMorningGas.ZoomYAxis.min
   dblYMax = graMorningGas.ZoomYAxis.Max
   'GetMorningReportGraphData
   
   
   dblIntervalTop = Format$(dblYMin, "0.00")
   dblIntervalBottom = Format$(dblYMax, "0.00")
   If Not m_PeakMode Then
      txtGas(0).Text = Format$(dblIntervalTop, "0.00")
      txtGas(1).Text = Format$(dblIntervalBottom, "0.00")
   End If
   
   'Call txtGas_Validate(0, False)
'   DoEvents
'If lblPeaks.BorderStyle = 0 Then
   graMorningGas.SelectZoomTool
   
'End If
   ShowViewWindow
   DoEvents
   
      
   GetIntervalGraphData
   GetIntervalAlkanes
   'Call Frame4_DblClick
   
End Sub








'Private Sub lblIntervals_Click()
'Dim ptA As CSeriesPoint
'Dim ptB As CSeriesPoint
'Dim oLinObj As CLineObj
'
'   If lblIntervals.BorderStyle = 0 Then
'      lblIntervals.BorderStyle = 1
'   Else
'      lblIntervals.BorderStyle = 0
'   End If
'
'   If lblIntervals.BorderStyle = 1 Then
'      graInterval.Visible = True
'      graMorningGas.Left = graInterval.Left + graInterval.Width
'      graMorningGas.Width = txtRange(0).Left - graMorningGas.Left
'
'      'graInterval.IsSyncPartner = True
'      'graInterval.IsSyncPartner = True
'      graInterval.NoRightMargin = True
'
'
'      With graInterval
'         With .XAxis
'            .min = 0
'            .Max = 200
'            .ShowGridlines = graMorningGas.XAxis.ShowGridlines 'True
'            .ShowMinorGridlines = graMorningGas.XAxis.ShowMinorGridlines 'True 'False
'            .Unit = .Max
'            .MinorUnit = 100
'            .MinorAxisColor = graMorningGas.XAxis.MinorAxisColor
'            .MinorAxisLineStyle = graMorningGas.XAxis.MinorAxisLineStyle
'            .MinorAxisTickMark = graMorningGas.XAxis.MinorAxisTickMark
'
'            .AxisColor = graMorningGas.XAxis.AxisColor
'            .AxisLineStyle = graMorningGas.XAxis.AxisLineStyle
'            .AxisTickMark = graMorningGas.XAxis.AxisTickMark
'
'            With .Font
'               .Bold = graMorningGas.XAxis.Font.Bold
'               .Color = graMorningGas.XAxis.Font.Color
'               .FontName = graMorningGas.XAxis.Font.FontName
'               .Italic = graMorningGas.XAxis.Font.Italic
'               .Size = graMorningGas.XAxis.Font.Size
'               .Strikethru = graMorningGas.XAxis.Font.Strikethru
'               .Underline = graMorningGas.XAxis.Font.Underline
'            End With
'         End With
'
'         With .YAxis
'            .min = graMorningGas.YAxis.min
'            .Max = graMorningGas.YAxis.Max
'            .ShowGridlines = graMorningGas.YAxis.ShowGridlines
'            .ShowMinorGridlines = graMorningGas.YAxis.ShowMinorGridlines
'            .Unit = graMorningGas.YAxis.Unit
'            .MinorUnit = graMorningGas.YAxis.MinorUnit
'            .AxisColor = graMorningGas.YAxis.AxisColor
'            .AxisLineStyle = graMorningGas.YAxis.AxisLineStyle
'            .AxisTickMark = graMorningGas.YAxis.AxisTickMark
'            .MinorAxisColor = graMorningGas.YAxis.MinorAxisColor
'            .MinorAxisLineStyle = graMorningGas.YAxis.MinorAxisLineStyle
'            .MinorAxisTickMark = graMorningGas.YAxis.MinorAxisTickMark
'            .Reverse = graMorningGas.YAxis.Reverse
'            With .Font
'               .Bold = graMorningGas.YAxis.Font.Bold
'               .Color = graMorningGas.YAxis.Font.Color
'               .FontName = graMorningGas.YAxis.Font.FontName
'               .Italic = graMorningGas.YAxis.Font.Italic
'               .Size = graMorningGas.YAxis.Font.Size
'               .Strikethru = graMorningGas.YAxis.Font.Strikethru
'               .Underline = graMorningGas.YAxis.Font.Underline
'            End With
'         End With
'
'         With .YAxisLabel
'            .Caption = graMorningGas.YAxisLabel.Caption
'            .Visible = graMorningGas.YAxisLabel.Visible
'            With .Font
'               .Bold = graMorningGas.YAxisLabel.Font.Bold
'               .Color = graMorningGas.YAxisLabel.Font.Color
'               .FontName = graMorningGas.YAxisLabel.Font.FontName
'               .Italic = graMorningGas.YAxisLabel.Font.Italic
'               .Size = graMorningGas.YAxisLabel.Font.Size
'               .Strikethru = graMorningGas.YAxisLabel.Font.Strikethru
'               .Underline = graMorningGas.YAxisLabel.Font.Underline
'            End With
'         End With
'
'         With .XAxisLabel
'            .Caption = "" 'sPlotItemName(0) ' "CGR"
'            .Visible = True
'            With .Font
'               .Bold = graMorningGas.XAxisLabel.Font.Bold
'               .Color = graMorningGas.XAxisLabel.Font.Color
'               .FontName = graMorningGas.XAxisLabel.Font.FontName
'               .Italic = graMorningGas.XAxisLabel.Font.Italic
'               .Size = graMorningGas.XAxisLabel.Font.Size
'               .Strikethru = graMorningGas.XAxisLabel.Font.Strikethru
'               .Underline = graMorningGas.XAxisLabel.Font.Underline
'            End With
'         End With
'
'         With .ChartLabel
'            .Visible = graMorningGas.ChartLabel.Visible  'False
'            With .Font
'               .FontName = graMorningGas.ChartLabel.Font.FontName
'               .Color = graMorningGas.ChartLabel.Font.Color
'               .Bold = graMorningGas.ChartLabel.Font.Bold
'               .Italic = graMorningGas.ChartLabel.Font.Italic
'               .Size = graMorningGas.ChartLabel.Font.Size
'               .Strikethru = graMorningGas.ChartLabel.Font.Strikethru
'               .Underline = graMorningGas.ChartLabel.Font.Underline
'            End With
'         End With
'      End With
'
'      With graMorningGas
'         With .YAxis
'            '.ShowGridlines = False
'            '.ShowMinorGridlines = False
'            .AxisTickMark = tmNone
'            .MinorAxisTickMark = tmNone
'            .ShowScale = False
'         End With
'
'         .YAxisLabel.Visible = False
'      End With
'
'         'Intervals
'         Set ptA = New CSeriesPoint: ptA.Y = 9724
'         Set ptB = New CSeriesPoint: ptB.X = graInterval.XAxis.Max:    ptB.Y = ptA.Y
'         Set oLinObj = graInterval.LineObjects.Add(ptA, ptB, True, "")
'         oLinObj.Color = vbBlue '&H808080
'         oLinObj.LineStyle = vbDot
'
'         Set ptA = New CSeriesPoint: ptA.Y = 9780
'         Set ptB = New CSeriesPoint: ptB.X = graInterval.XAxis.Max: ptB.Y = ptA.Y
'         Set oLinObj = graInterval.LineObjects.Add(ptA, ptB, True, "")
'         oLinObj.Color = vbBlue '&H808080
'         oLinObj.LineStyle = vbDot
'
'         Set ptA = New CSeriesPoint: ptA.Y = 10150
'         Set ptB = New CSeriesPoint: ptB.X = graInterval.XAxis.Max: ptB.Y = ptA.Y
'         Set oLinObj = graInterval.LineObjects.Add(ptA, ptB, True, "")
'         oLinObj.Color = vbBlue '&H808080
'         oLinObj.LineStyle = vbDot
'
'         Set ptA = New CSeriesPoint: ptA.Y = 10652
'         Set ptB = New CSeriesPoint: ptB.X = graInterval.XAxis.Max:  ptB.Y = ptA.Y
'         Set oLinObj = graInterval.LineObjects.Add(ptA, ptB, True, "")
'         oLinObj.Color = vbBlue '&H808080
'         oLinObj.LineStyle = vbDot
'
'      graMorningGas.BorderStyle = 0
'      graMorningGas.Appearance = 0
'
'      graInterval.BorderStyle = 0
'      graInterval.Appearance = 0
'
'      graMorningGas.Refresh
'      graInterval.Refresh
'   End If
'End Sub

'Private Sub lblPeaks_Click()
'Dim ptA As CSeriesPoint
'Dim ptB As CSeriesPoint
'Dim oLinObj As CLineObj
'
''Set Graph Style
'graMorningGas.YAxis.ShowMinorGridlines = False
'graMorningGas.YAxis.MinorAxisTickMark = tmOutside
'graMorningGas.AllowConfiguration = True
'graMorningGas.AllowDynamicSelection = True
'graMorningGas.EnableTracking = False
'graMorningGas.EnableTrackScanning = False
'
''graMorningGas.YAxis.AxisTickMark = tmOutside
'
'   If lblPeaks.BorderStyle = 0 Then
'      lblPeaks.BorderStyle = 1
'   Else
'      lblPeaks.BorderStyle = 0
'   End If
'
'   If lblPeaks.BorderStyle = 1 Then
'      'Read Peaks
'      If (oPeakSeries Is Nothing) Then
'         Set oPeakSeries = graMorningGas.Series.Add("Peaks", "", "Peaks")
'
'         oPeakSeries.SeriesShape = stTriangleLeft 'Need Hz line (Special series to line back to X-Axis)
'         oPeakSeries.SeriesShapeSize = 2
'         oPeakSeries.SeriesShapeColor = vbBlack
'
'         oPeakSeries.SeriesPoints.Add 2028, 9822, "P1"
'         oPeakSeries.SeriesPoints.Add 2688, 9952, "P2"
'         oPeakSeries.SeriesPoints.Add 510, 10088, "P3"
'         oPeakSeries.SeriesPoints.Add 726, 10164, "P4"
'         oPeakSeries.SeriesPoints.Add 657, 10291, "P5"
'         oPeakSeries.SeriesPoints.Add 548, 10396, "P6"
'         oPeakSeries.SeriesPoints.Add 585, 10440, "P7"
'
'         Set ptA = New CSeriesPoint: ptA.Y = 9822
'         Set ptB = New CSeriesPoint: ptB.X = 2028:   ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk1"
'
'         Set ptA = New CSeriesPoint: ptA.Y = 9952
'         Set ptB = New CSeriesPoint: ptB.X = 2688:   ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk2"
'
'         Set ptA = New CSeriesPoint: ptA.Y = 10088
'         Set ptB = New CSeriesPoint: ptB.X = 510:   ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk3"
'
'         Set ptA = New CSeriesPoint: ptA.Y = 10164
'         Set ptB = New CSeriesPoint: ptB.X = 726:   ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk4"
'
'         Set ptA = New CSeriesPoint: ptA.X = 0:   ptA.Y = 10291
'         Set ptB = New CSeriesPoint: ptB.X = 657: ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk5"
'
'         Set ptA = New CSeriesPoint: ptA.Y = 10396
'         Set ptB = New CSeriesPoint: ptB.X = 548:   ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk6"
'
'         Set ptA = New CSeriesPoint: ptA.Y = 10440
'         Set ptB = New CSeriesPoint: ptB.X = 585:   ptB.Y = ptA.Y
'         graMorningGas.LineObjects.Add ptA, ptB, True, "", "Pk7"
'
'         'Formation Tops
'         Set ptA = New CSeriesPoint: ptA.Y = 10652
'         Set ptB = New CSeriesPoint: ptB.X = graMorningGas.XAxis.Max:    ptB.Y = ptA.Y
'         Set oLinObj = graMorningGas.LineObjects.Add(ptA, ptB, True, "TD", "FT-TD")
'         oLinObj.Color = &H808080
'         oLinObj.LineStyle = vbDot
'         oLinObj.CaptionHzAlign = hAlignRight 'Need AlignRightInner
'         oLinObj.CaptionBorder = False
'         oLinObj.CaptionTransparent = True
'         oLinObj.Font.FontName = "Arial Narrow"
'         'oLinObj.Font.Color = &H808080
'         oLinObj.Font.Size = 8
'         oLinObj.CaptionOffsetX = -350
'         oLinObj.CaptionOffsetY = -15
'
'         Set ptA = New CSeriesPoint: ptA.Y = 9780
'         Set ptB = New CSeriesPoint: ptB.X = graMorningGas.XAxis.Max:   ptB.Y = ptA.Y
'         Set oLinObj = graMorningGas.LineObjects.Add(ptA, ptB, True, "Gabus Zone-3", "FT-Gabus")
'         oLinObj.Color = &H808080
'         oLinObj.LineStyle = vbDot
'         oLinObj.CaptionHzAlign = hAlignRight 'Need AlignRightInner
'         oLinObj.CaptionBorder = False
'         oLinObj.CaptionTransparent = True
'         oLinObj.Font.FontName = "Arial Narrow"
'         'oLinObj.Font.Color = &H808080
'         oLinObj.Font.Size = 8
'         oLinObj.CaptionHzAlign = hAlignRight
'         oLinObj.CaptionVertAlign = vAlignBottom
'         oLinObj.CaptionOffsetX = -1035
'         oLinObj.CaptionOffsetY = -15
'
'
'      Else
'         oPeakSeries.Visible = True
'
'         For Each oLinObj In graMorningGas.LineObjects
'            If Left$(oLinObj.Key, 2) = "Pk" Then
'               oLinObj.Visible = True
'            End If
'         Next
'      End If
'   Else
'      If Not (oPeakSeries Is Nothing) Then
'         oPeakSeries.Visible = False
'
'         For Each oLinObj In graMorningGas.LineObjects
'            If Left$(oLinObj.Key, 2) = "Pk" Then
'               oLinObj.Visible = False
'            End If
'         Next
'      End If
'   End If
'
'   graMorningGas.Refresh
'
'End Sub

Private Sub optAlkanes_Click()
   GetMorningReportGraphData
   ShowViewWindow
End Sub

Private Sub optTotalGas_Click()
   RefreshMorningGraphCombination True
End Sub


Private Sub PDSIGraph1_AddPeak()

   On Error GoTo err_handler
  
   If m_PeakMode Then
      If Not (PDSIGraph1.TrackPoint Is Nothing) Then
         
         If PDSIGraph1.TrackPoint.Key <> "" Then
            'sPointID = PDSIGraph1.TrackPoint.Key 'rsGasData.Fields("GDAuto").Value
            AddPeakRecord PDSIGraph1.TrackPoint.Key
         End If   'If PDSIGraph1.TrackPoint.Key <> "" Then

      End If   'If Not (PDSIGraph1.TrackPoint Is Nothing) Then
   End If   'If m_PeakMode Then

exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".PDSIGraph1_AddPeak()"
   Resume exit_sub
  Resume
End Sub

Private Sub PDSIGraph1_RightClick()
'
'   On Error GoTo err_handler
'
'   If m_PeakMode Then
'      If Not (PDSIGraph1.TrackPoint Is Nothing) Then
'
'         If PDSIGraph1.TrackPoint.Key <> "" Then
'            'sPointID = PDSIGraph1.TrackPoint.Key 'rsGasData.Fields("GDAuto").Value
'            AddPeakRecord PDSIGraph1.TrackPoint.Key
'         End If   'If PDSIGraph1.TrackPoint.Key <> "" Then
'
'      End If   'If Not (PDSIGraph1.TrackPoint Is Nothing) Then
'   End If   'If m_PeakMode Then
'
'exit_sub:
'   Screen.MousePointer = vbDefault
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".PDSIGraph1_RightClick()"
'   Resume exit_sub
'  Resume
End Sub


Private Sub PDSIGraph1_Tracking(ByVal xCor As Double, ByVal yCor As Double)
'   sbrIntervalGas.Panels("pnlXCorData").Text = Format$(xCor, "0.00")
'   sbrIntervalGas.Panels("pnlYCorData").Text = Format$(yCor, "0.00")
   On Error Resume Next
   sbrIntervalGas.Panels("pnlXCorData").Text = Format$(PDSIGraph1.TrackPoint.X, "0.00")
   sbrIntervalGas.Panels("pnlYCorData").Text = Format$(PDSIGraph1.TrackPoint.Y, "0.00")
End Sub





Private Sub tbrAveGas_ButtonClick(ByVal Button As MSComctlLib.Button)
   Select Case Button.Key
      Case "btnPrevious"
         'GetPreviousAverageAlkanes
         Call GetNextPrevAlkanes(3, True)    'Get Previous Ave
      Case "btnNext"
         'GetNextAverageAlkanes
         Call GetNextPrevAlkanes(3, False)   'Get Next Ave
   End Select
End Sub

Private Sub tbrMaxGas_ButtonClick(ByVal Button As MSComctlLib.Button)
   Select Case Button.Key
      Case "btnPrevious"
         Call GetNextPrevAlkanes(21, True)   'Get Previous Max
         'GetPreviousAverageMaxAlkanes
      Case "btnNext"
         'GetNextAverageMaxAlkanes
         Call GetNextPrevAlkanes(21, False)  'Get Next Max
   End Select
End Sub

Private Sub tbrMinGas_ButtonClick(ByVal Button As MSComctlLib.Button)
   Select Case Button.Key
      Case "btnPrevious"
         'GetPreviousAverageMinAlkanes
         Call GetNextPrevAlkanes(20, True)   'Get Previous Min
      Case "btnNext"
         'GetNextAverageMinAlkanes
         Call GetNextPrevAlkanes(20, False)  'Get Next Min
   End Select
End Sub

Private Sub tbrRefreshInterval_ButtonClick(ByVal Button As MSComctlLib.Button)
   dblIntervalTop = -1
   Call txtGas_Validate(0, True)

End Sub

Private Sub txtGas_Change(index As Integer)
   Dim dTemp3 As Double
   
   If bLoadingData Then
      Exit Sub
   End If
   
'Modify
   Select Case index
      Case 0:  bTopDepthChanged = True
      Case 1:  bBottomDepthChanged = True
      Case 3:  bTotalGasChanged = True       'Total Gas
      Case 20: bMinGasChanged = True         'Minimum Gas
      Case 21: bMaxGasChanged = True         'Maximum Gas
      Case 46:
         dTemp3 = S2D(txtGas(47).Text)
         If dTemp3 >= 0 Then
            txtGas(58).Text = ""
         Else
            txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "0.00")
         End If
      Case 47:
         dTemp3 = S2D(txtGas(47).Text)
         If dTemp3 >= 0 Then
            txtGas(58).Text = ""
         Else
            txtGas(58).Text = Format((S2D(txtGas(46).Text) / S2D(txtGas(47).Text)), "0.00")
         End If
   End Select
   
'   If Index = 0 Then
'      bTopDepthChanged = True
'   End If
'
'   If Index = 1 Then
'      bBottomDepthChanged = True
'   End If
'
'   If Index = 3 Then 'Total Gas
'      bTotalGasChanged = True
'   End If
'
'   If Index = 20 Then 'Minimum Gas
'      bMinGasChanged = True
'   End If
'
'   If Index = 21 Then 'Maximum Gas
'      bMaxGasChanged = True
'   End If
   
End Sub


Private Sub GetIntervalAlkanes()
Dim sSql As String
Dim sTopDepth As Double
Dim sBottomDepth As Double
Dim lOldMousePointer As Long

   On Error GoTo err_handler
   
   If m_PeakMode Then
      Exit Sub
   End If
   
   lOldMousePointer = Screen.MousePointer
   
   Screen.MousePointer = vbHourglass
'   DoEvents
   
   ReleaseObject rsAlkanesUOM
   
   'sSQL = "SELECT TotalGas, C1, C2, C3, iC4, nC4, iC5, nC5 "
   'sSql = "SELECT TotalGas, C1, C2, C3, iC4, nC4, iC5, nC5, CO2, H2S "    'ARS-20120625 CO2 & H2S
   sSql = "SELECT TotalGas, C1, C2, C3, iC4, nC4, iC5, nC5, CO2, H2S, He, H2, Argon, O2, N2 "    'YFC 20230825 He, H2, Argon, O2, N2
   sSql = sSql & " FROM tblMLGasData "
   sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
   'sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
   'sTopDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(0).Text, "0.00"))
   'sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
   sTopDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", Format(dblIntervalTop, "0.00"))
   'sBottomDepth = Format(frmGasAE.txtGas(1).Text, "0.00")  'vDepth, "0.00")
   'sBottomDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(1).Text, "0.00"))
   sBottomDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", Format(dblIntervalBottom, "0.00"))
   
   sSql = sSql & " AND (LagDepthMD >= " & sTopDepth - 0.01 & " AND LagDepthMD <= " & sBottomDepth + 0.01 & ")"
   'sSQL = sSQL & " AND (TotalGas >= " & sMaxGas & " AND TotalGas <= " & sMinGas & ")"
   sSql = sSql & "ORDER BY TotalGas "
   
   Set rsAlkanesUOM = New ADODB.Recordset
   rsAlkanesUOM.CursorLocation = adUseClient
   RWEB_Open
   rsAlkanesUOM.open sSql, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rsAlkanesUOM.ActiveConnection = Nothing
   RWEB_Close
   
   With rsAlkanesUOM
      If .State = adStateOpen Then
         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
   '      rsa.Filter = "[TotalGas] >= " & Str(sAvgGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.01)
         If (Not .BOF) And (Not .EOF) Then
            .MoveFirst
            Do While Not .EOF
'Debug.Print "TG: " & .Fields(cTotalGasField).Value '& vbCr
               If Not IsNull(.Fields("C1").Value) Then
                  .Fields("C1").Value = oCU.getX(ctblMLGasData, "C1", .Fields("C1").Value)
               End If
               .MoveNext
            Loop
         
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields("C2").Value) Then
                  .Fields("C2").Value = oCU.getX(ctblMLGasData, "C2", .Fields("C2").Value)
               End If
               .MoveNext
            Loop
               
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields("C3").Value) Then
                  .Fields("C3").Value = oCU.getX(ctblMLGasData, "C3", .Fields("C3").Value)
               End If
               .MoveNext
            Loop
               
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields("iC4").Value) Then
                  .Fields("iC4").Value = oCU.getX(ctblMLGasData, "iC4", .Fields("iC4").Value)
               End If
               .MoveNext
            Loop
               
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields("nC4").Value) Then
                  .Fields("nC4").Value = oCU.getX(ctblMLGasData, "nC4", .Fields("nC4").Value)
               End If
               .MoveNext
            Loop
               
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields("iC5").Value) Then
                  .Fields("iC5").Value = oCU.getX(ctblMLGasData, "iC5", .Fields("iC5").Value)
               End If
               .MoveNext
            Loop
               
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields("nC5").Value) Then
                  .Fields("nC5").Value = oCU.getX(ctblMLGasData, "nC5", .Fields("nC5").Value)
               End If
               .MoveNext
            Loop
               
               
            'ARS-20120625 CO2 & H2S
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cCO2).Value) Then
                  .Fields(cCO2).Value = oCU.getX(ctblMLGasData, "CO2", .Fields(cCO2).Value)
               End If
               .MoveNext
            Loop
            
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cH2S).Value) Then
                  .Fields(cH2S).Value = oCU.getX(ctblMLGasData, "H2S", .Fields(cH2S).Value)
               End If
               .MoveNext
            Loop
            'end of ARS-20120625 CO2 & H2S
            
            
            'YFC 20230825 He, H2, Argon, O2, N2
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cHe).Value) Then
                  .Fields(cHe).Value = oCU.getX(ctblMLGasData, "He", .Fields(cHe).Value)
               End If
               .MoveNext
            Loop
            
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cH2).Value) Then
                  .Fields(cH2).Value = oCU.getX(ctblMLGasData, "H2", .Fields(cH2).Value)
               End If
               .MoveNext
            Loop
            
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cArgon).Value) Then
                  .Fields(cArgon).Value = oCU.getX(ctblMLGasData, "Argon", .Fields(cArgon).Value)
               End If
               .MoveNext
            Loop
            
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cO2).Value) Then
                  .Fields(cO2).Value = oCU.getX(ctblMLGasData, "O2", .Fields(cO2).Value)
               End If
               .MoveNext
            Loop
            
            .MoveFirst
            Do While Not .EOF
               If Not IsNull(.Fields(cN2).Value) Then
                  .Fields(cN2).Value = oCU.getX(ctblMLGasData, "N2", .Fields(cN2).Value)
               End If
               .MoveNext
            Loop
            'End Of YFC 20230825 He, H2, Argon, O2, N2
         End If
      End If
   End With
   
exit_sub:
   Screen.MousePointer = lOldMousePointer
'   DoEvents
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetIntervalAlkanes()"
   Resume exit_sub
Resume
End Sub


'Private Sub GetAverageAlkanesXX()
'Dim sSQL
'Dim rs As ADODB.Recordset
'Dim sTopDepth As Double
'Dim sBottomDepth As Double
'Dim cu As PDSIUOM.UOM
'Dim sMinGas As Double
'Dim sMaxGas As Double
'Dim sAvgGas As Double
'Dim sAvgGasMin As Double
'Dim sAvgGasMax As Double
'Dim sAvgGasUOM
'
'   Set cu = New PDSIUOM.UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load cu.ConnectionString, Cur_DisplayUnit
'
''   sMinGas = cu.storeY(ctblMLGasData, "TotalGas", (oTrend1.PointA.X - 5))
''   sMaxGas = cu.storeY(ctblMLGasData, "TotalGas", (oTrend1.PointA.X + 5))
''   sAvgGas = cu.storeY(ctblMLGasData, "TotalGas", oTrend1.PointA.X)
'   sMinGas = cu.storeY(ctblMLGasData, "TotalGas", (oLineTotalGas.PtA.X - 5))
'   sMaxGas = cu.storeY(ctblMLGasData, "TotalGas", (oLineTotalGas.PtA.X + 5))
'   sAvgGas = txtGas(3).Text
'   sAvgGasUOM = cu.storeY(ctblMLGasData, "TotalGas", sAvgGas)
'
'   sAvgGasMin = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X - 1)
'   sAvgGasMax = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X + 1)
'   sSQL = ""
'   sSQL = "SELECT TotalGas, C1, C2, C3, iC4, nC4, iC5, nC5 "
'   sSQL = sSQL & " FROM tblMLGasData "
'   sSQL = sSQL & " WHERE HoleId = " & SqlChar(HoleId)
'   sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
'   sTopDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(0).Text, "0.00"))
'   sBottomDepth = Format(frmGasAE.txtGas(1).Text, "0.00")  'vDepth, "0.00")
'   sBottomDepth = cu.storeY(ctblMLGasData, "LagDepthMD", Format(frmGasAE.txtGas(1).Text, "0.00"))
'
'   sSQL = sSQL & " AND (LagDepthMD >= " & sTopDepth & " AND LagDepthMD <= " & sBottomDepth & ")"
'   'sSQL = sSQL & " AND (TotalGas >= " & sMaxGas & " AND TotalGas <= " & sMinGas & ")"
'   sSQL = sSQL & "ORDER BY TotalGas "
'
'   Set rs = Nothing
'   Set rs = New ADODB.Recordset
'   rs.CursorLocation = adUseClient
'   RWEB_Open
'   rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
'   Set rs.ActiveConnection = Nothing
'   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
'   RWEB_Close
'
'   Dim i As Integer
'   Dim sngSumC1 As Double
'   Dim sngSumC2 As Double
'   Dim sngSumC3 As Double
'   Dim sngSumiC4 As Double
'   Dim sngSumnC4 As Double
'   Dim sngSumiC5 As Double
'   Dim sngSumnC5 As Double
'   Dim sngTotal As Double
'   Dim sngC1Avg As Double
'   Dim sngC2Avg As Double
'   Dim sngC3Avg As Double
'   Dim sngiC4Avg As Double
'   Dim sngnC4Avg As Double
'   Dim sngiC5Avg As Double
'   Dim sngnC5Avg As Double
'   sngSumC1 = 0
'   sngSumC2 = 0
'   sngSumC3 = 0
'   sngSumiC4 = 0
'   sngSumnC4 = 0
'   sngSumiC5 = 0
'   sngSumnC5 = 0
'   i = rs.RecordCount
'   If Not i = 0 Then
'      'rs.Find "[TotalGas]= " & sAvgGas
'      'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'      'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'      rs.Filter = "[TotalGas] >= " & Str(sAvgGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.01)
'      If rs.RecordCount > 0 Then
'         Do While Not rs.EOF
'            sngSumC1 = sngSumC1 + cu.getX(ctblMLGasData, "C1", rs.Fields("C1").Value)
'            sngSumC2 = sngSumC2 + cu.getX(ctblMLGasData, "C2", rs.Fields("C2").Value)
'            sngSumC3 = sngSumC3 + cu.getX(ctblMLGasData, "C3", rs.Fields("C3").Value)
'            sngSumiC4 = sngSumiC4 + cu.getX(ctblMLGasData, "iC4", rs.Fields("iC4").Value)
'            sngSumnC4 = sngSumnC4 + cu.getX(ctblMLGasData, "nC4", rs.Fields("nC4").Value)
'            sngSumiC5 = sngSumiC5 + cu.getX(ctblMLGasData, "iC5", rs.Fields("iC5").Value)
'            sngSumnC5 = sngSumnC5 + cu.getX(ctblMLGasData, "nC5", rs.Fields("nC5").Value)
'            rs.MoveNext
'         Loop
'      Else
''   sAvgGasMin = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X - 1)
''   sAvgGasMax = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X + 1)
'
'      End If
'   End If
'
'   If rs.RecordCount > 0 Then
'      sngC1Avg = sngSumC1 / rs.RecordCount
'      sngC2Avg = sngSumC2 / rs.RecordCount
'      sngC3Avg = sngSumC3 / rs.RecordCount
'      sngiC4Avg = sngSumiC4 / rs.RecordCount
'      sngnC4Avg = sngSumnC4 / rs.RecordCount
'      sngiC5Avg = sngSumiC5 / rs.RecordCount
'      sngnC5Avg = sngSumnC5 / rs.RecordCount
'   End If
'
'   txtGas(4).Text = Format(sngC1Avg, "0")
'   txtGas(5).Text = Format(sngC2Avg, "0")
'   txtGas(6).Text = Format(sngC3Avg, "0")
'   txtGas(7).Text = Format(sngiC4Avg, "0")
'   txtGas(8).Text = Format(sngnC4Avg, "0")
'   txtGas(9).Text = Format(sngiC5Avg, "0")
'   txtGas(10).Text = Format(sngnC5Avg, "0")
'End Sub


'Private Sub GetPreviousAverageAlkanes()
'Dim sAvgGas As Double
'Dim sAvgGasUOM
''Dim nRecCount As Long
'Dim dblTotalGasFound As Double
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sAvgGas = Val(txtGas(3).Text)
'   sAvgGasUOM = oCU.storeY(ctblMLGasData, "TotalGas", sAvgGas)
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.Filter = ""
'         rsAlkanesUOM.Sort = "TotalGas DESC"
'
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sAvgGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.01)
'         rsAlkanesUOM.Filter = "[TotalGas] < " & Str(sAvgGasUOM - 0.001) '& " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.001)
'         If Not rsAlkanesUOM.EOF Then 'If rsAlkanesUOM.RecordCount > 0 Then
''            nRecCount = rsAlkanesUOM.RecordCount
''            nRecCount = 0
'            dblTotalGasFound = Format(oCU.getX(ctblMLGasData, "TotalGas", rsAlkanesUOM.Fields(cTotalGasField).Value), "0.00")
'            txtGas(3).Text = Format$(dblTotalGasFound, "0.00")
'            Call txtGas_Validate(3, False)
''            If bGasInUnits Then
''               updTotalGas.Value = dblTotalGasFound
''            Else
''               updTotalGas.Value = dblTotalGasFound * 100
''            End If
'            'GetAverageAlkanes
'         End If
'      End If
'   End If
'
'
'End Sub
'Private Sub GetNextAverageAlkanes()
'Dim sAvgGas As Double
'Dim sAvgGasUOM
'Dim dblTotalGasFound As Double
'
'On Error GoTo err_handler
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sAvgGas = Val(txtGas(3).Text)
'   sAvgGasUOM = oCU.storeY(ctblMLGasData, "TotalGas", sAvgGas)
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.Filter = ""
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sAvgGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.01)
'         rsAlkanesUOM.Filter = "[TotalGas] > " & Str(sAvgGasUOM + 0.001) '& " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.001)
'         rsAlkanesUOM.Sort = "TotalGas ASC"
'         If Not rsAlkanesUOM.EOF Then 'if rsAlkanesUOM.RecordCount > 0 Then
''            nRecCount = rsAlkanesUOM.RecordCount
''            nRecCount = 0
'            dblTotalGasFound = Format(oCU.getX(ctblMLGasData, "TotalGas", rsAlkanesUOM.Fields(cTotalGasField).Value), "0.00")
'            txtGas(3).Text = Format$(dblTotalGasFound, "0.00")
'            Call txtGas_Validate(3, False)
'
''            If bGasInUnits Then
''               updTotalGas.Value = dblTotalGasFound
''            Else
''               updTotalGas.Value = dblTotalGasFound * 100
''            End If
'            'GetAverageAlkanes
'         End If
'      End If
'   End If
'
'err_handler:
'
'End Sub


Private Sub GetAverage(ByVal pValueGas As Double, txtC1 As TextBox, txtC2 As TextBox, txtC3 As TextBox, txtiC4 As TextBox, txtnC4 As TextBox, txtiC5 As TextBox _
                        , txtnC5 As TextBox, txtHe As TextBox, txtH2 As TextBox, txtArgon As TextBox, txtN2 As TextBox, txtO2 As TextBox, txtCO2 As TextBox, txtH2S As TextBox, Optional bAverage As Boolean = False)
Dim sSql As String
Dim sTopDepth As Double
Dim sBottomDepth As Double
Dim sAvgGas As Double
Dim sAvgGasUOM

Dim sngSumC1 As Double, sngSumC2 As Double, sngSumC3 As Double
Dim sngSumiC4 As Double, sngSumnC4 As Double, sngSumiC5 As Double, sngSumnC5 As Double
Dim sngTotal As Double
Dim sngC1Avg As Double, sngC2Avg As Double, sngC3Avg As Double
Dim sngiC4Avg As Double, sngnC4Avg As Double, sngiC5Avg As Double, sngnC5Avg As Double
Dim nRecCount As Long
Dim sFmt As String

Dim sngSumCO2 As Double, sngSumH2S As Double    'ARS-20120625 CO2 & H2S
Dim sngCO2Avg As Double, sngH2SAvg As Double    'ARS-20120625 CO2 & H2S

Dim sngSumHe As Double, sngSumH2 As Double, sngSumArgon As Double, sngSumO2 As Double, sngSumN2 As Double   'YFC20230825 He, H2, Argon, O2, N2
Dim sngHeAvg As Double, sngH2Avg As Double, sngArgonAvg As Double, sngO2Avg As Double, sngN2Avg As Double   'YFC20230825 He, H2, Argon, O2, N2

   If graMorningGas.Series.Count = 0 Then
      Exit Sub
   End If
   
   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
      Exit Sub
   End If
   
   sAvgGas = val(pValueGas)
   sAvgGasUOM = GetConvertUOM(sAvgGas) ' oCU.storeY(ctblMLGasData, "TotalGas", sAvgGas)
   
   sngSumC1 = 0
   sngSumC2 = 0
   sngSumC3 = 0
   sngSumiC4 = 0
   sngSumnC4 = 0
   sngSumiC5 = 0
   sngSumnC5 = 0
   
   sngSumCO2 = 0    'ARS-20120625 CO2 & H2S
   sngSumH2S = 0    'ARS-20120625 CO2 & H2S
   
   sngSumHe = 0      'YFC20230825 He, H2, Argon, O2, N2
   sngSumH2 = 0      'YFC20230825 He, H2, Argon, O2, N2
   sngSumArgon = 0   'YFC20230825 He, H2, Argon, O2, N2
   sngSumO2 = 0      'YFC20230825 He, H2, Argon, O2, N2
   sngSumN2 = 0      'YFC20230825 He, H2, Argon, O2, N2
   
   If Not (rsAlkanesUOM Is Nothing) Then
      If rsAlkanesUOM.State = adStateOpen Then
         rsAlkanesUOM.filter = ""
         rsAlkanesUOM.filter = GetFilter(sAvgGasUOM)
         
         rsAlkanesUOM.Sort = "TotalGas ASC"
         If rsAlkanesUOM.RecordCount > 0 Then
            nRecCount = rsAlkanesUOM.RecordCount
            Do While Not rsAlkanesUOM.EOF
               If Not IsNull(rsAlkanesUOM.Fields("C1").Value) Then
                  sngSumC1 = sngSumC1 + rsAlkanesUOM.Fields("C1").Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields("C2").Value) Then
                  sngSumC2 = sngSumC2 + rsAlkanesUOM.Fields("C2").Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields("C3").Value) Then
                  sngSumC3 = sngSumC3 + rsAlkanesUOM.Fields("C3").Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields("iC4").Value) Then
                  sngSumiC4 = sngSumiC4 + rsAlkanesUOM.Fields("iC4").Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields("nC4").Value) Then
                  sngSumnC4 = sngSumnC4 + rsAlkanesUOM.Fields("nC4").Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields("iC5").Value) Then
                  sngSumiC5 = sngSumiC5 + rsAlkanesUOM.Fields("iC5").Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields("nC5").Value) Then
                  sngSumnC5 = sngSumnC5 + rsAlkanesUOM.Fields("nC5").Value
               End If
               
               If Not IsNull(rsAlkanesUOM.Fields(cCO2).Value) Then
                  sngSumCO2 = sngSumCO2 + rsAlkanesUOM.Fields(cCO2).Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields(cH2S).Value) Then
                  sngSumH2S = sngSumH2S + rsAlkanesUOM.Fields(cH2S).Value
               End If
               
               If Not IsNull(rsAlkanesUOM.Fields(cHe).Value) Then
                  sngSumHe = sngSumHe + rsAlkanesUOM.Fields(cHe).Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields(cH2).Value) Then
                  sngSumH2 = sngSumH2 + rsAlkanesUOM.Fields(cH2).Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields(cArgon).Value) Then
                  sngSumArgon = sngSumArgon + rsAlkanesUOM.Fields(cArgon).Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields(cO2).Value) Then
                  sngSumO2 = sngSumO2 + rsAlkanesUOM.Fields(cO2).Value
               End If
               If Not IsNull(rsAlkanesUOM.Fields(cN2).Value) Then
                  sngSumN2 = sngSumN2 + rsAlkanesUOM.Fields(cN2).Value
               End If
               
               rsAlkanesUOM.MoveNext
            Loop
         Else
         End If
      End If
   End If
   
   If nRecCount > 0 Then
      sngC1Avg = sngSumC1 / nRecCount
      sngC2Avg = sngSumC2 / nRecCount
      sngC3Avg = sngSumC3 / nRecCount
      sngiC4Avg = sngSumiC4 / nRecCount
      sngnC4Avg = sngSumnC4 / nRecCount
      sngiC5Avg = sngSumiC5 / nRecCount
      sngnC5Avg = sngSumnC5 / nRecCount
      sngCO2Avg = sngSumCO2 / nRecCount
      sngH2SAvg = sngSumH2S / nRecCount
      sngHeAvg = sngSumHe / nRecCount
      sngH2Avg = sngSumH2 / nRecCount
      sngArgonAvg = sngSumArgon / nRecCount
      sngO2Avg = sngSumO2 / nRecCount
      sngN2Avg = sngSumN2 / nRecCount
   End If
   
   If optTotalGas.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
      txtC1.Text = Format(sngC1Avg, sFmt)
      
      sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
      txtC2.Text = Format(sngC2Avg, sFmt)
      
      sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
      txtC3.Text = Format(sngC3Avg, sFmt)
      
      sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
      txtiC4.Text = Format(sngiC4Avg, sFmt)
      
      sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
      txtnC4.Text = Format(sngnC4Avg, sFmt)
      
      sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
      txtiC5.Text = Format(sngiC5Avg, sFmt)
      
      sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
      txtnC5.Text = Format(sngnC5Avg, sFmt)
   ElseIf OptHe.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtHe.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtHe.Text = Format(sngHeAvg, sFmt)
      End If
      
   ElseIf OptH2.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtH2.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtH2.Text = Format(sngH2Avg, sFmt)
      End If
      
      
   ElseIf OptArgon.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtArgon.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtArgon.Text = Format(sngArgonAvg, sFmt)
      End If
      
      
   ElseIf OptN2.Value = True Then
      'sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
      sFmt = IIf(VarForLabelN2 = "%" Or (VarForLabelN2 = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtN2.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtN2.Text = Format(sngN2Avg, sFmt)
      End If
      
      
   ElseIf OptO2.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtO2.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtO2.Text = Format(sngO2Avg, sFmt)
      End If
      
      
   ElseIf OptCO2.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtCO2.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtCO2.Text = Format(sngCO2Avg, sFmt)
      End If
      
      
   ElseIf OptH2S.Value = True Then
      sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
      If bAverage Then
         txtH2S.Text = Format(sAvgGasUOM, sFmt)
      Else
         txtH2S.Text = Format(sngH2SAvg, sFmt)
      End If
      
      
   End If
End Sub


Private Sub GetAverageAlkanes()

   
   
   Call GetAverage(txtGas(3).Text, txtGas(4), txtGas(5), txtGas(6), txtGas(7), txtGas(8), txtGas(9), txtGas(10), txtGas(43), txtGas(44), txtGas(45), txtGas(47), txtGas(46), txtGas(37), txtGas(38), True)

   If optTotalGas.Value = True Then
      AverageGas = val(txtGas(3).Text)
   End If
'
'
'Dim sSql
'Dim sTopDepth As Double
'Dim sBottomDepth As Double
'Dim sAvgGas As Double
'Dim sAvgGasUOM
'
'Dim sngSumC1 As Double, sngSumC2 As Double, sngSumC3 As Double
'Dim sngSumiC4 As Double, sngSumnC4 As Double, sngSumiC5 As Double, sngSumnC5 As Double
'Dim sngTotal As Double
'Dim sngC1Avg As Double, sngC2Avg As Double, sngC3Avg As Double
'Dim sngiC4Avg As Double, sngnC4Avg As Double, sngiC5Avg As Double, sngnC5Avg As Double
'Dim nRecCount As Long
'Dim sFmt As String
'
'Dim sngSumCO2 As Double, sngSumH2S As Double    'ARS-20120625 CO2 & H2S
'Dim sngCO2Avg As Double, sngH2SAvg As Double    'ARS-20120625 CO2 & H2S
'
'Dim sngSumHe As Double, sngSumH2 As Double, sngSumArgon As Double, sngSumO2 As Double, sngSumN2 As Double   'YFC20230825 He, H2, Argon, O2, N2
'Dim sngHeAvg As Double, sngH2Avg As Double, sngArgonAvg As Double, sngO2Avg As Double, sngN2Avg As Double   'YFC20230825 He, H2, Argon, O2, N2
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sAvgGas = val(txtGas(3).Text)
'   sAvgGasUOM = GetConvertUOM(sAvgGas) ' oCU.storeY(ctblMLGasData, "TotalGas", sAvgGas)
'
'   sngSumC1 = 0
'   sngSumC2 = 0
'   sngSumC3 = 0
'   sngSumiC4 = 0
'   sngSumnC4 = 0
'   sngSumiC5 = 0
'   sngSumnC5 = 0
'
'   sngSumCO2 = 0    'ARS-20120625 CO2 & H2S
'   sngSumH2S = 0    'ARS-20120625 CO2 & H2S
'
'   sngSumHe = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumH2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumArgon = 0   'YFC20230825 He, H2, Argon, O2, N2
'   sngSumO2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumN2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.filter = ""
'
'         rsAlkanesUOM.filter = GetFilter(sAvgGasUOM)
'
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sAvgGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.01)
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sAvgGasUOM - 0.001) & " AND [TotalGas] <= " & Str(sAvgGasUOM + 0.001)
'         rsAlkanesUOM.Sort = "TotalGas ASC"
'         If rsAlkanesUOM.RecordCount > 0 Then
'            nRecCount = rsAlkanesUOM.RecordCount
'            Do While Not rsAlkanesUOM.EOF
'               If Not IsNull(rsAlkanesUOM.Fields("C1").Value) Then
'                  sngSumC1 = sngSumC1 + rsAlkanesUOM.Fields("C1").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("C2").Value) Then
'                  sngSumC2 = sngSumC2 + rsAlkanesUOM.Fields("C2").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("C3").Value) Then
'                  sngSumC3 = sngSumC3 + rsAlkanesUOM.Fields("C3").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("iC4").Value) Then
'                  sngSumiC4 = sngSumiC4 + rsAlkanesUOM.Fields("iC4").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("nC4").Value) Then
'                  sngSumnC4 = sngSumnC4 + rsAlkanesUOM.Fields("nC4").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("iC5").Value) Then
'                  sngSumiC5 = sngSumiC5 + rsAlkanesUOM.Fields("iC5").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("nC5").Value) Then
'                  sngSumnC5 = sngSumnC5 + rsAlkanesUOM.Fields("nC5").Value
'               End If
'
'               'ARS-20120625 CO2 & H2S
'               If Not IsNull(rsAlkanesUOM.Fields(cCO2).Value) Then
'                  sngSumCO2 = sngSumCO2 + rsAlkanesUOM.Fields(cCO2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cH2S).Value) Then
'                  sngSumH2S = sngSumH2S + rsAlkanesUOM.Fields(cH2S).Value
'               End If
'               'end of ARS-20120625 CO2 & H2S
'
'               'YFC 20230823 He, H2, Argon, O2, N2
'               If Not IsNull(rsAlkanesUOM.Fields(cHe).Value) Then
'                  sngSumHe = sngSumHe + rsAlkanesUOM.Fields(cHe).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cH2).Value) Then
'                  sngSumH2 = sngSumH2 + rsAlkanesUOM.Fields(cH2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cArgon).Value) Then
'                  sngSumArgon = sngSumArgon + rsAlkanesUOM.Fields(cArgon).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cO2).Value) Then
'                  sngSumO2 = sngSumO2 + rsAlkanesUOM.Fields(cO2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cN2).Value) Then
'                  sngSumN2 = sngSumN2 + rsAlkanesUOM.Fields(cN2).Value
'               End If
'               'End Of YFC 20230823 He, H2, Argon, O2, N2
'
'               rsAlkanesUOM.MoveNext
'            Loop
'         Else
'   '   sAvgGasMin = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X - 1)
'   '   sAvgGasMax = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X + 1)
'
'         End If
'      End If
'   End If
'
'   If nRecCount > 0 Then
'      sngC1Avg = sngSumC1 / nRecCount
'      sngC2Avg = sngSumC2 / nRecCount
'      sngC3Avg = sngSumC3 / nRecCount
'      sngiC4Avg = sngSumiC4 / nRecCount
'      sngnC4Avg = sngSumnC4 / nRecCount
'      sngiC5Avg = sngSumiC5 / nRecCount
'      sngnC5Avg = sngSumnC5 / nRecCount
'
'      'ARS-20120625 CO2 & H2S
'      sngCO2Avg = sngSumCO2 / nRecCount
'      sngH2SAvg = sngSumH2S / nRecCount
'      'end of ARS-20120625 CO2 & H2S
'
'      'YFC 20230825 He, H2, Argon, O2, N2
'      sngHeAvg = sngSumHe / nRecCount
'      sngH2Avg = sngSumH2 / nRecCount
'      sngArgonAvg = sngSumArgon / nRecCount
'      sngO2Avg = sngSumO2 / nRecCount
'      sngN2Avg = sngSumN2 / nRecCount
'      'End Of YFC 20230825 He, H2, Argon, O2, N2
'   End If
'
'   If optTotalGas.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
'      txtGas(4).Text = Format(sngC1Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
'      txtGas(5).Text = Format(sngC2Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
'      txtGas(6).Text = Format(sngC3Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
'      txtGas(7).Text = Format(sngiC4Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
'      txtGas(8).Text = Format(sngnC4Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
'      txtGas(9).Text = Format(sngiC5Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
'      txtGas(10).Text = Format(sngnC5Avg, sFmt)
'   ElseIf OptHe.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
'      txtGas(43).Text = Format(sngHeAvg, sFmt)
'   ElseIf OptH2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
'      txtGas(44).Text = Format(sngH2Avg, sFmt)
'   ElseIf OptArgon.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
'      txtGas(45).Text = Format(sngArgonAvg, sFmt)
'   ElseIf OptN2.Value = True Then
'      'sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
'      sFmt = IIf(VarForLabelN2 = "%" Or (VarForLabelN2 = "volpercent"), "0.0000", "0")
'      txtGas(47).Text = Format(sngN2Avg, sFmt)
'   ElseIf OptO2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
'      txtGas(46).Text = Format(sngO2Avg, sFmt)
'   ElseIf OptCO2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
'      txtGas(37).Text = Format(sngCO2Avg, sFmt)
'   ElseIf OptH2S.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
'      txtGas(38).Text = Format(sngH2SAvg, sFmt)
'   End If
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
''   txtGas(4).Text = Format(sngC1Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
''   txtGas(5).Text = Format(sngC2Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
''   txtGas(6).Text = Format(sngC3Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
''   txtGas(7).Text = Format(sngiC4Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
''   txtGas(8).Text = Format(sngnC4Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
''   txtGas(9).Text = Format(sngiC5Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
''   txtGas(10).Text = Format(sngnC5Avg, sFmt)
'
'   'ARS-20120625
''   sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
''   txtGas(37).Text = Format(sngCO2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
''   txtGas(38).Text = Format(sngH2SAvg, sFmt)
'   'end of ARS-20120625
'
'   'YFC 20230825 He, H2, Argon, O2, N2
''   sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
''   txtGas(43).Text = Format(sngHeAvg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
''   txtGas(44).Text = Format(sngH2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
''   txtGas(45).Text = Format(sngArgonAvg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
''   txtGas(46).Text = Format(sngO2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
''   txtGas(47).Text = Format(sngN2Avg, sFmt)
'   'End Of YFC 20230825 He, H2, Argon, O2, N2
   
End Sub

'Private Sub GetPreviousAverageMinAlkanes()
'Dim sMinGas As Double
'Dim sMinGasUOM As Double
'Dim dblMinGasFound As Double
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sMinGas = Val(txtGas(20).Text)
'   sMinGasUOM = oCU.storeY(ctblMLGasData, "TotalGas", sMinGas)
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.Filter = ""
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sMinGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sMinGasUOM + 0.01)
'         rsAlkanesUOM.Filter = "[TotalGas] < " & Str(sMinGasUOM - 0.001)
'         rsAlkanesUOM.Sort = "TotalGas DESC"
'         If Not rsAlkanesUOM.EOF Then 'if rsAlkanesUOM.RecordCount > 0 Then
'            'nRecCount = rsAlkanesUOM.RecordCount
'            dblMinGasFound = Format(oCU.getX(ctblMLGasData, "TotalGas", rsAlkanesUOM.Fields(cTotalGasField).Value), "0.00")
'            txtGas(20).Text = Format$(dblMinGasFound, "0.00")
'            Call txtGas_Validate(20, False)
'         End If
'      End If
'   End If
'End Sub


'Private Sub GetNextAverageMinAlkanes()
'Dim sMinGas As Double
'Dim sMinGasUOM As Double
'Dim dblMinGasFound As Double
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sMinGas = Val(txtGas(20).Text)
'   sMinGasUOM = oCU.storeY(ctblMLGasData, "TotalGas", sMinGas)
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.Filter = ""
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sMinGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sMinGasUOM + 0.01)
'         rsAlkanesUOM.Filter = "[TotalGas] > " & Str(sMinGasUOM + 0.001)
'         rsAlkanesUOM.Sort = "TotalGas ASC"
'         If Not rsAlkanesUOM.EOF Then 'if rsAlkanesUOM.RecordCount > 0 Then
'            'nRecCount = rsAlkanesUOM.RecordCount
'            dblMinGasFound = Format(oCU.getX(ctblMLGasData, "TotalGas", rsAlkanesUOM.Fields(cTotalGasField).Value), "0.00")
'            txtGas(20).Text = Format$(dblMinGasFound, "0.00")
'            Call txtGas_Validate(20, False)
'         End If
'      End If
'   End If
'End Sub


Private Sub GetAverageMinAlkanes()
   
   Call GetAverage(txtGas(20).Text, txtGas(22), txtGas(24), txtGas(26), txtGas(28), txtGas(30), txtGas(32), txtGas(34), txtGas(48), txtGas(49), txtGas(50), txtGas(52), txtGas(51), txtGas(39), txtGas(41))
   If optTotalGas.Value = True Then
      MinGas = val(txtGas(20).Text)
   End If
   
'Dim sSql
'Dim sTopDepth As Double
'Dim sBottomDepth As Double
'Dim sMinGas As Double
'Dim sMinGasUOM
'
'Dim sngSumC1 As Double, sngSumC2 As Double, sngSumC3 As Double
'Dim sngSumiC4 As Double, sngSumnC4 As Double, sngSumiC5 As Double, sngSumnC5 As Double
'Dim sngTotal As Double
'Dim sngC1Avg As Double, sngC2Avg As Double, sngC3Avg As Double
'Dim sngiC4Avg As Double, sngnC4Avg As Double, sngiC5Avg As Double, sngnC5Avg As Double
'Dim nRecCount As Long
'Dim sFmt As String
'
'Dim sngSumCO2 As Double, sngSumH2S As Double    'ARS-20120625 CO2 & H2S
'Dim sngCO2Avg As Double, sngH2SAvg As Double    'ARS-20120625 CO2 & H2S
'
'Dim sngSumHe As Double, sngSumH2 As Double, sngSumArgon As Double, sngSumO2 As Double, sngSumN2 As Double   'YFC20230825 He, H2, Argon, O2, N2
'Dim sngHeAvg As Double, sngH2Avg As Double, sngArgonAvg As Double, sngO2Avg As Double, sngN2Avg As Double   'YFC20230825 He, H2, Argon, O2, N2
'
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sMinGas = val(txtGas(20).Text)
'   sMinGasUOM = GetConvertUOM(sMinGas) ' oCU.storeY(ctblMLGasData, "TotalGas", sMinGas)
'
'   sngSumC1 = 0
'   sngSumC2 = 0
'   sngSumC3 = 0
'   sngSumiC4 = 0
'   sngSumnC4 = 0
'   sngSumiC5 = 0
'   sngSumnC5 = 0
'
'   sngSumCO2 = 0    'ARS-20120625 CO2 & H2S
'   sngSumH2S = 0    'ARS-20120625 CO2 & H2S
'
'   sngSumHe = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumH2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumArgon = 0   'YFC20230825 He, H2, Argon, O2, N2
'   sngSumO2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumN2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.filter = ""
'
'         rsAlkanesUOM.filter = GetFilter(sMinGasUOM)
'
'
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sMinGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sMinGasUOM + 0.01)
'         rsAlkanesUOM.Sort = "TotalGas ASC"
'         If rsAlkanesUOM.RecordCount > 0 Then
'            nRecCount = rsAlkanesUOM.RecordCount
'            Do While Not rsAlkanesUOM.EOF
'               If Not IsNull(rsAlkanesUOM.Fields("C1").Value) Then
'                  sngSumC1 = sngSumC1 + rsAlkanesUOM.Fields("C1").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("C2").Value) Then
'                  sngSumC2 = sngSumC2 + rsAlkanesUOM.Fields("C2").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("C3").Value) Then
'                  sngSumC3 = sngSumC3 + rsAlkanesUOM.Fields("C3").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("iC4").Value) Then
'                  sngSumiC4 = sngSumiC4 + rsAlkanesUOM.Fields("iC4").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("nC4").Value) Then
'                  sngSumnC4 = sngSumnC4 + rsAlkanesUOM.Fields("nC4").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("iC5").Value) Then
'                  sngSumiC5 = sngSumiC5 + rsAlkanesUOM.Fields("iC5").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("nC5").Value) Then
'                  sngSumnC5 = sngSumnC5 + rsAlkanesUOM.Fields("nC5").Value
'               End If
'
'               'ARS-20120625 CO2 & H2S
'               If Not IsNull(rsAlkanesUOM.Fields(cCO2).Value) Then
'                  sngSumCO2 = sngSumCO2 + rsAlkanesUOM.Fields(cCO2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cH2S).Value) Then
'                  sngSumH2S = sngSumH2S + rsAlkanesUOM.Fields(cH2S).Value
'               End If
'               'end of ARS-20120625 CO2 & H2S
'
'               'YFC 20230823 He, H2, Argon, O2, N2
'               If Not IsNull(rsAlkanesUOM.Fields(cHe).Value) Then
'                  sngSumHe = sngSumHe + rsAlkanesUOM.Fields(cHe).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cH2).Value) Then
'                  sngSumH2 = sngSumH2 + rsAlkanesUOM.Fields(cH2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cArgon).Value) Then
'                  sngSumArgon = sngSumArgon + rsAlkanesUOM.Fields(cArgon).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cO2).Value) Then
'                  sngSumO2 = sngSumO2 + rsAlkanesUOM.Fields(cO2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cN2).Value) Then
'                  sngSumN2 = sngSumN2 + rsAlkanesUOM.Fields(cN2).Value
'               End If
'               'End Of YFC 20230823 He, H2, Argon, O2, N2
'               rsAlkanesUOM.MoveNext
'            Loop
'         Else
'   '   sAvgGasMin = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X - 1)
'   '   sAvgGasMax = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X + 1)
'
'         End If
'      End If
'   End If
'
'   If nRecCount > 0 Then
'      sngC1Avg = sngSumC1 / nRecCount
'      sngC2Avg = sngSumC2 / nRecCount
'      sngC3Avg = sngSumC3 / nRecCount
'      sngiC4Avg = sngSumiC4 / nRecCount
'      sngnC4Avg = sngSumnC4 / nRecCount
'      sngiC5Avg = sngSumiC5 / nRecCount
'      sngnC5Avg = sngSumnC5 / nRecCount
'
'      'ARS-20120625 CO2 & H2S
'      sngCO2Avg = sngSumCO2 / nRecCount
'      sngH2SAvg = sngSumH2S / nRecCount
'      'end of ARS-20120625 CO2 & H2S
'
'      'YFC 20230825 He, H2, Argon, O2, N2
'      sngHeAvg = sngSumHe / nRecCount
'      sngH2Avg = sngSumH2 / nRecCount
'      sngArgonAvg = sngSumArgon / nRecCount
'      sngO2Avg = sngSumO2 / nRecCount
'      sngN2Avg = sngSumN2 / nRecCount
'      'End Of YFC 20230825 He, H2, Argon, O2, N2
'   End If
'
'   If optTotalGas.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
'      txtGas(22).Text = Format(sngC1Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
'      txtGas(24).Text = Format(sngC2Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
'      txtGas(26).Text = Format(sngC3Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
'      txtGas(28).Text = Format(sngiC4Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
'      txtGas(30).Text = Format(sngnC4Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
'      txtGas(32).Text = Format(sngiC5Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
'      txtGas(34).Text = Format(sngnC5Avg, sFmt)
'   ElseIf OptHe.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
'      txtGas(48).Text = Format(sngHeAvg, sFmt)
'   ElseIf OptH2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
'      txtGas(49).Text = Format(sngH2Avg, sFmt)
'   ElseIf OptArgon.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
'      txtGas(50).Text = Format(sngArgonAvg, sFmt)
'   ElseIf OptN2.Value = True Then
'      'sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
'      sFmt = IIf(VarForLabelN2 = "%" Or (VarForLabelN2 = "volpercent"), "0.0000", "0")
'      txtGas(52).Text = Format(sngN2Avg, sFmt)
'   ElseIf OptO2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
'      txtGas(51).Text = Format(sngO2Avg, sFmt)
'   ElseIf OptCO2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
'      txtGas(39).Text = Format(sngCO2Avg, sFmt)
'   ElseIf OptH2S.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
'      txtGas(41).Text = Format(sngH2SAvg, sFmt)
'   End If
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
''   txtGas(22).Text = Format(sngC1Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
''   txtGas(24).Text = Format(sngC2Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
''   txtGas(26).Text = Format(sngC3Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
''   txtGas(28).Text = Format(sngiC4Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
''   txtGas(30).Text = Format(sngnC4Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
''   txtGas(32).Text = Format(sngiC5Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
''   txtGas(34).Text = Format(sngnC5Avg, sFmt)
'
'   'ARS-20120625
''   sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
''   txtGas(39).Text = Format(sngCO2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
''   txtGas(41).Text = Format(sngH2SAvg, sFmt)
'   'end of ARS-20120625
'
'   'YFC 20230825 He, H2, Argon, O2, N2
''   sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
''   txtGas(48).Text = Format(sngHeAvg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
''   txtGas(49).Text = Format(sngH2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
''   txtGas(50).Text = Format(sngArgonAvg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
''   txtGas(51).Text = Format(sngO2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
''   txtGas(52).Text = Format(sngN2Avg, sFmt)
'   'End Of YFC 20230825 He, H2, Argon, O2, N2
End Sub

Private Function getFilterForNextPrevAlkanes(ByVal pGasUOM As Double, ByVal bGetPrevious As Boolean, ByRef pSort As String) As String
   Dim rFilter As String
   rFilter = ""
   If bGetPrevious Then
      If optTotalGas.Value = True Then
         rFilter = "[TotalGas] < " & Str(pGasUOM - 0.01)
         pSort = "TotalGas DESC"
      ElseIf OptHe.Value = True Then
         rFilter = "[He] < " & Str(pGasUOM - 0.01)
         pSort = "He DESC"
      ElseIf OptH2.Value = True Then
         rFilter = "[H2] < " & Str(pGasUOM - 0.01)
         pSort = "H2 DESC"
      ElseIf OptArgon.Value = True Then
         rFilter = "[Argon] < " & Str(pGasUOM - 0.01)
         pSort = "Argon DESC"
      ElseIf OptN2.Value = True Then
         rFilter = "[N2] < " & Str(pGasUOM - 0.01)
         pSort = "N2 DESC"
      ElseIf OptO2.Value = True Then
         rFilter = "[O2] < " & Str(pGasUOM - 0.01)
         pSort = "O2 DESC"
      ElseIf OptCO2.Value = True Then
         rFilter = "[CO2] < " & Str(pGasUOM - 0.01)
         pSort = "CO2 DESC"
      ElseIf OptH2S.Value = True Then
         rFilter = "[H2S] < " & Str(pGasUOM - 0.01)
         pSort = "H2S DESC"
      End If
   Else
      If optTotalGas.Value = True Then
         rFilter = "[TotalGas] > " & Str(pGasUOM + 0.01)
         pSort = "TotalGas ASC"
      ElseIf OptHe.Value = True Then
         rFilter = "[He] > " & Str(pGasUOM + 0.01)
         pSort = "He ASC"
      ElseIf OptH2.Value = True Then
         rFilter = "[H2] > " & Str(pGasUOM + 0.01)
         pSort = "H2 ASC"
      ElseIf OptArgon.Value = True Then
         rFilter = "[Argon] > " & Str(pGasUOM + 0.01)
         pSort = "Argon ASC"
      ElseIf OptN2.Value = True Then
         rFilter = "[N2] > " & Str(pGasUOM + 0.01)
         pSort = "N2 ASC"
      ElseIf OptO2.Value = True Then
         rFilter = "[O2] > " & Str(pGasUOM + 0.01)
         pSort = "O2 ASC"
      ElseIf OptCO2.Value = True Then
         rFilter = "[CO2] > " & Str(pGasUOM + 0.01)
         pSort = "CO2 ASC"
      ElseIf OptH2S.Value = True Then
         rFilter = "[H2S] > " & Str(pGasUOM + 0.01)
         pSort = "H2S ASC"
      End If
   End If
   
   getFilterForNextPrevAlkanes = rFilter
End Function



'ControlIndex
'3 - Total Gas
'20 - Min Gas
'21 - Max Gas
Private Sub GetNextPrevAlkanes(ByVal iIdxControl As Integer, ByVal bGetPrevious As Boolean)
Dim dblGas As Double
Dim dblGasUOM As Double
Dim dblGasFound As Double
Dim ControlIndex As Integer
Dim sSort As String
Dim rsAlkanesUOMClone As New ADODB.Recordset
   
   If graMorningGas.Series.Count = 0 Then
      Exit Sub
   End If

   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
      Exit Sub
   End If
   
   dblGas = val(txtGas(iIdxControl).Text)
   dblGasUOM = GetConvertUOM(dblGas) ' oCU.storeY(ctblMLGasData, "TotalGas", dblGas)
   
   sSort = ""

   If Not (rsAlkanesUOM Is Nothing) Then
      If rsAlkanesUOM.State = adStateOpen Then
         'rs.Find "[TotalGas]= " & sAvgGas
         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
         rsAlkanesUOM.filter = ""
         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sMinGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sMinGasUOM + 0.01)
         rsAlkanesUOM.filter = getFilterForNextPrevAlkanes(dblGasUOM, bGetPrevious, sSort)
         rsAlkanesUOM.Sort = sSort

'         If bGetPrevious Then
'            rsAlkanesUOM.filter = "[TotalGas] < " & Str(dblGasUOM - 0.01)
'            rsAlkanesUOM.Sort = "TotalGas DESC"
'         Else
'            rsAlkanesUOM.filter = "[TotalGas] > " & Str(dblGasUOM + 0.01)
'                                                                     '810000002
'            rsAlkanesUOM.Sort = "TotalGas ASC"
'         End If
         If Not rsAlkanesUOM.EOF Then 'if rsAlkanesUOM.RecordCount > 0 Then
            'dblGasFound = Format(oCU.getX(ctblMLGasData, "TotalGas", rsAlkanesUOM.Fields(cTotalGasField).Value), "0.00")
            dblGasFound = GetGasValue(rsAlkanesUOM)
            txtGas(iIdxControl).Text = Format$(dblGasFound, "0.00")
            Call txtGas_Validate(iIdxControl, False)
         End If
      End If
   End If
End Sub

Function GetGasValue(ByVal rsAlkanesUOM As ADODB.Recordset) As Double
   Dim dGasValue As Double
   If optTotalGas.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "TotalGas", rsAlkanesUOM.Fields(cTotalGasField).Value), "0.00")
   ElseIf OptHe.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "He", rsAlkanesUOM.Fields(cHe).Value), "0.00")
   ElseIf OptH2.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "H2", rsAlkanesUOM.Fields(cH2).Value), "0.00")
   ElseIf OptArgon.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "Argon", rsAlkanesUOM.Fields(cArgon).Value), "0.00")
   ElseIf OptN2.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "N2", rsAlkanesUOM.Fields(cN2).Value), "0.00")
   ElseIf OptO2.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "O2", rsAlkanesUOM.Fields(cO2).Value), "0.00")
   ElseIf OptCO2.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "CO2", rsAlkanesUOM.Fields(cCO2).Value), "0.00")
   ElseIf OptH2S.Value = True Then
      dGasValue = Format(oCU.getX(ctblMLGasData, "H2S", rsAlkanesUOM.Fields(cH2S).Value), "0.00")
   End If
   GetGasValue = dGasValue
End Function

Function GetConvertUOM(ByVal pTotal As Double) As Double
   Dim sMaxGasUOM
   If optTotalGas.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "TotalGas", pTotal)
   ElseIf OptHe.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "He", pTotal)
   ElseIf OptH2.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "H2", pTotal)
   ElseIf OptArgon.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "Argon", pTotal)
   ElseIf OptN2.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "N2", pTotal)
   ElseIf OptO2.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "O2", pTotal)
   ElseIf OptCO2.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "CO2", pTotal)
   ElseIf OptH2S.Value = True Then
      sMaxGasUOM = oCU.storeY(ctblMLGasData, "H2S", pTotal)
   End If
   GetConvertUOM = sMaxGasUOM
End Function

Function GetFilter(ByVal sGasUOM As Double) As String
   Dim filter As String
   If optTotalGas.Value = True Then
      filter = "[TotalGas] >= " & Str(sGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sGasUOM + 0.01)
   ElseIf OptHe.Value = True Then
      filter = "[He] >= " & Str(sGasUOM - 0.01) & " AND [He] <= " & Str(sGasUOM + 0.01)
   ElseIf OptH2.Value = True Then
      filter = "[H2] >= " & Str(sGasUOM - 0.01) & " AND [H2] <= " & Str(sGasUOM + 0.01)
   ElseIf OptArgon.Value = True Then
      filter = "[Argon] >= " & Str(sGasUOM - 0.01) & " AND [Argon] <= " & Str(sGasUOM + 0.01)
   ElseIf OptN2.Value = True Then
      filter = "[N2] >= " & Str(sGasUOM - 0.01) & " AND [N2] <= " & Str(sGasUOM + 0.01)
   ElseIf OptO2.Value = True Then
      filter = "[O2] >= " & Str(sGasUOM - 0.01) & " AND [O2] <= " & Str(sGasUOM + 0.01)
   ElseIf OptCO2.Value = True Then
      filter = "[CO2] >= " & Str(sGasUOM - 0.01) & " AND [CO2] <= " & Str(sGasUOM + 0.01)
   ElseIf OptH2S.Value = True Then
      filter = "[H2S] >= " & Str(sGasUOM - 0.01) & " AND [H2S] <= " & Str(sGasUOM + 0.01)
   End If
   GetFilter = filter
End Function

Private Sub GetAverageMaxAlkanes()

   Call GetAverage(txtGas(21).Text, txtGas(23), txtGas(25), txtGas(27), txtGas(29), txtGas(31), txtGas(33), txtGas(35), txtGas(53), txtGas(54), txtGas(55), txtGas(57), txtGas(56), txtGas(40), txtGas(42))
   If optTotalGas.Value = True Then
      MaxGas = val(txtGas(21).Text)
   End If
   
'Dim sSql
'Dim sTopDepth As Double
'Dim sBottomDepth As Double
'Dim sMaxGas As Double
'Dim sMaxGasUOM
'
'Dim sngSumC1 As Double, sngSumC2 As Double, sngSumC3 As Double
'Dim sngSumiC4 As Double, sngSumnC4 As Double, sngSumiC5 As Double, sngSumnC5 As Double
'Dim sngTotal As Double
'Dim sngC1Avg As Double, sngC2Avg As Double, sngC3Avg As Double
'Dim sngiC4Avg As Double, sngnC4Avg As Double, sngiC5Avg As Double, sngnC5Avg As Double
'Dim nRecCount As Long
'Dim sFmt As String
'
'Dim sngSumCO2 As Double, sngSumH2S As Double    'ARS-20120625 CO2 & H2S
'Dim sngCO2Avg As Double, sngH2SAvg As Double    'ARS-20120625 CO2 & H2S
'
'Dim sngSumHe As Double, sngSumH2 As Double, sngSumArgon As Double, sngSumO2 As Double, sngSumN2 As Double   'YFC20230825 He, H2, Argon, O2, N2
'Dim sngHeAvg As Double, sngH2Avg As Double, sngArgonAvg As Double, sngO2Avg As Double, sngN2Avg As Double   'YFC20230825 He, H2, Argon, O2, N2
'
'   If graMorningGas.Series.Count = 0 Then
'      Exit Sub
'   End If
'
'   If graMorningGas.Series(1).SeriesPoints.Count = 0 Then
'      Exit Sub
'   End If
'
'   sMaxGas = val(txtGas(21).Text)
'   sMaxGasUOM = GetConvertUOM(sMaxGas) '  oCU.storeY(ctblMLGasData, "TotalGas", sMaxGas)
'
'   sngSumC1 = 0
'   sngSumC2 = 0
'   sngSumC3 = 0
'   sngSumiC4 = 0
'   sngSumnC4 = 0
'   sngSumiC5 = 0
'   sngSumnC5 = 0
'
'   sngSumCO2 = 0    'ARS-20120625 CO2 & H2S
'   sngSumH2S = 0    'ARS-20120625 CO2 & H2S
'
'   sngSumHe = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumH2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumArgon = 0   'YFC20230825 He, H2, Argon, O2, N2
'   sngSumO2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'   sngSumN2 = 0      'YFC20230825 He, H2, Argon, O2, N2
'
'   If Not (rsAlkanesUOM Is Nothing) Then
'      If rsAlkanesUOM.State = adStateOpen Then
'         'rs.Find "[TotalGas]= " & sAvgGas
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGas - 0.01) & " AND [TotalGas] <= " & Str(sAvgGas + 0.01)
'         'rs.Filter = "[TotalGas] >= " & Str(sAvgGasMin) & " AND [TotalGas] <= " & Str(sAvgGasMax)
'         rsAlkanesUOM.filter = ""
'
'         rsAlkanesUOM.filter = GetFilter(sMaxGasUOM)
'
'         'rsAlkanesUOM.Filter = "[TotalGas] >= " & Str(sMaxGasUOM - 0.01) & " AND [TotalGas] <= " & Str(sMaxGasUOM + 0.01)
'         If rsAlkanesUOM.RecordCount > 0 Then
'            nRecCount = rsAlkanesUOM.RecordCount
'            Do While Not rsAlkanesUOM.EOF
'               If Not IsNull(rsAlkanesUOM.Fields("C1").Value) Then
'                  sngSumC1 = sngSumC1 + rsAlkanesUOM.Fields("C1").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("C2").Value) Then
'                  sngSumC2 = sngSumC2 + rsAlkanesUOM.Fields("C2").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("C3").Value) Then
'                  sngSumC3 = sngSumC3 + rsAlkanesUOM.Fields("C3").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("iC4").Value) Then
'                  sngSumiC4 = sngSumiC4 + rsAlkanesUOM.Fields("iC4").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("nC4").Value) Then
'                  sngSumnC4 = sngSumnC4 + rsAlkanesUOM.Fields("nC4").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("iC5").Value) Then
'                  sngSumiC5 = sngSumiC5 + rsAlkanesUOM.Fields("iC5").Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields("nC5").Value) Then
'                  sngSumnC5 = sngSumnC5 + rsAlkanesUOM.Fields("nC5").Value
'               End If
'
'               'ARS-20120625 CO2 & H2S
'               If Not IsNull(rsAlkanesUOM.Fields(cCO2).Value) Then
'                  sngSumCO2 = sngSumCO2 + rsAlkanesUOM.Fields(cCO2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cH2S).Value) Then
'                  sngSumH2S = sngSumH2S + rsAlkanesUOM.Fields(cH2S).Value
'               End If
'               'end of ARS-20120625 CO2 & H2S
'
'               'YFC 20230823 He, H2, Argon, O2, N2
'               If Not IsNull(rsAlkanesUOM.Fields(cHe).Value) Then
'                  sngSumHe = sngSumHe + rsAlkanesUOM.Fields(cHe).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cH2).Value) Then
'                  sngSumH2 = sngSumH2 + rsAlkanesUOM.Fields(cH2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cArgon).Value) Then
'                  sngSumArgon = sngSumArgon + rsAlkanesUOM.Fields(cArgon).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cO2).Value) Then
'                  sngSumO2 = sngSumO2 + rsAlkanesUOM.Fields(cO2).Value
'               End If
'               If Not IsNull(rsAlkanesUOM.Fields(cN2).Value) Then
'                  sngSumN2 = sngSumN2 + rsAlkanesUOM.Fields(cN2).Value
'               End If
'               'End Of YFC 20230823 He, H2, Argon, O2, N2
'               rsAlkanesUOM.MoveNext
'            Loop
'         Else
'   '   sAvgGasMin = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X - 1)
'   '   sAvgGasMax = cu.storeY(ctblMLGasData, "TotalGas", oLineTotalGas.PtA.X + 1)
'
'         End If
'      End If
'   End If
'
'   If nRecCount > 0 Then
'      sngC1Avg = sngSumC1 / nRecCount
'      sngC2Avg = sngSumC2 / nRecCount
'      sngC3Avg = sngSumC3 / nRecCount
'      sngiC4Avg = sngSumiC4 / nRecCount
'      sngnC4Avg = sngSumnC4 / nRecCount
'      sngiC5Avg = sngSumiC5 / nRecCount
'      sngnC5Avg = sngSumnC5 / nRecCount
'
'      'ARS-20120625 CO2 & H2S
'      sngCO2Avg = sngSumCO2 / nRecCount
'      sngH2SAvg = sngSumH2S / nRecCount
'      'end of ARS-20120625 CO2 & H2S
'
'      'YFC 20230825 He, H2, Argon, O2, N2
'      sngHeAvg = sngSumHe / nRecCount
'      sngH2Avg = sngSumH2 / nRecCount
'      sngArgonAvg = sngSumArgon / nRecCount
'      sngO2Avg = sngSumO2 / nRecCount
'      sngN2Avg = sngSumN2 / nRecCount
'      'End Of YFC 20230825 He, H2, Argon, O2, N2
'   End If
'
'   If optTotalGas.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
'      txtGas(23).Text = Format(sngC1Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
'      txtGas(25).Text = Format(sngC2Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
'      txtGas(27).Text = Format(sngC3Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
'      txtGas(29).Text = Format(sngiC4Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
'      txtGas(31).Text = Format(sngnC4Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
'      txtGas(33).Text = Format(sngiC5Avg, sFmt)
'
'      sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
'      txtGas(35).Text = Format(sngnC5Avg, sFmt)
'   ElseIf OptHe.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
'      txtGas(53).Text = Format(sngHeAvg, sFmt)
'   ElseIf OptH2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
'      txtGas(54).Text = Format(sngH2Avg, sFmt)
'   ElseIf OptArgon.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
'      txtGas(55).Text = Format(sngArgonAvg, sFmt)
'   ElseIf OptN2.Value = True Then
'      'sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
'      sFmt = IIf(VarForLabelN2 = "%" Or (VarForLabelN2 = "volpercent"), "0.0000", "0")
'      txtGas(57).Text = Format(sngN2Avg, sFmt)
'   ElseIf OptO2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
'      txtGas(56).Text = Format(sngO2Avg, sFmt)
'   ElseIf OptCO2.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
'      txtGas(40).Text = Format(sngCO2Avg, sFmt)
'   ElseIf OptH2S.Value = True Then
'      sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
'      txtGas(42).Text = Format(sngH2SAvg, sFmt)
'   End If
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C1") = "%" Or (oCU.Label(ctblMLGasData, "C1") = "volpercent"), "0.0000", "0")
''   txtGas(23).Text = Format(sngC1Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C2") = "%" Or (oCU.Label(ctblMLGasData, "C2") = "volpercent"), "0.0000", "0")
''   txtGas(25).Text = Format(sngC2Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "C3") = "%" Or (oCU.Label(ctblMLGasData, "C3") = "volpercent"), "0.0000", "0")
''   txtGas(27).Text = Format(sngC3Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "iC4") = "%" Or (oCU.Label(ctblMLGasData, "iC4") = "volpercent"), "0.0000", "0")
''   txtGas(29).Text = Format(sngiC4Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "nC4") = "%" Or (oCU.Label(ctblMLGasData, "nC4") = "volpercent"), "0.0000", "0")
''   txtGas(31).Text = Format(sngnC4Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "iC5") = "%" Or (oCU.Label(ctblMLGasData, "iC5") = "volpercent"), "0.0000", "0")
''   txtGas(33).Text = Format(sngiC5Avg, sFmt)
''
''   sFmt = IIf(oCU.Label(ctblMLGasData, "nC5") = "%" Or (oCU.Label(ctblMLGasData, "nC5") = "volpercent"), "0.0000", "0")
''   txtGas(35).Text = Format(sngnC5Avg, sFmt)
'
'   'ARS-20120625
''   sFmt = IIf(oCU.Label(ctblMLGasData, cCO2) = "%" Or (oCU.Label(ctblMLGasData, cCO2) = "volpercent"), "0.0000", "0")
''   txtGas(40).Text = Format(sngCO2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cH2S) = "%" Or (oCU.Label(ctblMLGasData, cH2S) = "volpercent"), "0.0000", "0")
''   txtGas(42).Text = Format(sngH2SAvg, sFmt)
'   'end of ARS-20120625
'
'   'YFC 20230825 He, H2, Argon, O2, N2
''   sFmt = IIf(oCU.Label(ctblMLGasData, cHe) = "%" Or (oCU.Label(ctblMLGasData, cHe) = "volpercent"), "0.0000", "0")
''   txtGas(53).Text = Format(sngHeAvg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cH2) = "%" Or (oCU.Label(ctblMLGasData, cH2) = "volpercent"), "0.0000", "0")
''   txtGas(54).Text = Format(sngH2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cArgon) = "%" Or (oCU.Label(ctblMLGasData, cArgon) = "volpercent"), "0.0000", "0")
''   txtGas(55).Text = Format(sngArgonAvg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cO2) = "%" Or (oCU.Label(ctblMLGasData, cO2) = "volpercent"), "0.0000", "0")
''   txtGas(56).Text = Format(sngO2Avg, sFmt)
'
''   sFmt = IIf(oCU.Label(ctblMLGasData, cN2) = "%" Or (oCU.Label(ctblMLGasData, cN2) = "volpercent"), "0.0000", "0")
''   txtGas(57).Text = Format(sngN2Avg, sFmt)
'   'End Of YFC 20230825 He, H2, Argon, O2, N2
End Sub


'Private Sub txtGas_Click(Index As Integer)
''If Index = 0 Or Index = 1 Then
''   txtGas(Index).SetFocus
''End If
'End Sub

'Private Sub txtGas_GotFocus(Index As Integer)
''   Select Case Index
''      Case 0, 1:
''         txtGas(Index).SelStart = 0
''         txtGas(Index).SelLength = Len(txtGas(Index))
''   End Select
'End Sub

Private Sub txtGas_Validate(index As Integer, Cancel As Boolean)
Dim dblVal As Double
Dim dblNewIntervalTop As Double
Dim dblNewIntervalBottom As Double

   If Not bWriteOK Then
      Exit Sub
   End If
   
   If m_PeakMode Then
      Exit Sub
   End If
   
   If index = 0 Or index = 1 Then
      'Determine if depth changed
      If index = 0 Then bTopDepthChanged = True
      If index = 1 Then bBottomDepthChanged = True
      
      If (bTopDepthChanged Or bBottomDepthChanged) Then
         If bTopDepthChanged Then
            dblNewIntervalTop = val(txtGas(0).Text) ''Format$(dblYMin, "0.00")
            If dblNewIntervalTop <> dblIntervalTop Then
               dblIntervalTop = dblNewIntervalTop
            Else
               bTopDepthChanged = False
            End If
         End If
         If bBottomDepthChanged Then
            dblNewIntervalBottom = val(txtGas(1).Text)  'Format$(dblYMax, "0.00")
            If dblNewIntervalBottom <> dblIntervalBottom Then
               dblIntervalBottom = dblNewIntervalBottom
            Else
               bBottomDepthChanged = False
            End If
         End If
         
'Modify
         If (bTopDepthChanged Or bBottomDepthChanged) Then
            'DoEvents
            ShowViewWindow
            'DoEvents

            GetIntervalGraphData
'            GetIntervalAlkanes
         End If

      End If
   End If
   
   If index = 3 Then
      If bTotalGasChanged Then
         If IsNumeric(txtGas(index).Text) Then
            dblVal = val(txtGas(index).Text)
            
'REMOVE ME
'            If Not bGasInUnits Then
'               dblVal = dblVal * 100
'            End If
'
'            If dblVal < updTotalGas.min Then
'               updTotalGas.min = dblVal
'            End If
'            If dblVal > updTotalGas.Max Then
'               updTotalGas.Max = dblVal
'            End If
'            updTotalGas.Value = dblVal
            
            ShowTotalGasLine dblVal
            PDSIGraph1.Refresh
            
            GetAverageAlkanes
         End If
         'bTotalGasChanged = False
      End If
   End If
   
   If index = 20 Then
      If bMinGasChanged Then
         If IsNumeric(txtGas(index).Text) Then
            dblVal = val(txtGas(index).Text)
            
'REMOVE ME
'            If Not bGasInUnits Then
'               dblVal = dblVal * 100
'            End If
            
'REMOVE ME
'            If dblVal < updMinGas.min Then
'               updMinGas.min = dblVal
'            End If
'            If dblVal > updMinGas.Max Then
'               updMinGas.Max = dblVal
'            End If
'            updMinGas.Value = dblVal
            ShowMinGasLine dblVal
            PDSIGraph1.Refresh
            GetAverageMinAlkanes
         End If
         'bMinGasChanged = False
      End If
   End If
   
   If index = 21 Then
      If bMaxGasChanged Then
         If IsNumeric(txtGas(index).Text) Then
            dblVal = val(txtGas(index).Text)
            
'REMOVE ME
'            If Not bGasInUnits Then
'               dblVal = dblVal * 100
'            End If
'REMOVE ME
'            If dblVal < updMaxGas.min Then
'               updMaxGas.min = dblVal
'            End If
'            If dblVal > updMaxGas.Max Then
'               updMaxGas.Max = dblVal
'            End If
'            updMaxGas.Value = dblVal
            ShowMaxGasLine dblVal
            PDSIGraph1.Refresh
            GetAverageMaxAlkanes
         End If
         'bMaxGasChanged = False
      End If
   End If
   
   If bTopDepthChanged Or bBottomDepthChanged Or bTotalGasChanged Or bMinGasChanged Or bMaxGasChanged Then
      bTopDepthChanged = False
      bBottomDepthChanged = False
      bTotalGasChanged = False
      bMinGasChanged = False
      bMaxGasChanged = False
   End If
   
   UpdateProportions
   
'If Index = 0 Or Index = 1 Then
'   txtGas(Index).Enabled = True
'End If

End Sub


Private Sub txtRange_Validate(index As Integer, Cancel As Boolean)
   If index = 0 Then
      If txtRange(0).DataChanged Then
         If IsNumeric(txtRange(0).Text) Then
            txtRange(0).Text = Format$(txtRange(0).Text, "0.00")
         Else
            txtRange(0).Text = Format$(frmMorning.PreviousLagDepth, "0.00")
            'Cancel = True
            'GoTo exit_sub
         End If
      Else
         GoTo exit_sub
      End If
   ElseIf index = 1 Then
      If txtRange(1).DataChanged Then
         If IsNumeric(txtRange(1).Text) Then
            txtRange(1).Text = Format$(txtRange(1).Text, "0.00")
            'GetMorningReportGraphData False
            'ShowViewWindow
         Else
            txtRange(1).Text = Format$(frmMorning.LagDepth, "0.00")
            'Cancel = True
            'GoTo exit_sub
         End If
      Else
         GoTo exit_sub
      End If
   End If
      
   GetMorningReportGraphData False
   ShowViewWindow
      
exit_sub:
   txtRange(index).DataChanged = False
   Exit Sub
End Sub

'REMOVE ME
'Private Sub updMaxGas_Change()
'Dim dblVal As Double
'Dim oPtA As CSeriesPoint
'Dim oPtB As CSeriesPoint
'
'   If bLoadingData Then
'      Exit Sub
'   End If
'
'   dblVal = updMaxGas.Value
'
'   If Not bGasInUnits Then
'      dblVal = dblVal / 100
'   End If
'
'   If dblVal < dblMinIntervalGas Then
'      If bGasInUnits Then
'         updMaxGas.min = dblVal
'      Else
'         updMaxGas.min = dblVal * 100
'      End If
'   End If
'   If dblVal > dblMaxIntervalGas Then
'      If bGasInUnits Then
'         updMaxGas.Max = dblVal
'      Else
'         updMaxGas.Max = dblVal * 100
'      End If
'   End If
'
'   If bGasInUnits Then
'      txtGas(21).Text = dblVal
'   Else
'      txtGas(21).Text = Format$(dblVal, "0.00")
'   End If
'
'   ShowMaxGasLine dblVal
'   'If Not (oLineMaxGas Is Nothing) Then
'   '   oLineMaxGas.PtA.X = CSng(dblVal)
'   '   oLineMaxGas.PtB.X = CSng(dblVal)
'   'Else
'   '   Set oPtA = New CSeriesPoint
'   '   Set oPtB = New CSeriesPoint
'   '   'dblVal = CDbl(txtGas(20).Text)
'   '   oPtA.X = dblVal
'   '   oPtA.Y = CDbl(txtGas(0).Text)
'   '   oPtB.X = dblVal
'   '   oPtB.Y = CDbl(txtGas(1).Text)
'
'   '   Set oLineMaxGas = PDSIGraph1.Lines.Add("", vbGreen, oPtA, oPtB)
'   '   oLineMaxGas.Size = 2
'
'   '   PDSIGraph1.Refresh
'   'End If
'   PDSIGraph1.Refresh
'
'   GetAverageMaxAlkanes
'
'   ReleaseObject oPtA
'   ReleaseObject oPtB
'End Sub

'REMOVE ME
'Private Sub updMinGas_Change()
'Dim dblVal As Double
'Dim oPtA As CSeriesPoint
'Dim oPtB As CSeriesPoint
'
'   If bLoadingData Then
'      Exit Sub
'   End If
'
'   dblVal = updMinGas.Value 'CDbl(txtGas(3).Text) - 1
'
'   If Not bGasInUnits Then
'      dblVal = dblVal / 100
'   End If
'
'   If dblVal < dblMinIntervalGas Then
'      If bGasInUnits Then
'         updMinGas.min = dblVal
'      Else
'         updMinGas.min = dblVal * 100
'      End If
'   End If
'   If dblVal > dblMaxIntervalGas Then
'      If bGasInUnits Then
'         updMinGas.Max = dblVal
'      Else
'         updMinGas.Max = dblVal * 100
'      End If
'   End If
'
'   If bGasInUnits Then
'      txtGas(20).Text = dblVal
'   Else
'      txtGas(20).Text = Format$(dblVal, "0.00")
'   End If
'
'   ShowMinGasLine dblVal
'   'If Not (oLineMinGas Is Nothing) Then
'   '   oLineMinGas.PtA.X = CSng(dblVal)
'   '   oLineMinGas.PtB.X = CSng(dblVal)
'   '   PDSIGraph1.Refresh
'   'Else
'   '   Set oPtA = New CSeriesPoint
'   '   Set oPtB = New CSeriesPoint
'   '   'dblVal = CDbl(txtGas(20).Text)
'   '   oPtA.X = dblVal
'   '   oPtA.Y = CDbl(txtGas(0).Text)
'   '   oPtB.X = dblVal
'   '   oPtB.Y = CDbl(txtGas(1).Text)
'
'   '   Set oLineMinGas = PDSIGraph1.Lines.Add("", vbBlack, oPtA, oPtB)
'   '   oLineMinGas.Size = 2
'
'   '   PDSIGraph1.Refresh
'   'End If
'   PDSIGraph1.Refresh
'
'   GetAverageMinAlkanes
'
'   ReleaseObject oPtA
'   ReleaseObject oPtB
'End Sub

'REMOVE ME
'Private Sub updTotalGas_Change()
'Dim dblVal As Double
'Dim oPtA As CSeriesPoint
'Dim oPtB As CSeriesPoint
''Exit Sub
'   If bLoadingData Then
'      Exit Sub
'   End If
'   DoEvents
'   dblVal = updTotalGas.Value
'
'   If Not bGasInUnits Then
'      dblVal = dblVal / 100
'   End If
'
'   If dblVal < dblMinIntervalGas Then
'      If bGasInUnits Then
'         updTotalGas.min = dblVal
'      Else
'         updTotalGas.min = dblVal * 100
'      End If
'   End If
'   If dblVal > dblMaxIntervalGas Then
'      If bGasInUnits Then
'         updTotalGas.Max = dblVal
'      Else
'         updTotalGas.Max = dblVal * 100
'      End If
'   End If
'
'   If bGasInUnits Then
'      txtGas(3).Text = dblVal
'   Else
'      txtGas(3).Text = Format$(dblVal, "0.00")
'   End If
'   ShowTotalGasLine dblVal
'   'If Not (oLineTotalGas Is Nothing) Then
'   '   oLineTotalGas.PtA.X = CSng(dblVal)
'   '   oLineTotalGas.PtB.X = CSng(dblVal) ' + 0.0001)
'   '   PDSIGraph1.Refresh
'   'Else
'   '   Set oPtA = New CSeriesPoint
'   '   Set oPtB = New CSeriesPoint
'   '   'dblVal = CDbl(txtGas(20).Text)
'   '   oPtA.X = dblVal
'   '   oPtA.Y = CDbl(txtGas(0).Text)
'   '   oPtB.X = dblVal
'   '   oPtB.Y = CDbl(txtGas(1).Text)
'
'   '   Set oLineTotalGas = PDSIGraph1.Lines.Add("", vbBlue, oPtA, oPtB)
'   '   oLineTotalGas.Size = 2
'
'   '   PDSIGraph1.Refresh
'   'End If
'   PDSIGraph1.Refresh
'
'   GetAverageAlkanes
'   UpdateProportions
'
'   ReleaseObject oPtA
'   ReleaseObject oPtB
'End Sub


Private Sub GetMorningReportGraphData(Optional bFromLoad As Boolean = True)
Dim sTopDepth As Double
Dim sBottomDepth As Double
Dim sTempDepth As Double
Dim rsGasData As ADODB.Recordset
Dim rsGasDataAverage As ADODB.Recordset
Dim sSql As String
Dim sSQLAverage As String
Dim sngGas As Double
Dim sngDepth As Double
Dim sngMinGas As Double
Dim sngAvgGas As Double
Dim sngMaxGas As Double
Dim oPoint As PDSIGraphing.CSeriesPoint

Dim oGasSeries As PDSIGraphing.CSeries
Dim oGasSeriesIn As PDSIGraphing.CSeries

Dim oGasSeriesHe As PDSIGraphing.CSeries
Dim oGasSeriesH2 As PDSIGraphing.CSeries
Dim oGasSeriesArgon As PDSIGraphing.CSeries
Dim oGasSeriesN2 As PDSIGraphing.CSeries
Dim oGasSeriesO2 As PDSIGraphing.CSeries
Dim oGasSeriesCO2 As PDSIGraphing.CSeries
Dim oGasSeriesH2S As PDSIGraphing.CSeries




'Dim oSeriesC1 As PDSIGraphing.CSeries
'Dim oSeriesC2 As PDSIGraphing.CSeries
'Dim oSeriesC3 As PDSIGraphing.CSeries
'Dim oSeriesiC4 As PDSIGraphing.CSeries
'Dim oSeriesnC4 As PDSIGraphing.CSeries
'Dim oSeriesiC5 As PDSIGraphing.CSeries
'Dim oSeriesnC5 As PDSIGraphing.CSeries
Dim sPointId As String
Dim dblDiff As Double
Dim iUnit As Integer
Dim bUnknownTopDepth As Boolean
Dim bUnknownBottomDepth As Boolean

'Exit Sub
   
   On Error GoTo err_handler
    
   'Set up the screen
   Screen.MousePointer = vbHourglass
   
   picNoGas.Enabled = False
   picNoGas.Visible = False

   'sSQL = "SELECT LagDepthMD,TotalGas,C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
   
   'Grab Morning Report Graph data
   '===============================
   
   sSql = getQuery()
   
   'YFC 20160126 Remark Query Dibuatkan Function
'   If optTotalGas.Value = True Then
'      sSql = "SELECT GDAuto,TotalGas,TotalGasIn,LagDepthMD "
'   ElseIf OptHe.Value = True Then
'      sSql = "SELECT GDAuto,He,TotalGas,LagDepthMD "
'   ElseIf OptH2.Value = True Then
'      sSql = "SELECT GDAuto,H2,TotalGas,LagDepthMD "
'   ElseIf OptArgon.Value = True Then
'      sSql = "SELECT GDAuto,Argon,TotalGas,LagDepthMD "
'   ElseIf OptN2.Value = True Then
'      sSql = "SELECT GDAuto,N2,TotalGas,LagDepthMD "
'   ElseIf OptO2.Value = True Then
'      sSql = "SELECT GDAuto,O2,TotalGas,LagDepthMD "
'   ElseIf OptCO2.Value = True Then
'      sSql = "SELECT GDAuto,CO2,TotalGas,LagDepthMD "
'   ElseIf OptH2S.Value = True Then
'      sSql = "SELECT GDAuto,H2S,TotalGas,LagDepthMD "
'   Else
'      'sSQL = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5 "
'      'sSql = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5,CO2,H2S "  'ARS-20120625 CO2 & H2S
'      sSql = "SELECT GDAuto,TotalGas,LagDepthMD,C1,C2,C3,iC4,nC4,iC5,nC5,CO2,H2S,He,H2,Argon,O2,N2 "  'ARS-20120625 CO2 & H2S
'   End If
   'YFC 20160126 Remark Query Dibuatkan Function
   
   sSql = sSql & " FROM tblMLGasData "
   sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
'   If IsNumeric(frmMorning.txtPreviousDepth.Text) Then
'      sTopDepth = Format(frmMorning.txtPreviousDepth.Text, "0.00") 'vDepth, "0.00")
'   End If
   
   bUnknownTopDepth = False
   bUnknownBottomDepth = False
         
   If bFromLoad Then
      sTopDepth = frmMorning.PreviousLagDepth
      txtRange(0).Text = Format(frmMorning.PreviousLagDepth, "0.00")
      If sTopDepth <= 0 Then
         bUnknownTopDepth = True
      End If
   Else
      sTopDepth = CDbl(txtRange(0).Text)
   End If
   sTopDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", sTopDepth)
'   If Not b6AM Then
'      If IsNumeric(frmMorning.txtMorning(0).Text) Then
'         sBottomDepth = Format(frmMorning.txtMorning(0).Text, "0.00")  'vDepth, "0.00")
'      Else
'         sBottomDepth = 0
'      End If
'   Else
'      If IsNumeric(frmMorning.txtMorning(1).Text) Then
'         sBottomDepth = Format(frmMorning.txtMorning(1).Text, "0.00")   'vDepth, "0.00")
'      Else
'         sBottomDepth = 0
'      End If
'   End If
   
   If bFromLoad Then
      sBottomDepth = frmMorning.LagDepth
      txtRange(1).Text = Format(frmMorning.LagDepth, "0.00")
      If sBottomDepth <= 0 Then
         bUnknownBottomDepth = True
      End If
   Else
      sBottomDepth = CDbl(txtRange(1).Text)
   End If
   sBottomDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", sBottomDepth)
   If Not (bUnknownTopDepth Or bUnknownBottomDepth) Then
   
      'Check range
      If sTopDepth > sBottomDepth Then
         'Swap
         sTempDepth = sTopDepth
         sTopDepth = sBottomDepth
         sBottomDepth = sTempDepth
      End If
      sSql = sSql & " AND (LagDepthMD >= " & sTopDepth - 0.01 & " AND LagDepthMD <= " & sBottomDepth + 0.01 & ")"
      
   ElseIf Not bUnknownTopDepth Then
      sSql = sSql & " AND (LagDepthMD >= " & sTopDepth - 0.01 & ")"
   ElseIf Not bUnknownBottomDepth Then
      sSql = sSql & " AND (LagDepthMD <= " & sBottomDepth + 0.01 & ")"
   End If
   sSql = sSql & "ORDER BY LagDepthMD "
   
   ReleaseObject rsGasData
   Set rsGasData = New ADODB.Recordset
   rsGasData.CursorLocation = adUseClient
   RWEB_Open
   rsGasData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
   Set rsGasData.ActiveConnection = Nothing
   RWEB_Close
   
      
   With graMorningGas
      .InitGraph
      
      If bWriteOK Then
         .SelectZoomTool
      End If
      
      '.NoRightMargin = True
      .EnableTrackScanning = getFlagForEnableTrackScanning()
       
       'YFC 20260126 Remark, dibuatkan function
'      If optTotalGas.Value = True Then
'         .EnableTrackScanning = (optTotalGas.Value = True) 'True
'      ElseIf OptHe.Value = True Then
'         .EnableTrackScanning = (OptHe.Value = True) 'True
'      ElseIf OptH2.Value = True Then
'         .EnableTrackScanning = (OptH2.Value = True) 'True
'      ElseIf OptArgon.Value = True Then
'         .EnableTrackScanning = (OptArgon.Value = True) 'True
'      ElseIf OptN2.Value = True Then
'         .EnableTrackScanning = (OptN2.Value = True) 'True
'      ElseIf OptO2.Value = True Then
'         .EnableTrackScanning = (OptO2.Value = True) 'True
'      ElseIf OptCO2.Value = True Then
'         .EnableTrackScanning = (OptCO2.Value = True) 'True
'      ElseIf OptH2S.Value = True Then
'         .EnableTrackScanning = (OptH2S.Value = True) 'True
'      End If
      'YFC 20260126 Remark, dibuatkan function
      
      '.EnableTrackScanning = (optTotalGas.Value = True) 'True
      .EnableTracking = True
      
      If optTotalGas.Value = True Then
         Call settingSeries(graMorningGas, oGasSeries, "Gas", vbRed)
'         Set oGasSeries = .Series.Add("Gas", "")
'         oGasSeries.SeriesShape = stLine
'         oGasSeries.SeriesShapeSize = 1
'         oGasSeries.SeriesShapeColor = vbRed
         
         If chkTotalGasIn.Value = 1 Then
            Call settingSeries(graMorningGas, oGasSeriesIn, "GasIn", vbBlue)
'            Set oGasSeriesIn = .Series.Add("GasIn", "")
'            oGasSeriesIn.SeriesShape = stLine
'            oGasSeriesIn.SeriesShapeSize = 1
'            oGasSeriesIn.SeriesShapeColor = vbBlue
         End If
      ElseIf OptHe.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesHe, "He", vbBlue)
'         Set oGasSeriesHe = .Series.Add("He", "")
'         oGasSeriesHe.SeriesShape = stLine
'         oGasSeriesHe.SeriesShapeSize = 1
'         oGasSeriesHe.SeriesShapeColor = vbBlue
            
      ElseIf OptH2.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesH2, "H2", vbBlue)
'         Set oGasSeriesH2 = .Series.Add("H2", "")
'         oGasSeriesH2.SeriesShape = stLine
'         oGasSeriesH2.SeriesShapeSize = 1
'         oGasSeriesH2.SeriesShapeColor = vbBlue
      
      ElseIf OptArgon.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesArgon, "Argon", vbBlue)
'         Set oGasSeriesArgon = .Series.Add("Argon", "")
'         oGasSeriesArgon.SeriesShape = stLine
'         oGasSeriesArgon.SeriesShapeSize = 1
'         oGasSeriesArgon.SeriesShapeColor = vbBlue
      
      ElseIf OptN2.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesN2, "N2", vbBlue)
'         Set oGasSeriesN2 = .Series.Add("N2", "")
'         oGasSeriesN2.SeriesShape = stLine
'         oGasSeriesN2.SeriesShapeSize = 1
'         oGasSeriesN2.SeriesShapeColor = vbBlue
         
      ElseIf OptO2.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesO2, "O2", vbBlue)
'         Set oGasSeriesO2 = .Series.Add("O2", "")
'         oGasSeriesO2.SeriesShape = stLine
'         oGasSeriesO2.SeriesShapeSize = 1
'         oGasSeriesO2.SeriesShapeColor = vbBlue
         
      ElseIf OptCO2.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesCO2, "CO2", vbBlue)
'         Set oGasSeriesCO2 = .Series.Add("CO2", "")
'         oGasSeriesCO2.SeriesShape = stLine
'         oGasSeriesCO2.SeriesShapeSize = 1
'         oGasSeriesCO2.SeriesShapeColor = vbBlue
         
      ElseIf OptH2S.Value = True Then
         Call settingSeries(graMorningGas, oGasSeriesH2S, "H2S", vbBlue)
'         Set oGasSeriesH2S = .Series.Add("H2S", "")
'         oGasSeriesH2S.SeriesShape = stLine
'         oGasSeriesH2S.SeriesShapeSize = 1
'         oGasSeriesH2S.SeriesShapeColor = vbBlue
      Else
         
'         Set oSeriesC1 = .Series.Add("C1", "")
'         With oSeriesC1
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
'
'         Set oSeriesC2 = .Series.Add("C2", "")
'         With oSeriesC2
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
'
'         Set oSeriesC3 = .Series.Add("C3", "")
'         With oSeriesC3
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
'
'         Set oSeriesiC4 = .Series.Add("iC4", "")
'         With oSeriesiC4
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
'
'         Set oSeriesnC4 = .Series.Add("nC4", "")
'         With oSeriesnC4
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
'
'         Set oSeriesiC5 = .Series.Add("iC5", "")
'         With oSeriesiC5
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
'
'         Set oSeriesnC5 = .Series.Add("nC5", "")
'         With oSeriesnC5
'            .SeriesShape = stLine
'            .SeriesShapeSize = 1
'            .SeriesShapeColor = vbRed
'         End With
      End If
      
      
      
     ' Call showPanelGraph(graMorningGas)
      
      If optTotalGas.Value = True Then
         .ChartLabel.Caption = "Morning Report Gas"
         '.XAxisLabel.Caption = "Total Gas (" & oCU.Label(ctblMLGasData, "C1") & ")"
         .XAxisLabel.Caption = cTotalGas '& " (" & oCU.Label(ctblMLGasData, "TotalGasIn") & ")"
         .XAxis.LogScale = False

      ElseIf OptHe.Value = True Then
         .ChartLabel.Caption = "Morning Report He"
         .XAxisLabel.Caption = cHe '& " (" & oCU.Label(ctblMLGasData, cHe) & ")"
         .XAxis.LogScale = False

      ElseIf OptH2.Value = True Then
         .ChartLabel.Caption = "Morning Report H2"
         .XAxisLabel.Caption = cH2 '& " (" & oCU.Label(ctblMLGasData, cH2) & ")"
         .XAxis.LogScale = False

      ElseIf OptArgon.Value = True Then
         .ChartLabel.Caption = "Morning Report Argon"
         .XAxisLabel.Caption = cArgon '& " (" & oCU.Label(ctblMLGasData, cArgon) & ")"
         .XAxis.LogScale = False

      ElseIf OptN2.Value = True Then
         .ChartLabel.Caption = "Morning Report N2"
         .XAxisLabel.Caption = cN2 '& " (" & oCU.Label(ctblMLGasData, cN2) & ")"
         .XAxis.LogScale = False

      ElseIf OptO2.Value = True Then
         .ChartLabel.Caption = "Morning Report O2"
         .XAxisLabel.Caption = cO2 '& " (" & oCU.Label(ctblMLGasData, cO2) & ")"
         .XAxis.LogScale = False

      ElseIf OptCO2.Value = True Then
         .ChartLabel.Caption = "Morning Report CO2"
         .XAxisLabel.Caption = cCO2 '& " (" & oCU.Label(ctblMLGasData, cCO2) & ")"
         .XAxis.LogScale = False

      ElseIf OptH2S.Value = True Then
         .ChartLabel.Caption = "Morning Report H2S"
         .XAxisLabel.Caption = cH2S '& " (" & oCU.Label(ctblMLGasData, cH2S) & ")"
         .XAxis.LogScale = False
      Else
         .ChartLabel.Caption = "Morning Report Alkanes"
         .XAxisLabel.Caption = "Alkanes" '(" & oCU.Label(ctblMLGasData, "C1") & ")"
         .XAxis.LogScale = False 'True
      End If
      
      .YAxisLabel.Caption = "Depth (" & oCU.Label(ctblMLGasData, "LagDepthMD") & " MDRT)"
'      .YAxis.ShowMinorGridlines = True
'      .YAxis.MinorAxisColor = .YAxis.AxisColor
      
      sngGas = 0
      
      If rsGasData.EOF Then
         picNoGas.Enabled = True
         picNoGas.Visible = True
         
         graMorningGas.Visible = False
         PDSIGraph1.Visible = False
      Else
         graMorningGas.Visible = True
         PDSIGraph1.Visible = True
         
         picNoGas.Enabled = False
         picNoGas.Visible = False
      End If
      
      Do While Not rsGasData.EOF
         sngDepth = oCU.getX(ctblMLGasData, "LagDepthMD", rsGasData.Fields("LagDepthMD").Value)
         sPointId = rsGasData.Fields("GDAuto").Value
         'sngDepth = oCU.getX(ctblMLGasData, "LagDepthMD", rsGasData.Fields("LagDepthMD").Value)
         'sPointId = rsGasData.Fields("GDAuto").Value
         
         If optTotalGas.Value = True Then
            If Not IsNull(rsGasData.Fields(cTotalGasField).Value) Then
               sngGas = rsGasData.Fields(cTotalGasField).Value '
               If sngGas <> 0 Then
                  oGasSeries.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
            
            If chkTotalGasIn.Value = 1 Then
               If Not IsNull(rsGasData.Fields("TotalGasIn").Value) Then
                  sngGas = rsGasData.Fields("TotalGasIn").Value '
                  If sngGas <> 0 Then
                     oGasSeriesIn.SeriesPoints.Add sngGas, sngDepth, sPointId
                  End If
               End If
            End If
         ElseIf OptHe.Value = True Then
            If Not IsNull(rsGasData.Fields(cHe).Value) Then
               sngGas = rsGasData.Fields(cHe).Value '
               If sngGas <> 0 Then
                  oGasSeriesHe.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
         ElseIf OptH2.Value = True Then
            If Not IsNull(rsGasData.Fields(cH2).Value) Then
               sngGas = rsGasData.Fields(cH2).Value '
               If sngGas <> 0 Then
                  oGasSeriesH2.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
         ElseIf OptArgon.Value = True Then
            If Not IsNull(rsGasData.Fields(cArgon).Value) Then
               sngGas = rsGasData.Fields(cArgon).Value '
               If sngGas <> 0 Then
                  oGasSeriesArgon.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
         ElseIf OptN2.Value = True Then
            If Not IsNull(rsGasData.Fields(cN2).Value) Then
               sngGas = rsGasData.Fields(cN2).Value '
               If sngGas <> 0 Then
                  oGasSeriesN2.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
         ElseIf OptO2.Value = True Then
            If Not IsNull(rsGasData.Fields(cO2).Value) Then
               sngGas = rsGasData.Fields(cO2).Value '
               If sngGas <> 0 Then
                  oGasSeriesO2.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
            
         ElseIf OptCO2.Value = True Then
            If Not IsNull(rsGasData.Fields(cCO2).Value) Then
               sngGas = rsGasData.Fields(cCO2).Value '
               If sngGas <> 0 Then
                  oGasSeriesCO2.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
            
         ElseIf OptH2S.Value = True Then
            If Not IsNull(rsGasData.Fields(cH2S).Value) Then
               sngGas = rsGasData.Fields(cH2S).Value '
               If sngGas <> 0 Then
                  oGasSeriesH2S.SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            End If
         Else
'            If Not IsNull(rsGasData.Fields("C1").Value) Then
'               sngGas = rsGasData.Fields("C1").Value
'               If sngGas <> 0 Then
'                  oSeriesC1.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
'
'            If Not IsNull(rsGasData.Fields("C2").Value) Then
'               sngGas = rsGasData.Fields("C2").Value '
'               If sngGas <> 0 Then
'                  oSeriesC2.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
'
'            If Not IsNull(rsGasData.Fields("C3").Value) Then
'               sngGas = rsGasData.Fields("C3").Value '
'               If sngGas <> 0 Then
'                  oSeriesC3.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
'
'            If Not IsNull(rsGasData.Fields("iC4").Value) Then
'               sngGas = rsGasData.Fields("iC4").Value '
'               If sngGas <> 0 Then
'                  oSeriesiC4.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
'
'            If Not IsNull(rsGasData.Fields("nC4").Value) Then
'               sngGas = rsGasData.Fields("nC4").Value '
'               If sngGas <> 0 Then
'                  oSeriesnC4.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
'
'            If Not IsNull(rsGasData.Fields("iC5").Value) Then
'               sngGas = rsGasData.Fields("iC5").Value '
'               If sngGas <> 0 Then
'                  oSeriesiC5.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
'
'            If Not IsNull(rsGasData.Fields("nC5").Value) Then
'               sngGas = rsGasData.Fields("nC5").Value '
'               If sngGas <> 0 Then
'                  oSeriesnC5.SeriesPoints.Add sngGas, sngDepth
'               End If
'            End If
         
         End If

         rsGasData.MoveNext
      Loop
      
      If bUnknownTopDepth Then
         If optTotalGas.Value = True Then
            If oGasSeries.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeries.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptHe.Value = True Then
            If oGasSeriesHe.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesHe.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptH2.Value = True Then
            If oGasSeriesH2.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesH2.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptArgon.Value = True Then
            If oGasSeriesArgon.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesArgon.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptN2.Value = True Then
            If oGasSeriesN2.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesN2.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptO2.Value = True Then
             If oGasSeriesO2.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesO2.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptCO2.Value = True Then
             If oGasSeriesCO2.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesCO2.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         ElseIf OptH2S.Value = True Then
             If oGasSeriesH2S.SeriesPoints.Count > 0 Then
               sTopDepth = CLng(oGasSeriesH2S.SeriesPoints(1).Y - 0.5)
               txtRange(0).Text = Format(sTopDepth, "0.00")
            End If
         End If
                  
'         If oGasSeries.SeriesPoints.Count > 0 Then
'            sTopDepth = CLng(oGasSeries.SeriesPoints(1).Y - 0.5)
'            txtRange(0).Text = Format(sTopDepth, "0.00")
'         End If
      Else
         sTopDepth = oCU.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
      End If
      
      If bUnknownBottomDepth Then
         If optTotalGas.Value = True Then
            If oGasSeries.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeries.SeriesPoints(oGasSeries.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptHe.Value = True Then
            If oGasSeriesHe.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesHe.SeriesPoints(oGasSeriesHe.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptH2.Value = True Then
            If oGasSeriesH2.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesH2.SeriesPoints(oGasSeriesH2.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptArgon.Value = True Then
            If oGasSeriesArgon.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesArgon.SeriesPoints(oGasSeriesArgon.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptN2.Value = True Then
            If oGasSeriesN2.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesN2.SeriesPoints(oGasSeriesN2.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptO2.Value = True Then
             If oGasSeriesO2.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesO2.SeriesPoints(oGasSeriesO2.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptCO2.Value = True Then
             If oGasSeriesCO2.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesCO2.SeriesPoints(oGasSeriesCO2.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
         ElseIf OptH2S.Value = True Then
             If oGasSeriesH2S.SeriesPoints.Count > 0 Then
               sBottomDepth = CLng(oGasSeriesH2S.SeriesPoints(oGasSeriesH2S.SeriesPoints.Count).Y + 0.5)
               txtRange(1).Text = Format(sBottomDepth, "0.00")
            End If
            
         End If
'         If oGasSeries.SeriesPoints.Count > 0 Then
'            sBottomDepth = CLng(oGasSeries.SeriesPoints(oGasSeries.SeriesPoints.Count).Y + 0.5)
'            txtRange(1).Text = Format(sBottomDepth, "0.00")
'         End If
      Else
         sBottomDepth = oCU.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
      End If
      
      
      If optTotalGas.Value = True Then
         If Not (oGasSeries Is Nothing) Then
            For Each oPoint In oGasSeries.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "TotalGas", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
         
         If chkTotalGasIn.Value = 1 Then
            If Not (oGasSeriesIn Is Nothing) Then
               For Each oPoint In oGasSeriesIn.SeriesPoints
                  oPoint.X = oCU.getX(ctblMLGasData, "TotalGasIn", oPoint.X)
                  If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
                  If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
               Next
            End If
         End If
      ElseIf OptHe.Value = True Then
         If Not (oGasSeriesHe Is Nothing) Then
            For Each oPoint In oGasSeriesHe.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "He", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
      ElseIf OptH2.Value = True Then
         If Not (oGasSeriesH2 Is Nothing) Then
            For Each oPoint In oGasSeriesH2.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "H2", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
      ElseIf OptArgon.Value = True Then
         If Not (oGasSeriesArgon Is Nothing) Then
            For Each oPoint In oGasSeriesArgon.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "Argon", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
      ElseIf OptN2.Value = True Then
         If Not (oGasSeriesN2 Is Nothing) Then
            For Each oPoint In oGasSeriesN2.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "N2", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
      ElseIf OptO2.Value = True Then
          If Not (oGasSeriesO2 Is Nothing) Then
            For Each oPoint In oGasSeriesO2.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "O2", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
      ElseIf OptCO2.Value = True Then
          If Not (oGasSeriesCO2 Is Nothing) Then
            For Each oPoint In oGasSeriesCO2.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "CO2", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
      ElseIf OptH2S.Value = True Then
          If Not (oGasSeriesH2S Is Nothing) Then
            For Each oPoint In oGasSeriesH2S.SeriesPoints
               oPoint.X = oCU.getX(ctblMLGasData, "H2S", oPoint.X)
               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
            Next
         End If
         
      End If
      
'      If Not (oGasSeries Is Nothing) Then
'         For Each oPoint In oGasSeries.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "TotalGas", oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If chkTotalGasIn.Value = 1 Then
'         If Not (oGasSeriesIn Is Nothing) Then
'            For Each oPoint In oGasSeriesIn.SeriesPoints
'               oPoint.X = oCU.getX(ctblMLGasData, "TotalGasIn", oPoint.X)
'               If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'               If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'            Next
'         End If
'      End If
      
      
      
'      If Not (oSeriesC1 Is Nothing) Then
'         For Each oPoint In oSeriesC1.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "C1", oPoint.X)
''            oPoint.X = Log(oPoint.X) / Log(10#)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If Not (oSeriesC2 Is Nothing) Then
'         For Each oPoint In oSeriesC2.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "C2", oPoint.X)
''            oPoint.X = Log(oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If Not (oSeriesC3 Is Nothing) Then
'         For Each oPoint In oSeriesC3.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "C3", oPoint.X)
''            oPoint.X = Log(oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If Not (oSeriesiC4 Is Nothing) Then
'         For Each oPoint In oSeriesiC4.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "iC4", oPoint.X)
''            oPoint.X = Log(oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If Not (oSeriesnC4 Is Nothing) Then
'         For Each oPoint In oSeriesnC4.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "nC4", oPoint.X)
''            oPoint.X = Log(oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If Not (oSeriesiC5 Is Nothing) Then
'         For Each oPoint In oSeriesiC5.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "iC5", oPoint.X)
''            oPoint.X = Log(oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
'
'      If Not (oSeriesnC5 Is Nothing) Then
'         For Each oPoint In oSeriesnC5.SeriesPoints
'            oPoint.X = oCU.getX(ctblMLGasData, "nC5", oPoint.X)
''            oPoint.X = Log(oPoint.X)
'            If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
'            If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
'         Next
'      End If
      
      If bGasInUnits Then
         If sngMinGas < 5 Then
            .XAxis.min = 0
         Else
            .XAxis.min = sngMinGas - 5
         End If
         .XAxis.Max = sngMaxGas + 10
      Else
         .XAxis.min = Int(sngMinGas)
         If sngMaxGas = 0 Then
            .XAxis.Max = 1
         Else
            .XAxis.Max = sngMaxGas + 0.05
         End If
      End If
      
      .XAxis.AxisColor = &H808080
      .XAxis.ShowMinorGridlines = False
      .XAxis.unit = (sngMaxGas - sngMinGas) / 5
      If Not bGasInUnits Then
         .XAxis.unit = CLng(.XAxis.unit)
      End If
      
      If .XAxis.unit < 1 Then
         .XAxis.unit = 1
      End If
      If .XAxis.unit = 0 Then
         .XAxis.unit = 10
      End If
      
'      If IsNumeric(frmMorning.txtPreviousDepth.Text) Then
'         .YAxis.min = Format$(frmMorning.txtPreviousDepth.Text, "0.00")
'      End If

      'If bFromLoad Then
      '   .YAxis.min = Format(frmMorning.PreviousLagDepth, "0.00")
      'Else
         '.YAxis.min = Format(txtRange(0).Text, "0.00")
         .YAxis.min = Format(sTopDepth, "0.00")
      'End If
      
'      If Not b6AM Then
'         If IsNumeric(frmMorning.txtMorning(0).Text) Then
'            .YAxis.Max = Format(frmMorning.txtMorning(0).Text, "0.00")
'         Else
'            .YAxis.Max = .YAxis.min + 100
'         End If
'      Else
'         If IsNumeric(frmMorning.txtMorning(1).Text) Then
'            .YAxis.Max = Format(frmMorning.txtMorning(1).Text, "0.00")
'         Else
'            .YAxis.Max = .YAxis.min + 100
'         End If
'      End If
      
      'If bFromLoad Then
      '   .YAxis.Max = Format(frmMorning.LagDepth, "0.00")
      'Else
         '.YAxis.Max = Format(txtRange(1).Text, "0.00")
         .YAxis.Max = Format(sBottomDepth, "0.00")
      'End If
      
      If .YAxis.min = .YAxis.Max Then
         .YAxis.min = .YAxis.min - 50
         .YAxis.Max = .YAxis.Max + 50
      End If
      
      .YAxis.Reverse = True
      .YAxis.AxisColor = &H808080 'vbBlue
      
      .YAxis.MinorAxisColor = .YAxis.AxisColor
      .YAxis.ShowMinorGridlines = True
      '.YAxis.Unit = (sBottomDepth - sTopDepth) / 5
      
      dblDiff = .YAxis.Max - .YAxis.min
      
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .YAxis.unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .YAxis.unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .YAxis.unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .YAxis.unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .YAxis.unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .YAxis.unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .YAxis.unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .YAxis.unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .YAxis.unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .YAxis.unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .YAxis.unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .YAxis.unit = 50000
      End If

'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 10
'      If iUnit >= 100 Then
'         iUnit = (.Max - .min) \ 200
'      'ElseIf iUnit >= 100 Then
'      '   iUnit = (.Max - .min) \ 200
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      'ElseIf iUnit >= 20 Then
'      '   iUnit = (.Max - .min) \ 20
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .YAxis.unit = (.YAxis.Max - .YAxis.min) \ iUnit   '200
      End If
      
      .YAxis.MinorUnit = .YAxis.unit / 5
      
      '.YAxis.Unit = (frmMorning.LagDepth - frmMorning.PreviousLagDepth) / 5

      'If .YAxis.Unit <= 0 Then
      '   .YAxis.Unit = 10
      'End If

      .Refresh
   End With
   
exit_sub:
   ReleaseObject oGasSeries
   ReleaseObject oGasSeriesHe
   ReleaseObject oGasSeriesH2
   ReleaseObject oGasSeriesArgon
   ReleaseObject oGasSeriesN2
   ReleaseObject oGasSeriesO2
   
'   ReleaseObject oSeriesC1
'   ReleaseObject oSeriesC2
'   ReleaseObject oSeriesC3
'   ReleaseObject oSeriesiC4
'   ReleaseObject oSeriesnC4
'   ReleaseObject oSeriesiC5
'   ReleaseObject oSeriesnC5
   
   ReleaseObject oPoint
   ReleaseObject rsGasData
   ShowStatus "Ready"
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetMorningReportGraphData"
   Resume exit_sub
   Resume
End Sub


Private Sub InitialiseIntervalGraph()
   With PDSIGraph1
      .InitGraph
      
      .EnableAddPeakMenu = m_PeakMode
   
      .ChartLabel.Caption = "Interval Gas"
      .YAxisLabel.Caption = "Depth (" & oCU.Label(ctblMLGasData, "LagDepthMD") & " MDRT)"
      
      If optTotalGas.Value = True Then
         .XAxisLabel.Caption = cTotalGas & " (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
      ElseIf OptHe.Value = True Then
         .XAxisLabel.Caption = cHe & " (" & oCU.Label(ctblMLGasData, cHe) & ")"
      ElseIf OptH2.Value = True Then
         .XAxisLabel.Caption = cH2 & " (" & oCU.Label(ctblMLGasData, cH2) & ")"
      ElseIf OptArgon.Value = True Then
         .XAxisLabel.Caption = cArgon & " (" & oCU.Label(ctblMLGasData, cArgon) & ")"
      ElseIf OptN2.Value = True Then
         .XAxisLabel.Caption = cN2 & " (" & oCU.Label(ctblMLGasData, cN2) & ")"
      ElseIf OptO2.Value = True Then
         .XAxisLabel.Caption = cO2 & " (" & oCU.Label(ctblMLGasData, cO2) & ")"
      ElseIf OptCO2.Value = True Then
         .XAxisLabel.Caption = cCO2 & " (" & oCU.Label(ctblMLGasData, cCO2) & ")"
      ElseIf OptH2S.Value = True Then
         .XAxisLabel.Caption = cH2S & " (" & oCU.Label(ctblMLGasData, cH2S) & ")"
      End If
      '.XAxisLabel.Caption = "Total Gas (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
      
      .XAxis.min = graMorningGas.XAxis.min
      .XAxis.Max = graMorningGas.XAxis.Max
      .YAxis.min = graMorningGas.YAxis.min
      .YAxis.Max = graMorningGas.YAxis.Max
      
      .XAxis.AxisColor = &H808080
      .XAxis.ShowMinorGridlines = False
      .XAxis.unit = graMorningGas.XAxis.unit
      
      .YAxis.Reverse = True
      .YAxis.AxisColor = &H808080 'vbBlue
      .YAxis.unit = graMorningGas.YAxis.unit
   
      ReleaseObject oLineTotalGas
      ReleaseObject oLineMinGas
      ReleaseObject oLineMaxGas
      
      .EnableTracking = True
      
      .Series.Add "Gas", "Trend"
      .Series(1).SeriesShape = stTube 'Line
      .Series(1).SeriesShapeSize = 1
      .Series(1).SeriesShapeColor = vbRed
      
   End With
   
End Sub


Private Sub GetIntervalGraphData()
Dim sTopDepth As Double
Dim sBottomDepth As Double
Dim rsGasData As ADODB.Recordset
Dim rsGasDataAverage As ADODB.Recordset
Dim sSql As String
Dim sSQLAverage As String
Dim sngGas As Double
Dim sngDepth As Double
Dim sngMinGas As Double
Dim sngAvgGas As Double
Dim sngMaxGas As Double
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim sPointId As String

'Exit Sub
   
Dim lOldMousePointer As Long

   On Error GoTo err_handler
    
   lOldMousePointer = Screen.MousePointer
   Screen.MousePointer = vbHourglass
'   DoEvents
   
  
   bLoadingData = True
   
'   With PDSIGraph1
'      .InitGraph
'
'      '.NoRightMargin = True
'
'      'PDSIGraph1.EnableTrackScanning = True
'      .EnableTracking = True 'False 'True
'      '.EnableTrackScanning = False
'
'      .EnableAddPeakMenu = m_PeakMode
'
'      .Series.Add "Gas", "Trend"
'      .Series(1).SeriesShape = stTube 'Line
'      .Series(1).SeriesShapeSize = 1
'      .Series(1).SeriesShapeColor = vbRed
'
'      .ChartLabel.Caption = "Interval Gas"
'      .YAxisLabel.Caption = "Depth (" & oCU.Label(ctblMLGasData, "LagDepthMD") & " MDRT)"
'      .XAxisLabel.Caption = "Total Gas (" & oCU.Label(ctblMLGasData, cTotalGasField) & ")"
'
'
'      ReleaseObject oLineTotalGas
'      ReleaseObject oLineMinGas
'      ReleaseObject oLineMaxGas
'   End With
   
   InitialiseIntervalGraph
   
   sngMinGas = 0
   sngMaxGas = 0
   
   
   If optTotalGas.Value = True Then
      sSql = "SELECT GDAuto,TotalGas,LagDepthMD "
   ElseIf OptHe.Value = True Then
      sSql = "SELECT GDAuto,He,LagDepthMD "
   ElseIf OptH2.Value = True Then
      sSql = "SELECT GDAuto,H2,LagDepthMD "
   ElseIf OptArgon.Value = True Then
      sSql = "SELECT GDAuto,Argon,LagDepthMD "
   ElseIf OptN2.Value = True Then
       sSql = "SELECT GDAuto,N2,LagDepthMD "
   ElseIf OptO2.Value = True Then
       sSql = "SELECT GDAuto,O2,LagDepthMD "
   ElseIf OptCO2.Value = True Then
       sSql = "SELECT GDAuto,CO2,LagDepthMD "
   ElseIf OptH2S.Value = True Then
       sSql = "SELECT GDAuto,H2S,LagDepthMD "
   End If
   'sSql = "SELECT GDAuto,TotalGas,LagDepthMD "
   sSql = sSql & " FROM tblMLGasData "
   sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
   'szSQL = szSQL & " AND TotalGas>=0"
   'sTopDepth = Format(frmGasAE.txtGas(0).Text, "0.00") 'vDepth, "0.00")
   sTopDepth = Format(dblIntervalTop, "0.00")  'vDepth, "0.00")
   sTopDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", Format(dblIntervalTop, "0.00"))
   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
   sBottomDepth = Format(dblIntervalBottom, "0.00")  'vDepth, "0.00")
   sBottomDepth = oCU.storeY(ctblMLGasData, "LagDepthMD", Format(dblIntervalBottom, "0.00"))
   
   sSql = sSql & " AND (LagDepthMD >= " & sTopDepth - 0.01 & " AND LagDepthMD <= " & sBottomDepth + 0.01 & ")"
   sSql = sSql & " AND TotalGas IS NOT NULL "
   sSql = sSql & "ORDER BY LagDepthMD "
   
   ReleaseObject rsGasData
   Set rsGasData = New ADODB.Recordset
   rsGasData.CursorLocation = adUseClient
   RWEB_Open
   rsGasData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
   Set rsGasData.ActiveConnection = Nothing
   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
   RWEB_Close
    
   On Error GoTo err_handler
   If rsGasData.State = adStateOpen Then
      If rsGasData.RecordCount = 0 Then
         'MsgBox "No records between " & frmGasAE.txtGas(0).Text _
         '   & " and " & frmGasAE.txtGas(1).Text, vbInformation + vbOK, "No Data"
         GoTo exit_sub
      End If
      
      sngGas = 0
      If Not IsNull(rsGasData.Fields(0).Value) Then
         If optTotalGas.Value = True Then
            If Not IsNull(rsGasData.Fields(cTotalGasField).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "TotalGas", rsGasData.Fields(cTotalGasField).Value)
            End If
         ElseIf OptHe.Value = True Then
            If Not IsNull(rsGasData.Fields(cHe).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "He", rsGasData.Fields(cHe).Value)
            End If
            
         ElseIf OptH2.Value = True Then
            If Not IsNull(rsGasData.Fields(cH2).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "H2", rsGasData.Fields(cH2).Value)
            End If
            
         ElseIf OptArgon.Value = True Then
            If Not IsNull(rsGasData.Fields(cArgon).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "Argon", rsGasData.Fields(cArgon).Value)
            End If
            
         ElseIf OptN2.Value = True Then
            If Not IsNull(rsGasData.Fields(cN2).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "N2", rsGasData.Fields(cN2).Value)
            End If
            
         ElseIf OptO2.Value = True Then
            If Not IsNull(rsGasData.Fields(cO2).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "O2", rsGasData.Fields(cO2).Value)
            End If
             
         ElseIf OptCO2.Value = True Then
            If Not IsNull(rsGasData.Fields(cCO2).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "CO2", rsGasData.Fields(cCO2).Value)
            End If
             
         ElseIf OptH2S.Value = True Then
            If Not IsNull(rsGasData.Fields(cH2S).Value) Then
               sngGas = oCU.getX(ctblMLGasData, "H2S", rsGasData.Fields(cH2S).Value)
            End If
             
         End If
'         sngGas = oCU.getX(ctblMLGasData, "TotalGas", rsGasData.Fields(cTotalGasField).Value)
      End If
      sngMinGas = sngGas
      sngMaxGas = sngGas
      Do While Not rsGasData.EOF
         If Not IsNull(rsGasData.Fields(0).Value) Then
            sPointId = rsGasData.Fields("GDAuto").Value
            sngDepth = oCU.getX(ctblMLGasData, "LagDepthMD", rsGasData.Fields("LagDepthMD").Value)
            'If sngDepth > 4050 Then
            '   Stop
            'End If
            
            If optTotalGas.Value = True Then
               If Not IsNull(rsGasData.Fields(cTotalGasField).Value) Then
                  sngGas = rsGasData.Fields(cTotalGasField).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptHe.Value = True Then
               If Not IsNull(rsGasData.Fields(cHe).Value) Then
                  sngGas = rsGasData.Fields(cHe).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptH2.Value = True Then
               If Not IsNull(rsGasData.Fields(cH2).Value) Then
                  sngGas = rsGasData.Fields(cH2).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptArgon.Value = True Then
               If Not IsNull(rsGasData.Fields(cArgon).Value) Then
                  sngGas = rsGasData.Fields(cArgon).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptN2.Value = True Then
               If Not IsNull(rsGasData.Fields(cN2).Value) Then
                  sngGas = rsGasData.Fields(cN2).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptO2.Value = True Then
               If Not IsNull(rsGasData.Fields(cO2).Value) Then
                  sngGas = rsGasData.Fields(cO2).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptCO2.Value = True Then
               If Not IsNull(rsGasData.Fields(cCO2).Value) Then
                  sngGas = rsGasData.Fields(cCO2).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
            ElseIf OptH2S.Value = True Then
               If Not IsNull(rsGasData.Fields(cH2S).Value) Then
                  sngGas = rsGasData.Fields(cH2S).Value '
                  PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
               End If
               
            End If
            
'            If Not IsNull(rsGasData.Fields(cTotalGasField).Value) Then
'                sngGas = rsGasData.Fields(cTotalGasField).Value '
'               'Debug.Print sngGas
'               PDSIGraph1.Series(1).SeriesPoints.Add sngGas, sngDepth, sPointId
'            End If
         End If
         rsGasData.MoveNext
      Loop
      
      
      For Each oPoint In PDSIGraph1.Series(1).SeriesPoints
         If optTotalGas.Value = True Then
            oPoint.X = oCU.getX(ctblMLGasData, "TotalGas", oPoint.X)
         ElseIf OptHe.Value = True Then
            oPoint.X = oCU.getX(ctblMLGasData, "He", oPoint.X)
         ElseIf OptH2.Value = True Then
            oPoint.X = oCU.getX(ctblMLGasData, "H2", oPoint.X)
         ElseIf OptArgon.Value = True Then
            oPoint.X = oCU.getX(ctblMLGasData, "Argon", oPoint.X)
         ElseIf OptN2.Value = True Then
             oPoint.X = oCU.getX(ctblMLGasData, "N2", oPoint.X)
         ElseIf OptO2.Value = True Then
             oPoint.X = oCU.getX(ctblMLGasData, "O2", oPoint.X)
         ElseIf OptCO2.Value = True Then
             oPoint.X = oCU.getX(ctblMLGasData, "CO2", oPoint.X)
         ElseIf OptH2S.Value = True Then
             oPoint.X = oCU.getX(ctblMLGasData, "H2S", oPoint.X)
         End If
'         oPoint.X = oCU.getX(ctblMLGasData, "TotalGas", oPoint.X)
         sngAvgGas = sngAvgGas + oPoint.X
         If oPoint.X < sngMinGas Then sngMinGas = oPoint.X
         If oPoint.X > sngMaxGas Then sngMaxGas = oPoint.X
      Next
      
      If PDSIGraph1.Series(1).SeriesPoints.Count <> 0 Then
         sngAvgGas = sngAvgGas / PDSIGraph1.Series(1).SeriesPoints.Count
      Else
         sngAvgGas = sngMinGas
      End If
      dblMinIntervalGas = sngMinGas
      dblMaxIntervalGas = sngMaxGas
      
      If bGasInUnits Then
         If sngMinGas < 5 Then
            PDSIGraph1.XAxis.min = 0
         Else
            PDSIGraph1.XAxis.min = sngMinGas - 5
         End If
         PDSIGraph1.XAxis.Max = sngMaxGas + 10
      Else
         PDSIGraph1.XAxis.min = Int(sngMinGas) '- 0.5
         PDSIGraph1.XAxis.Max = sngMaxGas + 0.05 '+ 0.5 '10
      End If
      
      If PDSIGraph1.XAxis.min < 0 Then
         PDSIGraph1.XAxis.min = 0
      End If
      
      PDSIGraph1.XAxis.AxisColor = &H808080
      PDSIGraph1.XAxis.ShowMinorGridlines = False
      PDSIGraph1.XAxis.unit = (PDSIGraph1.XAxis.Max - PDSIGraph1.XAxis.min) / 5
      If PDSIGraph1.XAxis.unit < 1 Then
         PDSIGraph1.XAxis.unit = 1
      End If
      
      If dblIntervalBottom <> dblIntervalTop Then
         PDSIGraph1.YAxis.min = Format(dblIntervalTop, "0.00")
         PDSIGraph1.YAxis.Max = Format(dblIntervalBottom, "0.00")
      Else
         PDSIGraph1.YAxis.min = Format(dblIntervalTop - 1, "0.00")
         PDSIGraph1.YAxis.Max = Format(dblIntervalBottom + 1, "0.00")
      End If
      
      PDSIGraph1.YAxis.Reverse = True
      PDSIGraph1.YAxis.AxisColor = &H808080 'vbBlue
      
      If PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min < 5 Then
         PDSIGraph1.YAxis.unit = 1
      Else
         PDSIGraph1.YAxis.unit = (PDSIGraph1.YAxis.Max - PDSIGraph1.YAxis.min) / 5
      End If
   
      PDSIGraph1.TrendLabelContents = tlNothing
   
      Do While PDSIGraph1.Lines.Count > 0
         PDSIGraph1.Lines.Remove 1
      Loop

'      Set ptA1 = New CSeriesPoint
'      Set ptB1 = New CSeriesPoint
'      ptA1.X = sngAvgGas ' + 5
'      ptA1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
'      ptB1.X = sngAvgGas + 0.001
'      ptB1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
'
'      Set oLineTotalGas = PDSIGraph1.Lines.Add("", vbBlue, ptA1, ptB1)
'      oLineTotalGas.Size = 2
'
'      txtGas(3).Text = sngAvgGas
'      updTotalGas.min = sngMinGas
'      updTotalGas.Max = sngMaxGas
'      updTotalGas.Value = sngAvgGas
'      updTotalGas.Increment = 1
'
'      Set ptA1 = New CSeriesPoint
'      Set ptB1 = New CSeriesPoint
'      ptA1.X = sngMinGas
'      ptA1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
'      ptB1.X = sngMinGas + 0.001
'      ptB1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
'
'      Set oLineMinGas = PDSIGraph1.Lines.Add("", vbBlack, ptA1, ptB1)
'      oLineMinGas.Size = 2
'
'      txtGas(20).Text = sngMinGas
'      updMinGas.min = sngMinGas
'      updMinGas.Max = sngMaxGas
'      updMinGas.Value = sngMinGas
'      updMinGas.Increment = 1
'
'
'      Set ptA1 = New CSeriesPoint
'      Set ptB1 = New CSeriesPoint
'      ptA1.X = sngMaxGas
'      ptA1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sTopDepth)
'      ptB1.X = sngMaxGas + 0.001
'      ptB1.Y = cu.getX(ctblMLGasData, "LagDepthMD", sBottomDepth)
'
'      Set oLineMaxGas = PDSIGraph1.Lines.Add("", vbGreen, ptA1, ptB1)
'      oLineMaxGas.Size = 2
'
'      txtGas(21).Text = sngMaxGas
      

      If Not m_PeakMode Then
'REMOVE ME
'         If bGasInUnits Then
'            updTotalGas.min = dblMinIntervalGas
'            updTotalGas.Max = dblMaxIntervalGas
'         Else
'            updTotalGas.min = dblMinIntervalGas * 100
'            updTotalGas.Max = dblMaxIntervalGas * 100
'         End If
'         updTotalGas.Increment = 1
         If bTopDepthChanged Or bBottomDepthChanged Then
            'If (PDSIGraph1.Series(1).SeriesPoints.Count <> 0) Then
'REMOVE ME
'               If bGasInUnits Then
'                  updTotalGas.Value = sngAvgGas '(dblMaxIntervalGas - dblMinIntervalGas) / PDSIGraph1.Series(1).SeriesPoints.Count
'               Else
'                  updTotalGas.Value = sngAvgGas * 100
'               End If
            'Else
            '   updTotalGas.Value = dblMinIntervalGas
            'End If
            If bGasInUnits Then
               txtGas(3).Text = Format$(CLng(sngAvgGas), "0.00")
            Else
               txtGas(3).Text = Format$(sngAvgGas, "0.00")
            End If
            
            ShowTotalGasLine sngAvgGas
            
            GetIntervalAlkanes
            GetAverageAlkanes
         End If
      End If
      
'PDSIGraph1.Refresh
'GoTo exit_sub
      
      If Not m_PeakMode Then
'REMOVE ME
'         If bGasInUnits Then
'            updMinGas.min = dblMinIntervalGas
'            updMinGas.Max = dblMaxIntervalGas
'         Else
'            updMinGas.min = dblMinIntervalGas * 100
'            updMinGas.Max = dblMaxIntervalGas * 100
'         End If
'         updMinGas.Increment = 1
         If bTopDepthChanged Or bBottomDepthChanged Then
'REMOVE ME
'            If bGasInUnits Then
'               updMinGas.Value = dblMinIntervalGas
'            Else
'               updMinGas.Value = dblMinIntervalGas * 100
'            End If
            If bGasInUnits Then
               txtGas(20).Text = Format$(dblMinIntervalGas, "0.00") 'Format$(CLng(dblMinIntervalGas), "0.00")
            Else
               txtGas(20).Text = Format$(dblMinIntervalGas, "0.00")
            End If
            ShowMinGasLine dblMinIntervalGas
            GetAverageMinAlkanes
            UpdateProportions
         End If
      End If
      
      If Not m_PeakMode Then
'REMOVE ME
'         If bGasInUnits Then
'            updMaxGas.min = dblMinIntervalGas
'            updMaxGas.Max = dblMaxIntervalGas
'         Else
'            updMaxGas.min = dblMinIntervalGas * 100
'            updMaxGas.Max = dblMaxIntervalGas * 100
'         End If
'         updMaxGas.Increment = 1
         If bTopDepthChanged Or bBottomDepthChanged Then
'REMOVE ME
'            If bGasInUnits Then
'               updMaxGas.Value = dblMaxIntervalGas
'            Else
'               updMaxGas.Value = dblMaxIntervalGas * 100
'            End If
            
            If bGasInUnits Then
               txtGas(21).Text = Format$(dblMaxIntervalGas, "0.00") 'Format$(CLng(dblMaxIntervalGas), "0.00")
            Else
               txtGas(21).Text = Format$(dblMaxIntervalGas, "0.00")
            End If
            
            ShowMaxGasLine dblMaxIntervalGas
            GetAverageMaxAlkanes
         End If
      End If
         
      'PDSIGraph
      If PDSIGraph1.Series(1).SeriesPoints.Count > 0 Then
         PDSIGraph1.EnableTrackScanning = True
      End If
      'PDSIGraph1.Refresh
   Else
'      MsgBox "No records between " & frmGasAE.txtGas(0).Text _
'         & " and " & frmGasAE.txtGas(1).Text, vbInformation + vbOK, "No Data"
      'PDSIGraph1.Refresh
      GoTo exit_sub
   End If
   
   
'   sString = sString & frmMorning.sReportText
'
'   i = txtInt(6).SelStart
'   sOld = txtInt(6).Text
'   txtInt(6).Text = Left$(sOld, i) & _
'   sString & _
'   Mid$(sOld, i + 1, Len(sOld))
   
exit_sub:
   ReleaseObject oPoint
   ReleaseObject rsGasData
   ShowStatus "Ready"
   bLoadingData = False
   Screen.MousePointer = lOldMousePointer
'   DoEvents
   bTopDepthChanged = False
   bBottomDepthChanged = False
   PDSIGraph1.Refresh
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetIntervalGraphData"
   Resume exit_sub
   Resume
End Sub


Private Sub ShowTotalGasLine(ByVal sngGasVal As Double)
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint

   If Not (oLineTotalGas Is Nothing) Then
      oLineTotalGas.PtA.X = CSng(sngGasVal)
      oLineTotalGas.PtB.X = CSng(sngGasVal) ' + 0.0001)
   Else
      Set oPtA = New CSeriesPoint
      Set oPtB = New CSeriesPoint
      
      oPtA.X = sngGasVal
      On Error Resume Next
      Err.Clear
      oPtA.Y = CDbl(PDSIGraph1.YAxis.min) 'txtGas(0).Text)
      If Err.Number <> 0 Then
         oPtA.Y = dblIntervalTop
      End If
      
      oPtB.X = sngGasVal
      On Error Resume Next
      Err.Clear
      oPtB.Y = CDbl(PDSIGraph1.YAxis.Max) 'txtGas(1).Text)
      If Err.Number <> 0 Then
         oPtA.Y = dblIntervalTop
      End If

      Set oLineTotalGas = PDSIGraph1.Lines.Add("", AveColour, oPtA, oPtB) 'vbBlue, oPtA, oPtB)
      oLineTotalGas.Size = 2
   End If
End Sub


Private Sub ShowMinGasLine(ByVal sngGasVal As Double)
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint

   If Not (oLineMinGas Is Nothing) Then
      oLineMinGas.PtA.X = CSng(sngGasVal)
      oLineMinGas.PtB.X = CSng(sngGasVal) ' + 0.0001)
   Else
      Set oPtA = New CSeriesPoint
      Set oPtB = New CSeriesPoint
      
      oPtA.X = sngGasVal
      On Error Resume Next
      Err.Clear
      oPtA.Y = CDbl(txtGas(0).Text)
      If Err.Number <> 0 Then
         oPtA.Y = dblIntervalTop
      End If
      
      oPtB.X = sngGasVal
      On Error Resume Next
      Err.Clear
      oPtB.Y = CDbl(txtGas(1).Text)
      If Err.Number <> 0 Then
         oPtA.Y = dblIntervalTop
      End If

      Set oLineMinGas = PDSIGraph1.Lines.Add("", MinColour, oPtA, oPtB) 'vbBlack, oPtA, oPtB)
      oLineMinGas.Size = 2
   End If
End Sub


Private Sub ShowMaxGasLine(ByVal sngGasVal As Double)
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint

   If Not (oLineMaxGas Is Nothing) Then
      oLineMaxGas.PtA.X = CSng(sngGasVal)
      oLineMaxGas.PtB.X = CSng(sngGasVal) ' + 0.0001)
   Else
      Set oPtA = New CSeriesPoint
      Set oPtB = New CSeriesPoint
      
      oPtA.X = sngGasVal
      On Error Resume Next
      Err.Clear
      oPtA.Y = CDbl(txtGas(0).Text)
      If Err.Number <> 0 Then
         oPtA.Y = dblIntervalTop
      End If
      
      oPtB.X = sngGasVal
      On Error Resume Next
      Err.Clear
      oPtB.Y = CDbl(txtGas(1).Text)
      If Err.Number <> 0 Then
         oPtA.Y = dblIntervalTop
      End If

      Set oLineMaxGas = PDSIGraph1.Lines.Add("", MaxColour, oPtA, oPtB) 'vbGreen, oPtA, oPtB)
      oLineMaxGas.Size = 2
   End If
End Sub


Private Sub ShowViewWindow()
Dim oPtTopLeft As CSeriesPoint
Dim oPtTopRight As CSeriesPoint
Dim oPtBottomLeft As CSeriesPoint
Dim oPtBottomRight As CSeriesPoint
Dim oLine As CLine
      
   On Error GoTo err_handler
   
   Do While graMorningGas.Lines.Count > 0
      graMorningGas.Lines.Remove 1
   Loop
   
   'If IsNumeric(txtGas(0).Text) Then
   'If dblIntervalTop Then
   '   If IsNumeric(txtGas(1).Text) Then
   '   If dblIntervalBottom Then
         
         Set oPtTopLeft = New CSeriesPoint
         oPtTopLeft.X = graMorningGas.XAxis.min '- 1
         'oPtTopLeft.Y = Val(txtGas(0).Text) '- 1
         oPtTopLeft.Y = dblIntervalTop
         
         Set oPtTopRight = New CSeriesPoint
         oPtTopRight.X = graMorningGas.XAxis.Max '+ 1
         oPtTopRight.Y = oPtTopLeft.Y
         
         Set oPtBottomLeft = New CSeriesPoint
         oPtBottomLeft.X = graMorningGas.XAxis.min '- 1
         'oPtBottomLeft.Y = Val(txtGas(1).Text) '+ 1
         oPtBottomLeft.Y = dblIntervalBottom
         
         Set oPtBottomRight = New CSeriesPoint
         oPtBottomRight.X = graMorningGas.XAxis.Max '- 1 '+ 1
         oPtBottomRight.Y = oPtBottomLeft.Y
         
         'Top line
         Set oLine = graMorningGas.Lines.Add("", vbBlack, oPtTopLeft, oPtTopRight)
         oLine.Size = 2
         
         'Bottom line
         Set oLine = graMorningGas.Lines.Add("", vbBlack, oPtBottomLeft, oPtBottomRight)
         oLine.Size = 2
         
         'Left line
         oPtTopLeft.X = oPtTopLeft.X + 0.01
         oPtBottomLeft.X = oPtTopLeft.X
         Set oLine = graMorningGas.Lines.Add("", vbBlack, oPtTopLeft, oPtBottomLeft)
         oLine.Size = 2
         
         'Right line
         oPtTopRight.X = oPtTopRight.X - 0.01
         'oPtTopRight.X = oPtTopRight.X - 1
         'oPtBottomRight.X = oPtTopRight.X
         oPtBottomRight.X = oPtBottomRight.X - 0.01
         Set oLine = graMorningGas.Lines.Add("", vbBlack, oPtTopRight, oPtBottomRight)
         oLine.Size = 2
         
         graMorningGas.Refresh
   '   End If
   'End If
   
exit_sub:
   ReleaseObject oPtTopLeft
   ReleaseObject oPtTopRight
   ReleaseObject oPtBottomLeft
   ReleaseObject oPtBottomRight
   ReleaseObject oLine
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ShowViewWindow()"
   Resume exit_sub
End Sub

'Private Sub updTotalGas_UpClick()
'Dim dblVal As Double
''Search for higher
'   dblVal = updTotalGas.Value - updTotalGas.Increment
'
'   If Not bGasInUnits Then
'      dblVal = dblVal / 100
'   End If
'
'   txtGas(3).Text = Format$(dblVal, "0.00")
'   'GetAverageAlkanes
'   GetNextAverageAlkanes
'
'End Sub
