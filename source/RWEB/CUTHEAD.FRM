VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmCuttingsHeader 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cuttings Description Header"
   ClientHeight    =   8670
   ClientLeft      =   465
   ClientTop       =   2085
   ClientWidth     =   12285
   ControlBox      =   0   'False
   HelpContextID   =   9
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8670
   ScaleWidth      =   12285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnOK 
      Caption         =   "C&lose"
      Height          =   375
      Left            =   10530
      TabIndex        =   134
      Top             =   7440
      Width           =   1455
   End
   Begin VB.Frame frameLithologies 
      Caption         =   "Interval 1000 to 1010"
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
      Height          =   4425
      Left            =   120
      TabIndex        =   31
      Top             =   4170
      Width           =   12090
      Begin VB.TextBox txtDummy 
         Height          =   360
         Left            =   10110
         TabIndex        =   124
         TabStop         =   0   'False
         Top             =   315
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.CommandButton btnImage 
         Caption         =   "&View Image"
         Height          =   375
         Left            =   10410
         TabIndex        =   133
         Top             =   3240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton btnShowDetails 
         Caption         =   "Show Details"
         Height          =   375
         Left            =   10395
         TabIndex        =   132
         Top             =   2760
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CommandButton btnAutoAdd 
         Caption         =   "A&uto Add..."
         Height          =   375
         Left            =   10410
         TabIndex        =   131
         Top             =   2280
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CommandButton btnClearFlags 
         Caption         =   "Clear Flag&s"
         Height          =   375
         Left            =   10410
         TabIndex        =   129
         Top             =   1800
         Width           =   1455
      End
      Begin VB.CommandButton btnViewAbbs 
         Caption         =   "Abb&rev."
         Height          =   375
         Left            =   10410
         TabIndex        =   130
         Top             =   2280
         Width           =   1095
      End
      Begin VB.CommandButton btnDeleteLith 
         Caption         =   "Delete Ta&b"
         Height          =   375
         Left            =   10410
         TabIndex        =   126
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton btnAddLith 
         Caption         =   "Add &Tab"
         Height          =   375
         Left            =   10410
         TabIndex        =   125
         Top             =   240
         Width           =   1455
      End
      Begin TabDlg.SSTab tabLithology 
         Height          =   3975
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   10155
         _ExtentX        =   17912
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   6
         TabHeight       =   564
         ForeColor       =   18
         TabCaption(0)   =   "Tab 0"
         TabPicture(0)   =   "CUTHEAD.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label7(0)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label6(0)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label8(0)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "dbLith(0)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "dbLithQual(0)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "txtDescription(0)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "btnLithOK(0)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "btnLithCancel(0)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "chkAutoText(0)"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "cmbPC(0)"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "cmbFluorescencePc(0)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "btnAddReport(0)"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtFluorescence(0)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "btnAddReportB(0)"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "chkUseDescription(0)"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).ControlCount=   15
         TabCaption(1)   =   "Tab 1"
         TabPicture(1)   =   "CUTHEAD.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label7(1)"
         Tab(1).Control(1)=   "Label6(1)"
         Tab(1).Control(2)=   "Label8(1)"
         Tab(1).Control(3)=   "dbLith(1)"
         Tab(1).Control(4)=   "dbLithQual(1)"
         Tab(1).Control(5)=   "cmbFluorescencePc(1)"
         Tab(1).Control(6)=   "cmbPC(1)"
         Tab(1).Control(7)=   "chkAutoText(1)"
         Tab(1).Control(8)=   "txtFluorescence(1)"
         Tab(1).Control(9)=   "txtDescription(1)"
         Tab(1).Control(10)=   "btnAddReport(1)"
         Tab(1).Control(11)=   "btnLithCancel(1)"
         Tab(1).Control(12)=   "btnLithOK(1)"
         Tab(1).Control(13)=   "btnAddReportB(1)"
         Tab(1).Control(14)=   "chkUseDescription(1)"
         Tab(1).ControlCount=   15
         TabCaption(2)   =   "Tab 2"
         TabPicture(2)   =   "CUTHEAD.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Label6(2)"
         Tab(2).Control(1)=   "Label8(2)"
         Tab(2).Control(2)=   "Label7(2)"
         Tab(2).Control(3)=   "dbLith(2)"
         Tab(2).Control(4)=   "dbLithQual(2)"
         Tab(2).Control(5)=   "cmbFluorescencePc(2)"
         Tab(2).Control(6)=   "cmbPC(2)"
         Tab(2).Control(7)=   "chkAutoText(2)"
         Tab(2).Control(8)=   "txtDescription(2)"
         Tab(2).Control(9)=   "txtFluorescence(2)"
         Tab(2).Control(10)=   "btnLithCancel(2)"
         Tab(2).Control(11)=   "btnLithOK(2)"
         Tab(2).Control(12)=   "btnAddReport(2)"
         Tab(2).Control(13)=   "btnAddReportB(2)"
         Tab(2).Control(14)=   "chkUseDescription(2)"
         Tab(2).ControlCount=   15
         TabCaption(3)   =   "Tab 3"
         TabPicture(3)   =   "CUTHEAD.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Label6(3)"
         Tab(3).Control(1)=   "Label7(3)"
         Tab(3).Control(2)=   "Label8(3)"
         Tab(3).Control(3)=   "dbLith(3)"
         Tab(3).Control(4)=   "dbLithQual(3)"
         Tab(3).Control(5)=   "cmbFluorescencePc(3)"
         Tab(3).Control(6)=   "cmbPC(3)"
         Tab(3).Control(7)=   "chkAutoText(3)"
         Tab(3).Control(8)=   "btnLithCancel(3)"
         Tab(3).Control(9)=   "btnLithOK(3)"
         Tab(3).Control(10)=   "txtDescription(3)"
         Tab(3).Control(11)=   "txtFluorescence(3)"
         Tab(3).Control(12)=   "btnAddReport(3)"
         Tab(3).Control(13)=   "btnAddReportB(3)"
         Tab(3).Control(14)=   "chkUseDescription(3)"
         Tab(3).ControlCount=   15
         TabCaption(4)   =   "Tab 4"
         TabPicture(4)   =   "CUTHEAD.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Label6(4)"
         Tab(4).Control(1)=   "Label7(4)"
         Tab(4).Control(2)=   "Label8(4)"
         Tab(4).Control(3)=   "dbLith(4)"
         Tab(4).Control(4)=   "dbLithQual(4)"
         Tab(4).Control(5)=   "cmbFluorescencePc(4)"
         Tab(4).Control(6)=   "cmbPC(4)"
         Tab(4).Control(7)=   "chkAutoText(4)"
         Tab(4).Control(8)=   "btnLithCancel(4)"
         Tab(4).Control(9)=   "btnLithOK(4)"
         Tab(4).Control(10)=   "txtDescription(4)"
         Tab(4).Control(11)=   "txtFluorescence(4)"
         Tab(4).Control(12)=   "btnAddReport(4)"
         Tab(4).Control(13)=   "btnAddReportB(4)"
         Tab(4).Control(14)=   "chkUseDescription(4)"
         Tab(4).ControlCount=   15
         TabCaption(5)   =   "Tab 5"
         TabPicture(5)   =   "CUTHEAD.frx":008C
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "Label6(5)"
         Tab(5).Control(1)=   "Label7(5)"
         Tab(5).Control(2)=   "Label8(5)"
         Tab(5).Control(3)=   "dbLith(5)"
         Tab(5).Control(4)=   "dbLithQual(5)"
         Tab(5).Control(5)=   "cmbFluorescencePc(5)"
         Tab(5).Control(6)=   "cmbPC(5)"
         Tab(5).Control(7)=   "chkAutoText(5)"
         Tab(5).Control(8)=   "btnLithCancel(5)"
         Tab(5).Control(9)=   "btnLithOK(5)"
         Tab(5).Control(10)=   "txtDescription(5)"
         Tab(5).Control(11)=   "txtFluorescence(5)"
         Tab(5).Control(12)=   "btnAddReport(5)"
         Tab(5).Control(13)=   "btnAddReportB(5)"
         Tab(5).Control(14)=   "chkUseDescription(5)"
         Tab(5).ControlCount=   15
         Begin VB.CheckBox chkUseDescription 
            Caption         =   "Use for Report"
            Height          =   375
            Index           =   5
            Left            =   -68880
            TabIndex        =   113
            Top             =   840
            Width           =   1500
         End
         Begin VB.CheckBox chkUseDescription 
            Caption         =   "Use for Report"
            Height          =   375
            Index           =   4
            Left            =   -68880
            TabIndex        =   98
            Top             =   840
            Width           =   1500
         End
         Begin VB.CheckBox chkUseDescription 
            Caption         =   "Use for Report"
            Height          =   375
            Index           =   3
            Left            =   -68880
            TabIndex        =   83
            Top             =   840
            Width           =   1500
         End
         Begin VB.CheckBox chkUseDescription 
            Caption         =   "Use for Report"
            Height          =   375
            Index           =   2
            Left            =   -68880
            TabIndex        =   68
            Top             =   840
            Width           =   1500
         End
         Begin VB.CheckBox chkUseDescription 
            Caption         =   "Use for Report"
            Height          =   375
            Index           =   1
            Left            =   -68880
            TabIndex        =   53
            Top             =   840
            Width           =   1500
         End
         Begin VB.CheckBox chkUseDescription 
            Caption         =   "Use for Report"
            Height          =   375
            Index           =   0
            Left            =   6120
            TabIndex        =   38
            Top             =   840
            Width           =   1500
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   5
            Left            =   -66150
            TabIndex        =   123
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   4
            Left            =   -66150
            TabIndex        =   108
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   3
            Left            =   -66150
            TabIndex        =   93
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   2
            Left            =   -66150
            TabIndex        =   78
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   1
            Left            =   -66150
            TabIndex        =   63
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   0
            Left            =   8850
            TabIndex        =   48
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   5
            Left            =   -66150
            TabIndex        =   118
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   122
            Top             =   2880
            Width           =   9315
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   117
            Top             =   1440
            Width           =   9315
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   5
            Left            =   -66150
            TabIndex        =   114
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            CausesValidation=   0   'False
            Height          =   325
            Index           =   5
            Left            =   -66150
            TabIndex        =   115
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   5
            Left            =   -68880
            TabIndex        =   120
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   5
            ItemData        =   "CUTHEAD.frx":00A8
            Left            =   -70200
            List            =   "CUTHEAD.frx":00AA
            TabIndex        =   111
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   5
            ItemData        =   "CUTHEAD.frx":00AC
            Left            =   -70200
            List            =   "CUTHEAD.frx":00AE
            TabIndex        =   119
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   4
            Left            =   -66150
            TabIndex        =   103
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   107
            Top             =   2880
            Width           =   9315
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   102
            Top             =   1440
            Width           =   9315
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   4
            Left            =   -66150
            TabIndex        =   99
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   4
            Left            =   -66150
            TabIndex        =   100
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   4
            Left            =   -68880
            TabIndex        =   105
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   4
            ItemData        =   "CUTHEAD.frx":00B0
            Left            =   -70200
            List            =   "CUTHEAD.frx":00B2
            TabIndex        =   96
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   4
            ItemData        =   "CUTHEAD.frx":00B4
            Left            =   -70200
            List            =   "CUTHEAD.frx":00B6
            TabIndex        =   104
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   3
            Left            =   -66150
            TabIndex        =   88
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   92
            Top             =   2880
            Width           =   9315
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   87
            Top             =   1440
            Width           =   9315
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   3
            Left            =   -66150
            TabIndex        =   84
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   3
            Left            =   -66150
            TabIndex        =   85
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   3
            Left            =   -68880
            TabIndex        =   90
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   3
            ItemData        =   "CUTHEAD.frx":00B8
            Left            =   -70200
            List            =   "CUTHEAD.frx":00BA
            TabIndex        =   81
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   3
            ItemData        =   "CUTHEAD.frx":00BC
            Left            =   -70200
            List            =   "CUTHEAD.frx":00BE
            TabIndex        =   89
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   2
            Left            =   -66150
            TabIndex        =   73
            Top             =   1680
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   2
            Left            =   -66150
            TabIndex        =   69
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   2
            Left            =   -66150
            TabIndex        =   70
            Top             =   1080
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   77
            Top             =   2880
            Width           =   9315
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   72
            Top             =   1440
            Width           =   9315
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   2
            Left            =   -68880
            TabIndex        =   75
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   2
            ItemData        =   "CUTHEAD.frx":00C0
            Left            =   -70200
            List            =   "CUTHEAD.frx":00C2
            TabIndex        =   66
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   2
            ItemData        =   "CUTHEAD.frx":00C4
            Left            =   -70200
            List            =   "CUTHEAD.frx":00C6
            TabIndex        =   74
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   1
            Left            =   -66150
            TabIndex        =   54
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   1
            Left            =   -66150
            TabIndex        =   55
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   1
            Left            =   -66150
            TabIndex        =   58
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   57
            Top             =   1440
            Width           =   9315
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   62
            Top             =   2880
            Width           =   9315
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   1
            Left            =   -68880
            TabIndex        =   60
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   1
            ItemData        =   "CUTHEAD.frx":00C8
            Left            =   -70200
            List            =   "CUTHEAD.frx":00CA
            TabIndex        =   51
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   1
            ItemData        =   "CUTHEAD.frx":00CC
            Left            =   -70200
            List            =   "CUTHEAD.frx":00CE
            TabIndex        =   59
            Top             =   2520
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   47
            Top             =   2880
            Width           =   9315
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   0
            Left            =   8850
            TabIndex        =   43
            Top             =   1680
            Width           =   975
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   0
            ItemData        =   "CUTHEAD.frx":00D0
            Left            =   4800
            List            =   "CUTHEAD.frx":00D2
            TabIndex        =   44
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   0
            ItemData        =   "CUTHEAD.frx":00D4
            Left            =   4800
            List            =   "CUTHEAD.frx":00D6
            TabIndex        =   36
            ToolTipText     =   "Lithology Percent"
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   0
            Left            =   6120
            TabIndex        =   45
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   0
            Left            =   8850
            TabIndex        =   40
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   0
            Left            =   8850
            TabIndex        =   39
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   42
            Top             =   1440
            Width           =   9315
         End
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   0
            Left            =   240
            TabIndex        =   34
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   0
            Left            =   2520
            TabIndex        =   35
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   1
            Left            =   -74760
            TabIndex        =   49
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   1
            Left            =   -72480
            TabIndex        =   50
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   2
            Left            =   -74760
            TabIndex        =   64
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   2
            Left            =   -72480
            TabIndex        =   65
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   3
            Left            =   -74760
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   3
            Left            =   -72480
            TabIndex        =   80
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   4
            Left            =   -74760
            TabIndex        =   94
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   4
            Left            =   -72480
            TabIndex        =   95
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
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   5
            Left            =   -74760
            TabIndex        =   109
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
         Begin TrueDBGrid80.TDBGrid dbLith 
            Height          =   315
            Index           =   5
            Left            =   -72480
            TabIndex        =   110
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
            TabIndex        =   121
            Top             =   2640
            Width           =   1695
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
            TabIndex        =   116
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   5
            Left            =   -69420
            TabIndex        =   112
            Top             =   930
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
            Index           =   4
            Left            =   -74760
            TabIndex        =   106
            Top             =   2640
            Width           =   1695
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
            TabIndex        =   101
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   4
            Left            =   -69420
            TabIndex        =   97
            Top             =   930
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
            Index           =   3
            Left            =   -74760
            TabIndex        =   91
            Top             =   2640
            Width           =   1695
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
            TabIndex        =   86
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   3
            Left            =   -69420
            TabIndex        =   82
            Top             =   930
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
            Index           =   2
            Left            =   -74760
            TabIndex        =   71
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
            TabIndex        =   76
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   2
            Left            =   -69420
            TabIndex        =   67
            Top             =   930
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
            Index           =   1
            Left            =   -74760
            TabIndex        =   61
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   1
            Left            =   -69420
            TabIndex        =   52
            Top             =   930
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
            Index           =   0
            Left            =   240
            TabIndex        =   46
            Top             =   2640
            Width           =   1695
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
            TabIndex        =   56
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   0
            Left            =   5580
            TabIndex        =   37
            Top             =   930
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
            TabIndex        =   41
            Top             =   1200
            Width           =   1935
         End
      End
      Begin TabDlg.SSTab tabNoLithologies 
         Height          =   3855
         Left            =   120
         TabIndex        =   33
         Top             =   360
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   6800
         _Version        =   393216
         Tabs            =   1
         TabHeight       =   529
         TabCaption(0)   =   "No Lithologies"
         TabPicture(0)   =   "CUTHEAD.frx":00D8
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).ControlCount=   0
      End
      Begin VB.Label lblFlagCount 
         Alignment       =   2  'Center
         Caption         =   "0 - Flags Set"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   10260
         TabIndex        =   128
         Top             =   1560
         Width           =   1365
      End
      Begin VB.Label txtTotal 
         Alignment       =   2  'Center
         BackColor       =   &H80000004&
         BackStyle       =   0  'Transparent
         Caption         =   "(Total = 100%)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   10260
         TabIndex        =   127
         Top             =   1200
         Width           =   1365
      End
   End
   Begin VB.Frame frameCuttings 
      Caption         =   "Cuttings Intervals"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000012&
      Height          =   4035
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   12090
      Begin VB.CommandButton cmdExportToExcel 
         Height          =   375
         Left            =   10425
         MaskColor       =   &H00FF00FF&
         Picture         =   "CUTHEAD.frx":00F4
         Style           =   1  'Graphical
         TabIndex        =   135
         Top             =   1965
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton cmdLessons 
         Height          =   375
         Left            =   10800
         MaskColor       =   &H00FF00FF&
         Picture         =   "CUTHEAD.frx":03A9
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1965
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton cmdDiscuss 
         Height          =   375
         Left            =   11580
         MaskColor       =   &H00FF00FF&
         Picture         =   "CUTHEAD.frx":089B
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1965
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton cmdDocs 
         Height          =   375
         Left            =   11190
         MaskColor       =   &H00FF00FF&
         Picture         =   "CUTHEAD.frx":099D
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1965
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin TrueDBGrid80.TDBGrid dbgCuttings 
         Height          =   2355
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   10155
         _ExtentX        =   17912
         _ExtentY        =   4154
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "HoleId"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "  From     (x)  "
         Columns(1).DataField=   "Interval Top Depth"
         Columns(1).DataWidth=   23
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "   To    (x)"
         Columns(2).DataField=   "Interval Bottom Depth"
         Columns(2).DataWidth=   23
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Summary"
         Columns(3).DataField=   "Summary"
         Columns(3).DataWidth=   255
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Ca"
         Columns(4).DataField=   "Calcimetry Ca"
         Columns(4).DataWidth=   11
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Mg"
         Columns(5).DataField=   "Calcimetry mg"
         Columns(5).DataWidth=   11
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Comments"
         Columns(6).DataField=   "Comments"
         Columns(6).DataWidth=   65535
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Hole"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   10
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   953
         Splits(0).AllowColSelect=   0   'False
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=10"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=131073"
         Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=4"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=1349"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1270"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=139265"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=5"
         Splits(0)._ColumnProps(14)=   "Column(1)._AlignLeft=0"
         Splits(0)._ColumnProps(15)=   "Column(2).Width=1455"
         Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1376"
         Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=139265"
         Splits(0)._ColumnProps(20)=   "Column(2).Order=6"
         Splits(0)._ColumnProps(21)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(22)=   "Column(3).Width=9816"
         Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=9737"
         Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=139776"
         Splits(0)._ColumnProps(27)=   "Column(3).Order=7"
         Splits(0)._ColumnProps(28)=   "Column(4).Width=900"
         Splits(0)._ColumnProps(29)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(30)=   "Column(4)._WidthInPix=820"
         Splits(0)._ColumnProps(31)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(32)=   "Column(4)._ColStyle=139265"
         Splits(0)._ColumnProps(33)=   "Column(4).Order=8"
         Splits(0)._ColumnProps(34)=   "Column(4)._AlignLeft=0"
         Splits(0)._ColumnProps(35)=   "Column(5).Width=900"
         Splits(0)._ColumnProps(36)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(37)=   "Column(5)._WidthInPix=820"
         Splits(0)._ColumnProps(38)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(39)=   "Column(5)._ColStyle=139265"
         Splits(0)._ColumnProps(40)=   "Column(5).Order=9"
         Splits(0)._ColumnProps(41)=   "Column(5)._AlignLeft=0"
         Splits(0)._ColumnProps(42)=   "Column(6).Width=8811"
         Splits(0)._ColumnProps(43)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(6)._WidthInPix=8731"
         Splits(0)._ColumnProps(45)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(46)=   "Column(6)._ColStyle=139264"
         Splits(0)._ColumnProps(47)=   "Column(6).Order=10"
         Splits(0)._ColumnProps(48)=   "Column(7).Width=1085"
         Splits(0)._ColumnProps(49)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(7)._WidthInPix=1005"
         Splits(0)._ColumnProps(51)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(52)=   "Column(7)._ColStyle=139265"
         Splits(0)._ColumnProps(53)=   "Column(7).Order=3"
         Splits(0)._ColumnProps(54)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(55)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(57)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(58)=   "Column(8).AllowSizing=0"
         Splits(0)._ColumnProps(59)=   "Column(8)._ColStyle=139265"
         Splits(0)._ColumnProps(60)=   "Column(8).FetchStyle=1"
         Splits(0)._ColumnProps(61)=   "Column(8).Order=1"
         Splits(0)._ColumnProps(62)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(63)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(64)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(65)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(66)=   "Column(9).AllowSizing=0"
         Splits(0)._ColumnProps(67)=   "Column(9)._ColStyle=139265"
         Splits(0)._ColumnProps(68)=   "Column(9).FetchStyle=1"
         Splits(0)._ColumnProps(69)=   "Column(9).Order=2"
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2,.bgcolor=&H80000005&"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=109,.parent=2,.namedParent=111"
         _StyleDefs(19)  =   "FilterBarStyle:id=112,.parent=1,.namedParent=114"
         _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1,.bgcolor=&H80000005&"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=110,.parent=109"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=113,.parent=112"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=94,.parent=11"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=91,.parent=12"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=92,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=93,.parent=15"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=56,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=53,.parent=12,.alignment=3"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=54,.parent=13,.alignment=2"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=55,.parent=15"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=60,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=57,.parent=12,.alignment=3"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=58,.parent=13,.alignment=2"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=59,.parent=15"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=80,.parent=11,.alignment=0,.locked=-1"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=78,.parent=13,.alignment=2"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=79,.parent=15"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=64,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=61,.parent=12,.alignment=3"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=62,.parent=13,.alignment=2"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=63,.parent=15"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=68,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=65,.parent=12,.alignment=3"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=66,.parent=13,.alignment=2"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=67,.parent=15"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=76,.parent=11,.alignment=0,.locked=-1"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=73,.parent=12,.alignment=3"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=74,.parent=13,.alignment=2"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=75,.parent=15"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=98,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=95,.parent=12,.alignment=3"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=96,.parent=13,.alignment=2"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=97,.parent=15"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=102,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=99,.parent=12,.alignment=3"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=100,.parent=13,.alignment=2"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=101,.parent=15"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=107,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=104,.parent=12,.alignment=3"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=105,.parent=13,.alignment=2"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=106,.parent=15"
         _StyleDefs(72)  =   "Named:id=29:Normal"
         _StyleDefs(73)  =   ":id=29,.parent=0,.transparentBmp=-1"
         _StyleDefs(74)  =   "Named:id=30:Heading"
         _StyleDefs(75)  =   ":id=30,.parent=29,.alignment=3,.valignment=2,.bgcolor=&H8000000F&"
         _StyleDefs(76)  =   ":id=30,.fgcolor=&H80000012&,.wraptext=-1"
         _StyleDefs(77)  =   "Named:id=31:Footing"
         _StyleDefs(78)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(79)  =   "Named:id=32:Selected"
         _StyleDefs(80)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(81)  =   "Named:id=33:Caption"
         _StyleDefs(82)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(83)  =   "Named:id=34:HighlightRow"
         _StyleDefs(84)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(85)  =   "Named:id=35:EvenRow"
         _StyleDefs(86)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(87)  =   "Named:id=36:OddRow"
         _StyleDefs(88)  =   ":id=36,.parent=29"
         _StyleDefs(89)  =   "Named:id=89:Flagged"
         _StyleDefs(90)  =   ":id=89,.parent=30,.alignment=3,.transparentBmp=-1,.fgbmp=1"
         _StyleDefs(91)  =   "Named:id=90:Shows"
         _StyleDefs(92)  =   ":id=90,.parent=30,.transparentBmp=-1,.fgpicPosition=0,.fgbmp=2"
         _StyleDefs(93)  =   "Named:id=103:Lesson"
         _StyleDefs(94)  =   ":id=103,.parent=29,.fgpicPosition=6,.fgbmp=3"
         _StyleDefs(95)  =   "Named:id=108:Document"
         _StyleDefs(96)  =   ":id=108,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=4"
         _StyleDefs(97)  =   "Named:id=111:RecordSelector"
         _StyleDefs(98)  =   ":id=111,.parent=30"
         _StyleDefs(99)  =   "Named:id=114:FilterBar"
         _StyleDefs(100) =   ":id=114,.parent=29"
         _StyleDefs(101) =   "bmp(0):id=1,KAAAABAAAAAPAAAAAQAYAAAAAADQAgAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(102) =   "bmp(1):id=1,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(103) =   "bmp(2):id=1,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(104) =   "bmp(3):id=1,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(105) =   "bmp(4):id=1,wMDAwMDAwMDAwMDAwAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(106) =   "bmp(5):id=1,wMDAwAAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAA"
         _StyleDefs(107) =   "bmp(6):id=1,/wAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAA/wAA/wAA/wAA"
         _StyleDefs(108) =   "bmp(7):id=1,AAAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA"
         _StyleDefs(109) =   "bmp(8):id=1,AAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAA/wAA/wAA/wAA/wAA/wAAAAAAAMDAwMDAwMDA"
         _StyleDefs(110) =   "bmp(9):id=1,wMDAwMDAwMDAwMDAwMDAwAAAAAAA/wAA/wAA/wAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(111) =   "bmp(10):id=1,wMDAwMDAwAAAAAAA/wAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAA"
         _StyleDefs(112) =   "bmp(11):id=1,AAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(113) =   "bmp(12):id=1,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(114) =   "bmp(13):id=1,wMDAwMDAwMDAwMDAwMDAwMDAwA=="
         _StyleDefs(115) =   "bmp(0):id=2,KAAAABAAAAAPAAAAAQAYAAAAAADQAgAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(116) =   "bmp(1):id=2,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAAAAAAAAAA"
         _StyleDefs(117) =   "bmp(2):id=2,AAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
         _StyleDefs(118) =   "bmp(3):id=2,AMDAwMDAwMDAwMDAwMDAwMDAwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMDAwMDA"
         _StyleDefs(119) =   "bmp(4):id=2,wMDAwMDAwMDAwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwMDAwAAA"
         _StyleDefs(120) =   "bmp(5):id=2,AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwAAAAAAAAAAAAAAA"
         _StyleDefs(121) =   "bmp(6):id=2,AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwAAAAAAAAAAAAAAAAAAAAAAAAAAA"
         _StyleDefs(122) =   "bmp(7):id=2,AAAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwAAAAP//////////////////////////////////"
         _StyleDefs(123) =   "bmp(8):id=2,/////////wAAAMDAwMDAwMDAwMDAwAAAAP///////////////////////////////////wAAAMDA"
         _StyleDefs(124) =   "bmp(9):id=2,wMDAwMDAwMDAwMDAwAAAAP///////////////////////////////////wAAAMDAwMDAwMDAwMDA"
         _StyleDefs(125) =   "bmp(10):id=2,wMDAwMDAwAAAAAAAAP///////////////////wAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(126) =   "bmp(11):id=2,wMDAwAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(127) =   "bmp(12):id=2,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(128) =   "bmp(13):id=2,wMDAwMDAwMDAwMDAwMDAwMDAwA=="
         _StyleDefs(129) =   "bmp(0):id=3,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(130) =   "bmp(1):id=3,wAAA/wAA/8DAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwKVuOgAA/8DA"
         _StyleDefs(131) =   "bmp(2):id=3,wMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA"
         _StyleDefs(132) =   "bmp(3):id=3,wMDAwMDAwMDAwMDAwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDc"
         _StyleDefs(133) =   "bmp(4):id=3,wMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwKVuOsDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDc"
         _StyleDefs(134) =   "bmp(5):id=3,wMDcwMDcwMDcwMDcwMDcwKVuOsDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDc"
         _StyleDefs(135) =   "bmp(6):id=3,wMDcwMDcwAAA/8DcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwAAA"
         _StyleDefs(136) =   "bmp(7):id=3,/8DcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwAAA/6VuOsDcwMDc"
         _StyleDefs(137) =   "bmp(8):id=3,wMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwMDcwAAA/wAA/8DcwMDcwMDcwMDcwMDc"
         _StyleDefs(138) =   "bmp(9):id=3,wMDcwMDcwPD7//D7//D7//D7//D7//D7//D7/wAA/wAA/8DcwPD7//D7//D7//D7//D7//D7//D7"
         _StyleDefs(139) =   "bmp(10):id=3,//D7//D7//D7//D7//D7//D7/wAA/wAA/8DAwPD7//D7//D7//D7//D7//D7//D7//D7//D7//D7"
         _StyleDefs(140) =   "bmp(11):id=3,//D7//D7//D7/wAA/wAA/6VuOvD7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7"
         _StyleDefs(141) =   "bmp(12):id=3,/wAA/wAA/8DAwPD7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7/wAA/wAA/8DA"
         _StyleDefs(142) =   "bmp(13):id=3,wPD7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7//D7/8DAwAAA//D7//D7//D7//D7"
         _StyleDefs(143) =   "bmp(14):id=3,//D7//D7//D7/w=="
         _StyleDefs(144) =   "bmp(0):id=4,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(145) =   "bmp(1):id=4,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(146) =   "bmp(2):id=4,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(147) =   "bmp(3):id=4,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(148) =   "bmp(4):id=4,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAICAgAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(149) =   "bmp(5):id=4,//8A//8A//8A/wAAAAAA/8DAwAAAAICAgMDAwMDAwAAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(150) =   "bmp(6):id=4,AAAA/8DAwAAAAAAAAAAAAICAgICAgMDAwP8A//8A//8A//8A//8A//8A/wAAAAAA/8DAwAAAAAAA"
         _StyleDefs(151) =   "bmp(7):id=4,/wAA/wAA/wAAAAAAAICAgP8A//8A//8A//8A//8A/wAAAAAA/8DAwAAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(152) =   "bmp(8):id=4,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMDAwAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(153) =   "bmp(9):id=4,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(154) =   "bmp(10):id=4,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(155) =   "bmp(11):id=4,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(156) =   "bmp(12):id=4,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(157) =   "bmp(13):id=4,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(158) =   "bmp(14):id=4,//8A//8A//8A/w=="
      End
      Begin VB.CommandButton btnFilter 
         Caption         =   "&Filter Query"
         Height          =   375
         Left            =   10410
         TabIndex        =   9
         Top             =   2430
         Visible         =   0   'False
         Width           =   1545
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
         TabIndex        =   10
         Top             =   2700
         Width           =   10695
         Begin VB.ComboBox cmbSelectFlag 
            Height          =   315
            ItemData        =   "CUTHEAD.frx":0E8F
            Left            =   7050
            List            =   "CUTHEAD.frx":0E99
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   705
            Width           =   765
         End
         Begin VB.ComboBox cmbQpc2 
            Height          =   315
            ItemData        =   "CUTHEAD.frx":0EA6
            Left            =   5250
            List            =   "CUTHEAD.frx":0EA8
            TabIndex        =   24
            Top             =   720
            Width           =   615
         End
         Begin VB.ComboBox cmbQPCOperator2 
            Height          =   315
            ItemData        =   "CUTHEAD.frx":0EAA
            Left            =   3825
            List            =   "CUTHEAD.frx":0EB7
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   720
            Width           =   1380
         End
         Begin VB.CommandButton btnHideQry 
            Caption         =   "&Hide..."
            Height          =   375
            Left            =   8160
            TabIndex        =   29
            Top             =   720
            Width           =   1215
         End
         Begin VB.ComboBox cmbQPC 
            Height          =   315
            ItemData        =   "CUTHEAD.frx":0EDE
            Left            =   2220
            List            =   "CUTHEAD.frx":0EE0
            TabIndex        =   20
            Top             =   720
            Width           =   615
         End
         Begin VB.CommandButton btnReset 
            Caption         =   "&Reset"
            Height          =   375
            Left            =   9480
            TabIndex        =   30
            Top             =   720
            Width           =   1095
         End
         Begin VB.CommandButton btnQuery 
            Caption         =   "&Query"
            Height          =   375
            Left            =   9480
            TabIndex        =   28
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cmbQPCOperator 
            Height          =   315
            ItemData        =   "CUTHEAD.frx":0EE2
            Left            =   480
            List            =   "CUTHEAD.frx":0EEF
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   720
            Width           =   1695
         End
         Begin VB.TextBox txtQBottom 
            Height          =   315
            Left            =   2880
            TabIndex        =   14
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox txtQTop 
            Height          =   315
            Left            =   1920
            TabIndex        =   12
            Top             =   240
            Width           =   615
         End
         Begin TrueDBGrid80.TDBGrid dbQQual 
            Height          =   315
            Left            =   4440
            TabIndex        =   16
            Top             =   240
            Width           =   1605
            _ExtentX        =   2831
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
         Begin TrueDBGrid80.TDBGrid dbQLith 
            Height          =   315
            Left            =   6090
            TabIndex        =   17
            Top             =   240
            Width           =   1605
            _ExtentX        =   2831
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
         Begin VB.Label Label11 
            Caption         =   "and Flagged"
            Height          =   255
            Left            =   6120
            TabIndex        =   26
            Top             =   780
            Width           =   945
         End
         Begin VB.Label Label10 
            Caption         =   "%"
            Height          =   255
            Left            =   5910
            TabIndex        =   25
            Top             =   780
            Width           =   255
         End
         Begin VB.Label Label9 
            Caption         =   "and Fluor."
            Height          =   255
            Left            =   3090
            TabIndex        =   22
            Top             =   780
            Width           =   765
         End
         Begin VB.Label Label5 
            Caption         =   "%"
            Height          =   255
            Left            =   2880
            TabIndex        =   21
            Top             =   780
            Width           =   255
         End
         Begin VB.Label Label4 
            Caption         =   "with "
            Height          =   255
            Left            =   120
            TabIndex        =   18
            Top             =   780
            Width           =   375
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "containing"
            Height          =   270
            Left            =   3480
            TabIndex        =   15
            Top             =   300
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "to"
            Height          =   375
            Left            =   2520
            TabIndex        =   13
            Top             =   300
            Width           =   375
         End
         Begin VB.Label Label1 
            Caption         =   "Show only intervals from"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   300
            Width           =   1815
         End
      End
      Begin VB.CommandButton btnCopyCuttings 
         Caption         =   "&Copy"
         Height          =   375
         Left            =   10410
         TabIndex        =   5
         Top             =   1515
         Width           =   1545
      End
      Begin VB.CommandButton btnAddCuttings 
         Caption         =   "&Add New..."
         Height          =   375
         Left            =   10410
         TabIndex        =   2
         Top             =   195
         Width           =   1545
      End
      Begin VB.CommandButton btnEditCuttings 
         Caption         =   "&Edit..."
         Height          =   375
         Left            =   10410
         TabIndex        =   3
         Top             =   645
         Width           =   1545
      End
      Begin VB.CommandButton btnDeleteCuttings 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   10410
         TabIndex        =   4
         Top             =   1080
         Width           =   1545
      End
   End
End
Attribute VB_Name = "frmCuttingsHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 9
Option Explicit

#If False Then
   Dim index
   Dim value
   Dim ID
#End If

' frmCuttingsHeader

'Public sReportText As String                 'used in frmMorningreport
Public Retval As Integer
Public bEditOK As Boolean
Private Const MAXTABS = 6
Private Const TBWIDTH1 = 7455
Private Const TBWIDTH2 = 8535
Private Const NOLITHTEXT = "<no lithologies>"
Private Const ANYLITHTEXT = "<any lithology>"
Private Const ANYQUALTEXT = "<any qualifier>"
Private Const NODESCRIPTIONTEXT = ""
Private Const NOFLUORESCENCETEXT = ""
Private Const ASABOVETEXT = "as above"

Dim sTopDepth As String, sBottomDepth As String
Private CancelOK As Boolean
Private bAllowEditing As Boolean            ' This form is used for editing (not just display)
Private dDate As Date                       ' Date of current cutting
Private lCurrentInterval As String          ' Current cutting sequence
Private OldPC As Integer                    ' work variable for refreshing litho %
Private bFirstTime As Boolean               ' = not(any existing cuttings)
Private iNTabs As Integer                   ' Number of tabs for this cutting
Private bEditTab As Boolean                 ' Are we editing a lith tab?
Private bLithologyNeedsValidation As Boolean ' Has the current lithology has been changed?
Private bCurrentlyValidating As Boolean     ' Are we currently validating a tab?
Private bIgnoreRowChange As Boolean         ' Should the dbg RowChange be ignored?
Private bIgnoreAutoTextClick As Boolean     ' Should the autotext check be ignored?
Private bIgnoreUpdates As Boolean           ' Should general updates be allowed?
Private bNewQuery As Boolean                ' There is a new query ready to be activated
Private bFirstGotFocus As Boolean           ' Has the form had the focus before?
Private bForcingAddCutting As Boolean       ' Are we forcing the user to add a cutting?
Private bShows As Boolean                   ' Are we accessing this form from the Shows form.
Private sOldSql As String                   ' sql command for cuttings record source
Private lFlagCount As Long

Private Q1 As String, Q2 As String, Q3 As String    ' These are the strings relating to
Private Q4 As String, Q5 As String, Q6 As String    ' the last valid query
Private Q7 As String, Q8 As String, Q9 As String

Dim sShows As TrueDBGrid80.Style
Dim sFlagged As TrueDBGrid80.Style

Dim cFirstRow As Variant                        'current first visible grid row
Dim cLeftCol As Integer                         'current leftmost grid column


Dim rs_Cuttings As ADODB.Recordset, rs_Lithologies As ADODB.Recordset
Dim rs_clone As ADODB.Recordset
Public rsFound As ADODB.Recordset 'Automatic abbreviation filler
Dim rsLitho_Dictionary As ADODB.Recordset

Dim ThisModule As String
Dim DataChanged As Boolean
Dim iCurrentLith As Integer

Dim xLith(5) As XArrayDB
Dim xLithQual(5) As XArrayDB
Dim xQLith As XArrayDB
Dim xQQual As XArrayDB

'Units of Measure conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSQL_Head As String
    Dim sSQL_Lith As String
    Dim sSQL_Shape As String
    Dim sParentFilter As String
    Dim i As Integer


    On Error GoTo err_handler

    ' The following 3 sql statements form a hierarchical recordset to hold
    ' cuttings intervals with their associated lithologies:-
    '
    sSQL_Head = "SELECT CDAuto,HoleID,Int_Date,Sample_Interval,Interval_Top_Depth,Interval_Bottom_Depth, " _
        & "     Calcimetry_Ca,Calcimetry_mg,QFT,Comments,Summary, L.LLSourceId, D.SourceId " _
        & " FROM (Cuttings_Description_Header_Table CDH " _
        & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on CDH.CDAuto = L.LLSourceId) " _
        & " Left Join (Select Distinct SourceId from Linked_Docs) D on CDH.CDAuto = D.SourceId " _
        & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)

    'build parent hole filter to make top-hole data visible (& read only!)
    sParentFilter = ""
    If UBound(ParentHoles, 2) > 0 Then
        For i = 1 To UBound(ParentHoles, 2)
            sParentFilter = sParentFilter _
                & " OR (HoleID = " & SqlChar(ParentHoles(1, i)) _
                & " AND Interval_Bottom_Depth <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i))) & ") "
        Next
    End If

    sSQL_Head = sSQL_Head & sParentFilter _
        & "ORDER BY Interval_Top_Depth " '_


    sSQL_Lith = "SELECT CLAuto,CDAuto,Seq,Lithology,Lithology_PC,Lithology_Qualifier,Descriptions, " _
        & "     Fluorescence,Fluorescence_PC,Use_for_Report " _
        & " FROM Cuttings_Lithology_Table CL " _
        & " ORDER BY  Seq "

    sSQL_Shape = "SHAPE {" & sSQL_Head & "} AS Cuttings " _
        & "APPEND ({" & sSQL_Lith & "} AS Lithologies " _
        & "RELATE CDAuto to CDAuto) AS Lithologies "
    
    Set rs_Cuttings = Nothing
    Set rs_Cuttings = New ADODB.Recordset
    rs_Cuttings.CursorLocation = adUseClient
    RWEB_Open
    rs_Cuttings.open sSQL_Shape, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
    Set rs_Cuttings.ActiveConnection = Nothing
    rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
   RWEB_Close
  
    'used to set row style in grid
    Set rs_clone = New ADODB.Recordset
    Set rs_clone = rs_Cuttings.Clone
    
    
exit_sub:
   RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
    
End Sub

Private Sub AddReportIndication()
    frmAddIndicator.Initialise
    frmAddIndicator.timAddIndicator.Enabled = True
    frmAddIndicator.Show vbModal
End Sub

Private Sub AddTabDisableControls(b As Boolean)
    ' Enables/Disables controls when Add Tab is
    ' pressed
    ' TRUE = adding tab
    ' FALSE = allow all controls
    Dim bTF As Boolean
    Dim OldbTF As Boolean
    Dim i As Integer
    Dim bRangeok As Boolean

    On Error GoTo err_handler

    bTF = Not (b)
    frameCuttings.Enabled = bTF
    frameQuery.Enabled = bTF

    ' The following are always off if editing isn't allowed
    If (Not bAllowEditing) Then
        OldbTF = bTF
        bTF = False
    End If
    If rs_Cuttings.RecordCount > 0 Then
        bRangeok = Current.Well.HoleID = rs_Cuttings!HoleID
    Else
        bRangeok = False
    End If
    'btnAddCuttings.Enabled = IIf(bTF, bTF And bWriteOK AND modMain.blnWriteCuttings And bRangeok, bTF)
    btnAddCuttings.Enabled = IIf(bTF, bTF And bWriteOK And modMain.blnWriteCuttings, bTF)
    btnEditCuttings.Enabled = bTF And bRangeok
    btnDeleteCuttings.Enabled = bTF And bRangeok
    btnCopyCuttings.Enabled = bTF And bWriteOK And modMain.blnWriteCuttings
    btnAddLith.Enabled = bTF And bWriteOK And modMain.blnWriteCuttings And bRangeok
    btnDeleteLith.Enabled = bTF And bWriteOK And modMain.blnWriteCuttings And bRangeok
    btnClearFlags.Enabled = IIf(bTF, bTF And bWriteOK And modMain.blnWriteCuttings, bTF)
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
    'cmbQQual.Enabled = bTF
    'cmbQLith.Enabled = bTF
    dbQQual.Enabled = bTF
    dbQLith.Enabled = bTF

    cmbQPCOperator.Enabled = bTF
    cmbQPC.Enabled = bTF

    dbgCuttings.Enabled = bTF

    btnOK.Enabled = bTF

    bEditTab = b

    For i = 0 To iNTabs - 1
        tabLithology.TabEnabled(i) = bTF
    Next

    ' If there are no cuttings, then disable a few buttons
    If rs_Cuttings.EOF Then
      SetupCuttingsButtons
    End If

exit_sub:
    Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".AddTabDisableControls"
  Resume exit_sub

End Sub

Private Sub DoBatchUpdate()

    On Error GoTo err_handler

    If bWriteOK And modMain.blnWriteCuttings And DataChanged Then
        RWEB_Open
        
        Set rs_Lithologies.ActiveConnection = cnRweb
        rs_Lithologies.UpdateBatch
        Set rs_Lithologies.ActiveConnection = Nothing
        
        Set rs_Cuttings.ActiveConnection = cnRweb
        rs_Cuttings.UpdateBatch
        
        Set rs_Cuttings.ActiveConnection = Nothing
        RWEB_Close
        DataChanged = False


    End If

exit_sub:
    Exit Sub

err_handler:
      LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
      Resume exit_sub
    
End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim bm As Variant
    Dim X As Variant




    On Error GoTo err_handler
    ThisModule = Me.Name & ".GetUserData"

    '   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)


    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rs_Cuttings.Bookmark
        On Error GoTo err_handler

        rs_Cuttings.AbsolutePosition = index

        Select Case Col
            Case 0
                GetUserData = rs_Cuttings.Fields("HoleId").value
            Case 1
              Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 2
              Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case 3
                GetUserData = rs_Cuttings.Fields("Summary").value
            Case 4
                GetUserData = rs_Cuttings.Fields("Calcimetry_Ca").value
            Case 5
                GetUserData = rs_Cuttings.Fields("Calcimetry_mg").value
            Case 6
                GetUserData = rs_Cuttings.Fields("Comments").value
            Case 7
                GetUserData = GetHoleType(rs_Cuttings.Fields("HoleId").value)
            Case Else
                'this should not have happened!
        End Select

        On Error Resume Next
        rs_Cuttings.Bookmark = bm

    End If

exit_function:
    Exit Function

err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume Next
  
End Function


Private Sub HandleAutoText(txtbox As Control)
    Dim iCursor As Integer, iOffset As Integer
    Dim cThisChar As String
    Dim sMacro As String
    Dim sExpansion As String
    Dim bFoundEntry As Boolean

    On Error GoTo err_handler


    '   Dim rsFound As DAO.Recordset
    '   Dim sSQL As String, sExpansion As String

    ' Given a textbox control, this Sub finds the last potential shortcut, searches for it in
    '   the AutoText recordset, and replaces the shortcut with it's expansion

    ' Pick up the potential shortcut by finding the preceding whitespace
    iCursor = txtbox.SelStart
    If iCursor = 0 Then Exit Sub

    iOffset = 0
    cThisChar = Mid$(txtbox.Text, iCursor - iOffset, 1)
    '    While (((iCursor - iOffset) > 0) And (cThisChar <> " "))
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
        ' sSQL = "SELECT * FROM ShortCut_Table WHERE [Shortcut] = " & SqlChar(sMacro)
        ' Set rsFound = dbAutoText.OpenRecordset(sSQL, dbOpenForwardOnly)

        rsFound.Filter = "Shortcut =" & SqlChar(sMacro)

        If rsFound.RecordCount > 0 Then
            bFoundEntry = False

            'Perform case sensitive check
            Do While Not rsFound.EOF
               If (sMacro = rsFound.Fields("Shortcut").value) Then
                  sExpansion = rsFound.Fields("Expansion").value
                             
                  ' We've found the first(only) occurence, get outta here!
                  bFoundEntry = True
                  Exit Do
               End If      ' right case
               rsFound.MoveNext
            Loop

            'No case in-sensitive check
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

        End If 'Found a match

        '       rsFound.Close
        '       Set rsFound = Nothing

    End If      ' string is suitable



exit_sub:
    On Error Resume Next
    rsFound.Filter = ""
    On Error GoTo 0
    Exit Sub

err_handler:
  ThisModule = Me.Name & ".HandleAutoText"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub

End Sub


Public Sub Initialise(bEdit As Boolean, bShows As Boolean, Optional RecordId As String = "")
    ' bEdit = TRUE ;    Allow cuttings/liths to be edited
    ' bEdit = FALSE;    Don't allow cuttings/liths to be edited
    '                   (when adding to reports, for instance)
    ' bShows = TRUE if being called by the ShowsAE form.

    'Dim sSQL As String
    'Dim iWidth As Integer
    Dim i As Integer
    Dim icount As Integer, iLoop As Integer
    Dim sMsg As String
    Dim X As Long
    Dim cItem As TrueDBGrid80.ValueItem
    Dim sFilter As String
Dim vDepth As Variant
    Dim dTopDepth As Double, dBottomDepth As Double, dTopDepthOrig As Double, dBottomDepthOrig As Double
    Dim dTempPrevTopDepth As Double
    Dim bTopOutsideRange As Boolean
    Dim bBottomOutsideRange As Boolean
    On Error GoTo err_handler

    '  initialise tdbgrid settings
    MaxRow = 0
    MaxCol = 8
    Retval = vbOK
    bBottomOutsideRange = False
    bTopOutsideRange = False
    ' Set Cuttings Frame properties
    frameCuttings.Caption = "Cuttings Lithology"

    If bEdit Then
        frameCuttings.ForeColor = &H12&
        '   sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
        '     & "WHERE [Well Sequence]=" & Str$(WellID) _
        '     & " ORDER BY Interval_Top_Depth"
        rs_Cuttings.Filter = ""

    Else                            'bEdit false
        If Not bShows Then          'bshows false
            frameCuttings.ForeColor = &HFF&

            vDepth = cu.storeY("Cuttings_Description_Header_Table", _
              "Interval_Top_Depth", frmIntervalAE.txtInt(1).Text)
            'sTopDepth = Format(vDepth, "0.00")
            sTopDepth = vDepth
            vDepth = cu.storeY("Cuttings_Description_Header_Table", _
              "Interval_Bottom_Depth", frmIntervalAE.txtInt(2).Text)
            'sBottomDepth = Format(vDepth, "0.00")
            sBottomDepth = vDepth

            'sSql = "SELECT Cuttings_Description_Header_Table.* " _
            '         & " From Cuttings_Description_Header_Table" _
            '         & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ") AND " _
            '         & " ((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ") AND " _
            '         & " ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & "))" _
            '         & " ORDER BY Cuttings_Description_Header_Table.Interval_Top_Depth," _
            '         & " Cuttings_Description_Header_Table.Interval_Bottom_Depth"
            'sOldSql = sSql
            'Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
            'On Error Resume Next
            'rs_Cuttings.MoveLast
            '--------------------------------------------------------------
            'This code tries to better retreive the correct interval - Modified by PB and ROB 08/03/2006
            dTopDepth = CDbl(sTopDepth)
            dBottomDepth = CDbl(sBottomDepth)
            dTopDepthOrig = dTopDepth           'Preserve the original interval depths here for testing later
            dBottomDepthOrig = dBottomDepth
            iLoop = 1
            Do While Not rs_Cuttings.EOF    'Loops through the recordset until it finds the interval
                If dTopDepth - rs_Cuttings.Fields("Interval_Top_Depth").value <= 0 Then
                    'Found the interval to be less than or equal to required value
                    'Now test if it is equal to it.
                    If dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value Then
                        dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value '- 0.1
                        sTopDepth = Str(dTopDepth)
                        Exit Do
                    Else
                        'It must be less than the required value so move back one record.
                        rs_Cuttings.MovePrevious
                        If Not rs_Cuttings.BOF Then
                            'We've found the top of the starting interval
                            dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value '- 0.1
                            sTopDepth = Str(dTopDepth)
                        Else
                            'We're at the first record still
                            rs_Cuttings.MoveFirst
                            dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value '- 0.1
                            sTopDepth = Str(dTopDepth)
                        End If
                        Exit Do
                    End If
                Else
                    'making sure the last value of the recordset is used if not assigned above.
                    dTempPrevTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value
                    rs_Cuttings.MoveNext
                    If rs_Cuttings.EOF Then sTopDepth = dTempPrevTopDepth
                    iLoop = iLoop + 1
                End If
            Loop
            'rs_Cuttings.MoveFirst
            If rs_Cuttings.EOF Then
               If Not rs_Cuttings.RecordCount = 0 Then
                    rs_Cuttings.MovePrevious
                    dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value
                Else
                    dBottomDepth = 0
                End If
            End If
            iLoop = 1
            Do While Not rs_Cuttings.EOF
                If dBottomDepth - rs_Cuttings.Fields("Interval_Bottom_Depth").value <= rs_Cuttings.Fields("Sample_Interval").value Then
                    'Found the interval to be less than or equal to required value
                    'Now test if it is equal to it.
                    If dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value Then
                        dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value
                        sBottomDepth = Str(dBottomDepth)
                        Exit Do
                    Else
                        'It must be less than the required value so move forward one record.
                        If Not rs_Cuttings.EOF Then
                            If iLoop <> 1 Then  'Its found the bottom value in the first record therefore stay on the first record.
                                rs_Cuttings.MoveNext
                                If Not (rs_Cuttings.BOF Or rs_Cuttings.EOF) Then
                                    dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value '+ 0.1
                                    sBottomDepth = Str(dBottomDepth)
                                Else
                                    rs_Cuttings.MoveFirst
                                    dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value '+ 0.1
                                    sBottomDepth = Str(dBottomDepth)
                                End If
                            Else
                                dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value '+ 0.1
                                sBottomDepth = Str(dBottomDepth)
                            End If
                            Exit Do
                        End If
                    End If
                Else
                    rs_Cuttings.MoveNext
                    iLoop = iLoop + 1
                End If
            Loop
            ' Here we are testing the conditions against the original interval values.
            If dBottomDepthOrig < (dTopDepth - 0.5) Then bBottomOutsideRange = True
            If dBottomDepthOrig > (dBottomDepth + 0.5) Then bBottomOutsideRange = True
            If dTopDepthOrig > (dBottomDepth + 0.5) Then bTopOutsideRange = True
            If dTopDepthOrig < (dTopDepth - 0.5) Then bTopOutsideRange = True
            
            
            rs_Cuttings.MoveFirst
           '----------------------------------------------------------------
            sFilter = "Interval_Top_Depth >= " & CStr(CDbl(sTopDepth) - 0.5) _
              & " AND Interval_Bottom_Depth <= " & CStr(CDbl(sBottomDepth) + 0.5)

            rs_Cuttings.Filter = sFilter

            'On Error GoTo err_handler
            If rs_Cuttings.RecordCount = 0 Or (bTopOutsideRange And bBottomOutsideRange) Then
                sMsg = MsgBox("No records between " & frmIntervalAE.txtInt(1).Text & _
                        " and " & frmIntervalAE.txtInt(2).Text & vbCrLf _
                        & " Use All Records and continue? ", vbInformation + vbYesNo, "No Data")
                If sMsg = vbYes Then
                    ' sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
                    '         & "WHERE [Well Sequence]=" & Str$(WellID) _
                    '         & " ORDER BY Interval_Top_Depth"
                    ' Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
                    rs_Cuttings.Filter = ""
                Else
                    Retval = vbCancel
                    Exit Sub
                End If
            End If
            ' Debug.Print sSQL
            X = rs_Cuttings.RecordCount

        Else                    'bshows = true
            frameCuttings.ForeColor = &HFF&
            bShows = True

            vDepth = cu.storeY("Cuttings_Description_Header_Table", _
              "Interval_Top_Depth", frmShowsAE.txtTopDepth.Text)
            'sTopDepth = Format(vDepth, "0.00")
            sTopDepth = vDepth
            vDepth = cu.storeY("Cuttings_Description_Header_Table", _
              "Interval_Bottom_Depth", frmShowsAE.txtBottomDepth.Text)
            'sBottomDepth = Format(vDepth, "0.00")
            sBottomDepth = vDepth

            ' sSql = "SELECT Cuttings_Description_Header_Table.* " _
            '         & "From Cuttings_Description_Header_Table" _
            '         & "WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ") AND " _
            '         & "((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ") AND " _
            '         & "((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & "))" _
            '         & "ORDER BY Cuttings_Description_Header_Table.Interval_Top_Depth," _
            '         & "Cuttings_Description_Header_Table.Interval_Bottom_Depth"
            ' sOldSql = sSql
            '--------------------------------------------------------------
            'This code tries to better retreive the correct interval - Modified by PB and ROB 08/03/2006
            dTopDepth = CDbl(sTopDepth)
            dBottomDepth = CDbl(sBottomDepth)
            dTopDepthOrig = dTopDepth           'Preserve the original interval depths here for testing later
            dBottomDepthOrig = dBottomDepth
            iLoop = 1
            Do While Not rs_Cuttings.EOF    'Loops through the recordset until it finds the interval
                If dTopDepth - rs_Cuttings.Fields("Interval_Top_Depth").value <= 0 Then
                    'Found the interval to be less than or equal to required value
                    'Now test if it is equal to it.
                    If dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value Then
                        dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value '- 0.1
                        sTopDepth = Str(dTopDepth)
                        Exit Do
                    Else
                        'It must be less than the required value so move back one record.
                        rs_Cuttings.MovePrevious
                        If Not rs_Cuttings.BOF Then
                            'We've found the top of the starting interval
                            dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value '- 0.1
                            sTopDepth = Str(dTopDepth)
                        Else
                            'We're at the first record still
                            rs_Cuttings.MoveFirst
                            dTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value '- 0.1
                            sTopDepth = Str(dTopDepth)
                        End If
                        Exit Do
                    End If
                Else
                    'making sure the last value of the recordset is used if not assigned above.
                    dTempPrevTopDepth = rs_Cuttings.Fields("Interval_Top_Depth").value
                    rs_Cuttings.MoveNext
                    If rs_Cuttings.EOF Then sTopDepth = dTempPrevTopDepth
                    iLoop = iLoop + 1
                End If
            Loop
            'rs_Cuttings.MoveFirst
            If rs_Cuttings.EOF Then
               If Not rs_Cuttings.RecordCount = 0 Then
                    rs_Cuttings.MovePrevious
                    dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value
                Else
                    dBottomDepth = 0
                End If
            End If
            iLoop = 1
            Do While Not rs_Cuttings.EOF
                If dBottomDepth - rs_Cuttings.Fields("Interval_Bottom_Depth").value <= rs_Cuttings.Fields("Sample_Interval").value Then
                    'Found the interval to be less than or equal to required value
                    'Now test if it is equal to it.
                    If dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value Then
                        dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value
                        sBottomDepth = Str(dBottomDepth)
                        Exit Do
                    Else
                        'It must be less than the required value so move forward one record.
                        If Not rs_Cuttings.EOF Then
                            If iLoop <> 1 Then  'Its found the bottom value in the first record therefore stay on the first record.
                                rs_Cuttings.MoveNext
                                If Not (rs_Cuttings.BOF Or rs_Cuttings.EOF) Then
                                    dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value '+ 0.1
                                    sBottomDepth = Str(dBottomDepth)
                                Else
                                    rs_Cuttings.MoveFirst
                                    dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value '+ 0.1
                                    sBottomDepth = Str(dBottomDepth)
                                End If
                            Else
                                dBottomDepth = rs_Cuttings.Fields("Interval_Bottom_Depth").value '+ 0.1
                                sBottomDepth = Str(dBottomDepth)
                            End If
                            Exit Do
                        End If
                    End If
                Else
                    rs_Cuttings.MoveNext
                    iLoop = iLoop + 1
                End If
            Loop
            ' Here we are testing the conditions against the original interval values.
            If dBottomDepthOrig < (dTopDepth - 0.5) Then bBottomOutsideRange = True
            If dBottomDepthOrig > (dBottomDepth + 0.5) Then bBottomOutsideRange = True
            If dTopDepthOrig > (dBottomDepth + 0.5) Then bTopOutsideRange = True
            If dTopDepthOrig < (dTopDepth - 0.5) Then bTopOutsideRange = True
            '----------------------------------------------------------------
            sFilter = "Interval_Top_Depth >= " & CStr(CDbl(sTopDepth) - 0.5) _
              & " AND Interval_Bottom_Depth <= " & CStr(CDbl(sBottomDepth) + 0.5)

            rs_Cuttings.Filter = sFilter

            'On Error GoTo err_handler
            If rs_Cuttings.RecordCount = 0 Or (bTopOutsideRange And bBottomOutsideRange) Then
                sMsg = MsgBox("No records between " & frmIntervalAE.txtInt(1).Text & _
                        " and " & frmIntervalAE.txtInt(2).Text & vbCrLf _
                        & " Use All Records and continue? ", vbInformation + vbYesNo, "No Data")
                If sMsg = vbYes Then
                    ' sSql = "SELECT * FROM Cuttings_Description_Header_Table " _
                    '         & "WHERE [Well Sequence]=" & Str$(WellID) _
                    '         & " ORDER BY Interval_Top_Depth"
                    ' Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
                    rs_Cuttings.Filter = ""
                Else
                    Retval = vbCancel
                    Exit Sub
                End If
            End If

        End If

    End If

    MaxRow = rs_Cuttings.RecordCount
    MaxCol = 13
    dbgCuttings.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Cuttings.MoveFirst
            rs_Cuttings.Find "CDAuto = " & SqlChar(RecordId), , adSearchForward
            If rs_Cuttings.EOF Then rs_Cuttings.MoveLast
        Else
            rs_Cuttings.MoveLast
        End If
        
        Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
        rs_Lithologies.Properties("Update Criteria") = adCriteriaKey
        dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
    
    End If
    If rs_Cuttings.RecordCount = 0 And bShows Then
        i = MsgBox("No Data for Selected Interval.", vbOKOnly + vbInformation, "No Data")
        Exit Sub
    End If
    
    If (rs_Cuttings.RecordCount = 0) Then
        bFirstTime = True
    Else
        ' Move to deepest cutting
        ' rs_Cuttings.MoveLast
        icount = rs_Cuttings.RecordCount
        If bEdit Or bShows Then
            frameCuttings.Caption = "Cuttings Lithology - " & icount & " Record(s)"
        Else
            frameCuttings.Caption = "Filtered Cuttings Lithology - " & icount & " Record(s)"
        End If
      ' HighLightCurrentGridRow
    End If
    SetupCuttingsButtons
    
    tabLithology.Tabs = 6
    
   ' dbgCuttings.Rebind
   ' dbgCuttings.Refresh
    
    ' Setup all lithology tabs
    For i = 0 To MAXTABS - 1
        'cmblith(i).Clear
        InitGridCombo dbLith(i)
        'cmbLithQual(i).Clear
        InitGridCombo dbLithQual(i)
        
        cmbPC(i).Clear
        cmbFluorescencePc(i).Clear                      ' Added By PB on the 23/7/97
    '   Call SetupLithologyCombo(cmblith(i))
    '   Call SetupLithQualCombo(cmbLithQual(i))
    '   cmbPC(i).AddItem "Total"
        
        Call SetupPCCombo(cmbPC(i))
        Call SetupFluorescencePC(cmbFluorescencePc(i))  ' Added By PB on the 23/7/97
        
        ' ** BUGFIX **
        ' Ensure that all tabs aren't invisible
        If i = 0 Then
            tabLithology.TabVisible(0) = True
        Else
            tabLithology.TabVisible(i) = False
        End If
    Next i
    
    InitGridCombo dbQLith
    InitGridCombo dbQQual
    
    'Enable for filtering
    dbQLith.AllowUpdate = True
    dbQQual.AllowUpdate = True
    
 '  setup lithology combos
 '  filter on lithology
    rsLitho_Dictionary.Filter = "Litho_Type_Id = 4 or Litho_Type_Id = 40 or Litho_Type_Id = 48"
    'For i = 0 To MAXTABS - 1
    '   rsLitho_Dictionary.MoveFirst
    '   cmblith(i).Column() = rsLitho_Dictionary.GetRows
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
 '  Call SetupLithologyCombo(cmbQLith)
 '  Call SetupLithQualCombo(cmbQQual)
    Call SetupPCCombo(cmbQPC)
    Call SetupPCCombo(cmbQpc2)
    cmbQPCOperator.Clear
    cmbQPCOperator2.Clear
    cmbSelectFlag.Clear
    cmbSelectFlag.AddItem "Yes"
    cmbSelectFlag.AddItem "No"
    cmbSelectFlag.Text = "No"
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
    Q3 = ANYQUALTEXT 'cmbQQual.Text
    Q4 = ANYLITHTEXT 'cmbQLith.Text
    Q5 = cmbQPCOperator.Text
    Q6 = cmbQPC.Text
    Q7 = cmbQPCOperator2.Text
    Q8 = cmbQpc2.Text
    Q9 = cmbSelectFlag.Text
    
  ' Initialise Booleans
    bAllowEditing = bEdit
    bEditTab = False
    bLithologyNeedsValidation = False
    bCurrentlyValidating = False
    bIgnoreRowChange = False
    bIgnoreAutoTextClick = False
    bIgnoreUpdates = False
    bFirstGotFocus = False
    bForcingAddCutting = False
    
    AddTabDisableControls (False)
    
    If Not bEdit Then
        btnAutoAdd.Visible = True
        btnViewAbbs.Visible = False
    Else
        btnAutoAdd.Visible = False
        btnViewAbbs.Visible = True
    End If
    
'   rsLitho_Dictionary.Close
'   Set rsLitho_Dictionary = Nothing
    
    
    UpdateLithologies
    
    
    
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".Initialise"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
    
End Sub



Private Function QAppend(sExisting As String, sAdd As String) As String
      On Error GoTo err_handler
      ThisModule = Me.Name & ".QAppend"
      
    ' Used to make up the query string, adding the word AND
    ' as appropriate

    If (Len(sExisting) > 0) Then
        QAppend = sExisting & " AND "
    End If
    QAppend = QAppend & sAdd
    
exit_sub:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Function






Private Sub SetupCuttingsButtons()
  
    On Error GoTo err_handler
    ThisModule = Me.Name & ".SetupCuttingsButtons"
    
    If rs_Cuttings.RecordCount = 0 Then
      ' No cuttings
        btnDeleteCuttings.Enabled = False
        btnCopyCuttings.Enabled = False
        btnEditCuttings.Enabled = False
        btnAddLith.Enabled = False
        btnDeleteLith.Enabled = False
    Else
      ' Some cuttings
        If bAllowEditing Then
            bEditOK = bWriteOK And modMain.blnWriteCuttings And Current.Well.HoleID = rs_Cuttings!HoleID
            btnDeleteCuttings.Enabled = bEditOK
            btnCopyCuttings.Enabled = bWriteOK And modMain.blnWriteCuttings
            btnEditCuttings.Enabled = True 'bEditOK   'Enable for View access
                        
          ' Set editing properties here
            btnAddLith.Enabled = bEditOK         'Check if max tabs reached!
            btnDeleteLith.Enabled = bEditOK
            
                      
        Else
            btnDeleteCuttings.Enabled = False
            btnCopyCuttings.Enabled = False
            btnEditCuttings.Enabled = True 'False  'Enable for View access
            btnAddLith.Enabled = False
            btnDeleteLith.Enabled = False
            If bShows Then
                btnAutoAdd.Enabled = False 'True 'False
                btnAutoAdd.Visible = False 'True 'False
            Else
                btnAutoAdd.Visible = True 'False 'True
                btnAutoAdd.Enabled = True 'False 'True
            End If
        End If
    End If
    
    
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
        
End Sub

Private Sub SetupPCCombo(c As Control)
    
    On Error GoTo err_handler
    
    With c
        .AddItem "Total"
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
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetupPCCombo"
  Resume exit_sub
    
End Sub

Private Sub SetupLithTabs()
    
    On Error GoTo err_handler
    
    
    Dim i As Integer
    Dim j As Integer
    Dim N As Integer
    Dim iPCSum As Integer
    Dim sQual As String
    Dim sQualifier As String
    Dim lBackColour As Long
    Dim bLocked As Boolean
    Dim lFlagCount As Long
     
    
    ' Sets up the lithology tabs from the
    ' data control.  Assume the data control
    ' recordset holds all relevant lithologies,
    ' and only the first MAXTABS are relevant (!)
    
    ' Move to the first lithology
     On Error Resume Next
     rs_Lithologies.MoveFirst
     On Error GoTo err_handler
   
    bEditOK = bWriteOK And modMain.blnWriteCuttings And Current.Well.HoleID = rs_Cuttings!HoleID
   
    i = 0
    iPCSum = 0
    lFlagCount = 0
    If rs_Lithologies.RecordCount > 0 Then
        ' Some lithologies to display
        'dsLithologies.Recordset.RecordCount
         rs_Lithologies.MoveFirst
         
'        Debug.Print rs_Lithologies.RecordCount
         
'        tabNoLithologies.Visible = False
'        tabLithology.Visible = True
    Else
        ' No lithologies to display
        NoLithologiestoDisplay
        Exit Sub
    End If
    
    ' Now fill the lithology tabs
    tabNoLithologies.Visible = True
    tabLithology.Visible = False
    i = 0
    Do While (Not (rs_Lithologies.EOF) And (i < MAXTABS))
        tabLithology.TabVisible(i) = True
      tabLithology.TabEnabled(i) = True
        
        If (i <> rs_Lithologies.Fields("Seq").value - 1) Then
            rs_Lithologies.Fields("Seq").value = i + 1
            rs_Lithologies.Update
            
            RWEB_Open
            Set rs_Lithologies.ActiveConnection = cnRweb

            rs_Lithologies.UpdateBatch
            Set rs_Lithologies.ActiveConnection = Nothing
            RWEB_Close
        End If
        
        xLith(i)(0, 0) = ""
        If Not IsNull(rs_Lithologies.Fields("Lithology").value) Then
            xLith(i)(0, 0) = rs_Lithologies.Fields("Lithology").value
        End If
        dbLith(i).ReBind
        
        'cmblith(i).ListIndex = -1
        'If Not IsNull(rs_Lithologies![Lithology]) Then
        '  For n = 0 To cmblith(i).ListCount - 1
        '    If cmblith(i).Column(2, n) = rs_Lithologies![Lithology] Then
        '      cmblith(i).ListIndex = n
        '      Exit For
        '    End If
        '  Next
        'End If
        
        xLithQual(i)(0, 0) = ""
        If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").value) Then
            xLithQual(i)(0, 0) = rs_Lithologies.Fields("Lithology_Qualifier").value
        End If
        dbLithQual(i).ReBind
        
        'sQual = ""
        'cmbLithQual(i).ListIndex = -1
        'If Not IsNull(rs_Lithologies!Lithology_Qualifier) Then
        '  For n = 0 To cmbLithQual(i).ListCount - 1
        '    If cmbLithQual(i).Column(2, n) = rs_Lithologies!Lithology_Qualifier Then
        '      cmbLithQual(i).ListIndex = n
        '      Exit For
        '    End If
        '  Next
        'End If
        
     
        If Not IsNull(rs_Lithologies!Lithology_PC) Then
          cmbPC(i).Text = rs_Lithologies!Lithology_PC
        End If
        
      ' cmbLith(i).Text = rs_Lithologies.Fields("Lithology").Value
      ' cmbLithQual(i).Text = "" & rs_Lithologies.Fields("Lithology_Qualifier").Value
      ' SetCbo cmblith(i), rs_Lithologies.Fields("Lithology").Value
      ' SetCbo cmbLithQual(i), rs_Lithologies.Fields("Lithology_Qualifier").Value
        
        If rs_Lithologies.Fields("Fluorescence_PC").value = 0.1 Then
            cmbFluorescencePc(i).Text = "Trace"
        ElseIf rs_Lithologies.Fields("Fluorescence_PC").value = -1 Then
            cmbFluorescencePc(i).Text = "Nil Dir"
        Else
          If Not IsNull(rs_Lithologies.Fields("Fluorescence_PC").value) Then
            cmbFluorescencePc(i).Text = rs_Lithologies.Fields("Fluorescence_PC").value
          End If
        End If
        iPCSum = iPCSum + rs_Lithologies.Fields("Lithology_PC").value
        chkUseDescription(i).value = rs_Lithologies.Fields("Use_for_Report").value
        If rs_Lithologies.Fields("Use_for_Report").value <> 0 Then
          lFlagCount = lFlagCount + 1
        End If
        
        UpdateTabCaption i
        
        txtDescription(i).Text = "" & rs_Lithologies.Fields("Descriptions").value
        txtFluorescence(i).Text = "" & rs_Lithologies.Fields("Fluorescence").value
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        SetTabStatus (i)
        If bAllowEditing Then
          ' Set editing properties here
            lBackColour = IIf(bEditOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
            bLocked = IIf(bEditOK, False, True)
            'cmbLithQual(i).BackColor = lBackColour
            'cmbLithQual(i).Locked = bLocked
            dbLithQual(i).Columns(0).BackColor = lBackColour
            dbLithQual(i).Columns(0).Locked = bLocked
            'cmblith(i).BackColor = lBackColour
            'cmblith(i).Locked = bLocked
            dbLith(i).Columns(0).BackColor = lBackColour
            dbLith(i).Columns(0).Locked = bLocked
            
            cmbPC(i).BackColor = lBackColour
            cmbPC(i).Locked = bLocked
            cmbFluorescencePc(i).BackColor = lBackColour
            cmbFluorescencePc(i).Locked = bLocked
            chkUseDescription(i).Enabled = bWriteOK And modMain.blnWriteCuttings
            chkAutoText(i).Enabled = bEditOK
            txtDescription(i).BackColor = lBackColour
            txtDescription(i).Locked = bLocked
            txtFluorescence(i).BackColor = lBackColour
            txtFluorescence(i).Locked = bLocked
            txtDescription(i).Width = TBWIDTH2
            txtFluorescence(i).Width = TBWIDTH2
            btnAddReport(i).Visible = False
            btnAddReportB(i).Visible = False
        Else
            chkAutoText(i).Enabled = bWriteOK And modMain.blnWriteCuttings
            chkUseDescription(i).Enabled = bWriteOK And modMain.blnWriteCuttings
            'cmblith(i).Enabled = False
            'cmbLithQual(i).Enabled = False
            dbLith(i).Enabled = False
            dbLithQual(i).Enabled = False
            
            cmbPC(i).Enabled = False
            cmbFluorescencePc(i).Enabled = False        'Modified by PB on the 23/7/97
            txtDescription(i).Locked = True
            txtFluorescence(i).Locked = True
            txtDescription(i).Width = TBWIDTH1
            txtFluorescence(i).Width = TBWIDTH1
            btnAddReport(i).Visible = True
            btnAddReportB(i).Visible = True
        End If
        i = i + 1
        rs_Lithologies.MoveNext
    Loop
    iNTabs = i
    ' Clear left-over tabs
    For i = iNTabs To MAXTABS - 1
    
    
      tabLithology.TabEnabled(i) = False
    
        'cmblith(i).Text = ""
        dbLith(i).Columns(0).value = ""
        'cmbLithQual(i).Text = ""
        dbLithQual(i).Columns(0).value = ""
        
        cmbPC(i).Text = ""
        cmbFluorescencePc(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        chkUseDescription(i).value = 0
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        tabLithology.TabVisible(i) = False
        If bAllowEditing Then
            txtDescription(i).Width = TBWIDTH2
            txtFluorescence(i).Width = TBWIDTH2
            btnAddReport(i).Visible = False
            btnAddReportB(i).Visible = False
        Else
            txtDescription(i).Width = TBWIDTH1
            txtFluorescence(i).Width = TBWIDTH1
            btnAddReport(i).Visible = True
            btnAddReportB(i).Visible = True
        End If
        
        
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
         chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
         btnAddReport(i).Enabled = False
         cmbFluorescencePc(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
         btnAddReportB(i).Enabled = False
        
    Next i
    If bAllowEditing Then
      btnAddLith.Enabled = bEditOK And rs_Lithologies.RecordCount < MAXTABS
      btnDeleteLith.Enabled = bEditOK And rs_Lithologies.RecordCount > 0
    End If
    
    UpdateSumTotal
    
    
    UpdateFlagCount
    tabLithology.Visible = True
    tabNoLithologies.Visible = False
    
exit_sub:
   Exit Sub
  
err_handler:
   ThisModule = Me.Name & ".SetupLithTabs"
   'LogError Me.Name, Me.dbgCuttings, ThisModule
   LogError Me.Name, Err.Description, ThisModule
   Resume exit_sub
         
End Sub
Private Sub UpdateFlagCount()
Dim rs As ADODB.Recordset
Dim sSql As String

   sSql = "SELECT COUNT(Use_for_Report) AS FlagCount " _
      & " FROM  Cuttings_Lithology_Table CL " _
      & " WHERE Use_for_Report <> 0 " _
      & " AND   CDAuto IN (SELECT CDAuto FROM Cuttings_Description_Header_Table CDH " _
      & "     WHERE HoleId = " & SqlChar(Current.Well.HoleID) & ")"
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   lFlagCount = 0
   If rs.RecordCount > 0 Then
      lFlagCount = rs.Fields("FlagCount").value
   End If
    
   ReleaseObject rs

    If lFlagCount = 0 Then
      lblFlagCount.Caption = "0 Flags Set"
    Else
      lblFlagCount.Caption = Trim(Str$(lFlagCount)) & " Flags Set"
    End If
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
        'cmblith(i).Text = ""
        dbLith(i).Columns(0).value = ""
        'cmbLithQual(i).Text = ""
        dbLithQual(i).Columns(0).value = ""
        
        cmbPC(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        btnAddReport(i).Visible = False
        btnAddReportB(i).Visible = False
    Next
    UpdateSumTotal
    UpdateFlagCount
    
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".NoLithologiestoDisplay"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub UpdateLithologies()
' Updates the lithology tabs

    

'   Dim lCurrentInterval As Long
'   Dim dDate As Date
'   Dim sSQL As String
    
    On Error GoTo err_handler
    

    If rs_Cuttings.RecordCount = 0 Then
      ' No cuttings or lithologies
        NoLithologiestoDisplay
        Exit Sub
    End If
    
    lCurrentInterval = rs_Cuttings.Fields("CDAuto").value
    dDate = rs_Cuttings.Fields("Int_Date").value
    
    
   'dsLithologies.DatabaseName = sDBPathName
   'sSql = "SELECT Cuttings_Lithology_Table.*," _
   '  & " Cuttings_Description_Header_Table.[Well Sequence]," _
   '  & " Cuttings_Description_Header_Table.CDAuto " _
   '  & " FROM Cuttings_Description_Header_Table " _
   '  & " INNER JOIN Cuttings_Lithology_Table ON " _
   '  & " Cuttings_Description_Header_Table.CDAuto = " _
   '  & " Cuttings_Lithology_Table.CDAuto " _
   '  & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence]) = " & WellID & ")" _
   '  & " AND ((Cuttings_Lithology_Table.CDAuto) = " & lCurrentInterval & "))" _
   '  & " ORDER BY  Cuttings_Lithology_Table.[Sequence]"

   'Set rs_Lithologies = db.OpenRecordset(sSql, dbOpenDynaset)
   

    
 ' dsLithologies.Refresh
 '  ") AND ([Date] = DateValue('" & dDate & "') ))" &
    
 '   On Error Resume Next
 '   rs_Lithologies.MoveLast
 '   On Error GoTo err_handler
    
    If (rs_Lithologies.RecordCount = 0) Then
'       No lithologies
'       tabNoLithologies.Visible = True
'       tabLithology.Visible = False
'       frameLithologies.Caption = "Lithology Tabs - No Intervals"
        btnDeleteLith.Enabled = False
       
       'For Debugging
        Dim i As Integer
        i = rs_Lithologies.RecordCount
        
    Else
'        Some lithologies
'        tabLithology.Visible = True
'        tabNoLithologies.Visible = False
'        frameLithologies.Caption = _
'            "Lithology Tabs for interval " & _
'            Str$(dsCuttings.Recordset.Fields("Interval_Top_Depth").Value) & _
'            " to " & Str$(dsCuttings.Recordset.Fields("Interval_Bottom_Depth").Value)
        If bAllowEditing And bWriteOK And modMain.blnWriteCuttings Then
            btnDeleteLith.Enabled = True
        Else
            btnDeleteLith.Enabled = False
        End If
'       SetupLithTabs
    End If
    
    SetupLithTabs
    ControlsChanged Me, False
    
   Call tabLithology_Click(tabLithology.Tab)
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".UpdateLithologies"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub


Private Sub UpdateSummaryField()
    ' Update the one-line summary field
    ' in the cuttings interval

    
    
    Dim s As String
    Dim L As Integer
    Dim bFirst As Boolean
    Dim SFL As String
    Dim sRep As String
    Dim bm As Variant
    Dim sLithQual As String
    Dim sLithology As String
    
    On Error GoTo err_handler
    
    If Not DataChanged Then Exit Sub
    
    If rs_Cuttings.BOF Or rs_Cuttings.EOF Then Exit Sub
    
    bm = rs_Cuttings.Bookmark
  ' Move to the first lithology
    On Error Resume Next
    rs_Lithologies.MoveFirst
    On Error GoTo err_handler
     
    If rs_Lithologies.RecordCount > 0 Then
    '    rs_lithologies.MoveFirst
        s = ""
        sRep = ""
        SFL = ""
        bFirst = True
        Do Until (rs_Lithologies.EOF)
            If Not (bFirst) Then
                s = s & ", "
            End If
            bFirst = False
            SFL = Str(rs_Lithologies("Fluorescence_PC").value)
            sRep = Str(rs_Lithologies("Use_for_Report").value)
            If SFL = Str(0.1) Then
                SFL = "Trace"
            Else
                SFL = SFL & "%"
            End If
            If sRep = 0 Then
                sRep = ""
            Else
                sRep = "* "
            End If
            If rs_Lithologies.Fields("Fluorescence_PC").value > 0 Then
                If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").value) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies!Lithology_Qualifier
                    s = s & sRep & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies!Lithology_PC)) _
                    & "%" & " (FL " & SFL & ")"
                Else
                   rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & sRep & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies!Lithology_PC)) _
                    & "%" & " (FL " & SFL & ")"
                End If
            Else
                 If Not IsNull(rs_Lithologies!Lithology_Qualifier) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies!Lithology_Qualifier
                    s = s & sRep & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies!Lithology_PC)) _
                    & "%"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & sRep & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies!Lithology_PC)) _
                    & "%"
                End If
            End If
            rs_Lithologies.MoveNext
            
        Loop
        
        rs_Lithologies.MoveFirst
        
    Else
        s = NOLITHTEXT
    End If
    
    If Not (rs_Cuttings.EOF) Then
        
    '   rs_Cuttings.Edit
        L = rs_Cuttings.Fields("Summary").DefinedSize
        If (Len(s) > L - 3) Then
            s = Left$(s, L - 3) & "..."
        End If
        
        rs_Cuttings.Fields("Summary").value = s
        rs_Cuttings.Update
          
  '     DataChanged = True
  '     rs_Cuttings.Bookmark = rs_Cuttings.LastModified
        
        dbgCuttings.RefetchRow (MakeBookmark(rs_Cuttings.AbsolutePosition))
   
        DoEvents
       
    End If

exit_sub:
  Exit Sub
  
err_handler:
 ThisModule = Me.Name & ".UpdateSummaryField"
 LogError Err.Number, Err.Description, ThisModule
 Resume Next 'exit_sub
  
End Sub

Private Function UpdateSumTotal(Optional iIgnoreThis) As Integer
    ' Green = &H00008000&
    ' Red = &H000000C0&
    Dim ipc As Integer
    Dim bDontAddAll As Boolean
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".UpdateSumTotal"
    
    
    If rs_Cuttings.EOF Then
        ' No cuttings
        txtTotal.Caption = ""
        UpdateSumTotal = 0
        Exit Function
    End If
    
    
    ' Sum PCs for all lithologies
  ' Move to the first lithology
    On Error Resume Next
    rs_Lithologies.MoveFirst
    On Error GoTo err_handler
    
    If IsMissing(iIgnoreThis) Then
        bDontAddAll = False
    Else
        bDontAddAll = True
    End If
    
        
    ipc = 0
    If rs_Lithologies.State = adStateOpen Then
      Do While Not (rs_Lithologies.EOF)
          If Not (bDontAddAll) Then
              ipc = ipc + CInt(rs_Lithologies.Fields("Lithology_PC").value)
          ElseIf ((rs_Lithologies.Fields("Seq").value - 1) <> Int(iIgnoreThis)) Then
              ipc = ipc + CInt(rs_Lithologies.Fields("Lithology_PC").value)
          End If
          rs_Lithologies.MoveNext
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
    rs_Lithologies.MoveFirst
    
exit_sub:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
    
End Function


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
    
   If Not IsNull(dbLithQual(index).Columns(0).value) Then
      sQual = Trim(dbLithQual(index).Columns(0).value)
   End If
   If Not IsNull(dbLith(index).Columns(0).value) Then
      sLith = Trim(dbLith(index).Columns(0).value)
   End If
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
    'tabLithology.TabCaption(Index) = "(" & rs_Lithologies.Fields("Seq").Value & ") " & s
  
End Sub


Private Function ValidateLithology() As Boolean

' Validate the current lithology
Dim sValidate As String
'Dim iCurrentLith As Integer
Dim i As Integer
Dim sQual As String
    
    
    On Error GoTo err_handler
    
    
If tabNoLithologies.Visible Then
    ValidateLithology = True
    Exit Function
End If

    bLithologyNeedsValidation = False
'   iCurrentLith = tabLithology.Tab
    
    sValidate = ""
    
    ' Mandatory fields
    If Not (Len(dbLith(iCurrentLith).Columns(0).value) > 0) Then
        sValidate = "Lithology" & VMANDATORY
        Call MoveToTextBox(dbLith(iCurrentLith))
        
    ElseIf Not (Len(cmbPC(iCurrentLith).Text) > 0) Then
        sValidate = "Lithology_PC" & VMANDATORY
        Call MoveToTextBox(cmbPC(iCurrentLith))
    
    ' String lengths not too long
    'ElseIf (Len(dbLith(iCurrentLith)) > 25) Then
    '    sValidate = "Lithology Field should be 25 characters or less"
    '    Call MoveToTextBox(cmblith(iCurrentLith))
    'ElseIf (Len(cmbLithQual(iCurrentLith).Text) > 25) Then
    '    sValidate = "Lithology_Qualifier Field should be 25 characters or less"
    '    Call MoveToTextBox(cmbLithQual(iCurrentLith))
    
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
        
        
    End If
    
    If sValidate = "" Then
        ' No validation errors
        ValidateLithology = True
        bLithologyNeedsValidation = False
'        If Len(cmbLithQual(iCurrentLith).Text) > 0 Then
'            cmbLithQual(iCurrentLith).SelStart = 0
'            cmbLithQual(iCurrentLith).SelLength = 5
'            sQual = cmbLithQual(iCurrentLith).SelText & "."
'            cmbLithQual(iCurrentLith).SelLength = 0
'        Else
'            sQual = ""
'        End If''
'
'        tabLithology.TabCaption(iCurrentLith) = _
'            sQual & " " & _
'            cmblith(iCurrentLith).Text & " " & _
'            cmbPC(iCurrentLith).Text + "%"
            
     '  AddUpdateLithology (iCurrentLith)
    Else
        i = MsgBox(sValidate, vbExclamation + vbOKOnly, "Lithology Validation Error")
        ValidateLithology = False
        bLithologyNeedsValidation = True
    End If

exit_sub:
  Exit Function
  
err_handler:
  ThisModule = Me.Name & ".ValidateLithology"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub

End Function


Private Sub WriteThisLithology(iCurrTab As Integer)
  ' Writes the current tab to the database
    
   'Dim iCurrTab As Integer
    Dim i As Integer
    Dim s As String
    Dim ListIndex As Long
        
    On Error GoTo err_handler
    
    
   'iCurrTab = tabLithology.Tab
        
     s = "Seq = " & Str$(iCurrTab + 1)
   ' rs_Lithologies.FindFirst s
     rs_Lithologies.MoveFirst
     rs_Lithologies.Find s
     
     DataChanged = False
     
  ' If Not (rs_Lithologies.NoMatch) Then
    If Not rs_Lithologies.EOF Then
      ' We've got a match
      ' rs_Lithologies.Edit
        'rs_Lithologies.Fields("Lithology").Value = cmblith(iCurrTab)
        
'       If dbLith(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_Lithologies.Fields("Lithology"), _
          dbLith(iCurrTab).Columns(0).value) _
        Then
          rs_Lithologies.Fields("Lithology").value = dbLith(iCurrTab).Columns(0).value
          DataChanged = True
        End If
        
       'rs_Lithologies.Fields("Lithology_Qualifier").Value = cmbLithQual(iCurrTab)
 '      If dbLithQual(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_Lithologies.Fields("Lithology_Qualifier"), dbLithQual(iCurrTab).Columns(0).value) Then
          If Trim(dbLithQual(iCurrTab).Columns(0).value) = "" Then
            rs_Lithologies.Fields("Lithology_Qualifier").value = Null
          Else
            rs_Lithologies.Fields("Lithology_Qualifier").value = dbLithQual(iCurrTab).Columns(0).value
          End If
          DataChanged = True
        End If
        
        If cmbPC(iCurrTab).DataChanged Then
          rs_Lithologies.Fields("Lithology_PC").value = cmbPC(iCurrTab).Text
          DataChanged = True
        End If
        
        If IsNull(rs_Lithologies.Fields("Use_for_Report").value) Then
          rs_Lithologies.Fields("Use_for_Report").value = vbUnchecked
          DataChanged = True
        ElseIf rs_Lithologies.Fields("Use_for_Report").value Then
          If chkUseDescription(iCurrTab).value <> vbChecked Then
            rs_Lithologies.Fields("Use_for_Report").value = chkUseDescription(iCurrTab).value
            DataChanged = True
          End If
        Else
          If chkUseDescription(iCurrTab).value <> vbUnchecked Then
            rs_Lithologies.Fields("Use_for_Report").value = chkUseDescription(iCurrTab).value
            DataChanged = True
          End If
        End If
        
        
        
        'Modified by PB on the 24/7/97
        If cmbFluorescencePc(iCurrTab).DataChanged Then
          If Not (IsNull(cmbFluorescencePc(iCurrTab).Text)) Then
            If val(cmbFluorescencePc(iCurrTab).Text) > 0 Then
              rs_Lithologies.Fields("Fluorescence_PC").value = val(cmbFluorescencePc(iCurrTab).Text)
            ElseIf (cmbFluorescencePc(iCurrTab).Text) = "Nil Dir" Then
              rs_Lithologies.Fields("Fluorescence_PC").value = -1
            ElseIf (cmbFluorescencePc(iCurrTab).Text) = "Trace" Then
              rs_Lithologies.Fields("Fluorescence_PC").value = 0.1
            Else
              rs_Lithologies.Fields("Fluorescence_PC").value = 0
            End If
          End If
          DataChanged = True
        End If
        
        s = txtDescription(iCurrTab).Text
        If txtDescription(iCurrTab).DataChanged Then
          If Not (Len(s) > 0) Then
            rs_Lithologies.Fields("Descriptions").value = ""
          Else
            rs_Lithologies.Fields("Descriptions").value = s
          End If
          DataChanged = True
        End If
        
        s = txtFluorescence(iCurrTab).Text
        If txtFluorescence(iCurrTab).DataChanged Then
          If Not (Len(s) > 0) Then
            rs_Lithologies.Fields("Fluorescence").value = ""
          Else
            rs_Lithologies.Fields("Fluorescence").value = s
          End If
          DataChanged = True
        End If
        
        
       'Check if the description has a fluor. > 0 - If so show the show picture.
        i = iCurrTab
        SetTabStatus (i)
        
        If DataChanged Then rs_Lithologies.Update

    End If

exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".WriteThisLithology"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
        
 
End Sub

Private Sub btnAddCuttings_Click()


Dim bNoPrevious As Boolean
Dim icount As Integer
Dim bm As Variant
Dim NewCDAuto As String
Dim i As Long
Dim Deepest
Dim lNextSeq As Long
Dim fld As ADODB.Field
Dim X As Variant
Dim stbl As String
Dim sCap As String
   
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
            UpdateFlagCount
        End If
    End If

    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnAddCuttings_Click"
    stbl = "Cuttings_Description_Header_Table"
    
  ' Add cutting
    Load frmCuttingsAddEdit
    SendCaptionInfo
    bEditOK = bWriteOK And modMain.blnWriteCuttings
    
  With frmCuttingsAddEdit
  
'   Set initial textboxes here
    If rs_Cuttings.RecordCount = 0 Then
        bNoPrevious = True
        .txtTop.Text = "0.00"
        .txtInterval.Text = "10.00"
        .dtpDate.value = Date
        .txtComments.Text = ""
        .txtCalcite.Text = ""
        .txtDolomite.Text = ""
        .txtQFT.Text = ""
       
    Else

      If Not (bNoPrevious) And rs_Cuttings!HoleID = Current.Well.HoleID Then
      ' Get data from Last cutting
        rs_Cuttings.MoveLast
        
        
     '   .fLastTopDepth = rs_Cuttings!Interval_Top_Depth
     '   .fLastBottomDepth = rs_Cuttings!Interval_Bottom_Depth
        
               
      ' convert depths into output display units
      ' Top
        Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
        X = cu.getX(stbl, fld.Name, fld.value)
        .txtTop.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        .fLastBottomDepth = X
    
      ' Interval
        Set fld = rs_Cuttings.Fields("Sample_Interval")
        X = cu.getX(stbl, fld.Name, fld.value)
        .txtInterval.Text = Format(X, "0.00")
    
      ' Bottom
        .txtBottom.Text = Format(X + .fLastBottomDepth, "0.00")
        
      ' last top depth
        Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
        X = cu.getX(stbl, fld.Name, fld.value)
        .fLastTopDepth = X
        
        .dtpDate.value = Date
        .txtComments.Text = ""
        .txtCalcite.Text = ""
        .txtDolomite.Text = ""
        .txtQFT.Text = ""
      Else
        .txtTop.Text = "0"
        .txtInterval.Text = "10"
    '   use kick off depth as start, if this hole has a parent
        If UBound(ParentHoles, 2) > 0 Then
          For i = 1 To UBound(ParentHoles, 2)
            If Current.Well.HoleID = ParentHoles(3, i) Then
              .txtTop.Text = ParentHoles(2, i)
              Exit For
            End If
          Next
        End If
        .dtpDate.value = Date
        .txtComments.Text = ""
        .txtCalcite.Text = ""
        .txtDolomite.Text = ""
        .txtQFT.Text = ""
        lNextSeq = 1
      End If
      
    End If
  
    .InitialiseAdd
    .Show vbModal
    
    If .Retval = ok Then
    
      ' Create the record
        rs_Cuttings.AddNew
        
        On Error Resume Next
TryAgain:
        NewCDAuto = CreateGUID
        rs_Cuttings.Fields("CDAuto").value = NewCDAuto
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAgain
        End If
          
        rs_Cuttings.Fields("HoleId").value = Current.Well.HoleID
'       rs_Cuttings.Fields("Sequence").Value = lNextSeq

        If .dtpDate.DataChanged Then
          rs_Cuttings.Fields("Int_Date").value = .dtpDate.value
        End If
        
      
        Set fld = rs_Cuttings.Fields("Sample_Interval")
        X = IIf(Len(.txtInterval.Text) > 0, .txtInterval.Text, Null)
        rs_Cuttings.Fields("Sample_Interval").value _
          = cu.storeY(stbl, fld.Name, X)
    
        Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
        X = IIf(Len(.txtTop.Text) > 0, .txtTop.Text, Null)
        rs_Cuttings.Fields("Interval_Top_Depth").value _
          = cu.storeY(stbl, fld.Name, X)
         
        Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
        X = IIf(Len(.txtBottom.Text) > 0, .txtBottom.Text, Null)
        rs_Cuttings.Fields("Interval_Bottom_Depth").value _
          = cu.storeY(stbl, fld.Name, X)
        
        If .txtCalcite.DataChanged Then
          If Len(.txtCalcite.Text) = 0 Then
              rs_Cuttings.Fields("Calcimetry_Ca").value = Null
          Else
              rs_Cuttings.Fields("Calcimetry_Ca").value = val(.txtCalcite.Text)
          End If
        End If
        
        If .txtDolomite.DataChanged Then
          If Len(.txtDolomite.Text) = 0 Then
              rs_Cuttings.Fields("Calcimetry_mg").value = Null
          Else
              rs_Cuttings.Fields("Calcimetry_mg").value = val(.txtDolomite.Text)
          End If
        End If
        
        If .txtQFT.DataChanged Then
          If Len(.txtQFT.Text) = 0 Then
              rs_Cuttings.Fields("QFT").value = Null
          Else
              rs_Cuttings.Fields("QFT").value = val(.txtQFT.Text)
          End If
        End If
        
        If .txtComments.DataChanged Then
          rs_Cuttings.Fields("Comments").value = .txtComments.Text
        End If
        
        
        rs_Cuttings.Fields("Summary").value = NOLITHTEXT
        rs_Cuttings.Update
         
        
        bm = rs_Cuttings.Bookmark
        
        RWEB_Open
        Set rs_Cuttings.ActiveConnection = cnRweb
        rs_Cuttings.UpdateBatch
        Set rs_Cuttings.ActiveConnection = Nothing
        RWEB_Close
        
    
'       sort depths
        rs_Cuttings.Sort = "Interval_Top_Depth ASC"
  
        MaxRow = rs_Cuttings.RecordCount
        dbgCuttings.ReBind
 
        rs_Cuttings.Bookmark = bm
        Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
        
        dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
        
        icount = rs_Cuttings.RecordCount
        frameCuttings.Caption = "Cuttings Lithology  - " & icount & " record(s)"
     
     
        Unload frmCuttingsAddEdit
        
      Call dbgCuttings_RowColChange(0, 0)

'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetCuttingsData
'
'            .DetermineDepthScale
'
'            .DrawSketch
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
        
    ElseIf frmCuttingsAddEdit.Retval = Cancel Then
        
        Unload frmCuttingsAddEdit
        
      ' User has pressed cancel.  IF there are no
      ' cuttings already, then dump the screen
        If rs_Cuttings.RecordCount = 0 Then
          Unload Me
        End If
        Exit Sub
    End If
    
  End With
    
        
  ' Enable buttons
    SetupCuttingsButtons
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:

  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub

    
End Sub

Private Sub btnAddCuttings_GotFocus()
'    On Error Resume Next
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            UpdateFlagCount
'            DoBatchUpdate
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here

End Sub


Private Sub btnAddLith_Click()
  ' Adds a lithology.  Lithology is validated by
  ' pressing OK and deleted by hitting CANCEL
    On Error GoTo err_handler
    
    Dim sMsg As String
    Dim i As Integer
    
    If rs_Cuttings.EOF Then
        Exit Sub
    End If

   On Error Resume Next
   rs_Cuttings.AbsolutePosition = CLng(dbgCuttings.Bookmark)
   On Error GoTo err_handler
   
   iCurrentLith = tabLithology.Tab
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
        UpdateFlagCount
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
   tabLithology.Caption = ""
   tabLithology.Caption = "New Lithology"
   tabLithology.TabPicture(iNTabs) = Nothing
   chkAutoText(iNTabs).value = CHECKED
   chkUseDescription(iNTabs).value = 0
   btnLithOK(iNTabs).Visible = True
   btnLithCancel(iNTabs).Visible = True
   
 ' Clear the previous contents
  'cmblith(iNTabs).Text = ""
   dbLith(iNTabs).Columns(0).value = ""
  'cmbLithQual(iNTabs).Text = ""
   dbLithQual(iNTabs).Columns(0).value = ""
   
   cmbPC(iNTabs).Text = ""
   cmbFluorescencePc(iNTabs).Text = 0
   txtDescription(iNTabs).Text = ""
   txtFluorescence(iNTabs).Text = ""
   ControlsChanged Me, True
   
 ' Only the tabs OK and Cancel buttons are enabled
   AddTabDisableControls (True)
  
  
         dbLithQual(iNTabs).Enabled = dbLithQual(iNTabs).Visible
         dbLith(iNTabs).Enabled = dbLith(iNTabs).Visible
         cmbPC(iNTabs).Enabled = cmbPC(iNTabs).Visible
         chkUseDescription(iNTabs).Enabled = chkUseDescription(iNTabs).Visible
         btnLithOK(iNTabs).Enabled = btnLithOK(iNTabs).Visible
         btnLithCancel(iNTabs).Enabled = btnLithCancel(iNTabs).Visible
         txtDescription(iNTabs).Enabled = txtDescription(iNTabs).Visible
         btnAddReport(iNTabs).Enabled = btnAddReport(iNTabs).Visible
         cmbFluorescencePc(iNTabs).Enabled = cmbFluorescencePc(iNTabs).Visible
         chkAutoText(iNTabs).Enabled = chkAutoText(iNTabs).Visible
         txtFluorescence(iNTabs).Enabled = txtFluorescence(iNTabs).Visible
         btnAddReportB(iNTabs).Enabled = btnAddReportB(iNTabs).Visible
  
  'cmblith(iNTabs).SetFocus
   dbLith(iNTabs).SetFocus
   
    
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddLith_Click"
    Resume exit_sub
Resume
End Sub


Private Sub btnAddReport_Click(index As Integer)
Dim lVar As Long
Dim sQual As String
Dim sLith As String
Dim objColumn As TrueDBGrid80.Column 'TrueOleDBGrid60.Column
Dim nItems As Long

    On Error GoTo err_handler

    Set objColumn = dbLithQual(index).Columns(0)
    nItems = objColumn.ValueItems.Count - 1
    For lVar = 0 To nItems
        If objColumn.ValueItems(lVar).value = objColumn.value Then
            sQual = Trim$(objColumn.ValueItems(lVar).DisplayValue)
            Exit For
        End If
    Next lVar
    
    Set objColumn = dbLith(index).Columns(0)
    nItems = objColumn.ValueItems.Count - 1
    For lVar = 0 To nItems
        If objColumn.ValueItems(lVar).value = objColumn.value Then
            sLith = Trim$(objColumn.ValueItems(lVar).DisplayValue)
            Exit For
        End If
    Next lVar
    
    ' Add the description to the report text
    If sQual <> "" Then
        frmMorning.sReportText = frmMorning.sReportText & UCase(sQual) & " "
    End If
    If sLith <> "" Then
        frmMorning.sReportText = frmMorning.sReportText & UCase(sLith) & " "
    End If
    If Len(cmbPC(index).Text) > 0 Then
        frmMorning.sReportText = frmMorning.sReportText & Trim(UCase(cmbPC(index).Text)) & "% : "
    End If
    
    frmMorning.sReportText = frmMorning.sReportText & txtDescription(index).Text & vbCrLf
    
    AddReportIndication
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddReport_Click"
    Resume exit_sub
    
End Sub


Private Sub btnAddReportB_Click(index As Integer)


Dim rsDummy As ADODB.Recordset
Dim rsMinMax As ADODB.Recordset

'Dim dbDummy As DAO.Database

Dim SaveFilter As String

Dim i As Integer
'Dim fTopDepth As Double
'Dim fBottomDepth As Double
Dim fMin As Double
Dim fMax As Double
Dim sSql As String
Dim sSQL1 As String
Dim sSQL2 As String
Dim sLithology As String
Dim sQualifier As String
Dim sRange As String
Dim lLithology As Long, lQualifier As Long
Dim LithologyIndex As Long 'lithology combo ListIndex
Dim LithQualIndex As Long  'Lithology_Qualifier combo ListIndex


On Error GoTo err_handler


'  This Procedure is different from the btnAddReport procedure in that it doesn't just
'  copy the description over is actually searches the range for the selected interval and
'  the selected lithology where the fluorescence is equal to or greater then 0.  The
'  Percent_Range of the interval is copied to the interval range text box in the hydrocarbon
'  morning report interval form.

'  This procedure is similar to the Auto Add Procedure.
   
   'Validate is required first
    bLithologyNeedsValidation = True
    If frmShowsAE.Visible Then
            
     '  Create recordset from Cuttings Header where interval is for the
     '  currently entered interval and where use report is checked.
     '  Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
        
        'LithologyIndex = frmCuttingsHeader.cmblith(Index).ListIndex
        'LithQualIndex = frmCuttingsHeader.cmbLithQual(Index).ListIndex
        'sLithology = frmCuttingsHeader.cmblith(Index).Column(0, LithologyIndex)
        sLithology = "LITH"
        'lLithology = frmCuttingsHeader.cmblith(Index).Column(2, LithologyIndex)
        lLithology = frmCuttingsHeader.dbLith(index).Columns(0).value
        If dbLithQual(index).Columns(0).value <> "" Then
          'sQualifier = frmCuttingsHeader.cmbLithQual(Index).Column(0, LithologyIndex)
          sQualifier = "QUAL"
          'lQualifier = frmCuttingsHeader.cmbLithQual(Index).Column(2, LithologyIndex)
          lQualifier = frmCuttingsHeader.dbLithQual(index).Columns(0).value
        Else
          sQualifier = ""
          lQualifier = 0
        End If
        
       If Len(sQualifier) > 0 Then
         sSql = "SELECT Cuttings_Description_Header_Table.* , Cuttings_Lithology_Table.* " _
           & " FROM (Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON" _
           & " Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto) " _
           & " WHERE  (((Cuttings_Description_Header_Table.HoleId)= " & SqlChar(Current.Well.HoleID) & ")" _
           & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ")" _
           & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & ")" _
           & " AND ((Cuttings_Lithology_Table.Fluorescence_PC)>= 0)" _
           & " AND ((Cuttings_Lithology_Table.[Lithology]) = " & lLithology & ")" _
           & " AND ((Cuttings_Lithology_Table.Lithology_Qualifier) = " & lQualifier & "))"
       Else
         sSql = "SELECT Cuttings_Description_Header_Table.*, Cuttings_Lithology_Table.* " _
           & " FROM (Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON" _
           & " Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto) " _
           & " WHERE (((Cuttings_Description_Header_Table.HoleID)= " & SqlChar(Current.Well.HoleID) & ")" _
           & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ")" _
           & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & ")" _
           & " AND ((Cuttings_Lithology_Table.Fluorescence_PC)>= 0)" _
           & " AND ((Cuttings_Lithology_Table.[Lithology]) = " & lLithology & "))"
        
       End If
   
   '    Debug.Print sSQL
   '    Set rsDummy = dbDummy.OpenRecordset(sSql)
   '    On Error Resume Next
   '    rsDummy.MoveLast
   '    On Error GoTo err_handler
        
        Set rsDummy = New ADODB.Recordset
        RWEB_Open
        rsDummy.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        rsDummy.ActiveConnection = Nothing
        RWEB_Close
        
        If Not rsDummy.EOF Then
            i = rsDummy.RecordCount
            rsDummy.MoveFirst
            'Get the Lithology String from the recordset to Use for the Report
            Do While Not rsDummy.EOF
                'sLithology = cmblith(Index).Text
                'sQualifier = cmbLithQual(Index).Text
                'If Len(Trim(sLithology)) > 0 Then
                '    lQualifier = cmbLithQual(Index)
                'End If
                'lLithology = cmbLithQual(Index)
            
                If Len(sQualifier) > 0 Then
                   'Create recordset  containing this lithology only and find the min and max Lithology_PC
                    sSql = "SELECT Min(Fluorescence_PC) AS MinOfFluorescence, Max(Fluorescence_PC) As MaxOfFluorescence FROM (Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table" _
                      & " ON (Cuttings_Description_Header_Table.[CDAuto] = Cuttings_Lithology_Table.[CDAuto]))" _
                      & " WHERE (((Cuttings_Description_Header_Table.HoleId)= " & SqlChar(Current.Well.HoleID) & ")" _
                      & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth)>= " & sTopDepth & ")" _
                      & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & ")" _
                      & " AND ((Cuttings_Lithology_Table.Lithology_Qualifier)= " & lQualifier & ")" _
                      & " AND ((Cuttings_Lithology_Table.[Lithology])= " & lLithology & "))"
                Else
                    sSql = "SELECT Min(Fluorescence_PC) AS MinOfFluorescence, Max(Fluorescence_PC) As MaxOfFluorescence FROM (Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table" _
                      & " ON (Cuttings_Description_Header_Table.[CDAuto] = Cuttings_Lithology_Table.[CDAuto]))" _
                      & " WHERE (((Cuttings_Description_Header_Table.HoleId)= " & SqlChar(Current.Well.HoleID) & ")" _
                      & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
                      & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth)<= " & sBottomDepth & ")" _
                      & " AND ((Cuttings_Lithology_Table.[Lithology])= " & lLithology & "))"
                End If
         '      Debug.Print sSQL
                        
                        
                Set rsMinMax = New ADODB.Recordset
                RWEB_Open
                rsMinMax.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
                Set rsMinMax.ActiveConnection = Nothing
                RWEB_Close
                
                
                If rsMinMax.RecordCount > 0 And _
                  Not IsNull(rsMinMax.Fields("MinOfFluorescence").value) And _
                  Not IsNull(rsMinMax.Fields("MaxOfFluorescence").value) _
                Then
                    fMin = rsMinMax.Fields("MinOfFluorescence").value
                    fMax = rsMinMax.Fields("MaxOfFluorescence").value
                    If fMin = fMax Then
                        sRange = fMin & "%"
                        frmShowsAE.txtPercentRange.Text = sRange
                    Else
                        sRange = fMin & " - " & fMax & "%"
                        frmShowsAE.txtPercentRange.Text = sRange
                    End If
                    'If Len(sCurrentQual) > 0 Then
'                    If Len(sQualifier) > 0 Then
'                        frmMorning.sReportText = frmMorning.sReportText & txtFluorescence(Index).Text & vbCrLf & vbCrLf
'                    Else
'                        frmMorning.sReportText = frmMorning.sReportText & txtFluorescence(Index).Text & vbCrLf & vbCrLf
'                    End If
             '      MsgBox txtFluorescence(Index).Text
'                    AddReportIndication
                    rsMinMax.Close
                    Set rsMinMax = Nothing
                    
   '                Debug.Print frmMorning.sReportText
                End If
                rsDummy.MoveNext
            Loop
            
        End If

        If Len(sQualifier) > 0 Then
            frmMorning.sReportText = frmMorning.sReportText & txtFluorescence(index).Text & vbCrLf '& vbCrLf
        Else
            frmMorning.sReportText = frmMorning.sReportText & txtFluorescence(index).Text & vbCrLf '& vbCrLf
        End If
    
    Else
            ' Add the fluorescence to the report text
        '    If Len(cmbLithQual(Index).Text) > 0 Then
        '        frmMorning.sReportText = frmMorning.sReportText & Trim(UCase(cmbLithQual(Index).Text)) & " "
        '    End If
        '    If Len(cmbLith(Index).Text) > 0 Then
        '        frmMorning.sReportText = frmMorning.sReportText & Trim(UCase(cmbLith(Index).Text)) & " "
        '    End If
        '    If Len(cmbPC(Index).Text) > 0 Then
        '        frmMorning.sReportText = frmMorning.sReportText & Trim(UCase(cmbPC(Index).Text)) & "% : "
        '    End If
        
        frmMorning.sReportText = frmMorning.sReportText & txtFluorescence(index).Text & vbCrLf
'        AddReportIndication
    End If
    
    AddReportIndication
    
exit_sub:
   RWEB_Close
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnAddReportB_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
    
End Sub


Private Sub btnAutoAdd_Click()

 'Validate is required first
  Screen.MousePointer = vbHourglass
  bLithologyNeedsValidation = True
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
      UpdateFlagCount
    End If
  End If
  
  DoAutoAdd
  
  Screen.MousePointer = vbNormal
  
End Sub
Private Sub DoAutoAdd()
 
Dim fMin As Double
Dim fMax As Double
Dim sSql As String
Dim rsMinMax As ADODB.Recordset

Dim sLithology As String
Dim sQualifier As String
Dim lLithology As Long
Dim lQualifier As Long

Dim i As Long
Dim bm As Variant
Dim sReportText As String

  On Error GoTo err_handler

    
  If rs_Cuttings.RecordCount > 0 Then
    bm = rs_Cuttings.Bookmark
    rs_Cuttings.MoveFirst
  Else
    Exit Sub
  End If
     
' find the min and max Lithology_PCs for all lithologies within interval
  sSql = _
      "SELECT  MIN(Cuttings_Lithology_Table.Lithology_pc) AS MinOfLith, " _
    & "           MAX(Cuttings_Lithology_Table.Lithology_pc) AS MaxOfLith, " _
    & "           Cuttings_Lithology_Table.Lithology " _
    & " FROM       (Cuttings_Description_Header_Table " _
    & " INNER JOIN Cuttings_Lithology_Table " _
    & " ON         Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto) " _
    & " WHERE      (Cuttings_Description_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ")" _
    & " AND        (Cuttings_Description_Header_Table.Interval_Top_Depth >= " & sTopDepth & ")" _
    & " AND        (Cuttings_Description_Header_Table.Interval_Bottom_Depth <= " & sBottomDepth & ")" _
    & " GROUP BY   Cuttings_Lithology_Table.Lithology "
      
' Debug.Print sSql
  RWEB_Open
  Set rsMinMax = New ADODB.Recordset
  rsMinMax.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rsMinMax.ActiveConnection = Nothing
  RWEB_Close
  
  If rsMinMax.RecordCount > 0 Then
  
    Do While Not rsMinMax.EOF
    
      fMin = rsMinMax.Fields("MinOfLith").value
      fMax = rsMinMax.Fields("MaxOfLith").value
  
      rs_Cuttings.MoveFirst
      
      Do While Not rs_Cuttings.EOF
           
        Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
        rs_Lithologies.Filter = "[Use_for_Report] <> 0 " _
          & "AND [Lithology]= " & rsMinMax.Fields("Lithology").value
          
             
        Do While Not rs_Lithologies.EOF
          lLithology = rs_Lithologies.Fields("Lithology").value
          rsLitho_Dictionary.Filter = "[Litho_Id] = " & lLithology
          sLithology = ""
          If rsLitho_Dictionary.RecordCount > 0 Then _
          sLithology = rsLitho_Dictionary!Long_Desc
           
          sQualifier = ""
          If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").value) Then
            lQualifier = rs_Lithologies.Fields("Lithology_Qualifier").value
            rsLitho_Dictionary.Filter = "[Litho_Id] = " & lQualifier
            If rsLitho_Dictionary.RecordCount > 0 Then _
              sQualifier = rsLitho_Dictionary!Long_Desc
          End If
    
          If Len(sQualifier) > 0 Then
            sReportText = sReportText & Trim(UCase(sQualifier)) & " " & Trim(UCase(sLithology)) _
             & ": (" & Format(fMin, "0") & " - " & Format(fMax, "0") & "%) " _
             & rs_Lithologies.Fields("Descriptions").value & vbCrLf & vbCrLf
          Else
            sReportText = sReportText & Trim(UCase(sLithology)) _
            & ": (" & Format(fMin, "0") & " - " & Format(fMax, "0") & "%) " _
            & rs_Lithologies.Fields("Descriptions").value & vbCrLf & vbCrLf
          End If
          
          AddReportIndication
          rs_Lithologies.MoveNext
        
        Loop
        
        rs_Cuttings.MoveNext
      
      Loop
      
      rsMinMax.MoveNext
        
    Loop
   
    frmMorning.sReportText = sReportText
        
  End If
  
        
      
  rsMinMax.Close
  Set rsMinMax = Nothing
  
  rs_Cuttings.Bookmark = bm
  Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
   
   
   
   
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAutoAdd_Click"
  Resume Next 'exit_sub
  
End Sub
Private Sub btnClearFlags_Click()
    
    
'   Dim rsDummy As DAO.Recordset
'   Dim rsLithologies As DAO.Recordset
'   Dim dbDummy As DAO.Database
'   Dim sSql As String
    Dim lCLAuto As Long
    Dim bm As Variant
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnClearFlags_Click"
    
   iCurrentLith = tabLithology.Tab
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
        UpdateFlagCount
     End If
   End If
    
        'Set dbDummy = OpenDatabase(sDBPathName)
        'sSQL = "SELECT Cuttings_Lithology_Table.*, Cuttings_Description_Header_Table.[Well Sequence], " _
        '        & "Cuttings_Lithology_Table.Use_for_Report " _
        '        & " FROM Cuttings_Description_Header_Table INNER JOIN " _
        '        & " Cuttings_Lithology_Table ON " _
        '        & " Cuttings_Description_Header_Table.CDAuto = " _
        '        & " Cuttings_Lithology_Table.CDAuto " _
        '        & " Where (((Cuttings_Description_Header_Table.[Well Sequence]) = " _
        '        & WellID & ") And ((Cuttings_Lithology_Table.Use_for_Report) = 1))"
        
        'Set rsDummy = dbDummy.OpenRecordset("Cuttings_Lithology_Table", dbOpenTable)
        'Set rsLithologies = dbDummy.OpenRecordset(sSQL, dbOpenForwardOnly)
        'rsDummy.Index = "CLAuto"
    '   Debug.Print sSQL
        On Error Resume Next
        rs_Lithologies.MoveFirst
        On Error GoTo err_handler
        Do While Not rs_Lithologies.EOF
                'lCLAuto = rs_Lithologies.Fields("CLAuto").Value
                'rsDummy.Seek "=", lCLAuto
                'If Not rsDummy.NoMatch Then
                    With rs_Lithologies
 '                      .Edit
                        If .Fields("Use_for_Report").value <> 0 Then '=1
                          .Fields("Use_for_Report").value = 0
                          .Update
                          lFlagCount = lFlagCount - 1
                        End If
                    End With
                'End If
                rs_Lithologies.MoveNext
        Loop
        'rsDummy.Close
        'rsLithologies.Close
        'Set rsDummy = Nothing
        'Set rsLitholgies = Nothing
        'dbDummy.Close
        'Set dbDummy = Nothing
        SetupLithTabs
        DataChanged = True
        UpdateSummaryField

        DoBatchUpdate
        UpdateFlagCount
        
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub btnCopyCuttings_Click()
    
    Dim sSql As String
    Dim fInterval As Double
    Dim bLastRecord As Boolean
    Dim fLastBottom As Double, fLastInterval As Double
    Dim sSummary As String
    Dim icount As Long
    Dim lCdauto As String
    Dim NewCDAuto As String
    Dim NewLithologies As Variant
    Dim rs_Read As ADODB.Recordset
 '  Dim rs_Write As adodb.Recordset
    Dim temp As String
    Dim intCount As Integer
    Dim X As Integer
    Dim save_bm As Variant
    Dim rpos As Long
    Dim i As Long
    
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
        UpdateFlagCount
      End If
    End If
    
    Screen.MousePointer = vbHourglass
    
    lCdauto = rs_Cuttings.Fields("CDAuto").value
    sSummary = rs_Cuttings.Fields("Summary").value
    rpos = rs_Cuttings.AbsolutePosition
    save_bm = rs_Cuttings.Bookmark
    rs_Cuttings.MoveLast
    bLastRecord = (rs_Cuttings.AbsolutePosition = rpos)
        
'   check new Bottom_Depth is below kick-off depth, if a sidetrack
    fLastBottom = cu.getX("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", rs_Cuttings!Interval_Bottom_Depth)
    If UBound(ParentHoles, 2) > 0 Then
      For i = 1 To UBound(ParentHoles, 2)
        If Current.Well.HoleID = ParentHoles(3, i) Then
          If fLastBottom < ParentHoles(2, i) Then
            fLastBottom = ParentHoles(2, i)
          End If
          Exit For
        End If
      Next
    End If
    fLastBottom = Format(fLastBottom, "0.00")
        
    fLastInterval = cu.getX("Cuttings_Description_Header_Table", "Sample_Interval", rs_Cuttings.Fields("Sample_Interval").value)
    fLastInterval = Format(fLastInterval, "0.00")
'   get header record to copy
'    sSql = "Select * from Cuttings_Description_Header_Table " _
'      & "Where [cdAuto] = " & lCdauto
'    Set rs_Read = db.OpenRecordset(sSql, dbOpenForwardOnly)
        

'   copy record in header table
    With rs_Cuttings
     .AddNew

     On Error Resume Next
TryAgain:
     NewCDAuto = CreateGUID
     rs_Cuttings.Fields("CDAuto").value = NewCDAuto
     If Err.Number = -2147217887 Then
       Err.Clear
       GoTo TryAgain
     End If
     
     On Error GoTo err_handler
     
     rs_Cuttings.Fields("HoleId").value = Current.Well.HoleID
     rs_Cuttings.Fields("Int_Date").value = Date
     rs_Cuttings.Fields("Summary").value = sSummary
     '![Comments] = Nothing
     '!Calcimetry_Ca = Nothing
     '!Calcimetry_mg = Nothing
     '![QFT] = Nothing
     rs_Cuttings.Fields("Sample_Interval").value = cu.storeY("Cuttings_Description_Header_Table", "Sample_Interval", fLastInterval)
     rs_Cuttings.Fields("Interval_Top_Depth").value = cu.storeY("Cuttings_Description_Header_Table", "Interval_Top_Depth", fLastBottom)
     rs_Cuttings.Fields("Interval_Bottom_Depth").value = cu.storeY("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", fLastBottom + fLastInterval)
     .Update
    End With
    
    RWEB_Open
    Set rs_Cuttings.ActiveConnection = cnRweb
    rs_Cuttings.UpdateBatch adAffectAllChapters
    Set rs_Cuttings.ActiveConnection = Nothing
    RWEB_Close
    
    rs_Cuttings.Bookmark = save_bm
  
    Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
    
    icount = rs_Lithologies.RecordCount
    intCount = 0
 
    
    If icount > 0 Then
      NewLithologies = rs_Lithologies.GetRows
      rs_Cuttings.MoveLast
      Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
      With rs_Lithologies
      For i = 0 To icount - 1
         intCount = intCount + 1
         .AddNew
         
         On Error Resume Next
TryAndTryAgain:
        rs_Lithologies.Fields("CLAuto").value = CreateGUID
        If Err.Number = -2147217887 Then
          Err.Clear
          GoTo TryAndTryAgain
        End If
         
         rs_Lithologies.Fields("CDAuto").value = NewCDAuto
       ' ![Date] = Date
         rs_Lithologies.Fields("Seq").value = NewLithologies(2, i)
         rs_Lithologies.Fields("Lithology").value = NewLithologies(3, i)
         rs_Lithologies.Fields("Lithology_Qualifier").value = NewLithologies(5, i)
         rs_Lithologies.Fields("Lithology_PC").value = NewLithologies(4, i)
         rs_Lithologies.Fields("Fluorescence_PC").value = NewLithologies(8, i)
         rs_Lithologies.Fields("Use_for_Report").value = 0
         
         If bLastRecord Then
            If (NewLithologies(6, i) = NODESCRIPTIONTEXT Or _
                NewLithologies(6, i) = "<None>") Then
              rs_Lithologies.Fields("Descriptions").value = NODESCRIPTIONTEXT
            Else
              rs_Lithologies.Fields("Descriptions").value = ASABOVETEXT
            End If
            If (NewLithologies(7, i) = NODESCRIPTIONTEXT Or _
                NewLithologies(7, i) = "<None>") Then
               rs_Lithologies.Fields("Fluorescence").value = NODESCRIPTIONTEXT
            Else
               rs_Lithologies.Fields("Fluorescence").value = Empty
            End If
         Else
            rs_Lithologies.Fields("Descriptions").value = NewLithologies(6, i)
            rs_Lithologies.Fields("Fluorescence").value = NewLithologies(7, i)
         End If
         .Update
         
      Next
     
      End With
      
      
      rs_Cuttings.MoveLast
      Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
      RWEB_Open
      Set rs_Lithologies.ActiveConnection = cnRweb
      rs_Lithologies.UpdateBatch
      Set rs_Lithologies.ActiveConnection = Nothing
      
      Set rs_Cuttings.ActiveConnection = cnRweb
      rs_Cuttings.Close
      rs_Cuttings.open
      Set rs_Cuttings.ActiveConnection = Nothing
      RWEB_Close
    
      Set rs_clone = rs_Cuttings.Clone
    
      rs_Cuttings.MoveLast
      Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
      
    End If
  
    
  
' rs_Read.Close
' Set rs_Read = Nothing
' rs_Write.Close
' Set rs_Write = Nothing

  icount = rs_Cuttings.RecordCount
  frameCuttings.Caption = "Cuttings Lithology  - " & icount & " record(s)"
  
  UpdateLithologies
  

' resync grid
  MaxRow = icount
  dbgCuttings.ReBind
  rs_Cuttings.MoveLast
  dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
 
  SetupCuttingsButtons
  
  DataChanged = True
  UpdateSummaryField

'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetCuttingsData
'
'         .DetermineDepthScale
'
'         .DrawSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

exit_sub:
   RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
 ' If Err.Number = -2147217887 Then
 '   Err.Clear
 '   GoTo TryAgain
 ' End If
  ThisModule = Me.Name & ".btnCopyCuttings_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
  

  

End Sub

Private Sub btnCopyCuttings_GotFocus()
'
'    On Error GoTo err_handler
'    ThisModule = Me.Name & ".btnCopyCuttings_GotFocus"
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub

End Sub


Private Sub btnDeleteCuttings_Click()
    
Dim sMsg As String
Dim i As Integer
Dim fThisTop As Double
Dim icount As Integer
Dim rpos As Long, bm_next As Variant
Dim Xtop As Variant
Dim xBottom As Variant
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String

    On Error GoTo err_handler
    'ThisModule = Me.Name & ".btnDeleteCuttings_Click"
    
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
        UpdateFlagCount
      End If
    End If


    rpos = IndexFromBookmark(dbgCuttings.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
       Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
       Xtop = cu.getX(stbl, fld.Name, fld.value)
       
       Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
       xBottom = cu.getX(stbl, fld.Name, fld.value)
       
       sMsg = "Delete cutting from " & Format(Xtop, "0.00") _
         & " to " & Format(xBottom, "0.00") _
         & " and associated lithologies?"
       i = MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete Cutting?")
       If i = vbNo Then Exit Sub
        
    Screen.MousePointer = vbHourglass
       
       rs_Cuttings.AbsolutePosition = rpos
       fThisTop = rs_Cuttings.Fields("Interval_Top_Depth").value
      
    '  find bookmark of previous record to position to, after delete
    '  bm_next = Get_AfterDelete_BM(rs_Cuttings)
       
       'delete dependent lithologies
       'xSet rs_Lithologies = rs_Cuttings.Fields("Lithologies").Value
       
       'xRWEB_Open
       
       'xIf rs_Lithologies.RecordCount > 0 Then
       'x     'rs_Lithologies.Close
       'x     cnRweb.Execute "delete from Cuttings_Lithology_Table " _
       'x         & " WHERE CDAuto = " & SqlChar(rs_Cuttings!CDAuto)
       'x
       'xEnd If
       'x
       'xcnRweb.Execute "delete from Cuttings_Description_Header_Table " _
            & " WHERE CDAuto = " & SqlChar(rs_Cuttings!CDAuto)
       
       RWEB_Open
       
      If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
         cnRweb.BeginTrans
         bInTrans = True
         
         NavDeleteForeignKey "Cuttings_Description_header_Table", rs_Cuttings.Fields("CDAuto").value, 0, False, True
         
         cnRweb.CommitTrans
         bInTrans = False
      Else
         cnRweb.Execute "DELETE FROM Cuttings_Description_Header_Table " _
            & " WHERE CDAuto = " & SqlChar(rs_Cuttings.Fields("CDAuto").value)
      End If
   
       rs_Cuttings.Close
       Set rs_Cuttings.ActiveConnection = cnRweb
       rs_Cuttings.open
       Set rs_Cuttings.ActiveConnection = Nothing
       
       RWEB_Close
       Set rs_clone = rs_Cuttings.Clone
       
       MaxRow = rs_Cuttings.RecordCount
       dbgCuttings.ReBind
       If rs_Cuttings.RecordCount > 0 Then
         If MaxRow < rpos Then
           rs_Cuttings.MoveLast
           dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
         Else
           dbgCuttings.ApproxCount = MaxRow
         End If
           
           
'         Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").Value
'
'         icount = rs_Cuttings.RecordCount
'
'         Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
'         Xtop = cu.getX(stbl, fld.Name, fld.Value)
'
'         Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
'         xBottom = cu.getX(stbl, fld.Name, fld.Value)
'
'         frameCuttings.Caption = "Cuttings Lithology  - " & icount & " record(s)"
'         frameLithologies.Caption = _
'           "Interval  " & _
'           Format(Xtop, "0.00") & _
'           " to " & Format(xBottom, "0.00") & " " & cu.Label
'
'         UpdateLithologies
'       Else
'         ' There are no cuttings, revert to
'         ' initial state
'           frameLithologies.Caption = "No Lithology Intervals"
'           tabNoLithologies.Visible = True
'           tabLithology.Visible = False
'       End If
    
'         'Update Well Sketch
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Updating Well Sketch...")
'         If IsFormLoaded("frmWellSketch") Then
'            With frmWellSketch
'               .GetCuttingsData
'
'               .DetermineDepthScale
'
'               .DrawSketch
'            End With
'         End If
'         Screen.MousePointer = vbDefault
'         ShowStatus ("Ready")
         
      End If
          
      Call dbgCuttings_RowColChange(0, 0)
      SetupCuttingsButtons
    
   UpdateFlagCount
    
    
  '  If there are no cuttings, prompt for one
     If rs_Cuttings.RecordCount = 0 Then
       bForcingAddCutting = True
       btnAddCuttings_Click
     End If
  
 End If
    
exit_sub:
    RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans = True Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    LogError lErr, sErr, Me.Name & ".btnDeleteCuttings_Click"
    Resume Next 'exit_sub
    
End Sub


Private Sub btnDeleteCuttings_GotFocus()
'
'On Error GoTo err_handler
'ThisModule = Me.Name & ".btnDeleteCuttings_GotFocus"
'
'    If bLithologyNeedsValidation Then
'      ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology (tabLithology.Tab)
'            UpdateSummaryField
'            UpdateSumTotal
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
'
End Sub


Private Sub btnDeleteLith_Click()
Dim i As Integer
Dim sTxt As String
Dim iCurrLith As Integer
Dim lErr As Long
Dim sErr As String
Dim bInTrans As Boolean
Dim icol As Integer
Dim N As Integer
Dim sBookmark As String

   On Error GoTo err_handler
   
   sBookmark = dbgCuttings.Bookmark
   
   'ThisModule = Me.Name & ".btnDeleteLith_Click"
   
   If rs_Cuttings.EOF Then
      Exit Sub
   End If
    
   If bLithologyNeedsValidation Then
      iCurrentLith = tabLithology.Tab
      ' There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
         Exit Sub
      Else
         WriteThisLithology (tabLithology.Tab)
         UpdateSummaryField
         UpdateSumTotal
         DoBatchUpdate
         UpdateFlagCount
      End If
   End If
   ' Lithology validates OK...
    
    
   ' Let's delete this lithology
   ' First, confirm
   sTxt = "Delete this Lithology?" & vbCr & vbCr
   sTxt = sTxt & Chr$(34) & tabLithology.TabCaption(tabLithology.Tab) & Chr$(34)

   If MsgBox(sTxt, vbExclamation + vbYesNo, "Cuttings Description Header") <> vbYes Then
      Exit Sub
   End If
    
   N = rs_Lithologies.RecordCount
   ' Delete the lithology
   iCurrLith = tabLithology.Tab
   sTxt = "Seq = " & Str$(iCurrLith + 1)
   rs_Lithologies.MoveFirst
   rs_Lithologies.Find sTxt
    
   ' Couldn't find the lithology which matched this tab
   If rs_Lithologies.EOF Then
      MsgBox "Lithology Sequence Error", vbExclamation + vbOKOnly, "Cuttings Description Header"
      Exit Sub
   End If
    
   ' Renumber the lithologies.  Lithologies are ORDERed in the
   '   recordset by [Sequence].  The current record is now the
   '   first after the deleted lithology
   rs_Lithologies.Delete
   DataChanged = True

   N = rs_Lithologies.RecordCount
   If N > 0 Then
      rs_Lithologies.MoveFirst
      For i = 1 To N
         'rs_Lithologies.Edit
         rs_Lithologies.Fields("Seq").value = i
         rs_Lithologies.Update
         rs_Lithologies.MoveNext
      Next i
   End If
    
   'This Code has been replaced with the code above.
   'Do Until (dsLithologies.Recordset.EOF)
   '    i = dsLithologies.Recordset.Fields("Sequence").Value
   '    dsLithologies.Recordset.Edit
   '    dsLithologies.Recordset.Fields("Sequence").Value = i - 1
   '    dsLithologies.Recordset.Update
   '    dsLithologies.Recordset.MoveNext
   'Loop
    
   DataChanged = True
   SetupLithTabs
   UpdateSummaryField
   UpdateSumTotal
   DoBatchUpdate
   icol = dbgCuttings.Col
   dbgCuttings.ReBind
   dbgCuttings.LeftCol = cLeftCol
   dbgCuttings.FirstRow = cFirstRow
   dbgCuttings.Col = icol
   bLithologyNeedsValidation = False
    
    
   UpdateFlagCount
   
   On Error Resume Next
   rs_Cuttings.AbsolutePosition = CLng(sBookmark)
   
   dbgCuttings.Bookmark = CStr(rs_Cuttings.AbsolutePosition)
exit_sub:
   RWEB_Close
   Exit Sub
  
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   If bInTrans Then
      cnRweb.RollbackTrans
      bInTrans = False
   End If
   LogError lErr, sErr, Me.Name & ".btnDeleteLith_Click"
   Resume Next 'exit_sub
  
End Sub

Private Sub btnEditCuttings_Click()
    
' Dim rsClone As DAO.Recordset
  Dim bNoPrevious As Boolean
  Dim lThisSeq As String
  Dim sSql As String
  Dim dDateBefore As Date
  Dim dDateAfter As Date
  Dim save_bm As Variant
  Dim lBackColour As Long
  Dim bLocked As Boolean
  Dim i As Long
  Dim sCap As String
  Dim X As Variant
  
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
      UpdateFlagCount
    End If
  End If

  
' Edit cutting
  Load frmCuttingsAddEdit
      
  With frmCuttingsAddEdit
      
  ' Set initial textboxes here
    bEditOK = bWriteOK And modMain.blnWriteCuttings And Current.Well.HoleID = rs_Cuttings!HoleID
     
    lBackColour = IIf(bEditOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
    bLocked = IIf(bEditOK, False, True)
    
  ' convert depths into output display units
  ' Top
    Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
    X = cu.getX(stbl, fld.Name, fld.value)
    .txtTop.Text = IIf(IsNull(X), "", Format(X, "0.00"))
    
    sCap = .lblTop.Caption
    .lblTop.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
  ' Bottom
    Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
    X = cu.getX(stbl, fld.Name, fld.value)
    .txtBottom.Text = IIf(IsNull(X), "", Format(X, "0.00"))
    
    sCap = .lblBottom.Caption
    .lblBottom.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    

  ' Interval
    Set fld = rs_Cuttings.Fields("Sample_Interval")
    X = cu.getX(stbl, fld.Name, fld.value)
    .txtInterval.Text = IIf(IsNull(X), "", Format(X, "0.00"))
    
    sCap = .lblInterval.Caption
    .lblInterval.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    
   
    .txtTop.Locked = bLocked
    .txtTop.BackColor = lBackColour
    
 '  .txtBottom.Text = rs_Cuttings.Fields("Interval_Bottom_Depth").Value
    .txtBottom.Locked = bLocked
    .txtBottom.BackColor = lBackColour
    
 '  .txtInterval.Text = rs_Cuttings.Fields("Sample_Interval").Value
    .txtInterval.Locked = bLocked
    .txtInterval.BackColor = lBackColour
    
    If Not IsNull(rs_Cuttings.Fields("Calcimetry_Ca").value) Then
      .txtCalcite.Text = rs_Cuttings.Fields("Calcimetry_Ca").value
    Else
      .txtCalcite.Text = ""
    End If
    .txtCalcite.Locked = bLocked
    .txtCalcite.BackColor = lBackColour
    
    If Not IsNull(rs_Cuttings.Fields("Calcimetry_mg").value) Then
      .txtDolomite.Text = rs_Cuttings.Fields("Calcimetry_mg").value
    Else
      .txtDolomite.Text = ""
    End If
    .txtDolomite.Locked = bLocked
    .txtDolomite.BackColor = lBackColour
        
    .txtQFT.Text = "" & rs_Cuttings.Fields("QFT").value
    .txtQFT.Locked = bLocked
    .txtQFT.BackColor = lBackColour
    
    dDateBefore = rs_Cuttings.Fields("Int_Date").value
    .dtpDate.value = rs_Cuttings.Fields("Int_Date").value
    .dtpDate.Enabled = bEditOK
    
    .txtComments.Text = "" & rs_Cuttings.Fields("Comments").value
    .txtComments.Locked = bLocked
    .txtComments.BackColor = lBackColour
    
    .btnAction.Enabled = bEditOK
    
    lThisSeq = rs_Cuttings.Fields("CDAuto").value
    
  ' Save bookmark
    save_bm = rs_Cuttings.Bookmark
  
    
  ' Show the form
    .InitialiseEdit
    .Show vbModal
    
    If .Retval = ok Then
      ' Add the data in here
      ' rs_Cuttings.Edit
        
        DataChanged = False
        
        If .dtpDate.DataChanged Then
          rs_Cuttings.Fields("Int_Date").value = .dtpDate.value
          DataChanged = True
        End If
        
        
        dDateAfter = .dtpDate.value
     '  rs_Cuttings.Fields("Sample_Interval").Value = .txtInterval.Text
     '  rs_Cuttings.Fields("Interval_Top_Depth").Value = .txtTop.Text
     '  rs_Cuttings.Fields("Interval_Bottom_Depth").Value = .txtBottom.Text
        
        If .txtInterval.DataChanged Then
          Set fld = rs_Cuttings.Fields("Sample_Interval")
          X = IIf(Len(.txtInterval.Text) > 0, .txtInterval.Text, Null)
          rs_Cuttings.Fields("Sample_Interval").value _
            = cu.storeY(stbl, fld.Name, X)
          DataChanged = True
        End If
    
        If .txtTop.DataChanged Then
          Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
          X = IIf(Len(.txtTop.Text) > 0, .txtTop.Text, Null)
          rs_Cuttings.Fields("Interval_Top_Depth").value _
            = cu.storeY(stbl, fld.Name, X)
          DataChanged = True
        End If
         
        If .txtBottom.DataChanged Then
          Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
          X = IIf(Len(.txtBottom.Text) > 0, .txtBottom.Text, Null)
          rs_Cuttings.Fields("Interval_Bottom_Depth").value _
            = cu.storeY(stbl, fld.Name, X)
          DataChanged = True
        End If
         
        If .txtCalcite.DataChanged Then
          If Len(.txtCalcite.Text) = 0 Then
            rs_Cuttings.Fields("Calcimetry_Ca").value = Null 'Nothing
          Else
            rs_Cuttings.Fields("Calcimetry_Ca").value = val(.txtCalcite.Text)
          End If
          DataChanged = True
        End If
        
        If .txtDolomite.DataChanged Then
          If Len(.txtDolomite.Text) = 0 Then
            rs_Cuttings.Fields("Calcimetry_mg").value = Null 'Nothing
          Else
            rs_Cuttings.Fields("Calcimetry_mg").value = val(.txtDolomite.Text)
          End If
          DataChanged = True
        End If
        
        If .txtQFT.DataChanged Then
          If Len(.txtQFT.Text) = 0 Then
            rs_Cuttings.Fields("QFT").value = Null 'Nothing
          Else
            rs_Cuttings.Fields("QFT").value = val(.txtQFT.Text)
          End If
          DataChanged = True
        End If
        
        If .txtComments.DataChanged Then
          rs_Cuttings.Fields("Comments").value = .txtComments.Text
          DataChanged = True
        End If
        
        If DataChanged Then
          rs_Cuttings.Update
          DoBatchUpdate
          
        
      ' save bookmark
      ' save_bm = rs_Cuttings.LastModified
      ' resynch grid
      
          dbgCuttings.ReBind
          rs_Cuttings.Bookmark = save_bm
          dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
          
'         'Update Well Sketch
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Updating Well Sketch...")
'         If IsFormLoaded("frmWellSketch") Then
'            With frmWellSketch
'               .GetCuttingsData
'
'               .DetermineDepthScale
'
'               .DrawSketch
'            End With
'         End If
'         Screen.MousePointer = vbDefault
'         ShowStatus ("Ready")
           
        End If
    End If
    
    
    dDateAfter = .dtpDate.value
    
  End With
  
  Unload frmCuttingsAddEdit
  
    
exit_sub:
  Exit Sub
  
err_handler:
  If Err.Number = -2147217887 Then
    Err.Clear
    Resume Next
  End If
  
  LogError Err.Number, Err.Description, Me.Name & ".btnEditCuttings_Click"
  Resume Next 'exit_sub
  
End Sub

Private Sub btnEditCuttings_GotFocus()
'
'    On Error GoTo err_handler
'    ThisModule = Me.Name & ".btnEditCuttings_GotFocus"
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub

End Sub


Private Sub btnFilter_Click()
    
    On Error Resume Next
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
        UpdateFlagCount
      End If
    End If
    dbgCuttings.Height = frameQuery.Top - dbgCuttings.Top
    btnFilter.Visible = False
    
    frameQuery.Visible = True
    frameQuery.Enabled = True

End Sub

Private Sub btnHideQry_Click()
    frameQuery.Visible = False
    frameQuery.Enabled = False
    btnFilter.Visible = True
    dbgCuttings.Height = frameQuery.Top + frameQuery.Height - 300

End Sub

Private Sub btnImage_Click()
'
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Images form...")'
'
'    Load frmCuttingsImages
'    Screen.MousePointer = vbNormal
'    ShowStatus ("Ready")
'
'    frmCuttingsImages.Show vbModal
  

End Sub

Private Sub btnLithCancel_Click(index As Integer)
    ' If we're editing a tab, then remove that tab
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnLithCancel_Click"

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
    bLithologyNeedsValidation = False
    CancelOK = False
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub


Private Sub btnLithCancel_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    CancelOK = True
End Sub


Private Sub btnLithOK_Click(index As Integer)
Dim s As String
Dim sQual As String
Dim ListIndex As Long
Dim icol As Integer
    
    On Error GoTo err_handler

    iCurrentLith = tabLithology.Tab
    If ValidateLithology Then
    '    'If Len(cmbLithQual(iNTabs).Text) > 0 Then
    '    If Len(dbLithQual(iNTabs).Columns(0).Text) > 0 Then
    '        'cmbLithQual(iNTabs).SelStart = 0
    '        'cmbLithQual(iNTabs).SelLength = 5
    '        'sQual = cmbLithQual(iNTabs).SelText & "."
    '        'cmbLithQual(iNTabs).SelLength = 0
    '        sQual = Left(dbLithQual(iNTabs).Columns(0).Text, 5) & "."
    '    Else
    '        sQual = ""
    '    End If
    '    'tabLithology.TabCaption(iNTabs) = sQual & " " & cmblith(iNTabs).Text & " " & cmbPC(iNTabs).Text & " %"
    '    tabLithology.TabCaption(iNTabs) = sQual & " " & dbLith(iNTabs).Columns(0).Text _
    '      & " " & cmbPC(iNTabs).Text & " %"
        
   '    UpdateTabCaption iNTabs
        
        bEditTab = False
        AddTabDisableControls (False)
        btnLithOK(iNTabs).Visible = False
        btnLithCancel(iNTabs).Visible = False
        
      ' Create lithology with sequence=iNTabs+1
        rs_Lithologies.AddNew
        On Error Resume Next
TryAgain:
        rs_Lithologies.Fields("CLAuto").value = CreateGUID
        If Err.Number = -2147217887 Then
           Err.Clear
           GoTo TryAgain
        End If
        On Error GoTo err_handler
        
'       rs_Lithologies.Fields("Date").Value = dDate
        rs_Lithologies.Fields("CDAuto").value = rs_Cuttings.Fields("CDAuto").value
        rs_Lithologies.Fields("Seq").value = iNTabs + 1
        'ListIndex = cmblith(iNTabs).ListIndex
        'rs_Lithologies.Fields("Lithology").Value = cmblith(iNTabs)
        rs_Lithologies.Fields("Lithology").value = dbLith(iNTabs).Columns(0).value
        'ListIndex = cmbLithQual(iNTabs).ListIndex
        'rs_Lithologies.Fields("Lithology_Qualifier").Value = cmbLithQual(iNTabs)
        If Trim$(dbLithQual(iNTabs).Columns(0).value) <> "" Then
            rs_Lithologies.Fields("Lithology_Qualifier").value = dbLithQual(iNTabs).Columns(0).value
        Else
            rs_Lithologies.Fields("Lithology_Qualifier").value = Null
        End If
        rs_Lithologies.Fields("Lithology_PC").value = cmbPC(iNTabs).Text
        rs_Lithologies.Fields("Fluorescence_PC").value = cmbFluorescencePc(iNTabs).Text
        rs_Lithologies.Fields("Use_for_Report").value = chkUseDescription(iNTabs).value
        s = txtDescription(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_Lithologies.Fields("Descriptions").value = ""
        Else
            rs_Lithologies.Fields("Descriptions").value = s
        End If
        s = txtFluorescence(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_Lithologies.Fields("Fluorescence").value = " "
        Else
            rs_Lithologies.Fields("Fluorescence").value = s
        End If
        rs_Lithologies.Update
        DataChanged = True
    '   rs_Lithologies.Bookmark = rs_Lithologies.LastModified
        
        
        
        btnAddLith.Enabled = rs_Lithologies.RecordCount < MAXTABS
        
        iNTabs = iNTabs + 1
        UpdateSummaryField
        UpdateSumTotal
        DoBatchUpdate
        UpdateFlagCount
        icol = dbgCuttings.Col
        dbgCuttings.ReBind
        dbgCuttings.LeftCol = cLeftCol
        dbgCuttings.FirstRow = cFirstRow
        dbgCuttings.Col = icol
        bLithologyNeedsValidation = False
        
AddTabDisableControls False

        dbgCuttings.Bookmark = CStr(rs_Cuttings.AbsolutePosition)
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  If Err.Number = -2147217887 Then
    Err.Clear
    Resume Next
  End If
  
  LogError Err.Number, Err.Description, Me.Name & ".btnLithOK_Click"
  Resume Next 'exit_sub
  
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
            UpdateFlagCount
        End If
    End If
    ' Lithology validates OK...
    
    DoBatchUpdate
       
    Unload Me
    
    
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnOK_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
  
End Sub

Private Sub btnQuery_Click()
' Dim sSql As String
Dim sSub As String
Dim sFilterLith As String
Dim sFilterCut As String
Dim sFilter As String
Dim sSubSub As String
Dim sSub3 As String
Dim sComma As String
Dim iSelectFlag As Integer
Dim i As Integer
Dim f As Double
Dim lQQual As Long
Dim lQLith As Long
Dim SaveFilter As String
Dim rs_TempLith As ADODB.Recordset
Dim NoLithologyMatches As Boolean
    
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
        UpdateFlagCount
      End If
    End If
    
    
    
    'sOldSql = dsCuttings.RecordSource  '' now set by Initialise
    SaveFilter = rs_Cuttings.Filter
    If Len(SaveFilter) = 1 Then SaveFilter = ""
    
 
    If dbQQual.Text = "" Then
        dbQQual.Text = ANYQUALTEXT
    End If
    If dbQLith.Text = "" Then
        dbQLith.Text = ANYLITHTEXT
    End If
 
    ' Make the textbox values nice
    txtQTop.Text = MakeNice(txtQTop.Text)
    txtQBottom.Text = MakeNice(txtQBottom.Text)
    'If (cmbQQual.Text <> ANYQUALTEXT) Then
    If (dbQQual.Text <> ANYQUALTEXT) Then
      ' cmbQQual.Text = MakeNice(cmbQQual.Text)
        lQQual = dbQQual.Columns(0).value
    End If
    'If (cmbQLith.Text <> ANYLITHTEXT) Then
    If (dbQLith.Text <> ANYLITHTEXT) Then
      ' cmbQLith.Text = MakeNice(cmbQLith.Text)
        lQLith = dbQLith.Columns(0).value
    End If
    cmbQPC.Text = MakeNice(cmbQPC.Text)
    cmbQpc2.Text = MakeNice(cmbQpc2.Text)
       
       
    ' Generate the query string
    ' SELECT * FROM [Cuttings]
    '   WHERE   ( ([WellSeq]=WellId)
    '           AND ([CDAuto] IN *list* ) %
    '           AND ([Top] > Value)         %
    '           AND ([Bottom] < Value)      %
    '           ) ORDER BY [Top]
    '
    ' *list* =
    ' (SELECT [CDAuto] FROM [Lithologies]
    '   WHERE   ( ([Qual] = value)          %
    '           AND ([Lith] = value)        %
    '           AND ([PC] </=/> value)      %
    '           )                           %
    '           )
    ' % = optional
    
  '  sSql = ""
  '  sSql = "SELECT * FROM Cuttings_Description_Header_Table"
  '  sSql = sSql & " WHERE ( ([Well Sequence] = " & Str$(WellID) & ")"
    
    ' Add the lithology query if necessary
    sFilterLith = ""
    If Not (dbQLith.Text = ANYLITHTEXT _
        And dbQQual.Text = ANYQUALTEXT _
        And cmbQPCOperator = "greater than" _
        And cmbQPC = "0" _
        And cmbQPCOperator2.Text = "greater than" _
        And cmbQpc2.Text = "0" _
        And cmbSelectFlag = "No") Then
   '    sSql = sSql & " AND ([CDAuto] IN"
   '    sSql = sSql & " (SELECT [CDAuto] FROM Cuttings_Lithology_Table"
        sSub = ""
        If (dbQQual.Text <> ANYQUALTEXT) Then
            sSub = QAppend(sSub, "(Lithology_Qualifier = " & SqlChar(lQQual) & ")")
        End If
        If (dbQLith.Text <> ANYLITHTEXT) Then
            sSub = QAppend(sSub, "([Lithology] = " & SqlChar(lQLith) & ")")
        End If
        If (cmbQPCOperator = "less than") Then
            sSubSub = " < "
        ElseIf (cmbQPCOperator = "equal to") Then
            sSubSub = " = "
        Else
            sSubSub = " > "
        End If
        
        'Select Flagged Descriptions
        If (cmbSelectFlag = "Yes") Then
            iSelectFlag = 1
            sSub = QAppend(sSub, "(Use_for_Report = " & Str$(iSelectFlag) & ")")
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
            sSub = QAppend(sSub, "(Lithology_PC " & sSubSub & cmbQPC.Text & ")")
        End If
        
        If Not (sSub3 = " > " And S2D(cmbQpc2.Text) = 0) Then
            sSub = QAppend(sSub, "(Fluorescence_PC " & sSub3 & cmbQpc2.Text & ")")
        End If
        
        If Len(sSub) > 0 Then
  '         Debug.Print sSQL
  '         sSql = sSql & " WHERE (([Well Sequence] = " & Str$(WellID) & ") AND " & sSub & ")"
  '         Debug.Print sSQL
            sFilterLith = sSub
        End If
  '     sSql = sSql & ") )"
  '     Debug.Print sSQL
    End If
    
    ' Add the cuttings query
    f = -1#
    sFilterCut = ""
    If (IsValidDouble(txtQTop.Text) And txtQTop.Text <> "") Then
        If (S2D(txtQTop.Text) >= 0#) Then
            f = S2D(txtQTop.Text)
          ' sSql = QAppend(sSql, "(Interval_Top_Depth >= " & txtQTop.Text & ")")
            sFilterCut = QAppend(sFilterCut, "(Interval_Top_Depth >= " & cu.storeY("Cuttings_Description_Header_Table", "Interval_Top_Depth", txtQTop.Text) & ")")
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
         '  sSql = QAppend(sSql, "(Interval_Bottom_Depth <= " & txtQBottom.Text & ")")
            sFilterCut = QAppend(sFilterCut, "(Interval_Bottom_Depth<= " & cu.storeY("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", txtQBottom.Text) & ")")
        End If
    End If
 '  sSql = sSql & ") ORDER BY Interval_Top_Depth"
 '  Debug.Print Now & ">" & sSQL
    
 '  MsgBox sFilter
    
'   Set rs_Cuttings = db.OpenRecordset(sSql, dbOpenDynaset)
'   Set rs_TempCut = New ADODB.Recordset
'   Set rs_TempCut = rs_Cuttings
'   rs_TempCut.Filter = sFilterCut
    rs_Cuttings.Filter = sFilterCut
    If rs_Cuttings.RecordCount = 0 Then GoTo DoReset
      
    
'   refine filter with lithologies criteria
    If Len(sFilterLith) = 0 Then GoTo DoReset
    
    Set rs_TempLith = New ADODB.Recordset
    
    sSub = ""
    sComma = ""
    Do While Not rs_Cuttings.EOF
      Set rs_TempLith = rs_Cuttings.Fields("Lithologies").value
      rs_TempLith.Filter = sFilterLith
      If rs_TempLith.RecordCount > 0 Then
        sSub = sSub & sComma & SqlChar(rs_TempLith![CDAuto])
        sComma = " OR CDAuto= "
      End If
      rs_Cuttings.MoveNext
    Loop
    If Len(sSub) > 0 Then
        NoLithologyMatches = False
        If sFilterCut <> "" Then
            sFilterCut = sFilterCut & " AND "
        End If
        sFilter = sFilterCut & " [CDAuto] = " & sSub
        rs_Cuttings.Filter = sFilter
    Else
      NoLithologyMatches = True
    End If
    
    
    
    
 '  On Error Resume Next
 '  rs_Cuttings.MoveLast
 '  On Error GoTo err_handler
DoReset:
    If (rs_Cuttings.RecordCount = 0 Or NoLithologyMatches) Then
        ' There are no records in this query, revert to old query
        i = MsgBox("There are no cuttings that match this filter criteria." & _
            vbCr & "The last filter criteria will be used.", _
            vbExclamation + vbOKOnly, "Cuttings Filter Criteria")
  
  '     Set rs_Cuttings = db.OpenRecordset(sOldSql, dbOpenDynaset)
        rs_Cuttings.Filter = SaveFilter
        
  '     On Error Resume Next
  '     rs_Cuttings.MoveLast
  '     On Error GoTo err_handler
        
        MaxRow = rs_Cuttings.RecordCount
        dbgCuttings.ReBind
        If MaxRow > 0 Then
          rs_Cuttings.MoveLast
          dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
        End If
        
       'frameCuttings.Caption = "Cuttings Intervals"
        txtQTop.Text = Q1
        txtQBottom.Text = Q2
        'cmbQQual.Text = Q3
        'cmbQLith.Text = Q4
        dbQQual.Columns(0).value = Q3
        dbQLith.Columns(0).value = Q4
        
        cmbQPCOperator.Text = Q5
        cmbQPC.Text = Q6
        cmbQPCOperator2.Text = Q7
        cmbQpc2.Text = Q8
        cmbSelectFlag.ListIndex = 0
    Else
        i = rs_Cuttings.RecordCount
        MaxRow = i
        dbgCuttings.ReBind
        If i > 0 Then
          rs_Cuttings.MoveFirst
          dbgCuttings.Bookmark = MakeBookmark(rs_Cuttings.AbsolutePosition)
        End If
        frameCuttings.ForeColor = &HC0&
        frameCuttings.Caption = "Cuttings Intervals - Filter Criteria Active - " & i & " Records."
        Q1 = txtQTop.Text
        Q2 = txtQBottom.Text
        'Q3 = cmbQQual.Text
        'Q4 = cmbQLith.Text
        Q3 = dbQQual.Columns(0).value
        Q4 = dbQLith.Columns(0).value
        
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
'
'    On Error GoTo err_handler
'    ThisModule = Me.Name & ".btnQuery_GotFocus"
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
'
'
End Sub


Private Sub btnreset_Click()
    
    
    Dim icount As Integer
    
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
        UpdateFlagCount
      End If
    End If
    
    
    dbQLith.Text = ANYLITHTEXT
    dbQQual.Text = ANYQUALTEXT
    cmbQPC.Text = "0"
    cmbQpc2.Text = "0"
    cmbQPCOperator.Text = "greater than"
    cmbQPCOperator2.Text = "greater than"
    cmbSelectFlag.ListIndex = 1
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
    
    rs_Cuttings.Filter = ""

    If Not (rs_Cuttings.EOF) Then
'        Call btnQuery_Click
        btnQuery.value = True
    End If
    
    bNewQuery = False
    btnQuery.Enabled = True 'bNewQuery
    frameCuttings.ForeColor = &H12&
    icount = rs_Cuttings.RecordCount
    frameCuttings.Caption = "Cuttings Intervals - " & icount & " Record(s)"
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnreset_Click"
  Resume exit_sub
  
End Sub

Private Sub btnreset_GotFocus()
'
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".btnreset_GotFocus"
'  Resume exit_sub
'
End Sub


Private Sub btnShowDetails_Click()
     
MsgBox "No link established"

'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Detailed Cuttings Form...")
'    Load frmDetailedCuttings
'    frmDetailedCuttings.InitialiseAdd
'    Screen.MousePointer = vbNormal
'    ShowStatus ("Ready")
'    frmDetailedCuttings.Show vbModal


End Sub


Private Sub btnViewAbbs_Click()
       
   frmAbbreviations.Show vbModal
    
End Sub

Private Sub chkAutoText_Click(index As Integer)
    Dim i As Integer
    Dim v As Integer
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".chkAutoText_Click"
    
    If Not (bIgnoreAutoTextClick) Then
        bIgnoreAutoTextClick = True
        For i = 0 To MAXTABS - 1
            If (i <> index) Then
                chkAutoText(i).value = chkAutoText(index).value
            End If
        Next i
        bIgnoreAutoTextClick = False
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
        
End Sub


Private Sub chkUseDescription_Click(index As Integer)
    Dim i As Integer
    
    i = index
    SetTabStatus (i)

End Sub

Private Sub chkUseDescription_GotFocus(index As Integer)
bLithologyNeedsValidation = True
End Sub



Private Sub chkUseDescription_Validate(index As Integer, Cancel As Boolean)
'   If chkUseDescription(Index) = 1 Then
'      lFlagCount = lFlagCount + 1
'    Else
'      lFlagCount = lFlagCount - 1
'    End If
'    UpdateFlagCount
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
    
    Dim ipc As Integer
    Dim temp As Variant
    Dim s As String
    
    If tabLithology.Visible = False Then Exit Sub
    cmbPC(index).DataChanged = True
    temp = cmbPC(index).Text
    If IsNumeric(cmbPC(index)) Or Len(cmbPC(index)) > 0 Then
        cmbPC(index).Text = temp
        UpdateTabCaption index
    Else
        MsgBox "Enter a Number or Select Total"
    End If

End Sub

Private Sub cmbPC_Click(index As Integer)

    
    Dim ipc As Integer, itpc As Integer
    Dim temp As Variant
    Dim sQual As String
    Dim sTabCaption As String
    Dim i As Integer, ist As Integer, slen As Integer
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".cmbPC_Click"
    
    If IsNumeric(cmbPC(index)) Then ipc = val(cmbPC(index))
    temp = cmbPC(index)
    If temp = "Total" Then
        ' pc = 100 - SUM(all pcs for these lithologies)
        ipc = 100 - UpdateSumTotal(tabLithology.Tab)
        If (ipc > 100) Or (ipc < 0) Then
            ipc = 0
        End If
'        cmbPC(Index).AddItem ipc
'        Temp = cmbPC(Index).ListIndex = 12
'        cmbPC(Index).ItemData(12) = ipc
'        Temp = cmbPC(Index).ItemData(12)
        txtDummy.Text = Trim$(Format$(ipc)) 'Temp
        cmbPC(index).Text = Trim$(Format$(ipc))
'        cmbPC(Index).RemoveItem 12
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
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub



Private Sub cmbPC_GotFocus(index As Integer)
  OldPC = val(cmbPC(index))
  bLithologyNeedsValidation = True
End Sub

Private Sub cmbPC_LostFocus(index As Integer)
If cmbPC(index).Text = "Total" Then
    frmCuttingsHeader.cmbPC(index).Text = val(txtDummy.Text)
End If
End Sub

Private Sub cmbPC_Validate(index As Integer, Cancel As Boolean)
  If Len(cmbPC(index)) = 0 Then
    MsgBox "Field must be greater than or equal to zero"
    cmbPC(index).SetFocus
  End If
End Sub


Private Sub cmbQPC_Change()
   
    
  ' Enable the query button and
  ' perform on-the-fly validation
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
            UpdateFlagCount
        End If
    End If
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub cmbQPC_GotFocus()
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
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
            UpdateFlagCount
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
 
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
            UpdateFlagCount
        End If
    End If
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub cmbQPCOperator_GotFocus()
'
'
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
'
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
            UpdateFlagCount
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here

End Sub


Private Sub cmbSelectFlag_Change()
    bNewQuery = True
    btnQuery.Enabled = True
    cmbSelectFlag.DataChanged = True

End Sub

Private Sub cmbSelectFlag_Click()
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
            UpdateFlagCount
        End If
    End If
    bNewQuery = True
    btnQuery.Enabled = True

End Sub


Private Sub cmbSelectFlag_GotFocus()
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
'            UpdateFlagCount
'        End If
'    End If
'
'
End Sub

Private Sub cmdDiscuss_Click()
'Dim frm As frmDiscussion
'
'   On Error GoTo err_handler
'
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Loading Discussion Form...")
'
'   Set frm = New frmDiscussion
'
'   frm.LinkModule = Cuttings
   Discussions Cuttings
'
'   frm.Show vbModal, Me
'
'exit_sub:
'   ReleaseObject frm
'
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
'
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".cmdDiscuss_Click()"
'   Resume exit_sub
End Sub

Private Sub cmdDocs_Click()
    Dim rpos As Long
    Dim frm As frmDocLinks
    Dim tmprecid As String
    Dim bEdit As Boolean
    Dim bShows As Boolean
    Dim fld As ADODB.Field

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
        UpdateFlagCount
     End If
   End If
 ' Lithology validates OK...


    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(dbgCuttings.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Cuttings.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_Cuttings.Fields("CDAuto").value
        frm.SourceTableName = "Cuttings_Description_Header_Table"

        frm.SourceTitle = "Cutting"
        Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
        frm.SourceItem = CStr(Format(cu.getX(stbl, fld.Name, fld.value), "0.0"))
        
        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        tmprecid = rs_Cuttings.Fields("CDAuto").value
        SetupGridRecordSet tmprecid
            
        bEdit = CuttingsHeader_bEdit    ' set by calling program:
        bShows = CuttingsHeader_bShows  ' may be called from main menu or morning reports

        Initialise bEdit, bShows, tmprecid
    End If
  
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdDocs_Click"
    Resume exit_sub

End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Cuttings_Header"
   Call ConvertGridToExcel(Me, dbgCuttings, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdLessons_Click()
    'Lessons Learnt Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    Dim bEdit As Boolean
    Dim bShows As Boolean
    Dim fld As ADODB.Field
    Dim tmprecid As String
    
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
        UpdateFlagCount
     End If
   End If
 ' Lithology validates OK...

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned
    
    rpos = IndexFromBookmark(dbgCuttings.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Cuttings.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_Cuttings.Fields("CDAuto").value
        frm.SourceTableName = "Cuttings_Description_Header_Table"

        frm.SourceTitle = "Cutting"
        Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
        frm.SourceItem = CStr(Format(cu.getX(stbl, fld.Name, fld.value), "0.0"))
        
        frm.Show vbModal, Me
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
        tmprecid = rs_Cuttings.Fields("CDAuto").value
        SetupGridRecordSet tmprecid
            
        bEdit = CuttingsHeader_bEdit    ' set by calling program:
        bShows = CuttingsHeader_bShows  ' may be called from main menu or morning reports

        Initialise bEdit, bShows, tmprecid
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
    Resume exit_sub

End Sub

Private Sub dbgCuttings_Click()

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
            UpdateFlagCount
            dbgCuttings.ReBind
            dbgCuttings.FirstRow = cFirstRow
            dbgCuttings.LeftCol = cLeftCol
        End If
    End If
    
End Sub

' Disabled in 5.11.2. Use cmdLessons and cmdDoc to open Lessons Learned and Document modules.
'Private Sub dbgCuttings_DblClick()
'    If dbgCuttings.Bookmark = 0 Then Exit Sub
'    Select Case dbgCuttings.Col
'        Case 8
'            cmdLessons.SetFocus
'            cmdLessons_Click
'        Case 9
'            cmdDocs.SetFocus
'            cmdDocs_Click
'        Case Else
'            Exit Sub
'    End Select
'End Sub

Private Sub dbgCuttings_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    Dim tmpstyle As TrueDBGrid80.StyleDisp
    Dim lOldPos As Long
    
    lOldPos = rs_Cuttings.AbsolutePosition
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Cuttings.AbsolutePosition = rpos
        
        If Col = 8 Then
            If Not IsNull(rs_Cuttings.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgCuttings.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgCuttings.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 9 Then
            If Not IsNull(rs_Cuttings.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgCuttings.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgCuttings.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    
      On Error Resume Next
      rs_Cuttings.AbsolutePosition = lOldPos
    End If
        
   
    ReleaseObject tmpstyle
    
End Sub

Private Sub dbgCuttings_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
 ' Dim rpos
 ' rpos = IndexFromBookmark(Bookmark, 0)
 ' If rpos >= abs_Start Then
 '   rs_Cuttings.AbsolutePosition = rpos
 '  If rs_Cuttings!HoleId <> HoleId Then
 '  dbgCuttings.RefetchRow Bookmark
    
    rs_clone.AbsolutePosition = Int(Bookmark)
    
    If rs_clone!HoleID <> Current.Well.HoleID Then
      RowStyle.BackColor = &H8000000F   'Grey
    Else
      RowStyle.BackColor = &H80000005   'Window Background
    End If
  
End Sub



Private Sub dbgCuttings_FirstRowChange(ByVal SplitIndex As Integer)
  cFirstRow = dbgCuttings.FirstRow
End Sub

Private Sub dbgCuttings_LeftColChange(ByVal SplitIndex As Integer)
  cLeftCol = dbgCuttings.LeftCol
End Sub

Private Sub dbgCuttings_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

    Dim i As Integer
    Dim bm As String
    Dim rpos As Long
    Dim Xtop As Variant
    Dim xBottom As Variant
    Dim bSetLith As Boolean
    
  
    On Error GoTo err_handler
    
    
    rpos = IndexFromBookmark(dbgCuttings.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
   '  store any changes pending to lithologies in previous cuttings record
      If rs_Lithologies.State = adStateOpen Then
         If rs_Lithologies.BOF = False _
           And rs_Lithologies.EOF = False _
         Then
           If rs_Lithologies.Status >= adRecNew _
             And rs_Lithologies.Status < adRecUnmodified _
           Then
             RWEB_Open
             Set rs_Lithologies.ActiveConnection = cnRweb
             rs_Lithologies.UpdateBatch
             Set rs_Lithologies.ActiveConnection = Nothing
             RWEB_Close
           End If
         End If
      End If
   
      bSetLith = IsNull(LastRow) Or Len(LastRow) = 0
      If Not bSetLith Then bSetLith = rpos <> CLng(LastRow)
      If bSetLith Then
        rs_Cuttings.AbsolutePosition = rpos
       
        Set rs_Lithologies = rs_Cuttings.Fields("Lithologies").value
          
        SetupCuttingsButtons
      
        If Not rs_Cuttings.RecordCount = 0 Then
          Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
          Xtop = cu.getX(stbl, fld.Name, fld.value)
          
          Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
          xBottom = cu.getX(stbl, fld.Name, fld.value)
             
          frameLithologies.Caption = "Interval  " & Format(Xtop, "0.00") & _
            " to " & Format(xBottom, "0.00") & " " & cu.Label
        Else
          frameLithologies.Caption = "No Lithology Intervals"
        End If
        
        UpdateLithologies
        
      End If
    End If
    
    
    
exit_sub:
   RWEB_Close
   Exit Sub
  
err_handler:
'  If Err.Number = -2147217864 Then   'optimization concurrency conflict
'    Err.Clear
'    Resume Next
'  Else
    ThisModule = Me.Name & ".dbgCuttings_RowColChange"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
'  End If
  
End Sub

Private Sub dbgCuttings_SelChange(Cancel As Integer)
   ' Dim rpos As Long
 '
 '   On Error GoTo err_handler
 '   ThisModule = Me.Name & "."
 '
 '   dbgCuttings.SetFocus
 '   rpos = IndexFromBookmark(dbgCuttings.GetBookmark(0), 0)
 '
 '   If rpos >= abs_Start Then _
 '     rs_Cuttings.AbsolutePosition = rpos
 '
 '   'Cancel = True
    
    dbgCuttings.SetFocus
    
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
  
End Sub


Private Sub dbgCuttings_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    ThisModule = Me.Name & ".dbgCuttings_UnboundReadDataEx"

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
    dbgCuttings.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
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
    
    If Not tabLithology.TabVisible(index) Then Exit Sub
    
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
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
            UpdateFlagCount
        End If
    End If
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
            WriteThisLithology (tabLithology.Tab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
            UpdateFlagCount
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
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
End Sub


Private Sub Form_Activate()
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".Form_Activate"
    
    If rs_Cuttings.RecordCount = 0 And bWriteOK And modMain.blnWriteCuttings Then
    ' No cuttings, go automatically to the add screen
      bForcingAddCutting = True
      btnAddCuttings_Click
    End If

    frameQuery.Visible = False
    frameQuery.Enabled = False
    
    btnFilter.Visible = True
    dbgCuttings.Height = frameQuery.Top + frameQuery.Height - 300

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub

End Sub

Private Sub Form_Load()
Dim bEdit As Boolean
Dim sSql As String
Dim sSQL_Lith As String
Dim sSQL_Head As String
Dim sSQL_Shape As String
Dim sParentFilter As String
Dim rs As ADODB.Recordset
Dim i As Long
Dim sCap As String
        
    On Error GoTo err_handler

   FontFormControls Me

   If (Not bWriteOK) Or (Not modMain.blnWriteCuttings) Then
      btnEditCuttings.Caption = "&View..."
   End If

  ' set units conversion object
    Set cu = New UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    stbl = "Cuttings_Description_Header_Table"
      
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
    
    'seup lithology lookups
    SetLitho_Dictionary rsLitho_Dictionary

    SetupGridRecordSet
   
    sSql = "SELECT COUNT(Use_for_Report) AS FlagCount " _
        & " FROM  Cuttings_Lithology_Table CL " _
        & " WHERE Use_for_Report <> 0 " _
        & " AND   CDAuto IN (SELECT CDAuto FROM Cuttings_Description_Header_Table CDH " _
        & "     WHERE HoleId = " & SqlChar(Current.Well.HoleID) & ")"
    
    Set rs = New ADODB.Recordset
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
  
    lFlagCount = 0
    If rs.RecordCount > 0 Then
        lFlagCount = rs!FlagCount
    End If
  
    Set rs_Lithologies = New ADODB.Recordset  'this will be set by UpdateLithologies
    rs_Lithologies.CursorLocation = adUseClient

    'tdbgrid style settings
    Set sShows = dbgCuttings.Styles("Shows")
    Set sFlagged = dbgCuttings.Styles("Flagged")
    
    'bWriteOK = False
    bEdit = CuttingsHeader_bEdit    ' set by calling program:
    bShows = CuttingsHeader_bShows  ' may be called from main menu or morning reports
    
    
    'Lessons Learnt Code
    dbgCuttings.Columns(8).Width = 21 * Screen.TwipsPerPixelX
    dbgCuttings.Columns(8).HeadingStyle.ForegroundPicture = dbgCuttings.Styles("Lesson").ForegroundPicture
    dbgCuttings.Columns(8).HeadingStyle.ForegroundPicturePosition = dbgCuttings.Styles("Lesson").ForegroundPicturePosition
  dbgCuttings.Columns(8).HeadingStyle.TransparentForegroundPicture = True

  dbgCuttings.Columns(9).Width = 21 * Screen.TwipsPerPixelX
  dbgCuttings.Columns(9).HeadingStyle.ForegroundPicture = dbgCuttings.Styles("Document").ForegroundPicture
  dbgCuttings.Columns(9).HeadingStyle.ForegroundPicturePosition = dbgCuttings.Styles("Document").ForegroundPicturePosition
  dbgCuttings.Columns(9).HeadingStyle.TransparentForegroundPicture = True
    
'
'   set units labels on grid-column headings
'
'   depth From
    Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
    sCap = dbgCuttings.Columns(1).Caption
    dbgCuttings.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

'   depth To
    Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
    sCap = dbgCuttings.Columns(2).Caption
    dbgCuttings.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
      
    Initialise bEdit, bShows
 
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  
  rs_Cuttings.Close
  Set rs_Cuttings = Nothing
  rsLitho_Dictionary.Close
  Set rsLitho_Dictionary = Nothing
  
 ' db.Close
 ' Set db = Nothing
 ' dbAutoText.Close
 ' Set dbAutoText = Nothing

   refreshWellSketch

End Sub

Private Sub refreshWellSketch()
   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetCuttingsData
         .GetLithoData  'ARS-20130412
         .GetFTIRData   'ARS-20140514
         
         oldMaxDepth = .MaxY
         .DetermineDepthScale
         newMaxDepth = .MaxY

         If oldMaxDepth = newMaxDepth Then
            .DrawCuttings .picSketch
            .DrawLithology .picSketch
            .DrawFTIR .picSketch
            .DrawHfShow .picSketch
         Else
            .DrawSketch .picSketch
         End If
         
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Sub timAddIndicator_Timer()
'    timAddIndicator.Enabled = False
'    frmAddIndicator.Hide
End Sub


Private Sub tabLithology_Click(PreviousTab As Integer)
    
     Dim i As Integer
     
     On Error GoTo err_handler
     ThisModule = Me.Name & ".tabLithology_Click"
           
     'For i = 0 To 5
     '  If tabLithology.TabEnabled(i) = False Then Exit Sub
     'Next
        
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = PreviousTab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (PreviousTab)
            UpdateSummaryField
            UpdateSumTotal
            DoBatchUpdate
            UpdateFlagCount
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
         chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
         btnAddReport(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
         btnAddReportB(i).Enabled = False
      End If
   Next
   
   'Enable current tab controls
   
   dbLithQual(tabLithology.Tab).Enabled = dbLithQual(tabLithology.Tab).Visible
   dbLith(tabLithology.Tab).Enabled = dbLith(tabLithology.Tab).Visible
   cmbPC(tabLithology.Tab).Enabled = cmbPC(tabLithology.Tab).Visible
   btnLithOK(tabLithology.Tab).Enabled = btnLithOK(tabLithology.Tab).Visible
   btnLithCancel(tabLithology.Tab).Enabled = btnLithCancel(tabLithology.Tab).Visible
   txtDescription(tabLithology.Tab).Enabled = txtDescription(tabLithology.Tab).Visible
   btnAddReport(tabLithology.Tab).Enabled = btnAddReport(tabLithology.Tab).Visible
   cmbFluorescencePc(tabLithology.Tab).Enabled = cmbFluorescencePc(tabLithology.Tab).Visible
   txtFluorescence(tabLithology.Tab).Enabled = txtFluorescence(tabLithology.Tab).Visible
   btnAddReportB(tabLithology.Tab).Enabled = btnAddReportB(tabLithology.Tab).Visible
    
   chkUseDescription(tabLithology.Tab).Enabled = Not txtFluorescence(tabLithology.Tab).Locked
   chkAutoText(tabLithology.Tab).Enabled = Not txtFluorescence(tabLithology.Tab).Locked
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub

End Sub



Private Sub tabLithology_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  CancelOK = False
End Sub


'Private Sub txtDescription_DblClick(Index As Integer)
'Dim speller As Object
'Dim txt As String
'Dim new_txt As String
'Dim pos As Integer
'
'    On Error GoTo OpenError
'    Set speller = CreateObject("Word.Basic")
'    On Error GoTo 0
'
'    speller.FileNew
'    speller.Insert txtDescription(Index).Text
'    speller.ToolsSpelling
'    speller.EditSelectAll
'    txt = speller.Selection()
'    speller.FileExit 2
'
'    If Right$(txt, 1) = vbCr Then _
'        txt = Left$(txt, Len(txt) - 1)
'    new_txt = ""
'    pos = InStr(txt, vbCr)
'    Do While pos > 0
'        new_txt = new_txt & Left$(txt, pos - 1) & vbCrLf
'        txt = Right$(txt, Len(txt) - pos)
'        pos = InStr(txt, vbCr)
'    Loop
'    new_txt = new_txt & txt
'
'    txtDescription(Index).Text = new_txt
'    Exit Sub
'
'OpenError:
'    MsgBox "Error" & Str$(Error.Number) & _
'        " opening Word." & vbCrLf & _
'        Error.Description
'
'End Sub

'Private Sub timSlowDown_Timer()
'        btnAddLith.Value = True
'        timSlowDown.Enabled = False
'End Sub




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


Private Sub txtFluorescence_LostFocus(index As Integer)

  Dim i As Integer
  
  i = index
  SetTabStatus (i)
  
End Sub



Private Sub txtQBottom_Change()
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".txtQBottom_Change"
    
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
 LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub

Private Sub txtQBottom_Click()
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
            UpdateFlagCount
        End If
    End If
End Sub

Private Sub txtQBottom_GotFocus()
'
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
'            UpdateFlagCount
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'

End Sub



Private Sub txtQTop_Change()
    
    
    Dim i As Integer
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

End Sub


Private Sub RemoveNonNumber(c As Control)
    
    
    Dim iCur As Integer

    On Error GoTo err_handler
    ThisModule = Me.Name & ".RemoveNonNumber"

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
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
End Sub

Private Sub txtQTop_Click()
 
    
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
            UpdateFlagCount
        End If
    End If
    
End Sub

Private Sub txtQTop_GotFocus()
'
'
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
'            UpdateFlagCount
'            DoBatchUpdate
'        End If
'    End If
'    ' Lithology validates OK...
'    ' ...Event handler here
'
'

End Sub


Private Sub SetupFluorescencePC(c As Control)
On Error GoTo err_handler

   c.AddItem "0"
   c.AddItem "Nil Dir"
   c.AddItem "Trace"
   c.AddItem "1"
   c.AddItem "2"
   c.AddItem "3"
   c.AddItem "4"
   c.AddItem "5"
   c.AddItem "6"
   c.AddItem "7"
   c.AddItem "8"
   c.AddItem "9"
   c.AddItem "10"
   c.AddItem "20"
   c.AddItem "30"
   c.AddItem "40"
   c.AddItem "50"
   c.AddItem "60"
   c.AddItem "70"
   c.AddItem "80"
   c.AddItem "90"
   c.AddItem "100"
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetupFluorescencePC"
  Resume exit_sub
  
End Sub

Private Sub SendCaptionInfo()
  Dim sCap As String
    
  On Error GoTo err_handler
    
' Send the current caption information to the Add/Edit screen
        
  Set fld = rs_Cuttings.Fields("Interval_Top_Depth")
  sCap = frmCuttingsAddEdit.lblTop.Caption
  frmCuttingsAddEdit.lblTop.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
  Set fld = rs_Cuttings.Fields("Interval_Bottom_Depth")
  sCap = frmCuttingsAddEdit.lblBottom.Caption
  frmCuttingsAddEdit.lblBottom.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
  Set fld = rs_Cuttings.Fields("Sample_Interval")
  sCap = frmCuttingsAddEdit.lblInterval.Caption
  frmCuttingsAddEdit.lblInterval.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
    & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub

Private Sub SetTabStatus(i As Integer)
On Error GoTo err_handler
ThisModule = Me.Name & ".SetTabStatus"

'tabLithology.TabPicture(i) = imlTabPics.ListImages(1).Picture
'   Checks the status of the tabs and loads the appropriate Picture for that tab
   'tabLithology.TabPicture(i) = Nothing
    If S2D(cmbFluorescencePc(i).Text) = 0 And chkUseDescription(i).value = 1 _
      And (Len(txtDescription(i).Text) <= 10 Or txtDescription(i).Text = "as above") Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(2).Picture ' LoadPicture("Flag.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) = 0 And chkUseDescription(i).value = 1 And (Len(txtDescription(i).Text) > 10) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(4).Picture 'LoadPicture("StarFlag.Bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) > 0 And chkUseDescription(i).value = 0 And (Len(txtDescription(i).Text) <= 10 Or txtDescription(i).Text = "as above") Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(1).Picture   'LoadPicture("Show.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) > 0 And chkUseDescription(i).value = 1 And (Len(txtDescription(i).Text) <= 10 Or txtDescription(i).Text = "as above") Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(5).Picture   'LoadPicture("ShowFlag.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) > 0 And chkUseDescription(i).value = 0 And (Len(txtDescription(i).Text) > 10) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(6).Picture   'LoadPicture("StarShow.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) > 0 And chkUseDescription(i).value = 1 And (Len(txtDescription(i).Text) > 10) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(7).Picture   'LoadPicture("StShFlag.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) = 0 And chkUseDescription(i).value = 0 And (Len(txtDescription(i).Text) > 10) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(3).Picture   'LoadPicture("Star.bmp")
    Else
        tabLithology.TabPicture(i) = Nothing
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


