VERSION 4.00
Begin VB.Form frmCuttingsHeader 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cuttings Description Header"
   ClientHeight    =   8130
   ClientLeft      =   420
   ClientTop       =   1350
   ClientWidth     =   11160
   ControlBox      =   0   'False
   Height          =   8535
   HelpContextID   =   1570
   Left            =   360
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8130
   ScaleWidth      =   11160
   Top             =   1005
   Width           =   11280
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   9720
      TabIndex        =   0
      Top             =   7440
      Width           =   1095
   End
   Begin VB.Frame frameLithologies 
      Caption         =   "Interval 1000 to 1010"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   9.75
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   4455
      Left            =   120
      TabIndex        =   24
      Top             =   3600
      Width           =   10935
      Begin VB.CommandButton btnViewAbbs 
         Caption         =   "Abbrev."
         Height          =   375
         Left            =   9600
         TabIndex        =   38
         Top             =   2280
         Width           =   1095
      End
      Begin VB.Timer timSlowDown 
         Enabled         =   0   'False
         Interval        =   300
         Left            =   9960
         Top             =   3120
      End
      Begin VB.Data dsLithologies 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   ""
         Exclusive       =   0   'False
         Height          =   300
         Left            =   9600
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "Cuttings Lithology Table"
         Top             =   1680
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.CommandButton btnDeleteLith 
         Caption         =   "Delete Tab"
         Height          =   375
         Left            =   9600
         TabIndex        =   14
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton btnAddLith 
         Caption         =   "Add Tab"
         Height          =   375
         Left            =   9600
         TabIndex        =   13
         Top             =   240
         Width           =   1095
      End
      Begin TabDlg.SSTab tabLithology 
         Height          =   3975
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   9135
         _version        =   65536
         _extentx        =   16113
         _extenty        =   7011
         _stockprops     =   15
         caption         =   "Tab 0"
         tabsperrow      =   3
         tab             =   0
         taborientation  =   0
         tabs            =   6
         style           =   0
         tabmaxwidth     =   0
         tabheight       =   529
         tab(0).controlcount=   14
         tab(0).controlenabled=   -1  'True
         tab(0).control(0)=   "Label7(0)"
         tab(0).control(1)=   "Label6(0)"
         tab(0).control(2)=   "Label8(0)"
         tab(0).control(3)=   "txtDescription(0)"
         tab(0).control(4)=   "cmbLith(0)"
         tab(0).control(5)=   "cmbLithQual(0)"
         tab(0).control(6)=   "btnLithOK(0)"
         tab(0).control(7)=   "btnLithCancel(0)"
         tab(0).control(8)=   "chkAutoText(0)"
         tab(0).control(9)=   "cmbPC(0)"
         tab(0).control(10)=   "cmbFluorescencePc(0)"
         tab(0).control(11)=   "btnAddReport(0)"
         tab(0).control(12)=   "txtFluorescence(0)"
         tab(0).control(13)=   "btnAddReportB(0)"
         tab(1).controlcount=   14
         tab(1).controlenabled=   0   'False
         tab(1).control(0)=   "Label7(1)"
         tab(1).control(1)=   "Label6(1)"
         tab(1).control(2)=   "Label8(1)"
         tab(1).control(3)=   "cmbFluorescencePc(1)"
         tab(1).control(4)=   "cmbPC(1)"
         tab(1).control(5)=   "chkAutoText(1)"
         tab(1).control(6)=   "cmbLithQual(1)"
         tab(1).control(7)=   "cmbLith(1)"
         tab(1).control(8)=   "txtFluorescence(1)"
         tab(1).control(9)=   "txtDescription(1)"
         tab(1).control(10)=   "btnAddReport(1)"
         tab(1).control(11)=   "btnLithCancel(1)"
         tab(1).control(12)=   "btnLithOK(1)"
         tab(1).control(13)=   "btnAddReportB(1)"
         tab(2).controlcount=   14
         tab(2).controlenabled=   0   'False
         tab(2).control(0)=   "Label6(2)"
         tab(2).control(1)=   "Label8(2)"
         tab(2).control(2)=   "Label7(2)"
         tab(2).control(3)=   "cmbFluorescencePc(2)"
         tab(2).control(4)=   "cmbPC(2)"
         tab(2).control(5)=   "chkAutoText(2)"
         tab(2).control(6)=   "cmbLithQual(2)"
         tab(2).control(7)=   "cmbLith(2)"
         tab(2).control(8)=   "txtDescription(2)"
         tab(2).control(9)=   "txtFluorescence(2)"
         tab(2).control(10)=   "btnLithCancel(2)"
         tab(2).control(11)=   "btnLithOK(2)"
         tab(2).control(12)=   "btnAddReport(2)"
         tab(2).control(13)=   "btnAddReportB(2)"
         tab(3).controlcount=   14
         tab(3).controlenabled=   0   'False
         tab(3).control(0)=   "Label6(3)"
         tab(3).control(1)=   "Label7(3)"
         tab(3).control(2)=   "Label8(3)"
         tab(3).control(3)=   "cmbFluorescencePc(3)"
         tab(3).control(4)=   "cmbPC(3)"
         tab(3).control(5)=   "chkAutoText(3)"
         tab(3).control(6)=   "btnLithCancel(3)"
         tab(3).control(7)=   "btnLithOK(3)"
         tab(3).control(8)=   "cmbLithQual(3)"
         tab(3).control(9)=   "cmbLith(3)"
         tab(3).control(10)=   "txtDescription(3)"
         tab(3).control(11)=   "txtFluorescence(3)"
         tab(3).control(12)=   "btnAddReport(3)"
         tab(3).control(13)=   "btnAddReportB(3)"
         tab(4).controlcount=   14
         tab(4).controlenabled=   0   'False
         tab(4).control(0)=   "Label6(4)"
         tab(4).control(1)=   "Label7(4)"
         tab(4).control(2)=   "Label8(4)"
         tab(4).control(3)=   "cmbFluorescencePc(4)"
         tab(4).control(4)=   "cmbPC(4)"
         tab(4).control(5)=   "chkAutoText(4)"
         tab(4).control(6)=   "btnLithCancel(4)"
         tab(4).control(7)=   "btnLithOK(4)"
         tab(4).control(8)=   "cmbLithQual(4)"
         tab(4).control(9)=   "cmbLith(4)"
         tab(4).control(10)=   "txtDescription(4)"
         tab(4).control(11)=   "txtFluorescence(4)"
         tab(4).control(12)=   "btnAddReport(4)"
         tab(4).control(13)=   "btnAddReportB(4)"
         tab(5).controlcount=   14
         tab(5).controlenabled=   0   'False
         tab(5).control(0)=   "Label6(5)"
         tab(5).control(1)=   "Label7(5)"
         tab(5).control(2)=   "Label8(5)"
         tab(5).control(3)=   "cmbFluorescencePc(5)"
         tab(5).control(4)=   "cmbPC(5)"
         tab(5).control(5)=   "chkAutoText(5)"
         tab(5).control(6)=   "btnLithCancel(5)"
         tab(5).control(7)=   "btnLithOK(5)"
         tab(5).control(8)=   "cmbLithQual(5)"
         tab(5).control(9)=   "cmbLith(5)"
         tab(5).control(10)=   "txtDescription(5)"
         tab(5).control(11)=   "txtFluorescence(5)"
         tab(5).control(12)=   "btnAddReport(5)"
         tab(5).control(13)=   "btnAddReportB(5)"
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   5
            Left            =   -67200
            TabIndex        =   113
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   4
            Left            =   -67200
            TabIndex        =   112
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   3
            Left            =   -67200
            TabIndex        =   111
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   2
            Left            =   -67200
            TabIndex        =   110
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   1
            Left            =   -67200
            TabIndex        =   109
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReportB 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   0
            Left            =   7800
            TabIndex        =   108
            Top             =   3120
            Width           =   975
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   5
            Left            =   -67200
            TabIndex        =   95
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   106
            Top             =   2880
            Width           =   8535
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   103
            Top             =   1440
            Width           =   8535
         End
         Begin VB.ComboBox cmbLith 
            Height          =   315
            Index           =   5
            ItemData        =   "CUTHEAD2.frx":0000
            Left            =   -72720
            List            =   "CUTHEAD2.frx":0002
            TabIndex        =   102
            Top             =   840
            Width           =   2295
         End
         Begin VB.ComboBox cmbLithQual 
            Height          =   315
            Index           =   5
            ItemData        =   "CUTHEAD2.frx":0004
            Left            =   -74760
            List            =   "CUTHEAD2.frx":0006
            TabIndex        =   101
            Top             =   840
            Width           =   1815
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   5
            Left            =   -67200
            TabIndex        =   100
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   5
            Left            =   -67200
            TabIndex        =   99
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   5
            Left            =   -68880
            TabIndex        =   98
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   5
            ItemData        =   "CUTHEAD2.frx":0008
            Left            =   -70200
            List            =   "CUTHEAD2.frx":000A
            TabIndex        =   97
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   5
            ItemData        =   "CUTHEAD2.frx":000C
            Left            =   -70200
            List            =   "CUTHEAD2.frx":000E
            TabIndex        =   96
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   4
            Left            =   -67200
            TabIndex        =   82
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   93
            Top             =   2880
            Width           =   8535
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   90
            Top             =   1440
            Width           =   8535
         End
         Begin VB.ComboBox cmbLith 
            Height          =   315
            Index           =   4
            ItemData        =   "CUTHEAD2.frx":0010
            Left            =   -72720
            List            =   "CUTHEAD2.frx":0012
            TabIndex        =   89
            Top             =   840
            Width           =   2295
         End
         Begin VB.ComboBox cmbLithQual 
            Height          =   315
            Index           =   4
            ItemData        =   "CUTHEAD2.frx":0014
            Left            =   -74760
            List            =   "CUTHEAD2.frx":0016
            TabIndex        =   88
            Top             =   840
            Width           =   1815
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   4
            Left            =   -67200
            TabIndex        =   87
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   4
            Left            =   -67200
            TabIndex        =   86
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   4
            Left            =   -68880
            TabIndex        =   85
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   4
            ItemData        =   "CUTHEAD2.frx":0018
            Left            =   -70200
            List            =   "CUTHEAD2.frx":001A
            TabIndex        =   84
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   4
            ItemData        =   "CUTHEAD2.frx":001C
            Left            =   -70200
            List            =   "CUTHEAD2.frx":001E
            TabIndex        =   83
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   3
            Left            =   -67200
            TabIndex        =   69
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   80
            Top             =   2880
            Width           =   8535
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   77
            Top             =   1440
            Width           =   8535
         End
         Begin VB.ComboBox cmbLith 
            Height          =   315
            Index           =   3
            ItemData        =   "CUTHEAD2.frx":0020
            Left            =   -72720
            List            =   "CUTHEAD2.frx":0022
            TabIndex        =   76
            Top             =   840
            Width           =   2295
         End
         Begin VB.ComboBox cmbLithQual 
            Height          =   315
            Index           =   3
            ItemData        =   "CUTHEAD2.frx":0024
            Left            =   -74760
            List            =   "CUTHEAD2.frx":0026
            TabIndex        =   75
            Top             =   840
            Width           =   1815
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   3
            Left            =   -67200
            TabIndex        =   74
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   3
            Left            =   -67200
            TabIndex        =   73
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   3
            Left            =   -68880
            TabIndex        =   72
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   3
            ItemData        =   "CUTHEAD2.frx":0028
            Left            =   -70200
            List            =   "CUTHEAD2.frx":002A
            TabIndex        =   71
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   3
            ItemData        =   "CUTHEAD2.frx":002C
            Left            =   -70200
            List            =   "CUTHEAD2.frx":002E
            TabIndex        =   70
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   2
            Left            =   -67200
            TabIndex        =   56
            Top             =   1680
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   2
            Left            =   -67200
            TabIndex        =   67
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   2
            Left            =   -67200
            TabIndex        =   66
            Top             =   1080
            Width           =   975
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   64
            Top             =   2880
            Width           =   8535
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   62
            Top             =   1440
            Width           =   8535
         End
         Begin VB.ComboBox cmbLith 
            Height          =   315
            Index           =   2
            ItemData        =   "CUTHEAD2.frx":0030
            Left            =   -72720
            List            =   "CUTHEAD2.frx":0032
            TabIndex        =   61
            Top             =   840
            Width           =   2295
         End
         Begin VB.ComboBox cmbLithQual 
            Height          =   315
            Index           =   2
            ItemData        =   "CUTHEAD2.frx":0034
            Left            =   -74760
            List            =   "CUTHEAD2.frx":0036
            TabIndex        =   60
            Top             =   840
            Width           =   1815
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   2
            Left            =   -68880
            TabIndex        =   59
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   2
            ItemData        =   "CUTHEAD2.frx":0038
            Left            =   -70200
            List            =   "CUTHEAD2.frx":003A
            TabIndex        =   58
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   2
            ItemData        =   "CUTHEAD2.frx":003C
            Left            =   -70200
            List            =   "CUTHEAD2.frx":003E
            TabIndex        =   57
            Top             =   2520
            Width           =   735
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   1
            Left            =   -67200
            TabIndex        =   55
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   1
            Left            =   -67200
            TabIndex        =   54
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   1
            Left            =   -67200
            TabIndex        =   44
            Top             =   1680
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   50
            Top             =   1440
            Width           =   8535
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   52
            Top             =   2880
            Width           =   8535
         End
         Begin VB.ComboBox cmbLith 
            Height          =   315
            Index           =   1
            ItemData        =   "CUTHEAD2.frx":0040
            Left            =   -72720
            List            =   "CUTHEAD2.frx":0042
            TabIndex        =   49
            Top             =   840
            Width           =   2295
         End
         Begin VB.ComboBox cmbLithQual 
            Height          =   315
            Index           =   1
            ItemData        =   "CUTHEAD2.frx":0044
            Left            =   -74760
            List            =   "CUTHEAD2.frx":0046
            TabIndex        =   48
            Top             =   840
            Width           =   1815
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   1
            Left            =   -68880
            TabIndex        =   47
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   1
            ItemData        =   "CUTHEAD2.frx":0048
            Left            =   -70200
            List            =   "CUTHEAD2.frx":004A
            TabIndex        =   46
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   1
            ItemData        =   "CUTHEAD2.frx":004C
            Left            =   -70200
            List            =   "CUTHEAD2.frx":004E
            TabIndex        =   45
            Top             =   2520
            Width           =   735
         End
         Begin VB.TextBox txtFluorescence 
            Height          =   855
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   42
            Top             =   2880
            Width           =   8535
         End
         Begin VB.CommandButton btnAddReport 
            Caption         =   "Add To Report"
            Height          =   495
            Index           =   0
            Left            =   7800
            TabIndex        =   33
            Top             =   1680
            Width           =   975
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   0
            ItemData        =   "CUTHEAD2.frx":0050
            Left            =   4800
            List            =   "CUTHEAD2.frx":0052
            TabIndex        =   39
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   0
            ItemData        =   "CUTHEAD2.frx":0054
            Left            =   4800
            List            =   "CUTHEAD2.frx":0056
            TabIndex        =   18
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   0
            Left            =   6120
            TabIndex        =   22
            Top             =   2520
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   0
            Left            =   7800
            TabIndex        =   21
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   0
            Left            =   7800
            TabIndex        =   20
            Top             =   720
            Width           =   975
         End
         Begin VB.ComboBox cmbLithQual 
            Height          =   315
            Index           =   0
            ItemData        =   "CUTHEAD2.frx":0058
            Left            =   240
            List            =   "CUTHEAD2.frx":005A
            TabIndex        =   16
            Top             =   840
            Width           =   1815
         End
         Begin VB.ComboBox cmbLith 
            Height          =   315
            Index           =   0
            ItemData        =   "CUTHEAD2.frx":005C
            Left            =   2280
            List            =   "CUTHEAD2.frx":005E
            TabIndex        =   17
            Top             =   840
            Width           =   2295
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   19
            Top             =   1440
            Width           =   8535
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   -74760
            TabIndex        =   107
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   -74760
            TabIndex        =   105
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   5
            Left            =   -69360
            TabIndex        =   104
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   -74760
            TabIndex        =   94
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   -74760
            TabIndex        =   92
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   4
            Left            =   -69360
            TabIndex        =   91
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   -74760
            TabIndex        =   81
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   -74760
            TabIndex        =   79
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   3
            Left            =   -69360
            TabIndex        =   78
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   -74760
            TabIndex        =   68
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   -74760
            TabIndex        =   65
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   2
            Left            =   -69480
            TabIndex        =   63
            Top             =   1005
            Width           =   255
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   -74760
            TabIndex        =   53
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   1
            Left            =   -69480
            TabIndex        =   51
            Top             =   1005
            Width           =   255
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   43
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   -74760
            TabIndex        =   37
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   0
            Left            =   5640
            TabIndex        =   35
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   25
            Top             =   1200
            Width           =   1935
         End
      End
      Begin TabDlg.SSTab tabNoLithologies 
         Height          =   3855
         Left            =   120
         TabIndex        =   36
         Top             =   360
         Width           =   9135
         _version        =   65536
         _extentx        =   16113
         _extenty        =   6800
         _stockprops     =   15
         caption         =   "No Lithologies"
         tabsperrow      =   3
         tab             =   0
         taborientation  =   0
         tabs            =   1
         style           =   0
         tabmaxwidth     =   0
         tabheight       =   529
         tabcaption(0)   =   "No Lithologies"
         tab(0).controlcount=   0
         tab(0).controlenabled=   -1  'True
      End
      Begin VB.Label txtTotal 
         Caption         =   "(Total = 100%)"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   615
         Left            =   9480
         TabIndex        =   32
         Top             =   1320
         Width           =   1245
      End
   End
   Begin VB.Frame frameCuttings 
      Caption         =   "Cuttings Intervals"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   120
      TabIndex        =   23
      Top             =   120
      Width           =   10935
      Begin VB.CommandButton btnFilter 
         Caption         =   "Filter Query"
         Height          =   375
         Left            =   9480
         TabIndex        =   40
         Top             =   2040
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Data dsCuttings 
         Connect         =   "Access"
         DatabaseName    =   ""
         Exclusive       =   0   'False
         Height          =   300
         Left            =   7800
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   720
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Frame frameQuery 
         Caption         =   "Filter criteria"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   120
         TabIndex        =   26
         Top             =   2040
         Width           =   10575
         Begin VB.CommandButton btnHideQry 
            Caption         =   "Hide..."
            Height          =   375
            Left            =   7920
            TabIndex        =   41
            Top             =   720
            Width           =   1215
         End
         Begin VB.ComboBox cmbQPC 
            Height          =   315
            Left            =   3120
            TabIndex        =   10
            Top             =   720
            Width           =   615
         End
         Begin VB.CommandButton btnReset 
            Caption         =   "Reset"
            Height          =   375
            Left            =   9360
            TabIndex        =   12
            Top             =   720
            Width           =   1095
         End
         Begin VB.CommandButton btnQuery 
            Caption         =   "Query"
            Height          =   375
            Left            =   9360
            TabIndex        =   11
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cmbQPCOperator 
            Height          =   315
            ItemData        =   "CUTHEAD2.frx":0060
            Left            =   1320
            List            =   "CUTHEAD2.frx":006D
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   720
            Width           =   1695
         End
         Begin VB.ComboBox cmbQLith 
            Height          =   315
            Left            =   5880
            TabIndex        =   8
            Top             =   240
            Width           =   1455
         End
         Begin VB.ComboBox cmbQQual 
            Height          =   315
            Left            =   4440
            TabIndex        =   7
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox txtQBottom 
            Height          =   285
            Left            =   2880
            TabIndex        =   6
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox txtQTop 
            Height          =   285
            Left            =   1920
            TabIndex        =   5
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "%"
            Height          =   255
            Left            =   3720
            TabIndex        =   31
            Top             =   765
            Width           =   255
         End
         Begin VB.Label Label4 
            Caption         =   "with percentage"
            Height          =   255
            Left            =   120
            TabIndex        =   30
            Top             =   765
            Width           =   1215
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "containing"
            Height          =   270
            Left            =   3480
            TabIndex        =   29
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "to"
            Height          =   375
            Left            =   2520
            TabIndex        =   28
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label1 
            Caption         =   "Show only intervals from"
            Height          =   255
            Left            =   120
            TabIndex        =   27
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.CommandButton btnCopyCuttings 
         Caption         =   "Copy"
         Height          =   375
         Left            =   9480
         TabIndex        =   4
         Top             =   1515
         Width           =   1095
      End
      Begin VB.CommandButton btnAddCuttings 
         Caption         =   "Add New..."
         Height          =   375
         Left            =   9480
         TabIndex        =   1
         Top             =   195
         Width           =   1095
      End
      Begin VB.CommandButton btnEditCuttings 
         Caption         =   "Edit..."
         Height          =   375
         Left            =   9480
         TabIndex        =   2
         Top             =   645
         Width           =   1095
      End
      Begin VB.CommandButton btnDeleteCuttings 
         Caption         =   "Delete"
         Height          =   375
         Left            =   9480
         TabIndex        =   3
         Top             =   1080
         Width           =   1095
      End
      Begin TrueDBGridStd.TDBGridS dbgCuttings 
         Bindings        =   "CUTHEAD2.frx":0094
         Height          =   1695
         Left            =   120
         OleObjectBlob   =   "CUTHEAD2.frx":00A7
         TabIndex        =   34
         Top             =   240
         Width           =   9135
      End
   End
End
Attribute VB_Name = "frmCuttingsHeader"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
' frmCuttingsHeader

Public sReportText As String

Private Const MAXTABS = 6
Private Const TBWIDTH1 = 7455
Private Const TBWIDTH2 = 8535
Private Const NOLITHTEXT = "<no lithologies>"
Private Const ANYLITHTEXT = "<any lithology>"
Private Const ANYQUALTEXT = "<any qualifier>"
Private Const NODESCRIPTIONTEXT = "<none>"
Private Const ASABOVETEXT = "as above"

Private bAllowEditing As Boolean            ' This form is used for editing (not just display)
Private dDate As Date                       ' Date of current cutting
Private lCurrentInterval As Long            ' Current cutting sequence

Private bFirstTime As Boolean               ' = not(any existing cuttings)
Private iNTabs As Integer                   ' Number of tabs for this cutting
Private bEditTab As Boolean                 ' Are we editing a lith tab?
Private bLithologyNeedsValidation As Boolean ' Has the current lithology has been changed?
Private bCurrentlyValidating As Boolean     ' Are we currently validating a tab?
Private bIgnoreRowChange As Boolean         ' Should the dbg RowChange be ignored?
Private bIgnoreAutoTextClick As Boolean     ' Should the autotext check be ignored?
Private bIgnoreUpdates As Boolean           ' Should general updates be allowed?
Private bNewQuery As Boolean                ' There is a new query ready to be activated
Private bFirstGotFocus As Boolean            ' Has the form had the focus before?
Private bForcingAddCutting As Boolean       ' Are we forcing the user to add a cutting?

Private Q1 As String, Q2 As String, Q3 As String    ' These are the strings relating to
Private Q4 As String, Q5 As String, Q6 As String    ' the last valid query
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
    
    bTF = Not (b)
    frameCuttings.Enabled = bTF
    frameQuery.Enabled = bTF
    
    ' The following are always off if editing isn't allowed
    If Not (bAllowEditing) Then
        OldbTF = bTF
        bTF = False
    End If
    btnAddCuttings.Enabled = bTF
    btnEditCuttings.Enabled = bTF
    btnDeleteCuttings.Enabled = bTF
    btnCopyCuttings.Enabled = bTF
    btnAddLith.Enabled = bTF
    btnDeleteLith.Enabled = bTF
    If Not (bAllowEditing) Then
        bTF = OldbTF
    End If
    
    If bTF Then
        btnQuery.Enabled = bNewQuery
    Else
        btnQuery.Enabled = False
    End If
    btnreset.Enabled = bTF
    txtQTop.Enabled = bTF
    txtQBottom.Enabled = bTF
    cmbQQual.Enabled = bTF
    cmbQLith.Enabled = bTF
    cmbQPCOperator.Enabled = bTF
    cmbQPC.Enabled = bTF
    
    dbgCuttings.Enabled = bTF

    btnOK.Enabled = bTF

    bEditTab = b
    
    ' If there are no cuttings, then disable a few buttons
    If dsCuttings.Recordset.EOF Then
        SetupCuttingsButtons
    End If


End Sub
Private Sub AddUpdateLithology(iCurrTab As Integer)
    ' If a tab is "New lithology", then add a
    ' lithology and fill it.
    ' Else, update an existing tab
    
    Dim s As String
    
    ' Move to the first lithology
    On Error Resume Next
        dslithologies.Recordset.MoveFirst
    On Error GoTo 0

    
    If (tabLithology.TabCaption(iCurrTab) = "New Lithology") Then
        ' Add a new lithology
        dslithologies.Recordset.AddNew
        dslithologies.Recordset.Fields("Well Sequence").Value = WellID
        dslithologies.Recordset.Fields("Date").Value = dDate
        dslithologies.Recordset.Fields("Header Sequence").Value = lCurrentInterval
        dslithologies.Recordset.Fields("Sequence").Value = iCurrTab + 1
        
        dslithologies.Recordset.Fields("Lithology").Value = cmbLith(iCurrTab).Text
        dslithologies.Recordset.Fields("Lithology Qualifier").Value = cmbLithQual(iCurrTab).Text
        dslithologies.Recordset.Fields("Lithology pc").Value = cmbPC(iCurrTab).Text
        s = txtDescription(iCurrTab).Text
        If Not (Len(s) > 0) Then
            dslithologies.Recordset.Fields("Description").Value = "<none>"
        Else
            dslithologies.Recordset.Fields("Description").Value = s
        End If
        s = txtFluorescence(iCurrTab).Text
        If Not (Len(s) > 0) Then
            dslithologies.Recordset.Fields("Fluorescence").Value = "<none>"
        Else
            dslithologies.Recordset.Fields("Fluorescence").Value = s
        End If
        dslithologies.Recordset.Update
        
    Else
        ' Update an existing lithology
        tabLithology.TabCaption(iCurrTab) = cmbLith(iCurrTab).Text + " " + cmbPC(iCurrTab).Text + " %"
    End If
    

    
End Sub

Private Sub HandleAutoText(txtBox As Control)
    
    Dim iCursor As Integer, iOffset As Integer
    Dim cThisChar As String
    Dim sMacro As String
    Dim rsFound As Recordset
    Dim sSQL As String, sExpansion As String

    ' Given a textbox control, this Sub finds the last potential shortcut, searches for it in
    '   the AutoText database, and replaces the shortcut with it's expansion

    ' Pick up the potential shortcut by finding the preceding whitespace
    iCursor = txtBox.SelStart
    iOffset = 0
    cThisChar = Mid$(txtBox.Text, iCursor - iOffset, 1)
'    While (((iCursor - iOffset) > 0) And (cThisChar <> " "))
    While (((iCursor - iOffset) > 0) And Not (IsWhiteSpace(cThisChar)))
    iOffset = iOffset + 1
        If ((iCursor - iOffset) > 0) Then
            If ((cThisChar = ",") Or (cThisChar = ".")) Then  'Modified by PB on the 15/6/97
                    Exit Sub
            End If
            cThisChar$ = Mid$(txtBox.Text, iCursor - iOffset, 1)
        End If
    Wend
    sMacro = Mid$(txtBox.Text, iCursor - iOffset + 1, iOffset)
    
    ' Check if this is suitable for a shortcut (ie len>0 and no punctuation)
    If (Len(sMacro) > 0) And (InStr(sMacro, "'") = 0) Then
    
        ' Find the shortcut in the list if possible
        sSQL = "SELECT * FROM [Shortcut Table] WHERE [Shortcut] = '" & sMacro & "'"
        Set rsFound = dbAutoText.OpenRecordset(sSQL)
        If Not (rsFound.EOF) Then
            
            rsFound.MoveFirst
            ' We've got at least one match
            Do While Not rsFound.EOF
                If (sMacro = rsFound.Fields("Shortcut").Value) Then
                    sExpansion = rsFound.Fields("Expansion").Value
                            
                    ' Replace the shortcut with the expansion
                    txtBox.Text = left$(txtBox.Text, iCursor - iOffset) _
                                        & sExpansion _
                                        & Right$(txtBox.Text, Len(txtBox.Text) - iCursor)
                               
                    ' Put the insertion pointer back in its right place!
                    txtBox.SelStart = iCursor - iOffset + Len(sExpansion)
                    
                    ' We've found the first(only) occurence, get outta here!
                    Exit Do
                End If      ' right case
                rsFound.MoveNext
            Loop
        End If      ' Found a match
    End If      ' string is suitable

End Sub

Private Sub HighLightCurrentGridRow()

    Dim i As Integer
    Dim BM As String
    
    
    ' Clear the list of bookmarks
    For i = 0 To dbgCuttings.SelBookmarks.Count - 1
        dbgCuttings.SelBookmarks.Remove (i)
    Next i
    
    ' Add the current row to the bookmarks
    ' dbgCuttings.SelBookmarks.Add (dbgCuttings.Bookmark)
    dbgCuttings.SelBookmarks.Add dsCuttings.Recordset.Bookmark
    
    ' Kill off that pesky cursor
    dbgCuttings.Col = 0
    
    ' Do things if there is a current cutting
    If Not (dsCuttings.Recordset.EOF) Then
        btnEditCuttings.Enabled = True
        btnDeleteCuttings.Enabled = True
        btnCopyCuttings.Enabled = True
        ' Set the lithology frame caption
        ' Changed By PB on the 7/5/97
        frameLithologies.Caption = _
            "Interval  " & _
            Trim(Str$(dsCuttings.Recordset.Fields("Interval Top Depth").Value)) & _
            " to " & Trim(Str$(dsCuttings.Recordset.Fields("Interval Bottom Depth").Value))
        
        
    Else
        btnEditCuttings.Enabled = False
        btnDeleteCuttings.Enabled = False
        btnCopyCuttings.Enabled = False
        ' Set the lithology frame caption
        ' Changed by PB on the 7/5/97
        frameLithologies.Caption = "No Lithology Intervals"
        
        
    End If
    
    UpdateLithologies

End Sub

Public Sub Initialise(bEdit As Boolean)
    ' bEdit = TRUE ;    Allow cuttings/liths to be edited
    ' bEdit = FALSE;    Don't allow cuttings/liths to be edited
    '                   (when adding to reports, ferinstance)
    
    Dim iWidth As Integer
    Dim i As Integer
    
    
    ' Set up the data controls
    dsCuttings.DatabaseName = sDBPathName
    dsCuttings.RecordSource = _
    "SELECT * FROM [Cuttings Description Header Table] " _
    & "WHERE [Well Sequence]=" & Str$(WellID) _
    & " ORDER BY [Interval Top Depth]"
    dsCuttings.Refresh
    
    
    If (dsCuttings.Recordset.EOF) Then
        bFirstTime = True
    Else
        ' Move to deepest cutting
        dsCuttings.Recordset.MoveLast
        HighLightCurrentGridRow
    End If
    SetupCuttingsButtons
    
    tabLithology.Tabs = 6
    Centre Me
    dbgCuttings.ReBind
    dbgCuttings.Refresh
    
    ' Setup grid widths
    iWidth = dbgCuttings.width * 0.9
    dbgCuttings.Columns(0).width = iWidth * 0#
    dbgCuttings.Columns(1).width = iWidth * 0#
    dbgCuttings.Columns(2).width = iWidth * 0#
    dbgCuttings.Columns(3).width = iWidth * 0#
    dbgCuttings.Columns(4).width = iWidth * 0.1
    dbgCuttings.Columns(5).width = iWidth * 0.1
    dbgCuttings.Columns(6).width = iWidth * 0.5
    dbgCuttings.Columns(7).width = iWidth * 0.3
    
    ' Setup all lithology tabs
    For i = 0 To MAXTABS - 1
        cmbLith(i).Clear
        cmbLithQual(i).Clear
        cmbPC(i).Clear
        cmbFluorescencePc(i).Clear                      ' Added By PB on the 23/7/97
        Call SetupLithologyCombo(cmbLith(i))
        Call SetupLithQualCombo(cmbLithQual(i))
        cmbPC(i).AddItem "Total"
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
    
    ' Setup the Query frame
    cmbQLith.Clear
    cmbQQual.Clear
    cmbQPC.Clear
    cmbQLith.AddItem ANYLITHTEXT
    cmbQLith.Text = ANYLITHTEXT
    
    cmbQQual.AddItem ANYQUALTEXT
    cmbQQual.Text = ANYQUALTEXT
    cmbQPC.Text = "0"
    Call SetupLithologyCombo(cmbQLith)
    Call SetupLithQualCombo(cmbQQual)
    Call SetupPCCombo(cmbQPC)
    cmbQPCOperator.Clear
    cmbQPCOperator.AddItem "greater than"
    cmbQPCOperator.AddItem "equal to"
    cmbQPCOperator.AddItem "less than"
    cmbQPCOperator.Text = "greater than"
    txtQTop.Text = "0"
    txtQBottom.Text = ""
    bNewQuery = False
    btnQuery.Enabled = bNewQuery
    Q1 = txtQTop.Text
    Q2 = txtQBottom.Text
    Q3 = cmbQQual.Text
    Q4 = cmbQLith.Text
    Q5 = cmbQPCOperator.Text
    Q6 = cmbQPC.Text
    
    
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
    
    UpdateLithologies
    
    sReportText = ""
    
End Sub



Private Function QAppend(sExisting As String, sAdd As String) As String
        
    ' Used to make up the query string, adding the word AND
    ' as appropriate

    If (Len(sExisting) > 0) Then
        QAppend = sExisting & " AND "
    End If
    QAppend = QAppend & sAdd
    
End Function

Private Sub SetupLithologyCombo(c As Control)
    c.AddItem "Anhydrite"
    c.AddItem "Basalt"
    c.AddItem "Breccia"
    c.AddItem "Calcarenite"
    c.AddItem "Calcilutite"
    c.AddItem "Calcisiltite"
    c.AddItem "Chert"
    c.AddItem "Claystone"
    c.AddItem "Coal"
    c.AddItem "Conglomerate"
    c.AddItem "Coquina"
    c.AddItem "Dolerite"
    c.AddItem "Dolomite"
    c.AddItem "Gypsum"
    c.AddItem "Halite"
    c.AddItem "Limestone"
    c.AddItem "Marl"
    c.AddItem "Metasediments"
    c.AddItem "Mudstone"
    c.AddItem "Sandstone"
    c.AddItem "Shale"
    c.AddItem "Siltstone"
    c.AddItem "Volcanics"
End Sub


Private Sub SetupLithQualCombo(c As Control)
    c.AddItem "Arenaceous"
    c.AddItem "Argillaceous"
    c.AddItem "Arkosic"
    c.AddItem "Calcareous"
    c.AddItem "Carbonaceous"
    c.AddItem "Chalky"
    c.AddItem "Conglomeratic"
    c.AddItem "Dolomitic"
    c.AddItem "Feldspathic"
    c.AddItem "Fossiliferous"
    c.AddItem "Glauconitic"
    c.AddItem "Lithic"
    c.AddItem "Pyritic"
    c.AddItem "Sideritic"
    c.AddItem "Siliceous"
    c.AddItem "Silty"
End Sub

Private Sub SetupCuttingsButtons()
    If dsCuttings.Recordset.EOF Then
        ' No cuttings
        btnDeleteCuttings.Enabled = False
        btnCopyCuttings.Enabled = False
        btnEditCuttings.Enabled = False
        btnAddLith.Enabled = False
        btnDeleteLith.Enabled = False
    Else
        ' Some cuttings
        If bAllowEditing Then
            btnDeleteCuttings.Enabled = True
            btnCopyCuttings.Enabled = True
            btnEditCuttings.Enabled = True
            btnAddLith.Enabled = True
            btnDeleteLith.Enabled = True
        Else
            btnDeleteCuttings.Enabled = False
            btnCopyCuttings.Enabled = False
            btnEditCuttings.Enabled = False
            btnAddLith.Enabled = False
            btnDeleteLith.Enabled = False
        End If
    End If
End Sub

Private Sub SetupPCCombo(c As Control)
    c.AddItem "0"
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
End Sub

Private Sub SetupLithTabs()
    
    Dim i As Integer
    Dim j As Integer
    Dim iPCSum As Integer
    ' Sets up the lithology tabs from the
    ' data control.  Assume the data control
    ' recordset holds all relevant lithologies,
    ' and only the first MAXTABS are relevant (!)
    
    ' Move to the first lithology
    On Error Resume Next
        dslithologies.Recordset.MoveFirst
    On Error GoTo 0
   
    i = 0
    iPCSum = 0
    If Not (dslithologies.Recordset.EOF) Then
        ' Some lithologies to display
        dslithologies.Recordset.MoveFirst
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
    Do While (Not (dslithologies.Recordset.EOF) And (i < MAXTABS))
        tabLithology.TabVisible(i) = True
        tabLithology.TabCaption(i) = "(" & Trim(Str$(i + 1)) & ") " & dslithologies.Recordset.Fields("Lithology").Value _
            & " " & dslithologies.Recordset.Fields("Lithology pc").Value _
            & " %"
        ' Debugging only
        ' tabLithology.TabCaption(i) = tabLithology.TabCaption(i) + " - " + Str$(dslithologies.Recordset.Fields("Sequence").Value)
            
        cmbLith(i).Text = dslithologies.Recordset.Fields("Lithology").Value
        cmbLithQual(i).Text = dslithologies.Recordset.Fields("Lithology Qualifier").Value
        cmbPC(i).Text = dslithologies.Recordset.Fields("Lithology pc").Value
        cmbFluorescencePc(i).Text = "" & dslithologies.Recordset.Fields("Fluorescence pc").Value
        iPCSum = iPCSum + dslithologies.Recordset.Fields("Lithology pc").Value
        txtDescription(i).Text = dslithologies.Recordset.Fields("Description").Value
        txtFluorescence(i).Text = dslithologies.Recordset.Fields("Fluorescence").Value
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        If bAllowEditing Then
            txtDescription(i).width = TBWIDTH2
            txtFluorescence(i).width = TBWIDTH2
            btnAddReport(i).Visible = False
            btnAddReportB(i).Visible = False
            chkAutoText(i).Enabled = True
            cmbLith(i).Enabled = True
            cmbLithQual(i).Enabled = True
            cmbPC(i).Enabled = True
            cmbFluorescencePc(i).Enabled = True         'Modified by PB on the 23/7/97
            txtDescription(i).Locked = False
            txtFluorescence(i).Locked = False
        Else
            txtDescription(i).width = TBWIDTH1
            txtFluorescence(i).width = TBWIDTH1
            btnAddReport(i).Visible = True
            btnAddReportB(i).Visible = True
            chkAutoText(i).Enabled = False
            cmbLith(i).Enabled = False
            cmbLithQual(i).Enabled = False
            cmbPC(i).Enabled = False
            cmbFluorescencePc(i).Enabled = False        'Modified by PB on the 23/7/97
            txtDescription(i).Locked = True
            txtFluorescence(i).Locked = True
        End If
        i = i + 1
        dslithologies.Recordset.MoveNext
    Loop
    iNTabs = i
    ' Clear left-over tabs
    For i = iNTabs To MAXTABS - 1
        cmbLith(i).Text = ""
        cmbLithQual(i).Text = ""
        cmbPC(i).Text = ""
        cmbFluorescencePc(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        tabLithology.TabVisible(i) = False
        If bAllowEditing Then
            txtDescription(i).width = TBWIDTH2
            txtFluorescence(i).width = TBWIDTH2
            btnAddReport(i).Visible = False
            btnAddReportB(i).Visible = False
        Else
            txtDescription(i).width = TBWIDTH1
            txtFluorescence(i).width = TBWIDTH1
            btnAddReport(i).Visible = True
            btnAddReportB(i).Visible = True
        End If
        
    Next i
    
    UpdateSumTotal
    
    tabLithology.Visible = True
    tabNoLithologies.Visible = False
    
    
     
End Sub

Private Sub NoLithologiestoDisplay()

    Dim i As Integer
    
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
        cmbLith(i).Text = ""
        cmbLithQual(i).Text = ""
        cmbPC(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        btnAddReport(i).Visible = False
        btnAddReportB(i).Visible = False
    Next
    UpdateSumTotal

End Sub

Private Sub UpdateLithologies()

    ' Updates the lithology tabs

'    Dim lCurrentInterval As Long
'    Dim dDate As Date

    If dsCuttings.Recordset.EOF Then
        ' No cuttings or lithologies
        NoLithologiestoDisplay
        Exit Sub
    End If
    
    lCurrentInterval = dsCuttings.Recordset.Fields("Sequence").Value
    dDate = dsCuttings.Recordset.Fields("Date").Value
    
    dslithologies.DatabaseName = sDBPathName
'    dslithologies.RecordSource = _
    "SELECT * FROM [Cuttings Lithology Table]" _
    & " WHERE (([Well Sequence] = " & Str$(WellID) _
    & ") AND ([Date] = " & CDate(dDate) _
    & ") AND ([Header Sequence] = " & Str$(lCurrentInterval) _
    & "))"
    ' dslithologies.RecordSource = "SELECT * FROM [Cuttings Lithology Table] WHERE (([Well Sequence] = " _
                             & Str$(WellID) & ") AND ([Header Sequence]= " & Str$(lCurrentInterval) _
                             & ") AND ([Date]= #" & DateValue(dDate) & "#)) ORDER BY [Sequence]"
    dslithologies.RecordSource = _
    "SELECT * FROM [Cuttings Lithology Table] " & _
    "WHERE (([Well Sequence] = " & Str$(WellID) & _
    ") AND ([Header Sequence] = " & Str$(lCurrentInterval) & _
    ") AND ([Date] = DateValue('" & dDate & "') ))" & _
    " ORDER BY [Sequence]"
    dslithologies.Refresh
    
    If (dslithologies.Recordset.EOF) Then
        ' No lithologies
'        tabNoLithologies.Visible = True
'        tabLithology.Visible = False
 '       frameLithologies.Caption = "Lithology Tabs - No Intervals"
        btnDeleteLith.Enabled = False
    Else
        ' Some lithologies
'        tabLithology.Visible = True
'        tabNoLithologies.Visible = False
'        frameLithologies.Caption = _
            "Lithology Tabs for interval " & _
            Str$(dsCuttings.Recordset.Fields("Interval Top Depth").Value) & _
            " to " & Str$(dsCuttings.Recordset.Fields("Interval Bottom Depth").Value)
        If bAllowEditing Then
            btnDeleteLith.Enabled = True
        Else
            btnDeleteLith.Enabled = False
        End If
'        SetupLithTabs
    End If
    
    SetupLithTabs
    
    
End Sub





Private Sub UpdateSummaryField()
    ' Update the one-line summary field
    ' in the cuttings interval
    
    Dim s As String
    Dim l As Integer
    Dim bFirst As Boolean
    
    
    ' Move to the first lithology
    On Error Resume Next
        dslithologies.Recordset.MoveFirst
    On Error GoTo 0

    If Not (dslithologies.Recordset.EOF) Then
        dslithologies.Recordset.MoveFirst
        s = ""
        bFirst = True
        Do Until (dslithologies.Recordset.EOF)
            If Not (bFirst) Then
                s = s & ", "
            End If
            bFirst = False
            s = s & dslithologies.Recordset.Fields("Lithology").Value _
            & " " & Trim(Str$(dslithologies.Recordset.Fields("Lithology pc").Value)) _
            & "%"
            dslithologies.Recordset.MoveNext
            
        Loop
    Else
        s = NOLITHTEXT
    End If
    
    If Not (dsCuttings.Recordset.EOF) Then
        
        dsCuttings.Recordset.Edit
        l = dsCuttings.Recordset.Fields("Summary").Size
        If (Len(s) > l - 3) Then
            s = left$(s, l - 3) & "..."
        End If
        dsCuttings.Recordset.Fields("Summary").Value = s
        dsCuttings.Recordset.Update
        
    End If

End Sub

Private Function UpdateSumTotal(Optional iIgnoreThis) As Integer
    ' Green = &H00008000&
    ' Red = &H000000C0&
    Dim ipc As Integer
    Dim bDontAddAll As Boolean
    
    If dsCuttings.Recordset.EOF Then
        ' No cuttings
        txtTotal.Caption = ""
        UpdateSumTotal = 0
        Exit Function
    End If
    
    
    ' Sum PCs for all lithologies
  ' Move to the first lithology
    On Error Resume Next
        dslithologies.Recordset.MoveFirst
    On Error GoTo 0
    If IsMissing(iIgnoreThis) Then
        bDontAddAll = False
    Else
        bDontAddAll = True
    End If
    
        
    ipc = 0
    Do While Not (dslithologies.Recordset.EOF)
        If Not (bDontAddAll) Then
            ipc = ipc + CInt(dslithologies.Recordset.Fields("Lithology pc").Value)
        ElseIf ((dslithologies.Recordset.Fields("Sequence").Value - 1) <> Int(iIgnoreThis)) Then
            ipc = ipc + CInt(dslithologies.Recordset.Fields("Lithology pc").Value)
        End If
        dslithologies.Recordset.MoveNext
    Loop
    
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
    
End Function

Private Function ValidateLithology() As Boolean
    
    ' Validate the current lithology
    Dim sValidate As String
    Dim iCurrentLith As Integer
    Dim i As Integer
    
    bLithologyNeedsValidation = False
    iCurrentLith = tabLithology.Tab
    
    sValidate = ""
    
    ' Mandatory fields
    If Not (Len(cmbLith(iCurrentLith).Text) > 0) Then
        sValidate = "Lithology" & VMANDATORY
        Call MoveToTextBox(cmbLith(iCurrentLith))
        
    ElseIf Not (Len(cmbPC(iCurrentLith).Text) > 0) Then
        sValidate = "Lithology PC" & VMANDATORY
        Call MoveToTextBox(cmbPC(iCurrentLith))
    
    ' String lengths not too long
    ElseIf (Len(cmbLith(iCurrentLith).Text) > 25) Then
        sValidate = "Lithology Field should be 25 characters or less"
        Call MoveToTextBox(cmbLith(iCurrentLith))
    ElseIf (Len(cmbLithQual(iCurrentLith).Text) > 25) Then
        sValidate = "Lithology Qualifier Field should be 25 characters or less"
        Call MoveToTextBox(cmbLithQual(iCurrentLith))
    
    ' Double fields contain long data only
    ElseIf Not (IsValidDouble(cmbPC(iCurrentLith).Text)) Then
        sValidate = "Lithology %" & VNOTDOUBLE
        Call MoveToTextBox(cmbPC(iCurrentLith))
        
    ElseIf Not (IsValidDouble(cmbFluorescencePc(iCurrentLith).Text)) Then
        sValidate = "Lithology %" & VNOTDOUBLE
        Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
        
    
    ' Double fields contain positive data only
    ElseIf Not (S2D(cmbPC(iCurrentLith).Text) >= 0#) Then
        sValidate = "Lithology % should be greater than zero"
        Call MoveToTextBox(cmbPC(iCurrentLith))
        
    ElseIf Not (S2D(cmbFluorescencePc(iCurrentLith).Text) >= 0# And S2D(cmbFluorescencePc(iCurrentLith).Text) <= 100#) Then
        sValidate = "Fluorescence %" & VOUTOFRANGE
        Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
        
    End If
    
    If sValidate = "" Then
        ' No validation errors
        ValidateLithology = True
        bLithologyNeedsValidation = False
        tabLithology.TabCaption(iCurrentLith) = _
            "(" & Trim(Str$(iCurrentLith + 1)) + ") " & _
            cmbLith(iCurrentLith).Text & " " & _
            cmbPC(iCurrentLith).Text + " %"
            
'        AddUpdateLithology (iCurrentLith)
    Else
        i = MsgBox(sValidate, vbExclamation + vbOKOnly, "Lithology Validation Error")
        ValidateLithology = False
        bLithologyNeedsValidation = True
    End If

End Function


Private Sub WriteThisLithology()
    ' Writes the current tab to the database
    
    Dim iCurrTab As Integer
    Dim i As Integer
    Dim s As String
    
    iCurrTab = tabLithology.Tab
    
    
    s = "Sequence = " & Str$(iCurrTab + 1)
    dslithologies.Recordset.FindFirst s
    
    If Not (dslithologies.Recordset.NoMatch) Then
        ' We've got a match
        dslithologies.Recordset.Edit
        dslithologies.Recordset.Fields("Lithology").Value = cmbLith(iCurrTab).Text
        dslithologies.Recordset.Fields("Lithology Qualifier").Value = cmbLithQual(iCurrTab).Text
        dslithologies.Recordset.Fields("Lithology pc").Value = cmbPC(iCurrTab).Text
        s = txtDescription(iCurrTab).Text
        
        'Modified by PB on the 24/7/97
        If Not (IsNull(cmbFluorescencePc(iCurrTab).Text)) Then
            dslithologies.Recordset.Fields("Fluorescence Pc").Value = cmbFluorescencePc(iCurrTab).Text
        Else
            dslithologies.Recordset.Fields("Fluorescence Pc").Value = 0
        End If
        
        If Not (Len(s) > 0) Then
            dslithologies.Recordset.Fields("Description").Value = "<none>"
        Else
            dslithologies.Recordset.Fields("Description").Value = s
        End If
        s = txtFluorescence(iCurrTab).Text
        If Not (Len(s) > 0) Then
            dslithologies.Recordset.Fields("Fluorescence").Value = "<none>"
        Else
            dslithologies.Recordset.Fields("Fluorescence").Value = s
        End If
        dslithologies.Recordset.Update
    Else
        i = MsgBox("Lithology update error", vbExclamation + vbOKOnly, "Cuttings Description")
    End If
        
 
End Sub

Private Sub btnAddCuttings_Click()

    Dim rsClone As Recordset
    Dim bNoPrevious As Boolean
    Dim lNextSeq As Long
    Dim sSQL As String
    
    
    ' Add cutting
    frmCuttingsAddEdit.InitialiseAdd
    
    ' Set initial textboxes here
'    Set rsClone = dsCuttings.Recordset.Clone
    If dsCuttings.Recordset.EOF Then
        bNoPrevious = True
'    Else
'        rsClone.MovePrevious
'        If rsClone.BOF Then
'            bNoPrevious = True
'        End If
    End If
    ' ------------------------------  What Is This???  Why is the spud date used for cuttings????
    Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset("SELECT * FROM [Well Table] WHERE Sequence = " & Str$(WellID))
    frmCuttingsAddEdit.dEarliestDate = rsClone.Fields("Spud Date").Value
    '-------------------------------------------------------------------------------------
    '  Dates modified By PB on the 26/6/97  -  Uses current system date for the new cutting.
    If Not (bNoPrevious) Then
        ' Get data from previous cutting
        frmCuttingsAddEdit.txtTop.Text = dsCuttings.Recordset.Fields("Interval Bottom Depth").Value
        frmCuttingsAddEdit.txtBottom.Text = dsCuttings.Recordset.Fields("Interval Bottom Depth").Value _
                                          + dsCuttings.Recordset.Fields("Interval").Value
        frmCuttingsAddEdit.txtInterval.Text = dsCuttings.Recordset.Fields("Interval").Value
        frmCuttingsAddEdit.txtDate.Text = Format(Date, "dd/mm/yyyy") 'Format(dsCuttings.Recordset.Fields("Date").Value, "dd/mm/yyyy")
        frmCuttingsAddEdit.txtComments.Text = ""
    Else
        frmCuttingsAddEdit.txtTop.Text = ""
        frmCuttingsAddEdit.txtInterval.Text = "10"
        frmCuttingsAddEdit.txtDate.Text = Format(Date, "dd/mm/yyyy") 'Format(rsClone.Fields("Spud Date").Value, "dd/mm/yyyy")
        frmCuttingsAddEdit.txtComments.Text = ""
    End If
    Set rsClone = Nothing
    
    ' Show the form
    frmCuttingsAddEdit.Show vbModal
    
    If frmCuttingsAddEdit.RetVal = OK Then
        ' Add the data in here
        
        ' First get the next sequence number
        sSQL = "SELECT * FROM [Cuttings Description Header Table] WHERE [Well Sequence] = " _
          & Str$(WellID) & " ORDER BY [Sequence]"
        Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset(sSQL)
        If rsClone.EOF Then
            lNextSeq = 1
        Else
            On Error Resume Next
                rsClone.MoveLast
                lNextSeq = rsClone.Fields("Sequence").Value + 1
            On Error GoTo 0
        End If
        
        ' Create the record
        dsCuttings.Recordset.AddNew
        dsCuttings.Recordset.Fields("Well Sequence").Value = WellID
        dsCuttings.Recordset.Fields("Sequence").Value = lNextSeq
        dsCuttings.Recordset.Fields("Date").Value = frmCuttingsAddEdit.txtDate.Text
        dsCuttings.Recordset.Fields("Interval").Value = frmCuttingsAddEdit.txtInterval.Text
        dsCuttings.Recordset.Fields("Interval Top Depth").Value = frmCuttingsAddEdit.txtTop.Text
        dsCuttings.Recordset.Fields("Interval Bottom Depth").Value = frmCuttingsAddEdit.txtBottom.Text
        dsCuttings.Recordset.Fields("Comments").Value = frmCuttingsAddEdit.txtComments.Text
        dsCuttings.Recordset.Fields("Summary").Value = NOLITHTEXT
        On Error Resume Next
            dsCuttings.Recordset.Update
            dsCuttings.Refresh
            dsCuttings.Recordset.FindFirst "Sequence = " & Str$(lNextSeq)
            HighLightCurrentGridRow
        On Error GoTo 0
        
    ElseIf frmCuttingsAddEdit.RetVal = Cancel Then
        ' User has pressed cancel.  IF there are no
        ' cuttings already, then dump the screen
        If dsCuttings.Recordset.EOF Then
            Hide
        End If
        Exit Sub
    End If
    
        
    ' Enable buttons
    SetupCuttingsButtons
    
    ' Force add lithology always
'    If bForcingAddCutting Then
        bForcingAddCutting = False
        timSlowDown.Interval = 50
        timSlowDown.Enabled = True
'        btnAddLith.Value = True
'    End If
    
EndSub:

End Sub

Private Sub btnAddCuttings_GotFocus()
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnAddLith_Click()
    ' Adds a lithology.  Lithology is validated by
    ' pressing OK and deleted by hitting CANCEL
    
    Dim sMsg As String
    Dim i As Integer
    
    If dsCuttings.Recordset.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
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
    tabLithology.Caption = "New Lithology"
    chkAutoText(iNTabs).Value = CHECKED
    btnLithOK(iNTabs).Visible = True
    btnLithCancel(iNTabs).Visible = True
    
    ' Clear the previous contents
    cmbLith(iNTabs).Text = ""
    cmbLithQual(iNTabs).Text = ""
    cmbPC(iNTabs).Text = ""
    cmbFluorescencePc(iNTabs).Text = 0
    txtDescription(iNTabs).Text = ""
    txtFluorescence(iNTabs).Text = ""
    
    
    ' Only the tabs OK and Cancel buttons are enabled
    AddTabDisableControls (True)
    cmbLith(iNTabs).SetFocus
    
            
    
End Sub






Private Sub btnAddReport_Click(Index As Integer)
    ' Add the description to the report text
    If Len(cmbLithQual(Index).Text) > 0 Then
        sReportText = sReportText & Trim(UCase(cmbLithQual(Index).Text)) & " "
    End If
    If Len(cmbLith(Index).Text) > 0 Then
        sReportText = sReportText & Trim(UCase(cmbLith(Index).Text)) & " "
    End If
    If Len(cmbPC(Index).Text) > 0 Then
        sReportText = sReportText & Trim(UCase(cmbPC(Index).Text)) & "% : "
    End If
    
    sReportText = sReportText & txtDescription(Index).Text & vbCrLf
    
    AddReportIndication
    
End Sub

Private Sub btnAddReportB_Click(Index As Integer)
    
    ' Add the fluorescence to the report text
'    If Len(cmbLithQual(Index).Text) > 0 Then
'        sReportText = sReportText & Trim(UCase(cmbLithQual(Index).Text)) & " "
'    End If
'    If Len(cmbLith(Index).Text) > 0 Then
'        sReportText = sReportText & Trim(UCase(cmbLith(Index).Text)) & " "
'    End If
'    If Len(cmbPC(Index).Text) > 0 Then
'        sReportText = sReportText & Trim(UCase(cmbPC(Index).Text)) & "% : "
'    End If
    
    sReportText = sReportText & txtFluorescence(Index).Text & vbCrLf
    
       
    AddReportIndication
    
End Sub

Private Sub btnCopyCuttings_Click()

    Dim sSQL As String
    Dim iNextSeq As Long
    Dim BM As String
    Dim fInterval As Double
    Dim rsClone As Recordset
    Dim bLastRecord As Boolean
    Dim fLastBottom As Double, fLastInterval As Double
    
    
    ' Ignore this if no record is selected
    If dsCuttings.Recordset.EOF Then
        Exit Sub
    End If
    
    
    On Error GoTo EndSub
         
        ' Is this the last record?
        sSQL = "SELECT * FROM [Cuttings Description Header Table]" _
            & " WHERE ([Well Sequence]=" & Str$(WellID) & ") ORDER BY [Interval Top Depth]"
        Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset(sSQL)
'        Set rsClone = dsCuttings.Recordset.Clone
        rsClone.FindFirst "Sequence = " & dsCuttings.Recordset.Fields("Sequence").Value
        rsClone.MoveNext
        If rsClone.EOF Then
            bLastRecord = True
        Else
            bLastRecord = False
        End If
'        Set rsClone = Nothing
        
        ' Get the details of the last record (of all the
        ' the records, not just the query set)
        rsClone.MoveLast
        fLastBottom = rsClone.Fields("Interval Bottom Depth").Value
        fLastInterval = rsClone.Fields("Interval").Value
        Set rsClone = Nothing
        
    On Error GoTo 0

    
    ' Get the next sequence number
    Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset _
        ("SELECT * FROM [Cuttings Description Header Table]" & _
        " WHERE ([Well Sequence] = " & Str$(WellID) & _
        ") ORDER BY Sequence")
    On Error GoTo EndSub
        rsClone.MoveLast
    On Error GoTo 0
    iNextSeq = rsClone.Fields("Sequence").Value + 1
    
    
    ' Copy the details of this cutting, changing the depths
    Set rsClone = dsCuttings.Recordset.Clone
    rsClone.AddNew
'        rsClone.Fields("Well Sequence").Value = dsCuttings.Recordset.Fields("Well Sequence").Value
'        rsClone.Fields("Date").Value = dsCuttings.Recordset.Fields("Date").Value
'        rsClone.Fields("Sequence").Value = iNextSeq
'        fInterval = dsCuttings.Recordset.Fields("Interval").Value
'        rsClone.Fields("Interval").Value = fInterval
'        rsClone.Fields("Interval Top Depth").Value = dsCuttings.Recordset.Fields("Interval Top Depth").Value + fInterval
'        rsClone.Fields("Interval Bottom Depth").Value = dsCuttings.Recordset.Fields("Interval Bottom Depth").Value + fInterval
'        rsClone.Fields("Summary").Value = dsCuttings.Recordset.Fields("Summary").Value
'        rsClone.Fields("Comments").Value = dsCuttings.Recordset.Fields("Comments").Value

' Modified By PB on the 25/6/97 - Made the copied date equal to the current date,  Comments field not copied

        rsClone.Fields("Well Sequence").Value = dsCuttings.Recordset.Fields("Well Sequence").Value
        rsClone.Fields("Date").Value = dsCuttings.Recordset.Fields("Date").Value    'Format(Date, "dd/mm/yyyy")
        rsClone.Fields("Sequence").Value = iNextSeq
        rsClone.Fields("Interval").Value = fLastInterval
        rsClone.Fields("Interval Top Depth").Value = fLastBottom
        rsClone.Fields("Interval Bottom Depth").Value = fLastBottom + fLastInterval
        rsClone.Fields("Summary").Value = dsCuttings.Recordset.Fields("Summary").Value
        rsClone.Fields("Comments").Value = "<none>" ' dsCuttings.Recordset.Fields("Comments").Value
    rsClone.Update
    
    Set rsClone = Nothing
    
    ' Copy all lithologies
    sSQL = "SELECT * FROM [Cuttings Lithology Table]" & _
        " WHERE (([Well Sequence] = " & Str$(WellID) & ")" & _
        " AND ([Date] = DateValue('" & dsCuttings.Recordset.Fields("Date").Value & "'))" & _
        " AND ([Header Sequence] = " & Str$(dsCuttings.Recordset.Fields("Sequence").Value) & ")" & _
        ") ORDER BY Sequence"
    Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset(sSQL)
    If Not (rsClone.EOF) Then
        Do While Not (rsClone.EOF)
            dslithologies.Recordset.AddNew
            dslithologies.Recordset.Fields("Well Sequence") = rsClone.Fields("Well Sequence").Value
            dslithologies.Recordset.Fields("Date") = rsClone.Fields("Date").Value
            dslithologies.Recordset.Fields("Header Sequence") = iNextSeq
            dslithologies.Recordset.Fields("Sequence") = rsClone.Fields("Sequence").Value
            dslithologies.Recordset.Fields("Lithology") = rsClone.Fields("Lithology").Value
            dslithologies.Recordset.Fields("Lithology Qualifier") = rsClone.Fields("Lithology Qualifier").Value
            dslithologies.Recordset.Fields("Lithology pc") = rsClone.Fields("Lithology pc").Value
            dslithologies.Recordset.Fields("Fluorescence pc") = rsClone.Fields("Fluorescence pc").Value
            If bLastRecord Then
                If (rsClone.Fields("Description").Value = NODESCRIPTIONTEXT) Then
                    dslithologies.Recordset.Fields("Description").Value = NODESCRIPTIONTEXT
                Else
                    dslithologies.Recordset.Fields("Description").Value = ASABOVETEXT
                End If
                If (rsClone.Fields("fluorescence").Value = NODESCRIPTIONTEXT) Then
                    dslithologies.Recordset.Fields("Fluorescence").Value = NODESCRIPTIONTEXT
                Else
                    dslithologies.Recordset.Fields("Fluorescence").Value = ASABOVETEXT
                End If
            Else
                dslithologies.Recordset.Fields("Description") = rsClone.Fields("Description").Value
                dslithologies.Recordset.Fields("Fluorescence") = rsClone.Fields("Fluorescence").Value
            End If
                   
            dslithologies.Recordset.Update
            rsClone.MoveNext
        Loop
    End If
    
    
    ' All done, refresh everything
    dsCuttings.Refresh
    dbgCuttings.Refresh
    Set rsClone = Nothing
    On Error GoTo EndSub
        dsCuttings.Recordset.FindFirst "Sequence = " & iNextSeq
    On Error GoTo 0
    HighLightCurrentGridRow
    SetupCuttingsButtons
    
   
    
EndSub:
End Sub

Private Sub btnCopyCuttings_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnDeleteCuttings_Click()
    
    Dim sMsg As String
    Dim i As Integer
    Dim fThisTop As Double
    
    sMsg = "Delete this cutting and associated lithologies?"
    i = MsgBox(sMsg, vbExclamation + vbYesNo, "Delete Cutting")
    If i = vbNo Then
        Exit Sub
    End If
    
    ' dslithologies points to the lithologies
    ' Move to the first lithology
    On Error Resume Next
        dslithologies.Recordset.MoveFirst
    On Error GoTo 0
    ' Delete the lithologies
    Do While Not (dslithologies.Recordset.EOF)
        dslithologies.Recordset.Delete
        dslithologies.Recordset.MoveNext
    Loop
    
    ' Delete the cutting
    fThisTop = dsCuttings.Recordset.Fields("Interval Top Depth").Value
    If Not (dsCuttings.Recordset.EOF) Then
        dsCuttings.Recordset.Delete
    Else
        i = MsgBox("Couldn't delete cutting", _
            vbOKOnly + vbExclamation, _
            "Delete Cutting")
    End If
    
    dsCuttings.Recordset.MoveFirst
    If dsCuttings.Recordset.EOF Then
        ' There are no cuttings, revert to
        '   initial state
        tabNoLithologies.Visible = True
        tabLithology.Visible = False
        SetupCuttingsButtons
    Else
        dsCuttings.Recordset.FindFirst "[Interval Top Depth] > " & Str$(fThisTop)
        If dsCuttings.Recordset.NoMatch Then
            dsCuttings.Recordset.MoveLast
        End If
        HighLightCurrentGridRow
        UpdateLithologies
    End If
    
    SetupCuttingsButtons
    
    ' If there are no cuttings, prompt for one
    If dsCuttings.Recordset.EOF Then
        bForcingAddCutting = True
        btnAddCuttings.Value = True
    End If
    ' If no cutting is entered then hide the screen
End Sub

Private Sub btnDeleteCuttings_GotFocus()


    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
    
End Sub


Private Sub btnDeleteLith_Click()

    Dim i As Integer
    Dim s As String
    Dim iCurrLith As Integer
    
    If dsCuttings.Recordset.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    
    
    ' Let's delete this lithology
    ' First, confirm
    s = "Delete this Lithology?" & Chr$(13) & Chr$(13)
    s = s & """" & tabLithology.TabCaption(tabLithology.Tab) & """"

    i = MsgBox(s, vbExclamation + vbYesNo, _
                "Cuttings Description Header")
    If (i <> vbYes) Then
        Exit Sub
    End If
    
    ' Delete the lithology
    iCurrLith = tabLithology.Tab
    s = "Sequence = " & Str$(iCurrLith + 1)
    dslithologies.Recordset.FindFirst s
    
    ' Couldn't find the lithology which matched this tab
    If dslithologies.Recordset.NoMatch Then
        i = MsgBox("Lithology Sequence Error", vbExclamation + vbOKOnly, _
                    "Cuttings Description Header")
        Exit Sub
    End If
    
    dslithologies.Recordset.Delete
    dslithologies.Recordset.MoveNext
        
    
    ' Renumber the lithologies.  Lithologies are ORDERed in the
    '   recordset by [Sequence].  The current record is now the
    '   first after the deleted lithology
    Do Until (dslithologies.Recordset.EOF)
        i = dslithologies.Recordset.Fields("Sequence").Value
        dslithologies.Recordset.Edit
        dslithologies.Recordset.Fields("Sequence").Value = i - 1
        dslithologies.Recordset.Update
        dslithologies.Recordset.MoveNext
    Loop
    
    SetupLithTabs
    UpdateSummaryField
    UpdateSumTotal

End Sub

Private Sub btnEditCuttings_Click()

    Dim rsClone As Recordset
    Dim bNoPrevious As Boolean
    Dim lThisSeq As Long
    Dim sSQL As String
    Dim dDateBefore As Date
    Dim dDateAfter As Date
    
    ' Edit cutting
    frmCuttingsAddEdit.InitialiseEdit
    
    Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset("SELECT * FROM [Well Table] WHERE Sequence = " & Str$(WellID))
    frmCuttingsAddEdit.dEarliestDate = rsClone.Fields("Spud Date").Value
    Set rsClone = Nothing

    
    ' Set initial textboxes here
    frmCuttingsAddEdit.txtTop.Text = dsCuttings.Recordset.Fields("Interval Top Depth").Value
    frmCuttingsAddEdit.txtBottom.Text = dsCuttings.Recordset.Fields("Interval Bottom Depth").Value
    frmCuttingsAddEdit.txtInterval.Text = dsCuttings.Recordset.Fields("Interval").Value
    dDateBefore = dsCuttings.Recordset.Fields("Date").Value
    frmCuttingsAddEdit.txtDate.Text = Format(dsCuttings.Recordset.Fields("Date").Value, "dd/mm/yyyy")
    frmCuttingsAddEdit.txtComments.Text = dsCuttings.Recordset.Fields("Comments").Value
    lThisSeq = dsCuttings.Recordset.Fields("Sequence").Value
    
    ' Show the form
    frmCuttingsAddEdit.Show vbModal
    
    If frmCuttingsAddEdit.RetVal = OK Then
        ' Add the data in here
        
        dsCuttings.Recordset.Edit
        dsCuttings.Recordset.Fields("Date").Value = frmCuttingsAddEdit.txtDate.Text
        dDateAfter = CDate(frmCuttingsAddEdit.txtDate.Text)
        dsCuttings.Recordset.Fields("Interval").Value = frmCuttingsAddEdit.txtInterval.Text
        dsCuttings.Recordset.Fields("Interval Top Depth").Value = frmCuttingsAddEdit.txtTop.Text
        dsCuttings.Recordset.Fields("Interval Bottom Depth").Value = frmCuttingsAddEdit.txtBottom.Text
        dsCuttings.Recordset.Fields("Comments").Value = frmCuttingsAddEdit.txtComments.Text
'        dsCuttings.Recordset.Fields("Summary").Value = NOLITHTEXT
        ' *** BugFix : Avoids error 3426
        On Error Resume Next
            dsCuttings.Recordset.Update
            dsCuttings.Refresh
            dsCuttings.Recordset.FindFirst "Sequence = " & Str$(lThisSeq)
            HighLightCurrentGridRow
        On Error GoTo 0
        
    End If
    
    ' If the date has changed, then the dates of it's
    ' associated lithologies must change too.
    If (dDateBefore <> dDateAfter) Then
        ' Get the set of affected lithologies
        sSQL = "SELECT * FROM [Cuttings Lithology Table] WHERE" & _
            "[Well Sequence] = " & Str$(WellID) & _
            " AND [Date] = DateValue('" & dDateBefore & "')" & _
            " AND [Header Sequence] = " & dsCuttings.Recordset.Fields("Sequence").Value
        Set rsClone = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset(sSQL)
        Do While Not (rsClone.EOF)
            rsClone.Edit
            rsClone.Fields("Date").Value = dDateAfter
            rsClone.Update
            rsClone.MoveNext
        Loop
        Set rsClone = Nothing
    End If
End Sub

Private Sub btnEditCuttings_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnFilter_Click()
    dbgCuttings.height = 1695
    btnFilter.Visible = False
    frameQuery.Visible = True

End Sub

Private Sub btnHideQry_Click()
    frameQuery.Visible = False
    btnFilter.Visible = True
    dbgCuttings.height = 3015

End Sub

Private Sub btnLithCancel_Click(Index As Integer)
    ' If we're editing a tab, then remove that tab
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
End Sub

Private Sub btnLithOK_Click(Index As Integer)
    
    Dim s As String

    If ValidateLithology Then
        tabLithology.TabCaption(iNTabs) = "(" & Trim(Str$(iNTabs + 1)) & ") " & cmbLith(iNTabs).Text & " " & cmbPC(iNTabs).Text & " %"

        
        bEditTab = False
        AddTabDisableControls (False)
        btnLithOK(iNTabs).Visible = False
        btnLithCancel(iNTabs).Visible = False
        
        ' Create lithology with sequence=iNTabs+1
        dslithologies.Recordset.AddNew
        dslithologies.Recordset.Fields("Well Sequence").Value = WellID
        dslithologies.Recordset.Fields("Date").Value = dDate
        dslithologies.Recordset.Fields("Header Sequence").Value = lCurrentInterval
        dslithologies.Recordset.Fields("Sequence").Value = iNTabs + 1
        dslithologies.Recordset.Fields("Lithology").Value = cmbLith(iNTabs).Text
        dslithologies.Recordset.Fields("Lithology Qualifier").Value = cmbLithQual(iNTabs).Text
        dslithologies.Recordset.Fields("Lithology pc").Value = cmbPC(iNTabs).Text
        s = txtDescription(iNTabs).Text
        If Not (Len(s) > 0) Then
            dslithologies.Recordset.Fields("Description").Value = "<none>"
        Else
            dslithologies.Recordset.Fields("Description").Value = s
        End If
        s = txtFluorescence(iNTabs).Text
        If Not (Len(s) > 0) Then
            dslithologies.Recordset.Fields("Fluorescence").Value = "<none>"
        Else
            dslithologies.Recordset.Fields("Fluorescence").Value = s
        End If
        dslithologies.Recordset.Update
        dslithologies.Recordset.Bookmark = dslithologies.Recordset.LastModified
        
        iNTabs = iNTabs + 1
        UpdateSummaryField
        UpdateSumTotal
    End If
End Sub


Private Sub btnOK_Click()
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    
    Hide
End Sub











Private Sub btnQuery_Click()

    Dim sSQL As String
    Dim sSub As String
    Dim sSubSub As String
    Dim sOldSQL As String
    Dim i As Integer
    Dim f As Double
    
    sOldSQL = dsCuttings.RecordSource
    
    ' Make the textbox values nice
    txtQTop.Text = MakeNice(txtQTop.Text)
    txtQBottom.Text = MakeNice(txtQBottom.Text)
    If (cmbQQual.Text <> ANYQUALTEXT) Then
        cmbQQual.Text = MakeNice(cmbQQual.Text)
    End If
    If (cmbQLith.Text <> ANYLITHTEXT) Then
        cmbQLith.Text = MakeNice(cmbQLith.Text)
    End If
    cmbQPC.Text = MakeNice(cmbQPC.Text)
       
       
    ' Generate the query string
    ' SELECT * FROM [Cuttings]
    '   WHERE   ( ([WellSeq]=WellId)
    '           AND ([Sequence] IN *list* ) %
    '           AND ([Top] > Value)         %
    '           AND ([Bottom] < Value)      %
    '           ) ORDER BY [Top]
    '
    ' *list* =
    ' (SELECT [HeaderSeq] FROM [Lithologies]
    '   WHERE   ( ([Qual] = value)          %
    '           AND ([Lith] = value)        %
    '           AND ([PC] </=/> value)      %
    '           )                           %
    '           )
    ' % = optional
    
    sSQL = ""
    sSQL = "SELECT * FROM [Cuttings Description Header Table]"
    sSQL = sSQL & " WHERE ( ([Well Sequence] = " & Str$(WellID) & ")"
    
    ' Add the lithology query if necessary
    If Not (cmbQLith.Text = ANYLITHTEXT _
        And cmbQQual.Text = ANYQUALTEXT _
        And cmbQPCOperator = "greater than" _
        And cmbQPC = "0") Then
        sSQL = sSQL & " AND ([Sequence] IN"
        sSQL = sSQL & " (SELECT [Header Sequence] FROM [Cuttings Lithology Table]"
        sSub = ""
        If (cmbQQual.Text <> ANYQUALTEXT) Then
            sSub = QAppend(sSub, "([Lithology Qualifier] = '" & cmbQQual.Text & "')")
        End If
        If (cmbQLith.Text <> ANYLITHTEXT) Then
            sSub = QAppend(sSub, "([Lithology] = '" & cmbQLith.Text & "')")
        End If
        If (cmbQPCOperator = "less than") Then
            sSubSub = " < "
        ElseIf (cmbQPCOperator = "equal to") Then
            sSubSub = " = "
        Else
            sSubSub = " > "
        End If
        If Not (sSubSub = " > " And S2D(cmbQPC.Text) = 0) Then
            sSub = QAppend(sSub, "([Lithology pc] " & sSubSub & cmbQPC.Text & ")")
        End If
        
        If Len(sSub) > 0 Then
            Debug.Print sSQL
            sSQL = sSQL & " WHERE (([Well Sequence] = " & Str$(WellID) & ") AND " & sSub & ")"
            Debug.Print sSQL
        End If
        sSQL = sSQL & ") )"
        Debug.Print sSQL
    End If
    
    ' Add the cuttings query
    f = -1#
    If (IsValidDouble(txtQTop.Text) And txtQTop.Text <> "") Then
        If (S2D(txtQTop.Text) >= 0#) Then
            f = S2D(txtQTop.Text)
            sSQL = QAppend(sSQL, "([Interval Top Depth] >= " & txtQTop.Text & ")")
        End If
    End If
    If (IsValidDouble(txtQBottom.Text) And txtQBottom.Text <> "") Then
        If (S2D(txtQBottom.Text) >= 0#) Then
            If (f >= 0#) And (f > S2D(txtQBottom.Text)) Then
                i = MsgBox("Invalid Filter Criteria." & vbCrLf _
                    & "Bottom Depth must be deeper than Top Depth", _
                    vbOKOnly + vbExclamation, "Invalid Filter Criteria")
                Exit Sub
            End If
            sSQL = QAppend(sSQL, "([Interval Bottom Depth] <= " & txtQBottom.Text & ")")
        End If
    End If
    sSQL = sSQL & ") ORDER BY [Interval Top Depth]"
    'Debug.Print Now & ">" & sSQL
    
    dsCuttings.RecordSource = sSQL
    dsCuttings.Refresh
    
    If (dsCuttings.Recordset.EOF) Then
        ' There are no records in this query, revert to old query
        i = MsgBox("There are no cuttings that match this filter criteria." & _
            Chr$(13) & "The last filter criteria will be used.", _
            vbExclamation + vbOKOnly, "Cuttings Filter Criteria")
        dsCuttings.RecordSource = sOldSQL
        dsCuttings.Refresh
        'frameCuttings.Caption = "Cuttings Intervals"
        txtQTop.Text = Q1
        txtQBottom.Text = Q2
        cmbQQual.Text = Q3
        cmbQLith.Text = Q4
        cmbQPCOperator.Text = Q5
        cmbQPC.Text = Q6

    Else
        frameCuttings.Caption = "Cuttings Intervals - Filter Criteria Active"
        Q1 = txtQTop.Text
        Q2 = txtQBottom.Text
        Q3 = cmbQQual.Text
        Q4 = cmbQLith.Text
        Q5 = cmbQPCOperator.Text
        Q6 = cmbQPC.Text
    End If
    
    SetupLithTabs
    btnQuery.Enabled = False
    
End Sub

Private Sub btnQuery_GotFocus()

    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
 
End Sub


Private Sub btnreset_Click()
    
    cmbQLith.Text = ANYLITHTEXT
    cmbQQual.Text = ANYQUALTEXT
    cmbQPC.Text = "0"
    cmbQPCOperator.Text = "greater than"
    txtQTop.Text = "0"
    txtQBottom.Text = ""
    Q1 = txtQTop.Text
    Q2 = txtQBottom.Text
    Q3 = cmbQQual.Text
    Q4 = cmbQLith.Text
    Q5 = cmbQPCOperator.Text
    Q6 = cmbQPC.Text

    If Not (dsCuttings.Recordset.EOF) Then
'        Call btnQuery_Click
        btnQuery.Value = True
    End If
    
    bNewQuery = False
    btnQuery.Enabled = bNewQuery
    frameCuttings.Caption = "Cuttings Intervals"
End Sub

Private Sub btnreset_GotFocus()
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnViewAbbs_Click()

    If DOLOAD Then
        Load frmAbbreviations
    End If
    frmAbbreviations.Initialise
    frmAbbreviations.Show vbModal
    If DOUNLOAD Then
        Unload frmAbbreviations
    End If

End Sub

Private Sub chkAutoText_Click(Index As Integer)
    Dim i As Integer
    Dim v As Integer
    
    If Not (bIgnoreAutoTextClick) Then
        bIgnoreAutoTextClick = True
        For i = 0 To MAXTABS - 1
            If (i <> Index) Then
                chkAutoText(i).Value = chkAutoText(Index).Value
            End If
        Next i
        bIgnoreAutoTextClick = False
    End If
    
End Sub

Private Sub cmbFluorescencePc_GotFocus(Index As Integer)
    bLithologyNeedsValidation = True
End Sub


Private Sub cmbLith_GotFocus(Index As Integer)
    bLithologyNeedsValidation = True
End Sub



Private Sub cmbLithQual_GotFocus(Index As Integer)
    bLithologyNeedsValidation = True
End Sub



Private Sub cmbPC_Click(Index As Integer)
    Dim ipc As Integer
    If cmbPC(Index).Text = "Total" Then
        ' pc = 100 - SUM(all pcs for these lithologies)
        ipc = 100 - UpdateSumTotal(tabLithology.Tab)
        If (ipc > 100) Or (ipc < 0) Then
            ipc = 0
        End If
        cmbPC(Index).Text = ipc
    End If
    bLithologyNeedsValidation = True
End Sub


Private Sub cmbPC_GotFocus(Index As Integer)
    bLithologyNeedsValidation = True
End Sub


Private Sub cmbQLith_Change()
    bNewQuery = True
    btnQuery.Enabled = True

End Sub

Private Sub cmbQLith_Click()
    bNewQuery = True
    btnQuery.Enabled = True

End Sub


Private Sub cmbQLith_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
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
        
End Sub

Private Sub cmbQPC_Click()
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub cmbQPC_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub





Private Sub cmbQPCOperator_Change()
    bNewQuery = True
    btnQuery.Enabled = True
End Sub

Private Sub cmbQPCOperator_Click()
    bNewQuery = True
    btnQuery.Enabled = True
End Sub


Private Sub cmbQPCOperator_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub cmbQQual_Change()
    
    bNewQuery = True
    btnQuery.Enabled = True

End Sub

Private Sub cmbQQual_Click()
    
    bNewQuery = True
    btnQuery.Enabled = True

End Sub


Private Sub cmbQQual_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub



Private Sub dbgCuttings_GotFocus()
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
End Sub

Private Sub dbgCuttings_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
    
End Sub


Private Sub dbgCuttings_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    
    Dim i As Integer
    Dim BM As String
    
    ' This handler is special.  It needs to
    ' check validity/update summary for the
    ' previous row!
        
    If dsCuttings.Recordset.EOF Then
        Exit Sub
    End If
    
    If Not (bIgnoreRowChange) Then
    
        If bLithologyNeedsValidation Then
            ' There's a lithology that needs validation
            If Not (ValidateLithology) Then
                Exit Sub
            Else
                WriteThisLithology
                
                bIgnoreRowChange = True
                BM = dsCuttings.Recordset.Bookmark
                dsCuttings.Recordset.Bookmark = LastRow
                UpdateSummaryField
                UpdateSumTotal
                dsCuttings.Recordset.Bookmark = BM
                bIgnoreRowChange = False
            End If
        End If
        ' Lithology validates OK...
        ' ...Event handler here
        
        Call HighlightGridRow(dbgCuttings, dsCuttings)
        
        ' Clear the list of bookmarks
'        For i = 0 To dbgCuttings.SelBookmarks.Count - 1
'            dbgCuttings.SelBookmarks.Remove (i)
'        Next i
        
        ' Add the current row to the bookmarks
        ' dbgCuttings.SelBookmarks.Add (dbgCuttings.Bookmark)
'        dbgCuttings.SelBookmarks.Add dsCuttings.Recordset.Bookmark
        
        ' Kill off that pesky cursor
'        dbgCuttings.Col = 0
        
        ' Do things if there is a current cutting
        SetupCuttingsButtons
        If Not (dsCuttings.Recordset.EOF) Then
'            btnEditCuttings.Enabled = True
'            btnDeleteCuttings.Enabled = True
'            btnCopyCuttings.Enabled = True
            ' Set the lithology frame caption
            frameLithologies.Caption = _
                "Lithology Tabs for interval " & _
                Trim(Str$(dsCuttings.Recordset.Fields("Interval Top Depth").Value)) & _
                " to " & Trim(Str$(dsCuttings.Recordset.Fields("Interval Bottom Depth").Value))
            
            
        Else
'            btnEditCuttings.Enabled = False
'            btnDeleteCuttings.Enabled = False
'            btnCopyCuttings.Enabled = False
            ' Set the lithology frame caption
            frameLithologies.Caption = "Lithology Tabs - No Intervals"
            
            
        End If
        
        UpdateLithologies
        
    End If
End Sub


Private Sub dbgCuttings_SelChange(Cancel As Integer)
    Call HighlightGridRow(dbgCuttings, dsCuttings)
    Cancel = True
End Sub


Private Sub Form_Activate()
    If Not (bFirstGotFocus) Then
        bFirstGotFocus = True
        If frmCuttingsHeader.dsCuttings.Recordset.EOF Then
            ' No cuttings, go automatically to the add screen
            bForcingAddCutting = True
            btnAddCuttings.Value = True
        End If
    End If
End Sub

Private Sub tabLithology_Click(PreviousTab As Integer)
    
    Dim iCurrTab As Integer
    
   If bEditTab Then
        ' Go back to previous tab if we're in
        ' the middle of editing it!
        ' The bEditTab modification is
        ' to avoid recursive events
        bEditTab = False
        tabLithology.Tab = PreviousTab
        bEditTab = True
        Exit Sub
    End If
    
    ' Validate the current tab if we need to
    If bLithologyNeedsValidation And Not (bCurrentlyValidating) Then
        bCurrentlyValidating = True
        iCurrTab = tabLithology.Tab
        tabLithology.Tab = PreviousTab
        If ValidateLithology Then
            ' Write the lithology to the database
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
            ' Continue on our merry way
            tabLithology.Tab = iCurrTab
            bLithologyNeedsValidation = False
            bCurrentlyValidating = False
        Else
            bLithologyNeedsValidation = True
            bCurrentlyValidating = False
        End If
    End If
        
End Sub

Private Sub timAddIndicator_Timer()
    timAddIndicator.Enabled = False
    frmAddIndicator.Hide
End Sub

Private Sub timSlowDown_Timer()
        btnAddLith.Value = True
        timSlowDown.Enabled = False
End Sub

Private Sub txtDescription_GotFocus(Index As Integer)
    bLithologyNeedsValidation = True
End Sub


Private Sub txtDescription_KeyPress(Index As Integer, KeyAscii As Integer)

    If (chkAutoText(Index).Value = CHECKED) And ((KeyAscii = 32) Or (KeyAscii = 44) Or (KeyAscii = 46)) Then
        Call HandleAutoText(txtDescription(Index))
    End If      ' Checked and lastchar=<space> or <,> or <.>

End Sub


Private Sub txtFluorescence_GotFocus(Index As Integer)
  bLithologyNeedsValidation = True
End Sub




Private Sub txtFluorescence_KeyPress(Index As Integer, KeyAscii As Integer)
   
    If (chkAutoText(Index).Value = CHECKED) And ((KeyAscii = 32) Or (KeyAscii = 44) Or (KeyAscii = 46)) Then
        Call HandleAutoText(txtFluorescence(Index))
    End If      ' Checked and lastchar=<space> OR <,> OR <.>
End Sub


Private Sub txtQBottom_Change()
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
    
    
End Sub

Private Sub txtQBottom_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub



Private Sub txtQTop_Change()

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

    iCur = c.SelStart
'    c.Text = left$(c.Text, Len(c.Text) - 1)
    c.Text = MakeNumber(c.Text)
    If iCur > 0 Then
        c.SelStart = iCur - 1
    Else
        c.SelStart = 0
    End If

End Sub

Private Sub txtQTop_GotFocus()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub





Private Sub SetupFluorescencePC(c As Control)
    c.AddItem "0"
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

End Sub
