VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmCoreDescriptions 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Core Descriptions"
   ClientHeight    =   7890
   ClientLeft      =   630
   ClientTop       =   1995
   ClientWidth     =   11205
   ControlBox      =   0   'False
   HelpContextID   =   6
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7890
   ScaleWidth      =   11205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame frameLithologies 
      Caption         =   "Core Chip Depth"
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
      Height          =   4335
      Left            =   120
      TabIndex        =   28
      Top             =   3480
      Width           =   10935
      Begin VB.PictureBox frameLithologiesPic 
         BorderStyle     =   0  'None
         Height          =   3945
         Left            =   9330
         ScaleHeight     =   3945
         ScaleWidth      =   1485
         TabIndex        =   104
         TabStop         =   0   'False
         Top             =   240
         Width           =   1485
         Begin VB.CommandButton btnViewAbbs 
            Caption         =   "A&bbrev."
            Height          =   375
            Left            =   240
            TabIndex        =   109
            Top             =   2040
            Width           =   1095
         End
         Begin VB.CommandButton btnDeleteLith 
            Caption         =   "D&elete Tab"
            Height          =   375
            Left            =   240
            TabIndex        =   106
            Top             =   480
            Width           =   1095
         End
         Begin VB.CommandButton btnAddLith 
            Caption         =   "Add &Tab"
            Height          =   375
            Left            =   240
            TabIndex        =   105
            Top             =   0
            Width           =   1095
         End
         Begin VB.CommandButton btnOK 
            Caption         =   "C&lose"
            Height          =   375
            Left            =   240
            TabIndex        =   110
            Top             =   3480
            Width           =   1095
         End
         Begin VB.TextBox txtDummy 
            Height          =   375
            Left            =   480
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label txtTotal 
            Alignment       =   2  'Center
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
            Height          =   615
            Left            =   0
            TabIndex        =   107
            Top             =   1080
            Width           =   1485
         End
      End
      Begin TabDlg.SSTab tabLithology 
         Height          =   3975
         Left            =   120
         TabIndex        =   29
         Top             =   240
         Width           =   9165
         _ExtentX        =   16166
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   6
         TabHeight       =   529
         TabCaption(0)   =   "Tab 0"
         TabPicture(0)   =   "COREDESC.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label9"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label6(0)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label7(0)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label8(0)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "dbLith(0)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "dbLithQual(0)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "cmbFluorescencePc(0)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "cmbPC(0)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "chkAutoText(0)"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "btnLithCancel(0)"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "btnLithOK(0)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "txtDescription(0)"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtFluorescence(0)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).ControlCount=   13
         TabCaption(1)   =   "Tab 1"
         TabPicture(1)   =   "COREDESC.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "cmbPC(1)"
         Tab(1).Control(1)=   "chkAutoText(1)"
         Tab(1).Control(2)=   "btnLithCancel(1)"
         Tab(1).Control(3)=   "btnLithOK(1)"
         Tab(1).Control(4)=   "txtDescription(1)"
         Tab(1).Control(5)=   "txtFluorescence(1)"
         Tab(1).Control(6)=   "cmbFluorescencePc(1)"
         Tab(1).Control(7)=   "dbLithQual(1)"
         Tab(1).Control(8)=   "dbLith(1)"
         Tab(1).Control(9)=   "Label7(1)"
         Tab(1).Control(10)=   "Label8(1)"
         Tab(1).Control(11)=   "Label6(1)"
         Tab(1).ControlCount=   12
         TabCaption(2)   =   "Tab 2"
         TabPicture(2)   =   "COREDESC.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "cmbPC(2)"
         Tab(2).Control(1)=   "chkAutoText(2)"
         Tab(2).Control(2)=   "btnLithCancel(2)"
         Tab(2).Control(3)=   "btnLithOK(2)"
         Tab(2).Control(4)=   "txtDescription(2)"
         Tab(2).Control(5)=   "txtFluorescence(2)"
         Tab(2).Control(6)=   "cmbFluorescencePc(2)"
         Tab(2).Control(7)=   "dbLithQual(2)"
         Tab(2).Control(8)=   "dbLith(2)"
         Tab(2).Control(9)=   "Label7(2)"
         Tab(2).Control(10)=   "Label8(2)"
         Tab(2).Control(11)=   "Label6(2)"
         Tab(2).ControlCount=   12
         TabCaption(3)   =   "Tab 3"
         TabPicture(3)   =   "COREDESC.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Label6(3)"
         Tab(3).Control(1)=   "Label8(3)"
         Tab(3).Control(2)=   "Label7(3)"
         Tab(3).Control(3)=   "dbLith(3)"
         Tab(3).Control(4)=   "dbLithQual(3)"
         Tab(3).Control(5)=   "cmbFluorescencePc(3)"
         Tab(3).Control(6)=   "txtFluorescence(3)"
         Tab(3).Control(7)=   "txtDescription(3)"
         Tab(3).Control(8)=   "btnLithOK(3)"
         Tab(3).Control(9)=   "btnLithCancel(3)"
         Tab(3).Control(10)=   "chkAutoText(3)"
         Tab(3).Control(11)=   "cmbPC(3)"
         Tab(3).ControlCount=   12
         TabCaption(4)   =   "Tab 4"
         TabPicture(4)   =   "COREDESC.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "cmbPC(4)"
         Tab(4).Control(1)=   "chkAutoText(4)"
         Tab(4).Control(2)=   "btnLithCancel(4)"
         Tab(4).Control(3)=   "btnLithOK(4)"
         Tab(4).Control(4)=   "txtDescription(4)"
         Tab(4).Control(5)=   "txtFluorescence(4)"
         Tab(4).Control(6)=   "cmbFluorescencePc(4)"
         Tab(4).Control(7)=   "dbLithQual(4)"
         Tab(4).Control(8)=   "dbLith(4)"
         Tab(4).Control(9)=   "Label7(4)"
         Tab(4).Control(10)=   "Label8(4)"
         Tab(4).Control(11)=   "Label6(4)"
         Tab(4).ControlCount=   12
         TabCaption(5)   =   "Tab 5"
         TabPicture(5)   =   "COREDESC.frx":008C
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "cmbPC(5)"
         Tab(5).Control(1)=   "chkAutoText(5)"
         Tab(5).Control(2)=   "btnLithCancel(5)"
         Tab(5).Control(3)=   "btnLithOK(5)"
         Tab(5).Control(4)=   "txtDescription(5)"
         Tab(5).Control(5)=   "txtFluorescence(5)"
         Tab(5).Control(6)=   "cmbFluorescencePc(5)"
         Tab(5).Control(7)=   "dbLithQual(5)"
         Tab(5).Control(8)=   "dbLith(5)"
         Tab(5).Control(9)=   "Label7(5)"
         Tab(5).Control(10)=   "Label8(5)"
         Tab(5).Control(11)=   "Label6(5)"
         Tab(5).ControlCount=   12
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   855
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   42
            Top             =   2880
            Width           =   8535
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   37
            Top             =   1440
            Width           =   8535
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   0
            Left            =   7800
            TabIndex        =   34
            Top             =   720
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   0
            Left            =   7800
            TabIndex        =   35
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   0
            Left            =   6120
            TabIndex        =   40
            Top             =   2580
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   0
            Left            =   4800
            TabIndex        =   32
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   1
            Left            =   -70200
            TabIndex        =   45
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   1
            Left            =   -68880
            TabIndex        =   52
            Top             =   2580
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   1
            Left            =   -67200
            TabIndex        =   48
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   1
            Left            =   -67200
            TabIndex        =   47
            Top             =   720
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
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   855
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   54
            Top             =   2880
            Width           =   8535
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   2
            Left            =   -70200
            TabIndex        =   57
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   2
            Left            =   -68880
            TabIndex        =   64
            Top             =   2580
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   2
            Left            =   -67200
            TabIndex        =   60
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   2
            Left            =   -67200
            TabIndex        =   59
            Top             =   720
            Width           =   975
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
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   855
            Index           =   2
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   66
            Top             =   2880
            Width           =   8535
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   3
            Left            =   -70200
            TabIndex        =   69
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   3
            Left            =   -68880
            TabIndex        =   76
            Top             =   2580
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   3
            Left            =   -67200
            TabIndex        =   72
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   3
            Left            =   -67200
            TabIndex        =   71
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   74
            Top             =   1440
            Width           =   8535
         End
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   855
            Index           =   3
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   78
            Top             =   2880
            Width           =   8535
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   4
            Left            =   -70200
            TabIndex        =   81
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   4
            Left            =   -68880
            TabIndex        =   88
            Top             =   2580
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   4
            Left            =   -67200
            TabIndex        =   84
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   4
            Left            =   -67200
            TabIndex        =   83
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   86
            Top             =   1440
            Width           =   8535
         End
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   855
            Index           =   4
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   90
            Top             =   2880
            Width           =   8535
         End
         Begin VB.ComboBox cmbPC 
            Height          =   315
            Index           =   5
            Left            =   -70200
            TabIndex        =   93
            Top             =   840
            Width           =   735
         End
         Begin VB.CheckBox chkAutoText 
            Caption         =   "Autotext"
            Height          =   195
            Index           =   5
            Left            =   -68880
            TabIndex        =   100
            Top             =   2580
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CommandButton btnLithCancel 
            Caption         =   "Cancel"
            Height          =   325
            Index           =   5
            Left            =   -67200
            TabIndex        =   96
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton btnLithOK 
            Caption         =   "OK"
            Height          =   325
            Index           =   5
            Left            =   -67200
            TabIndex        =   95
            Top             =   720
            Width           =   975
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   98
            Top             =   1440
            Width           =   8535
         End
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   855
            Index           =   5
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   102
            Top             =   2880
            Width           =   8535
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   3
            Left            =   -70200
            TabIndex        =   75
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   0
            Left            =   4800
            TabIndex        =   38
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   1
            Left            =   -70200
            TabIndex        =   51
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   2
            Left            =   -70200
            TabIndex        =   63
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   4
            Left            =   -70200
            TabIndex        =   87
            Top             =   2520
            Width           =   735
         End
         Begin VB.ComboBox cmbFluorescencePc 
            Height          =   315
            Index           =   5
            Left            =   -70200
            TabIndex        =   99
            Top             =   2520
            Width           =   735
         End
         Begin TrueDBGrid80.TDBGrid dbLithQual 
            Height          =   315
            Index           =   0
            Left            =   240
            TabIndex        =   30
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   2280
            TabIndex        =   31
            Top             =   840
            Width           =   2295
            _ExtentX        =   4048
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
            TabIndex        =   43
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   -72720
            TabIndex        =   44
            Top             =   840
            Width           =   2295
            _ExtentX        =   4048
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
            TabIndex        =   55
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   -72720
            TabIndex        =   56
            Top             =   840
            Width           =   2295
            _ExtentX        =   4048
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
            TabIndex        =   67
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   -72720
            TabIndex        =   68
            Top             =   840
            Width           =   2295
            _ExtentX        =   4048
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
            TabIndex        =   79
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   -72720
            TabIndex        =   80
            Top             =   840
            Width           =   2295
            _ExtentX        =   4048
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
            TabIndex        =   91
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   -72720
            TabIndex        =   92
            Top             =   840
            Width           =   2295
            _ExtentX        =   4048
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
            Index           =   0
            Left            =   240
            TabIndex        =   41
            Top             =   2640
            Width           =   2055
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
            TabIndex        =   36
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   0
            Left            =   5640
            TabIndex        =   33
            Top             =   885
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
            Index           =   1
            Left            =   -74760
            TabIndex        =   49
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
            Index           =   1
            Left            =   -74760
            TabIndex        =   53
            Top             =   2640
            Width           =   2055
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
            TabIndex        =   61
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
            TabIndex        =   65
            Top             =   2640
            Width           =   2055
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
            TabIndex        =   73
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
            Index           =   3
            Left            =   -74760
            TabIndex        =   77
            Top             =   2640
            Width           =   2055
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
            TabIndex        =   85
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
            Index           =   4
            Left            =   -74760
            TabIndex        =   89
            Top             =   2640
            Width           =   2055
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
            TabIndex        =   97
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
            Index           =   5
            Left            =   -74760
            TabIndex        =   101
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   1
            Left            =   -69360
            TabIndex        =   46
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   2
            Left            =   -69360
            TabIndex        =   58
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   3
            Left            =   -69360
            TabIndex        =   70
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   4
            Left            =   -69360
            TabIndex        =   82
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label6 
            Caption         =   "%"
            Height          =   255
            Index           =   5
            Left            =   -69360
            TabIndex        =   94
            Top             =   885
            Width           =   255
         End
         Begin VB.Label Label9 
            Caption         =   "%"
            Height          =   255
            Left            =   5640
            TabIndex        =   39
            Top             =   2565
            Width           =   255
         End
      End
      Begin TabDlg.SSTab tabNoLithologies 
         Height          =   3975
         Left            =   120
         TabIndex        =   103
         Top             =   240
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   7011
         _Version        =   393216
         Tabs            =   1
         TabHeight       =   529
         TabCaption(0)   =   "No Lithologies"
         TabPicture(0)   =   "COREDESC.frx":00A8
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).ControlCount=   0
      End
   End
   Begin VB.Frame frameCoreData 
      Caption         =   "Core Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   10935
      Begin VB.CommandButton cmdExportToExcel 
         Height          =   375
         Left            =   9930
         MaskColor       =   &H00FF00FF&
         Picture         =   "COREDESC.frx":00C4
         Style           =   1  'Graphical
         TabIndex        =   111
         Top             =   1980
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.PictureBox frameCoreDataPic 
         BorderStyle     =   0  'None
         Height          =   2685
         Left            =   9600
         ScaleHeight     =   2685
         ScaleWidth      =   1125
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   1125
         Begin VB.CommandButton btnFilter 
            Caption         =   "&Filter Qry"
            Height          =   375
            Left            =   0
            TabIndex        =   7
            Top             =   2250
            Width           =   1095
         End
         Begin VB.CommandButton btnCopyCoreChip 
            Caption         =   "&Copy"
            Height          =   375
            Left            =   0
            TabIndex        =   6
            Top             =   1320
            Width           =   1095
         End
         Begin VB.CommandButton btnAddCoreChip 
            Caption         =   "&Add New..."
            Height          =   375
            Left            =   0
            TabIndex        =   3
            Top             =   0
            Width           =   1095
         End
         Begin VB.CommandButton btnEditCoreChip 
            Caption         =   "&Edit..."
            Height          =   375
            Left            =   0
            TabIndex        =   4
            Top             =   450
            Width           =   1095
         End
         Begin VB.CommandButton btnDeleteCoreChip 
            Caption         =   "&Delete"
            Height          =   375
            Left            =   0
            TabIndex        =   5
            Top             =   885
            Width           =   1095
         End
      End
      Begin TrueDBGrid80.TDBGrid dbgCoreChips 
         Height          =   1815
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   9255
         _ExtentX        =   16325
         _ExtentY        =   3201
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Chip Number"
         Columns(0).DataField=   "Chip Number"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Chip Depth (x)"
         Columns(1).DataField=   "Chip Depth"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Summary"
         Columns(2).DataField=   "Summary"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Comments"
         Columns(3).DataField=   "Comments"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1667"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1588"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1667"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1588"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=6059"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=5980"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8448"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=5768"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=5689"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8448"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=87,.parent=2,.namedParent=89"
         _StyleDefs(21)  =   "FilterBarStyle:id=90,.parent=1,.namedParent=92"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=88,.parent=87"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=91,.parent=90"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=74,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=73,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=78,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=77,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=82,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=79,.parent=38,.alignment=0"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=80,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=81,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=86,.parent=37,.alignment=0,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=83,.parent=38,.alignment=0"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=84,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=85,.parent=41"
         _StyleDefs(50)  =   "Named:id=29:Normal"
         _StyleDefs(51)  =   ":id=29,.parent=0"
         _StyleDefs(52)  =   "Named:id=30:Heading"
         _StyleDefs(53)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(54)  =   ":id=30,.wraptext=-1"
         _StyleDefs(55)  =   "Named:id=31:Footing"
         _StyleDefs(56)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(57)  =   "Named:id=32:Selected"
         _StyleDefs(58)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(59)  =   "Named:id=33:Caption"
         _StyleDefs(60)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(61)  =   "Named:id=34:HighlightRow"
         _StyleDefs(62)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(63)  =   "Named:id=35:EvenRow"
         _StyleDefs(64)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(65)  =   "Named:id=36:OddRow"
         _StyleDefs(66)  =   ":id=36,.parent=29"
         _StyleDefs(67)  =   "Named:id=89:RecordSelector"
         _StyleDefs(68)  =   ":id=89,.parent=30"
         _StyleDefs(69)  =   "Named:id=92:FilterBar"
         _StyleDefs(70)  =   ":id=92,.parent=29"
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
         TabIndex        =   8
         Top             =   2040
         Width           =   10695
         Begin VB.PictureBox frameQueryPic 
            BorderStyle     =   0  'None
            Height          =   945
            Left            =   8130
            ScaleHeight     =   945
            ScaleWidth      =   2505
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   210
            Width           =   2505
            Begin VB.CommandButton btnReset 
               Caption         =   "&Reset"
               Height          =   375
               Left            =   1320
               TabIndex        =   27
               Top             =   480
               Width           =   1095
            End
            Begin VB.CommandButton btnQuery 
               Caption         =   "&Query"
               Height          =   375
               Left            =   1320
               TabIndex        =   25
               Top             =   0
               Width           =   1095
            End
            Begin VB.CommandButton btnHideQry 
               Caption         =   "&Hide..."
               Height          =   375
               Left            =   0
               TabIndex        =   26
               Top             =   480
               Width           =   1095
            End
         End
         Begin VB.ComboBox cmbQpc2 
            Height          =   315
            Left            =   7080
            TabIndex        =   22
            Top             =   720
            Width           =   615
         End
         Begin VB.ComboBox cmbQPCOperator2 
            Height          =   315
            Left            =   5640
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   720
            Width           =   1380
         End
         Begin VB.TextBox txtQTop 
            Height          =   285
            Left            =   1920
            TabIndex        =   10
            Top             =   330
            Width           =   615
         End
         Begin VB.TextBox txtQBottom 
            Height          =   285
            Left            =   2880
            TabIndex        =   12
            Top             =   330
            Width           =   615
         End
         Begin VB.ComboBox cmbQPCOperator 
            Height          =   315
            Left            =   1320
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   720
            Width           =   1695
         End
         Begin VB.ComboBox cmbQPC 
            Height          =   315
            Left            =   3120
            TabIndex        =   18
            Top             =   720
            Width           =   615
         End
         Begin TrueDBGrid80.TDBGrid dbQQual 
            Height          =   315
            Left            =   4440
            TabIndex        =   14
            Top             =   330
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
            TabIndex        =   15
            Top             =   330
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
         Begin VB.Label Label10 
            Caption         =   "%"
            Height          =   255
            Left            =   7680
            TabIndex        =   23
            Top             =   765
            Width           =   255
         End
         Begin VB.Label Label11 
            Caption         =   "and Fluorescence"
            Height          =   255
            Left            =   4200
            TabIndex        =   20
            Top             =   765
            Width           =   1350
         End
         Begin VB.Label Label1 
            Caption         =   "Show only intervals from"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   380
            Width           =   1815
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "to"
            Height          =   375
            Left            =   2520
            TabIndex        =   11
            Top             =   375
            Width           =   375
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "containing"
            Height          =   270
            Left            =   3480
            TabIndex        =   13
            Top             =   375
            Width           =   975
         End
         Begin VB.Label Label4 
            Caption         =   "with percentage"
            Height          =   255
            Left            =   120
            TabIndex        =   16
            Top             =   765
            Width           =   1215
         End
         Begin VB.Label Label5 
            Caption         =   "%"
            Height          =   255
            Left            =   3720
            TabIndex        =   19
            Top             =   765
            Width           =   255
         End
      End
   End
End
Attribute VB_Name = "frmCoreDescriptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 6
Option Explicit

Public sReportText As String

Private Const MAXTABS = 6
Private Const TBWIDTH1 = 8535
Private Const TBWIDTH2 = 8535
Private Const NOLITHTEXT = "<no lithologies>"
Private Const ANYLITHTEXT = "<any lithology>"
Private Const ANYQUALTEXT = "<any qualifier>"
Private Const NODESCRIPTIONTEXT = ""
Private Const ASABOVETEXT = "as above"

Private bAllowEditing As Boolean            ' This form is used for editing (not just display)
Private dDate As Date                       ' Date of current cutting
Public lCurrentCoreChip As String           ' Current Core Chip sequence
'Public lCurrentCore As Long                ' Current Core Sequence
Private Retval As Integer

'Public bInsertSWCShot As Boolean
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
Private OldPC As Integer                    ' work variable for refreshing lithology %
Private Q1 As String, Q2 As String, Q3 As String    ' These are the strings relating to
Private Q4 As String, Q5 As String, Q6 As String    ' the last valid query
Private Q7 As String, Q8 As String

Private CancelOK As Boolean
Public rsFound As ADODB.Recordset           'Autotext recordset
'Dim sOldSql As String
Dim rsLitho_Dictionary As ADODB.Recordset
Dim rs_Lithologies As ADODB.Recordset
Dim rs_CoreChips As ADODB.Recordset ', db As DAO.Database, dbAutoText As DAO.Database
Dim lCurrentCore As String

Dim DataChanged As Boolean
Dim cFirstRow As Variant                        'current first visible grid row
Dim cLeftCol As Integer                         'current leftmost grid column


'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim iCurrentLith As Integer

Dim xLith(5) As XArrayDB
Dim xLithQual(5) As XArrayDB
Dim xQLith As XArrayDB
Dim xQQual As XArrayDB


Public Sub Initialise(bEdit As Boolean)
    ' bEdit = TRUE ;    Allow cuttings/liths to be edited
    ' bEdit = FALSE;    Don't allow cuttings/liths to be edited
    '                   (when adding to reports, ferinstance)
Dim iWidth As Integer
Dim i As Integer
Dim icount As Integer
Dim cItem As TrueDBGrid80.ValueItem

    On Error GoTo err_handler

    dbgCoreChips.Height = 1700
    frameQuery.Visible = True
    btnFilter.Visible = False
    
    'Set Core Chip Frame Properties
    frameCoreData.Caption = "Core Chips"
    frameCoreData.ForeColor = &H12&
       
  ' Setup all lithology tabs
    For i = 0 To MAXTABS - 1
        'cmblith(i).Clear
        InitGridCombo dbLith(i)
        'cmbLithQual(i).Clear
        InitGridCombo dbLithQual(i)
        
        cmbPC(i).Clear
        cmbFluorescencePc(i).Clear                      ' Added By PB on the 23/7/97
  '     Call SetupLithologyCombo(cmbLith(i))
  '     Call SetupLithQualCombo(cmbLithQual(i))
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
    
    InitGridCombo dbQLith
    InitGridCombo dbQQual
       
   dbQLith.AllowUpdate = True    'Enable for filtering
   dbQQual.AllowUpdate = True    'Enable for filtering
   
    'setup lithology combos
    'filter on lithology
    rsLitho_Dictionary.Filter = "Litho_Type_Id = 4 or Litho_Type_Id = 40"
    'For i = 0 To MAXTABS - 1
    '    rsLitho_Dictionary.MoveFirst
    '    cmblith(i).Column() = rsLitho_Dictionary.GetRows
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
    
    rsLitho_Dictionary.MoveFirst
    'cmbQLith.Clear
    'cmbQLith.Column() = rsLitho_Dictionary.GetRows
    
    'setup Lithology_Qualifier combos
    'filter on Lithology_Qualifier
    rsLitho_Dictionary.Filter = "Litho_Type_Id = 38"
    'For i = 0 To MAXTABS - 1
    '    rsLitho_Dictionary.MoveFirst
    '    cmbLithQual(i).Column() = rsLitho_Dictionary.GetRows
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
    
    'cmbQQual.Clear
    'rsLitho_Dictionary.MoveFirst
    'cmbQQual.Column() = rsLitho_Dictionary.GetRows
    
    'Setup the Query frame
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
  ' Call SetupLithologyCombo(cmbQLith)
  ' Call SetupLithQualCombo(cmbQQual)
    Call SetupPCCombo(cmbQPC)
    Call SetupPCCombo(cmbQpc2)
    cmbQPCOperator.Clear
    cmbQPCOperator2.Clear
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
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Initialise"
  Resume Next 'exit_sub

End Sub


Private Sub UpdateLithologies()
' Updates the lithology tabs

Dim lCurrentCoreChip As String
Dim sSql As String
'Dim dDate As Date

    On Error GoTo err_handler

    If rs_CoreChips.RecordCount = 0 Then
        'No cuttings or lithologies
        Call NoLithologiestoDisplay
        Exit Sub
    End If
    
    lCurrentCoreChip = rs_CoreChips![CCAuto]
    'dDate = rs_CoreChips![Date").Value
     
    '  sSQL = _
    '  "SELECT Core_Descriptions_Table.* FROM (Core_Header_Table INNER JOIN " _
    '  & " Core_Chips_Table ON Core_Header_Table.CHAuto = Core_Chips_Table.CHAuto) " _
    '  & " INNER JOIN Core_Descriptions_Table ON Core_Chips_Table.CCAuto = " _
    '  & " Core_Descriptions_Table.CCAuto " _
    '  & " WHERE (((Core_Header_Table.[Well Sequence])= " & WellID & ")" _
    '  & " AND ((Core_Chips_Table.CHAuto)= " & lCurrentCore & ")" _
    '  & " AND ((Core_Descriptions_Table.CCAuto)= " & lCurrentCoreChip & "))" _
    '  & " ORDER BY Core_Descriptions_Table.[Sequence]"
    '
    '  Set rs_Lithologies = db.OpenRecordset(sSQL, dbOpenDynaset)
    '  On Error Resume Next
    '  rs_Lithologies.MoveLast
    '  On Error GoTo err_handler
    '
    If (rs_Lithologies.EOF) Then
        ' No lithologies
        'tabNoLithologies.Visible = True
        'tabLithology.Visible = False
        'frameLithologies.Caption = "Lithology Tabs - No Intervals"
        btnDeleteLith.Enabled = False
    Else
        'Some lithologies
        'tabLithology.Visible = True
        'tabNoLithologies.Visible = False
        'frameLithologies.Caption = _
        "Lithology Tabs for interval " & _
        Str$(dsCuttings.Recordset.Fields("Interval_Top_Depth").Value) & _
        " to " & Str$(dsCuttings.Recordset.Fields("Interval_Bottom_Depth").Value)
        If bAllowEditing And bWriteOK And modMain.blnWriteCoring Then
            btnDeleteLith.Enabled = True
        Else
            btnDeleteLith.Enabled = False
        End If
        'SetupLithTabs
    End If
    
    SetupLithTabs
    ControlsChanged Me, False
    
   Call tabLithology_Click(tabLithology.Tab)
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".UpdateLithologies"
    Resume exit_sub
    
End Sub


Private Sub SetupCuttingsButtons()
    
    On Error GoTo err_handler
    
    If rs_CoreChips.EOF Then
        'No Core Chips
        btnDeleteCoreChip.Enabled = False
        btnCopyCoreChip.Enabled = False
        btnEditCoreChip.Enabled = False
        btnAddLith.Enabled = False
        btnDeleteLith.Enabled = False
        'btnInsertShot.Enabled = False
    Else
        'Some Core Chips
        If bAllowEditing Then
            btnDeleteCoreChip.Enabled = bWriteOK And modMain.blnWriteCoring
            btnCopyCoreChip.Enabled = bWriteOK And modMain.blnWriteCoring
            btnEditCoreChip.Enabled = True 'bWriteOK And modMain.blnWriteCoring     'Allow for View Access
            btnAddLith.Enabled = bWriteOK And modMain.blnWriteCoring
            btnDeleteLith.Enabled = bWriteOK And modMain.blnWriteCoring
            'btnInsertShot.Enabled = True
        Else
            btnDeleteCoreChip.Enabled = False
            btnCopyCoreChip.Enabled = False
            btnEditCoreChip.Enabled = False
            btnAddLith.Enabled = False
            btnDeleteLith.Enabled = False
            'btnInsertShot.Enabled = False
        End If
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupCuttingsButtons"
    Resume exit_sub
End Sub


Private Sub SetupPCCombo(c As Control)
    
    On Error Resume Next
    With c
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
End Sub


Private Sub SetupFluorescencePC(c As Control)
    
    On Error Resume Next
    With c
        .AddItem "0"
        .AddItem "Nil Dir"
        .AddItem "Trace"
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
    
End Sub


Private Sub DoUpdateBatch()
  
  On Error GoTo err_handler
  
  If bWriteOK And modMain.blnWriteCoring And DataChanged Then
      RWEB_Open
      Set rs_CoreChips.ActiveConnection = cnRweb
      rs_CoreChips.UpdateBatch
      Set rs_CoreChips.ActiveConnection = Nothing
      If rs_Lithologies.State <> adStateClosed Then
         Set rs_Lithologies.ActiveConnection = cnRweb
         rs_Lithologies.UpdateBatch
         Set rs_Lithologies.ActiveConnection = Nothing
      End If
      RWEB_Close
      DataChanged = False
    End If
    
    
exit_sub:
   RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".AddTabDisableControls"
    Resume exit_sub
              
End Sub
Private Sub AddTabDisableControls(b As Boolean)
    ' Enables/Disables controls when Add Tab is
    ' pressed
    ' TRUE = adding tab
    ' FALSE = allow all controls
Dim bTF As Boolean
Dim OldbTF As Boolean
Dim i As Long

    On Error GoTo err_handler
    
    bTF = Not (b)
    frameCoreData.Enabled = bTF
    frameQuery.Enabled = bTF
    
    ' The following are always off if editing isn't allowed
    If Not (bAllowEditing) Then
        OldbTF = bTF
        bTF = False
    End If
    btnAddCoreChip.Enabled = IIf(bTF, bTF And bWriteOK And modMain.blnWriteCoring, bTF)
    btnEditCoreChip.Enabled = bTF
    btnDeleteCoreChip.Enabled = bTF
    btnCopyCoreChip.Enabled = bTF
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
    btnReset.Enabled = bTF
    txtQTop.Enabled = bTF
    txtQBottom.Enabled = bTF
    'cmbQQual.Enabled = bTF
    'cmbQLith.Enabled = bTF
    dbQQual.Enabled = bTF
    dbQLith.Enabled = bTF
    cmbQPCOperator.Enabled = bTF
    cmbQPC.Enabled = bTF
    
    dbgCoreChips.Enabled = bTF

    btnOK.Enabled = bTF

    bEditTab = b
    
    For i = 0 To iNTabs - 1
        tabLithology.TabEnabled(i) = bTF
    Next
    
    ' If there are no shots, then disable a few buttons
    If rs_CoreChips.RecordCount = 0 Then
        SetupCuttingsButtons
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".AddTabDisableControls"
    Resume exit_sub
          
End Sub


Private Sub SetupLithTabs()
' Sets up the lithology tabs from the
' data control.  Assume the data control
' recordset holds all relevant lithologies,
' and only the first MAXTABS are relevant (!)
Dim i As Integer
Dim j As Integer
Dim N As Integer
Dim iPCSum As Integer
Dim sQual As String
Dim lBackColour As Long
Dim bLocked As Boolean
Dim bEditOK As Boolean
    
    
    On Error GoTo err_handler
    
    'Move to the first lithology
    On Error Resume Next
    rs_Lithologies.MoveFirst
    On Error GoTo err_handler
   
    bEditOK = bWriteOK And modMain.blnWriteCoring
   
    i = 0
    iPCSum = 0
    If Not (rs_Lithologies.EOF) Then
        ' Some lithologies to display
        rs_Lithologies.MoveFirst
        tabNoLithologies.Visible = False
        tabLithology.Visible = True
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
          
        'fill lithology tabs
        'Set xLith(i) = New XArrayDB
        'xLith(i).ReDim 0, 0, 0, 0
        xLith(i)(0, 0) = ""
        If Not IsNull(rs_Lithologies.Fields("Lithology").value) Then
            xLith(i)(0, 0) = rs_Lithologies.Fields("Lithology").value
        End If
        'Set dbLith(i).Array = xLith(i)
        dbLith(i).ReBind
        
        'cmblith(i).ListIndex = -1
        'If Not IsNull(rs_Lithologies.Fields("Lithology").Value) Then
        '    For n = 0 To cmblith(i).ListCount - 1
        '        If cmblith(i).Column(2, n) = rs_Lithologies![Lithology] Then
        '            cmblith(i).ListIndex = n
        '            Exit For
        '        End If
        '    Next
        'End If
        
        'Set xLithQual(i) = New XArrayDB
        'xLithQual(i).ReDim 0, 0, 0, 0
        xLithQual(i)(0, 0) = ""
        If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").value) Then
            xLithQual(i)(0, 0) = rs_Lithologies.Fields("Lithology_Qualifier").value
        End If
        'Set dbLithQual(i).Array = xLithQual(i)
        dbLithQual(i).ReBind
        
        'cmbLithQual(i).ListIndex = -1
        'If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").Value) Then
        '    For n = 0 To cmblith(i).ListCount - 1
        '        If cmbLithQual(i).Column(2, n) = rs_Lithologies!Lithology_Qualifier Then
        '            cmbLithQual(i).ListIndex = n
        '            Exit For
        '        End If
        '    Next
        'End If
        
        If Not IsNull(rs_Lithologies!Lithology_PC) Then
            cmbPC(i).Text = rs_Lithologies!Lithology_PC
        End If
        If rs_Lithologies.Fields("Fluorescence_PC").value = 0.1 Then
            cmbFluorescencePc(i).Text = "Trace"
        ElseIf rs_Lithologies.Fields("Fluorescence_PC").value = -1 Then
            cmbFluorescencePc(i).Text = "Nil Dir"
        Else
            cmbFluorescencePc(i).Text = IIf(IsNull(rs_Lithologies!Fluorescence_PC), "", rs_Lithologies!Fluorescence_PC)
        End If
        
        
        UpdateTabCaption i
        
        iPCSum = iPCSum + rs_Lithologies.Fields("Lithology_PC").value
        txtDescription(i).Text = "" & rs_Lithologies.Fields("Descriptions").value
        txtFluorescence(i).Text = "" & rs_Lithologies.Fields("Fluorescence").value
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        SetTabStatus (i)
        If bAllowEditing Then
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
            txtDescription(i).Width = TBWIDTH2
            txtFluorescence(i).Width = TBWIDTH2
            'txtDescription(i).Width = TBWIDTH2
            'txtFluorescence(i).Width = TBWIDTH2
            'btnAddReport(i).Visible = False
'            btnAddReportB(i).Visible = False
            chkAutoText(i).Enabled = bEditOK
            'cmblith(i).Enabled = bEditOK
            'cmbLithQual(i).Enabled = bEditOK
            dbLith(i).Enabled = bEditOK
            dbLithQual(i).Enabled = bEditOK
            
            cmbPC(i).Enabled = bEditOK
            cmbFluorescencePc(i).Enabled = bEditOK      'Modified by PB on the 23/7/97
            txtDescription(i).Locked = Not bEditOK
            txtFluorescence(i).Locked = Not bEditOK
            txtDescription(i).BackColor = lBackColour
            txtFluorescence(i).BackColor = lBackColour
        Else
            'txtDescription(i).Width = TBWIDTH1
            'txtFluorescence(i).Width = TBWIDTH1
            'btnAddReport(i).Visible = True
'            btnAddReportB(i).Visible = True
            chkAutoText(i).Enabled = False
            'cmblith(i).Enabled = False
            'cmbLithQual(i).Enabled = False
            dbLith(i).Enabled = False
            dbLithQual(i).Enabled = False
            
            cmbPC(i).Enabled = False
            cmbFluorescencePc(i).Enabled = False        'Modified by PB on the 23/7/97
            txtDescription(i).Locked = True
            txtFluorescence(i).Locked = True
            txtDescription(i).BackColor = NOEDIT_BACKCOLOUR
            txtFluorescence(i).BackColor = NOEDIT_BACKCOLOUR
        End If
        i = i + 1
        rs_Lithologies.MoveNext
    Loop
    iNTabs = i
    ' Clear left-over tabs
    For i = iNTabs To MAXTABS - 1
        'cmblith(i).Text = ""
        dbLith(i).Columns(0).value = ""
        'cmbLithQual(i).Text = ""
        dbLithQual(i).Columns(0).value = ""
        cmbPC(i).Text = ""
        cmbFluorescencePc(i).Text = ""
        txtDescription(i).Text = ""
        txtFluorescence(i).Text = ""
        btnLithOK(i).Visible = False
        btnLithCancel(i).Visible = False
        tabLithology.TabVisible(i) = False
        If bAllowEditing Then
            'txtDescription(i).Width = TBWIDTH2
            'txtFluorescence(i).Width = TBWIDTH2
            'btnAddReport(i).Visible = False
'            btnAddReportB(i).Visible = False
        Else
            'txtDescription(i).Width = TBWIDTH1
            'txtFluorescence(i).Width = TBWIDTH1
            'btnAddReport(i).Visible = True
'            btnAddReportB(i).Visible = True
        End If
        
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
'         chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
'         btnAddReport(i).Enabled = False
         cmbFluorescencePc(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
'         btnAddReportB(i).Enabled = False
        
    Next i
    
    btnAddLith.Enabled = bWriteOK And modMain.blnWriteCoring And rs_Lithologies.RecordCount < MAXTABS
    
    UpdateSumTotal
    
    tabLithology.Visible = True
    tabNoLithologies.Visible = False
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetupLithTabs"
  Resume Next 'exit_sub
              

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
        'btnAddReport(i).Visible = False
        'btnAddReportB(i).Visible = False
    Next
  ' UpdateSumTotal
      
exit_sub:
    Exit Sub
     
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".NoLithologiestoDisplay"
    Resume exit_sub
          
End Sub


Private Function UpdateSumTotal(Optional iIgnoreThis) As Integer
  
    ' Green = &H00008000&
    ' Red = &H000000C0&
    
    On Error GoTo err_handler
    
    Dim ipc As Integer
    Dim bDontAddAll As Boolean
    
    If rs_CoreChips.EOF Then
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
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".UpdateSumTotal"
    Resume exit_function
                  
End Function


Private Sub btnAddLith_Click()
  
  ' Adds a lithology.  Lithology is validated by
  ' pressing OK and deleted by hitting CANCEL
    
    On Error GoTo err_handler
    
    Dim sMsg As String
    Dim i As Integer
    
    If rs_CoreChips.RecordCount = 0 Then
        Exit Sub
    End If
    
    iCurrentLith = tabLithology.Tab
    If bLithologyNeedsValidation Then
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology tabLithology.Tab
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If
                
    ' Maximum lithologies yet?
    If (iNTabs >= MAXTABS) Then
        sMsg = "Can't have more than " & Str$(MAXTABS) & " lithologies"
        i = MsgBox(sMsg, vbExclamation + vbOKOnly, "Can't Add Tab")
        Exit Sub
    End If
    
    ' Add the new tab
    tabNoLithologies.Visible = False
    tabLithology.TabVisible(iNTabs) = True
    tabLithology.Tab = iNTabs
    tabLithology.Caption = "New Lithology"
    chkAutoText(iNTabs).value = CHECKED
    btnLithOK(iNTabs).Visible = True
    btnLithCancel(iNTabs).Visible = True
    
    ' Clear the previous contents
    dbLith(iNTabs).Columns(0).value = ""
    'cmblith(iNTabs).Text = ""
    dbLithQual(iNTabs).Columns(0).value = ""
    'cmbLithQual(iNTabs).Text = ""
    
    cmbPC(iNTabs).Text = ""
    cmbFluorescencePc(iNTabs).Text = 0
    txtDescription(iNTabs).Text = ""
    txtFluorescence(iNTabs).Text = ""
    tabLithology.TabPicture(iNTabs) = Nothing
    tabLithology.Visible = True
    
    ControlsChanged Me, True
    

   ' Only the tabs OK and Cancel buttons are enabled
   AddTabDisableControls (True)
   
   dbLithQual(iNTabs).Enabled = dbLithQual(iNTabs).Visible
   dbLith(iNTabs).Enabled = dbLith(iNTabs).Visible
   cmbPC(iNTabs).Enabled = cmbPC(iNTabs).Visible
'   chkUseDescription(iNTabs).Enabled = chkUseDescription(iNTabs).Visible
   btnLithOK(iNTabs).Enabled = btnLithOK(iNTabs).Visible
   btnLithCancel(iNTabs).Enabled = btnLithCancel(iNTabs).Visible
   txtDescription(iNTabs).Enabled = txtDescription(iNTabs).Visible
'   btnAddReport(iNTabs).Enabled = btnAddReport(iNTabs).Visible
   cmbFluorescencePc(iNTabs).Enabled = cmbFluorescencePc(iNTabs).Visible
   chkAutoText(iNTabs).Enabled = chkAutoText(iNTabs).Visible
   txtFluorescence(iNTabs).Enabled = txtFluorescence(iNTabs).Visible
'   btnAddReportB(iNTabs).Enabled = btnAddReportB(iNTabs).Visible
   
   'cmblith(iNTabs).SetFocus
   dbLith(iNTabs).SetFocus
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddLith_Click"
    Resume exit_sub
              
End Sub


Private Sub btnAddCoreChip_Click()
    
Dim rsClone As ADODB.Recordset
Dim bNoPrevious As Boolean
Dim lNextSeq, lHeaderSequence As Long
Dim sSql As String
Dim newCCAuto As String
Dim sCap As String

    On Error GoTo err_handler
    If bLithologyNeedsValidation Then
  '   There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology (tabLithology.Tab)
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If

    Load frmCoreChipAE
    
        
    ' Set initial textboxes here

    sCap = frmCoreChipAE.Label2.Caption
    frmCoreChipAE.Label2.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)

    sSql = " SELECT Max(Core_Chips_Table.Seq) as MaxOfSequence, " _
        & "     Max(Core_Chips_Table.Chip_Number) as MaxOfChipNumber " _
        & " FROM Core_Chips_Table " _
        & " WHERE Core_Chips_Table.CHAuto = " & SqlChar(lCurrentCore)

    Set rsClone = New ADODB.Recordset 'db.OpenRecordset(sSQL, dbOpenForwardOnly)
    rsClone.CursorLocation = adUseClient
    RWEB_Open
    rsClone.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsClone.ActiveConnection = Nothing
    RWEB_Close
    
    If IsNull(rsClone![MaxOfSequence]) Then
        lNextSeq = 1
        ' this is the first shot when added to the dataset
        frmCoreChipAE.txtCoreChipNumber.Text = "1"
        frmCoreChipAE.txtCoreChipDepth.Text = "9999"
        frmCoreChipAE.txtCoreChipComments.Text = ""
    Else
        lNextSeq = rsClone![MaxOfSequence] + 1
        ' Get data from Current Shot - there's at least one shot
        frmCoreChipAE.txtCoreChipNumber.Text = rsClone![MaxOfChipNumber] + 1
        frmCoreChipAE.txtCoreChipDepth.Text = ""
        frmCoreChipAE.txtCoreChipComments.Text = ""
    End If
 
    rsClone.Close
    Set rsClone = Nothing
    
    ' Show the form
    frmCoreChipAE.InitialiseAdd
    frmCoreChipAE.Show vbModal
    
    If frmCoreChipAE.Retval = ok Then
        ' Add the data in here
        ' Create the record
        With rs_CoreChips
            .AddNew
            
            On Error Resume Next
TryAgain:
            newCCAuto = CreateGUID
            .Fields("CCAuto") = newCCAuto
            If Err.Number = -2147217887 Then
                Err.Clear
                GoTo TryAgain
            End If
    
            On Error GoTo err_handler
         
            '.Fields("Well Sequence").Value = Str$(WellID)
            .Fields("CHAuto").value = lCurrentCore
            '.Fields("Header Sequence").Value = lCurrentCore
            .Fields("Seq").value = lNextSeq
            If frmCoreChipAE.txtCoreChipNumber.DataChanged Then
              .Fields("Chip_Number").value = frmCoreChipAE.txtCoreChipNumber.Text
            End If
            
            If frmCoreChipAE.txtCoreChipDepth.DataChanged Then
              .Fields("Chip_Depth").value = cu.storeY("Core_Chips_Table", "Chip_Depth", frmCoreChipAE.txtCoreChipDepth.Text)
            End If
            
            If frmCoreChipAE.txtCoreChipComments.DataChanged Then
              .Fields("Comments").value = frmCoreChipAE.txtCoreChipComments.Text
            End If
            
            .Update
            DataChanged = True
            DoUpdateBatch
            
        End With
            
        MaxRow = rs_CoreChips.RecordCount
        dbgCoreChips.ReBind
        ' rs_CoreChips.Bookmark = rs_CoreChips.LastModified
        rs_CoreChips.MoveLast
        dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
              
    End If
    
    Unload frmCoreChipAE
DoEvents
  ' Enable buttons
    SetupCuttingsButtons
    
    
exit_sub:
   RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddCoreChip_Click"
    Resume Next 'exit_sub
          
End Sub



Private Sub btnCopyCoreChip_Click()
    
Dim sSql As String
Dim iNextSeq As Long
Dim bm As Variant
Dim fLastCoreChipNumber As Double
Dim rsClone As ADODB.Recordset
Dim bLastRecord As Boolean
Dim lCurrentCoreChip As String
Dim lCurrentHSeq As Long
Dim sNextSum As String
Dim rpos As Long
Dim lLastaddedChip As String
Dim lCount As Long
Dim newCCAuto As String
    
    On Error GoTo err_handler
    If bLithologyNeedsValidation Then
      ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If
    
    ' Ignore this if no record is selected
    If rs_CoreChips.EOF Or rs_CoreChips.BOF Then
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
 '  lCurrentHSeq = rs_CoreChips![Header Sequence]
    lCurrentCoreChip = rs_CoreChips![CCAuto]
    sNextSum = "" & rs_CoreChips![Summary]
    
  ' Is this the last record?
    rpos = rs_CoreChips.AbsolutePosition
    bm = rs_CoreChips.Bookmark

    rs_CoreChips.MoveLast
    bLastRecord = (rpos = rs_CoreChips.AbsolutePosition)
   
 '  Get the Next Sequence Number.
    iNextSeq = rs_CoreChips![Seq] + 1
    fLastCoreChipNumber = rs_CoreChips!Chip_Number
           
  ' Copy the details of this cutting, changing the depths
    rs_CoreChips.AddNew
    
On Error Resume Next
TryAgain:
    newCCAuto = CreateGUID
    rs_CoreChips!CCAuto = newCCAuto
    If Err.Number = -2147217887 Then
       Err.Clear
       GoTo TryAgain
    End If
On Error GoTo err_handler
    
'   Modified By PB on the 25/6/97 - Made the copied date equal to the current date,  Comments field not copied
'   rs_CoreChips![well sequence] = WellID
'   rs_CoreChips![Header Sequence] = lCurrentHSeq
    rs_CoreChips![CHAuto] = lCurrentCore
'   rs_CoreChips![Desc_Date] = Now
    rs_CoreChips![Seq] = iNextSeq
    rs_CoreChips!Chip_Number = fLastCoreChipNumber + 1
    rs_CoreChips!Chip_Depth = cu.storeY("Core_Chips_Table", "Chip_Depth", 9999.9)
    rs_CoreChips![Summary] = sNextSum
    rs_CoreChips.Update
    
    
 '  commit the changes
    RWEB_Open
    Set rs_CoreChips.ActiveConnection = cnRweb
    rs_CoreChips.UpdateBatch adAffectAllChapters
    Set rs_CoreChips.ActiveConnection = Nothing
    RWEB_Close
            
    rs_CoreChips.Bookmark = bm           'rs_CoreChips.LastModified
    lLastaddedChip = newCCAuto           'rs_CoreChips![CCAuto]
    
    
  ' Copy all lithologies
  ' sSQL = "SELECT Core_Descriptions_Table.* FROM (Core_Header_Table INNER JOIN " _
  '   & " Core_Chips_Table ON Core_Header_Table.CHAuto = Core_Chips_Table.CHAuto) " _
  '   & " INNER JOIN Core_Descriptions_Table ON Core_Chips_Table.CCAuto = " _
  '   & " Core_Descriptions_Table.CCAuto " _
  '   & " WHERE (((Core_Header_Table.[Well Sequence])= " & WellID & ")" _
  '   & " AND ((Core_Chips_Table.CHAuto)= " & lCurrentCore & ")" _
  '   & " AND ((Core_Descriptions_Table.CCAuto)= " & lCurrentCoreChip & "))"
        
    Set rsClone = New ADODB.Recordset  'db.OpenRecordset(sSQL, dbOpenForwardOnly)
    Set rsClone = rs_CoreChips("Lithologies").value
    
    Do While Not (rsClone.EOF)
      rs_Lithologies.AddNew
      
      On Error Resume Next
TryAndTryAgain:
      rs_Lithologies.Fields("CDAuto").value = CreateGUID
      If Err.Number = -2147217887 Then
         Err.Clear
         GoTo TryAndTryAgain
      End If
      On Error GoTo err_handler
    
    ' rs_Lithologies![well sequence] = rsClone![well sequence]
      rs_Lithologies![CCAuto] = lLastaddedChip
    ' rs_Lithologies![Desc_Date] = rsClone![Desc_Date]
    ' rs_Lithologies![Header Sequence] = rsClone![Header Sequence]
    ' rs_Lithologies![Chip Sequence] = iNextSeq
      rs_Lithologies![Seq] = rsClone![Seq]
      rs_Lithologies![Lithology] = rsClone![Lithology]
      rs_Lithologies!Lithology_Qualifier = rsClone!Lithology_Qualifier
      rs_Lithologies!Lithology_PC = rsClone!Lithology_PC
      rs_Lithologies!Fluorescence_PC = rsClone!Fluorescence_PC
      
      If bLastRecord Then
        If (rsClone![Descriptions] = NODESCRIPTIONTEXT) Then
          rs_Lithologies![Descriptions] = NODESCRIPTIONTEXT
        Else
          rs_Lithologies![Descriptions] = ASABOVETEXT
        End If
        If (rsClone![Fluorescence] = NODESCRIPTIONTEXT) Then
          rs_Lithologies![Fluorescence] = NODESCRIPTIONTEXT
        Else
          rs_Lithologies![Fluorescence] = Empty
        End If
      Else
        rs_Lithologies![Descriptions] = rsClone![Descriptions]
        rs_Lithologies![Fluorescence] = rsClone![Fluorescence]
      End If
                   
      rs_Lithologies.Update
      rsClone.MoveNext
    
    Loop
        
  ' All done, refresh everything
    rsClone.Close
    Set rsClone = Nothing
    
    rs_CoreChips.MoveLast
    Set rs_Lithologies = rs_CoreChips.Fields("Lithologies").value
    RWEB_Open
    Set rs_Lithologies.ActiveConnection = cnRweb
    rs_Lithologies.UpdateBatch
    Set rs_Lithologies.ActiveConnection = Nothing
      
    Set rs_CoreChips.ActiveConnection = cnRweb
    rs_CoreChips.Close
    rs_CoreChips.open
    rs_CoreChips.ActiveConnection = Nothing
   RWEB_Close
    
    rs_CoreChips.MoveLast
    Set rs_Lithologies = rs_CoreChips.Fields("Lithologies").value
       
    MaxRow = rs_CoreChips.RecordCount
    dbgCoreChips.ReBind
    rs_CoreChips.MoveLast
    dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
    
    SetupCuttingsButtons
    UpdateSummaryField

    
exit_sub:
   RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnCopyCoreChip_Click"
    Resume Next 'exit_sub
              
End Sub


Private Sub btnCopyCoreChip_GotFocus()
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
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnDeleteLith_Click()
    Dim i As Integer, N As Long
    Dim s As String
    Dim iCurrLith As Integer
    Dim icol As Integer
    
    If rs_CoreChips.EOF Then
        Exit Sub
    End If
    
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If
  ' Lithology validates OK...
    
    
  ' Let's delete this lithology
  ' First, confirm
    s = "Delete this Lithology?" & vbCr & vbCr
    s = s & """" & tabLithology.TabCaption(tabLithology.Tab) & """"

    i = MsgBox(s, vbExclamation + vbYesNo, _
                "Cuttings Description Header")
    If (i <> vbYes) Then
        Exit Sub
    End If
    
  ' Delete the lithology
    iCurrLith = tabLithology.Tab
    s = "Seq = " & Str$(iCurrLith + 1)
    rs_Lithologies.MoveFirst
    rs_Lithologies.Find s, 0, adSearchForward
    
    ' Couldn't find the lithology which matched this tab
    If rs_Lithologies.EOF Then
        i = MsgBox("Lithology Sequence Error", vbExclamation + vbOKOnly, _
                    "Cuttings Description Header")
        Exit Sub
    End If
     
    rs_Lithologies.Delete
    
    ' Renumber the lithologies.  Lithologies are ORDERed in the
    '   recordset by [Sequence].  The current record is now the
    '   first after the deleted lithology
   
    N = rs_Lithologies.RecordCount
    If N > 0 Then
        rs_Lithologies.MoveFirst
        For i = 1 To N
        '   rs_Lithologies.Edit
            rs_Lithologies![Seq] = i
            rs_Lithologies.Update
            rs_Lithologies.MoveNext
        Next i
    End If
  
    
    DataChanged = True
    SetupLithTabs
    UpdateSummaryField
    UpdateSumTotal
    DoUpdateBatch
    icol = dbgCoreChips.Col
    dbgCoreChips.ReBind
    dbgCoreChips.LeftCol = cLeftCol
    dbgCoreChips.FirstRow = cFirstRow
    dbgCoreChips.Col = icol
    bLithologyNeedsValidation = False
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnDeleteLith_Click"
  Resume exit_sub
          
End Sub

Private Sub btnDeleteCoreChip_Click()
    Dim sMsg As String
    Dim i As Integer
    Dim fThisChip As Long
    Dim lThisChipNumber As Long
    Dim lCurrentShotNumber As Long
    Dim lCurrentSWCNumber As Long
    Dim bm_next As Variant
    Dim rpos As Long
    Dim xBottom As Variant
    
    On Error GoTo err_handler
    If bLithologyNeedsValidation Then
  '   There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology (tabLithology.Tab)
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If
    
    rpos = IndexFromBookmark(dbgCoreChips.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
       
       sMsg = "Delete Core Chip " & rs_CoreChips!Chip_Number _
         & " at " & Format(cu.getX("Core_Chips_Table", "Chip_Depth", rs_CoreChips.Fields("Chip_Depth").value), "0.00") & " " & cu.Label("Core_Chips_Table", "Chip_Depth") & " and associated lithologies?"
       i = MsgBox(sMsg, vbQuestion + vbYesNo, "Confirm Delete Cutting?")
       If i = vbNo Then Exit Sub
        
    Screen.MousePointer = vbHourglass
       
       rs_CoreChips.AbsolutePosition = rpos
  
  '    delete dependent lithologies
       Set rs_Lithologies = rs_CoreChips.Fields("Lithologies").value
       
       RWEB_Open
       
       If rs_Lithologies.RecordCount > 0 Then
 '       rs_Lithologies.Close
         cnRweb.Execute "delete from Core_Descriptions_Table WHERE " _
           & "CCAuto = " & SqlChar(rs_CoreChips!CCAuto)

       End If
       
       cnRweb.Execute "DELETE FROM Core_Chips_Table " _
         & " WHERE CCAuto = " & SqlChar(rs_CoreChips!CCAuto)
     
       Set rs_CoreChips.ActiveConnection = cnRweb
       rs_CoreChips.Close
       rs_CoreChips.open
       Set rs_CoreChips.ActiveConnection = Nothing
       RWEB_Close
  
               
       MaxRow = rs_CoreChips.RecordCount
       dbgCoreChips.ReBind
       If rs_CoreChips.RecordCount > 0 Then
         If MaxRow < rpos Then
            rs_CoreChips.MoveLast
            dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
         Else
            dbgCoreChips.ApproxCount = MaxRow
         End If
          
         Set fld = rs_CoreChips.Fields("Chip_Depth")
         xBottom = cu.getX(stbl, fld.Name, fld.value)
           
         frameLithologies.Caption = "Core Chip " & Trim(Str$(rs_CoreChips!Chip_Number)) & _
         "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
              
         frameCoreData.Caption = "Core Chips " & Trim(Str$(rs_CoreChips!Chip_Number)) & _
         "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
         
         UpdateLithologies
         
       Else
         frameLithologies.Caption = "Lithology Tabs - No Lithologies"
         tabNoLithologies.Visible = True
         tabLithology.Visible = False
       End If
    End If
    
    
    SetupCuttingsButtons
    
  ' If there are no cuttings, prompt for one
    If rs_CoreChips.RecordCount = 0 Then
        bForcingAddCutting = True
        btnAddCoreChip_Click
    End If
    
exit_sub:
   RWEB_Close
    Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnDeleteCoreChip_Click"
  Resume exit_sub
                      
End Sub

Private Sub btnEditCoreChip_Click()
    
    Dim lThisSeq As String
    Dim bm As Variant
    Dim oldNumber As Long
    Dim oldDepth As Long
  ' Dim sSQL As String
    Dim X As Variant
    Dim sCap As String
    
    On Error GoTo err_handler
    If bLithologyNeedsValidation Then
  '   There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology (tabLithology.Tab)
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If

    
  ' Edit cutting
    Load frmCoreChipAE
    
  ' Set initial textboxes here
  
    'Top
    Set fld = rs_CoreChips.Fields("Chip_Depth")
    X = cu.getX(stbl, fld.Name, fld.value)
    frmCoreChipAE.txtCoreChipDepth.Text = IIf(IsNull(X), "", Format(X, "0.00"))
    
    sCap = frmCoreChipAE.Label2.Caption
    frmCoreChipAE.Label2.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
       & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
       
    frmCoreChipAE.txtCoreChipNumber.Text = IIf(IsNull(rs_CoreChips!Chip_Number), "", rs_CoreChips!Chip_Number)
    'frmCoreChipAE.txtCoreChipDepth.Text = IIf(IsNull(rs_CoreChips!Chip_Depth), "", rs_CoreChips!Chip_Depth)
    frmCoreChipAE.txtCoreChipComments.Text = IIf(IsNull(rs_CoreChips![Comments]), "", rs_CoreChips![Comments])
    
    lThisSeq = rs_CoreChips![CCAuto]
    oldDepth = IIf(IsNull(rs_CoreChips!Chip_Number), 0, rs_CoreChips!Chip_Depth)
    oldNumber = IIf(IsNull(rs_CoreChips!Chip_Number), 0, rs_CoreChips!Chip_Number)
    
  ' Show the form
    frmCoreChipAE.InitialiseEdit
    frmCoreChipAE.Show vbModal
    
    If frmCoreChipAE.Retval = ok Then
  '   Add the data in here
  '   rs_CoreChips.Edit
      
      DataChanged = False
      
      If frmCoreChipAE.txtCoreChipNumber.DataChanged Then
        rs_CoreChips!Chip_Number = frmCoreChipAE.txtCoreChipNumber.Text
        DataChanged = True
      End If
      
      If frmCoreChipAE.txtCoreChipDepth.DataChanged Then
          Set fld = rs_CoreChips.Fields("Chip_Depth")
          X = IIf(Len(frmCoreChipAE.txtCoreChipDepth.Text) > 0, frmCoreChipAE.txtCoreChipDepth.Text, Null)
          rs_CoreChips.Fields("Chip_Depth").value = cu.storeY(stbl, fld.Name, X)
          DataChanged = True
        'rs_CoreChips!Chip_Depth = frmCoreChipAE.txtCoreChipDepth.Text
        'DataChanged = True
      End If
      
      If frmCoreChipAE.txtCoreChipComments.DataChanged Then
        rs_CoreChips![Comments] = frmCoreChipAE.txtCoreChipComments.Text
        DataChanged = True
      End If
      
      If DataChanged Then
        rs_CoreChips.Update
        DoUpdateBatch
        
      
        bm = rs_CoreChips.Bookmark
      
        If rs_CoreChips!Chip_Number <> oldNumber Then
          rs_CoreChips.Sort = "Chip_Number ASC]"
        End If
        
        dbgCoreChips.ReBind
        rs_CoreChips.Bookmark = bm
        dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
      
      End If
      
    End If
    
    Unload frmCoreChipAE
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnEditCoreChip_Click"
  Resume exit_sub
                         
End Sub

Private Sub btnFilter_Click()
    dbgCoreChips.Height = 1695
    btnFilter.Visible = False
    'btnInsertShot.Visible = False
    frameQuery.Visible = True
    frameQuery.ZOrder
End Sub

Private Sub btnHideQry_Click()
    frameQuery.Visible = False
    btnFilter.Visible = True
    'btnInsertShot.Visible = True
    dbgCoreChips.Height = 3015
End Sub


Private Sub btnLithCancel_Click(index As Integer)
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
    CancelOK = False
End Sub

Private Sub btnLithCancel_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  CancelOK = True
End Sub

Private Sub btnLithOK_Click(index As Integer)
    
    Dim s As String
    Dim sQual As String
    Dim icol As Integer

    On Error GoTo err_handler
    iCurrentLith = tabLithology.Tab
    If ValidateLithology Then
'        'If Len(cmbLithQual(iNTabs).Text) > 0 Then
'        If Len(dbLithQual(iNTabs).Columns(0).Text) > 0 Then
'        '   cmbLithQual(iNTabs).SelStart = 0
'        '   cmbLithQual(iNTabs).SelLength = 5
'            'sQual = Left(cmbLithQual(iNTabs).Column(0), 5) & "."
'            sQual = Left(dbLithQual(iNTabs).Columns(0).Text, 5) & "."
'        Else
'            sQual = ""
'        End If
'        'tabLithology.TabCaption(iNTabs) = sQual & " " & cmblith(iNTabs).Text & " " & cmbPC(iNTabs).Text & " %"
'        tabLithology.TabCaption(iNTabs) = sQual & " " & dbLith(iNTabs).Columns(0).Text & " " & cmbPC(iNTabs).Text & " %"
        
        bEditTab = False
        AddTabDisableControls (False)
        btnLithOK(iNTabs).Visible = False
        btnLithCancel(iNTabs).Visible = False
        'lCurrentLoggingSuite = frmCoreDescriptionsMain.dsSWCLoggingSuite.Recordset.Fields("Sequence").Value
        'lCurrentSWCRun = frmCoreDescriptionsMain.dsSWCLoggingRuns.Recordset.Fields("Run_Number").Value
        lCurrentCoreChip = rs_CoreChips![CCAuto]

      ' Create lithology with sequence=iNTabs+1
        rs_Lithologies.AddNew
        
        On Error Resume Next
TryAgain:
        rs_Lithologies.Fields("CDAuto").value = CreateGUID
        If Err.Number = -2147217887 Then
           Err.Clear
           GoTo TryAgain
        End If
        On Error GoTo err_handler
        
        
      ' rs_Lithologies.Fields("Well Sequence").Value = WellID
      ' rs_Lithologies.Fields("Desc_Date").Value = frmCoreHeader.dCoreDate
      ' rs_Lithologies.Fields("Header Sequence").Value = lCurrentCore
      ' rs_Lithologies.Fields("Chip Sequence").Value = lCurrentCoreChip
        rs_Lithologies.Fields("CCAuto").value = lCurrentCoreChip
        rs_Lithologies.Fields("Seq").value = iNTabs + 1
        'rs_Lithologies.Fields("Lithology").Value = cmblith(iNTabs).Column(2)
        rs_Lithologies.Fields("Lithology").value = dbLith(iNTabs).Columns(0).value
        'rs_Lithologies.Fields("Lithology_Qualifier").Value = cmbLithQual(iNTabs)
        If Trim$(dbLithQual(iNTabs).Columns(0).value) <> "" Then
            rs_Lithologies.Fields("Lithology_Qualifier").value = dbLithQual(iNTabs).Columns(0).value
        Else
            rs_Lithologies.Fields("Lithology_Qualifier").value = Null
        End If
        rs_Lithologies.Fields("Lithology_PC").value = cmbPC(iNTabs).Text
        
          If Not (IsNull(cmbFluorescencePc(iNTabs).Text)) Then
            If val(cmbFluorescencePc(iNTabs).Text) > 0 Then
                rs_Lithologies.Fields("Fluorescence_PC").value = val(cmbFluorescencePc(iNTabs).Text)
            ElseIf (cmbFluorescencePc(iNTabs).Text) = "Nil Dir" Then
                rs_Lithologies.Fields("Fluorescence_PC").value = -1
            ElseIf (cmbFluorescencePc(iNTabs).Text) = "Trace" Then
                rs_Lithologies.Fields("Fluorescence_PC").value = 0.1
            Else
                rs_Lithologies.Fields("Fluorescence_PC").value = 0
            End If
          End If
        
        s = txtDescription(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_Lithologies.Fields("Descriptions").value = ""
        Else
            rs_Lithologies.Fields("Descriptions").value = s
        End If
        s = txtFluorescence(iNTabs).Text
        If Not (Len(s) > 0) Then
            rs_Lithologies.Fields("Fluorescence").value = ""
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
        DoUpdateBatch
        icol = dbgCoreChips.Col
        dbgCoreChips.ReBind
        dbgCoreChips.LeftCol = cLeftCol
        dbgCoreChips.FirstRow = cFirstRow
        dbgCoreChips.Col = icol
        bLithologyNeedsValidation = False
        
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnLithOK_Click"
  Resume Next 'exit_sub

End Sub

Private Sub btnOK_Click()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
        End If
    End If
    
    DoUpdateBatch
    Unload Me

End Sub

Private Sub btnQuery_Click()
On Error GoTo err_handler

 '  Dim sSQL As String
    Dim sSub As String
    Dim sSubSub As String
    Dim sSub3 As String
 '  Dim sOldSQL As String
    Dim i As Integer
    Dim f As Double
    Dim sFilterLith As String
    Dim sFilterCore As String
    Dim SaveFilter As String
    Dim rs_TempLith As ADODB.Recordset
    Dim NoLithologyMatches As Boolean
    Dim sComma As String
    
 '  sOldSQL = dsCoreChips.RecordSource
    On Error GoTo err_handler
    
    If bLithologyNeedsValidation Then
    ' There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology tabLithology.Tab
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If
    
    SaveFilter = rs_CoreChips.Filter
    If Len(SaveFilter) = 1 Then SaveFilter = ""
    
  ' Make the textbox values nice
    txtQTop.Text = MakeNice(txtQTop.Text)
    txtQBottom.Text = MakeNice(txtQBottom.Text)
    'If (cmbQQual.Text <> ANYQUALTEXT) Then
    '    cmbQQual.Text = MakeNice(cmbQQual.Text)
    'End If
'    If (dbQQual.Text <> ANYQUALTEXT) Then
'        cmbQQual.Text = MakeNice(dbQQual.Columns(0).Value)
'    End If
    'If (cmbQLith.Text <> ANYLITHTEXT) Then
    '    cmbQLith.Text = MakeNice(cmbQLith.Text)
    'End If
'    If (dbQLith.Text <> ANYLITHTEXT) Then
'        cmbQLith.Text = MakeNice(dbQLith.Columns(0).Value)
'    End If
    cmbQPC.Text = MakeNice(cmbQPC.Text)
    cmbQpc2.Text = MakeNice(cmbQpc2.Text)
       
       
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
    
    
    
    '++++++++++++++++++++++++++++++++++  Old SQL
    'sSQL = ""
    'sSQL = " SELECT Core_Chips_Table.* FROM (Core_Header_Table INNER JOIN " _
    '            & " Core_Chips_Table ON Core_Header_Table.CHAuto = Core_Chips_Table.CHAuto)" _
    '            & " INNER JOIN Core_Descriptions_Table ON Core_Chips_Table.CCAuto = Core_Descriptions_Table.CCAuto" _
    '            & " WHERE (((Core_Header_Table.[Well Sequence])= " & WellID & ")" _
    '            & " AND ((Core_Chips_Table.CHAuto)= " & lCurrentCore & ")"
   '
 '   Debug.Print sSQL
    
    
  ' Add the lithology query if necessary

 
    If dbQQual.Text = "" Then
        dbQQual.Text = ANYQUALTEXT
    End If
    If dbQLith.Text = "" Then
        dbQLith.Text = ANYLITHTEXT
    End If
 

'    If Not (cmbQLith.Text = ANYLITHTEXT _
        And cmbQQual.Text = ANYQUALTEXT
    If Not (dbQLith.Text = ANYLITHTEXT _
        And dbQQual.Text = ANYQUALTEXT _
        And cmbQPCOperator = "greater than" _
        And cmbQPC = "0" _
        And cmbQPCOperator2.Text = "greater than" _
        And cmbQpc2.Text = "0") Then
        'sSQL = sSQL & " AND ([Sequence] IN"
        'sSQL = sSQL & " (SELECT [Chip Sequence] FROM Core_Descriptions_Table"
        sSub = ""
        If (dbQQual.Text <> ANYQUALTEXT) Then
            'sSub = QAppend(sSub, "(Lithology_Qualifier = " & sqlchar(cmbQQual.Text) & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " (Lithology_Qualifier = " & dbQQual.Columns(0).value & ")"
        End If
        If (dbQLith.Text <> ANYLITHTEXT) Then
            'sSub = QAppend(sSub, "([Lithology] = " & sqlchar(cmbQLith.Text) & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " ([Lithology] = " & dbQLith.Columns(0).value & ")"
        End If
        If (cmbQPCOperator = "less than") Then
            sSubSub = " < "
        ElseIf (cmbQPCOperator = "equal to") Then
            sSubSub = " = "
        Else
            sSubSub = " > "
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
            'sSub = QAppend(sSub, "(Lithology_PC " & sSubSub & cmbQPC.Text & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " (Lithology_PC " & sSubSub & cmbQPC.Text & ")"
        End If
        If Not (sSub3 = " > " And S2D(cmbQpc2.Text) = 0) Then
            'sSub = QAppend(sSub, "(Fluorescence_PC " & sSub3 & cmbQpc2.Text & ")")
            If sSub <> "" Then
                sSub = sSub & " AND "
            End If
            sSub = sSub & " (Fluorescence_PC " & sSub3 & cmbQpc2.Text & ")"
        End If
        
        If Len(sSub) > 0 Then
        '    Debug.Print sSQL
        '    sSQL = sSQL & "WHERE (([Well Sequence] = " & Str$(WellID) & ")" _
        '            & "AND ([Header Sequence] = " & Str$(lCurrentCore) & ")" _
        '            & "AND" & sSub & ")"
        '    Debug.Print sSQL
        
             If Left(sSub, 5) = " AND " Then
               sFilterLith = Mid(sSub, 6)
             Else
               sFilterLith = sSub
             End If
             
             
        End If
 '      sSQL = sSQL & sSub
 '      Debug.Print sSQL
    End If
    
    
    ' Add the cuttings query
    'If bNewQuery Then
        f = -1#
        sFilterCore = ""
        If (IsValidDouble(txtQTop.Text) And txtQTop.Text <> "") Then
            If (S2D(txtQTop.Text) >= 0#) Then
                f = S2D(txtQTop.Text)
                'sSQL = QAppend(sSQL, "(Chip_Depth >= " & txtQTop.Text & ")")
                'sSQL = sSQL & " AND ((Chip_Depth) >= " & txtQTop.Text & ")"
                'Debug.Print sSQL
                sFilterCore = QAppend(sFilterCore, "(Chip_Depth >= " & txtQTop.Text & ") ")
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
                    'sSQL = QAppend(sSQL, "(Chip_Depth <= " & txtQBottom.Text & ")")
                    'sSQL = sSQL & " AND ((Chip_Depth) <= " & txtQBottom.Text & ")"
                    sFilterCore = QAppend(sFilterCore, "(Chip_Depth <= " & txtQBottom.Text & ")")
            End If
        End If
    '   sSQL = sSQL & ") ORDER BY Core_Chips_Table.Chip_Number"
 '      Debug.Print sSQL
    'End If
    '
    'Set rs_CoreChips = db.OpenRecordset(sSQL, dbOpenDynaset)
   '
   ' On Error Resume Next
   ' rs_CoreChips.MoveLast
   ' On Error GoTo err_handler
    
    rs_CoreChips.Filter = sFilterCore
    
    If (rs_CoreChips.RecordCount = 0) Then GoTo DoReset
    
    Set rs_TempLith = New ADODB.Recordset
    
    sSub = ""
    sComma = ""
    Do While Not rs_CoreChips.EOF
      Set rs_TempLith = rs_CoreChips.Fields("Lithologies").value
      rs_TempLith.Filter = sFilterLith
      If rs_TempLith.RecordCount > 0 Then
        sSub = sSub & sComma & SqlChar(rs_TempLith![CCAuto])
        sComma = " OR CCAuto= "
      End If
      rs_CoreChips.MoveNext
    Loop
    If Len(sSub) > 0 Then
        NoLithologyMatches = False
        If sFilterCore <> "" Then
            sFilterCore = sFilterCore & " AND "
        End If
        sFilterCore = sFilterCore & " [CCAuto] = " & sSub
        rs_CoreChips.Filter = sFilterCore
    Else
      NoLithologyMatches = True
    End If
    
DoReset:
  If (rs_CoreChips.RecordCount = 0 Or NoLithologyMatches) Then
      ' There are no records in this query, revert to old query
        i = MsgBox("There are no cuttings that match this filter criteria." & _
            vbCr & "The last filter criteria will be used.", _
            vbExclamation + vbOKOnly, "Cuttings Filter Criteria")
      ' Set rs_CoreChips = db.OpenRecordset(sOldSql, dbOpenDynaset)
      '
      ' On Error Resume Next
      ' rs_CoreChips.MoveLast
      ' On Error GoTo err_handler
      
        rs_CoreChips.Filter = SaveFilter
        
        MaxRow = rs_CoreChips.RecordCount
        dbgCoreChips.ReBind
        If MaxRow > 0 Then _
          dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
        'frameCoreData.Caption = "Cuttings Intervals"
        txtQTop.Text = Q1
        txtQBottom.Text = Q2
        'cmbQQual.Text = Q3
        'cmbQLith.Text = Q4
        dbQQual.Text = Q3
        dbQLith.Text = Q4
        cmbQPCOperator.Text = Q5
        cmbQPC.Text = Q6
        cmbQPCOperator2.Text = Q7
        cmbQpc2.Text = Q8

    Else
      ' dsCoreChips.Recordset.MoveLast
        i = rs_CoreChips.RecordCount
        MaxRow = rs_CoreChips.RecordCount
        dbgCoreChips.ReBind
        dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
    
        frameCoreData.ForeColor = &HFF&
        frameCoreData.Caption = "Core Chips - " & i & "  Filter Criteria Active"
        Q1 = txtQTop.Text
        Q2 = txtQBottom.Text
        'Q3 = cmbQQual.Text
        'Q4 = cmbQLith.Text
        Q3 = dbQQual.Text
        Q4 = dbQLith.Text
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
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnreset_Click()
    
    Dim icount As Integer
    Dim sSql As String
    
    
    If bLithologyNeedsValidation Then
    ' There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology tabLithology.Tab
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If
    
   'cmbQLith.Text = ANYLITHTEXT
   'cmbQQual.Text = ANYQUALTEXT
    dbQLith.Text = ANYLITHTEXT
    dbQQual.Text = ANYQUALTEXT
    cmbQPC.Text = "0"
    cmbQpc2.Text = "0"
    cmbQPCOperator.Text = "greater than"
    cmbQPCOperator2.Text = "greater than"
    txtQTop.Text = "0"
    txtQBottom.Text = ""
    Q1 = txtQTop.Text
    Q2 = txtQBottom.Text
   'Q3 = cmbQQual.Text
   'Q4 = cmbQLith.Text
    Q3 = dbQQual.Text
    Q4 = dbQLith.Text
    Q5 = cmbQPCOperator.Text
    Q6 = cmbQPC.Text
    Q7 = cmbQPCOperator2.Text
    Q8 = cmbQpc2.Text
    
 '  sSQL = "SELECT Core_Chips_Table.* FROM Core_Header_Table INNER JOIN" _
 '          & " Core_Chips_Table ON Core_Header_Table.CHAuto = Core_Chips_Table.CHAuto" _
 '          & " WHERE (((Core_Header_Table.[Well Sequence])= " & WellID & ")" _
 '          & " AND ((Core_Chips_Table.CHAuto)= " & lCurrentCore & "))"'
 '
 '  dsCoreChips.RecordSource = sSQL
 
 
    bNewQuery = False
    rs_CoreChips.Filter = ""
    
    If Not (rs_CoreChips.RecordCount = 0) Then
'       Call btnQuery_Click
        btnQuery.value = True
    End If
    
    bNewQuery = False
    frameCoreData.ForeColor = &H12&
    btnQuery.Enabled = bNewQuery
    frameCoreData.Caption = "Core Chip Intervals"
    icount = rs_CoreChips.RecordCount
    frameCoreData.Caption = "Core Chips  - " & Str$(icount)
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnReset_Click"
  Resume exit_sub
          
End Sub

Private Sub btnreset_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub btnViewAbbs_Click()
    If bLithologyNeedsValidation Then
      ' There's a lithology that needs validation
      iCurrentLith = tabLithology.Tab
      If Not (ValidateLithology) Then
        Exit Sub
      Else
        WriteThisLithology tabLithology.Tab
        UpdateSummaryField
        UpdateSumTotal
        DoUpdateBatch
      End If
    End If
    
    frmAbbreviations.Show vbModal
    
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
On Error GoTo err_handler

    Dim ipc As Integer
    Dim temp As Variant
    Dim s As String
    
    If tabLithology.Visible = False Then Exit Sub
    
    temp = cmbPC(index).Text
    If IsNumeric(cmbPC(index)) Or Len(cmbPC(index)) > 0 Then
        cmbPC(index).Text = temp
        UpdateTabCaption index
    Else
        MsgBox "Enter a Number or Select Total"
    End If
    
    cmbPC(index).DataChanged = True
        
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmbPC_Change"
  Resume exit_sub
              
End Sub

Private Sub cmbPC_Click(index As Integer)
On Error GoTo err_handler

    Dim ipc As Integer, itpc As Integer
    Dim temp As Variant
    Dim sQual As String
    Dim sTabCaption As String
    Dim i As Integer, ist As Integer, slen As Integer
    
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
  LogError Err.Number, Err.Description, Me.Name & ".cmbPC_Click"
  Resume exit_sub
          
End Sub


Private Sub cmbPC_GotFocus(index As Integer)
    OldPC = val(cmbPC(index))
    bLithologyNeedsValidation = True
End Sub


Private Sub cmbPC_LostFocus(index As Integer)
If cmbPC(index).Text = "Total" Then
    cmbPC(index).Text = val(txtDummy.Text)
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

End Sub

Private Sub cmbQPC_Click()
    If bLithologyNeedsValidation Then
      ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If

    bNewQuery = True
    btnQuery.Enabled = True

End Sub


Private Sub cmbQPC_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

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

End Sub

Private Sub cmbQpc2_Click()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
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
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub

Private Sub cmbQPCOperator_Change()
    bNewQuery = True
    btnQuery.Enabled = True

End Sub

Private Sub cmbQPCOperator_Click()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If

    bNewQuery = True
    btnQuery.Enabled = True

End Sub


Private Sub cmbQPCOperator_GotFocus()
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub

Private Sub cmbQPCOperator2_Change()
    bNewQuery = True
    btnQuery.Enabled = True

End Sub

Private Sub cmbQPCOperator2_Click()
    If bLithologyNeedsValidation Then
      ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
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
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Coring_Description"
   Call ConvertGridToExcel(Me, dbgCoreChips, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgCoreChips_Click()
      On Error GoTo err_handler

      If bLithologyNeedsValidation Then
      ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
            dbgCoreChips.ReBind
            dbgCoreChips.FirstRow = cFirstRow
            dbgCoreChips.LeftCol = cLeftCol
        End If
    End If
    ' Lithology validates OK...
    ' ...Event handler here
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCoreChips_Click"
  Resume exit_sub
    
End Sub

Private Sub dbgCoreChips_FirstRowChange(ByVal SplitIndex As Integer)
  cFirstRow = dbgCoreChips.FirstRow
End Sub

Private Sub dbgCoreChips_LeftColChange(ByVal SplitIndex As Integer)
  cLeftCol = dbgCoreChips.LeftCol
End Sub

Private Sub dbgCoreChips_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    Dim xBottom As Variant
    Dim bSetLith As Boolean
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgCoreChips.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
    
    ' store any changes pending to lithologies in previous cuttings record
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
      If Not bSetLith Then bSetLith = rpos <> CLng(val(LastRow))
      If bSetLith Then
      
        rs_CoreChips.AbsolutePosition = rpos
        Set rs_Lithologies = rs_CoreChips.Fields("Lithologies").value
        rs_Lithologies.Properties("Update Criteria") = adCriteriaKey
      
        SetupCuttingsButtons
      
        If Not (rs_CoreChips.RecordCount = 0) Then
          
           Set fld = rs_CoreChips.Fields("Chip_Depth")
           xBottom = cu.getX(stbl, fld.Name, fld.value)
             
           frameLithologies.Caption = "Core Chip " & Trim(Str$(rs_CoreChips!Chip_Number)) & _
           "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
                
           frameCoreData.Caption = "Core Chips " & Trim(Str$(rs_CoreChips!Chip_Number)) & _
           "  - Depth " & Format(xBottom, "0.00") & " " & cu.Label
           
        Else
          frameLithologies.Caption = "Lithology Tabs - No Lithologies"
        End If
      
        UpdateLithologies
      
      End If
      
    End If
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgCoreChips_RowColChange"
  Resume Next 'exit_sub
                 
End Sub


Private Sub dbgCoreChips_SelChange(Cancel As Integer)
'Dim rpos As Long
'
'    On Error GoTo err_handler
'
'    rpos = IndexFromBookmark(dbgCoreChips.GetBookmark(0), abs_Start)
'
'    If rpos >= abs_Start Then
'        rs_CoreChips.AbsolutePosition = rpos
'    End If
'
    
    dbgCoreChips.SetFocus
    
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".dbgCoreChips_SelChange"
'    Resume exit_sub
              
End Sub


Private Sub dbgCoreChips_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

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
    dbgCoreChips.ApproxCount = MaxRow
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgCoreChips_UnboundReadDataEx"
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
    Else
      bLithologyNeedsValidation = True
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


Private Sub dbQLith_Click()
    If bLithologyNeedsValidation Then
      ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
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
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here
End Sub


Private Sub dbQQual_Click()
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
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
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here
End Sub


Private Sub Form_Activate()
Static bBeenHere As Boolean
  
   On Error GoTo err_handler

   If Not bBeenHere Then
      If rs_CoreChips.RecordCount = 0 And bWriteOK And modMain.blnWriteCoring Then
      ' No cuttings, go automatically to the add screen
        bForcingAddCutting = True
        btnAddCoreChip.SetFocus
        SendKeys "~"
      ElseIf rs_CoreChips.RecordCount = 0 Then
        MsgBox "No Core Descriptions to display", vbOKOnly
        btnOK.SetFocus
        SendKeys "~"
      End If
   End If
  
   bBeenHere = True
   
  frameQuery.Visible = False
  btnFilter.Visible = True
  dbgCoreChips.Height = 3015
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Activate"
  Resume exit_sub
          
End Sub


Private Sub Form_Load()
Dim icount As Long
Dim sSql As String
Dim sSQL_Lith As String
Dim sSQL_Head As String
Dim sSQL_Shape As String
Dim sCap As String
  
   FontFormControls Me
   If (Not bWriteOK) Or (Not modMain.blnWriteCoring) Then
      btnEditCoreChip.Caption = "&View..."
   End If
   
  'UOM conversion
  Set cu = frmCoreHeader.cu
  stbl = "Core_Chips_Table"

  
  On Error GoTo err_handler
  
  
' fetch Autotext data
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
   
' setup lithology lookups
  SetLitho_Dictionary rsLitho_Dictionary
   
  
  lCurrentCore = frmCoreHeader.rs_CoreHeader![CHAuto]
 

  sSQL_Head = "SELECT CCAuto, CHAuto, [Chip_Date], Seq, Chip_Number, Chip_Depth, " _
    & "Summary, Comments From Core_Chips_Table WHERE (CHAuto = " & SqlChar(lCurrentCore) & ") " _
    & "ORDER BY Chip_Number "

  sSQL_Lith = "SELECT CDAuto, CCAuto, Seq, Lithology_Qualifier, Lithology, " _
    & "Lithology_PC, Descriptions, Fluorescence_PC, Fluorescence, Comments " _
    & "From Core_Descriptions_Table ORDER BY Seq "
    
  sSQL_Shape = "SHAPE {" & sSQL_Head & "} AS Core " _
    & "APPEND ({" & sSQL_Lith & "} AS Lithologies " _
    & "RELATE CCAuto to CCAuto) AS Lithologies "
      
  Set rs_CoreChips = New ADODB.Recordset
  rs_CoreChips.CursorLocation = adUseClient
  RWEB_Open
  rs_CoreChips.open sSQL_Shape, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_CoreChips.Properties("Update Criteria") = adCriteriaKey
  Set rs_CoreChips.ActiveConnection = Nothing
  rs_CoreChips.Fields("Chip_Number").Properties("Optimize") = True
  RWEB_Close
  
  Set rs_Lithologies = New ADODB.Recordset
  rs_Lithologies.CursorLocation = adUseClient
  rs_Lithologies.Properties("Update Criteria") = adCriteriaKey
    
  If (rs_CoreChips.RecordCount = 0) Then
    bFirstTime = True
  Else
    icount = rs_CoreChips.RecordCount
    frameCoreData.Caption = "Core # " & lCurrentCore & "   Chip Samples - " & icount
  End If
    
  SetupCuttingsButtons
  frmCoreDescriptions.tabLithology.Tabs = 6
  
'
' set units labels on grid-column headings
'
' Bottom plug depth MD
  Set fld = rs_CoreChips!Chip_Depth
  sCap = dbgCoreChips.Columns(1).Caption
  dbgCoreChips.Columns(1).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  
' setup tdbgrid
  MaxRow = rs_CoreChips.RecordCount
  MaxCol = 4
  dbgCoreChips.ReBind
  If MaxRow > 0 Then
    rs_CoreChips.MoveLast
    Set rs_Lithologies = rs_CoreChips("Lithologies").value
    rs_Lithologies.Properties("Update Criteria") = adCriteriaKey
    dbgCoreChips.Bookmark = MakeBookmark(rs_CoreChips.AbsolutePosition)
  End If
  
' autotext search
' Set dbAutoText = OpenDatabase(sDBAutoText)
  
  
    'xCentre Me
  
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub
            
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_Lithologies Is Nothing Then
    rs_Lithologies.Close
    Set rs_Lithologies = Nothing
  End If
  If Not rs_CoreChips Is Nothing Then
    rs_CoreChips.Close
    Set rs_CoreChips = Nothing
  End If
  If Not rsLitho_Dictionary Is Nothing Then
    rsLitho_Dictionary.Close
    Set rsLitho_Dictionary = Nothing
  End If
  If Not rsFound Is Nothing Then
    rsFound.Close
    Set rsFound = Nothing
  End If

  
End Sub


Private Sub WriteThisLithology(iCurrTab As Integer)
  ' Writes the current tab to the database
    
'   Dim iCurrTab As Integer
    Dim i As Integer
    Dim s As String
    
    On Error GoTo err_handler
    
  ' iCurrTab = tabLithology.Tab
    
    
    s = "Seq = " & Str$(iCurrTab + 1)
    rs_Lithologies.MoveFirst
    rs_Lithologies.Find s, 0, adSearchForward
    If Not (rs_Lithologies.EOF) Then
      ' We've got a match
      ' rs_Lithologies.Edit
        'rs_Lithologies.Fields("Lithology").Value = cmblith(iCurrTab)
        
        
        
        
        DataChanged = False
    '   If dbLith(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_Lithologies.Fields("Lithology"), _
          dbLith(iCurrTab).Columns(0).value) _
        Then
          rs_Lithologies.Fields("Lithology").value = dbLith(iCurrTab).Columns(0).value
          DataChanged = True
        End If
        
        'rs_Lithologies.Fields("Lithology_Qualifier").Value = cmbLithQual(iCurrTab)
        'If dbLithQual(iCurrTab).DataChanged Then
        If Grid_DataChanged(rs_Lithologies.Fields("Lithology_Qualifier"), _
          dbLithQual(iCurrTab).Columns(0).value) _
        Then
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
        
        i = iCurrTab
        SetTabStatus (i)
        If DataChanged Then rs_Lithologies.Update
         
    End If
        
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".WriteThisLithology"
  Resume exit_sub
          

End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long
    Dim bm As Variant
    Dim X As Variant

  

    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
       Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        
        On Error Resume Next
        bm = rs_CoreChips.Bookmark
        On Error GoTo err_handler
     
        rs_CoreChips.AbsolutePosition = index
        Select Case Col
            Case 0
              GetUserData = rs_CoreChips!Chip_Number
            Case 1
              Set fld = rs_CoreChips.Fields("Chip_Depth")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 2
              GetUserData = rs_CoreChips![Summary]
            Case 3
              GetUserData = rs_CoreChips![Comments]
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_CoreChips.Bookmark = bm
        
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
Private Sub HandleAutoText(txtbox As Control)

Dim iCursor As Integer, iOffset As Integer
Dim cThisChar As String
Dim sMacro As String
' Dim rsFound As DAO.Recordset
' Dim sSQL As String
Dim sExpansion As String
Dim bFoundEntry As Boolean

   On Error GoTo err_handler
       
  ' Given a textbox control, this Sub finds the last potential shortcut, searches for it in
  ' the AutoText database, and replaces the shortcut with it's expansion

  ' Pick up the potential shortcut by finding the preceding whitespace
    iCursor = txtbox.SelStart
    iOffset = 0
    
    If iCursor = 0 Then Exit Sub
    
    cThisChar = Mid$(txtbox.Text, iCursor - iOffset, 1)
    
'   While (((iCursor - iOffset) > 0) And (cThisChar <> " "))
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
      ' sSQL = "SELECT * FROM ShortCut_Table WHERE [Shortcut] = " & sqlchar(sMacro)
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
           
           'Now case in-sensitive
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
           
        End If  'found a match
        
    End If      ' string is suitable
    
  ' rsFound.Close
  ' Set rsFound = Nothing
    
    
exit_sub:
    On Error Resume Next
    rsFound.Filter = ""
    On Error GoTo 0
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleAutoText"
  Resume exit_sub
    
End Sub

Private Function QAppend(sExisting As String, sAdd As String) As String
    ' Used to make up the query string, adding the word AND
    ' as appropriate

    If (Len(sExisting) > 0) Then
        QAppend = sExisting & " AND "
    End If
    QAppend = QAppend & sAdd

End Function

Private Sub RemoveNonNumber(c As Control)
    Dim iCur As Integer
On Error Resume Next
    iCur = c.SelStart
'    c.Text = left$(c.Text, Len(c.Text) - 1)
    c.Text = MakeNumber(c.Text)
    If iCur > 0 Then
        c.SelStart = iCur - 1
    Else
        c.SelStart = 0
    End If

End Sub

Private Sub UpdateTabCaption(index As Integer)
Dim s As String, lIndex As Long
Dim sQual As String
Dim sLith As String
    
  sQual = Trim(dbLithQual(index).Columns(0).value)
  sLith = Trim(dbLith(index).Columns(0).value)
  
  If sQual <> "" Then
    rsLitho_Dictionary.Filter = "[Litho_Id] = " & sQual
    s = Left(rsLitho_Dictionary!Long_Desc, 5) & " "
  End If
  
  If sLith <> "" Then
    rsLitho_Dictionary.Filter = "[Litho_Id] = " & sLith
    s = s & rsLitho_Dictionary!Long_Desc & " "
  End If
  
  
  s = s & cmbPC(index) & "%"
  
  tabLithology.TabCaption(index) = s
  
  
End Sub

Private Function ValidateLithology() As Boolean
  
  ' Validate the current lithology
    
    Dim sValidate As String
 '  Dim iCurrentLith As Integer
    Dim i As Integer
    Dim sQual As String
    
    On Error GoTo err_handler
    
    bLithologyNeedsValidation = False
  '  iCurrentLith = tabLithology.Tab
    
    sValidate = ""
    
  ' Mandatory fields
    'If Not (Len(cmblith(iCurrentLith).Text) > 0) Then
    If Not (Len(dbLith(iCurrentLith).Columns(0).value) > 0) Then
        sValidate = "Lithology" & VMANDATORY
        Call MoveToTextBox(dbLith(iCurrentLith)) 'cmblith(iCurrentLith))
        
    ElseIf Not (Len(cmbPC(iCurrentLith).Text) > 0) Then
        sValidate = "Lithology_PC" & VMANDATORY
        Call MoveToTextBox(cmbPC(iCurrentLith))
    
  ' String lengths not too long
  ' ElseIf (Len(cmbLith(iCurrentLith).Text) > 25) Then
  '     sValidate = "Lithology Field should be 25 characters or less"
  '     Call MoveToTextBox(cmbLith(iCurrentLith))
  ' ElseIf (Len(cmbLithQual(iCurrentLith).Text) > 25) Then
  '     sValidate = "Lithology_Qualifier Field should be 25 characters or less"
  '     Call MoveToTextBox(cmbLithQual(iCurrentLith))
    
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
        
    ElseIf Not (S2D(cmbFluorescencePc(iCurrentLith).Text) >= 0# And S2D(cmbFluorescencePc(iCurrentLith).Text) <= 100#) Then
        sValidate = "Fluorescence %" & VOUTOFRANGE
        Call MoveToTextBox(cmbFluorescencePc(iCurrentLith))
        
    End If
    
    If sValidate = "" Then
      ' No validation errors
        ValidateLithology = True
        bLithologyNeedsValidation = False
     '  If Len(cmbLithQual(iCurrentLith).Text) > 0 Then
        '   cmbLithQual(iCurrentLith).SelStart = 0
        '   cmbLithQual(iCurrentLith).SelLength = 5
     '      squal = Left(cmbLithQual(iCurrentLith).Text, 5) & "."
     '  Else
     '      squal = ""
     '  End If
     '  tabLithology.TabCaption(iCurrentLith) = squal & " " & _
     '      cmblith(iCurrentLith).Text & " " & _
     '      cmbPC(iCurrentLith).Text & " %"
     '
'       AddUpdateLithology (iCurrentLith)
    Else
        If Not tabNoLithologies.Visible Then
            i = MsgBox(sValidate, vbExclamation + vbOKOnly, "Lithology Validation Error")
            ValidateLithology = False
            bLithologyNeedsValidation = True
        Else
            Exit Function
        End If
    End If

    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ValidateLithology"
  Resume exit_function
  
End Function



Private Sub tabLithology_Click(PreviousTab As Integer)
On Error GoTo err_handler
    
     Dim i As Integer
      
'     For i = 0 To 5
'       If tabLithology.TabEnabled(i) = False Then Exit Sub
'     Next
      
    If bLithologyNeedsValidation Then
        iCurrentLith = PreviousTab
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology (PreviousTab)
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If
    
  ' Lithology validates OK...
    cmbPC(tabLithology.Tab).SelLength = 0
    cmbFluorescencePc(tabLithology.Tab).SelLength = 0
    
   'Disable PreviousTab controls
   For i = 0 To 5
      If i <> tabLithology.Tab Then
         dbLithQual(i).Enabled = False
         dbLith(i).Enabled = False
         cmbPC(i).Enabled = False
'         chkUseDescription(i).Enabled = False
         btnLithOK(i).Enabled = False
         btnLithCancel(i).Enabled = False
         txtDescription(i).Enabled = False
         'btnAddReport(i).Enabled = False
         chkAutoText(i).Enabled = False
         txtFluorescence(i).Enabled = False
         'btnAddReportB(i).Enabled = False
      End If
   Next
   
   'Enable current tab controls
   dbLithQual(tabLithology.Tab).Enabled = dbLithQual(tabLithology.Tab).Visible
   dbLith(tabLithology.Tab).Enabled = dbLith(tabLithology.Tab).Visible
   cmbPC(tabLithology.Tab).Enabled = cmbPC(tabLithology.Tab).Visible
'   chkUseDescription(tabLithology.Tab).Enabled = chkUseDescription(tabLithology.Tab).Visible
   btnLithOK(tabLithology.Tab).Enabled = btnLithOK(tabLithology.Tab).Visible
   btnLithCancel(tabLithology.Tab).Enabled = btnLithCancel(tabLithology.Tab).Visible
   txtDescription(tabLithology.Tab).Enabled = txtDescription(tabLithology.Tab).Visible
  ' btnAddReport(tabLithology.Tab).Enabled = btnAddReport(tabLithology.Tab).Visible
   cmbFluorescencePc(tabLithology.Tab).Enabled = cmbFluorescencePc(tabLithology.Tab).Visible
   chkAutoText(tabLithology.Tab).Enabled = bWriteOK And modMain.blnWriteCoring 'chkAutoText(tabLithology.Tab).Visible
   txtFluorescence(tabLithology.Tab).Enabled = txtFluorescence(tabLithology.Tab).Visible
   'btnAddReportB(tabLithology.Tab).Enabled = btnAddReportB(tabLithology.Tab).Visible

    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".tabLithology_Click"
  Resume Next 'exit_sub

End Sub

Private Sub tabLithology_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  CancelOK = False
End Sub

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



Private Sub UpdateSummaryField()
  ' Update the one-line summary field
  ' in the cuttings interval
    
    Dim s As String
    Dim L As Integer
    Dim bFirst As Boolean
    
    If Not DataChanged Then Exit Sub
    
  ' Move to the first lithology
    On Error Resume Next
        rs_Lithologies.MoveFirst
    On Error GoTo err_handler

    If rs_Lithologies.RecordCount > 0 Then
        s = ""
        bFirst = True
        Do Until (rs_Lithologies.EOF)
            If Not (bFirst) Then
                s = s & ", "
            End If
            bFirst = False
            If rs_Lithologies.Fields("Fluorescence_PC").value > 0 Then
                If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").value) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies!Lithology_Qualifier
                    s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies.Fields("Lithology_PC").value)) _
                    & "%" & " (FL " & Trim(Str$(rs_Lithologies.Fields("Fluorescence_PC").value)) _
                    & "%)"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies.Fields("Lithology_PC").value)) _
                    & "%" & " (FL " & Trim(Str$(rs_Lithologies.Fields("Fluorescence_PC").value)) _
                    & "%)"
                End If
            Else
                If Not IsNull(rs_Lithologies.Fields("Lithology_Qualifier").value) Then
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies!Lithology_Qualifier
                    s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                    If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies.Fields("Lithology_PC").value)) _
                    & "%"
                Else
                    rsLitho_Dictionary.Filter = "[Litho_Id] = " & rs_Lithologies![Lithology]
                    s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                    & " " & Trim(Str$(rs_Lithologies.Fields("Lithology_PC").value)) _
                    & "%"
                End If
            End If
            rs_Lithologies.MoveNext
            
        Loop
        
        rs_Lithologies.MoveFirst
        
    Else
        s = NOLITHTEXT
    End If
    
    If Not (rs_CoreChips.EOF) Then
        
    '   rs_CoreChips.Edit
        L = rs_CoreChips.Fields("Summary").DefinedSize
        If (Len(s) > L - 3) Then
            s = Left$(s, L - 3) & "..."
        End If
        rs_CoreChips![Summary] = s
        rs_CoreChips.Update
                
     '  rs_CoreChips.Bookmark = rs_CoreChips.LastModified
        
        dbgCoreChips.RefetchRow (MakeBookmark(rs_CoreChips.AbsolutePosition))
        
        DoEvents
    End If
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateSummaryField"
  Resume Next 'exit_sub
  
End Sub


Private Sub txtFluorescence_LostFocus(index As Integer)

Dim i As Integer
i = index
SetTabStatus (i)

End Sub



Private Sub txtQBottom_Change()
    
    On Error Resume Next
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

Private Sub txtQBottom_Click()
  
    On Error Resume Next
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If
    
End Sub

Private Sub txtQBottom_GotFocus()
'
'    On Error Resume Next
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub


Private Sub txtQTop_Change()
    
    On Error Resume Next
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


Private Sub txtQTop_Click()
On Error Resume Next
    If bLithologyNeedsValidation Then
        ' There's a lithology that needs validation
        iCurrentLith = tabLithology.Tab
        If Not (ValidateLithology) Then
            Exit Sub
        Else
            WriteThisLithology tabLithology.Tab
            UpdateSummaryField
            UpdateSumTotal
            DoUpdateBatch
        End If
    End If
End Sub

Private Sub txtQTop_GotFocus()
    
'    On Error Resume Next
'    If bLithologyNeedsValidation Then
'        ' There's a lithology that needs validation
'        iCurrentLith = tabLithology.Tab
'        If Not (ValidateLithology) Then
'            Exit Sub
'        Else
'            WriteThisLithology tabLithology.Tab
'            UpdateSummaryField
'            UpdateSumTotal
'            DoUpdateBatch
'        End If
'    End If
    ' Lithology validates OK...
    ' ...Event handler here

End Sub



Private Sub SetTabStatus(i As Integer)

' Checks the status of the tabs and loads the appropriate Picture for that tab
  On Error GoTo err_handler
    'tabLithology.TabPicture(i) = Nothing
    If S2D(cmbFluorescencePc(i).Text) > 0 And (Len(txtDescription(i).Text) <= 15 Or txtDescription(i).Text = "as above") Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(1).Picture   'LoadPicture("Show.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) > 0 And (Len(txtDescription(i).Text) > 15) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(6).Picture   'LoadPicture("StarShow.bmp")
    ElseIf S2D(cmbFluorescencePc(i).Text) = 0 And (Len(txtDescription(i).Text) > 15) Then
        tabLithology.TabPicture(i) = mdiGeois.imlTabPics.ListImages(3).Picture   'LoadPicture("Star.bmp")
    Else
        tabLithology.TabPicture(i) = Nothing
    End If
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetTabStatus"
  Resume exit_sub
   
End Sub


