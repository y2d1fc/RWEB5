VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLsamples 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Pressure Sample Data"
   ClientHeight    =   7290
   ClientLeft      =   45
   ClientTop       =   195
   ClientWidth     =   9600
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   75
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7290
   ScaleWidth      =   9600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   6825
      MaskColor       =   &H00FF00FF&
      Picture         =   "wlsample.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   6810
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   7275
      TabIndex        =   40
      Top             =   6795
      Width           =   1035
   End
   Begin VB.CommandButton cmdMove 
      Height          =   300
      Index           =   3
      Left            =   135
      Picture         =   "wlsample.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton cmdMove 
      Height          =   300
      Index           =   2
      Left            =   525
      Picture         =   "wlsample.frx":05BF
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton cmdMove 
      Height          =   300
      Index           =   1
      Left            =   2565
      Picture         =   "wlsample.frx":08C9
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton cmdMove 
      Height          =   300
      Index           =   0
      Left            =   2175
      Picture         =   "wlsample.frx":0BD3
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   6825
      Width           =   375
   End
   Begin VB.TextBox txtRecordNo 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   885
      Locked          =   -1  'True
      TabIndex        =   35
      Text            =   "Text3"
      Top             =   6825
      Width           =   1305
   End
   Begin VB.Frame Frame1 
      Caption         =   "Pressure Sample Header"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2955
      Left            =   150
      TabIndex        =   14
      Top             =   240
      Width           =   9375
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   10
         Left            =   7110
         Locked          =   -1  'True
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   540
         Width           =   1000
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   9
         Left            =   7110
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   780
         Width           =   1000
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   8
         Left            =   7110
         Locked          =   -1  'True
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   270
         Width           =   1000
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   5
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   270
         Width           =   1560
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   4
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   780
         Width           =   720
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   3
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   540
         Width           =   840
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   200
         Index           =   2
         Left            =   3120
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   360
         Width           =   780
      End
      Begin VB.ComboBox cboSampleType 
         DataField       =   "SampleType"
         Height          =   315
         ItemData        =   "wlsample.frx":0EDD
         Left            =   7080
         List            =   "wlsample.frx":0EE7
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox Text1 
         DataField       =   "ChamberPressurepsig"
         DataSource      =   "dsSamples"
         Height          =   315
         Index           =   0
         Left            =   4320
         TabIndex        =   2
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         DataField       =   "SampleNumber"
         Height          =   315
         Index           =   6
         Left            =   1230
         MaxLength       =   25
         TabIndex        =   1
         Top             =   1800
         Width           =   1335
      End
      Begin VB.TextBox Text1 
         DataField       =   "ChamberNumber"
         Height          =   315
         Index           =   7
         Left            =   4320
         MaxLength       =   25
         TabIndex        =   3
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         DataField       =   "ChamberSize"
         Height          =   315
         Index           =   1
         Left            =   7650
         MaxLength       =   25
         TabIndex        =   5
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         DataField       =   "Comments"
         Height          =   495
         Index           =   11
         Left            =   1800
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   6
         Top             =   2280
         Width           =   6465
      End
      Begin MSComCtl2.DTPicker dtpSDate 
         Height          =   315
         Left            =   1230
         TabIndex        =   0
         Top             =   1320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67698689
         CurrentDate     =   36766
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Sample Depth (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   8
         Left            =   5340
         TabIndex        =   34
         Top             =   270
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Shut In Pressure (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   9
         Left            =   4920
         TabIndex        =   33
         Top             =   780
         Width           =   2115
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Temperature (x)"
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
         Index           =   10
         Left            =   5280
         TabIndex        =   32
         Top             =   540
         Width           =   1755
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date:"
         Height          =   195
         Index           =   12
         Left            =   270
         TabIndex        =   31
         Top             =   1410
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Suite #:"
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
         Index           =   3
         Left            =   600
         TabIndex        =   30
         Top             =   540
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Run #:"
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
         Index           =   4
         Left            =   840
         TabIndex        =   29
         Top             =   780
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool String:"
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
         Index           =   5
         Left            =   360
         TabIndex        =   28
         Top             =   270
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Sample Type:"
         Height          =   285
         Index           =   13
         Left            =   5820
         TabIndex        =   27
         Top             =   1410
         Width           =   1155
      End
      Begin VB.Line Line1 
         X1              =   480
         X2              =   8880
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tank Surf. Pressure (x)"
         Height          =   495
         Index           =   0
         Left            =   2730
         TabIndex        =   26
         Top             =   1290
         Width           =   1365
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Sample #:"
         Height          =   195
         Index           =   6
         Left            =   30
         TabIndex        =   25
         Top             =   1890
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Chamber #:"
         Height          =   195
         Index           =   7
         Left            =   3120
         TabIndex        =   24
         Top             =   1890
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Chamber Size (x):"
         Height          =   195
         Index           =   1
         Left            =   5670
         TabIndex        =   23
         Top             =   1890
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments:"
         Height          =   195
         Index           =   11
         Left            =   510
         TabIndex        =   22
         Top             =   2400
         Width           =   1095
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3315
      Left            =   120
      TabIndex        =   7
      Top             =   3360
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   5847
      _Version        =   393216
      Tab             =   2
      TabHeight       =   520
      TabCaption(0)   =   "Hydrocarbon Samples"
      TabPicture(0)   =   "wlsample.frx":0F09
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "TDBGrid1"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Gas Samples"
      TabPicture(1)   =   "wlsample.frx":0F25
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "TDBGrid2"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Water / Filtrate / Mud Data "
      TabPicture(2)   =   "wlsample.frx":0F41
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "TDBGrid3"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin TrueDBGrid80.TDBGrid TDBGrid1 
         Height          =   2415
         Left            =   -74880
         TabIndex        =   10
         Top             =   600
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   4260
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   49
         Columns(0)._MaxComboItems=   4
         Columns(0).Caption=   "Sample Type"
         Columns(0).DataField=   "Sample Type"
         Columns(0).DataWidth=   14
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Sample No"
         Columns(1).DataField=   "SampleNo"
         Columns(1).ConvertEmptyCell=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Volume (x)"
         Columns(2).DataField=   "volume"
         Columns(2).DataWidth=   23
         Columns(2).ConvertEmptyCell=   1
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Pour Point (x)"
         Columns(3).DataField=   "pp"
         Columns(3).DataWidth=   23
         Columns(3).ConvertEmptyCell=   1
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Specific Gravity (x @ )"
         Columns(4).DataField=   "api"
         Columns(4).DataWidth=   23
         Columns(4).ConvertEmptyCell=   1
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "GOR"
         Columns(5).DataField=   "gor"
         Columns(5).DataWidth=   23
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Sample Colour"
         Columns(6).DataField=   "colour"
         Columns(6).DataWidth=   255
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Fluorescence"
         Columns(7).DataField=   "fluor"
         Columns(7).DataWidth=   255
         Columns(7).ConvertEmptyCell=   1
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "CGR"
         Columns(8).DataField=   "cgr"
         Columns(8).DataWidth=   11
         Columns(8).ConvertEmptyCell=   1
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Comments"
         Columns(9).DataField=   "comments"
         Columns(9).DataWidth=   255
         Columns(9).ConvertEmptyCell=   1
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   10
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=10"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3043"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2963"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(5)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0).DropDownList=1"
         Splits(0)._ColumnProps(8)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(20)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(26)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(4)._AlignLeft=0"
         Splits(0)._ColumnProps(32)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(37)=   "Column(5)._AlignLeft=0"
         Splits(0)._ColumnProps(38)=   "Column(6).Width=5556"
         Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=5477"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=6244"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=6165"
         Splits(0)._ColumnProps(46)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(47)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(48)=   "Column(8).Width=1535"
         Splits(0)._ColumnProps(49)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(8)._WidthInPix=1455"
         Splits(0)._ColumnProps(51)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(52)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(53)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(54)=   "Column(9).Width=6932"
         Splits(0)._ColumnProps(55)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(9)._WidthInPix=6853"
         Splits(0)._ColumnProps(57)=   "Column(9)._ColStyle=131584"
         Splits(0)._ColumnProps(58)=   "Column(9).Order=10"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   0
         Caption         =   "Hydrocarbon Data"
         TabAction       =   1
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33,.alignment=0,.bgcolor=&HAAFFAA&"
         _StyleDefs(8)   =   ":id=4,.bold=0,.fontsize=960,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(9)   =   ":id=4,.fontname=MS Sans Serif"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=0"
         _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=89,.parent=2,.namedParent=91"
         _StyleDefs(21)  =   "FilterBarStyle:id=92,.parent=1,.namedParent=94"
         _StyleDefs(22)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=90,.parent=89"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=93,.parent=92"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=48,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=45,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=46,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=47,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=88,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=85,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=86,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=87,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=52,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=49,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=50,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=51,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=56,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=53,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=54,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=55,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=60,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=64,.parent=11"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=61,.parent=12"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=62,.parent=13"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=63,.parent=15"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=68,.parent=11"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=65,.parent=12"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=66,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=67,.parent=15"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=72,.parent=11"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=69,.parent=12"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=70,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=71,.parent=15"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=76,.parent=11"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=73,.parent=12"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=74,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=75,.parent=15"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=80,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=78,.parent=13,.alignment=2"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=79,.parent=15"
         _StyleDefs(74)  =   "Named:id=29:Normal"
         _StyleDefs(75)  =   ":id=29,.parent=0"
         _StyleDefs(76)  =   "Named:id=30:Heading"
         _StyleDefs(77)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(78)  =   ":id=30,.wraptext=-1"
         _StyleDefs(79)  =   "Named:id=31:Footing"
         _StyleDefs(80)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(81)  =   "Named:id=32:Selected"
         _StyleDefs(82)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(83)  =   "Named:id=33:Caption"
         _StyleDefs(84)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(85)  =   "Named:id=34:HighlightRow"
         _StyleDefs(86)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(87)  =   "Named:id=35:EvenRow"
         _StyleDefs(88)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(89)  =   "Named:id=36:OddRow"
         _StyleDefs(90)  =   ":id=36,.parent=29"
         _StyleDefs(91)  =   "Named:id=91:RecordSelector"
         _StyleDefs(92)  =   ":id=91,.parent=30"
         _StyleDefs(93)  =   "Named:id=94:FilterBar"
         _StyleDefs(94)  =   ":id=94,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid TDBGrid2 
         Height          =   2415
         Left            =   -74880
         TabIndex        =   12
         Top             =   600
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   4260
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   49
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Sample Type"
         Columns(0).DataField=   "Sample type"
         Columns(0).DataWidth=   14
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Sample No"
         Columns(1).DataField=   "SampleNo"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Volume (x)"
         Columns(2).DataField=   "vol"
         Columns(2).DataWidth=   23
         Columns(2).ConvertEmptyCell=   1
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Density (x)"
         Columns(3).DataField=   "density"
         Columns(3).DataWidth=   23
         Columns(3).ConvertEmptyCell=   1
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "C1 (x)"
         Columns(4).DataField=   "c1"
         Columns(4).DataWidth=   23
         Columns(4).ConvertEmptyCell=   1
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "C2 (x)"
         Columns(5).DataField=   "c2"
         Columns(5).DataWidth=   23
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "C3 (x)"
         Columns(6).DataField=   "c3"
         Columns(6).DataWidth=   23
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "iC4 (x)"
         Columns(7).DataField=   "ic4"
         Columns(7).DataWidth=   23
         Columns(7).ConvertEmptyCell=   1
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "nC4 (x)"
         Columns(8).DataField=   "nc4"
         Columns(8).DataWidth=   23
         Columns(8).ConvertEmptyCell=   1
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "iC5 (x)"
         Columns(9).DataField=   "ic5"
         Columns(9).DataWidth=   23
         Columns(9).ConvertEmptyCell=   1
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "nC5 (x)"
         Columns(10).DataField=   "nc5"
         Columns(10).DataWidth=   23
         Columns(10).ConvertEmptyCell=   1
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "C6+ (x)"
         Columns(11).DataField=   "c6+"
         Columns(11).DataWidth=   23
         Columns(11).ConvertEmptyCell=   1
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "CO2 (x)"
         Columns(12).DataField=   "co2"
         Columns(12).DataWidth=   23
         Columns(12).ConvertEmptyCell=   1
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "H2S (x)"
         Columns(13).DataField=   "h2s"
         Columns(13).DataWidth=   23
         Columns(13).ConvertEmptyCell=   1
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Comments"
         Columns(14).DataField=   "comments"
         Columns(14).DataWidth=   255
         Columns(14).ConvertEmptyCell=   1
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   15
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=15"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2990"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2910"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(5)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0).DropDownList=1"
         Splits(0)._ColumnProps(8)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(20)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(26)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(4)._AlignLeft=0"
         Splits(0)._ColumnProps(32)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(37)=   "Column(5)._AlignLeft=0"
         Splits(0)._ColumnProps(38)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(43)=   "Column(6)._AlignLeft=0"
         Splits(0)._ColumnProps(44)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(49)=   "Column(7)._AlignLeft=0"
         Splits(0)._ColumnProps(50)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(51)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(52)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(53)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(54)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(55)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(56)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(57)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(59)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(60)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(61)=   "Column(9)._AlignLeft=0"
         Splits(0)._ColumnProps(62)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(63)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(64)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(65)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(66)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(67)=   "Column(10)._AlignLeft=0"
         Splits(0)._ColumnProps(68)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(69)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(70)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(71)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(72)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(73)=   "Column(11)._AlignLeft=0"
         Splits(0)._ColumnProps(74)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(75)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(76)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(77)=   "Column(12)._ColStyle=131585"
         Splits(0)._ColumnProps(78)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(79)=   "Column(12)._AlignLeft=0"
         Splits(0)._ColumnProps(80)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(81)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(82)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(83)=   "Column(13)._ColStyle=131585"
         Splits(0)._ColumnProps(84)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(85)=   "Column(13)._AlignLeft=0"
         Splits(0)._ColumnProps(86)=   "Column(14).Width=8678"
         Splits(0)._ColumnProps(87)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(88)=   "Column(14)._WidthInPix=8599"
         Splits(0)._ColumnProps(89)=   "Column(14)._ColStyle=131584"
         Splits(0)._ColumnProps(90)=   "Column(14).Order=15"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   0
         Caption         =   "Gas Data"
         TabAction       =   1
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33,.alignment=0,.bgcolor=&H6F6FFF&"
         _StyleDefs(8)   =   ":id=4,.bold=0,.fontsize=960,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(9)   =   ":id=4,.fontname=MS Sans Serif"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=113,.parent=2,.namedParent=115"
         _StyleDefs(21)  =   "FilterBarStyle:id=116,.parent=1,.namedParent=118"
         _StyleDefs(22)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=114,.parent=113"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=117,.parent=116"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=48,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=45,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=46,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=47,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=112,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=109,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=110,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=111,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=52,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=49,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=50,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=51,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=56,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=53,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=54,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=55,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=68,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=65,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=66,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=67,.parent=15"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=72,.parent=11"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=69,.parent=12"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=70,.parent=13"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=71,.parent=15"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=76,.parent=11"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=73,.parent=12"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=74,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=75,.parent=15"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=80,.parent=11"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=77,.parent=12"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=78,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=79,.parent=15"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=84,.parent=11"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=81,.parent=12"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=82,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=83,.parent=15"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=88,.parent=11"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=85,.parent=12"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=86,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=87,.parent=15"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=92,.parent=11"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=89,.parent=12"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=90,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=91,.parent=15"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=96,.parent=11"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=93,.parent=12"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=94,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=95,.parent=15"
         _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=100,.parent=11"
         _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=97,.parent=12"
         _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=98,.parent=13"
         _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=99,.parent=15"
         _StyleDefs(86)  =   "Splits(0).Columns(13).Style:id=104,.parent=11"
         _StyleDefs(87)  =   "Splits(0).Columns(13).HeadingStyle:id=101,.parent=12"
         _StyleDefs(88)  =   "Splits(0).Columns(13).FooterStyle:id=102,.parent=13"
         _StyleDefs(89)  =   "Splits(0).Columns(13).EditorStyle:id=103,.parent=15"
         _StyleDefs(90)  =   "Splits(0).Columns(14).Style:id=108,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(91)  =   "Splits(0).Columns(14).HeadingStyle:id=105,.parent=12,.alignment=2"
         _StyleDefs(92)  =   "Splits(0).Columns(14).FooterStyle:id=106,.parent=13,.alignment=2"
         _StyleDefs(93)  =   "Splits(0).Columns(14).EditorStyle:id=107,.parent=15"
         _StyleDefs(94)  =   "Named:id=29:Normal"
         _StyleDefs(95)  =   ":id=29,.parent=0"
         _StyleDefs(96)  =   "Named:id=30:Heading"
         _StyleDefs(97)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(98)  =   ":id=30,.wraptext=-1"
         _StyleDefs(99)  =   "Named:id=31:Footing"
         _StyleDefs(100) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(101) =   "Named:id=32:Selected"
         _StyleDefs(102) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(103) =   "Named:id=33:Caption"
         _StyleDefs(104) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(105) =   "Named:id=34:HighlightRow"
         _StyleDefs(106) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(107) =   "Named:id=35:EvenRow"
         _StyleDefs(108) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(109) =   "Named:id=36:OddRow"
         _StyleDefs(110) =   ":id=36,.parent=29"
         _StyleDefs(111) =   "Named:id=115:RecordSelector"
         _StyleDefs(112) =   ":id=115,.parent=30"
         _StyleDefs(113) =   "Named:id=118:FilterBar"
         _StyleDefs(114) =   ":id=118,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid TDBGrid3 
         Height          =   2415
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   4260
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   49
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Sample Type"
         Columns(0).DataField=   "Sample Type"
         Columns(0).DataWidth=   14
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Sample No"
         Columns(1).DataField=   "SampleNo"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Volume (x)"
         Columns(2).DataField=   "vol"
         Columns(2).DataWidth=   23
         Columns(2).ConvertEmptyCell=   1
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Density (x)"
         Columns(3).DataField=   "density"
         Columns(3).DataWidth=   23
         Columns(3).ConvertEmptyCell=   1
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Colour"
         Columns(4).DataField=   "colour"
         Columns(4).DataWidth=   255
         Columns(4).ConvertEmptyCell=   1
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Fluorescence"
         Columns(5).DataField=   "fluor"
         Columns(5).DataWidth=   255
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "NO3 (x)"
         Columns(6).DataField=   "NO3"
         Columns(6).DataWidth=   23
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "pH"
         Columns(7).DataField=   "pH"
         Columns(7).DataWidth=   23
         Columns(7).ConvertEmptyCell=   1
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Chlorides (x)"
         Columns(8).DataField=   "Cl"
         Columns(8).DataWidth=   23
         Columns(8).ConvertEmptyCell=   1
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "K+ (x)"
         Columns(9).DataField=   "K"
         Columns(9).DataWidth=   23
         Columns(9).ConvertEmptyCell=   1
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Tracer"
         Columns(10).DataField=   "tracer"
         Columns(10).DataWidth=   255
         Columns(10).ConvertEmptyCell=   1
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Rw (x)"
         Columns(11).DataField=   "Rw"
         Columns(11).DataWidth=   23
         Columns(11).ConvertEmptyCell=   1
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "RwTemp (x)"
         Columns(12).DataField=   "RwTemp"
         Columns(12).DataWidth=   23
         Columns(12).ConvertEmptyCell=   1
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Comments"
         Columns(13).DataField=   "comments"
         Columns(13).DataWidth=   255
         Columns(13).ConvertEmptyCell=   1
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   14
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=14"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2910"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2831"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(5)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0).DropDownList=1"
         Splits(0)._ColumnProps(8)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(2)._AlignLeft=0"
         Splits(0)._ColumnProps(20)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(26)=   "Column(4).Width=5265"
         Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=5186"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=5768"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=5689"
         Splits(0)._ColumnProps(34)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(35)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(36)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(37)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(39)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(40)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(41)=   "Column(6)._AlignLeft=0"
         Splits(0)._ColumnProps(42)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(43)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(45)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(46)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(47)=   "Column(7)._AlignLeft=0"
         Splits(0)._ColumnProps(48)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(49)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(51)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(52)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(53)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(54)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(55)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(57)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(58)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(59)=   "Column(9)._AlignLeft=0"
         Splits(0)._ColumnProps(60)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(61)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(62)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(63)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(64)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(65)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(66)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(67)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(68)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(69)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(70)=   "Column(11)._AlignLeft=0"
         Splits(0)._ColumnProps(71)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(72)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(73)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(74)=   "Column(12)._ColStyle=131585"
         Splits(0)._ColumnProps(75)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(76)=   "Column(12)._AlignLeft=0"
         Splits(0)._ColumnProps(77)=   "Column(13).Width=9102"
         Splits(0)._ColumnProps(78)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(79)=   "Column(13)._WidthInPix=9022"
         Splits(0)._ColumnProps(80)=   "Column(13)._ColStyle=131584"
         Splits(0)._ColumnProps(81)=   "Column(13).Order=14"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   0
         Caption         =   "Water / Filtrate / Mud Data"
         TabAction       =   1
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33,.alignment=0,.bgcolor=&HD5D5AA&"
         _StyleDefs(8)   =   ":id=4,.bold=0,.fontsize=960,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(9)   =   ":id=4,.fontname=MS Sans Serif"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=101,.parent=2,.namedParent=103"
         _StyleDefs(21)  =   "FilterBarStyle:id=104,.parent=1,.namedParent=106"
         _StyleDefs(22)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=16,.parent=6,.namedParent=34"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=102,.parent=101"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=105,.parent=104"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=48,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=45,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=46,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=47,.parent=15"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=100,.parent=11"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=97,.parent=12"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=98,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=99,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=52,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=49,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=50,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=51,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=56,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=53,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=54,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=55,.parent=15"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=60,.parent=11"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=64,.parent=11"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=61,.parent=12"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=62,.parent=13"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=63,.parent=15"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=68,.parent=11"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=65,.parent=12"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=66,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=67,.parent=15"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=72,.parent=11"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=69,.parent=12"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=70,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=71,.parent=15"
         _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=76,.parent=11"
         _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=73,.parent=12"
         _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=74,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=75,.parent=15"
         _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=80,.parent=11"
         _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=77,.parent=12"
         _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=78,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=79,.parent=15"
         _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=84,.parent=11"
         _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=81,.parent=12"
         _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=82,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=83,.parent=15"
         _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=88,.parent=11"
         _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=85,.parent=12"
         _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=86,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=87,.parent=15"
         _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=92,.parent=11"
         _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=89,.parent=12"
         _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=90,.parent=13"
         _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=91,.parent=15"
         _StyleDefs(86)  =   "Splits(0).Columns(13).Style:id=96,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(87)  =   "Splits(0).Columns(13).HeadingStyle:id=93,.parent=12,.alignment=2"
         _StyleDefs(88)  =   "Splits(0).Columns(13).FooterStyle:id=94,.parent=13,.alignment=2"
         _StyleDefs(89)  =   "Splits(0).Columns(13).EditorStyle:id=95,.parent=15"
         _StyleDefs(90)  =   "Named:id=29:Normal"
         _StyleDefs(91)  =   ":id=29,.parent=0"
         _StyleDefs(92)  =   "Named:id=30:Heading"
         _StyleDefs(93)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(94)  =   ":id=30,.wraptext=-1"
         _StyleDefs(95)  =   "Named:id=31:Footing"
         _StyleDefs(96)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(97)  =   "Named:id=32:Selected"
         _StyleDefs(98)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(99)  =   "Named:id=33:Caption"
         _StyleDefs(100) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(101) =   "Named:id=34:HighlightRow"
         _StyleDefs(102) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(103) =   "Named:id=35:EvenRow"
         _StyleDefs(104) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(105) =   "Named:id=36:OddRow"
         _StyleDefs(106) =   ":id=36,.parent=29"
         _StyleDefs(107) =   "Named:id=103:RecordSelector"
         _StyleDefs(108) =   ":id=103,.parent=30"
         _StyleDefs(109) =   "Named:id=106:FilterBar"
         _StyleDefs(110) =   ":id=106,.parent=29"
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete  Sample..."
      Height          =   375
      Left            =   4755
      TabIndex        =   9
      Top             =   6795
      Width           =   1395
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add New Sample..."
      Height          =   375
      Left            =   3105
      TabIndex        =   8
      Top             =   6795
      Width           =   1515
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&OK"
      Height          =   375
      Left            =   8565
      TabIndex        =   11
      Top             =   6795
      Width           =   945
   End
End
Attribute VB_Name = "frmWLsamples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private lWPDAuto As String
Private lWSAuto As String
'Private db As DAO.Database
Private rs_Samples As ADODB.Recordset
Private rs_HCS As ADODB.Recordset
Private rs_Gas As ADODB.Recordset
Private rs_Water As ADODB.Recordset
Private MaxRow1 As Long
Private MaxRow2 As Long
Private MaxRow3 As Long
Private MaxCol1 As Integer
Private MaxCol2 As Integer
Private MaxCol3 As Integer
Private SampleDataChanged As Boolean
Private OilDataChanged As Boolean
Private GasDataChanged As Boolean
Private WaterDataChanged As Boolean

'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim fNames() As Variant
Dim fmt() As Variant

Dim fNames1() As Variant
Dim fCols1() As Variant
Dim fmt1() As Variant

Dim fNames2() As Variant
Dim fCols2() As Variant
Dim fmt2() As Variant

Dim fNames3() As Variant
Dim fCols3() As Variant
Dim fmt3() As Variant

Dim fEdit() As Variant
Dim OkToCancel As Boolean





Private Sub DoSampleBatchUpdate()
On Error GoTo err_handler

  If SampleDataChanged Then
    RWEB_Open
    Set rs_Samples.ActiveConnection = cnRweb
    rs_Samples.UpdateBatch
    Set rs_Samples.ActiveConnection = Nothing
    RWEB_Close
    SampleDataChanged = False
  End If
  
exit_sub:
  Exit Sub
 
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoSampleBatchUpdate"
  Err.Clear
  Unload Me
   
  
End Sub
Private Sub DoOilBatchUpdate()
On Error GoTo err_handler

  RWEB_Open
  Set rs_HCS.ActiveConnection = cnRweb
  rs_HCS.UpdateBatch
  Set rs_HCS.ActiveConnection = Nothing
  RWEB_Close
  OilDataChanged = False
    
exit_sub:
  Exit Sub
 
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoOilBatchUpdate"
  Err.Clear
  Unload Me
   
  
End Sub
Private Sub DoGasBatchUpdate()

   On Error GoTo err_handler

   RWEB_Open
   Set rs_Gas.ActiveConnection = cnRweb
   rs_Gas.UpdateBatch
   Set rs_Gas.ActiveConnection = Nothing
   RWEB_Close
   GasDataChanged = False
     
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoGasBatchUpdate"
   Err.Clear
   Unload Me
     
End Sub


Private Sub DoWaterBatchUpdate()

   On Error GoTo err_handler

   RWEB_Open
   Set rs_Water.ActiveConnection = cnRweb
   rs_Water.UpdateBatch
   Set rs_Water.ActiveConnection = Nothing
   RWEB_Close
   WaterDataChanged = False
     
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoWaterBatchUpdate"
   Err.Clear
   Unload Me
End Sub


Private Sub UpdateRecordSelector()
  Dim Cur_Row As Long, i As Integer, LastRow As Long
  
  If rs_Samples.RecordCount > 0 Then
    Cur_Row = rs_Samples.AbsolutePosition
    LastRow = rs_Samples.RecordCount
    txtRecordNo = "Sample " & Trim(Str(Cur_Row)) & " of " _
      & Trim(Str(LastRow))
  Else
    txtRecordNo = "No Samples"
  End If
  
  For i = 0 To 3
    Select Case i
    Case 0
      cmdMove(i).Enabled = LastRow > 1 And Cur_Row < LastRow
    Case 1
      cmdMove(i).Enabled = LastRow > 1 And Cur_Row < LastRow
    Case 2
      cmdMove(i).Enabled = Cur_Row > 1
    Case 3
      cmdMove(i).Enabled = Cur_Row > 1
    End Select
  Next

  btnDelete.Enabled = bWriteOK And rs_Samples.RecordCount > 0
  btnAdd.Enabled = bWriteOK
  
End Sub
Private Function SampleValidated() As Boolean
  
  SampleValidated = True
  
' Sample Number:  required field
  If Not IsNumeric(Text1(6)) Then
    SampleValidated = False
    If Me.Visible Then
      MsgBox "Sample Number must be numeric and is required.", vbOKOnly, "Input Error"
      Call MoveToTextBox(Text1(6))
    End If
    Exit Function
  End If
  If Len(Trim(Text1(0))) > 0 Then
    If Not IsNumeric(Text1(0)) Then
      SampleValidated = False
      MsgBox "Surface Pressure must be numeric.", vbOKOnly, "Input Error"
      Call MoveToTextBox(Text1(0))
      Exit Function
    End If
  End If
  If Len(Trim(Text1(1))) > 0 Then
    If Not IsNumeric(Text1(1)) Then
      SampleValidated = False
      MsgBox "Chamber Size must be numeric.", vbOKOnly, "Input Error"
      Call MoveToTextBox(Text1(1))
      Exit Function
    End If
  End If
  
End Function
Private Sub SetupFields()
On Error GoTo err_handler

  Dim i As Integer
  Dim X As Variant
  Dim sCap As String

' populates sample header fields

  dtpSDate = IIf(IsNull(rs_Samples![sampledate]), Date, rs_Samples![sampledate])
 'Text1(0) = IIf(IsNull(rs_Samples![ChamberPressurepsig]), "", rs_Samples![ChamberPressurepsig])
  Text1(6) = IIf(IsNull(rs_Samples![SampleNumber]), "", rs_Samples![SampleNumber])
  Text1(7) = IIf(IsNull(rs_Samples![ChamberNumber]), "", rs_Samples![ChamberNumber])
 'Text1(1) = IIf(IsNull(rs_Samples![ChamberSize]), "", rs_Samples![ChamberSize])
  Text1(11) = IIf(IsNull(rs_Samples![Comments]), "", rs_Samples![Comments])
  
' UOM conversions
  fEdit = Array("ChamberPressurepsig", "ChamberSize")
  fmt = Array("0.00", "0.00")
  
  For i = LBound(fEdit) To UBound(fEdit)
    Set fld = rs_Samples.Fields(fEdit(i))
    X = cu.getX(stbl, fld.Name, fld.value)
    Text1(i) = Format(X, "0.00")
    sCap = Label1(i).Caption
    If InStr(sCap, "(x") > 0 Then
      Label1(i).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
    End If
  Next
  
  If IsNull(rs_Samples![SampleType]) Then
    cboSampleType.ListIndex = -1
  Else
    cboSampleType = rs_Samples![SampleType]
  End If
  
  
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetupFields"
  Resume Next 'exit_sub
        
End Sub
Private Sub SetupGrids()
On Error GoTo err_handler
   
' populates data grids for hydrocarbons, gas and water samples
    
  Dim sSql As String

   
  MaxCol1 = 10   'tdbgrid1
  MaxCol2 = 15   'tdbgrid2
  MaxCol3 = 14   'tdbgrid3
  MaxRow = 0
  
  MaxCol = MaxCol1
  TDBGrid1.Close False
  TDBGrid1.Visible = False
  
  MaxCol = MaxCol2
  TDBGrid2.Close False
  TDBGrid2.Visible = False
  
  MaxCol = MaxCol3
  TDBGrid3.Close False
  TDBGrid3.Visible = False
  
  
  
  If SampleDataChanged Then
    UpdateSamples
    DoSampleBatchUpdate
  End If
  
  lWSAuto = rs_Samples![WSAuto]
  
  If GasDataChanged Then DoGasBatchUpdate
  If OilDataChanged Then DoOilBatchUpdate
  If WaterDataChanged Then DoWaterBatchUpdate
  
  
  Select Case SSTab1.Tab
  
    Case 0
      
      sSql = _
        "SELECT     HCSAuto, WSAuto, Sample_Type, SampleNo, volume, " _
      & "           pp, api, gor, colour, fluor, cgr, comments " _
      & "FROM       tblWLHCSamples " _
      & "WHERE      tblWLHCSamples.WSAuto = " & SqlChar(lWSAuto)
          
      On Error Resume Next
      rs_HCS.Close
      On Error GoTo err_handler
      
      RWEB_Open
      rs_HCS.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      rs_HCS.Properties("Update Criteria") = adCriteriaKey
      Set rs_HCS.ActiveConnection = Nothing
      RWEB_Close
      
      MaxRow1 = rs_HCS.RecordCount
      MaxRow = MaxRow1
      MaxCol = MaxCol1
     
      TDBGrid1.ReBind
      If MaxRow > 0 Then
        rs_HCS.MoveLast
        TDBGrid1.Bookmark = MakeBookmark(rs_HCS.AbsolutePosition)
      End If
      
    Case 1
      
      
      sSql = _
        "SELECT     GSAuto, WSAuto, Sample_type, SampleNo, vol, density, " _
      & "           gas1, gas2, c1, c2, c3, ic4, nc4, ic5, nc5, c6plus, " _
      & "           co2, h2s, comments " _
      & "FROM       tblWLGSamples " _
      & "WHERE      tblWLGSamples.WSAuto= " & SqlChar(lWSAuto)
                 
      On Error Resume Next
      rs_Gas.Close
      On Error GoTo err_handler
      
      RWEB_Open
      rs_Gas.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      rs_Gas.Properties("Update Criteria") = adCriteriaKey
      Set rs_Gas.ActiveConnection = Nothing
      RWEB_Close
      
      MaxRow2 = rs_Gas.RecordCount
      MaxRow = MaxRow2
      MaxCol = MaxCol2
      
      TDBGrid2.ReBind
      If MaxRow > 0 Then
        rs_Gas.MoveLast
        TDBGrid2.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition)
      End If
      
    Case 2
      
      sSql = _
        "SELECT     WFSAuto, WSAuto, Sample_Type, SampleNo, vol, " _
      & "           density, colour, fluor, NO3, pH, Cl, K, tracer, " _
      & "           Rw, RwTemp, comments " _
      & "FROM       tblWLWSamples " _
      & "WHERE      tblWLWSamples.WSAuto = " & SqlChar(lWSAuto)

       
      On Error Resume Next
      rs_Water.Close
      On Error GoTo err_handler
     
      RWEB_Open
      rs_Water.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      rs_Water.Properties("Update Criteria") = adCriteriaKey
      Set rs_Water.ActiveConnection = Nothing
      RWEB_Close
      
      MaxRow3 = rs_Water.RecordCount
      MaxRow = MaxRow3
      MaxCol = MaxCol3
      
      TDBGrid3.ReBind
      If MaxRow > 0 Then
        rs_Water.MoveLast
        TDBGrid3.Bookmark = MakeBookmark(rs_Water.AbsolutePosition)
      End If
        
  End Select
  
    
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SetupGrids"
   Resume Next 'exit_Sub
      
End Sub


Private Function DeleteRow1(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, index As Long
    Dim j As Integer
  

' Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow1 = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
    
    rs_HCS.AbsolutePosition = index
    rs_HCS.Delete
    DeleteRow1 = True
    OilDataChanged = True
    DoOilBatchUpdate
    
' Calibrate scroll bars based on new dataset size
    TDBGrid1.ApproxCount = MaxRow
    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DeleteRow1"
  Err.Clear
  Unload Me
  
End Function
Private Function Getfld(ig As Integer, icol As Integer) As String
  
  Dim i As Integer
   
  Getfld = ""
    
  Select Case ig
    Case 1
      For i = LBound(fCols1) To UBound(fCols1)
        If fCols1(i) = icol Then
          Getfld = fNames1(i)
          Exit Function
        End If
      Next
    Case 2
      For i = LBound(fCols2) To UBound(fCols2)
        If fCols2(i) = icol Then
          Getfld = fNames2(i)
          Exit Function
        End If
      Next
    Case 3
      For i = LBound(fCols3) To UBound(fCols3)
        If fCols3(i) = icol Then
          Getfld = fNames3(i)
          Exit Function
        End If
      Next
  End Select
   
End Function

Private Function Getfmt(ig As Integer, icol As Integer) As String
  Dim i As Integer
   
  Getfmt = ""
  Select Case ig
    Case 1
      For i = LBound(fCols1) To UBound(fCols1)
        If fCols1(i) = icol Then
          Getfmt = fmt1(i)
          Exit Function
        End If
      Next
    Case 2
      For i = LBound(fCols2) To UBound(fCols2)
        If fCols2(i) = icol Then
          Getfmt = fmt2(i)
          Exit Function
        End If
      Next
    Case 3
      For i = LBound(fCols3) To UBound(fCols3)
        If fCols3(i) = icol Then
          Getfmt = fmt3(i)
          Exit Function
        End If
      Next
  End Select
  
      
End Function

Private Function GetUserData1(Bookmark As Variant, Col As Integer) As Variant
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
        GetUserData1 = Null
    Else
        On Error Resume Next
        bm = rs_HCS.Bookmark
        On Error GoTo err_handler
        
        rs_HCS.AbsolutePosition = index
      
        Select Case Col
            Case 0
              GetUserData1 = rs_HCS!Sample_Type
            Case 1
              GetUserData1 = rs_HCS![SampleNo]
              
        '   UOM conversion
            Case 2, 3, 4
              Set fld = rs_HCS.Fields(Getfld(1, Col))
              X = cu.getX("tblWLHCSamples", fld.Name, fld.value)
              GetUserData1 = Format(X, Getfmt(1, Col))
           
            Case 5
              GetUserData1 = rs_HCS![gor]
            Case 6
              GetUserData1 = rs_HCS![colour]
            Case 7
              GetUserData1 = rs_HCS![Fluor]
            Case 8
              GetUserData1 = rs_HCS![cgr]
            Case 9
              GetUserData1 = rs_HCS![Comments]
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_HCS.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData1 = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData1"
      Err.Clear
      Unload Me
   End If
   Resume exit_function
End Function
Private Function GetNewBookmark1() As Variant
     
' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler
    
    If Not SampleValidated Then Exit Function
    UpdateSamples
    DoSampleBatchUpdate

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark1 = MakeBookmark(MaxRow + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
    
' Add a new row to the dataset
    
    
       
    rs_HCS.AddNew
    rs_HCS![HCSAuto] = CreateGUID
    rs_HCS![WSAuto] = lWSAuto
'   rs_HCS![WellSequence] = WellID
    rs_HCS.Update
    OilDataChanged = True
'
' Calibrate the scroll bars based on the new dataset
' size.
    TDBGrid1.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark1"
    Err.Clear
    Unload Me
  
      
End Function
Private Function StoreUserData1(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    On Error GoTo err_handler
    
    Dim index As Long
    Dim X As Variant
    Dim fNAME As String
    
' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData1 = False
    Else
       
       rs_HCS.AbsolutePosition = index
   '   rs_HCS.Edit
     
       Select Case Col
            Case 0
              rs_HCS!Sample_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 1
              rs_HCS![SampleNo] = IIf(Len(Userval) = 0, Null, Userval)
            
        '   UOM conversion
            Case 2, 3, 4
              fNAME = Getfld(1, Col)
              Set fld = rs_HCS.Fields(fNAME)
              X = Userval
              rs_HCS.Fields(fNAME).value = cu.storeY("tblWLHCSamples", fld.Name, X)
        
            Case 5
              rs_HCS![gor] = IIf(Len(Userval) = 0, Null, Userval)
            Case 6
              rs_HCS![colour] = IIf(Len(Userval) = 0, Null, Userval)
            Case 7
              rs_HCS![Fluor] = IIf(Len(Userval) = 0, Null, Userval)
            Case 8
              rs_HCS![cgr] = IIf(Len(Userval) = 0, Null, Userval)
            Case 9
              rs_HCS![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            Case Else
            ' this should not have happened!
        End Select
    
        
        StoreUserData1 = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData1"
    Err.Clear
    'Unload Me
   Resume exit_function
   
End Function

Private Function DeleteRow2(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, index As Long
    Dim j As Integer

' Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow2 = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
    
    rs_Gas.AbsolutePosition = index
    rs_Gas.Delete
    DeleteRow2 = True
    GasDataChanged = True
    DoGasBatchUpdate
    
' Calibrate scroll bars based on new dataset size
    TDBGrid2.ApproxCount = MaxRow
    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DeleteRow2"
  Err.Clear
  Unload Me
  
End Function
Private Function GetUserData2(Bookmark As Variant, Col As Integer) As Variant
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
        GetUserData2 = Null
    Else
        On Error Resume Next
        bm = rs_Gas.Bookmark
        On Error GoTo err_handler
        
        rs_Gas.AbsolutePosition = index
      
        Select Case Col
            Case 0
              GetUserData2 = rs_Gas!Sample_Type
            Case 1
              GetUserData2 = rs_Gas![SampleNo]
              
        '   UOM Conversions
            Case 2 To 13
              Set fld = rs_Gas.Fields(Getfld(2, Col))
              X = cu.getX("tblWLGSamples", fld.Name, fld.value)
              GetUserData2 = Format(X, Getfmt(2, Col))
  
            Case 14
              GetUserData2 = rs_Gas![Comments]
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_Gas.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData2 = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData2"
      Err.Clear
      Unload Me
   End If
   Resume exit_function
End Function
Private Function GetNewBookmark2() As Variant

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler
    
    If Not SampleValidated Then Exit Function
    UpdateSamples
    DoSampleBatchUpdate

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark2 = MakeBookmark(MaxRow + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
    
' Add a new row to the dataset
    rs_Gas.AddNew
    rs_Gas![GSAuto] = CreateGUID
    rs_Gas![WSAuto] = lWSAuto
'   rs_Gas![WellSequence] = WellID
    rs_Gas.Update
    GasDataChanged = True
'
' Calibrate the scroll bars based on the new dataset
' size.
    TDBGrid2.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark2"
    Err.Clear
    Unload Me
        
End Function
Private Function StoreUserData2(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    On Error GoTo err_handler
    
    Dim index As Long
    Dim X As Variant
    Dim fNAME As String
    
    
'   Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData2 = False
    Else
       
       rs_Gas.AbsolutePosition = index
   '   rs_Gas.Edit
     
       Select Case Col
            Case 0
              rs_Gas!Sample_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 1
              rs_Gas![SampleNo] = IIf(Len(Userval) = 0, Null, Userval)
            
        '   UOM conversion
            Case 2 To 13
              fNAME = Getfld(2, Col)
              Set fld = rs_Gas.Fields(fNAME)
              X = Userval
              rs_Gas.Fields(fNAME).value = cu.storeY("tblWLGSamples", fld.Name, X)
                  
            Case 14
              rs_Gas![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            Case Else
            ' this should not have happened!
        End Select
        
        StoreUserData2 = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData2"
    Resume exit_function
      
End Function
Private Function DeleteRow3(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, index As Long
    Dim j As Integer

' Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow3 = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
    
    rs_Water.AbsolutePosition = index
    rs_Water.Delete
    DeleteRow3 = True
    WaterDataChanged = True
    DoWaterBatchUpdate
    
' Calibrate scroll bars based on new dataset size
    TDBGrid3.ApproxCount = MaxRow
    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DeleteRow3"
  Err.Clear
  Unload Me
  
  
End Function
Private Function GetUserData3(Bookmark As Variant, Col As Integer) As Variant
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
        GetUserData3 = Null
    Else
        On Error Resume Next
        bm = rs_Water.Bookmark
        On Error GoTo err_handler
        
        rs_Water.AbsolutePosition = index
      
        Select Case Col
            Case 0
              GetUserData3 = rs_Water!Sample_Type
            Case 1
              GetUserData3 = rs_Water![SampleNo]
                         
        '   UOM Conversions
            Case 2, 3, 6, 8, 9, 11, 12
              Set fld = rs_Water.Fields(Getfld(3, Col))
              X = cu.getX("tblWLWSamples", fld.Name, fld.value)
              GetUserData3 = Format(X, Getfmt(3, Col))
  
            Case 4
              GetUserData3 = rs_Water![colour]
            Case 5
              GetUserData3 = rs_Water![Fluor]
            Case 7
              GetUserData3 = rs_Water![pH]
            Case 10
              GetUserData3 = rs_Water![tracer]
            Case 13
              GetUserData3 = rs_Water![Comments]
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_Water.Bookmark = bm
        
    End If
    
exit_function:
    Exit Function
    
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData3 = Null
   Else
      If Err.Number = 3265 Then
          LogError Err.Number, Err.Description, Me.Name & ".GetUserData3 - Grid column " & Col
      Else
          LogError Err.Number, Err.Description, Me.Name & ".GetUserData3"
      End If
      
      Err.Clear
      Unload Me
   End If
   Resume exit_function
End Function


Private Function GetNewBookmark3() As Variant

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler
    
    If Not SampleValidated Then Exit Function
    UpdateSamples
    DoSampleBatchUpdate

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark3 = MakeBookmark(MaxRow + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
    
' Add a new row to the dataset
    rs_Water.AddNew
    rs_Water![WFSAuto] = CreateGUID
    rs_Water![WSAuto] = lWSAuto
'   rs_Water![WellSequence] = WellID
    rs_Water.Update
    WaterDataChanged = True
'
' Calibrate the scroll bars based on the new dataset
' size.
    TDBGrid3.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark3"
    Err.Clear
    Unload Me
              
End Function
Private Function StoreUserData3(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    On Error GoTo err_handler
    
    Dim index As Long
    Dim X As Variant
    Dim fNAME As String
    Dim i As Integer
    
    
' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData3 = False
    Else
       
       rs_Water.AbsolutePosition = index
    '  rs_Water.Edit
     
       Select Case Col
            Case 0
              rs_Water!Sample_Type = IIf(Len(Userval) = 0, Null, Userval)
            Case 1
              rs_Water![SampleNo] = IIf(Len(Userval) = 0, Null, Userval)
            'Case 2
              'rs_Water![vol] = IIf(Len(Userval) = 0, Null, Userval)
              
        '   UOM Conversions
            Case 2, 3, 6, 8, 9, 11, 12
              fNAME = Getfld(3, Col)
              Set fld = rs_Water.Fields(fNAME)
              X = Userval
              rs_Water.Fields(fNAME) = cu.storeY("tblWLWSamples", fld.Name, X)
            
            Case 4
              rs_Water![colour] = IIf(Len(Userval) = 0, Null, Userval)
            Case 5
              rs_Water![Fluor] = IIf(Len(Userval) = 0, Null, Userval)
            Case 7
              rs_Water![pH] = IIf(Len(Userval) = 0, Null, Userval)
             Case 10
              rs_Water![tracer] = IIf(Len(Userval) = 0, Null, Userval)
            Case 13
              rs_Water![Comments] = IIf(Len(Userval) = 0, Null, Userval)
            Case Else
            ' this should not have happened!
        End Select
    
        
        StoreUserData3 = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData3"
    Resume exit_function
      
End Function
Private Sub UpdateSamples()

  Dim i As Integer
  Dim X As Variant
  
  On Error GoTo err_handler
    
 'If Not SampleDataChanged Then Exit Sub
  
  SampleDataChanged = False
  If rs_Samples.EOF Or rs_Samples.BOF Then Exit Sub

  
  If dtpSDate.DataChanged Then
    If Not IsNull(dtpSDate.value) Then
      rs_Samples![sampledate] = dtpSDate
      SampleDataChanged = True
    End If
  End If
  
' If IsNumeric(Text1(0)) Then rs_Samples![ChamberPressurepsig] = Text1(0)
  If Text1(6).DataChanged Then
    If Len(Text1(6)) > 0 Then
      rs_Samples![SampleNumber] = Text1(6)
      SampleDataChanged = True
    End If
  End If
  
  If Text1(7).DataChanged Then
    If Len(Text1(7)) > 0 Then
      rs_Samples![ChamberNumber] = Text1(7)
      SampleDataChanged = True
    End If
  End If
  
' If Len(Text1(1)) > 0 Then rs_Samples![ChamberSize] = Text1(1)
  If Text1(11).DataChanged Then
    If Len(Text1(11)) > 0 Then
      rs_Samples![Comments] = Text1(11)
      SampleDataChanged = True
    End If
  End If
  
  If cboSampleType.DataChanged Then
    If cboSampleType.ListIndex >= 0 Then
      rs_Samples![SampleType] = cboSampleType
      SampleDataChanged = True
    End If
  End If
  
  
' UOM Conversion
  For i = LBound(fEdit) To UBound(fEdit)
    If Text1(i).DataChanged Then
      Set fld = rs_Samples.Fields(fEdit(i))
      X = Text1(i).Text
      rs_Samples.Fields(fEdit(i)).value = _
        cu.storeY("Wireline_Sample_Table", fld.Name, X)
      SampleDataChanged = True
    End If
  Next
  
    
  If SampleDataChanged Then rs_Samples.Update
  

  btnAdd.Enabled = bWriteOK And rs_Samples.RecordCount > 0
  btnDelete.Enabled = bWriteOK And rs_Samples.RecordCount > 0
  UpdateRecordSelector
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateSamples"
  Resume Next 'exit_Sub
       
End Sub
Private Sub UpdateGridHeaders()
On Error GoTo err_handler
  
  Dim hdg1 As String
  Dim hdg2 As String
  Dim hdg3 As String
  
  hdg1 = "Hydrocarbon Sample Data:  "
  hdg2 = "Gas Sample Data:  "
  hdg3 = "Water Sample Data:  "
  
  If Len(Text1(6)) > 0 Then 'rs_Samples![SampleNumber] = Text1(6)
    hdg1 = hdg1 & "Sample " & Text1(6)
    hdg2 = hdg2 & "Sample " & Text1(6)
    hdg3 = hdg3 & "Sample " & Text1(6)
  End If
    
  If Len(Text1(7)) > 0 Then 'rs_Samples![ChamberNumber] = Text1(7)
    hdg1 = hdg1 & "   Chamber " & Text1(7)
    hdg2 = hdg2 & "   Chamber " & Text1(7)
    hdg3 = hdg3 & "   Chamber " & Text1(7)
  End If
  
  TDBGrid1.Caption = hdg1
  TDBGrid2.Caption = hdg2
  TDBGrid3.Caption = hdg3

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".UpdateGridHeaders"
  Resume exit_sub
        
End Sub
Private Sub btnAdd_Click()
On Error GoTo err_handler

  Dim i As Integer
  Dim NewWSAuto As String
  
' update any edits to existing record
  If SampleValidated Then
  
    UpdateSamples
    
    DoSampleBatchUpdate
    
    If OilDataChanged Then DoOilBatchUpdate
    If GasDataChanged Then DoGasBatchUpdate
    If WaterDataChanged Then DoWaterBatchUpdate
    
  End If
  
  rs_Samples.AddNew
  
  
On Error Resume Next
TryAgain:
  
  NewWSAuto = CreateGUID
  rs_Samples![WSAuto] = NewWSAuto
  If Err.Number = -2147217887 Then
    Err.Clear
    GoTo TryAgain
  End If

On Error GoTo err_handler
 
  rs_Samples![WPDAuto] = lWPDAuto
' rs_Samples![WellSequence] = WellID
  rs_Samples.Update
  SetupFields
  
' rs_Samples.Bookmark = rs_Samples.LastModified

  dtpSDate = Date

'  For i = 0 To 3
'    Text2(i).Text = ""
'  Next i

  
  Text1(0).Text = ""
  Text1(1).Text = ""
  Text1(6).Text = ""
  Text1(7).Text = ""
  Text1(11).Text = ""
  

  lWSAuto = NewWSAuto
  cboSampleType.ListIndex = -1
  
 ' dtpSDate.SetFocus
 
  txtRecordNo = "New Sample"
  
  SSTab1.Tab = 0
  SSTab1_Click -1
  
  SampleDataChanged = True
  ControlsChanged Me, True
  If Me.Visible Then Text1(6).SetFocus
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
  Resume Next 'exit_sub
      
End Sub

Private Sub btnClose_Click()

  If Not SampleValidated Then Exit Sub
  UpdateSamples
  DoSampleBatchUpdate

  If OilDataChanged Then DoOilBatchUpdate
  If GasDataChanged Then DoGasBatchUpdate
  If WaterDataChanged Then DoWaterBatchUpdate
  
  Unload Me
  
End Sub


Private Sub btnDelete_Click()
On Error GoTo err_handler
Dim bInTran As Boolean
Dim i As Integer, rpos As Long
Dim sErr As String
Dim lErr As Long
  
  If Not rs_Samples.EOF Then
    i = MsgBox("Delete Current Sample?", vbYesNo + vbQuestion, "Delete Record")
    If i = vbYes Then
        rpos = rs_Samples.AbsolutePosition
        
''''''''''''''''''
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            RWEB_Open
            cnRweb.BeginTrans
            bInTran = True
            
            NavDeleteForeignKey "Wireline_Sample_Table", rs_Samples.Fields("WSAuto").value, 0, False, False
            
            cnRweb.CommitTrans
            bInTran = False
            
            
            RWEB_Close
         End If
''''''''''''''''''
        OkToCancel = True
        rs_Samples.Delete
        SampleDataChanged = True
        DoSampleBatchUpdate
        If rs_Samples.RecordCount > 0 Then
          If rpos > rs_Samples.RecordCount Then
            rs_Samples.MoveLast
          ElseIf rpos = 1 Then
            rs_Samples.MoveNext
          ElseIf rpos <= rs_Samples.RecordCount Then
            rs_Samples.MovePrevious
          End If
          rpos = rs_Samples.AbsolutePosition
          UpdateRecordSelector
          SetupFields
          ControlsChanged Me, False
          UpdateGridHeaders
          SetupGrids
          
        Else
          i = MsgBox("No more Sample_Data.  Add a new sample?", vbYesNo + vbQuestion, "Delete Record")
          If i = vbYes Then
            btnAdd_Click
          Else
            Unload Me
            Exit Sub
          End If
       End If
    End If
  End If
  
  SSTab1.Tab = 0
  SSTab1_Click -1
  

exit_sub:
    Set rs_Samples.ActiveConnection = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTran Then
        cnRweb.RollbackTrans
        bInTran = False
    End If
    LogError lErr, sErr, Me.Name & ".btnDelete_Click"
    Resume Next 'exit_sub
      
End Sub

Private Sub cboSampleType_Change()
  cboSampleType.DataChanged = True
End Sub

Private Sub cboSampleType_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub cboSampleType_Validate(Cancel As Boolean)
  SampleDataChanged = True
End Sub


Private Sub cmdCancel_Click()
  Unload Me
End Sub

Private Sub cmdCancel_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  OkToCancel = True
  Unload Me
End Sub

Private Sub cmdExportToExcel_Click()
   Dim dbGrid As Object
   Dim strCaption As String
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   Select Case SSTab1.Tab
      Case 0
        Set dbGrid = TDBGrid1
        strCaption = "Hydrocarbon_Samples"
        
      Case 1
        Set dbGrid = TDBGrid2
        strCaption = "Gas_Samples"
        
      Case 2
        Set dbGrid = TDBGrid3
        strCaption = "Water_Filtrate_MudData"
   End Select
   
   sExportFileName = strCaption
   Call ConvertGridToExcel(Me, dbGrid, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdMove_Click(index As Integer)

  On Error GoTo err_handler

  If Not SampleValidated Then Exit Sub
  UpdateSamples
  DoSampleBatchUpdate
  
  
  lWSAuto = rs_Samples![WSAuto]
  
  If GasDataChanged Then DoGasBatchUpdate
  If OilDataChanged Then DoOilBatchUpdate
  If WaterDataChanged Then DoWaterBatchUpdate
    
  Select Case index
    Case 0 'MoveNext
      If rs_Samples.AbsolutePosition < rs_Samples.RecordCount Then
        rs_Samples.MoveNext
      End If
    Case 1 'Movelast
      rs_Samples.MoveLast
    Case 2 'Moveprevious
      If rs_Samples.AbsolutePosition > 1 Then
        rs_Samples.MovePrevious
      End If
    Case 3 'MoveFirst
      rs_Samples.MoveFirst
  End Select
  
  SetupFields
  ControlsChanged Me, False
  UpdateGridHeaders
  SetupGrids
  
  Select Case SSTab1.Tab
    Case 0
      TDBGrid1.Visible = True
    Case 1
      TDBGrid2.Visible = True
    Case 2
      TDBGrid3.Visible = True
  End Select
  
  UpdateRecordSelector
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdMove_Click"
  Resume exit_sub
  
End Sub

Private Sub cmdMove_MouseDown(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  If TDBGrid1.DataChanged Then TDBGrid1.Update
  If TDBGrid2.DataChanged Then TDBGrid2.Update
  If TDBGrid3.DataChanged Then TDBGrid3.Update
End Sub

Private Sub dtpSDate_Change()
   dtpSDate.DataChanged = True
End Sub

Private Sub Form_Activate()
  Text1(6).SetFocus
End Sub

Private Sub Form_Load()
On Error GoTo err_handler

  Dim Item As TrueDBGrid80.ValueItem
  Dim rs_SType As ADODB.Recordset
  Dim sSql As String
  Dim MaxOfSTCode As Long
  Dim lBackColour As Long
  Dim i As Integer
  Dim sCap As String
  Dim fNAME As String
  
   FontFormControls Me
   
  OkToCancel = False
  
' set units conversion object
  Set cu = frmWLPressureHeader.cu
  stbl = "Wireline_Sample_Table"


' UOM Conversion arrays:-
  fNames = Array("ChamberSize", "ChamberPressurepsig")
  fmt = Array("0.00", "0.00")                               '..format decimals

  
  dtpSDate.CustomFormat = "dd-MMM-yyyy"
  dtpSDate.Format = dtpCustom
  
  
  Set rs_Samples = New ADODB.Recordset
  Set rs_HCS = New ADODB.Recordset
  Set rs_Gas = New ADODB.Recordset
  Set rs_Water = New ADODB.Recordset
  
  rs_Samples.CursorLocation = adUseClient
  rs_HCS.CursorLocation = adUseClient
  rs_Gas.CursorLocation = adUseClient
  rs_Water.CursorLocation = adUseClient
  
  
  MaxCol = 0
  MaxRow = 0
  SampleDataChanged = False
  OilDataChanged = False
  GasDataChanged = False
  WaterDataChanged = False
  
   
 'populate Sample_type combo cells in grids
  sSql = "SELECT STAuto, STCodeType, STDesc " _
    & "From tblWLSTCodes ORDER BY STCodeType, STDesc"
    
  Set rs_SType = New ADODB.Recordset   '.OpenRecordset(sSQL, dbOpenForwardOnly)
  rs_SType.CursorLocation = adUseClient
  RWEB_Open
  rs_SType.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs_SType.ActiveConnection = Nothing
  
  cboSampleType.Clear
  TDBGrid1.Columns("Sample type").ValueItems.Clear
  TDBGrid1.Columns("Sample type").ValueItems.Validate = True
  TDBGrid2.Columns("Sample type").ValueItems.Clear
  TDBGrid2.Columns("Sample type").ValueItems.Validate = True
  TDBGrid3.Columns("Sample type").ValueItems.Clear
  TDBGrid3.Columns("Sample type").ValueItems.Validate = True
  

  
  Set Item = New TrueDBGrid80.ValueItem
  
  Do While Not rs_SType.EOF
    
    Item.value = rs_SType.Fields("STAuto").value
    Item.DisplayValue = rs_SType.Fields("STDesc").value
    
    Select Case rs_SType.Fields("STCodeType").value
      Case 0
        cboSampleType.AddItem Item.DisplayValue
      Case 1
        TDBGrid1.Columns("Sample type").ValueItems.Add Item
        If Item.DisplayValue = "Oil" Then
          TDBGrid1.Columns("Sample type").defaultValue = Item.value
        End If
      Case 2
        TDBGrid2.Columns("Sample type").ValueItems.Add Item
        If Item.DisplayValue = "Dry Gas" Then
          TDBGrid2.Columns("Sample type").defaultValue = Item.value
        End If
      Case 3
        TDBGrid3.Columns("Sample type").ValueItems.Add Item
        If Item.DisplayValue = "Filtrate" Then
          TDBGrid3.Columns("Sample type").defaultValue = Item.value
        End If
    End Select
        
    rs_SType.MoveNext
    
  Loop
   
   
  rs_SType.Close
  Set rs_SType = Nothing

' Initialise datasources
  lWPDAuto = frmWLPressureData.lWPDAuto
  
  sSql = _
    " SELECT   WSAuto, WPDAuto, SampleDate, SampleType, SampleNumber, ChamberSize, " _
  & "          ChamberNumber, ChamberPressurepsig, Comments " _
  & " FROM     Wireline_Sample_Table " _
  & " WHERE    Wireline_Sample_Table.WPDAuto = " & SqlChar(lWPDAuto) _
  & " ORDER BY SampleNumber"

  rs_Samples.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Samples.Properties("Update Criteria") = adCriteriaKey
  Set rs_Samples.ActiveConnection = Nothing
  RWEB_Close
    
' set edit priveleges
  TDBGrid1.AllowAddNew = bWriteOK
  TDBGrid1.AllowDelete = bWriteOK
  TDBGrid1.AllowUpdate = bWriteOK
  
  TDBGrid2.AllowAddNew = bWriteOK
  TDBGrid2.AllowDelete = bWriteOK
  TDBGrid2.AllowUpdate = bWriteOK
  
  TDBGrid3.AllowAddNew = bWriteOK
  TDBGrid3.AllowDelete = bWriteOK
  TDBGrid3.AllowUpdate = bWriteOK
  
  
  dtpSDate.Enabled = bWriteOK
  
  Text1(0).Locked = Not bWriteOK
  Text1(6).Locked = Not bWriteOK
  Text1(7).Locked = Not bWriteOK
  Text1(1).Locked = Not bWriteOK
  Text1(11).Locked = Not bWriteOK
  
  lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
  Text1(0).BackColor = lBackColour
  Text1(6).BackColor = lBackColour
  Text1(7).BackColor = lBackColour
  Text1(1).BackColor = lBackColour
  Text1(11).BackColor = lBackColour
  
  cboSampleType.Locked = Not bWriteOK
  cboSampleType.BackColor = lBackColour
  If rs_Samples.RecordCount > 0 Then
    If IsNull(rs_Samples![SampleType]) Then
      cboSampleType.ListIndex = -1
    Else
      cboSampleType = rs_Samples![SampleType]
    End If
  Else
    cboSampleType.ListIndex = -1
  End If
 
  btnAdd.Enabled = bWriteOK And rs_Samples.RecordCount > 0
  btnDelete.Enabled = bWriteOK And rs_Samples.RecordCount > 0
  
  
  If rs_Samples.RecordCount > 0 Then
    rs_Samples.MoveFirst
    SetupFields
    ControlsChanged Me, False
    UpdateGridHeaders
    SetupGrids
  
    Select Case SSTab1.Tab
    Case 0
      TDBGrid1.Visible = True
    Case 1
      TDBGrid2.Visible = True
    Case 2
      TDBGrid3.Visible = True
    End Select
  
    UpdateRecordSelector
    
  Else
    btnAdd_Click
  End If
   
 'TDBGrid1.Visible = True
 

' UOM  (tdbgrid1)                                             2
    '    "SELECT     HCSAuto, WSAuto, Sample_Type, SampleNo, volume, " _
    '                3    4
    '  & "           pp, api, gor, colour, fluor, cgr, comments " _
    '  & "FROM       tblWLHCSamples " _
    '  & "WHERE      ([tblWLHCSamples].WSAuto = " & sqlchar(lWSAuto) & ")"
      
  fNames1 = Array("volume", "pp", "api")
  fCols1 = Array(2, 3, 4)
  fmt1 = Array("0.00", "0.00", "0.00")
  
  For i = LBound(fCols1) To UBound(fCols1)
    sCap = TDBGrid1.Columns(fCols1(i)).Caption
    fNAME = fNames1(i)
    TDBGrid1.Columns(fCols1(i)).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label("tblWLHCSamples", fNAME) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
  
  ' annotate @ temp for specific gravity
  sCap = TDBGrid1.Columns(fCols1(2)).Caption
  Select Case Cur_DisplayUnit
   Case "MetricUnits_Id"
     TDBGrid1.Columns(fCols1(2)).Caption = Mid(sCap, 1, InStr(sCap, _
      "@")) & " 15.56 " & Chr(176) & "C " & Mid(sCap, InStr(sCap, "@") + 2)
   Case Else
     TDBGrid1.Columns(fCols1(2)).Caption = Mid(sCap, 1, InStr(sCap, _
      "@")) & " 60 " & Chr(176) & "F " & Mid(sCap, InStr(sCap, "@") + 2)
  
  End Select
  
  
  
  
    
 '    ssql = _    (tdbgrid2)                                2       3
 '      "SELECT     GSAuto, WSAuto, Sample_type, SampleNo, vol, density, " _
 '                               4   5   6    7    8    9   10    11
 '    & "           gas1, gas2, c1, c2, c3, ic4, nc4, ic5, nc5, c6plus, " _
 '                   12   13
 '    & "           co2, h2s, comments " _
 '    & "FROM       tblWLGSamples" _
 '    & "WHERE      ([tblWLGSamples].WSAuto= " & sqlchar(lWSAuto) & ")"
               
  fNames2 = Array("vol", "density", "c1", "c2", "c3", "ic4", "nc4", "ic5", _
    "nc5", "c6plus", "co2", "h2s")
    
  fCols2 = Array(2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13)
  
  fmt2 = Array("0.00", "0.00", "0", "0", "0", "0", "0", _
    "0", "0", "0", "0", "0")
    
  For i = LBound(fCols2) To UBound(fCols2)
    sCap = TDBGrid2.Columns(fCols2(i)).Caption
    fNAME = fNames2(i)
    TDBGrid2.Columns(fCols2(i)).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label("tblWLGSamples", fNAME) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
  

       
'     ssql = _(tdbGrid3)                                      2
'       "SELECT     WFSAuto, WSAuto, Sample_Type, SampleNo, vol, " _
'                       3                    6        8  9
'     & "           density, colour, fluor, NO3, pH, Cl, K, tracer, " _
'                   11    12
'     & "           Rw, RwTemp, comments " _
'     & "FROM       tblWLWSamples " _
'     & "WHERE      ([tblWLWSamples].WSAuto = " & sqlchar(lWSAuto) & ")"
      
               
  fNames3 = Array("vol", "density", "NO3", "Cl", "K", "Rw", "RwTemp")
  fCols3 = Array(2, 3, 6, 8, 9, 11, 12)
  fmt3 = Array("0.00", "0.00", "0", "0", "0", "0.00", "0.00")
  
  For i = LBound(fCols3) To UBound(fCols3)
    sCap = TDBGrid3.Columns(fCols3(i)).Caption
    fNAME = fNames3(i)
    TDBGrid3.Columns(fCols3(i)).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label("tblWLWSamples", fNAME) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_Sub

End Sub




Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
  On Error Resume Next
  If Not rs_Samples Is Nothing Then
    rs_Samples.Close
    Set rs_Samples = Nothing
  End If
  If Not rs_HCS Is Nothing Then
    rs_HCS.Close
    Set rs_HCS = Nothing
  End If
  If Not rs_Gas Is Nothing Then
    rs_Gas.Close
    Set rs_Gas = Nothing
  End If
  If Not rs_Water Is Nothing Then
    rs_Water.Close
    Set rs_Water = Nothing
  End If
  
' db.Close
' Set db = Nothing
 
End Sub






Private Sub SSTab1_Click(PreviousTab As Integer)
        On Error Resume Next
  
  If SSTab1.Tab <> PreviousTab Then
    UpdateGridHeaders
    SetupGrids
    Select Case SSTab1.Tab
      Case 0
        TDBGrid1.Visible = True
        TDBGrid1.SetFocus
      Case 1
        TDBGrid2.Visible = True
        TDBGrid2.SetFocus
      Case 2
        TDBGrid3.Visible = True
        TDBGrid3.SetFocus
    End Select
  End If
End Sub




Private Sub SSTab1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If TDBGrid1.DataChanged Then TDBGrid1.Update
  If TDBGrid2.DataChanged Then TDBGrid2.Update
  If TDBGrid3.DataChanged Then TDBGrid3.Update
End Sub

Private Sub TDBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
  If Len(Trim(TDBGrid1.Text)) > 0 Then
    If Len(TDBGrid1.Columns(0)) = 0 Then
      TDBGrid1.Columns(0).value = TDBGrid1.Columns(0).defaultValue
    Else
      If ColIndex = 0 Then
        TDBGrid1.Columns(0).defaultValue = TDBGrid1.Columns(0).value
      End If
    End If
  End If
End Sub

Private Sub TDBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
On Error GoTo err_handler

  If Len(TDBGrid1.Text) = 0 Then Exit Sub
  
  Select Case ColIndex
    Case 2, 3, 4, 5, 8
        If Not IsValidDouble(TDBGrid1.Text) Then
            TDBGrid1.PostMsg 1
            Cancel = True
        End If
  End Select

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_BeforeColUpdate"
  Resume exit_sub
        
End Sub



Private Sub TDBGrid1_Error(ByVal DataError As Integer, Response As Integer)
   If DataError = 16389 Or DataError = 3662 Or DataError = 3617 Or DataError = 3619 Then
      Response = 0  'data error generated by cancel delete
   End If
End Sub

Private Sub TDBGrid1_LostFocus()
On Error GoTo err_handler

  If TDBGrid1.DataChanged Then
    TDBGrid1.Update
  End If
       
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_LostFocus"
  Resume exit_sub
        
End Sub

Private Sub TDBGrid1_PostEvent(ByVal MsgId As Integer)
On Error GoTo err_handler

    If MsgId = 1 Then MsgBox "Enter Numeric Data only in this cell"

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_PostEvent"
  Resume exit_sub
        
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler

  Dim rpos As Long
  
  rpos = IndexFromBookmark(TDBGrid1.GetBookmark(0), 0)
  If rpos >= abs_Start And MaxRow > 0 Then _
    rs_HCS.AbsolutePosition = rpos
    
       
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_RowColChange"
  Resume exit_sub
        
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)
  Dim rpos As Long
    
  On Error GoTo err_handler
    
  TDBGrid1.SetFocus
  rpos = IndexFromBookmark(TDBGrid1.GetBookmark(0), 0)
    
  If rpos >= abs_Start And MaxRow > 0 Then _
    rs_HCS.AbsolutePosition = rpos
     
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_SelChange"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid1_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, icount As Integer
    
    On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark1()

' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            NewVal = TDBGrid1.Columns(i).defaultValue
       Else
    
      '   Now store the new values.
          If Not StoreUserData1(NewRowBookmark, i, NewVal) Then
            ' Storage of the data has failed.  Delete the
            ' added row using a function, DeleteRow, which
            ' takes a bookmark as an argument.  Also,
            ' indicate that the update has failed by setting
            ' RowCount to 0.
            DeleteRow1 NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          Else
            icount = icount + 1  'count the number of columns successfully updated
          End If
       End If
    Next i
  
    If icount > 0 Then
      rs_HCS.Update
      OilDataChanged = True
      DoOilBatchUpdate
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_UnboundAddData"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid1_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow1(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub TDBGrid1_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
            RowBuf.value(i, j) = GetUserData1(Bookmark, _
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
     TDBGrid1.ApproxCount = MaxRow
     
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name * ".TDBGrid1_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid1_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer, icount As Integer
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData1(WriteLocation, i, _
               RowBuf.value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            Else                    ' exit the event.
               icount = icount + 1
            End If
        End If
    Next i
    
    If icount > 0 Then
      rs_HCS.Update
      OilDataChanged = True
      DoOilBatchUpdate
    End If
      

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid1_UnboundWriteData"
  Resume exit_sub
      
End Sub

Private Sub TDBGrid2_AfterColUpdate(ByVal ColIndex As Integer)
  If Len(Trim(TDBGrid2.Text)) > 0 Then
      If Len(TDBGrid2.Columns(0)) = 0 Then
        TDBGrid2.Columns(0).value = TDBGrid2.Columns(0).defaultValue
      Else
        If ColIndex = 0 Then
          TDBGrid2.Columns(0).defaultValue = TDBGrid2.Columns(0).value
        End If
      End If
    End If
End Sub

Private Sub TDBGrid2_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
On Error GoTo err_handler

  If Len(TDBGrid2.Text) = 0 Then Exit Sub

  Select Case ColIndex
    Case 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13
        If Not IsValidDouble(TDBGrid2.Text) Then
            TDBGrid2.PostMsg 1
            Cancel = True
        End If
  End Select

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_BeforeColUpdate"
  Resume exit_sub
      
End Sub

Private Sub TDBGrid2_Error(ByVal DataError As Integer, Response As Integer)
   If DataError = 16389 Or DataError = 3662 Or DataError = 3617 Or DataError = 3619 Then
      Response = 0  'data error generated by cancel delete
   End If
End Sub

Private Sub TDBGrid2_LostFocus()
On Error GoTo err_handler

  If TDBGrid2.DataChanged Then
    TDBGrid2.Update
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_LostFocus"
  Resume exit_sub
      
End Sub


Private Sub TDBGrid2_PostEvent(ByVal MsgId As Integer)
On Error GoTo err_handler

  If MsgId = 1 Then MsgBox "Enter Numeric Data only in this cell"

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_PostEvent"
  Resume exit_sub
      
End Sub

Private Sub TDBGrid2_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler

  Dim rpos As Long
  
  rpos = IndexFromBookmark(TDBGrid2.GetBookmark(0), 0)
  If rpos >= abs_Start And MaxRow > 0 Then _
    rs_Gas.AbsolutePosition = rpos
    
       
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_RowColChange"
  Resume exit_sub
        
End Sub

Private Sub TDBGrid2_SelChange(Cancel As Integer)
  Dim rpos As Long
    
  On Error GoTo err_handler
    
  TDBGrid2.SetFocus
  rpos = IndexFromBookmark(TDBGrid2.GetBookmark(0), 0)
    
  If rpos >= abs_Start And MaxRow > 0 Then _
    rs_Gas.AbsolutePosition = rpos
     
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_SelChange"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid2_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, icount As Integer
    
    On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark2()

' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            NewVal = TDBGrid2.Columns(i).defaultValue
       Else
    
      '   Now store the new values.
          If Not StoreUserData2(NewRowBookmark, i, NewVal) Then
            ' Storage of the data has failed.  Delete the
            ' added row using a function, DeleteRow, which
            ' takes a bookmark as an argument.  Also,
            ' indicate that the update has failed by setting
            ' RowCount to 0.
            DeleteRow2 NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub               ' It failed, so exit the event.
          Else
            icount = icount + 1    ' count the successful column updates
          End If
        
       End If
    Next i
 
    If icount > 0 Then
      rs_Gas.Update
      GasDataChanged = True
      DoGasBatchUpdate
    End If
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_UnboundAddData"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid2_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow2(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub TDBGrid2_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
            RowBuf.value(i, j) = GetUserData2(Bookmark, _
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
     TDBGrid2.ApproxCount = MaxRow
     
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid2_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer, icount As Integer
    
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData2(WriteLocation, i, _
               RowBuf.value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
                                   '   update failed, so
            Else                   '   exit the event.
               icount = icount + 1 ' Count the successful column updates
            End If
        End If
    Next i
    
    If icount > 0 Then
      rs_Gas.Update
      GasDataChanged = True
      DoGasBatchUpdate
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid2_UnboundWriteData"
  Resume exit_sub
      
End Sub

Private Sub TDBGrid3_AfterColUpdate(ByVal ColIndex As Integer)
  If Len(Trim(TDBGrid3.Text)) > 0 Then
      If Len(TDBGrid3.Columns(0)) = 0 Then
        TDBGrid3.Columns(0).value = TDBGrid3.Columns(0).defaultValue
      Else
        If ColIndex = 0 Then
          TDBGrid3.Columns(0).defaultValue = TDBGrid3.Columns(0).value
        End If
      End If
    End If
  
End Sub

Private Sub TDBGrid3_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
On Error GoTo err_handler

  If Len(TDBGrid3.Text) = 0 Then Exit Sub

  Select Case ColIndex
    Case 2, 3, 6, 7, 8, 9, 11, 12
        If Not IsValidDouble(TDBGrid3.Text) Then
            TDBGrid3.PostMsg 1
            Cancel = True
        End If
  End Select
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_BeforeColUpdate"
  Resume exit_sub
      
End Sub

Private Sub TDBGrid3_Error(ByVal DataError As Integer, Response As Integer)
   If DataError = 16389 Or DataError = 3662 Or DataError = 3617 Or DataError = 3619 Then
      Response = 0  'data error generated by cancel delete
   End If
End Sub

Private Sub TDBGrid3_LostFocus()
On Error GoTo err_handler

  If TDBGrid3.DataChanged Then
    TDBGrid3.Update
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_LostFocus"
  Resume exit_sub
      
End Sub


Private Sub TDBGrid3_PostEvent(ByVal MsgId As Integer)
On Error GoTo err_handler

If MsgId = 1 Then MsgBox "Enter Numeric Data only in this cell"
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_PostEvent"
  Resume exit_sub
      
End Sub

Private Sub TDBGrid3_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler

  Dim rpos As Long
  
  rpos = IndexFromBookmark(TDBGrid3.GetBookmark(0), 0)
  If rpos >= abs_Start And MaxRow > 0 Then _
    rs_Water.AbsolutePosition = rpos
    
       
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_RowColChange"
  Resume exit_sub
        
End Sub

Private Sub TDBGrid3_SelChange(Cancel As Integer)
  Dim rpos As Long
    
  On Error GoTo err_handler
    
  TDBGrid3.SetFocus
  rpos = IndexFromBookmark(TDBGrid3.GetBookmark(0), 0)
    
  If rpos >= abs_Start And MaxRow > 0 Then _
    rs_Water.AbsolutePosition = rpos
     
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_SelChange"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid3_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, icount As Integer
    
    On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark3()

' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            NewVal = TDBGrid3.Columns(i).defaultValue
       Else
    
      '   Now store the new values.
          If Not StoreUserData3(NewRowBookmark, i, NewVal) Then
            ' Storage of the data has failed.  Delete the
            ' added row using a function, DeleteRow, which
            ' takes a bookmark as an argument.  Also,
            ' indicate that the update has failed by setting
            ' RowCount to 0.
            DeleteRow3 NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          Else
            icount = icount + 1
          End If
          
       End If
    Next i
    
    If icount > 0 Then
      rs_Water.Update
      WaterDataChanged = True
      DoWaterBatchUpdate
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_UnboundAddData"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid3_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow3(Bookmark) Then Bookmark = Null
      
End Sub

Private Sub TDBGrid3_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
            RowBuf.value(i, j) = GetUserData3(Bookmark, _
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
              
  TDBGrid3.ApproxCount = MaxRow
       
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub TDBGrid3_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer, icount As Integer
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData3(WriteLocation, i, _
               RowBuf.value(0, i)) Then
               RowBuf.RowCount = 0  ' Tell the grid the
                                    ' update failed, so exit the event.
            Else
              icount = icount + 1   ' count the successful field updates
            End If
        End If
    Next i
    
    If icount > 0 Then
      rs_Water.Update
      WaterDataChanged = True
      DoWaterBatchUpdate
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".TDBGrid3_UnboundWriteData"
  Resume exit_sub
      
End Sub


Private Sub Text1_GotFocus(index As Integer)
  If index = 6 Then
    If Len(Trim(Text1(6))) = 0 Then
      btnClose.Enabled = False
      btnAdd.Enabled = False
      btnDelete.Enabled = False
    End If
  End If
    
End Sub

Private Sub Text1_KeyPress(index As Integer, KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub Text1_LostFocus(index As Integer)
  If index = 6 Then
    If OkToCancel Then
      OkToCancel = False
      Text1(6).SetFocus
      Exit Sub
    End If
    If Len(Trim(Text1(6))) = 0 Then
      MsgBox "Sample Number is required."
      Text1(6).SetFocus
    End If
  End If
  
    
End Sub

Private Sub Text1_Validate(index As Integer, Cancel As Boolean)

  SampleDataChanged = True
  If Len(Trim(Text1(index))) = 0 Or OkToCancel Then
    Cancel = False
    Exit Sub
  End If
  
  Select Case index
    Case 0, 1, 6, 7
      If Not IsValidDouble(Text1(index)) Then
        If MsgBox("Data must be numeric", vbOK, "Input Error") = vbOK Then
          Call MoveToTextBox(Text1(index))
          Cancel = True
          Exit Sub
        End If
      End If
      If index = 6 Or index = 7 Then UpdateGridHeaders
      If index = 6 Then btnClose.Enabled = True
    Case Else
      '
  End Select

End Sub

