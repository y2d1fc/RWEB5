VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmSelectReportsToSend 
   Caption         =   "Select Reports"
   ClientHeight    =   7275
   ClientLeft      =   570
   ClientTop       =   765
   ClientWidth     =   10020
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7275
   ScaleWidth      =   10020
   Begin VB.Frame Frame3 
      Caption         =   "Frame3"
      Height          =   735
      Left            =   120
      TabIndex        =   18
      Top             =   6360
      Width           =   3375
      Begin VB.OptionButton Option2 
         Caption         =   "Clear All"
         Height          =   255
         Left            =   1680
         TabIndex        =   20
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Select All"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   7680
      TabIndex        =   17
      Top             =   6480
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Export"
      Height          =   495
      Left            =   5640
      TabIndex        =   16
      Top             =   6480
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      Caption         =   "Frame2"
      Height          =   1455
      Left            =   120
      TabIndex        =   3
      Top             =   4800
      Width           =   9735
      Begin VB.CheckBox Check12 
         Caption         =   "Cementing"
         Height          =   255
         Left            =   7920
         TabIndex        =   15
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox Check11 
         Caption         =   "Contractors"
         Height          =   255
         Left            =   7920
         TabIndex        =   14
         Top             =   600
         Width           =   1215
      End
      Begin VB.CheckBox Check10 
         Caption         =   "Sampling"
         Height          =   255
         Left            =   7920
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox Check9 
         Caption         =   "Perforations"
         Height          =   255
         Left            =   5280
         TabIndex        =   12
         Top             =   960
         Width           =   1575
      End
      Begin VB.CheckBox Check8 
         Caption         =   "Completions"
         Height          =   255
         Left            =   5280
         TabIndex        =   11
         Top             =   600
         Width           =   1815
      End
      Begin VB.CheckBox Check7 
         Caption         =   "Plug Records"
         Height          =   255
         Left            =   5280
         TabIndex        =   10
         Top             =   240
         Width           =   1455
      End
      Begin VB.CheckBox Check6 
         Caption         =   "Target Records"
         Height          =   255
         Left            =   2880
         TabIndex        =   9
         Top             =   960
         Width           =   1575
      End
      Begin VB.CheckBox Check5 
         Caption         =   "Partner Interests"
         Height          =   255
         Left            =   2880
         TabIndex        =   8
         Top             =   600
         Width           =   1455
      End
      Begin VB.CheckBox Check4 
         Caption         =   "Well Diary"
         Height          =   255
         Left            =   2880
         TabIndex        =   7
         Top             =   240
         Width           =   1815
      End
      Begin VB.CheckBox Check3 
         Caption         =   "Personnel Record"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   960
         Width           =   1695
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Formation Tops"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   600
         Width           =   1815
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Casing Record"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Reports"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9735
      Begin TabDlg.SSTab SSTab1 
         Height          =   3735
         Left            =   480
         TabIndex        =   1
         Top             =   480
         Width           =   8775
         _ExtentX        =   15478
         _ExtentY        =   6588
         _Version        =   327681
         Tabs            =   8
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "Morning Reports"
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "dbgMorningReports"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "dsMorningReports"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).ControlCount=   2
         TabCaption(1)   =   "Cuttings Descriptions"
         Tab(1).ControlEnabled=   0   'False
         Tab(1).ControlCount=   0
         TabCaption(2)   =   "Pressure Testing"
         Tab(2).ControlEnabled=   0   'False
         Tab(2).ControlCount=   0
         TabCaption(3)   =   "Sidewall Cores"
         Tab(3).ControlEnabled=   0   'False
         Tab(3).ControlCount=   0
         TabCaption(4)   =   "Cores"
         Tab(4).ControlEnabled=   0   'False
         Tab(4).ControlCount=   0
         TabCaption(5)   =   "LWD"
         Tab(5).ControlEnabled=   0   'False
         Tab(5).ControlCount=   0
         TabCaption(6)   =   "Wireline LQC"
         Tab(6).ControlEnabled=   0   'False
         Tab(6).ControlCount=   0
         TabCaption(7)   =   "DST Report"
         Tab(7).ControlEnabled=   0   'False
         Tab(7).ControlCount=   0
         Begin VB.Data dsMorningReports 
            Caption         =   "Data1"
            Connect         =   "Access"
            DatabaseName    =   ""
            DefaultCursorType=   0  'DefaultCursor
            DefaultType     =   2  'UseODBC
            Exclusive       =   0   'False
            Height          =   300
            Left            =   7080
            Options         =   0
            ReadOnly        =   0   'False
            RecordsetType   =   1  'Dynaset
            RecordSource    =   "Morning Report Table"
            Top             =   840
            Width           =   1140
         End
         Begin VB.PictureBox dbgMorningReports 
            Height          =   2535
            Left            =   360
            ScaleHeight     =   2475
            ScaleWidth      =   7875
            TabIndex        =   2
            Top             =   840
            Width           =   7935
         End
      End
   End
End
Attribute VB_Name = "frmSelectReportsToSend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
