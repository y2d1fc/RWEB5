VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{27395F88-0C0C-101B-A3C9-08002B2F49FB}#1.1#0"; "PICCLP32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmWellEdit 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Add/Edit Well"
   ClientHeight    =   7500
   ClientLeft      =   540
   ClientTop       =   765
   ClientWidth     =   11280
   ControlBox      =   0   'False
   HelpContextID   =   10
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7500
   ScaleWidth      =   11280
   Begin MSComDlg.CommonDialog dlgCommon 
      Left            =   10200
      Top             =   4680
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Open / Save *.RTF Files"
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      HelpContextID   =   210
      Left            =   9600
      TabIndex        =   44
      Tag             =   "Cancel - Will delete all entered data."
      Top             =   6840
      Width           =   1455
   End
   Begin VB.Data WellDataSource 
      Caption         =   "Well"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   9600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Well Table"
      Top             =   5400
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      HelpContextID   =   320
      Left            =   9600
      TabIndex        =   43
      Tag             =   "Validate the data entered and save to Database."
      Top             =   6360
      Width           =   1455
   End
   Begin TabDlg.SSTab tabwell 
      Height          =   7215
      Left            =   120
      TabIndex        =   52
      TabStop         =   0   'False
      Top             =   120
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   12726
      _Version        =   393216
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   706
      TabCaption(0)   =   "Well"
      TabPicture(0)   =   "Welledit_ADO.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "frmDates"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame12"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Location"
      TabPicture(1)   =   "Welledit_ADO.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame7"
      Tab(1).Control(1)=   "Frame4"
      Tab(1).Control(2)=   "Frame3"
      Tab(1).ControlCount=   3
      TabCaption(2)   =   "Objectives"
      TabPicture(2)   =   "Welledit_ADO.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame6"
      Tab(2).Control(1)=   "Frame5"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "Geology  Summary"
      TabPicture(3)   =   "Welledit_ADO.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "tlbGeoSummary"
      Tab(3).Control(1)=   "rtfGeoSummary"
      Tab(3).ControlCount=   2
      TabCaption(4)   =   "Drilling Summary"
      TabPicture(4)   =   "Welledit_ADO.frx":0070
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "tlbdrill"
      Tab(4).Control(1)=   "rtfdrilling"
      Tab(4).ControlCount=   2
      Begin ComctlLib.Toolbar tlbGeoSummary 
         Height          =   375
         Left            =   -74745
         TabIndex        =   120
         Top             =   720
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   661
         ButtonWidth     =   609
         ButtonHeight    =   556
         Appearance      =   1
         ImageList       =   "ilstToolbarImages"
         _Version        =   327682
         BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
            NumButtons      =   7
            BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Open File"
               Object.ToolTipText     =   "Load File"
               Object.Tag             =   ""
               ImageIndex      =   1
            EndProperty
            BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Save File"
               Object.ToolTipText     =   "Save File"
               Object.Tag             =   ""
               ImageIndex      =   6
            EndProperty
            BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   ""
               Object.Tag             =   ""
               Style           =   3
               MixedState      =   -1  'True
            EndProperty
            BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Copy"
               Object.ToolTipText     =   "Copy"
               Object.Tag             =   ""
               ImageIndex      =   3
            EndProperty
            BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Paste"
               Object.ToolTipText     =   "Paste"
               Object.Tag             =   ""
               ImageIndex      =   4
            EndProperty
            BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   ""
               Object.Tag             =   ""
               Style           =   3
               MixedState      =   -1  'True
            EndProperty
            BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Enabled         =   0   'False
               Key             =   "Print"
               Object.ToolTipText     =   "Print To Default Printer"
               Object.Tag             =   ""
               ImageIndex      =   5
            EndProperty
         EndProperty
         Begin VB.ComboBox cmbFontColour 
            Height          =   315
            Index           =   0
            Left            =   4560
            TabIndex        =   126
            Top             =   0
            Width           =   1335
         End
         Begin VB.ComboBox cmbFontSize 
            Height          =   315
            Index           =   0
            Left            =   3840
            TabIndex        =   125
            Top             =   0
            Width           =   735
         End
         Begin VB.ComboBox cmbFonts 
            Height          =   315
            Index           =   0
            Left            =   2040
            TabIndex        =   124
            Top             =   0
            Width           =   1815
         End
         Begin VB.CheckBox chkBIU 
            Caption         =   "Bold"
            Height          =   255
            Index           =   0
            Left            =   5985
            TabIndex        =   123
            Top             =   60
            Width           =   735
         End
         Begin VB.CheckBox chkBIU 
            Caption         =   "Italic"
            Height          =   255
            Index           =   1
            Left            =   6720
            TabIndex        =   122
            Top             =   60
            Width           =   645
         End
         Begin VB.CheckBox chkBIU 
            Caption         =   "Underline"
            Height          =   255
            Index           =   2
            Left            =   7425
            TabIndex        =   121
            Top             =   60
            Width           =   975
         End
      End
      Begin ComctlLib.Toolbar tlbdrill 
         Height          =   375
         Left            =   -74745
         TabIndex        =   113
         Top             =   720
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   661
         ButtonWidth     =   609
         ButtonHeight    =   556
         Appearance      =   1
         ImageList       =   "ilstToolbarImages"
         _Version        =   327682
         BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
            NumButtons      =   7
            BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Open File"
               Object.ToolTipText     =   "Load File"
               Object.Tag             =   ""
               ImageIndex      =   1
            EndProperty
            BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Save File"
               Object.ToolTipText     =   "Save File"
               Object.Tag             =   ""
               ImageIndex      =   6
            EndProperty
            BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   ""
               Object.Tag             =   ""
               Style           =   3
               MixedState      =   -1  'True
            EndProperty
            BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Copy"
               Object.ToolTipText     =   "Copy to Clipboard"
               Object.Tag             =   ""
               ImageIndex      =   3
            EndProperty
            BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   "Paste"
               Object.ToolTipText     =   "Paste From Clipboard"
               Object.Tag             =   ""
               ImageIndex      =   4
            EndProperty
            BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Key             =   ""
               Object.Tag             =   ""
               Style           =   3
               MixedState      =   -1  'True
            EndProperty
            BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
               Enabled         =   0   'False
               Key             =   "Print"
               Object.ToolTipText     =   "Print To Default Printer"
               Object.Tag             =   ""
               ImageIndex      =   5
            EndProperty
         EndProperty
         Begin VB.CheckBox chkBIU 
            Caption         =   "Underline"
            Height          =   255
            Index           =   5
            Left            =   7425
            TabIndex        =   119
            Top             =   60
            Width           =   975
         End
         Begin VB.CheckBox chkBIU 
            Caption         =   "Italic"
            Height          =   255
            Index           =   4
            Left            =   6720
            TabIndex        =   118
            Top             =   60
            Width           =   735
         End
         Begin VB.CheckBox chkBIU 
            Caption         =   "Bold"
            Height          =   255
            Index           =   3
            Left            =   5985
            TabIndex        =   117
            Top             =   60
            Width           =   735
         End
         Begin VB.ComboBox cmbFonts 
            Height          =   315
            Index           =   1
            Left            =   2040
            TabIndex        =   116
            Top             =   0
            Width           =   1815
         End
         Begin VB.ComboBox cmbFontSize 
            Height          =   315
            Index           =   1
            Left            =   3840
            TabIndex        =   115
            Top             =   0
            Width           =   735
         End
         Begin VB.ComboBox cmbFontColour 
            Height          =   315
            Index           =   1
            Left            =   4560
            TabIndex        =   114
            Top             =   0
            Width           =   1335
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Elevations"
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
         Left            =   -69480
         TabIndex        =   128
         Top             =   3720
         Width           =   3375
         Begin VB.PictureBox picRigType 
            AutoRedraw      =   -1  'True
            ClipControls    =   0   'False
            Height          =   2280
            Left            =   240
            ScaleHeight     =   2220
            ScaleWidth      =   2865
            TabIndex        =   132
            TabStop         =   0   'False
            Top             =   720
            Width           =   2925
         End
         Begin VB.OptionButton chkRigType 
            Caption         =   "Platform"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   131
            TabStop         =   0   'False
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton chkRigType 
            Caption         =   "SemiSub"
            Height          =   255
            Index           =   1
            Left            =   1320
            TabIndex        =   130
            TabStop         =   0   'False
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton chkRigType 
            Caption         =   "Land"
            Height          =   255
            Index           =   2
            Left            =   2400
            TabIndex        =   129
            TabStop         =   0   'False
            Top             =   240
            Width           =   855
         End
      End
      Begin RichTextLib.RichTextBox rtfdrilling 
         DataField       =   "Drilling Summary"
         DataSource      =   "WellDataSource"
         Height          =   5805
         Left            =   -74760
         TabIndex        =   35
         Top             =   1260
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   10239
         _Version        =   393217
         HideSelection   =   0   'False
         ScrollBars      =   3
         RightMargin     =   0.5
         TextRTF         =   $"Welledit_ADO.frx":008C
      End
      Begin RichTextLib.RichTextBox rtfGeoSummary 
         DataField       =   "Geological Summary"
         DataSource      =   "WellDataSource"
         Height          =   5805
         Left            =   -74760
         TabIndex        =   34
         Top             =   1260
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   10239
         _Version        =   393217
         BorderStyle     =   0
         HideSelection   =   0   'False
         ScrollBars      =   3
         RightMargin     =   0.5
         TextRTF         =   $"Welledit_ADO.frx":013A
      End
      Begin VB.Frame Frame12 
         Caption         =   "Costing"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2775
         Left            =   5160
         TabIndex        =   104
         Top             =   4200
         Width           =   3735
         Begin VB.TextBox txtTotalDaysOnLocation 
            BackColor       =   &H00C0E0FF&
            Height          =   375
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   111
            TabStop         =   0   'False
            Top             =   2160
            Width           =   2055
         End
         Begin VB.TextBox txtAvgDailyCost 
            BackColor       =   &H00C0E0FF&
            Height          =   375
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   109
            TabStop         =   0   'False
            Top             =   1560
            Width           =   2055
         End
         Begin VB.TextBox txtTotalWellCost 
            BackColor       =   &H00C0E0FF&
            Height          =   375
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   107
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.TextBox txtCostCode 
            DataField       =   "Cost Code"
            DataSource      =   "WellDataSource"
            Height          =   375
            Left            =   1560
            MaxLength       =   25
            TabIndex        =   105
            Top             =   360
            Width           =   2055
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            Caption         =   "Days On Location"
            Height          =   375
            Left            =   120
            TabIndex        =   112
            Top             =   2160
            Width           =   1335
         End
         Begin VB.Label Label58 
            Alignment       =   1  'Right Justify
            Caption         =   "Avg Daily Cost"
            Height          =   375
            Left            =   360
            TabIndex        =   110
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            Caption         =   "Total Well Cost"
            Height          =   375
            Left            =   360
            TabIndex        =   108
            Top             =   960
            Width           =   1095
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            Caption         =   "Cost Code"
            Height          =   375
            Left            =   360
            TabIndex        =   106
            Top             =   360
            Width           =   1095
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Drill Depths"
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
         Left            =   -74880
         TabIndex        =   80
         Top             =   4680
         Width           =   8775
         Begin VB.TextBox txtObj 
            DataField       =   "Current Status"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   440
            Index           =   9
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   33
            Tag             =   "Current Status of well"
            Top             =   1560
            Width           =   3495
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Post Drill TVDSS"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   450
            Index           =   8
            Left            =   1800
            MaxLength       =   12
            TabIndex        =   32
            Tag             =   "Post Drill TD (tvdss)"
            Top             =   960
            Width           =   3495
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Post Drill TD"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   460
            Index           =   7
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   31
            Tag             =   "Post Drill TD (md)"
            Top             =   360
            Width           =   3495
         End
         Begin VB.Label Label55 
            Caption         =   "Meters"
            Height          =   255
            Left            =   5400
            TabIndex        =   103
            Top             =   1800
            Width           =   855
         End
         Begin VB.Label Label54 
            Caption         =   "Meters"
            Height          =   255
            Left            =   5400
            TabIndex        =   102
            Top             =   1200
            Width           =   855
         End
         Begin VB.Label Label53 
            Caption         =   "Meters"
            Height          =   255
            Left            =   5400
            TabIndex        =   101
            Top             =   600
            Width           =   855
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            Caption         =   "Current Status"
            Height          =   255
            Left            =   360
            TabIndex        =   90
            Top             =   1680
            Width           =   1335
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            Caption         =   "Post Drill TD (TVDSS)"
            Height          =   255
            Left            =   120
            TabIndex        =   89
            Top             =   1080
            Width           =   1575
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            Caption         =   "Post Drill TD (MD)"
            Height          =   255
            Left            =   240
            TabIndex        =   88
            Top             =   480
            Width           =   1455
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Objectives"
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
         Left            =   -74880
         TabIndex        =   79
         Top             =   480
         Width           =   8775
         Begin VB.TextBox txtObj 
            DataField       =   "Plugback TD (MD)"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   470
            Index           =   6
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   30
            Tag             =   "Plugback (MD)"
            Top             =   3480
            Width           =   3495
         End
         Begin VB.Frame Frame11 
            Height          =   615
            Left            =   1800
            TabIndex        =   91
            Tag             =   "Well Designation - Exploration - Development - Appraisal"
            Top             =   240
            Width           =   6855
            Begin VB.OptionButton chkApp 
               Caption         =   "Appraisal"
               Height          =   195
               Left            =   4920
               TabIndex        =   47
               TabStop         =   0   'False
               Top             =   240
               Width           =   1335
            End
            Begin VB.OptionButton chkDev 
               Caption         =   "Development"
               Height          =   195
               Left            =   2640
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   240
               Width           =   1335
            End
            Begin VB.OptionButton chkExp 
               Caption         =   "Exploration"
               Height          =   195
               Left            =   480
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   240
               Width           =   1335
            End
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Planned TVDSS"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   480
            Index           =   5
            Left            =   1800
            MaxLength       =   12
            TabIndex        =   29
            Tag             =   "Planned TD (tvdss)"
            Top             =   3000
            Width           =   3495
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Planned TD"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   490
            Index           =   4
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   28
            Tag             =   "Planned TD (MD)"
            Top             =   2520
            Width           =   3495
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Play Type"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   500
            Index           =   3
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   27
            Tag             =   "Play type"
            Top             =   2040
            Width           =   6855
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Secondary Objective"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   510
            Index           =   2
            Left            =   1800
            MaxLength       =   75
            TabIndex        =   26
            Tag             =   "Secondary Objective"
            Top             =   1560
            Width           =   6855
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Primary Objective"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   520
            Index           =   1
            Left            =   1800
            MaxLength       =   75
            TabIndex        =   25
            Tag             =   "Primary Objective"
            Top             =   1080
            Width           =   6855
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Designation"
            DataSource      =   "WellDataSource"
            Height          =   375
            Index           =   0
            Left            =   240
            TabIndex        =   83
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label52 
            Caption         =   "Meters"
            Height          =   255
            Left            =   5400
            TabIndex        =   100
            Top             =   3600
            Width           =   615
         End
         Begin VB.Label Label51 
            Caption         =   "Meters"
            Height          =   255
            Left            =   5400
            TabIndex        =   99
            Top             =   3120
            Width           =   615
         End
         Begin VB.Label Label46 
            Caption         =   "Meters"
            Height          =   255
            Left            =   5400
            TabIndex        =   98
            Top             =   2640
            Width           =   615
         End
         Begin VB.Label Label61 
            Alignment       =   1  'Right Justify
            Caption         =   "Plugback TD (MD)"
            Height          =   255
            Left            =   120
            TabIndex        =   92
            Top             =   3600
            Width           =   1575
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            Caption         =   "Planned TD (TVDSS)"
            Height          =   255
            Left            =   120
            TabIndex        =   87
            Top             =   3120
            Width           =   1575
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            Caption         =   "Planned TD (MD)"
            Height          =   255
            Left            =   360
            TabIndex        =   86
            Top             =   2640
            Width           =   1335
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            Caption         =   "Play Type"
            Height          =   255
            Left            =   120
            TabIndex        =   85
            Top             =   2160
            Width           =   1575
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            Caption         =   "Secondary Objective"
            Height          =   255
            Left            =   120
            TabIndex        =   84
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            Caption         =   "Primary Objective"
            Height          =   255
            Left            =   120
            TabIndex        =   82
            Top             =   1200
            Width           =   1575
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            Caption         =   "Well Designation"
            Height          =   375
            Left            =   240
            TabIndex        =   81
            Top             =   480
            Width           =   1455
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Geographical Data"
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
         Left            =   -74880
         TabIndex        =   67
         Top             =   3720
         Width           =   5295
         Begin VB.TextBox txtGeo 
            DataField       =   "Datum"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   600
            Index           =   4
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   19
            Tag             =   "Permanent Datum of Well"
            Top             =   360
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Water Depth"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   530
            Index           =   11
            Left            =   1920
            TabIndex        =   24
            Tag             =   "Water Depth"
            Top             =   2760
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "GL Elevation"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   540
            Index           =   10
            Left            =   1920
            TabIndex        =   23
            Tag             =   "Grounf Level Elevation"
            Top             =   2280
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Rig RT above Datum"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   550
            Index           =   9
            Left            =   1920
            TabIndex        =   22
            Tag             =   "Rig RT above Datum"
            Top             =   1800
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Rig KB above Datum"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   560
            Index           =   8
            Left            =   1920
            TabIndex        =   21
            Tag             =   "Rig KB Above Datum"
            Top             =   1320
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Permanent Datum"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   570
            Index           =   7
            Left            =   1920
            TabIndex        =   20
            Tag             =   "Permanent Datum Elevation"
            Top             =   840
            Width           =   2535
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            Caption         =   "Permanent Datum"
            Height          =   375
            Left            =   360
            TabIndex        =   127
            Top             =   480
            Width           =   1335
         End
         Begin VB.Label Label50 
            Caption         =   "Meters"
            Height          =   255
            Left            =   4680
            TabIndex        =   97
            Top             =   2880
            Width           =   495
         End
         Begin VB.Label Label49 
            Caption         =   "Meters"
            Height          =   255
            Left            =   4680
            TabIndex        =   96
            Top             =   2400
            Width           =   495
         End
         Begin VB.Label Label48 
            Caption         =   "Meters"
            Height          =   255
            Left            =   4680
            TabIndex        =   95
            Top             =   1920
            Width           =   495
         End
         Begin VB.Label Label47 
            Caption         =   "Meters"
            Height          =   255
            Left            =   4680
            TabIndex        =   94
            Top             =   1440
            Width           =   495
         End
         Begin VB.Label Label45 
            Caption         =   "Meters"
            Height          =   255
            Index           =   0
            Left            =   4680
            TabIndex        =   93
            Top             =   960
            Width           =   495
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Depth"
            Height          =   255
            Left            =   360
            TabIndex        =   78
            Top             =   2880
            Width           =   1335
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            Caption         =   "GL Elevation"
            Height          =   375
            Left            =   360
            TabIndex        =   77
            Top             =   2400
            Width           =   1335
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            Caption         =   "Rig RT above Datum"
            Height          =   375
            Left            =   120
            TabIndex        =   76
            Top             =   1920
            Width           =   1575
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            Caption         =   "Rig KB above Datum"
            Height          =   375
            Left            =   120
            TabIndex        =   75
            Top             =   1440
            Width           =   1575
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            Caption         =   "Perm. Datum Elev. (m)"
            Height          =   375
            Left            =   120
            TabIndex        =   74
            Top             =   960
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3135
         Left            =   -74880
         TabIndex        =   66
         Top             =   480
         Width           =   8775
         Begin VB.TextBox txtGeo 
            DataField       =   "Rig Name"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   600
            Index           =   13
            Left            =   6000
            MaxLength       =   50
            TabIndex        =   16
            Tag             =   "Name of Rig"
            Top             =   1440
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Drilling Contractor"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   600
            Index           =   12
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   15
            Tag             =   "Name of Drilling Contractor"
            Top             =   1440
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Seismic Reference"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   580
            Index           =   6
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   18
            Tag             =   "Seismic Reference"
            Top             =   2640
            Width           =   6615
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Central Meridian"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   590
            Index           =   5
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   17
            Tag             =   "Other Location Details"
            Top             =   2040
            Width           =   6615
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Northing"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   610
            Index           =   3
            Left            =   6000
            MaxLength       =   15
            TabIndex        =   14
            Tag             =   "Wells Northing Location"
            Top             =   840
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Easting"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   620
            Index           =   2
            Left            =   6000
            MaxLength       =   15
            TabIndex        =   13
            Tag             =   "Well's Easting Location "
            Top             =   240
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Longitude"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   630
            Index           =   1
            Left            =   1920
            MaxLength       =   25
            TabIndex        =   12
            Tag             =   "Well's Longitude Location"
            Top             =   840
            Width           =   2535
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Latitude"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   640
            Index           =   0
            Left            =   1920
            MaxLength       =   25
            TabIndex        =   11
            Tag             =   "Well's Latitude Location"
            Top             =   240
            Width           =   2535
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            Caption         =   "Drilling Rig"
            Height          =   375
            Left            =   4560
            TabIndex        =   134
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Drilling Contractor"
            Height          =   375
            Left            =   360
            TabIndex        =   133
            Top             =   1560
            Width           =   1335
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "Seismic Reference"
            Height          =   255
            Left            =   360
            TabIndex        =   73
            Top             =   2760
            Width           =   1335
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            Caption         =   "Location"
            Height          =   375
            Left            =   360
            TabIndex        =   72
            Top             =   2160
            Width           =   1335
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            Caption         =   "Northing Y (m)"
            Height          =   255
            Left            =   4680
            TabIndex        =   71
            Top             =   960
            Width           =   1095
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Caption         =   "Easting X (m)"
            Height          =   255
            Left            =   4680
            TabIndex        =   70
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "Longitude"
            Height          =   375
            Left            =   360
            TabIndex        =   69
            Top             =   960
            Width           =   1335
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Caption         =   "Latitude"
            Height          =   375
            Left            =   360
            TabIndex        =   68
            Top             =   360
            Width           =   1335
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Well Details"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3615
         Left            =   120
         TabIndex        =   55
         Top             =   480
         Width           =   8775
         Begin VB.TextBox txtSideTrack 
            Height          =   375
            Left            =   6840
            TabIndex        =   137
            Text            =   "     "
            Top             =   240
            Width           =   975
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Well"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   650
            Index           =   0
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   0
            Tag             =   "Enter Well Name"
            Top             =   240
            Width           =   3735
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Country"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   660
            Index           =   6
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   6
            Tag             =   "Country"
            Top             =   3120
            Width           =   5775
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Licence Number"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   670
            Index           =   4
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   4
            Tag             =   "Permit Liscence Number"
            Top             =   2160
            Width           =   5775
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Permit"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   680
            Index           =   3
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   3
            Tag             =   "Basin Name"
            Top             =   1680
            Width           =   5775
         End
         Begin VB.TextBox txtWell 
            DataField       =   "State"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   690
            Index           =   5
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   5
            Tag             =   "State"
            Top             =   2640
            Width           =   5775
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Field"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   700
            Index           =   2
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   2
            Tag             =   "Field Name"
            Top             =   1200
            Width           =   5775
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Contract Operator"
            DataSource      =   "WellDataSource"
            Height          =   375
            HelpContextID   =   710
            Index           =   1
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   1
            Tag             =   "Contract Operator"
            Top             =   720
            Width           =   5775
         End
         Begin VB.Label lblHole 
            Caption         =   "Hole"
            Height          =   375
            Left            =   6240
            TabIndex        =   136
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Well"
            Height          =   375
            Left            =   840
            TabIndex        =   135
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            Caption         =   "Country"
            Height          =   375
            Left            =   120
            TabIndex        =   61
            Top             =   3120
            Width           =   1815
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   375
            Left            =   120
            TabIndex        =   60
            Top             =   2640
            Width           =   1815
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Permit/Licence  Number"
            Height          =   375
            Left            =   120
            TabIndex        =   59
            Top             =   2160
            Width           =   1815
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "Basin"
            Height          =   375
            Left            =   360
            TabIndex        =   58
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Field"
            Height          =   375
            Left            =   720
            TabIndex        =   57
            Top             =   1200
            Width           =   1215
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract Operator"
            Height          =   375
            Left            =   120
            TabIndex        =   56
            Top             =   720
            Width           =   1815
         End
      End
      Begin VB.Frame frmDates 
         Caption         =   "Well Dates"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2775
         HelpContextID   =   720
         Left            =   120
         TabIndex        =   54
         Top             =   4200
         Width           =   4935
         Begin VB.TextBox txtWell 
            Enabled         =   0   'False
            Height          =   375
            Index           =   10
            Left            =   120
            TabIndex        =   51
            Top             =   2280
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtWell 
            Enabled         =   0   'False
            Height          =   375
            Index           =   7
            Left            =   120
            TabIndex        =   48
            Top             =   480
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtWell 
            Enabled         =   0   'False
            Height          =   375
            Index           =   9
            Left            =   120
            TabIndex        =   50
            Top             =   1680
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtWell 
            Enabled         =   0   'False
            Height          =   375
            Index           =   8
            Left            =   120
            TabIndex        =   49
            Top             =   1080
            Visible         =   0   'False
            Width           =   1815
         End
         Begin MSMask.MaskEdBox mtxtDate 
            Height          =   375
            HelpContextID   =   730
            Index           =   3
            Left            =   2040
            TabIndex        =   10
            Tag             =   "Date Time Rig Released"
            Top             =   2295
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   661
            _Version        =   393216
            MaxLength       =   19
            Format          =   "dd/mm/yyyy hh:mm:ss"
            Mask            =   "##/##/#### ##:##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mtxtDate 
            Height          =   375
            HelpContextID   =   740
            Index           =   2
            Left            =   2040
            TabIndex        =   9
            Tag             =   "Date Time TD Reached"
            Top             =   1680
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   661
            _Version        =   393216
            MaxLength       =   19
            Format          =   "dd/mm/yyyy hh:mm:ss"
            Mask            =   "##/##/#### ##:##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mtxtDate 
            Height          =   375
            HelpContextID   =   750
            Index           =   1
            Left            =   2040
            TabIndex        =   8
            Tag             =   "Spud Date and Time"
            Top             =   1080
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   661
            _Version        =   393216
            MaxLength       =   19
            Format          =   "dd/mm/yyyy hh:mm:ss"
            Mask            =   "##/##/#### ##:##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mtxtDate 
            Height          =   375
            HelpContextID   =   760
            Index           =   0
            Left            =   2055
            TabIndex        =   7
            Tag             =   "Date Time On Location"
            Top             =   480
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   661
            _Version        =   393216
            MaxLength       =   19
            Format          =   "dd/mm/yyyy hh:mm:ss"
            Mask            =   "##/##/#### ##:##:##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time Finished"
            Height          =   375
            Left            =   240
            TabIndex        =   65
            Top             =   2280
            Width           =   1695
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time TD Reached"
            Height          =   375
            Left            =   120
            TabIndex        =   64
            Top             =   1680
            Width           =   1815
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            Caption         =   "Spud Date/Time"
            Height          =   375
            Left            =   600
            TabIndex        =   63
            Top             =   1080
            Width           =   1335
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time on Location"
            Height          =   375
            Left            =   120
            TabIndex        =   62
            Top             =   480
            Width           =   1815
         End
      End
   End
   Begin PicClip.PictureClip picClipRigTypes 
      Left            =   5880
      Top             =   120
      _ExtentX        =   5133
      _ExtentY        =   12039
      _Version        =   393216
      Rows            =   3
      Picture         =   "Welledit_ADO.frx":01E8
   End
   Begin VB.Frame Frame1 
      Caption         =   "Add/Edit Well Info"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4455
      Left            =   9240
      TabIndex        =   53
      Top             =   120
      Width           =   1935
      Begin VB.CommandButton cmdSidetrack 
         Caption         =   "Sidetrack..."
         Height          =   375
         Left            =   240
         TabIndex        =   138
         Top             =   3840
         Width           =   1455
      End
      Begin VB.CommandButton btnContractors 
         Caption         =   "C&ontractors"
         Height          =   375
         Left            =   240
         TabIndex        =   42
         Top             =   3342
         Width           =   1455
      End
      Begin VB.CommandButton cmdPersonnel 
         Caption         =   "&Personnel"
         Height          =   375
         Left            =   240
         TabIndex        =   41
         Top             =   2845
         Width           =   1455
      End
      Begin VB.CommandButton btnFormation 
         Caption         =   "&Formation Tops..."
         Height          =   375
         HelpContextID   =   270
         Left            =   240
         TabIndex        =   37
         Tag             =   "Open Formation Tops Dialog Box"
         Top             =   857
         Width           =   1455
      End
      Begin VB.CommandButton btnTargets 
         Caption         =   "&Targets..."
         Height          =   375
         HelpContextID   =   280
         Left            =   240
         TabIndex        =   38
         Tag             =   "Open Target Dialog Box"
         Top             =   1354
         Width           =   1455
      End
      Begin VB.CommandButton btnInterests 
         Caption         =   "&Interests..."
         Height          =   375
         HelpContextID   =   290
         Left            =   240
         TabIndex        =   36
         Tag             =   "Open Interests Dialog Box"
         Top             =   360
         Width           =   1455
      End
      Begin VB.CommandButton btnPlugs 
         Caption         =   "Pl&ugs..."
         Height          =   375
         HelpContextID   =   300
         Left            =   240
         TabIndex        =   40
         Tag             =   "Open Plug Dialog Box"
         Top             =   2348
         Width           =   1455
      End
      Begin VB.CommandButton btnCasings 
         Caption         =   "C&asing..."
         Height          =   375
         HelpContextID   =   310
         Left            =   240
         TabIndex        =   39
         Tag             =   "Open Casing Dialog Box"
         Top             =   1851
         Width           =   1455
      End
   End
   Begin ComctlLib.ImageList ilstToolbarImages 
      Left            =   9360
      Top             =   4440
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   6
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Welledit_ADO.frx":41032
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Welledit_ADO.frx":41574
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Welledit_ADO.frx":41AB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Welledit_ADO.frx":41FF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Welledit_ADO.frx":4253A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Welledit_ADO.frx":42A7C
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmWellEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const CASINGTABLEMAXROWS = 10
Const sDATEFORMAT = "dd/mm/yyyy hh:mm:ss"
Private bUpdateDate
Public RetVal As Integer

Public Sub Initialise()
    On Error Resume Next
    Dim i As Integer
    Dim rsDummy As Recordset
    Dim dbDummy As Database
    Dim sSQL As String
   
    'get the dates from the data control recordset and update the text boxes
    txtWell(7).Text = "" & WellDataSource.Recordset.Fields("DateOn Location").Value
    txtWell(8).Text = "" & WellDataSource.Recordset.Fields("Spud Date").Value
    txtWell(9).Text = "" & WellDataSource.Recordset.Fields("Date TD Reached").Value
    txtWell(10).Text = "" & WellDataSource.Recordset.Fields("Date Finished").Value
    tabwell.Tab = 0
        
    ' Ensure that we're accessing the chosen well
    WellDataSource.DatabaseName = sDBPathName
    WellDataSource.RecordSource = "SELECT * FROM [Well Table] WHERE [Sequence] = " & Str$(WellID)
    WellDataSource.Refresh
    If UCase(WellDataSource.Recordset.Fields("Designation").Value) = "E" Then
        chkExp.Value = True
    ElseIf UCase(WellDataSource.Recordset.Fields("Designation").Value) = "D" Then
        chkDev.Value = True
    ElseIf UCase(WellDataSource.Recordset.Fields("Designation").Value) = "A" Then
        chkApp.Value = True
    Else
        chkExp.Value = True
        txtObj(0).Text = "E"
    End If
    
    picRigType.Visible = False
    
    'Calculate Cost Fields on well Tab
    If Trim(WellDataSource.Recordset.Fields("Well").Value) = "NEW WELL" Then
        txtCostCode.Text = ""
        txtTotalWellCost.Text = "0"
        txtAvgDailyCost.Text = "0"
        txtTotalDaysOnLocation.Text = "0"
    Else
        Set dbDummy = Workspaces(0).OpenDatabase(sDBPathName)
        Set rsDummy = dbDummy.OpenRecordset("SELECT * FROM [tblMorning_Reports] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) & ")")
        If rsDummy.EOF Then
            txtTotalWellCost.Text = "0"
            txtAvgDailyCost.Text = "0"
            Set rsDummy = Nothing
        Else
            'Calculate Total Cost from Morning reports Table
            Set rsDummy = dbDummy.OpenRecordset("SELECT Sum([DailyCost]) As [Total Cost] FROM [tblMorning_Reports] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) & ")")
            frmWellEdit.txtTotalWellCost.Text = "" & "$" & CCur(rsDummy.Fields("Total Cost").Value)
            'calculate Average DailyCost from Morning Reports Table.
            Set rsDummy = dbDummy.OpenRecordset("SELECT Avg([DailyCost]) As [Average Cost] FROM [tblMorning_Reports] " _
                            & "WHERE ([Well Sequence] = " & Str$(WellID) & ")")
            frmWellEdit.txtAvgDailyCost.Text = "$" & CCur(rsDummy.Fields("Average Cost").Value)
            Set rsDummy = Nothing
        End If
        
         dbDummy.Close
        'Days on Location
        Dim sDateDiff As String
        If IsValidDate(txtWell(7).Text) Then
            If Len(txtWell(10).Text) = 0 Then
                sDateDiff = Format(Str$((DateDiff("h", DateValue(txtWell(7).Text) + TimeValue(txtWell(7).Text), Now)) / 24), "##,##0.00")
            Else
                sDateDiff = Format(Str$((DateDiff("h", DateValue(txtWell(7).Text) + TimeValue(txtWell(7).Text), DateValue(txtWell(10).Text) + TimeValue(txtWell(10).Text)) / 24)), "##,##0.00")
            End If
            frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
        Else
            frmWellEdit.txtTotalDaysOnLocation.Text = "0"
        End If
    End If
    
    bUpdateDate = True
    For i = 0 To 3
        ExpandDateTime (i)
    Next i
    bUpdateDate = True
    
    Centre Me
    
End Sub

Private Sub UpDateDateTime(i As Integer)
On Error Resume Next
    ' Put date template info into date field
    Dim sDT As String
    If bUpdateDate Then
        txtWell(i + 7).Text = Format(mtxtDate(i).Text, sDATEFORMAT)
    End If
End Sub

Private Sub ExpandDateTime(i As Integer)
On Error Resume Next
    Dim dDate As Date
    
    ' Expand date field to template boxes
    If bUpdateDate Then
        bUpdateDate = False
        If (Len(txtWell(i + 7).Text) > 0) Then
            If IsDate(txtWell(i + 7).Text) Then
                dDate = CDate(txtWell(i + 7).Text)
                
                If Year(dDate) < 1000 Then
                    dDate = dDate + 365000
                End If
                
                mtxtDate(i).Text = Format(dDate, sDATEFORMAT)
            End If
        End If
        bUpdateDate = True
    End If
     
End Sub

Private Function ValidateTabs() As Boolean
On Error Resume Next
    Dim bError As Boolean

    ' Check each tab (in turn) for
    ' validation errors.  The tab index is passed
    ' to each function so the tab can be made current
    bError = ValidateWellTab(0)
    If Not (bError) Then
        bError = ValidateGeoTab(1)
    End If
    If Not (bError) Then
        bError = ValidateObjTab(2)
    End If
    ValidateGeoSumTab
    ValidateDrillSumTab
    ValidateTabs = bError
    
End Function

Private Sub btnCancel_Click()
On Error Resume Next
    Dim sMsg As String
    Dim iReturn As Integer
    
    ' Cancelling this screen is only possible if this well
    'has just been added.  Prompt before discarding this info
    
    sMsg = "Any changes made will be lost" & Chr$(13) & "Proceed?"
    iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Cancel Add Well?")
    If (iReturn = vbYes) Then
        RetVal = Cancel
        Hide
        Unload Me
    End If
End Sub

Private Sub btnCasings_Click()
On Error Resume Next
    ' Create the recordset of casing info
    '   relevant to this well
    ShowStatus ("Loading casing for " & Trim(sWellName) & "...")
    Screen.MousePointer = 11
    If DOLOAD Then
        Load frmCasing
    End If

    frmCasing.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmCasing.Show vbModal

End Sub

Private Sub btnContractors_Click()
On Error Resume Next
    ' Create the recordset of contractor info
    '   relevant to this well
    ShowStatus ("Loading contractors for " & Trim(sWellName) & "...")
    Screen.MousePointer = 11
    If DOLOAD Then
        Load frmContractors
    End If

    frmContractors.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmContractors.Show vbModal
End Sub

Private Sub btnFormation_Click()
    On Error Resume Next
    ShowStatus ("Loading Formation Tops for " & Trim(sWellName) & "...")
    Screen.MousePointer = 11
    If DOLOAD Then
        Load frmFormation
    End If
    frmFormation.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmFormation.Show vbModal
End Sub

Private Sub btnInterests_Click()
    On Error Resume Next
    ShowStatus ("Loading Interests for " & Trim(sWellName) & "...")
    Screen.MousePointer = 11
    
    If DOLOAD Then
        Load frmPartner
    End If
    frmPartner.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmPartner.Show vbModal
End Sub

Private Sub btnTargets_Click()
    On Error Resume Next
    ShowStatus ("Loading Targets for " & Trim(sWellName) & "...")
    Screen.MousePointer = 11
    If DOLOAD Then
        Load frmTarget
    End If
    frmTarget.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmTarget.Show vbModal
End Sub

Private Sub btnOK_Click()
On Error Resume Next
    Dim bError As Boolean
    Dim i As Integer
    
    ' Update the date fields from the templates
    For i = 0 To 3
        UpDateDateTime (i)
    Next i

    ' Perform the validation
    bError = ValidateTabs
    
    If Not (bError) Then
        
        ' Hide this form
        RetVal = OK
        On Error GoTo UpdateError
        'Commit dates to recordset.
        WellDataSource.UpdateRecord
        WellDataSource.Recordset.Edit
        WellDataSource.Recordset.Fields("DateOn Location").Value = mtxtDate(0).Text
        WellDataSource.Recordset.Fields("Spud Date").Value = mtxtDate(1).Text
        If IsDate(mtxtDate(2).Text) Then
            WellDataSource.Recordset.Fields("Date TD Reached").Value = mtxtDate(2).Text
        ElseIf mtxtDate(2).Text = "__/__/____ __:__:__" Then
            WellDataSource.Recordset.Fields("Date TD Reached").Value = Nothing
        End If
        If IsDate(mtxtDate(3).Text) Then
            WellDataSource.Recordset.Fields("Date Finished").Value = mtxtDate(3).Text
        ElseIf mtxtDate(3).Text = "__/__/____ __:__:__" Then
            WellDataSource.Recordset.Fields("Date Finished").Value = Nothing
        End If
        WellDataSource.UpdateRecord
        'On Error GoTo 0
        sWellName = Trim(txtWell(0).Text)
        Hide
        'Unload Me
    End If
    Exit Sub
UpdateError:
    MsgBox "An update error has occurred, changes not saved.", vbOKOnly, "Error"
    Hide
    'Unload Me
End Sub


Private Sub btnPlugs_Click()
On Error Resume Next
    ShowStatus ("Loading Plugs for " & Trim(sWellName) & "...")
    ' Create the recordset of casing info
    '   relevant to this well
    If DOLOAD Then
        Load frmPlug
    End If
    frmPlug.Initialise
    ShowStatus ("")
    frmPlug.Show vbModal
    'If DOUNLOAD Then
    '    Unload frmPlug
    'End If
End Sub


Private Sub chkApp_Click()
    txtObj(0).Text = "A"
End Sub

Private Sub chkBIU_Click(Index As Integer)


    Select Case Index
     Case 0
        If rtfGeoSummary.SelBold = False Then
            rtfGeoSummary.SelBold = True
            'rtfGeoSummary.SetFocus
        Else
            rtfGeoSummary.SelBold = False
            'rtfGeoSummary.SetFocus
        End If
    Case 1
        If rtfGeoSummary.SelItalic = False Then
            rtfGeoSummary.SelItalic = True
            'rtfGeoSummary.SetFocus
        Else
            rtfGeoSummary.SelItalic = False
            'rtfGeoSummary.SetFocus
        End If
    Case 2
        If rtfGeoSummary.SelUnderline = False Then
            rtfGeoSummary.SelUnderline = True
            'rtfGeoSummary.SetFocus
        Else
            rtfGeoSummary.SelUnderline = False
            'rtfGeoSummary.SetFocus
        End If
    Case 3
        If rtfdrilling.SelBold = False Then
            rtfdrilling.SelBold = True
            'rtfdrilling.SetFocus
        Else
            rtfdrilling.SelBold = False
            'rtfdrilling.SetFocus
        End If
    Case 4
        If rtfdrilling.SelItalic = False Then
            rtfdrilling.SelItalic = True
            'rtfdrilling.SetFocus
        Else
            rtfdrilling.SelItalic = False
            'rtfdrilling.SetFocus
        End If
    Case 5
        If rtfdrilling.SelUnderline = False Then
            rtfdrilling.SelUnderline = True
            'rtfdrilling.SetFocus
        Else
            rtfdrilling.SelUnderline = False
            'rtfdrilling.SetFocus
        End If
    End Select
    
End Sub

Private Sub chkDev_Click()
    txtObj(0).Text = "D"
End Sub

Private Sub chkExp_Click()
    txtObj(0).Text = "E"
End Sub

Private Sub chkExp_GotFocus()
        tabwell.Tab = 2
End Sub


Private Sub chkRigType_Click(Index As Integer)
On Error Resume Next
    If Index = 0 Then
        picRigType.Visible = True
        picRigType.Picture = picClipRigTypes.GraphicCell(1)
    Else
        If Index = 1 Then
            picRigType.Visible = True
            picRigType.Picture = picClipRigTypes.GraphicCell(0)
        Else
            picRigType.Visible = True
            picRigType.Picture = picClipRigTypes.GraphicCell(2)
        End If
    End If
End Sub


Private Sub cmbFontColour_Click(Index As Integer)
    ' Change font colors of text using the
    ' Select Case statement with the ListIndex of the
    ' ComboBox control. Set the colors with
    ' the intrinsic constants for color.
    If Index = 0 Then
        With rtfGeoSummary
        Select Case cmbFontColour(Index).ListIndex
        Case 0
            .SelColor = vbBlack
        Case 1
            .SelColor = vbBlue
        Case 2
            .SelColor = vbRed
        Case 3
            .SelColor = vbGreen
        End Select
        End With
        'rtfGeoSummary.SetFocus
    ElseIf Index = 1 Then
        With rtfdrilling
        Select Case cmbFontColour(Index).ListIndex
        Case 0
            .SelColor = vbBlack
        Case 1
            .SelColor = vbBlue
        Case 2
            .SelColor = vbRed
        Case 3
            .SelColor = vbGreen
        End Select
        End With
        ' Return focus to the RichTextbox control.
        'rtfdrilling.SetFocus
    End If
End Sub

Private Sub cmbFonts_Click(Index As Integer)
    If Index = 0 Then
        rtfGeoSummary.SelFontName = cmbFonts(Index).Text
        'rtfGeoSummary.SetFocus
    ElseIf Index = 1 Then
        rtfdrilling.SelFontName = cmbFonts(Index).Text
        'rtfdrilling.SetFocus
    End If
End Sub

Private Sub cmbFontSize_Click(Index As Integer)
        If Index = 0 Then
            rtfGeoSummary.SelFontSize = cmbFontSize(Index).Text
            'rtfGeoSummary.SetFocus
        ElseIf Index = 1 Then
            rtfdrilling.SelFontSize = cmbFontSize(Index).Text
            'rtfdrilling.SetFocus
        End If
End Sub

Private Sub cmdPersonnel_Click()
    On Error Resume Next
    ShowStatus ("Loading Personnel form for " & Trim(sWellName) & "...")
    Screen.MousePointer = 11
    
    If DOLOAD Then
        Load frmPOBList
    End If
    frmPOBList.Initialise
    ShowStatus ("")
    Screen.MousePointer = 0
    frmPOBList.Show vbModal
    'If DOUNLOAD Then
    '    Unload frmPOBList
    'End If
End Sub


Private Sub cmdSidetrack_Click()
  frmSidetrack.Show 1
End Sub

Private Sub Form_Load()
On Error Resume Next
Dim i, n As Integer
    ' Ensure that we're accessing the chosen well
    WellDataSource.DatabaseName = sDBPathName
    WellDataSource.RecordSource = "SELECT * FROM [Well Table] WHERE [Sequence] = " & Str$(WellID)
    WellDataSource.Refresh
    For n = 0 To 1
        With cmbFonts(n)
            For i = 0 To Screen.FontCount - 1
                .AddItem Screen.Fonts(i)
            Next i
        End With
        With cmbFontSize(n)
        ' Populate the combo with sizes in
        ' increments of 2.
            For i = 8 To 72 Step 2
                .AddItem i
            Next i
            ' Set ListIndex to 0
            .ListIndex = 1 ' size 10.
        End With
        With cmbFontColour(n)
            .AddItem "Black"
            .AddItem "Blue"
            .AddItem "Red"
            .AddItem "Green"
            .ListIndex = 0
        End With
    Next n
    rtfGeoSummary_Click
        ' Configure dlgOpenFile for opening and
    ' saving files.
    With dlgCommon
        .DefaultExt = ".rtf"
        .Filter = "RTF file (*.RTF) | *.RTF"
    End With
    Centre Me
End Sub

Private Sub mtxtDate_Change(Index As Integer)
    UpDateDateTime (Index)
End Sub
Private Sub mtxtDate_LostFocus(Index As Integer)
    
On Error Resume Next
    Dim sDateDiff As String
    UpDateDateTime (Index)
    If IsDate(txtWell(7).Text) Then
        If Not (IsDate(txtWell(10).Text)) Then 'Len(txtWell(10).Text) = 0 Then
            sDateDiff = Format(Str$((DateDiff("h", DateValue(txtWell(7).Text) + TimeValue(txtWell(7).Text), Now)) / 24), "##,##0.00")
        Else
            sDateDiff = Format(Str$((DateDiff("h", DateValue(txtWell(7).Text) + TimeValue(txtWell(7).Text), DateValue(txtWell(10).Text) + TimeValue(txtWell(10).Text)) / 24)), "##,##0.00")
        End If
        frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
    Else
        frmWellEdit.txtTotalDaysOnLocation.Text = "0"
    End If

End Sub
Private Sub rtfdrilling_Click()
    If rtfdrilling.SelLength = 0 Then
        cmbFonts(1).Text = rtfdrilling.SelFontName
        cmbFontSize(1).Text = rtfdrilling.SelFontSize
        Select Case rtfdrilling.SelColor
        Case vbBlack
            cmbFontColour(1).ListIndex = 0
        Case vbBlue
            cmbFontColour(1).ListIndex = 1
        Case vbRed
            cmbFontColour(1).ListIndex = 2
        Case vbGreen
            cmbFontColour(1).ListIndex = 3
        End Select
        
        If rtfdrilling.SelBold Then
            chkBIU(3).Value = CHECKED
        Else
            chkBIU(3).Value = False
        End If
        If rtfdrilling.SelItalic Then
            chkBIU(4).Value = CHECKED
        Else
            chkBIU(4).Value = False
        End If
        If rtfdrilling.SelUnderline Then
            chkBIU(5).Value = CHECKED
        Else
            chkBIU(5).Value = False
        End If

    End If
End Sub
Private Sub rtfGeoSummary_Click()
    If rtfGeoSummary.SelLength = 0 Then
        cmbFonts(0).Text = rtfGeoSummary.SelFontName
        cmbFontSize(0).Text = rtfGeoSummary.SelFontSize
        Select Case rtfGeoSummary.SelColor
        Case vbBlack
            cmbFontColour(0).ListIndex = 0
        Case vbBlue
            cmbFontColour(0).ListIndex = 1
        Case vbRed
            cmbFontColour(0).ListIndex = 2
        Case vbGreen
            cmbFontColour(0).ListIndex = 3
        End Select

        If rtfGeoSummary.SelBold Then
            chkBIU(0).Value = CHECKED
        Else
            chkBIU(0).Value = False
        End If
        If rtfGeoSummary.SelItalic Then
            chkBIU(1).Value = CHECKED
        Else
            chkBIU(1).Value = False
        End If
        If rtfGeoSummary.SelUnderline Then
            chkBIU(2).Value = CHECKED
        Else
            chkBIU(2).Value = False
        End If
    End If
End Sub
Private Function ValidateWellTab(PrevTab As Integer) As Boolean
On Error Resume Next
    Dim i As Integer
    Dim sError As String
    Dim sNAmes As Variant
    sNAmes = Array("Well", "Contract Operator", _
                    "Field", "Basin", _
                    "Permit/Licence Number", "State", _
                     "Country")
    ' Test for mandatory fields (0-5,7,8)
    ' Only fields 0, Date(0) and Date(1) are mandatory
    For i = 0 To 0
        If Not (IsValidMandatory(txtWell(i).Text)) Then
            sError = sNAmes(i) & VMANDATORY
            Call MoveToTextBox(txtWell(i))
            GoTo ValidationError
        End If
    Next i
    sNAmes = Array("Date/Time on Location", _
                   "Spud Date/Time", _
                   "Date/Time TD Reached", _
                   "Date/Time Finished")
    ' Test for valid dates (7-10)Dates 7 and 8 are mandatory
    ' Dates 9 and 10 can be empty (__/..) or valid dates.
    For i = 7 To 8
        If Not (IsDate(txtWell(i).Text)) Then
            sError = sNAmes(i - 7) & " Field must contain date & time" & Chr$(13) & _
                     "in (dd/mm/yyyy hh:mm:ss) format"
            Call MoveToTextBox(mtxtDate(i - 7))
            GoTo ValidationError
        End If
    Next i
    For i = 9 To 10
        If (txtWell(i).Text <> "__/__/____ __:__:__") Then
            If Not (IsDate(txtWell(i).Text)) Then
                sError = sNAmes(i - 7) & " Field must be empty, or contain" & Chr$(13) & _
                         " a date & time in (dd/mm/yyyy hh:mm:ss) format"
                Call MoveToTextBox(mtxtDate(i - 7))
                GoTo ValidationError
            End If
        Else
            txtWell(i).Text = ""
        End If
    Next i
    
    ValidateWellTab = False
    
Exit Function
    
ValidationError:
        ' A validation error has occurred
        tabwell.Tab = PrevTab
        MsgBox (VERRORMSG & sError)
        ValidateWellTab = True

End Function

Private Function ValidateGeoTab(PrevTab As Integer) As Boolean
On Error Resume Next
    Dim i As Integer
    Dim sError As String
    Dim sNAmes As Variant
    sNAmes = Array("Latitude", "Longitude", _
                    "Easting", "Northing", _
                    "Permanent Datum", "Location", _
                    "SeismicReference", "Permanent Datum Elevation", _
                    "Rig KB above Datum", "Rig KT above Datum", _
                    "GL Elevation", "Water Depth", "Drilling Contractor", "Rig Name")
    
    ' The validation is done a little differently in
    ' this function.  Each text box is part of a
    ' control array, so we can test each condition
    ' automatically.
   
    For i = 8 To 11
        If Not (IsValidDouble(txtGeo(i).Text)) Then
            sError = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGeo(i))
            GoTo ValidationError
        End If
    Next i
    
    ValidateGeoTab = False
    
Exit Function
    
ValidationError:
        ' A validation error has occurred
        tabwell.Tab = PrevTab
        
        MsgBox (VERRORMSG & sError)
        ValidateGeoTab = True

End Function

Private Function ValidateObjTab(PrevTab As Integer) As Boolean
On Error Resume Next
    Dim i As Integer
    Dim sError As String
    Dim sNAmes As Variant
    sNAmes = Array("Well Designation", "Primary Objectives", _
                    "Secondary Objectives", "Play Type", _
                    "Planned TD (MD)", "Planned TD (TVDSS)", _
                    "Plugback TD (MD)", "Post Drill TD (MD)", _
                    "Post Drill TD (TVDSS)", "Current Status")
    If Not (IsValidDouble(txtObj(6).Text)) Then
        sError = sNAmes(i) & VNOTDOUBLE
        Call MoveToTextBox(txtObj(6))
        GoTo ValidationError
    End If

    
    ValidateObjTab = False
    
Exit Function
    
ValidationError:
        ' A validation error has occurred
        tabwell.Tab = PrevTab
        MsgBox (VERRORMSG & sError)
        ValidateObjTab = True

End Function

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error Resume Next
    ' Block the user's cancel
    
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If
End Sub
Private Sub tlbdrill_ButtonClick(ByVal Button As ComctlLib.Button)
On Error Resume Next
    Select Case Button.Key
    Case "Open File"
        ' Declare a string variable to hold the file name.
        ' Then invoke the ShowOpen method to show
        ' the dialog box. Set the variable to the Filename
        ' property. Finally, load the RichTextBox control.
        Dim strOpen As String
        dlgCommon.ShowOpen
        strOpen = dlgCommon.FileName
        rtfdrilling.LoadFile strOpen, rtfRTF
    Case "Save File"
            dlgCommon.ShowSave
            rtfdrilling.SaveFile dlgCommon.FileName, rtfRTF
    Case "Copy"
            Clipboard.Clear
            Clipboard.SetText Screen.ActiveControl.SelText
    Case "Paste"
            Screen.ActiveControl.SelText = Clipboard.GetText()
    Case "Print"
            dlgCommon.Flags = cdlPDReturnDC + cdlPDNoPageNums
            If rtfdrilling.SelLength = 0 Then
                dlgCommon.Flags = dlgCommon.Flags + cdlPDAllPages
            Else
                dlgCommon.Flags = dlgCommon.Flags + cdlPDSelection
            End If
            dlgCommon.ShowPrinter
            Printer.Print ""
            rtfdrilling.SelPrint dlgCommon.hDC
    End Select
End Sub
Private Sub tlbGeoSummary_ButtonClick(ByVal Button As ComctlLib.Button)
On Error Resume Next
    Select Case Button.Key
    Case "Open File"
        ' Declare a string variable to hold the file name.
        ' Then invoke the ShowOpen method to show
        ' the dialog box. Set the variable to the Filename
        ' property. Finally, load the RichTextBox control.
        Dim strOpen As String
        dlgCommon.ShowOpen
        strOpen = dlgCommon.FileName
        rtfGeoSummary.LoadFile strOpen, rtfRTF
    Case "Save File"
            dlgCommon.ShowSave
            rtfGeoSummary.SaveFile dlgCommon.FileName, rtfRTF
    Case "Copy"
            Clipboard.Clear
            Clipboard.SetText Screen.ActiveControl.SelText
    Case "Paste"
            Screen.ActiveControl.SelText = Clipboard.GetText()
    Case "Print"
            dlgCommon.Flags = cdlPDReturnDC + cdlPDNoPageNums
            If rtfGeoSummary.SelLength = 0 Then
                dlgCommon.Flags = dlgCommon.Flags + cdlPDAllPages
            Else
                dlgCommon.Flags = dlgCommon.Flags + cdlPDSelection
            End If
            dlgCommon.ShowPrinter
            Printer.Print ""
            rtfGeoSummary.SelPrint dlgCommon.hDC
    End Select
End Sub
Private Sub txtAvgDailyCost_GotFocus()
    Call SelectText(txtAvgDailyCost)

End Sub
Private Sub txtCostCode_GotFocus()
    Call SelectText(txtCostCode)

End Sub
Private Sub txtCostCode_KeyPress(KeyAscii As Integer)
    ' Perform length truncation if necessary
    Call TruncateField(txtCostCode, 25)
End Sub
Private Sub txtGeo_GotFocus(Index As Integer)
    tabwell.Tab = 1
    Call SelectText(txtGeo(Index))

End Sub
Private Sub txtGeo_KeyPress(Index As Integer, KeyAscii As Integer)
    ' Perform length truncation if necessary
    ' Maximum field length in iLength
    'Dim iLength As Variant
    'iLength = Array(25, 25, 15, 15, 50, 50, 50, 25, 8, 12, 12, 12)
    'Call TruncateField(txtGeo(Index), iLength(Index) - 1)

End Sub
Private Sub txtObj_GotFocus(Index As Integer)
        On Error Resume Next
        Dim i As Integer
        i = Index
        tabwell.Tab = 2
        Call SelectText(txtObj(i))

End Sub
Private Sub txtObj_KeyPress(Index As Integer, KeyAscii As Integer)
    
    On Error Resume Next
    ' Perform length truncation if necessary
    ' Maximum field length in iLength
    'Dim iLength As Variant
    'iLength = Array(1, 75, 75, 50, 10, 12, 12, 10, 12, 50)
    'Call TruncateField(txtObj(Index), iLength(Index) - 1)

End Sub
Private Sub txtTotalDaysOnLocation_GotFocus()
    Call SelectText(txtTotalDaysOnLocation)

End Sub
Private Sub txtTotalWellCost_GotFocus()
    Call SelectText(txtTotalWellCost)

End Sub
Private Sub txtWell_GotFocus(Index As Integer)
    
    On Error Resume Next
    Dim i As Integer
    i = Index
    
' BUGFIX : stops VB appending numerous spaces
     '          to the end of the well field
    If Index = 0 Then
        txtWell(0).Text = Trim(txtWell(0).Text)
    End If
    tabwell.Tab = 0
    Call SelectText(txtWell(i))
    
End Sub
Private Sub txtWell_KeyPress(Index As Integer, KeyAscii As Integer)
    
On Error Resume Next
    ' Perform length truncation if necessary
    ' Maximum field length in iLength
    Dim iLength As Variant
    Dim iCursor As Integer
    
    iLength = Array(50, 50, 50, 50, 50, 50, 50, 12, 12, 12, 12)

    'Call TruncateField(txtWell(Index), iLength(Index) - 1)
    
    Select Case Index
        Case 0 To 4, 5, 6
            KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    End Select

End Sub
Private Sub ValidateGeoSumTab()
On Error Resume Next
If Not (Len(rtfGeoSummary.Text) > 0) Then
    rtfGeoSummary.Text = "<None>"
End If

End Sub
Private Sub ValidateDrillSumTab()
On Error Resume Next
    If Not (Len(rtfdrilling.Text) > 0) Then
        rtfdrilling.Text = "<None>"
    End If
End Sub

