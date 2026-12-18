VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmMorning 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Daily Geological Report."
   ClientHeight    =   9465
   ClientLeft      =   1830
   ClientTop       =   2250
   ClientWidth     =   10830
   ControlBox      =   0   'False
   HelpContextID   =   42
   Icon            =   "morning.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9465
   ScaleWidth      =   10830
   ShowInTaskbar   =   0   'False
   Begin MSComCtl2.MonthView mvCalDates 
      Height          =   2160
      Left            =   8460
      TabIndex        =   132
      Tag             =   "Click on a day to select report to edit or view."
      Top             =   6150
      Width           =   2325
      _ExtentX        =   4101
      _ExtentY        =   3810
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Microsoft Sans Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowToday       =   0   'False
      StartOfWeek     =   66519042
      TitleBackColor  =   -2147483646
      TitleForeColor  =   -2147483639
      CurrentDate     =   37385
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   300
      Left            =   4440
      TabIndex        =   144
      Top             =   8895
      Visible         =   0   'False
      Width           =   1005
   End
   Begin VB.CommandButton btnCurrent 
      Caption         =   "Current "
      Height          =   375
      Left            =   6840
      TabIndex        =   71
      Tag             =   "Return to the current report being edited"
      Top             =   8895
      Width           =   1335
   End
   Begin VB.CommandButton btnLast 
      Caption         =   "Last"
      Height          =   375
      Left            =   5040
      TabIndex        =   70
      Tag             =   "Click to move to the last report in the dataset."
      Top             =   8895
      Width           =   1335
   End
   Begin VB.CommandButton btnFirst 
      Caption         =   "First"
      Height          =   375
      Left            =   720
      TabIndex        =   67
      Tag             =   "Move to the first record in the dataset"
      Top             =   8895
      Width           =   1335
   End
   Begin VB.CommandButton btnPrevious 
      Caption         =   "Previous "
      Height          =   375
      Left            =   2160
      TabIndex        =   68
      Tag             =   "Move to the previous days report."
      Top             =   8895
      Width           =   1335
   End
   Begin VB.CommandButton btnNext 
      Caption         =   "Next "
      Height          =   375
      Left            =   3600
      TabIndex        =   69
      Tag             =   "Move to the next days report."
      Top             =   8895
      Width           =   1335
   End
   Begin VB.Frame Frame5 
      Caption         =   "Interval Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3180
      Left            =   8640
      TabIndex        =   106
      Top             =   120
      Width           =   1935
      Begin VB.CommandButton btnBiostratigraphy 
         Caption         =   "Biostratigraphy..."
         Height          =   375
         Left            =   150
         TabIndex        =   174
         Tag             =   "Click to add Calcimetry intervals to the morning report."
         Top             =   2670
         Width           =   1695
      End
      Begin VB.CommandButton btnLogging 
         Caption         =   "Logging..."
         Height          =   375
         Left            =   120
         TabIndex        =   64
         Top             =   2160
         Width           =   1695
      End
      Begin VB.CommandButton btnShows 
         Caption         =   "&Shows..."
         Height          =   375
         Left            =   120
         TabIndex        =   62
         Tag             =   "Click to add fluorescence intervals to the morning report."
         Top             =   1200
         Width           =   1695
      End
      Begin VB.CommandButton btnCalcimetry 
         Caption         =   "Ca&lcimetry..."
         Height          =   375
         Left            =   105
         TabIndex        =   63
         Tag             =   "Click to add Calcimetry intervals to the morning report."
         Top             =   1680
         Width           =   1695
      End
      Begin VB.CommandButton btnGas 
         Caption         =   "&Gas..."
         Height          =   375
         Left            =   120
         TabIndex        =   61
         Tag             =   "Click to add Gas intervals to the morning report."
         Top             =   720
         Width           =   1695
      End
      Begin VB.CommandButton btnIntervals 
         Caption         =   "&Intervals..."
         Height          =   375
         Left            =   120
         TabIndex        =   60
         Tag             =   "Click to add lithology intervals to the morning report."
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Print Preview"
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
      Left            =   8655
      TabIndex        =   104
      Top             =   3435
      Width           =   1935
      Begin VB.CommandButton btnPreviewSummary 
         Caption         =   "&Daily Report"
         Height          =   375
         Left            =   120
         TabIndex        =   65
         Tag             =   "Click to print preview the active report."
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton btnPreview 
         Caption         =   "Daily Geological Report"
         Height          =   495
         Left            =   120
         TabIndex        =   75
         Tag             =   "Click to print preview the active report."
         Top             =   1560
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton btnPreviewTops 
         Caption         =   "&Fm. Tops Report"
         Height          =   375
         Left            =   120
         TabIndex        =   66
         Tag             =   "Click to print preview the formations tops report.  Use the well edit command to enter or edit formation tops."
         Top             =   720
         Visible         =   0   'False
         Width           =   1695
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   8760
      TabIndex        =   72
      Tag             =   "Press the Cancel button to cancel all data entry. All associated data will be deleted as well as the current report."
      Top             =   8460
      Width           =   1695
   End
   Begin VB.CommandButton btnPrintX 
      Caption         =   "Print..."
      Enabled         =   0   'False
      Height          =   495
      Left            =   360
      TabIndex        =   77
      Tag             =   "Click to print directly to the default printer without a print preview."
      Top             =   8775
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Cl&ose"
      Height          =   375
      Left            =   8760
      TabIndex        =   73
      Tag             =   "Clicking Close validates and updates the current report and closes the form."
      Top             =   8895
      Width           =   1695
   End
   Begin TabDlg.SSTab tabMorning 
      Height          =   8280
      Left            =   120
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   195
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   14605
      _Version        =   393216
      TabHeight       =   529
      TabCaption(0)   =   "Header "
      TabPicture(0)   =   "morning.frx":000C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "frmMorningReportInformation"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Mud Data"
      TabPicture(1)   =   "morning.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).Control(1)=   "tabMud"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Section Data"
      TabPicture(2)   =   "morning.frx":0044
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "chkSection(11)"
      Tab(2).Control(1)=   "chkSection(10)"
      Tab(2).Control(2)=   "chkGas"
      Tab(2).Control(3)=   "chkSection(4)"
      Tab(2).Control(4)=   "chkSection(8)"
      Tab(2).Control(5)=   "chkSection(5)"
      Tab(2).Control(6)=   "chkSection(6)"
      Tab(2).Control(7)=   "chkSection(9)"
      Tab(2).Control(8)=   "chkSection(7)"
      Tab(2).Control(9)=   "chkSection(3)"
      Tab(2).Control(10)=   "chkLithology"
      Tab(2).Control(11)=   "chkRiserless"
      Tab(2).Control(12)=   "Frame11"
      Tab(2).Control(13)=   "Frame6"
      Tab(2).ControlCount=   14
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Survey"
         Height          =   375
         Index           =   11
         Left            =   -69435
         TabIndex        =   149
         Top             =   6555
         Width           =   2175
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Formation Tops"
         Height          =   375
         Index           =   10
         Left            =   -71715
         TabIndex        =   148
         Top             =   6555
         Width           =   2175
      End
      Begin VB.CheckBox chkGas 
         Caption         =   "Hide Gas Section"
         Height          =   375
         Left            =   -74355
         TabIndex        =   143
         Top             =   6555
         Width           =   2535
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Calcimetry Section"
         Height          =   375
         Index           =   4
         Left            =   -69435
         TabIndex        =   142
         Top             =   6195
         Width           =   2295
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Fm Pressure Section"
         Height          =   375
         Index           =   8
         Left            =   -71715
         TabIndex        =   141
         Top             =   6195
         Width           =   2175
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Sampling Section"
         Height          =   375
         Index           =   5
         Left            =   -74355
         TabIndex        =   140
         Top             =   6195
         Width           =   2535
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide MWD Section"
         Height          =   375
         Index           =   6
         Left            =   -69435
         TabIndex        =   139
         Top             =   5835
         Width           =   2175
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Wireline Section"
         Height          =   375
         Index           =   9
         Left            =   -71715
         TabIndex        =   138
         Top             =   5835
         Width           =   2175
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Mudlogging Section"
         Height          =   375
         Index           =   7
         Left            =   -74355
         TabIndex        =   137
         Top             =   5835
         Width           =   2295
      End
      Begin VB.CheckBox chkSection 
         Caption         =   "Hide Remarks Section"
         Height          =   375
         Index           =   3
         Left            =   -69435
         TabIndex        =   136
         Top             =   5475
         Width           =   2055
      End
      Begin VB.CheckBox chkLithology 
         Caption         =   "Hide Lithology Section"
         Height          =   375
         Left            =   -71715
         TabIndex        =   135
         Top             =   5475
         Width           =   2175
      End
      Begin VB.CheckBox chkRiserless 
         Caption         =   "Hide Fluorescence Section"
         Height          =   375
         Left            =   -74355
         TabIndex        =   134
         Top             =   5475
         Width           =   2415
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data Entry Information"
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
         Left            =   -74655
         TabIndex        =   124
         Top             =   7065
         Width           =   7575
         Begin VB.TextBox txtInfo 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            BorderStyle     =   0  'None
            Height          =   615
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            TabIndex        =   125
            TabStop         =   0   'False
            Text            =   "morning.frx":0060
            Top             =   240
            Width           =   7215
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Section Summaries"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4770
         Left            =   -74625
         TabIndex        =   108
         Top             =   600
         Width           =   7575
         Begin TabDlg.SSTab tabSections 
            Height          =   4305
            Left            =   135
            TabIndex        =   76
            Tag             =   "Enter all relevent data pertaining to the current MWD tool, in particular the sensor distances from the bit."
            Top             =   360
            Width           =   7335
            _ExtentX        =   12938
            _ExtentY        =   7594
            _Version        =   393216
            Tabs            =   11
            Tab             =   10
            TabsPerRow      =   5
            TabHeight       =   529
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TabCaption(0)   =   "Current Ops"
            TabPicture(0)   =   "morning.frx":015E
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "txtSection(0)"
            Tab(0).ControlCount=   1
            TabCaption(1)   =   "24 Hr Summary"
            TabPicture(1)   =   "morning.frx":017A
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "txtSection(1)"
            Tab(1).ControlCount=   1
            TabCaption(2)   =   "24 Hr Plan"
            TabPicture(2)   =   "morning.frx":0196
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "txtSection(2)"
            Tab(2).ControlCount=   1
            TabCaption(3)   =   "Remarks"
            TabPicture(3)   =   "morning.frx":01B2
            Tab(3).ControlEnabled=   0   'False
            Tab(3).Control(0)=   "txtSection(3)"
            Tab(3).ControlCount=   1
            TabCaption(4)   =   "Calcimetry"
            TabPicture(4)   =   "morning.frx":01CE
            Tab(4).ControlEnabled=   0   'False
            Tab(4).Control(0)=   "txtSection(4)"
            Tab(4).ControlCount=   1
            TabCaption(5)   =   "Sampling"
            TabPicture(5)   =   "morning.frx":01EA
            Tab(5).ControlEnabled=   0   'False
            Tab(5).Control(0)=   "txtSection(5)"
            Tab(5).ControlCount=   1
            TabCaption(6)   =   "MWD Data"
            TabPicture(6)   =   "morning.frx":0206
            Tab(6).ControlEnabled=   0   'False
            Tab(6).Control(0)=   "txtSection(6)"
            Tab(6).ControlCount=   1
            TabCaption(7)   =   "Mudlogging"
            TabPicture(7)   =   "morning.frx":0222
            Tab(7).ControlEnabled=   0   'False
            Tab(7).Control(0)=   "txtSection(7)"
            Tab(7).ControlCount=   1
            TabCaption(8)   =   "Fm Pressure"
            TabPicture(8)   =   "morning.frx":023E
            Tab(8).ControlEnabled=   0   'False
            Tab(8).Control(0)=   "txtSection(8)"
            Tab(8).ControlCount=   1
            TabCaption(9)   =   "Wireline"
            TabPicture(9)   =   "morning.frx":025A
            Tab(9).ControlEnabled=   0   'False
            Tab(9).Control(0)=   "txtSection(9)"
            Tab(9).ControlCount=   1
            TabCaption(10)  =   "Biostratigraphy"
            TabPicture(10)  =   "morning.frx":0276
            Tab(10).ControlEnabled=   -1  'True
            Tab(10).Control(0)=   "txtSection(10)"
            Tab(10).Control(0).Enabled=   0   'False
            Tab(10).ControlCount=   1
            Begin VB.TextBox txtSection 
               DataField       =   "Calcimetry"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   10
               Left            =   150
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   173
               Tag             =   "Enter any comments relating to the calcimetry data."
               Top             =   1125
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Wireline Data"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   9
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   59
               Tag             =   "Enter all wireline comments in section. ie runs completed, times , BHT temperatures etc."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Formation Pressure"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   8
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   58
               Tag             =   "Enter any comments relating to overpressure detected in the well."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Mudlogging"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   7
               Left            =   -74745
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   57
               Tag             =   "Add comments about the mudlogging equipment or personnel."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "MWD Data"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   6
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   56
               Tag             =   "Enter remarks pertaining to MWD tool configurations and / or tool problems."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Sample Data"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   5
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   55
               Tag             =   "Enter any comments regarding the sampling, ie Good Quality, abundant LCM etc."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Current Operation"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   0
               Left            =   -74745
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   50
               Tag             =   "Enter the operations at 6 am or a summary of operations from midnight to 6am."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "24 Hour Summary"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   1
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   51
               Tag             =   "Enter a brief summary of operations covering the previous 24hr period to midnight."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "24 Hour Plan"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   2
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   52
               Tag             =   "Enter a summary of anticipated operations in the next 24 hours."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Remarks"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   3
               Left            =   -74760
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   53
               Tag             =   "Enter any additional remarks not related to the other sections."
               Top             =   1140
               Width           =   6735
            End
            Begin VB.TextBox txtSection 
               DataField       =   "Calcimetry"
               DataSource      =   "dsMorning"
               Height          =   3000
               Index           =   4
               Left            =   -74835
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   54
               Tag             =   "Enter any comments relating to the calcimetry data."
               Top             =   1095
               Width           =   6735
            End
         End
      End
      Begin VB.Frame Frame1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2445
         Left            =   -74745
         TabIndex        =   87
         Top             =   585
         Width           =   7815
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Fluid Loss"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   8
            Left            =   1860
            TabIndex        =   23
            Tag             =   "Enter LCM."
            Top             =   1760
            Width           =   1215
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Fluid Loss"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   5
            Left            =   6290
            TabIndex        =   24
            Tag             =   "Enter Fluid Loss HPHT."
            Top             =   360
            Width           =   1215
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Fluid Loss"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   7
            Left            =   6290
            TabIndex        =   25
            Tag             =   "Enter Fluid Loss - HPHT if available."
            Top             =   710
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            DataField       =   "HGS pc or ppb"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   3
            Left            =   1860
            TabIndex        =   22
            Tag             =   "Enter the amount of High Gravity Solids (Usually Barite) present in the mud."
            Top             =   1410
            Width           =   1215
         End
         Begin VB.CheckBox chkHTHP 
            Caption         =   "hthp"
            Height          =   225
            Left            =   7080
            TabIndex        =   146
            Top             =   390
            Visible         =   0   'False
            Width           =   645
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Mud Type"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   0
            Left            =   1860
            MaxLength       =   50
            TabIndex        =   19
            Tag             =   "Mud type currently in the hole. "
            Top             =   360
            Width           =   2145
         End
         Begin VB.TextBox txtType 
            DataField       =   "Type"
            DataSource      =   "dsMorning"
            Enabled         =   0   'False
            Height          =   285
            Left            =   6810
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   540
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Solids pc"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   6
            Left            =   1860
            TabIndex        =   21
            Tag             =   "Enter total corrected solids in percent."
            Top             =   1060
            Width           =   1215
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "YP"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   4
            Left            =   6290
            TabIndex        =   28
            Tag             =   "Enter Yield Point"
            Top             =   1760
            Width           =   1215
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "PV"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   3
            Left            =   6290
            TabIndex        =   27
            Tag             =   "Enter Plastic Viscosity"
            Top             =   1410
            Width           =   1215
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Viscosity"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   2
            Left            =   6290
            TabIndex        =   26
            Tag             =   "Enter Funnel Viscosity"
            Top             =   1060
            Width           =   1215
         End
         Begin VB.TextBox txtMudCommon 
            DataField       =   "Mud Weight"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   1
            Left            =   1860
            TabIndex        =   20
            Tag             =   "Enter current mud weight using indicated unit type."
            Top             =   710
            Width           =   1215
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "LCM (x)"
            Height          =   255
            Index           =   8
            Left            =   30
            TabIndex        =   171
            Top             =   1815
            Width           =   1800
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Fluid Loss API (x)"
            Height          =   255
            Index           =   7
            Left            =   4155
            TabIndex        =   164
            Top             =   780
            Width           =   2100
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "High Gravity Solids (x)"
            Height          =   255
            Index           =   3
            Left            =   30
            TabIndex        =   159
            Top             =   1470
            Width           =   1800
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Name / Type"
            Height          =   255
            Index           =   0
            Left            =   30
            TabIndex        =   107
            Top             =   420
            Width           =   1800
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Corrected Solids (x)"
            Height          =   255
            Index           =   6
            Left            =   30
            TabIndex        =   92
            Top             =   1120
            Width           =   1800
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Yield Point (x)"
            Height          =   255
            Index           =   4
            Left            =   4155
            TabIndex        =   91
            Top             =   1815
            Width           =   2100
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Plastic Viscosity (x)"
            Height          =   255
            Index           =   3
            Left            =   4155
            TabIndex        =   103
            Top             =   1470
            Width           =   2100
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Fluid Loss HPHT (x)"
            Height          =   255
            Index           =   5
            Left            =   4155
            TabIndex        =   90
            Top             =   420
            Width           =   2100
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Funnel Viscosity (x)"
            Height          =   255
            Index           =   2
            Left            =   4155
            TabIndex        =   89
            Top             =   1120
            Width           =   2100
         End
         Begin VB.Label lblMud 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Weight (x)"
            Height          =   255
            Index           =   1
            Left            =   30
            TabIndex        =   88
            Top             =   780
            Width           =   1800
         End
      End
      Begin VB.Frame frmMorningReportInformation 
         Caption         =   "Morning Report Information"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6210
         Left            =   120
         TabIndex        =   85
         Top             =   1590
         Width           =   8055
         Begin VB.Frame Frame2 
            Caption         =   "TDC Data"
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
            TabIndex        =   178
            Top             =   4740
            Width           =   3555
            Begin VB.CheckBox chkActual6AM 
               Alignment       =   1  'Right Justify
               Caption         =   "Include Actual 6AM Data"
               Height          =   375
               Left            =   225
               TabIndex        =   180
               Top             =   720
               Width           =   2415
            End
            Begin VB.CheckBox chkActualMidnite 
               Alignment       =   1  'Right Justify
               Caption         =   "Include Actual Midnite Data "
               Height          =   375
               Left            =   225
               TabIndex        =   179
               Top             =   345
               Width           =   2415
            End
         End
         Begin VB.Frame Frame10 
            Caption         =   "General  / Cost Data"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1755
            Left            =   3780
            TabIndex        =   121
            Top             =   4230
            Width           =   4155
            Begin VB.TextBox txtDailyTotalCost 
               DataField       =   "Daily Cost"
               DataSource      =   "dsMorning"
               Height          =   315
               Left            =   150
               TabIndex        =   175
               Top             =   630
               Visible         =   0   'False
               Width           =   315
            End
            Begin MSMask.MaskEdBox mxtxDailyCost 
               Height          =   315
               Left            =   2340
               TabIndex        =   16
               Tag             =   "Enter the wells daily cost. (Numeric field)."
               Top             =   225
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               _Version        =   393216
               BackColor       =   -2147483633
               AllowPrompt     =   -1  'True
               AutoTab         =   -1  'True
               Format          =   "$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "Bit Size"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   9
               Left            =   2370
               TabIndex        =   17
               Tag             =   "Enter the current hole size or bit size. (Numeric field)."
               Top             =   1005
               Width           =   1710
            End
            Begin VB.TextBox txtDailyCost 
               DataField       =   "Daily Cost"
               DataSource      =   "dsMorning"
               Height          =   315
               Left            =   120
               TabIndex        =   18
               Top             =   240
               Visible         =   0   'False
               Width           =   315
            End
            Begin MSMask.MaskEdBox mxtxDailyTotalCost 
               DataField       =   "Daily_Total_Cost"
               DataSource      =   "dsMorning"
               Height          =   315
               Left            =   2355
               TabIndex        =   176
               Tag             =   "Enter the wells daily cost. (Numeric field)."
               Top             =   615
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               _Version        =   393216
               AllowPrompt     =   -1  'True
               AutoTab         =   -1  'True
               PromptChar      =   "_"
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Cumulative Well Cost"
               Height          =   255
               Index           =   10
               Left            =   375
               TabIndex        =   177
               Top             =   675
               Width           =   1785
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Bit Size (x)"
               Height          =   255
               Index           =   9
               Left            =   1050
               TabIndex        =   123
               Top             =   1065
               Width           =   1095
            End
            Begin VB.Label lblDailyCost 
               Alignment       =   1  'Right Justify
               Caption         =   "Daily Cost"
               Height          =   255
               Left            =   1050
               TabIndex        =   122
               Top             =   270
               Width           =   1095
            End
         End
         Begin VB.Frame Frame12 
            Caption         =   "Last Survey"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1455
            Left            =   3780
            TabIndex        =   128
            Top             =   2700
            Width           =   4155
            Begin VB.TextBox txtAzimuth 
               DataField       =   "LastSurveyAzimuth"
               DataSource      =   "dsMorning"
               Height          =   315
               Left            =   2370
               TabIndex        =   15
               Tag             =   "Azimuth for the last survey done at midnight. ( Numeric field)."
               Top             =   990
               Width           =   1215
            End
            Begin VB.TextBox txtInclination 
               DataField       =   "LastSurveyIncLination"
               DataSource      =   "dsMorning"
               Height          =   315
               Left            =   2370
               TabIndex        =   14
               Tag             =   "Inclination for the last survey done prior to midnight. (Numeric Field)."
               Top             =   600
               Width           =   1215
            End
            Begin VB.TextBox txtLastSurveyDepth 
               DataField       =   "LastSurveyDepth"
               DataSource      =   "dsMorning"
               Height          =   315
               Left            =   2370
               TabIndex        =   13
               Tag             =   "Last survey depth at midnight."
               Top             =   210
               Width           =   1215
            End
            Begin MSComctlLib.Toolbar tbrSurvey 
               Height          =   390
               Left            =   3660
               TabIndex        =   147
               Top             =   180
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
                     Object.ToolTipText     =   "Refresh From Last Survey Point"
                  EndProperty
               EndProperty
            End
            Begin VB.Label lblAzimuth 
               Alignment       =   1  'Right Justify
               Caption         =   "Azimuth"
               Height          =   255
               Left            =   510
               TabIndex        =   145
               Top             =   1050
               Width           =   1455
            End
            Begin VB.Label lblInclination 
               Alignment       =   1  'Right Justify
               Caption         =   "Inclination"
               Height          =   255
               Left            =   510
               TabIndex        =   130
               Top             =   660
               Width           =   1455
            End
            Begin VB.Label lblSurveyDepth 
               Alignment       =   1  'Right Justify
               Caption         =   "Survey Depth (x)"
               Height          =   255
               Left            =   660
               TabIndex        =   129
               Top             =   300
               Width           =   1635
            End
         End
         Begin VB.Frame Frame9 
            Caption         =   "Pressure Data"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1995
            Left            =   120
            TabIndex        =   116
            Top             =   2700
            Width           =   3555
            Begin VB.TextBox txtMorning 
               DataField       =   "ECD Shoe"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   6
               Left            =   2250
               TabIndex        =   11
               Tag             =   "Enter calculated ECD at the last casing shoe depth. (Field is numeric.)"
               Top             =   1020
               Width           =   1215
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "ECD TD"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   5
               Left            =   2250
               TabIndex        =   10
               Tag             =   "Enter calculated ECD at TD. (Numeric field)."
               Top             =   630
               Width           =   1215
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "Dxc"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   4
               Left            =   1140
               MaxLength       =   25
               TabIndex        =   12
               Tag             =   "If Fm. pressure is normal type ""Normal"".  If Not Available or Applicable Type ""N/A"". (text field)."
               Top             =   1410
               Width           =   2355
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "Pore Pressure"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   3
               Left            =   2250
               TabIndex        =   9
               Tag             =   "Estimated pore pressure.  Discuss in Fm Pressure Section if greater than 1.03 SG. (Numeric Field)"
               Top             =   240
               Width           =   1215
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ECD @ Shoe (x)"
               Height          =   255
               Index           =   6
               Left            =   450
               TabIndex        =   120
               Top             =   1080
               Width           =   1695
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "ECD  @ TD (x)"
               Height          =   255
               Index           =   5
               Left            =   360
               TabIndex        =   119
               Top             =   690
               Width           =   1755
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Dxc Trend"
               Height          =   255
               Index           =   4
               Left            =   120
               TabIndex        =   118
               Top             =   1470
               Width           =   795
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Pore Pressure (x)"
               Height          =   255
               Index           =   3
               Left            =   420
               TabIndex        =   117
               Top             =   300
               Width           =   1695
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Depths"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2385
            Left            =   120
            TabIndex        =   109
            Top             =   210
            Width           =   7815
            Begin VB.TextBox txtMorning 
               DataField       =   "Midnight TVDRT"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   7
               Left            =   4755
               TabIndex        =   3
               Tag             =   "Enter midnight TVD depth. Enter to one decimal only."
               Top             =   570
               Width           =   1215
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "Current TVD"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   8
               Left            =   4755
               TabIndex        =   7
               Tag             =   "6 am TVD RT depth."
               Top             =   1350
               Width           =   1215
            End
            Begin VB.TextBox txtPreviousTVDDepth 
               Height          =   315
               Left            =   4755
               TabIndex        =   5
               Tag             =   "Autopopulated field from previous midnight TVD Depth. Is editable."
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtCTVD6AMDepth 
               BackColor       =   &H8000000F&
               Height          =   345
               Left            =   6510
               Locked          =   -1  'True
               TabIndex        =   152
               TabStop         =   0   'False
               Tag             =   "Calculated 6 AM TVD from permanent datum."
               Top             =   1350
               Width           =   1215
            End
            Begin VB.TextBox txtCTVDPrevDepth 
               BackColor       =   &H8000000F&
               Height          =   345
               Left            =   6510
               Locked          =   -1  'True
               TabIndex        =   151
               TabStop         =   0   'False
               Tag             =   "Calculated previous TVD from permanent datum."
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtCTVDMidnightDepth 
               BackColor       =   &H8000000F&
               Height          =   345
               Left            =   6510
               Locked          =   -1  'True
               TabIndex        =   150
               TabStop         =   0   'False
               Tag             =   "Calculated midnight TVD from permanent datum."
               Top             =   570
               Width           =   1215
            End
            Begin VB.TextBox txtPreviousDepth 
               Height          =   315
               Left            =   3465
               TabIndex        =   4
               Tag             =   "Previous midnight depth. Auto populated but is editable.  Will default to '0' on first record."
               Top             =   945
               Width           =   1215
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "Lag Depth"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   2
               Left            =   3465
               TabIndex        =   8
               Tag             =   "Last sample caught prior to midnight depth.  Ensure the last gas and lithology intervals agree with this depth."
               Top             =   1740
               Width           =   1215
            End
            Begin VB.TextBox txtMorning 
               DataField       =   "6am Depth"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   1
               Left            =   3450
               TabIndex        =   6
               Tag             =   "6 AM depth for the day of reporting."
               Top             =   1350
               Width           =   1215
            End
            Begin VB.TextBox txtMorning 
               BackColor       =   &H00FFFFFF&
               DataField       =   "Midnight Depth"
               DataSource      =   "dsMorning"
               Height          =   315
               Index           =   0
               Left            =   3465
               TabIndex        =   2
               Tag             =   "Enter midnight depth. (Numeric field)"
               Top             =   570
               Width           =   1215
            End
            Begin MSComctlLib.Toolbar tbrInterpolateMidnight 
               Height          =   390
               Left            =   6045
               TabIndex        =   156
               Top             =   540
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
            Begin MSComctlLib.Toolbar tbrInterpolatePrevious 
               Height          =   390
               Left            =   6045
               TabIndex        =   157
               Top             =   930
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
            Begin MSComctlLib.Toolbar tbrInterpolateSixAM 
               Height          =   390
               Left            =   6045
               TabIndex        =   158
               Top             =   1320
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
            Begin VB.Label lbl6AMDepthDate 
               Alignment       =   1  'Right Justify
               Caption         =   "Label3"
               Height          =   255
               Left            =   675
               TabIndex        =   162
               Top             =   1410
               Width           =   1560
            End
            Begin VB.Label lblPreviousDepthDate 
               Alignment       =   1  'Right Justify
               Caption         =   "Label3"
               Height          =   255
               Left            =   30
               TabIndex        =   161
               Top             =   1020
               Width           =   1275
            End
            Begin VB.Label lblMidnightDepthDate 
               Alignment       =   1  'Right Justify
               Caption         =   "Label3"
               Height          =   255
               Left            =   675
               TabIndex        =   160
               Top             =   630
               Width           =   1275
            End
            Begin VB.Label lblPermanentDatum 
               Alignment       =   2  'Center
               Caption         =   "Custom TVD"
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
               Left            =   6510
               TabIndex        =   155
               Top             =   300
               Width           =   1215
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               Caption         =   "TVDRT"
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
               Left            =   4755
               TabIndex        =   154
               Top             =   300
               Width           =   1215
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   "MDRT"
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
               Left            =   3465
               TabIndex        =   153
               Top             =   300
               Width           =   1215
            End
            Begin VB.Label lblPreviousDepth 
               Alignment       =   1  'Right Justify
               Caption         =   "Previous Depth (x)"
               Height          =   255
               Left            =   1275
               TabIndex        =   126
               Top             =   1020
               Width           =   2085
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Lag Depth (x)"
               Height          =   255
               Index           =   2
               Left            =   1605
               TabIndex        =   112
               Top             =   1800
               Width           =   1755
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "6am Depth (x)"
               Height          =   255
               Index           =   1
               Left            =   1605
               TabIndex        =   111
               Top             =   1410
               Width           =   1755
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Midnight Depth (x)"
               Height          =   255
               Index           =   0
               Left            =   1665
               TabIndex        =   110
               Top             =   630
               Width           =   1695
            End
         End
         Begin VB.Frame Frame8 
            Caption         =   "True Vertical Depths RT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1695
            Left            =   3570
            TabIndex        =   113
            Top             =   330
            Width           =   4155
            Begin VB.Label lblPreviousDepthTVD 
               Alignment       =   1  'Right Justify
               Caption         =   "Previous Depth (x)"
               Height          =   255
               Left            =   120
               TabIndex        =   127
               Top             =   780
               Width           =   2145
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "6am Depth (x)"
               Height          =   255
               Index           =   8
               Left            =   360
               TabIndex        =   115
               Top             =   1260
               Width           =   1905
            End
            Begin VB.Label lblMorning 
               Alignment       =   1  'Right Justify
               Caption         =   "Midnight Depth (x)"
               Height          =   315
               Index           =   7
               Left            =   360
               TabIndex        =   114
               Top             =   300
               Width           =   1905
            End
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Date Information (not editable)"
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
         TabIndex        =   81
         Top             =   330
         Width           =   8055
         Begin VB.TextBox txtReportNo 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Report Number"
            DataSource      =   "dsMorning"
            Height          =   315
            Left            =   6180
            TabIndex        =   1
            Tag             =   "Automatically incremented from previous report.  Generates an error if duplicated. Is editable."
            Top             =   360
            Width           =   1215
         End
         Begin VB.TextBox txtDayLocation 
            BackColor       =   &H8000000F&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2310
            Locked          =   -1  'True
            TabIndex        =   79
            TabStop         =   0   'False
            Tag             =   "Total number of days  rig has been on location."
            Top             =   750
            Width           =   1215
         End
         Begin VB.TextBox txtDaySpud 
            BackColor       =   &H8000000F&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6180
            Locked          =   -1  'True
            TabIndex        =   80
            TabStop         =   0   'False
            Tag             =   "Total number of days since well was spudded. Not editable."
            Top             =   750
            Width           =   1215
         End
         Begin VB.TextBox txtDate 
            BackColor       =   &H8000000F&
            DataField       =   "Date"
            DataSource      =   "dsMorning"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2310
            Locked          =   -1  'True
            TabIndex        =   78
            TabStop         =   0   'False
            Tag             =   "Report date covering previous 24 hour period"
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label lblReportNo 
            Alignment       =   1  'Right Justify
            Caption         =   "Report Number"
            Height          =   315
            Left            =   4860
            TabIndex        =   105
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label lblDaysOnLocation 
            Alignment       =   1  'Right Justify
            Caption         =   "Days on Location"
            Height          =   375
            Left            =   870
            TabIndex        =   84
            Top             =   795
            Width           =   1335
         End
         Begin VB.Label lblDaysFromSpud 
            Alignment       =   1  'Right Justify
            Caption         =   "Days from Spud"
            Height          =   255
            Left            =   4860
            TabIndex        =   83
            Top             =   750
            Width           =   1215
         End
         Begin VB.Label lblReportDate 
            Alignment       =   1  'Right Justify
            Caption         =   "Report Date"
            Height          =   375
            Left            =   660
            TabIndex        =   82
            Top             =   420
            Width           =   1515
         End
      End
      Begin TabDlg.SSTab tabMud 
         Height          =   2940
         Left            =   -74730
         TabIndex        =   86
         TabStop         =   0   'False
         Top             =   3150
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   5186
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   529
         TabCaption(0)   =   "Water-Based Mud"
         TabPicture(0)   =   "morning.frx":0292
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "lblWater(0)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblWater(1)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblWater(2)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblWater(4)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblWater(5)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "lblWater(6)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "lblWater(7)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "lblWater(8)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "lblOil(5)"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "txtWater(0)"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "txtWater(1)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "txtWater(2)"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtWater(4)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "txtWater(5)"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "txtWater(6)"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "txtWater(7)"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "txtWater(8)"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "txtWater(9)"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "txtWater(10)"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "txtWater(11)"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "txtCaCl2"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).ControlCount=   21
         TabCaption(1)   =   "Change to Oil-based Mud"
         TabPicture(1)   =   "morning.frx":02AE
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "txtOil(7)"
         Tab(1).Control(1)=   "txtOil(6)"
         Tab(1).Control(2)=   "txtOil(8)"
         Tab(1).Control(3)=   "txtOil(4)"
         Tab(1).Control(4)=   "txtOil(3)"
         Tab(1).Control(5)=   "txtOil(2)"
         Tab(1).Control(6)=   "txtOil(1)"
         Tab(1).Control(7)=   "txtOil(0)"
         Tab(1).Control(8)=   "lblOil(8)"
         Tab(1).Control(9)=   "lblOil(7)"
         Tab(1).Control(10)=   "lblOil(6)"
         Tab(1).Control(11)=   "lblOil(4)"
         Tab(1).Control(12)=   "lblOil(3)"
         Tab(1).Control(13)=   "lblOil(2)"
         Tab(1).Control(14)=   "lblOil(1)"
         Tab(1).Control(15)=   "lblOil(0)"
         Tab(1).ControlCount=   16
         Begin VB.TextBox txtCaCl2 
            DataField       =   "WP CaCl2"
            DataSource      =   "dsMorning"
            Height          =   315
            Left            =   1860
            MaxLength       =   5
            TabIndex        =   35
            Tag             =   "Enter the Calcium Chlorides in pounds per barrel present in the mud."
            Top             =   2340
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   11
            Left            =   6290
            MaxLength       =   10
            TabIndex        =   41
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   1315
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   10
            Left            =   5055
            MaxLength       =   10
            TabIndex        =   40
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   1315
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   9
            Left            =   6290
            MaxLength       =   10
            TabIndex        =   39
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   965
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   8
            Left            =   5040
            MaxLength       =   10
            TabIndex        =   38
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   965
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   7
            Left            =   6290
            MaxLength       =   10
            TabIndex        =   37
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   615
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   6
            Left            =   5040
            MaxLength       =   10
            TabIndex        =   36
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   615
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Hot Mud Weight"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   7
            Left            =   -69390
            MaxLength       =   7
            TabIndex        =   48
            Tag             =   "Enter the Hot mud weight of the oil base mud."
            Top             =   1330
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Hot Mud Weight"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   6
            Left            =   -69390
            MaxLength       =   7
            TabIndex        =   47
            Tag             =   "Enter the Hot mud weight of the oil base mud."
            Top             =   980
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Hot Mud Weight"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   8
            Left            =   -69390
            MaxLength       =   7
            TabIndex        =   49
            Tag             =   "Enter the Hot mud weight of the oil base mud."
            Top             =   1680
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Hot Mud Weight"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   4
            Left            =   -69390
            MaxLength       =   7
            TabIndex        =   46
            Tag             =   "Enter the Hot mud weight of the oil base mud."
            Top             =   630
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "WP CaCl2"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   3
            Left            =   -72960
            MaxLength       =   8
            TabIndex        =   45
            Tag             =   "Enter the Calcium Chlorides in pounds per barrel present in the mud"
            Top             =   1695
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Water Phase Sal"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   2
            Left            =   -72960
            MaxLength       =   8
            TabIndex        =   43
            Tag             =   "Enter the Water Phase Salinity of the oil base mud."
            Top             =   980
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Ester Water Ratio"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   1
            Left            =   -72960
            MaxLength       =   25
            TabIndex        =   44
            Tag             =   "Enter the Ester to water ratio of the oil base mud."
            Top             =   1350
            Width           =   1215
         End
         Begin VB.TextBox txtOil 
            DataField       =   "Electrical Stability"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   0
            Left            =   -72960
            MaxLength       =   7
            TabIndex        =   42
            Tag             =   "Enter the Electrical stability in millivolts of the Oil Based Mud."
            Top             =   615
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            DataField       =   "Water pc"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   5
            Left            =   1860
            MaxLength       =   5
            TabIndex        =   34
            Tag             =   "Enter the water percentage in the mud (from retorts)."
            Top             =   2015
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            DataField       =   "Oil pc"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   4
            Left            =   1860
            MaxLength       =   10
            TabIndex        =   33
            Tag             =   "Enter the percentage of Oil present in the mud (from retorts)"
            Top             =   1665
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            DataField       =   "KCL pc"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   2
            Left            =   1860
            MaxLength       =   5
            TabIndex        =   32
            Tag             =   "Enter the percent of Potassium Chloride present in the mud."
            Top             =   1315
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Chlorides"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   1
            Left            =   1860
            MaxLength       =   10
            TabIndex        =   31
            Tag             =   "Enter total chlorides in mg/l"
            Top             =   945
            Width           =   1215
         End
         Begin VB.TextBox txtWater 
            DataField       =   "pH"
            DataSource      =   "dsMorning"
            Height          =   315
            Index           =   0
            Left            =   1860
            MaxLength       =   5
            TabIndex        =   30
            Tag             =   "Enter Mud pH"
            Top             =   615
            Width           =   1215
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "CaCl2 (x)"
            Height          =   255
            Index           =   5
            Left            =   465
            TabIndex        =   172
            Top             =   2370
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "Rmc (x)"
            Height          =   255
            Index           =   8
            Left            =   3675
            TabIndex        =   170
            Top             =   1360
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "Rm (x)"
            Height          =   255
            Index           =   7
            Left            =   3675
            TabIndex        =   169
            Top             =   1010
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "Rmf (x)"
            Height          =   255
            Index           =   6
            Left            =   3675
            TabIndex        =   168
            Top             =   660
            Width           =   1305
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "NaCl (x)"
            Height          =   255
            Index           =   8
            Left            =   -71280
            TabIndex        =   167
            Top             =   1695
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "Lime (x)"
            Height          =   255
            Index           =   7
            Left            =   -71280
            TabIndex        =   166
            Top             =   1360
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "Alkalinity (x)"
            Height          =   255
            Index           =   6
            Left            =   -71280
            TabIndex        =   165
            Top             =   1010
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "Hot Mud Wt. (x)"
            Height          =   255
            Index           =   4
            Left            =   -71280
            TabIndex        =   102
            Top             =   660
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "CaCl2 (x)"
            Height          =   255
            Index           =   3
            Left            =   -74880
            TabIndex        =   101
            Top             =   1695
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Phase Sal. (x)"
            Height          =   255
            Index           =   2
            Left            =   -74880
            TabIndex        =   100
            Top             =   1010
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "Ester:Water Ratio"
            Height          =   255
            Index           =   1
            Left            =   -74880
            TabIndex        =   99
            Top             =   1360
            Width           =   1815
         End
         Begin VB.Label lblOil 
            Alignment       =   1  'Right Justify
            Caption         =   "Electrical Stability (x)"
            Height          =   255
            Index           =   0
            Left            =   -74880
            TabIndex        =   98
            Top             =   660
            Width           =   1815
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "Water %"
            Height          =   255
            Index           =   5
            Left            =   480
            TabIndex        =   97
            Top             =   2060
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "Oil %"
            Height          =   255
            Index           =   4
            Left            =   480
            TabIndex        =   96
            Top             =   1710
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "KCL %"
            Height          =   255
            Index           =   2
            Left            =   480
            TabIndex        =   95
            Top             =   1360
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "Chlorides (x)"
            Height          =   255
            Index           =   1
            Left            =   480
            TabIndex        =   94
            Top             =   1010
            Width           =   1305
         End
         Begin VB.Label lblWater 
            Alignment       =   1  'Right Justify
            Caption         =   "pH"
            Height          =   255
            Index           =   0
            Left            =   480
            TabIndex        =   93
            Top             =   660
            Width           =   1305
         End
      End
   End
   Begin VB.Frame Frame13 
      Caption         =   "Operations"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   8685
      TabIndex        =   163
      Top             =   4815
      Width           =   1875
      Begin VB.CommandButton cmdWellDiary 
         Caption         =   "Well Diary"
         Height          =   375
         Left            =   90
         TabIndex        =   74
         Tag             =   "Press the Cancel button to cancel all data entry. All associated data will be deleted as well as the current report."
         Top             =   285
         Width           =   1695
      End
   End
   Begin VB.Label lblDate 
      Alignment       =   2  'Center
      Caption         =   "Label22"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   8670
      TabIndex        =   133
      Top             =   5880
      Width           =   1695
   End
   Begin VB.Label lblHelp 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   131
      Top             =   8430
      Width           =   1155
   End
End
Attribute VB_Name = "frmMorning"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 42
Option Explicit

#If False Then
   Dim Report_Date
   Dim Value
   Dim X
   Dim Field
   Dim btnOK
#End If

Public dblPreviousTVDDepth As Double

Dim nDec6AMDOL As Integer
Dim nDec6AMDFS As Integer


Dim sFmt6AMDOL As String
Dim sFmt6AMDFS As String

Private Const BOOKMARK_FORMATION_TOPS  As String = "FormationTops"
Private Const BOOKMARK_WELL_NAME As String = "WellName"
Private Const BOOKMARK_UNIT_PROGNOSED_MD As String = "UnitFTMD"
Private Const BOOKMARK_UNIT_PROGNOSED_TVDRT As String = "UnitFTTVDRT"
Private Const BOOKMARK_UNIT_PROGNOSED_TVDLAT As String = "UnitFTTVDLAT"
Private Const BOOKMARK_UNIT_ACTUAL_MD As String = "UnitFTMD2"
Private Const BOOKMARK_UNIT_ACTUAL_TVDRT As String = "UnitFTTVDRT2"
Private Const BOOKMARK_UNIT_ACTUAL_TVDLAT As String = "UnitFTTVDLAT2"
Private Const BOOKMARK_UNIT_DIFF_TVT As String = "UnitFTDiffTVT"
Private Const BOOKMARK_FORMATION_TOPS_GENERATED As String = "FormationTopHasBeenGenerated"
Private Const BOOKMARK_HEADER_WELL_ELEVATIONS_1 As String = "HeaderFTElevation1"
Private Const BOOKMARK_HEADER_WELL_ELEVATIONS_2 As String = "HeaderFTElevation2"

Private Const INCLINATION_LABEL As String = "Inclination"
Private Const AZIMUTH_LABEL As String = "Azimuth"

Private Const BOOKMARK_SURVEY_DATA As String = "SurveyData"
Private Const BOOKMARK_SURVEY_GENERATED As String = "SurveyHasBeenGenerated"
Private Const BOOKMARK_UNIT_SURVEY_MD As String = "UnitSDMD"
Private Const BOOKMARK_UNIT_SURVEY_INCLINATION As String = "UnitSDInc"
Private Const BOOKMARK_UNIT_SURVEY_AZIMUTH As String = "UnitSDAzi"
Private Const BOOKMARK_UNIT_SURVEY_TVD As String = "UnitSDTVD"
Private Const BOOKMARK_UNIT_SURVEY_TVDSS As String = "UnitSDTVDSS"
Private Const BOOKMARK_UNIT_SURVEY_VSEC As String = "UnitSDVSec"
Private Const BOOKMARK_UNIT_SURVEY_DOG_LEG As String = "UnitSDDogLeg"
Private Const BOOKMARK_UNIT_SURVEY_NS As String = "UnitSDNS"
Private Const BOOKMARK_UNIT_SURVEY_EW As String = "UnitSDEW"

Private Const TABLE_NAME_WELL As String = "Well_Table"
Private Const TABLE_NAME_FORMATION_TOPS As String = "Well_Formation_Tops_Table"
Private Const TABLE_NAME_SURVEY As String = "Dir_Survey_Station"

Private Const ERROR_BASE As Long = 100
Private Const ERROR_SOURCE As String = "MorningReport"
Private Const FORMAT_NO_DECIMAL As String = "#"
Private Const FORMAT_ONE_DECIMAL As String = "#0.0" '"#0.0" (temporary hack for premier)
Private Const FORMAT_TWO_DECIMAL As String = "#0.#0"

'ARS-20121017   add constants for MSWord object
Const wdMove = 0
Const wdLine = 5
Const wdExtend = 1
Const wdWindowStateMaximize = 1
Const wdCell = 12

Dim vbWord As Object

Private dDate As Date
Private lExistingSequence As String
Private bNewDate As Boolean
Private Retval As Integer

Public lLoggingSuite As String
Public lCurrentReport As String
Public dReportNumber As Double
Public sReportText As String

Private bFirstTime As Boolean
Private DoValidation As Boolean
Private bmCurrentReport As Variant
Private bPrevious, bLast As Boolean
Private rs_Well As ADODB.Recordset
Private rs_Morning As ADODB.Recordset
Private bDoRelatedHoles As Boolean
Private ThisModule As String
'UOM Conversion

Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Private sFmt As String
Private sUnit As String
Private UnitLabels(0 To 42) As String
'Unit Labels - Oil based mud
'36-Hot_Mud_Weight
'37-Electrical_Stability
'38-Ester_Water_Ratio
'39-WP_Salinity
'40-WP_CaCL2
'41-Mud_PV
'42-Mud_YP

Private DataChanged As Boolean

Public PreviousLagDepth As Double
Public LagDepth As Double

Private WordDGRTemplpate As String
Private dblDatumElevation As Double

'True if Form's Load event hasn't finished
Private blnIsLoading As Boolean
'

'20151012 Erwin - Add for copy data previouse date (Cuurent Ops) to New Date (24 Hour)
'20151012 Erwin -Add array member



Private Sub DoUpdate()
Dim bError As Boolean
    
   On Error GoTo err_handler
    
   If Not (bWriteOK) Then Exit Sub
    
   ShowStatus "Updating database..."
   Screen.MousePointer = vbHourglass
  ' Validate the Header tab
   bError = ValidateHeaderTab()
  ' Validate the Mud tab
   If Not (bError) Then
      bError = ValidateMudTab()
   End If
    
   'Release lLoggingSuite Variable from memory
   'lLoggingSuite = Empty
    
   If Not (bError) Then
      If Not (rs_Morning.EOF) Then
         UpdateMorning
         If DataChanged And Validate() Then
            Dim blnTotalCostWasChanged
            blnTotalCostWasChanged = Me.txtDailyTotalCost.DataChanged
            RWEB_Open
            Set rs_Morning.ActiveConnection = cnRweb
            rs_Morning.UpdateBatch
            Set rs_Morning.ActiveConnection = Nothing
            RWEB_Close
            
            If blnTotalCostWasChanged Then
               Dim curTotalCost As Currency
               If modMain.TryGetCurrency(Me.mxtxDailyTotalCost, curTotalCost) Then
                  Persistence.AdjustTotalCost GetReportDate(), curTotalCost
               End If
            End If
            'UpdateDailyTotalCost
            DataChanged = False
         End If
      End If
       
   End If
    
   ShowStatus ""
   Screen.MousePointer = vbNormal
    
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoUpdate"
   Resume Next 'exit_sub
  
End Sub

Private Function ValidateAwal(ByRef pFlagMessage As Boolean) As Boolean
   ValidateAwal = True 'For now validate only for showing warning but still continue to save - so always return true
   
   Dim curTotalCost As Currency
   curTotalCost = 0
   curTotalCost = CCur(mxtxDailyTotalCost.Text)
   
   If curTotalCost = 0 Then 'Allow to enter zero in case the information is not available yet
      Exit Function
   End If
   
   If curTotalCost < 0 Then
      MsgBox "Cumulative Well Cost could not be negative", vbExclamation
      Me.mxtxDailyTotalCost.SetFocus
      ValidateAwal = False
      Exit Function
   End If
   
   Dim dtDate As Date, curPrevTotalCost As Currency
   dtDate = GetReportDate()
   curPrevTotalCost = Persistence.GetPreviousTotalDailyCost(dtDate)
   If curPrevTotalCost > curTotalCost Then
      If (MsgBox("Please re-check Cumulative Well Cost that you enter. It should be greater than previous value which is " & modMain.FormatCurrency(curPrevTotalCost) & ", to avoid negative value for Daily Cost.", vbOKCancel) = vbCancel) Then
         pFlagMessage = False
      End If
      Me.mxtxDailyTotalCost.SetFocus
      ValidateAwal = False
      Exit Function
   End If
   
   Dim curNextTotalCost As Currency
   If Persistence.TryGetNextTotalDailyCost(dtDate, curNextTotalCost) Then
      If curTotalCost > curNextTotalCost Then
         If (MsgBox("Please re-check Cumulative Well Cost that you enter. It should be smaller than next value which is " & modMain.FormatCurrency(curNextTotalCost) & ", to avoid negative value for Daily Cost.", vbOKCancel) = vbCancel) Then
            pFlagMessage = False
         End If
         Me.mxtxDailyTotalCost.SetFocus
         ValidateAwal = False
         Exit Function
      End If
   End If
   
End Function

Private Function Validate() As Boolean
   Validate = True 'For now validate only for showing warning but still continue to save - so always return true
   
   Dim curTotalCost As Currency
   curTotalCost = 0
   If Not IsNull(rs_Morning!Daily_Total_Cost) Then
      curTotalCost = CCur(rs_Morning!Daily_Total_Cost)
   End If
   
   If curTotalCost = 0 Then 'Allow to enter zero in case the information is not available yet
      Exit Function
   End If
   
   If curTotalCost < 0 Then
      MsgBox "Cumulative Well Cost could not be negative", vbExclamation
      Me.mxtxDailyTotalCost.SetFocus
      'Validate = False
      Exit Function
   End If
   
   Dim dtDate As Date, curPrevTotalCost As Currency
   dtDate = GetReportDate()
   curPrevTotalCost = Persistence.GetPreviousTotalDailyCost(dtDate)
   If curPrevTotalCost > curTotalCost Then
      MsgBox "Please re-check Cumulative Well Cost that you enter. It should be greater than previous value which is " & modMain.FormatCurrency(curPrevTotalCost) & ", to avoid negative value for Daily Cost.", vbExclamation
      Me.mxtxDailyTotalCost.SetFocus
      'Validate = False
      Exit Function
   End If
   
   Dim curNextTotalCost As Currency
   If Persistence.TryGetNextTotalDailyCost(dtDate, curNextTotalCost) Then
      If curTotalCost > curNextTotalCost Then
         MsgBox "Please re-check Cumulative Well Cost that you enter. It should be smaller than next value which is " & modMain.FormatCurrency(curNextTotalCost) & ", to avoid negative value for Daily Cost.", vbExclamation
         Me.mxtxDailyTotalCost.SetFocus
         'Validate = False
         Exit Function
      End If
   End If
   
   Validate = True
End Function


Private Function FormatTVDSS(ByVal TVDSS As Double) As String
    FormatTVDSS = "(" & Format$(TVDSS, FORMAT_ONE_DECIMAL) & ")"
End Function

Private Function GetSurveyEndDepth() As Double
  
  GetSurveyEndDepth = 0
  
  If Not (rs_Morning.BOF Or rs_Morning.EOF) Then
    If Not IsNull(rs_Morning.Fields("six_am_depth")) Then
        GetSurveyEndDepth = CDbl(rs_Morning.Fields("six_am_depth"))
      End If
  End If
    
End Function

Private Function GetSurveyStartDepth() As Double
  
  GetSurveyStartDepth = 0
  
  If Not rs_Morning.BOF Then
    rs_Morning.MovePrevious
    If Not rs_Morning.BOF Then
      If Not IsNull(rs_Morning.Fields("midnight_depth")) Then
        GetSurveyStartDepth = CDbl(rs_Morning.Fields("midnight_depth"))
      End If
    End If
    rs_Morning.MoveNext
  End If
  
End Function

Function GetDecimalDigits(ByVal ProjectID As String, ByVal TableName As String, ByVal FieldName As String) As Integer
   Dim sSql As String
   Dim rs_DecimalDigits As ADODB.Recordset
   Dim result As Integer
   
   sSql = "select Metric, Imperial, API, Custom " _
          & "from tbl_Decimal_Digits " _
          & "where Project_ID = " & SqlGUID(ProjectID) & " And TableName = '" & LTrim(RTrim(TableName)) & "' And FieldName = '" & LTrim(RTrim(FieldName)) & "'" _
          & "Order by TableName, FieldName "
          
   Set rs_DecimalDigits = New ADODB.Recordset
   rs_DecimalDigits.CursorLocation = adUseClient
   RWEB_Open
   rs_DecimalDigits.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs_DecimalDigits.ActiveConnection = Nothing
   RWEB_Close
   
   '   Case "ImperialUnits_Id": UnitType = 0
   '   Case "MetricUnits_Id": UnitType = 1
   '   Case "API_Units_Id": UnitType = 2
   '   Case "CustomUnits_Id": UnitType = 3
   If rs_DecimalDigits.RecordCount > 0 Then
      If Cur_DisplayUnit = "MetricUnits_Id" Then
         result = rs_DecimalDigits.Fields("Metric").Value
      ElseIf Cur_DisplayUnit = "ImperialUnits_Id" Then
         result = rs_DecimalDigits.Fields("Imperial").Value
      ElseIf Cur_DisplayUnit = "API_Units_Id" Then
         result = rs_DecimalDigits.Fields("API").Value
      ElseIf Cur_DisplayUnit = "CustomUnits_Id" Then
         result = rs_DecimalDigits.Fields("Custom").Value
      End If
   Else
      result = 2
   End If
   
   
   GetDecimalDigits = result
End Function

Private Sub RemoveWellSurveySectionFromDocument(ByRef WordApp As Object)

    If SelectBookmark("WellSurvey") Then
      With WordApp
        .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
        .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdExtend
        .Selection.Delete
      End With
    End If
  
End Sub

Private Sub ShowFormationTops(ByRef WordApp As Object)
     
    'get well data (needed to calculate TVDSS) and formation tops data
    Dim adrWell As ADODB.Recordset
    Set adrWell = GetWell(Current.Well.ID)
    Dim dblRigRTToDatum As Double
    dblRigRTToDatum = ToSelectedUnitSystem(TABLE_NAME_WELL, "Rig_RT_above_Datum", adrWell("Rig_RT_above_Datum"))
    Dim adrHole As ADODB.Recordset
    Set adrHole = GetHole(Current.Well.HoleID)
    Dim adrFormationTops As ADODB.Recordset
    Set adrFormationTops = GetFormationTops(adrHole)
    
    Dim blnIsPrognosedMD As Boolean
    Dim blnIsPrognosedTVDRT As Boolean
    Dim blnIsPrognosedTVD As Boolean
    
    Dim blnIsActualMD As Boolean
    Dim blnIsActualTVDRT As Boolean
    Dim blnIsActualTVD As Boolean
    Dim blnIsDiff As Boolean
    
    blnIsPrognosedMD = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_PROGNOSED_MD)
    blnIsPrognosedTVDRT = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_PROGNOSED_TVDRT)
    blnIsPrognosedTVD = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_PROGNOSED_TVDLAT)
    
    blnIsActualMD = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_ACTUAL_MD)
    blnIsActualTVDRT = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_ACTUAL_TVDRT)
    blnIsActualTVD = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_ACTUAL_TVDLAT)
    blnIsDiff = WordHelper.IsBookmarkExist(WordApp, BOOKMARK_UNIT_DIFF_TVT)
    
    'display unit for each columns
    DisplayFormationUnits WordApp
    DisplayWellElevations WordApp, adrWell
    
    'set position to formation tops in the document
    If Not SelectBookmark(BOOKMARK_FORMATION_TOPS) Then
      Exit Sub
    End If
        
    'construct formation tops table
    Dim strFormationTops As String, i As Integer, f As ADODB.Field, strToDisplay As String
    Dim dblDepthPrognosisMD As Double, dblActualPrognosisMD As Double, blnDisplayValue As Boolean
    Do While Not adrFormationTops.EOF
        For i = 0 To adrFormationTops.Fields.Count - 1
            Set f = adrFormationTops.Fields(i)
            Select Case i
                Case 0, 5 ' no unit
                    WordApp.Selection.TypeText Text:=Trim$(f.Value & "")
                    If i <> 5 Then 'no need to move right if we are at the most right column
                        WordApp.Selection.MoveRight unit:=1, Count:=1
                    End If
                    
                Case 1, 2, 3, 4 'need unit
                    Dim strFormat As String
'                    If i = 1 Or i = 3 Then
'                        strFormat = FORMAT_NO_DECIMAL
'                    Else
                        strFormat = FORMAT_ONE_DECIMAL
'                    End If
                    
                    'only display 3 and 4 just for premier
                    If Not IsNull(f.Value) Then
                        Dim dblValue As Double
                        dblValue = ToSelectedUnitSystem(TABLE_NAME_FORMATION_TOPS, f.Name, f.Value)
                        strToDisplay = Format$(dblValue, strFormat)
                    Else
                        strToDisplay = ""
                    End If
                    
                    blnDisplayValue = (i = 1 And blnIsPrognosedMD) _
                        Or (i = 2 And blnIsPrognosedTVDRT) _
                        Or (i = 3 And blnIsActualMD) _
                        Or (i = 4 And blnIsActualTVDRT)
                    If blnDisplayValue Then
                        WordApp.Selection.TypeText Text:=strToDisplay
                        WordApp.Selection.MoveRight unit:=1, Count:=1
                    End If
                    
                    If i = 2 Then ' also calculate TVDSS
                        If Not IsNull(f.Value) Then
                            Dim dblProgTVDSS As Double
                            dblProgTVDSS = dblValue - dblRigRTToDatum
                            strToDisplay = FormatTVDSS(dblProgTVDSS) '// Format$(dblProgTVDSS, FORMAT_ONE_DECIMAL)
                        Else
                            strToDisplay = ""
                        End If
                        If blnIsPrognosedTVD Then
                            WordApp.Selection.TypeText Text:=strToDisplay
                            WordApp.Selection.MoveRight unit:=1, Count:=1
                        End If
                    ElseIf i = 4 Then 'also calculate TVDSS and also diff
                        If Not IsNull(f.Value) Then
                            If f.Value > 0 Then
                                Dim dblActualTVDSS As Double
                                dblActualTVDSS = dblValue - dblRigRTToDatum
                                strToDisplay = FormatTVDSS(dblActualTVDSS) '// Format$(dblActualTVDSS, FORMAT_ONE_DECIMAL)
                            Else
                                strToDisplay = "0"
                            End If
                        Else
                            strToDisplay = ""
                        End If
                        If blnIsActualTVD Then
                            WordApp.Selection.TypeText Text:=strToDisplay
                            WordApp.Selection.MoveRight unit:=1, Count:=1
                        End If
                        
                        'calculate diff
                        If Not (IsNull(adrFormationTops(1)) Or IsNull(adrFormationTops(3)) Or IsNull(adrFormationTops(2)) Or IsNull(adrFormationTops(4))) Then
                            Dim dblDiff As Double, strFlag As String
                            dblDiff = dblProgTVDSS - dblActualTVDSS
                            strFlag = IIf(dblDiff < 0, "L", "H")
                            strToDisplay = Format$(Abs(dblDiff), FORMAT_ONE_DECIMAL) & " " & strFlag
                        Else
                            strToDisplay = "-"
                        End If
                        If blnIsDiff Then
                            WordApp.Selection.TypeText Text:=strToDisplay
                            WordApp.Selection.MoveRight unit:=1, Count:=1 '
                        End If
                    End If
            End Select
        Next i
        
        'next record, also create new row in the table
        adrFormationTops.MoveNext
        If Not adrFormationTops.EOF Then
            WordApp.Selection.InsertRowsBelow 1
        End If
    Loop
  
End Sub

'Check the template and see whether columns for prognosed exist
Private Function IsFormationContainsPrognosed(ByRef WordApp As Object) As Boolean
    IsFormationContainsPrognosed = WordHelper.IsBookmarkExist(WordApp, "")
End Function

Private Sub DisplayFormationUnits(ByRef WordApp As Object)
    
    'get unit names
    Dim strUnitPrognosedMD As String
    strUnitPrognosedMD = GetUnitName(TABLE_NAME_FORMATION_TOPS, "Depth_Prognosis_MD")
        
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_PROGNOSED_MD, strUnitPrognosedMD
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_PROGNOSED_TVDRT, strUnitPrognosedMD
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_PROGNOSED_TVDLAT, strUnitPrognosedMD
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_ACTUAL_MD, strUnitPrognosedMD
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_ACTUAL_TVDRT, strUnitPrognosedMD
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_ACTUAL_TVDLAT, strUnitPrognosedMD
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_DIFF_TVT, strUnitPrognosedMD
            
End Sub

Private Sub DisplayWellElevations(ByRef WordApp As Object, ByRef WellData As ADODB.Recordset)
    
    Dim adrWE As ADODB.Recordset
    If Not IsNull(WellData("WEAuto")) Then
        Set adrWE = GetWellElevation(WellData("WEAuto"))
        WordHelper.AddTextToBookmark WordApp, BOOKMARK_HEADER_WELL_ELEVATIONS_1, Trim$(adrWE("Elevation_Code"))
        WordHelper.AddTextToBookmark WordApp, BOOKMARK_HEADER_WELL_ELEVATIONS_2, Trim$(adrWE("Elevation_Code"))
    End If
    
End Sub

Private Function GetWellElevation(ByVal WellElevationID As String) As ADODB.Recordset
    
    Dim strSql As String
    strSql = "Select * From LU_Well_Elevations Where WEAuto = " + SqlGUID(WellElevationID)
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordset(strSql)
    
    If adr.BOF And adr.EOF Then
        Err.Raise vbObjectError + ERROR_BASE + 10, ERROR_SOURCE, "Well Elevation cannot be found."
    End If
    Set GetWellElevation = adr
    
End Function

Private Sub RemoveFormationTopsSectionFromDocument(ByRef WordApp As Object)
    
    'Remove Formation Tops section from document
    If SelectBookmark("PROV_FORM_TOPS") Then
      With WordApp
        .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
        .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdExtend
        .Selection.Delete
      End With
    End If
    
End Sub

Private Sub ShowSurvey(ByRef WordApp As Object)

  'do nothing if there is no bookmark for formation tops
  If Not WordHelper.IsBookmarkExist(WordApp, BOOKMARK_SURVEY_DATA) Then
      Exit Sub
  End If
  
  'Get start and end depth for filter
'  Dim dblMidnightDepthMDRT As Double, dblPreviousMidnightDepthMDRT As Double
'  If IsNumeric(txtMorning(0).Text) Then
'    dblMidnightDepthMDRT = CDbl(txtMorning(0).Text)
'    dblMidnightDepthMDRT = cu.storeY("Morning_Report_Table", "", dblMidnightDepthMDRT)
'    If IsNumeric(txtPreviousDepth.Text) Then
'      dblPreviousMidnightDepthMDRT = CDbl(txtPreviousDepth.Text)
'      dblPreviousMidnightDepthMDRT = cu.storeY("Morning_Report_Table", "", dblPreviousMidnightDepthMDRT)
'      blnDepthAvailable = True
'    End If
'  End If
                  
  Dim blnDepthAvailable As Boolean
  blnDepthAvailable = True
  
  Dim dblStartDepth As Double, dblEndDepth As Double
  dblStartDepth = GetSurveyStartDepth()
  dblEndDepth = GetSurveyEndDepth()
  
  'get hole data and survey data
  Dim adrHole As ADODB.Recordset
  Set adrHole = GetHole(Current.Well.HoleID)
  Dim adrSurvey As ADODB.Recordset
  If blnDepthAvailable Then
    Set adrSurvey = GetSurvey(adrHole, , dblStartDepth, dblEndDepth)
  Else
    Set adrSurvey = GetSurvey(adrHole)
  End If
  
  If adrSurvey.RecordCount = 0 Then
    Exit Sub
  End If
  
  'shows unit
  DisplaySurveyUnit WordApp
  
  'set position to survey bookmark in the document
  WordHelper.SelectBookmark WordApp, BOOKMARK_SURVEY_DATA
  
  'fill the table with survey data
  Dim f As ADODB.Field, i As Integer
  Do While Not adrSurvey.EOF
      For i = 0 To adrSurvey.Fields.Count - 1
          Set f = adrSurvey.Fields(i)
          If i = 0 Or i = 3 Or i = 4 Then
              DisplayFieldWithUnit WordApp, f, TABLE_NAME_SURVEY, FORMAT_ONE_DECIMAL
          Else
              DisplayFieldWithUnit WordApp, f, TABLE_NAME_SURVEY, FORMAT_TWO_DECIMAL
          End If
          WordHelper.MoveRight WordApp
      Next i
      
      'move to next record and create new row in the table
      adrSurvey.MoveNext
      If Not adrSurvey.EOF Then
          WordHelper.AddNewTableRow WordApp
      End If
  Loop
  
End Sub

Private Sub DisplaySurveyUnit(ByRef WordApp As Object)
    
    Dim strUnit As String
    
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "Survey_Depth")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_MD, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "Inclination")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_INCLINATION, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "Azimuth")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_AZIMUTH, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "TVDRT")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_TVD, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "TVDSS")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_TVDSS, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "Vert_Section")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_VSEC, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "DLS")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_DOG_LEG, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "Local_X")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_NS, strUnit
    strUnit = GetUnitName(TABLE_NAME_SURVEY, "Local_Y")
    WordHelper.AddTextToBookmark WordApp, BOOKMARK_UNIT_SURVEY_EW, strUnit
        
End Sub

Private Function GetUnitName(ByVal TableName As String, ByVal FieldName As String) As String
    GetUnitName = cu.Label(TableName, FieldName)
End Function

Private Sub DisplayFieldWithUnit(ByRef WordApp As Object, _
    ByRef f As ADODB.Field, _
    ByVal TableName As String, _
    ByVal FormatString As String, _
    Optional ByVal NullValue As String = "" _
    )
    
    If Not IsNull(f.Value) Then
        Dim dblValue As Double
        dblValue = ToSelectedUnitSystem(TableName, f.Name, f.Value)
        WordApp.Selection.TypeText Text:=Format$(dblValue, FormatString)
    Else
        WordApp.Selection.TypeText Text:=NullValue
    End If
    
End Sub

'Abstract : Check whether any control's value has been changed and update rs_Morning if so
Private Sub UpdateMorning()
Dim X As Variant

   On Error GoTo err_handler

  If Not bWriteOK Then Exit Sub

    DataChanged = False

    With rs_Morning

    ' header tab
      If txtMorning(0).DataChanged Then
        Set fld = !Midnight_Depth
        X = txtMorning(0)
        !Midnight_Depth.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMorning(1).DataChanged Then
        Set fld = !Six_am_Depth
        X = txtMorning(1)
        !Six_am_Depth.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMorning(2).DataChanged Then
        Set fld = !Lag_Depth
        X = txtMorning(2)
        !Lag_Depth.Value = cu.storeY(stbl, fld.Name, X)
      LagDepth = val(Format(txtMorning(2).Text, "####.0"))
        
        DataChanged = True
      End If
      
      If txtMorning(3).DataChanged Then
        Set fld = !Pore_Pressure
        X = txtMorning(3)
        !Pore_Pressure.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMorning(4).DataChanged Then
        ![DXC] = IIf(Len(txtMorning(4)) = 0, Null, txtMorning(4))
        DataChanged = True
      End If
      
      If txtMorning(5).DataChanged Then
        Set fld = !ECD_TD
        X = txtMorning(5)
        !ECD_TD.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMorning(6).DataChanged Then
        Set fld = !ECD_Shoe
        X = txtMorning(6)
        !ECD_Shoe.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
            
      If txtMorning(7).DataChanged Then
        Set fld = !Midnight_TVDRT
        X = txtMorning(7)
        !Midnight_TVDRT.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMorning(8).DataChanged Then
        Set fld = !Current_TVD
        X = txtMorning(8)
        !Current_TVD.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMorning(9).DataChanged Then
        Set fld = !Bit_Size
        X = txtMorning(9)
        !Bit_Size.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtDate.DataChanged Then
        ![Report_Date] = IIf(Len(txtDate) = 0, Null, txtDate)
        DataChanged = True
      End If
      
      If txtReportNo.DataChanged Then
        !Report_Number = IIf(Len(txtReportNo) = 0, Null, txtReportNo)
        DataChanged = True
      End If
      
      If txtLastSurveyDepth.DataChanged Then
        Set fld = ![LastSurveyDepth]
        X = txtLastSurveyDepth
        ![LastSurveyDepth].Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtInclination.DataChanged Then
        Set fld = ![LastSurveyIncLination]
        X = txtInclination
        ![LastSurveyIncLination].Value = IIf(Len(txtInclination) = 0, Null, cu.storeY(stbl, fld.Name, X))
        DataChanged = True
      End If
      
      If txtAzimuth.DataChanged Then
        Set fld = ![LastSurveyAzimuth]
        X = txtAzimuth
        ![LastSurveyAzimuth].Value = IIf(Len(txtAzimuth) = 0, Null, cu.storeY(stbl, fld.Name, X))
        DataChanged = True
      End If
      
'      If txtDailyCost.DataChanged Then
'        !Daily_Cost = IIf(Len(txtDailyCost) = 0, Null, txtDailyCost)
'        DataChanged = True
'      End If
'
      If txtDailyTotalCost.DataChanged Then
         Dim curDailyTotalCost As Currency, curDailyCost As Currency
         Dim blnSuccess As Boolean
         'blnSuccess = modMain.TryGetCurrency(txtDailyTotalCost, curDailyTotalCost)
         curDailyTotalCost = 0
         ![Daily_Total_Cost].Value = IIf(modMain.TryGetCurrency(mxtxDailyTotalCost, curDailyTotalCost), curDailyTotalCost, Null)
         
         'If total cost changed, value daily cost will also be changed
         'blnSuccess = modMain.TryGetCurrency(mxtxDailyCost, curDailyCost)
         curDailyCost = 0
         ![Daily_Cost].Value = IIf(modMain.TryGetCurrency(mxtxDailyCost, curDailyCost), curDailyCost, Null)
         DataChanged = True
      End If
        
    ' Mud Data tab
      If txtMudCommon(0).DataChanged Then
        !Mud_Type = IIf(Len(txtMudCommon(0)) = 0, Null, txtMudCommon(0))
        DataChanged = True
      End If
      
      If txtMudCommon(1).DataChanged Then
        Set fld = !Mud_Weight
        X = txtMudCommon(1)
        !Mud_Weight.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMudCommon(2).DataChanged Then
        Set fld = ![Viscosity]
        X = txtMudCommon(2)
        ![Viscosity].Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If

      If txtMudCommon(3).DataChanged Then
        Set fld = ![pv]
        X = txtMudCommon(3)
        ![pv].Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If

      If txtMudCommon(4).DataChanged Then
        Set fld = ![YP]
        X = txtMudCommon(4)
        ![YP].Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
  
      If txtMudCommon(5).DataChanged Then
        Set fld = !Fluid_Loss
        X = txtMudCommon(5)
        !Fluid_Loss.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMudCommon(7).DataChanged Then
        Set fld = !Fluid_Loss_API
        X = txtMudCommon(7)
        !Fluid_Loss_API.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtMudCommon(8).DataChanged Then
        Set fld = !Lcm
        X = txtMudCommon(8)
        !Lcm.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      'Add Field Actual Midnite - for calculate in TDC
      If IsNull(![Actual_Midnite]) Then
        ![Actual_Midnite] = chkActualMidnite.Value
        DataChanged = True
      ElseIf ![Actual_Midnite] Then
        If chkActualMidnite.Value <> vbChecked Then
          ![Actual_Midnite] = chkActualMidnite.Value
          DataChanged = True
        End If
      ElseIf chkActualMidnite.Value <> vbUnchecked Then
          ![Actual_Midnite] = chkActualMidnite.Value
          DataChanged = True
      End If
      
      'Add Field Actual Midnite - for calculate in TDC
      If IsNull(![Actual_6AM]) Then
        ![Actual_6AM] = chkActual6AM.Value
        DataChanged = True
      ElseIf ![Actual_6AM] Then
        If chkActual6AM.Value <> vbChecked Then
          ![Actual_6AM] = chkActual6AM.Value
          DataChanged = True
        End If
      ElseIf chkActual6AM.Value <> vbUnchecked Then
          ![Actual_6AM] = chkActual6AM.Value
          DataChanged = True
      End If
      
      If IsNull(![HTHP_Flag]) Then
        ![HTHP_Flag] = chkHTHP.Value
        DataChanged = True
      ElseIf ![HTHP_Flag] Then
        If chkHTHP.Value <> vbChecked Then
          ![HTHP_Flag] = chkHTHP.Value
          DataChanged = True
        End If
      ElseIf chkHTHP.Value <> vbUnchecked Then
          ![HTHP_Flag] = chkHTHP.Value
          DataChanged = True
      End If

      If txtMudCommon(6).DataChanged Then
        Set fld = !Solids_pc
        X = txtMudCommon(6)
        !Solids_pc.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtType.DataChanged Then
        ![Type] = IIf(Len(txtType) = 0, Null, txtType)
        DataChanged = True
      End If
        
    ' Water-Based Mud tab
      If txtWater(0).DataChanged Then
        ![pH] = IIf(Len(txtWater(0)) = 0, Null, txtWater(0))
        DataChanged = True
      End If
      
      If txtWater(1).DataChanged Then
        Set fld = ![Chlorides]
        X = txtWater(1)
        ![Chlorides].Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtWater(2).DataChanged Then
        !KCL_pc = IIf(Len(txtWater(2)) = 0, Null, txtWater(2))
        DataChanged = True
      End If
      
      If txtWater(3).DataChanged Then
'        !HGS_pc_or_ppb = IIf(Len(txtWater(3)) = 0, Null, txtWater(3))
        Set fld = !HGS_pc_or_ppb
        X = txtWater(3)
        !HGS_pc_or_ppb = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtWater(4).DataChanged Then
        !Oil_pc = IIf(Len(txtWater(4)) = 0, Null, txtWater(4))
        DataChanged = True
      End If
      
      If txtWater(5).DataChanged Then
        !Water_pc = IIf(Len(txtWater(5)) = 0, Null, txtWater(5))
        DataChanged = True
      End If
      
      If txtWater(6).DataChanged Then
        !Rmf = IIf(Len(txtWater(6)) = 0, Null, txtWater(6))
        DataChanged = True
      End If
      
      If txtWater(7).DataChanged Then
        X = cu.storeY(stbl, "Rmf_Temp", CDbl(IIf(Len(txtWater(7).Text) = 0, 0, txtWater(7).Text)))
        '!Rmf_Temp = IIf(Len(txtWater(7)) = 0, Null, txtWater(7))
        !Rmf_Temp = IIf(Len(X) = 0, Null, X)
        DataChanged = True
      End If
      
      If txtWater(8).DataChanged Then
        !Rm = IIf(Len(txtWater(8)) = 0, Null, txtWater(8))
        DataChanged = True
      End If
      
      If txtWater(9).DataChanged Then
        X = cu.storeY(stbl, "Rm_Temp", CDbl(IIf(Len(txtWater(9).Text) = 0, 0, txtWater(9).Text)))
        !Rm_Temp = IIf(Len(X) = 0, Null, X)
        DataChanged = True
      End If
      
      If txtWater(10).DataChanged Then
        !Rmc = IIf(Len(txtWater(10)) = 0, Null, txtWater(10))
        DataChanged = True
      End If
      
      If txtWater(11).DataChanged Then
        X = cu.storeY(stbl, "Rm_Temp", CDbl(IIf(Len(txtWater(11).Text) = 0, 0, txtWater(11).Text)))
        '!Rmc_Temp = IIf(Len(txtWater(11)) = 0, Null, txtWater(11))
        !Rmc_Temp = IIf(Len(X) = 0, Null, X)
        DataChanged = True
      End If
      
       
        
    ' Change to Oil-based Mud tab
      If txtOil(0).DataChanged Then
        Set fld = !Electrical_Stability
        X = txtOil(0)
        !Electrical_Stability.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtOil(1).DataChanged Then
        !Ester_Water_Ratio = IIf(Len(txtOil(1)) = 0, Null, txtOil(1))
        DataChanged = True
      End If
      
      If txtOil(2).DataChanged Then
        Set fld = !Water_Phase_Sal
        X = txtOil(2)
        !Water_Phase_Sal.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
  
      If txtOil(3).DataChanged Then
        Set fld = !WP_CaCl2
        X = txtOil(3)
        !WP_CaCl2.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If

      If txtOil(4).DataChanged Then
        Set fld = ![Hot_Mud_Weight]
        X = txtOil(4)
        ![Hot_Mud_Weight].Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtOil(6).DataChanged Then
        Set fld = !Alkalinity
        X = txtOil(6)
        !Alkalinity.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtOil(7).DataChanged Then
        Set fld = !Lime
        X = txtOil(7)
        !Lime.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
      If txtOil(8).DataChanged Then
        Set fld = !NaCl
        X = txtOil(8)
        !NaCl.Value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
      
        
    ' Section Data tab (these are memo fields)
      If txtSection(0).DataChanged Then
    '   If Len(txtSection(0)) > 0 Then
          .Fields("Current_Operation").AppendChunk txtSection(0)
          DataChanged = True
    '   End If
      End If
      
      If txtSection(1).DataChanged Then
        'If Len(txtSection(1)) > 0 Then
          .Fields("H24_Summary").AppendChunk txtSection(1)
          DataChanged = True
        'End If
      End If
      
      If txtSection(2).DataChanged Then
       ' If Len(txtSection(2)) > 0 Then
          .Fields("H24_Plan").AppendChunk txtSection(2)
          DataChanged = True
       ' End If
      End If
      
      If txtSection(3).DataChanged Then
      '  If Len(txtSection(3)) > 0 Then
          .Fields("Remarks").AppendChunk txtSection(3)
          DataChanged = True
      '  End If
      End If
      
      If txtSection(4).DataChanged Then
      '  If Len(txtSection(4)) > 0 Then
          .Fields("Calcimetry").AppendChunk txtSection(4)
          DataChanged = True
      '  End If
      End If
      
      If txtSection(5).DataChanged Then
      ' If Len(txtSection(5)) > 0 Then
          .Fields("Sample_Data").AppendChunk txtSection(5)
          DataChanged = True
      ' End If
      End If
      
      If txtSection(6).DataChanged Then
      ' If Len(txtSection(6)) > 0 Then
          .Fields("MWD_Data").AppendChunk txtSection(6)
          DataChanged = True
      ' End If
      End If
      
      If txtSection(7).DataChanged Then
      '  If Len(txtSection(7)) > 0 Then
          .Fields("Mudlogging").AppendChunk txtSection(7)
          DataChanged = True
      '  End If
      End If
      
      If txtSection(8).DataChanged Then
      ' If Len(txtSection(8)) > 0 Then
          .Fields("Formation_Pressure").AppendChunk txtSection(8)
          DataChanged = True
      ' End If
      End If
      
      If txtSection(9).DataChanged Then
      '  If Len(txtSection(9)) > 0 Then
          .Fields("Wireline_Data").AppendChunk txtSection(9)
          DataChanged = True
      '  End If
      End If
      
      If txtSection(10).DataChanged Then
      '  If Len(txtSection(9)) > 0 Then
          .Fields("Biostratigraphy").AppendChunk txtSection(10)
          DataChanged = True
      '  End If
      End If
      
      
      
      If DataChanged Then .Update
      
    End With
  
exit_sub:
    Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".UpdateMorning"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
Resume
End Sub

Private Function DailyTotalCostIsValid() As Boolean
   If Not txtDailyTotalCost.DataChanged Then
      DailyTotalCostIsValid = True
      Exit Function
   End If
   
   Dim curTotalCost As Currency
   
   
End Function

Private Sub LoadFields()

  Dim fsize As Long
  Dim lBackColour As Long
  Dim bLocked As Boolean
  Dim i As Long
  Dim sCap As String
  Dim X As Variant
  
  
  On Error GoTo err_handler
  
PreviousLagDepth = 0
LagDepth = 0
  
  lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   
    With rs_Morning

'     header tab
'     --------------------------------
'
'     Perform output UOM conversions:-
'
    ' Midnight_Depth
      Set fld = .Fields("Midnight_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      If Not bNewDate Then
         txtMorning(0) = IIf(IsNull(X), "", Format(X, "0.0"))
      End If
      UnitLabels(0) = cu.Label
      sCap = lblMorning(0).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(0).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'
'     Previous M Depth caption
'
      sCap = lblPreviousDepth.Caption
      sCap = "Previous "
      If Not b6AM Then
         sCap = sCap & "Midnight"
      Else
         sCap = sCap & "6am"
      End If
      sCap = sCap & " Depth (" & cu.Label & ")"
      lblPreviousDepth.Caption = sCap 'Replace(sCap, "(x", "(" & cu.Label)
      
      'If InStr(sCap, "(x)") > 0 Then _
        lblPreviousDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'
'     Previous TV Depth caption
'
      sCap = lblPreviousDepthTVD.Caption
      sCap = "Previous "
      If Not b6AM Then
         sCap = sCap & "Midnight"
      Else
         sCap = sCap & "6am"
      End If
      sCap = sCap & " Depth (" & cu.Label & ")"
      lblPreviousDepthTVD.Caption = sCap 'Replace(sCap, "(x", "(" & cu.Label)
      'If InStr(sCap, "(x)") > 0 Then _
        lblPreviousDepthTVD.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
    ' Six_am_Depth
      Set fld = .Fields("Six_am_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(1) = IIf(IsNull(X), "", Format(X, "0.0"))
      sCap = lblMorning(1).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(1).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
                       
      
    ' Lag_Depth
      Set fld = .Fields("Lag_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(2) = IIf(IsNull(X), "", Format(X, "0.0"))
      LagDepth = IIf(IsNull(X), 0, Format(X, "0.0"))
      
      UnitLabels(1) = cu.Label
      sCap = lblMorning(2).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(2).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
              
    ' Pore_Pressure
      Set fld = .Fields("Pore_Pressure")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(3) = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(3) = cu.Label
      sCap = lblMorning(3).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      txtMorning(4) = IIf(IsNull(![DXC]), "", ![DXC])
      
   '  ECD_TD
      Set fld = .Fields("ECD_TD")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(5).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(4) = cu.Label
      sCap = lblMorning(5).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(5).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
    ' ECD_Shoe
      Set fld = .Fields("ECD_Shoe")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(6).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMorning(6).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(6).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
    ' Midnight TVDRT
      Set fld = .Fields("Midnight_TVDRT")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(7).Text = IIf(IsNull(X), "", Format(X, "0.0"))
      sCap = lblMorning(7).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(7).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
    ' Midnight TVDRT
      Set fld = .Fields("Midnight_TVDRT")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(7).Text = IIf(IsNull(X), "", Format(X, "0.0"))
      sCap = lblMorning(7).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(7).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
    ' Current_TVD
      Set fld = .Fields("Current_TVD")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMorning(8) = IIf(IsNull(X), "", Format(X, "0.0"))
      sCap = lblMorning(8).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(8).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
   
    ' Bit_Size
      Set fld = .Fields("Bit_Size")
      X = cu.getX(stbl, fld.Name, fld.Value)
      UnitLabels(2) = cu.Label
      sUnit = cu.Label
      sFmt = IIf(sUnit = "mm", "0", "0.00")
      txtMorning(9) = IIf(IsNull(X), "", Format(X, sFmt))
      sCap = lblMorning(9).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMorning(9).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      txtDate = IIf(IsNull(![Report_Date]), "", Format(![Report_Date], sDATEFORMAT))
      txtReportNo = IIf(IsNull(!Report_Number), "", !Report_Number)
      
      
      'ARS-20130729 show dates
      showDates
      
'     Last Survey Depth
      'txtLastSurveyDepth.ForeColor = vbRed
      Set fld = .Fields("LastSurveyDepth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtLastSurveyDepth.Text = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(5) = cu.Label
      sCap = lblSurveyDepth.Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblSurveyDepth.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)

      Set fld = .Fields("LastSurveyIncLination")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtInclination = IIf(IsNull(![LastSurveyIncLination]), "", Format(X, "0.00"))
      lblInclination.Caption = INCLINATION_LABEL & " (" & cu.Label(stbl, fld.Name) & ")"
      
      Set fld = .Fields("LastSurveyAzimuth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtAzimuth = IIf(IsNull(![LastSurveyAzimuth]), "", Format(X, "0.00"))
      lblAzimuth.Caption = AZIMUTH_LABEL & " (" & cu.Label(stbl, fld.Name) & ")"
      
      txtDailyCost = IIf(IsNull(!Daily_Cost), "", !Daily_Cost)
      txtDailyTotalCost = IIf(IsNull(!Daily_Total_Cost), "", !Daily_Total_Cost)
  
'     Mud Data tab
'     --------------
      txtMudCommon(0) = IIf(IsNull(!Mud_Type), "", !Mud_Type)
            
'     Mud_Weight
      Set fld = .Fields("Mud_Weight")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(1) = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(6) = cu.Label
      sCap = lblMud(1).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(1).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'     Funnel Viscosity
      Set fld = .Fields("Viscosity")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(2) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(2).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(2).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
 
'     PV
      Set fld = .Fields("PV")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(3) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(3).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
 
'     YP
      Set fld = .Fields("YP")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(4) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(4).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(4).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
'     Fluid_Loss
      Set fld = .Fields("Fluid_Loss")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(5) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(5).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(5).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'     Fluid_Loss_API
      Set fld = .Fields("Fluid_Loss_API")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(7) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(7).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(7).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'     LCM
      Set fld = .Fields("LCM")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(8) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(8).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(8).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'     High pressure, High temperature  flag
      If Not IsNull(rs_Morning.Fields("HTHP_Flag")) Then
        If rs_Morning.Fields("HTHP_Flag") Then
           chkHTHP.Value = vbChecked
        Else
           chkHTHP.Value = vbUnchecked
        End If
      Else
        chkHTHP.Value = vbUnchecked
      End If
        
'     Solids_pc
      Set fld = .Fields("Solids_pc")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtMudCommon(6) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblMud(6).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblMud(6).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
      txtType = IIf(IsNull(![Type]), "", ![Type])
  
'     HGS
      Set fld = .Fields("HGS_pc_or_ppb")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(3) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblWater(3).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblWater(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
  
'     Water-Based Mud tab
      txtWater(0).Text = IIf(IsNull(![pH]), "", Format(![pH], "0.00"))
      
'     Chlorides
      Set fld = .Fields("Chlorides")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(1).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(7) = cu.Label
      sCap = lblWater(1).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblWater(1).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
         & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
'     KCL_pc
      Set fld = .Fields("KCL_pc")
      X = fld.Value
      txtWater(2).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      
'     HGS_pc_or_ppb
      Set fld = .Fields("HGS_pc_or_ppb")
'      X = fld.Value
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(3).Text = IIf(IsNull(X), "", Format(X, "0.00"))
         
      txtWater(4).Text = IIf(IsNull(!Oil_pc), "", Format(!Oil_pc, "0.00"))
      txtWater(5).Text = IIf(IsNull(!Water_pc), "", Format(!Water_pc, "0.00"))
      
'     Rmf
      Set fld = .Fields("Rmf")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(6).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(6) = cu.Label
      sCap = lblWater(6).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblWater(6).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
         & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
         
'     Rmf_Temp
      Set fld = .Fields("Rmf_Temp")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(7).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      
'     Rm
      Set fld = .Fields("Rm")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(8).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(8) = cu.Label
      sCap = lblWater(7).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblWater(7).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
         & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
'     Rmc_Temp
      Set fld = .Fields("Rm_Temp")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(9).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      
'     Rmc
      Set fld = .Fields("Rmc")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(10).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      UnitLabels(10) = cu.Label
      sCap = lblWater(8).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblWater(8).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
         & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      
'     Rm_Temp
      Set fld = .Fields("Rmc_Temp")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtWater(11).Text = IIf(IsNull(X), "", Format(X, "0.00"))
      
  
'     Change to Oil-based Mud tab
'
'     Electrical_Stability
      Set fld = .Fields("Electrical_Stability")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(0) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(0).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(0).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
        
      txtOil(1) = IIf(IsNull(!Ester_Water_Ratio), "", !Ester_Water_Ratio)
           
'     Water_Phase_Sal
      Set fld = .Fields("Water_Phase_Sal")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(2) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(2).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(2).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
           
'     WP_CaCl2
      Set fld = .Fields("WP_CaCl2")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(3) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(3).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
      'ARS-20130122
      lblOil(5).Caption = lblOil(3).Caption
      txtCaCl2.Text = txtOil(3).Text
        
'     Hot_Mud_Weight
      Set fld = .Fields("Hot_Mud_Weight")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(4) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(4).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(4).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'     Alkallinity
      Set fld = .Fields("Alkalinity")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(6) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(6).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(6).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
'     Lime
      Set fld = .Fields("Lime")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(7) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(7).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(7).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
          
'     NaCl
      Set fld = .Fields("NaCl")
      X = cu.getX(stbl, fld.Name, fld.Value)
      txtOil(8) = IIf(IsNull(X), "", Format(X, "0.00"))
      sCap = lblOil(8).Caption
      If InStr(sCap, "(x)") > 0 Then _
        lblOil(8).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
          & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
          
          
      If IsNull(.Fields("Actual_Midnite")) Then
         chkActualMidnite.Value = 0
      Else
         If (.Fields("Actual_Midnite")) Then
            chkActualMidnite.Value = 1
         Else
            chkActualMidnite.Value = 0
         End If
      End If
      
      If IsNull(.Fields("Actual_6AM")) Then
         chkActual6AM.Value = 0
      Else
         If (.Fields("Actual_6AM")) Then
            chkActual6AM.Value = 1
         Else
            chkActual6AM.Value = 0
         End If
      End If

' Section Data tab (these are memo fields)
      fsize = .Fields("Current_Operation").ActualSize
      If fsize > 0 Then
          txtSection(0) = .Fields("Current_Operation")
      Else
          txtSection(0) = ""
      End If
      
      fsize = .Fields("H24_Summary").ActualSize
      If fsize > 0 Then
          txtSection(1) = .Fields("H24_Summary")
      Else
          txtSection(1) = ""
      End If
      
      fsize = .Fields("H24_Plan").ActualSize
      If fsize > 0 Then
          txtSection(2) = .Fields("H24_Plan")
      Else
          txtSection(2) = ""
      End If
      
      fsize = .Fields("Remarks").ActualSize
      If fsize > 0 Then
          txtSection(3) = .Fields("Remarks")
      Else
          txtSection(3) = ""
      End If
      
      fsize = .Fields("Calcimetry").ActualSize
      If fsize > 0 Then
          txtSection(4) = .Fields("Calcimetry")
      Else
          txtSection(4) = ""
      End If
      
      fsize = .Fields("Sample_Data").ActualSize
      If fsize > 0 Then
          txtSection(5) = .Fields("Sample_Data")
      Else
          txtSection(5) = ""
      End If
      
      fsize = .Fields("MWD_Data").ActualSize
      If fsize > 0 Then
          txtSection(6) = .Fields("MWD_Data")
      Else
          txtSection(6) = ""
      End If

      fsize = .Fields("Mudlogging").ActualSize
      If fsize > 0 Then
          txtSection(7) = .Fields("Mudlogging")
      Else
          txtSection(7) = ""
      End If
      
      fsize = .Fields("Formation_Pressure").ActualSize
          If fsize > 0 Then
      txtSection(8) = .Fields("Formation_Pressure")
      Else
          txtSection(8) = ""
      End If
      
      fsize = .Fields("Wireline_Data").ActualSize
      If fsize > 0 Then
          txtSection(9) = .Fields("Wireline_Data")
      Else
          txtSection(9) = ""
      End If
      
      fsize = .Fields("Biostratigraphy").ActualSize
      If fsize > 0 Then
          txtSection(10) = .Fields("Biostratigraphy")
      Else
          txtSection(10) = ""
      End If

    End With
    
' set security update options
  For i = 0 To 9
    txtMorning(i).Locked = Not bWriteOK
    txtMorning(i).BackColor = lBackColour
    txtSection(i).Locked = Not bWriteOK
    txtSection(i).BackColor = lBackColour
  Next
  
  For i = 0 To 6
    txtMudCommon(i).Locked = Not bWriteOK
    txtMudCommon(i).BackColor = lBackColour
  Next
  
  For i = 0 To 5
    txtWater(i).Locked = Not bWriteOK
    txtWater(i).BackColor = lBackColour
  Next
  
  For i = 0 To 4
    txtOil(i).Locked = Not bWriteOK
    txtOil(i).BackColor = lBackColour
  Next
  
  txtPreviousDepth.Locked = Not bWriteOK
  txtPreviousTVDDepth.Locked = Not bWriteOK
  txtPreviousDepth.BackColor = lBackColour
  txtPreviousTVDDepth.BackColor = lBackColour
  txtReportNo.Locked = Not bWriteOK
  txtReportNo.BackColor = lBackColour
  txtLastSurveyDepth.Locked = Not bWriteOK
  txtLastSurveyDepth.BackColor = lBackColour
  txtInclination.Locked = Not bWriteOK
  txtInclination.BackColor = lBackColour
  txtAzimuth.Locked = Not bWriteOK
  txtAzimuth.BackColor = lBackColour
'  mxtxDailyCost.Enabled = bWriteOK
'  mxtxDailyCost.BackColor = lBackColour

  mxtxDailyCost.Enabled = Not bWriteOK
  mxtxDailyTotalCost.Enabled = bWriteOK
  mxtxDailyTotalCost.BackColor = lBackColour
  
  chkRiserless.Enabled = bWriteOK
  chkLithology.Enabled = bWriteOK
  chkGas.Enabled = bWriteOK
  
  chkHTHP.Enabled = bWriteOK
  
  For i = 3 To 9
    chkSection(i).Enabled = bWriteOK
  Next
  
   tbrInterpolateMidnight.Buttons(1).Enabled = bWriteOK
   tbrInterpolatePrevious.Buttons(1).Enabled = bWriteOK
   tbrInterpolateSixAM.Buttons(1).Enabled = bWriteOK
   tbrSurvey.Buttons(1).Enabled = bWriteOK
   
Dim rsPrevLag As ADODB.Recordset
Dim bmMorning

    Set rsPrevLag = New ADODB.Recordset
    Set rsPrevLag = rs_Morning.Clone
    bmMorning = rs_Morning.Bookmark
    rsPrevLag.Bookmark = bmMorning
    On Error Resume Next
    rsPrevLag.MovePrevious
    On Error GoTo err_handler
    If Not rsPrevLag.BOF Then
        'rsClone.MovePrevious
        'If Not rsClone.BOF Then
      Set fld = rsPrevLag.Fields("Lag_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      'txtMorning(2) = IIf(IsNull(X), "", Format(X, "0.0"))
PreviousLagDepth = IIf(IsNull(X), 0, Format(X, "0.0"))
        
    End If
    
exit_sub:
   ReleaseObject rsPrevLag
    Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".LoadFields"
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
    
End Sub


Private Function FixedLength(d As Variant, L As Integer) As String

    If IsNull(d) Then
        FixedLength = Space(L)
    Else
        FixedLength = Left$(Format(d, "General Number"), L)
        If Len(FixedLength) < L Then
            FixedLength = FixedLength & Space(L - Len(FixedLength))
        End If
    End If
    
End Function

Private Function StripQuotes(s As String)
    Dim i As Integer
    
    StripQuotes = ""
    For i = 1 To Len(s)
        If (Mid$(s, i, 1) <> "'") Then
            StripQuotes = StripQuotes + Mid$(s, i, 1)
        End If
    Next i
        
End Function
Private Function ValidateHeaderTab() As Boolean

    Dim sValidate As String
    Dim sCriteria As String
    Dim i As Integer
    Dim sNAmes As Variant

    
    sNAmes = Array("Midnight_Depth", "Six_am_Depth", _
                    "Lag_Depth", "Pore_Pressure", _
                    "Dxc Trend", "ECD_TD", "ECD_Shoe", _
                    "Midnight TVD", "Current_TVD", _
                    "Bit_Size")
    
    ' Validates the fields on the Header Tab
    sValidate = ""
    ValidateHeaderTab = False
    If Len(txtReportNo) = 0 Then
      sValidate = "Report No " & VMANDATORY
      Call MoveToTextBox(txtReportNo)
      GoTo ValidationError
    ElseIf Not (IsValidDouble(txtReportNo)) Then
      sValidate = "Report No " & VNOTDOUBLE
      Call MoveToTextBox(txtReportNo)
      GoTo ValidationError
    End If
    If Len(txtDailyCost) > 0 Then
        If Not (IsValidDouble(txtDailyCost.Text)) Then
                sValidate = sNAmes(i) & VNOTDOUBLE
                Call MoveToTextBox(txtMorning(i))
                GoTo ValidationError
        End If
    Else
        txtDailyCost.Text = "0.00"
    End If
    
    ' Fields (0-3,5-9) are doubles
    For i = 0 To 3
        If Not (IsValidDouble(txtMorning(i).Text)) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtMorning(i))
            GoTo ValidationError
       ' ElseIf Len(txtMorning(i).Text) = 0 Then
       '     txtMorning(i).Text = 0
        End If
    Next i
    For i = 5 To 9
        If Not (IsValidDouble(txtMorning(i).Text)) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtMorning(i))
            GoTo ValidationError
      '  ElseIf Len(txtMorning(i).Text) = 0 Then
      '      txtMorning(i).Text = 0
        End If
    Next i
    
    'Check Survey Info is Double
    If Not (IsValidDouble(txtLastSurveyDepth.Text)) Then
        sValidate = "Survey_Depth " & VNOTDOUBLE
        Call MoveToTextBox(txtLastSurveyDepth)
        GoTo ValidationError
   ' ElseIf Len(txtLastSurveyDepth.Text) = 0 Then
   '         txtLastSurveyDepth.Text = 0
    End If


    If Not (IsValidDouble(txtInclination.Text)) Then
        sValidate = "Inclination " & VNOTDOUBLE
        Call MoveToTextBox(txtInclination)
        GoTo ValidationError
   ' ElseIf Len(txtInclination.Text) = 0 Then
   '         txtInclination.Text = 0
    End If

    If Not (IsValidDouble(txtAzimuth.Text)) Then
        sValidate = "Azimuth " & VNOTDOUBLE
        Call MoveToTextBox(txtAzimuth)
        GoTo ValidationError
   ' ElseIf Len(txtAzimuth.Text) = 0 Then
   '         txtAzimuth.Text = 0
    End If
    
    If Not (IsValidDouble(mxtxDailyTotalCost.Text)) Then
        sValidate = "Daily Total Cost " & VNOTDOUBLE
        Call MoveToTextBox(mxtxDailyTotalCost)
        GoTo ValidationError
    End If
    
    
    
    If val(mxtxDailyCost.Text) < 0 Then
        sValidate = "Daily Cost value must be greater than 0 "
        Call MoveToTextBox(mxtxDailyCost)
        GoTo ValidationError
    End If
    
    ValidateHeaderTab = False
Exit Function
    

ValidationError:
    ' A validation error has occurred
    DoValidation = False
    tabMorning.Tab = 0 ' header tab
    MsgBox (VERRORMSG & sValidate)
    ValidateHeaderTab = True
    DoValidation = True
    
End Function
Private Function ValidateMudTab() As Boolean

    Dim sValidate As String
    Dim i As Integer
    Dim sNAmes As Variant
    sNAmes = Array("Mud_Type", "Mud_Weight", "Funnel Viscosity", _
                    "PV", "YP", "Fluid_Loss", _
                     "Solids_pc")
    
    
    ' Validates the fields on the Mud Tab
    sValidate = ""
    ValidateMudTab = False
    If tabMud.Tab = 0 Then
        txtType.Text = "W"
    Else
        txtType.Text = "O"
    End If
    ' First the common fields (0-5)

    ' All fields are doubles
    For i = 1 To 6
        If Not (IsValidDouble(txtMudCommon(i).Text)) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtMudCommon(i))
            GoTo ValidationError
    '    ElseIf Len(txtMudCommon(i).Text) = 0 Then
            'txtMudCommon(i).Text = 0
        End If
    Next i
    
                   
    ' Now, check the Oil/Water fields (as necessary)
    If (txtType = "W") Then
        sNAmes = Array("pH", "Chlorides", _
                    "KCL_pc", "HGS_pc_or_ppb", _
                    "Oil_pc", "Water_pc")
        ' Test water fields (all are mandatory and double)
        For i = 0 To 5
            If Not (IsValidDouble(txtWater(i).Text)) Then
                sValidate = sNAmes(i) & VNOTDOUBLE
                Call MoveToTextBox(txtWater(i))
                GoTo ValidationError
    '        ElseIf Len(txtWater(i).Text) = 0 Then
    '           txtWater(i).Text = 0
            End If
        Next i
       
    ElseIf (txtType = "O") Then
        sNAmes = Array("Electrical_Stability", "Ester_Water_Ratio", _
                    "Water_Phase_Sal.", "WP_CaCl2", _
                    "Hot_Mud_Weight")
      ' Test Oil fields (all are mandatory and double
      'except ester/water is text
        For i = 0 To 4
          If i <> 1 Then
            If Not (IsValidDouble(txtOil(i).Text)) Then
                sValidate = sNAmes(i) & VNOTDOUBLE
                Call MoveToTextBox(txtOil(i))
                GoTo ValidationError
            End If
          End If
        Next i
    End If
 
    ValidateMudTab = False
Exit Function
    

ValidationError:
    ' A validation error has occurred
    DoValidation = False
    tabMorning.Tab = 1 ' Mud tab
    MsgBox (VERRORMSG & sValidate)
    ValidateMudTab = True
    DoValidation = True
End Function
Private Sub btnCalcimetry_Click()

  Dim bError As Boolean
  
  On Error GoTo err_handler
  
  
  DoUpdate
  lCurrentReport = rs_Morning![mrAuto]
  ShowStatus "Loading Calcimetry Form..."
  Screen.MousePointer = vbHourglass
  Load frmCalcimetry
  frmCalcimetry.dDate = dDate
  ShowStatus "Ready"
  Screen.MousePointer = vbDefault
  frmCalcimetry.Show vbModal
  

exit_sub:
    ReleaseObject frmCalcimetry
    Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnCalcimetry_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub btnCalcimetry_GotFocus()
lblHelp.Caption = btnCalcimetry.Tag
End Sub

Private Sub btnCalcimetry_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnCalcimetry.Tag
End Sub





Private Sub btnBiostratigraphy_Click()

  Dim bError As Boolean
  
  On Error GoTo err_handler
  
  
  DoUpdate
  lCurrentReport = rs_Morning![mrAuto]
  ShowStatus "Loading Biostratigraphy Form..."
  Screen.MousePointer = vbHourglass
  Load frmBiostratigraphy
  frmBiostratigraphy.dDate = dDate
  ShowStatus "Ready"
  Screen.MousePointer = vbDefault
  frmBiostratigraphy.Show vbModal
  

exit_sub:
    ReleaseObject frmBiostratigraphy
    Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnBiostratigraphy_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub btnBiostratigraphy_GotFocus()
lblHelp.Caption = btnBiostratigraphy.Tag
End Sub

Private Sub btnBiostratigraphy_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnBiostratigraphy.Tag
End Sub

Private Sub btnCancel_Click()

Dim bInTrans As Boolean
Dim i As Integer
Dim sMsg As String
Dim sErr As String
Dim lErr As Long

On Error GoTo err_handler
'ThisModule = Me.Name & ".btnCancel_Click"


' Delete this morning report record, plus any
' associated Intervals and Gases
sMsg = "This action will delete all Intervals associated with this report." & vbCr _
     & "    1. Lithology Intervals. " & vbCrLf _
     & "    2. Gas Intervals. " & vbCrLf _
     & "    3. Hydrocarbon Show Intervals. " & vbCrLf _
     & "    4. Calcimetry Intervals. " & vbCrLf _
     & "    5. Biostratigraphy Intervals. " & vbCrLf _
     & " " & vbCrLf _
     & "Continue?"
i = MsgBox(sMsg, vbYesNo + vbExclamation, "Cancel Daily Geological Report")
If i = vbYes Then
    
   RWEB_Open
   cnRweb.BeginTrans
   bInTrans = True
      If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
         NavDeleteForeignKey "Morning_Report_Table", rs_Morning.Fields("MRAuto").Value, 0, False, False
      End If
    
   Set rs_Morning.ActiveConnection = cnRweb
    
   rs_Morning.Delete
   
   cnRweb.CommitTrans
   rs_Morning.UpdateBatch
   bInTrans = False
   
   Set rs_Morning.ActiveConnection = Nothing
   RWEB_Close
    
    Unload Me
    Exit Sub
End If

exit_sub:
   Set rs_Morning.ActiveConnection = Nothing
   RWEB_Close
   Exit Sub
  
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   If bInTrans Then
      cnRweb.RollbackTrans
      bInTrans = False
   End If
   
   LogError lErr, sErr, Me.Name & ".btnCancel_Click()"
   Resume exit_sub
  
End Sub

Private Sub btnCancel_GotFocus()
lblHelp.Caption = btnCancel.Tag
End Sub

Private Sub btnCancel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnCancel.Tag
End Sub

Private Sub btnCurrent_Click()


    Dim bError As Boolean
    Dim ctlTextBox As Variant
    Dim dThisDate As Date
    Dim rsClone As ADODB.Recordset
    Dim X As Variant
    
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnCurrent_Click"
    
    DoUpdate
    
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    rsClone.Bookmark = bmCurrentReport
    On Error Resume Next
    rsClone.MovePrevious
    On Error GoTo err_handler
    If Not rsClone.BOF Then

'    ' Midnight_Depth
'      Set fld = rsClone.Fields("Midnight_Depth")
'      X = cu.getX(stbl, fld.Name, fld.Value)
'      txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'
'    ' Midnight_TVDRT
'      Set fld = rsClone.Fields("Midnight_TVDRT")
'      X = cu.getX(stbl, fld.Name, fld.Value)
'      txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
         If Not b6AM Then
            ' Midnight_Depth
            Set fld = rsClone.Fields("Midnight_Depth")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            'txtMorning(1).Text = IIf(IsNull(X), "", Format(X, "0.0"))
            
            ' Midnight_TVDRT
            Set fld = rsClone.Fields("Midnight_TVDRT")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            'txtMorning(8).Text = IIf(IsNull(X), "", Format(X, "0.0"))
         Else
            ' Midnight_Depth
            Set fld = rsClone.Fields("Six_am_Depth")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            'txtMorning(1).Text = IIf(IsNull(X), "", Format(X, "0.0"))
            
            ' Midnight_TVDRT
            Set fld = rsClone.Fields("Current_TVD")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            'txtMorning(8).Text = IIf(IsNull(X), "", Format(X, "0.0"))
         End If
      
    Else
    ' ## BUG if you are at BOF you can't do this ##
    '    txtPreviousDepth.Text = rsClone.Fields("Midnight_Depth").Value
    '    txtPreviousTVDDepth.Text = rsClone.Fields("Midnight_TVDRT").Value
    End If
    Set rsClone = Nothing
    rs_Morning.Bookmark = bmCurrentReport
    lCurrentReport = rs_Morning![mrAuto]
    LoadFields
    btnPrevious.Enabled = bPrevious
    btnNext.Enabled = bLast
    DaysFromSpud
    If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
      If bNewDate Then
          btnCancel.Visible = True
      Else
          btnCancel.Visible = False
      End If
      For Each ctlTextBox In frmMorning.Controls
          If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
              If ctlTextBox.Name = "txtDate" Or _
                          ctlTextBox.Name = "txtDayLocation" Or _
                          ctlTextBox.Name = "txtDaySpud" Or _
                          ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                  ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
              Else
                  ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
              End If
          End If
      Next
    Else
      btnCancel.Visible = False
      For Each ctlTextBox In frmMorning.Controls
          If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
              If ctlTextBox.Name = "txtDate" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Or _
                      ctlTextBox.Name = "txtDayLocation" Or _
                      ctlTextBox.Name = "txtDaySpud" Or _
                      ctlTextBox.Name = "txtInfo" Then
                  ctlTextBox.backcolour = NOEDIT_BACKCOLOUR '&HC0C0C0
              Else
                  ctlTextBox.BackColor = &H80FFFF
              End If
          End If
      Next
    End If
    dThisDate = rs_Morning.Fields("Report_Date").Value
    lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
    'calDates.Value = dThisDate
    mvCalDates.Value = dThisDate
    frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
                        & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
                        & " for the " & rs_Morning.Fields("Report_Date").Value
     
    ControlsChanged Me, False
    

exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
  
End Sub

Private Sub btnCurrent_GotFocus()
lblHelp.Caption = btnCurrent.Tag
End Sub

Private Sub btnCurrent_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnCurrent.Tag
End Sub

Private Sub btnFirst_Click()

Dim bError As Boolean
Dim bmMorning As Variant
Dim bmClone As Variant
Dim ctlTextBox As Variant
Dim dThisDate As Date
Dim rsClone As ADODB.Recordset
Dim flagMessage As Boolean

On Error GoTo err_handler
ThisModule = Me.Name & ".btnFirst_Click"

   flagMessage = True
   
   If ValidateAwal(flagMessage) = False Then
      If Not flagMessage Then
         Exit Sub
      Else
         Unload Me
         Exit Sub
      End If
   End If

    DoUpdate
    
    
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    rsClone.MoveFirst
    If Not rsClone.BOF Then
        txtPreviousDepth.Text = 0
        txtPreviousTVDDepth.Text = 0
    End If
    Set rsClone = Nothing
    rs_Morning.MoveFirst
    lCurrentReport = rs_Morning![mrAuto]
    LoadFields
    DaysFromSpud
    btnPrevious.Enabled = False
    btnNext.Enabled = True
    If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
        If bNewDate Then
            btnCancel.Visible = True
        Else
            btnCancel.Visible = False
        End If
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                            ctlTextBox.Name = "txtDayLocation" Or _
                            ctlTextBox.Name = "txtDaySpud" Or _
                            ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
                End If
            End If
        Next
    Else
        btnCancel.Visible = False
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                        ctlTextBox.Name = "txtDayLocation" Or _
                        ctlTextBox.Name = "txtDaySpud" Or _
                        ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = &H80FFFF
                End If
            End If
        Next
    End If
    dThisDate = rs_Morning.Fields("Report_Date").Value
    lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
    'calDates.Value = dThisDate
    mvCalDates.Value = dThisDate
    frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
                        & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
                        & " for the " & rs_Morning.Fields("Report_Date").Value
                        
    ControlsChanged Me, False

exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
  End Sub

Private Sub btnFirst_GotFocus()
lblHelp.Caption = btnFirst.Tag
End Sub

Private Sub btnFirst_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnFirst.Tag
End Sub

Private Sub btnGas_Click()
Dim bError As Boolean
    
    On Error GoTo err_handler
    
    DoUpdate
    lCurrentReport = rs_Morning![mrAuto]
    ShowStatus "Loading Gas Data Form..."
    Screen.MousePointer = vbHourglass
    Load frmGas
    frmGas.dDate = dDate
    ShowStatus "Ready"
    Screen.MousePointer = vbDefault
    frmGas.Show vbModal
    
exit_sub:
    ShowStatus "Ready"
    Screen.MousePointer = vbDefault
    ReleaseObject frmGas
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".btnGas_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub btnGas_GotFocus()
    lblHelp.Caption = btnGas.Tag
End Sub


Private Sub btnGas_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = btnGas.Tag
End Sub


Private Sub btnIntervals_Click()
Dim bError As Boolean
    
    On Error GoTo err_handler
    
    DoUpdate
    lCurrentReport = rs_Morning![mrAuto]
    dReportNumber = rs_Morning!Report_Number
    ShowStatus "Loading Interval data Form..."
    Screen.MousePointer = vbHourglass
    Load frmInterval
    frmInterval.dDate = dDate
    ShowStatus "Ready"
    Screen.MousePointer = vbDefault
    frmInterval.Show vbModal
     
exit_sub:
    ShowStatus "Ready"
    Screen.MousePointer = vbDefault
    ReleaseObject frmInterval
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnIntervals_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub btnIntervals_GotFocus()
    lblHelp.Caption = btnIntervals.Tag
End Sub


Private Sub btnIntervals_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = btnIntervals.Tag
End Sub


Private Sub btnLast_Click()
Dim bError As Boolean
Dim ctlTextBox As Variant
Dim dThisDate As Date
Dim rsClone As ADODB.Recordset
Dim X As Variant
Dim flagMessage As Boolean

    On Error GoTo err_handler
   flagMessage = True
   If ValidateAwal(flagMessage) = False Then
      If Not flagMessage Then
         Exit Sub
      Else
         Unload Me
         Exit Sub
      End If
   End If

    DoUpdate
    
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    rsClone.MoveLast
    On Error Resume Next
    rsClone.MovePrevious
    On Error GoTo err_handler
    If Not rsClone.BOF Then
 
'    ' Midnight_Depth
'      Set fld = rsClone.Fields("Midnight_Depth")
'      X = cu.getX(stbl, fld.Name, fld.Value)
'      txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'
'    ' Midnight_TVDRT
'      Set fld = rsClone.Fields("Midnight_TVDRT")
'      X = cu.getX(stbl, fld.Name, fld.Value)
'      txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
         If Not b6AM Then
            ' Midnight_Depth
            Set fld = rsClone.Fields("Midnight_Depth")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            
            ' Midnight_TVDRT
            Set fld = rsClone.Fields("Midnight_TVDRT")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
         Else
            ' Midnight_Depth
            Set fld = rsClone.Fields("Six_am_Depth")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            
            ' Midnight_TVDRT
            Set fld = rsClone.Fields("Current_TVD")
            X = cu.getX(stbl, fld.Name, fld.Value)
            txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
         End If
      
    Else
        txtPreviousDepth.Text = 0
        txtPreviousTVDDepth.Text = 0
    End If
    Set rsClone = Nothing
    rs_Morning.MoveLast
    lCurrentReport = rs_Morning![mrAuto]
    LoadFields
    DaysFromSpud
    btnPrevious.Enabled = True
    btnNext.Enabled = False
    If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
        If bNewDate Then
            btnCancel.Visible = True
        Else
            btnCancel.Visible = False
        End If
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                            ctlTextBox.Name = "txtDayLocation" Or _
                            ctlTextBox.Name = "txtDaySpud" Or _
                            ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
                End If
            End If
        Next
    Else
        btnCancel.Visible = False
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                        ctlTextBox.Name = "txtDayLocation" Or _
                        ctlTextBox.Name = "txtDaySpud" Or _
                        ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = &H80FFFF
                End If
            End If
        Next
    End If
    dThisDate = rs_Morning.Fields("Report_Date").Value
    lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
    'calDates.Value = dThisDate
    mvCalDates.Value = dThisDate
    frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
                        & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
                        & " for the " & rs_Morning.Fields("Report_Date").Value

    ControlsChanged Me, False
    
exit_sub:
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnLast_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub btnLast_GotFocus()
lblHelp.Caption = btnLast.Tag
End Sub

Private Sub btnLast_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnLast.Tag
End Sub

Private Sub btnLogging_Click()

'Dim retVal As Integer
'This Button initialises the frmDGRSuiteSelect form by firstly
'checking that a logging suite exists, if so the form is loaded.
'Once loaded the user can select the logging suite to use for the
'DGR report.
    
  
  
  
  On Error GoTo err_handler
  
  DoUpdate
  ShowStatus "Loading Logging Data Form..."
  Screen.MousePointer = vbHourglass
  Load frmDGRSuiteSelect
  ShowStatus "Ready"
  Screen.MousePointer = vbDefault
  frmDGRSuiteSelect.Show vbModal
   
  

exit_sub:
    Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnLogging_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub btnNext_Click()


Dim bError As Boolean
Dim rsClone As ADODB.Recordset
Dim bmMorning As Variant
Dim bmClone As Variant
Dim ctlTextBox As Variant
Dim dThisDate As Date
Dim X As Variant
Dim flagMessage As Boolean

On Error GoTo err_handler
ThisModule = Me.Name & ".btnNext_Click"

   If txtMorning(1).Text = "" Then
      MsgBox "Survey data wont be available since there is no 6AM depth for this report", vbInformation + vbOKOnly, ""
   End If
   
   flagMessage = True
   If ValidateAwal(flagMessage) = False Then
      If Not flagMessage Then
         Exit Sub
      Else
         Unload Me
         Exit Sub
      End If
   End If
   
    DoUpdate
    
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    bmMorning = rs_Morning.Bookmark
    rsClone.Bookmark = bmMorning

'  ' Midnight_Depth
'    Set fld = rsClone.Fields("Midnight_Depth")
'    X = cu.getX(stbl, fld.Name, fld.Value)
'    txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'
'  ' Midnight_TVDRT
'    Set fld = rsClone.Fields("Midnight_TVDRT")
'    X = cu.getX(stbl, fld.Name, fld.Value)
'    txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
      If Not b6AM Then
         ' Midnight_Depth
         Set fld = rsClone.Fields("Midnight_Depth")
         X = cu.getX(stbl, fld.Name, fld.Value)
         txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
         
         ' Midnight_TVDRT
         Set fld = rsClone.Fields("Midnight_TVDRT")
         X = cu.getX(stbl, fld.Name, fld.Value)
         txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
      Else
         ' Midnight_Depth
         Set fld = rsClone.Fields("Six_am_Depth")
         X = cu.getX(stbl, fld.Name, fld.Value)
         txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
         
         ' Midnight_TVDRT
         Set fld = rsClone.Fields("Current_TVD")
         X = cu.getX(stbl, fld.Name, fld.Value)
         txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
      End If
      
    rsClone.MoveNext
    If Not rsClone.EOF Then
        rsClone.MoveNext
    Else
        btnNext.Enabled = False
    End If
    If rsClone.EOF Then
        btnNext.Enabled = False
        btnPrevious.Enabled = True
    Else
        btnNext.Enabled = True
        btnPrevious.Enabled = True
    End If
    On Error GoTo err_handler
    rsClone.MovePrevious
    bmClone = rsClone.Bookmark
    rs_Morning.Bookmark = bmClone
    lCurrentReport = rs_Morning![mrAuto]
    LoadFields
    DaysFromSpud
    Set rsClone = Nothing
    If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
        If bNewDate Then
            btnCancel.Visible = True
        Else
            btnCancel.Visible = False
        End If
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                            ctlTextBox.Name = "txtDayLocation" Or _
                            ctlTextBox.Name = "txtDaySpud" Or _
                            ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
                End If
            End If
        Next
    Else
        btnCancel.Visible = False
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                        ctlTextBox.Name = "txtDayLocation" Or _
                        ctlTextBox.Name = "txtDaySpud" Or _
                        ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = &H80FFFF
                End If
            End If
        Next
    End If
    
    dThisDate = rs_Morning.Fields("Report_Date").Value
    lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
    'calDates.Value = dThisDate
    mvCalDates.Value = dThisDate
    frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
                        & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
                        & " for the " & rs_Morning.Fields("Report_Date").Value
    
    ControlsChanged Me, False
    
exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
  End Sub

Private Sub btnNext_GotFocus()
lblHelp.Caption = btnNext.Tag

End Sub

Private Sub btnNext_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnNext.Tag
End Sub

Private Sub btnOK_Click()
   Dim flagMessage As Boolean
   If txtMorning(1).Text = "" Then
      MsgBox "Survey data wont be available since there is no 6AM depth for this report", vbInformation + vbOKOnly
   End If
   
   flagMessage = True
   If ValidateAwal(flagMessage) = False Then
      If Not flagMessage Then
         Exit Sub
      Else
         Unload Me
         Exit Sub
      End If
   End If
   
    DoUpdate
    
    
    
    Unload Me
    
exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
  
End Sub

Private Sub btnOK_GotFocus()
lblHelp.Caption = btnOK.Tag
End Sub


Private Sub btnOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnOK.Tag
End Sub


Private Sub btnPreview_Click()

    Dim bError As Boolean
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnPreview_Click"
    
    ' Validate the Header tab
    bError = ValidateHeaderTab()
    ' Validate the Mud tab
    If Not (bError) Then
        bError = ValidateMudTab()
    End If
    
    If Not (bError) Then
        If Not (rs_Morning.EOF) Then
          ' On Error GoTo Errorh
            UpdateMorning
        End If
        Screen.MousePointer = vbHourglass
        ShowStatus ("Preparing Daily Geological Report...")
        'frmMorning.Enabled = False
'x        PrintMorningReport (True)
        'frmMorning.Enabled = True
        'frmMorning.SetFocus
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End If
    
exit_sub:
  Exit Sub

err_handler:
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub


Private Sub btnPreview_GotFocus()
lblHelp.Caption = btnPreview.Tag
End Sub


Private Sub btnPreview_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnPreview.Tag
End Sub

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function


Private Sub btnPreviewSummary_Click()

On Error GoTo err_handler
   
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DGRId=" & LCase(rs_Morning.Fields("MRAuto").Value) & """ ""DefaultReport=Default_DGR.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=DGRReport"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   
exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuReportDailyOps_Click"
   Resume exit_sub
Resume

'Dim sRepFile As String
'Dim bTesting As Boolean
'Dim nCrystalDGR As Long
'
'
'   On Error GoTo ErrorHandler
'
'   bTesting = True
'
'   DoUpdate
'   ShowStatus ("Preparing Daily Report...")
'   Screen.MousePointer = vbHourglass
'
'   nCrystalDGR = CountFileMatch(sDBPath & "\" & "DGR*.rpt")
'
'   sRepFile = "DGR.dot"
'   If Not FileExist(sDBPath & sRepFile) Then
'
'      If FileExist(sDBPath & "DGR_RWEB.dot") Then
'         FileCopy (sDBPath & "DGR_RWEB.dot"), sDBPath & sRepFile
'      Else
'         If (nCrystalDGR = 0) Then
'            MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", vbOKOnly + vbExclamation, "Missing Distribution File"
'            GoTo exit_sub
'         End If
'      End If
'   End If
'
'   WordDGRTemplpate = sRepFile
'
'   'Check if Crystal Reports exist
'   If (nCrystalDGR > 0) Or (CountFileMatch(sDBPath & "\" & "*DGR*.dot") > 1) Then
'
''++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
''   MODIFIED BY PB ON THE 22nd JULY 2005
''   CHEVRON TEXACO MODS
''   REMOVE AFTER TESTING
'   If bTesting Then
'      Load frmRptStyle
'      frmRptStyle.sMRAuto = rs_Morning.fields("MRAuto").value
'      ShowStatus ("")
'      Screen.MousePointer = vbDefault
'      frmRptStyle.Show vbModal
'
'      DoEvents
'
'      If frmRptStyle.PrintWordDGR = True Then
'         WordDGRTemplpate = frmRptStyle.PrintWordDGRTemplate
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Preparing Daily Report...")
'         frmMorning.Command1.value = True
'      Else
'         GoTo exit_sub
'      End If
'   End If
''+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'Else
'   'just print the standard DGR.dot
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Preparing Daily Report...")
'   frmMorning.Command1.value = True
'End If
'
'
'exit_sub:
'   ReleaseObject frmRptStyle
'   ShowStatus ("Ready")
'   Screen.MousePointer = vbDefault
'
'   Exit Sub
'
'ErrorHandler:
'
'   MsgBox Err.Description, vbCritical
    
End Sub


Private Sub btnPreviewTops_Click()
Dim sRepFile As String
    
    Dim bError As Boolean
    
    On Error GoTo err_handler
    
        DoUpdate
        sRepFile = "tops.rpt"
        If Not FileExist(sDBPath & sRepFile) Then
            MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
                vbOKOnly + vbExclamation, "Missing Distribution File"
            GoTo exit_sub
        End If
        
    
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Formation Tops output device...")
        'crReports.DataSource = ""
'x        crReports.DiscardSavedData = True
        Load frmFormationTops
        
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
        frmFormationTops.Show 1
        
        Unload frmFormationTops
         
    
    
exit_sub:
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".btnPreviewTops_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub

Private Sub btnPreviewTops_GotFocus()
lblHelp.Caption = btnPreviewTops.Tag
End Sub

Private Sub btnPreviewTops_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnPreviewTops.Tag
End Sub

Private Sub btnPrevious_Click()


Dim bError As Boolean
Dim rsClone As ADODB.Recordset
Dim bmMorning As Variant
Dim bmClone As Variant
Dim ctlTextBox As Variant
Dim dThisDate As Date
Dim X As Variant
Dim flagMessage As Boolean

On Error GoTo err_handler
ThisModule = Me.Name & ".btnPrevious_Click"

   If txtMorning(1).Text = "" Then
      MsgBox "Survey data wont be available since there is no 6AM depth for this report", vbInformation + vbOKOnly, ""
   End If
   
   flagMessage = True
   If ValidateAwal(flagMessage) = False Then
      If Not flagMessage Then
         Exit Sub
      Else
         Unload Me
         Exit Sub
      End If
   End If
   
    DoUpdate
   
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    bmMorning = rs_Morning.Bookmark
    rsClone.Bookmark = bmMorning
    On Error Resume Next
    rsClone.MovePrevious
    On Error GoTo err_handler
    If Not rsClone.BOF Then
        rsClone.MovePrevious
        If Not rsClone.BOF Then
      
'         ' Midnight_Depth
'           Set fld = rsClone.Fields("Midnight_Depth")
'           X = cu.getX(stbl, fld.Name, fld.Value)
'           txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'
'         ' Midnight_TVDRT
'           Set fld = rsClone.Fields("Midnight_TVDRT")
'           X = cu.getX(stbl, fld.Name, fld.Value)
'           txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            If Not b6AM Then
               ' Midnight_Depth
               Set fld = rsClone.Fields("Midnight_Depth")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               
               ' Midnight_TVDRT
               Set fld = rsClone.Fields("Midnight_TVDRT")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            Else
               ' Midnight_Depth
               Set fld = rsClone.Fields("Six_am_Depth")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               
               ' Midnight_TVDRT
               Set fld = rsClone.Fields("Current_TVD")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            End If
      
        Else
            txtPreviousDepth.Text = 0
            txtPreviousTVDDepth.Text = 0
        End If
    Else
        btnPrevious.Enabled = False
    End If
    If rsClone.BOF Then
        btnNext.Enabled = True
        btnPrevious.Enabled = False
    Else
        btnNext.Enabled = True
        btnPrevious.Enabled = True
    End If
    rsClone.MoveNext
    bmClone = rsClone.Bookmark
    rs_Morning.Bookmark = bmClone
    lCurrentReport = rs_Morning![mrAuto]
    LoadFields
    Set rsClone = Nothing
    DaysFromSpud
    If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
        If bNewDate Then
            btnCancel.Visible = True
        Else
            btnCancel.Visible = False
        End If
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                            ctlTextBox.Name = "txtDayLocation" Or _
                            ctlTextBox.Name = "txtDaySpud" Or _
                            ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
                End If
            End If
        Next
    Else
        btnCancel.Visible = False
        For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                        ctlTextBox.Name = "txtDayLocation" Or _
                        ctlTextBox.Name = "txtDaySpud" Or _
                        ctlTextBox.Name = "txtInfo" Or Left(ctlTextBox.Name, 7) = "txtCTVD" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = &H80FFFF
                End If
            End If
        Next
    End If
    dThisDate = rs_Morning.Fields("Report_Date").Value
    lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
    'calDates.Value = dThisDate
    mvCalDates.Value = dThisDate
    frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
                        & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
                        & " for the " & rs_Morning.Fields("Report_Date").Value

    ControlsChanged Me, False
     
exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub btnPrevious_GotFocus()
lblHelp.Caption = btnPrevious.Tag

End Sub

Private Sub btnPrevious_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnPrevious.Tag
End Sub

Private Sub btnPrint_Click()
'    Dim bForm As Boolean
'    Dim i As Integer
'    Dim sMsg As String
'    Dim bError As Boolean
'
'    On Error GoTo err_handler
'    ThisModule = Me.Name & ".btnPrint_Click"
'
'    ' Validate the Header tab
'    bError = ValidateHeaderTab()
'    ' Validate the Mud tab
'    If Not (bError) Then
'        bError = ValidateMudTab()
'    End If
'
'    If Not (bError) Then
'        If Not (rs_Morning.EOF) Then
'            UpdateMorning
'        End If
'        Screen.MousePointer = vbHourglass
'        ShowStatus ("Loading report selection window...")
'        Load frmReportSelect
'        frmReportSelect.Initialise
'        ShowStatus ("")
'        Screen.MousePointer = vbDefault
'
'        frmReportSelect.Show vbModal
'        If frmReportSelect.RetVal = ok Then
'            If (frmReportSelect.chkSummary.Value = CHECKED) Then
'                Screen.MousePointer = vbHourglass
'                ShowStatus ("Printing Summary Report...")
'               PrintSummaryReport (False)
'               ShowStatus ("")
'               Screen.MousePointer = vbDefault
'            End If
'            If (frmReportSelect.chkDaily.Value = CHECKED) Then
'                Screen.MousePointer = vbHourglass
'                ShowStatus ("Printing Daily Geological Report...")
'                PrintMorningReport (False)
'                ShowStatus ("")
'                Screen.MousePointer = vbDefault
'            End If
'            If (frmReportSelect.chkTops.Value = CHECKED) Then
'                Screen.MousePointer = vbHourglass
'                ShowStatus ("Printing Formation Tops Report...")
'                PrintFormationTops (False)
'                ShowStatus ("")
'                Screen.MousePointer = vbDefault
'            End If
'            frmMorning.Enabled = True
'        End If
'    End If
'        'If DOUNLOAD Then
'        '    Unload frmReportSelect
'        'End If
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
'
End Sub
Private Sub btnPrint_GotFocus()
lblHelp.Caption = btnPrintX.Tag
End Sub

Private Sub btnPrint_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnPrintX.Tag
End Sub

Private Sub btnShows_Click()

  Dim bError As Boolean
  
  On Error GoTo err_handler
  ThisModule = Me.Name & ".btnShows_Click"

    DoUpdate
    ShowStatus "Loading Shows form..."
    Screen.MousePointer = vbHourglass
    lCurrentReport = rs_Morning![mrAuto]
    Load frmShows
    frmShows.dDate = dDate
    ShowStatus "Ready"
    Screen.MousePointer = vbDefault
    frmShows.Show vbModal
  

exit_sub:
    ReleaseObject frmShows
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub btnShows_GotFocus()
lblHelp.Caption = btnShows.Tag
End Sub

Private Sub btnShows_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblHelp.Caption = btnShows.Tag
End Sub

Private Sub XcalDates_Click()

Dim dDateClicked As Date
Dim bError As Boolean
Dim ctlTextBox As Variant
Dim dThisDate As Date
Dim rsClone As ADODB.Recordset
Dim bm As Variant
Dim X As Variant

On Error GoTo err_handler


'dDateClicked = calDates.Value
dDateClicked = mvCalDates.Value

' Validate the Header tab
bError = ValidateHeaderTab()
' Validate the Mud tab
If Not (bError) Then
    bError = ValidateMudTab()
End If
    
If Not (bError) Then
    If Not (rs_Morning.EOF) Then
    'On Error Resume Next
        UpdateMorning
    End If
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    rsClone.Find "Report_Date = #" & Format(dDateClicked, "dd-Mmm-yyyy") & "#"
    If rsClone.EOF Or rsClone.BOF Then
        MsgBox "This Date not in record set, select another.", vbInformation + vbOKOnly, "No Record Found"
       'btnCurrent_Click
        'calDates = rs_Morning![Report_Date]
        mvCalDates = rs_Morning![Report_Date]
        Exit Sub
    Else
        bm = rsClone.Bookmark
        rs_Morning.Bookmark = bm
        LoadFields
        lCurrentReport = rs_Morning![mrAuto]
   '    bm = rs_Morning.Bookmark
   '    rsClone.Bookmark = bm
        On Error Resume Next
        rsClone.MovePrevious
        On Error GoTo err_handler
        If Not rsClone.BOF Then
fixme:
'            txtPreviousDepth.Text = rsClone.Fields("Midnight_Depth").Value
'            txtPreviousTVDDepth.Text = rsClone.Fields("Midnight_TVDRT")
            If Not b6AM Then
               ' Midnight_Depth
               Set fld = rsClone.Fields("Midnight_Depth")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               
               ' Midnight_TVDRT
               Set fld = rsClone.Fields("Midnight_TVDRT")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            Else
               ' Midnight_Depth
               Set fld = rsClone.Fields("Six_am_Depth")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               
               ' Midnight_TVDRT
               Set fld = rsClone.Fields("Current_TVD")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            End If
            
            btnNext.Enabled = True
            btnPrevious.Enabled = True
        Else
            btnNext.Enabled = True
            btnPrevious.Enabled = False
            txtPreviousDepth.Text = 0
            txtPreviousTVDDepth.Text = 0
        End If
        Set rsClone = Nothing
            
        DaysFromSpud
        If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
          If bNewDate Then
            btnCancel.Visible = True
          Else
            btnCancel.Visible = False
          End If
          For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                            ctlTextBox.Name = "txtDayLocation" Or _
                            ctlTextBox.Name = "txtDaySpud" Or _
                            ctlTextBox.Name = "txtInfo" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR) 'vbWhite
                End If
            End If
          Next
        Else
          btnCancel.Visible = False
          For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                        ctlTextBox.Name = "txtDayLocation" Or _
                        ctlTextBox.Name = "txtDaySpud" Or _
                        ctlTextBox.Name = "txtInfo" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = &H80FFFF
                End If
            End If
          Next
        End If
        dThisDate = rs_Morning.Fields("Report_Date").Value
        lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
        'calDates.Value = dThisDate
        mvCalDates.Value = dThisDate
        frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
          & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
          & " for the " & rs_Morning.Fields("Report_Date").Value
    
    End If
  
End If
  

exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".calDates_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub XcalDates_GotFocus()
'lblHelp.Caption = calDates.Tag
lblHelp.Caption = mvCalDates.Tag
End Sub

Private Sub cmdWellDiary_Click()
'AS-20150820
Dim dDate As Date
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Well Diary for " & Trim(Current.Well.Name) & "...")
    Load frmWellDiary
    
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmWellDiary.Show vbModal, Me
    ShowStatus ("")
End Sub

Private Sub Command1_Click()

'get data off form
Dim strDate As String
Dim ReportNo As String
Dim SpudDate As Variant
Dim dfs As Double
Dim Rig As String
Dim MidnightDepthMDRT As String
Dim MidnightDepthTVDRT As String
Dim SixAMDepthMDRT As String
Dim SixAMDepthTVDRT As String

Dim LagDepth As String
Dim PreviousMidnightDepth As String
Dim PreviousSixAMDepth As String

Dim Progress As String
Dim WaterDepth As String
Dim GLElevation As String
Dim RT As String
Dim BitDiameter As String
Dim LastCasing As String
Dim FITTestType As String
Dim FIT As String
Dim FITVal As Single
Dim FITDepth As String
Dim MudWeight As String
Dim ECDTD As String
Dim MudType As String
Dim Chlorides As String
Dim PorePressure As String
Dim DXC As String
Dim LastSurveyDepth As String
Dim Inclination As String
Dim Azimuth As String
Dim Summary As String
Dim Plan As String
Dim CurrentOps As String
Dim CurrentDate As String
Dim Lithology() As String
Dim Lithology1() As String
Dim Lithology2() As String
Dim Lithology3() As String
Dim Lithology4() As String
Dim LithologyCount As Integer
Dim NoLithology As String
Dim Shows() As String
Dim ShowsCount As Long
Dim GasType() As String
Dim GasCount As Long
Dim Q As Integer
Dim CalcimetryCount As Long
Dim CalcimetryData As Variant
Dim BiostratigraphyCount As Long
Dim BiostratigraphyData As Variant
Dim MudData As Variant
Dim RunData As Variant
Dim GeoCount As Long
Dim GeoData As String
Dim WirelineRemarks As String
Dim LoggingComments As String
'Dim dbDummy As DAO.Database
Dim rcSet As ADODB.Recordset
Dim sParentFilter As String
Dim sSql As String
Dim lDateDiff As Long
Dim i As Integer
Dim iMudCount As Long
Dim iRunCount As Integer
Dim icount As Long
Dim sMsg As String
Dim GasData As Variant
Dim X As Variant, X2 As Variant
Dim fld As ADODB.Field
Dim Y As Integer

Dim lErrNo As Long
Dim sErrDesc As String

Dim bFoundCasing As Boolean
Dim dtCasingDate As Date
Dim dtReportDate As Date
Dim bIsFirstGeologist As Boolean
Dim nGasRows As Long


On Error GoTo err_handler


If Not IsNull(rs_Well.Fields("Spud_Date")) Then
    SpudDate = Format(rs_Well.Fields("Spud_Date").Value, _
      "dd-Mmm-yyyy hh:mm") & " Hours"
End If
dfs = Format(txtDaySpud.Text, "###0.0")
If Not IsNull(rs_Well.Fields("Rig_Name").Value) Then
    Rig = Trim(rs_Well.Fields("Rig_Name").Value)
End If
strDate = Format(txtDate.Text, "dd mmmm yyyy")
If Not b6AM Then
   CurrentDate = CStr(Format((CDate(txtDate.Text) + 1), "dd-Mmm-yyyy"))
Else
   CurrentDate = CStr(Format(CDate(txtDate.Text), "dd-Mmm-yyyy"))
End If

ReportNo = txtReportNo.Text
MidnightDepthMDRT = Format(txtMorning(0).Text, "####.0")
MidnightDepthTVDRT = Format(txtMorning(7).Text, "####.0")

SixAMDepthMDRT = Format(txtMorning(1).Text, "####.0")
SixAMDepthTVDRT = Format(txtMorning(8).Text, "####.0")

LagDepth = Format(txtMorning(2).Text, "####.0")
PreviousMidnightDepth = Format(txtPreviousDepth.Text, "####.0")
PreviousSixAMDepth = PreviousMidnightDepth

BitDiameter = txtMorning(9).Text
MudWeight = Format(txtMudCommon(1).Text, "###0.00")
ECDTD = Format(txtMorning(5).Text, "###0.00")
MudType = txtMudCommon(0).Text
Chlorides = txtWater(1).Text
PorePressure = Format(txtMorning(3).Text, "###0.00")
DXC = txtMorning(4).Text
LastSurveyDepth = Format(txtLastSurveyDepth.Text, "###0.00")
Inclination = "Inc. " & Format(txtInclination.Text, "###0.00")
Azimuth = "Az. " & Format(txtAzimuth.Text, "###0.00")
Summary = txtSection(1).Text
Plan = txtSection(2).Text
CurrentOps = txtSection(0).Text

'calculated and different tables
If Not b6AM Then
   Progress = CStr((CDbl(IIf(Len(MidnightDepthMDRT) > 0, MidnightDepthMDRT, 0)) _
   - CDbl(IIf(Len(PreviousMidnightDepth) > 0, PreviousMidnightDepth, 0))))
Else
   Progress = CStr((CDbl(IIf(Len(SixAMDepthMDRT) > 0, SixAMDepthMDRT, 0)) - CDbl(IIf(Len(PreviousSixAMDepth) > 0, PreviousSixAMDepth, 0))))
End If
If CDbl(Progress) > 0 Then
   Progress = Format(Progress, "###0.0")
Else
   Progress = 0
End If

If rs_Well.Fields("Offshore").Value <> 0 Then
   X = cu.getX("Well_Table", "Water_Depth", rs_Well("Water_Depth"))
   WaterDepth = Format(IIf(IsNull(X), 0, X), "##0.0 ") & cu.Label
Else
   X = cu.getX("Well_Table", "GL_Elevation", rs_Well("GL_Elevation"))
   GLElevation = Format(IIf(IsNull(X), 0, X), "##0.0 ") & cu.Label
End If

X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs_Well("Rig_RT_above_Datum"))
RT = Format(IIf(IsNull(X), 0, X), "##0.0 ") & cu.Label

 '   sSQL = "SELECT Well_Casing_Table.* FROM Well_Table INNER JOIN Well_Casing_Table ON" _
 '    & " Well_Table.Sequence = Well_Casing_Table.[Well Sequence]" _
 '    & " Where (((Well_Casing_Table.[Well Sequence]) = " & WellID & ")" _
 '    & " And ((Well_Casing_Table.Shoe) <= " & IIf(Len(Trim(txtMorning(0).Text)) > 0, _
 '    txtMorning(0), "0") & ")) ORDER By Well_Casing_Table.Shoe"
        
sSql = "SELECT Well_Casing_Table.WCAuto, Well_Casing_Table.HoleID, " _
   & "Well_Casing_Table.Seq, Well_Casing_Table.String, " _
   & "Well_Casing_Table.Shoe, Well_Casing_Table.Weight, " _
   & "Well_Casing_Table.Casing_ID, Well_Casing_Table.Casing_OD, " _
   & "Well_Casing_Table.Hole_Size, Well_Casing_Table.Shoe_Depth_TVDRT, " _
   & "Well_Casing_Table.Casing_Grade, Well_Casing_Table.Casing_Thread, " _
   & "Well_Casing_Table.Hole_Depth, Well_Casing_Table.Integrity_Test, " _
   & "Well_Casing_Table.Test_Type_Code, Well_Casing_Table.Test_Depth, " _
   & "Well_Casing_Table.TestDateTime, Well_Casing_Table.CsgSetDateTime, " _
   & "tblSideTrack.WellType FROM (Well_Casing_Table INNER JOIN " _
   & "tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID) " _
   & " WHERE (Well_Casing_Table.HoleID=" & SqlChar(Current.Well.HoleID) _
   & " AND Well_Casing_Table.Shoe <= " & cu.storeY("Well_Casing_Table", "Shoe", IIf(Len(Trim(txtMorning(0).Text)) > 0, txtMorning(0), "0")) _
     & ") "
If UBound(ParentHoles, 2) > 0 Then
   For i = 1 To UBound(ParentHoles, 2)
      If Not IsNull(ParentHoles(2, i)) Then
         sSql = sSql _
            & " OR (Well_Casing_Table.HoleID = " & SqlChar(ParentHoles(1, i)) _
            & " AND Shoe <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i))) _
            & " AND Well_Casing_Table.Shoe <= " & cu.storeY("Well_Casing_Table", "Shoe", IIf(Len(Trim(txtMorning(0).Text)) > 0, txtMorning(0), "0")) _
            & ") "
       End If
   Next
End If
sSql = sSql & " ORDER By Well_Casing_Table.Shoe"
         
'   Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
'   Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
'   On Error Resume Next
'   rcSet.MoveLast
'   On Error GoTo err_handler

    Set rcSet = New ADODB.Recordset
    RWEB_Open
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close
    On Error Resume Next
    rcSet.MoveLast
    On Error GoTo err_handler
    
    bFoundCasing = False
    
   
    Do While Not rcSet.BOF
        If Not IsNull(rcSet.Fields("CsgSetDateTime").Value) Then
        
            dtCasingDate = Format(rcSet.Fields("CsgSetDateTime").Value, "General Date") ' "dd/mm/yyyy hh:mm:ss")
            dtReportDate = Format((rs_Morning.Fields("Report_Date").Value + 1), "General Date") ' "dd/mm/yyyy hh:mm:ss")
            lDateDiff = DateDiff("h", dtCasingDate, dtReportDate)
            If lDateDiff < 0 Then
                rcSet.MovePrevious
            Else
                bFoundCasing = True
                Exit Do
            End If
        Else
            rcSet.MovePrevious
        End If
    Loop

FITTestType = ""

If rcSet.RecordCount < 1 Or (Not bFoundCasing) Then
   LastCasing = "N/A"
   FIT = "N/A"
Else
   If rcSet.BOF And rcSet.RecordCount > 0 Then rcSet.MoveFirst  '' is this right?
   If Not IsNull(rcSet.Fields("Test_Type_Code").Value) Then
      FITTestType = rcSet.Fields("Test_Type_Code").Value
   End If
   X = cu.getX("Well_Casing_Table", "shoe", rcSet("shoe"))
   LastCasing = rcSet("string") & " @ " & Format(IIf(IsNull(X), 0, X), "###0.0 ") & cu.Label & " MDRT"
   
   
   X = cu.getX("Well_Casing_Table", "Test_Depth", rcSet("Test_Depth"))
   'FIT = rcSet("Integrity_Test") & " SG EMW @ " & Format(X, "###0.0 ") & cu.Label & " MDRT"
    FITVal = 0
    If Not IsNull(rcSet("Integrity_Test").Value) Then
        FITVal = cu.getX("Well_Casing_Table", "Integrity_Test", rcSet("Integrity_Test").Value)
    End If
   If IsNull(X) Then
      FIT = "N/A"
   Else
      FIT = Format(FITVal, "0.00") & " " & cu.Label("Well_Casing_Table", "Integrity_Test") & " EMW @ "
      FIT = FIT & Format(IIf(IsNull(X), 0, X), "###0.0 ") & cu.Label("Well_Casing_Table", "Test_Depth") & " MDRT"
   End If
   
   If IsNull(rcSet("TestDateTime").Value) Then
      FIT = "N/A"
   End If
End If


'
If FITTestType <> "" Then
   sSql = "SELECT Test_Type_Code, Test_Type FROM LU_IntegrityCodeTable WHERE Test_Type_Code = " & FITTestType

   ReleaseObject rcSet
   
   Set rcSet = New ADODB.Recordset
   RWEB_Open
   rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rcSet.ActiveConnection = Nothing
   RWEB_Close
   FITTestType = ""
   If rcSet.State <> adStateClosed Then
      If Not rcSet.EOF Then
         If Not IsNull(rcSet.Fields("Test_Type").Value) Then
            FITTestType = rcSet.Fields("Test_Type").Value
         End If
      End If
   End If
End If

If FITTestType = "" Then
   FITTestType = "Integrity Test"
End If

'lithology***************************************************************************


'Dim lCurrentReport As Long


lCurrentReport = rs_Morning![mrAuto]
If chkLithology.Value = 0 Then
 '   Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
 '   sSQL = "SELECT Interval_Table.* FROM Morning_Report_Table " _
 '       & " INNER JOIN Interval_Table ON Morning_Report_Table.MRAuto = " _
 '       & "Interval_Table.MRAuto Where (((Morning_Report_Table.[Well Sequence]) = " _
 '       & WellID & ") And ((Interval_Table.MRAuto) = " & lCurrentReport & "))" _
 '       & " ORDER BY Top_Depth"
 '
 '   Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
 '
 '   On Error Resume Next
 '   rcSet.MoveLast
    
    sSql = "SELECT Interval_Table.Top_Depth, Interval_Table.Bottom_Depth, Interval_Table.ROP_Min, " _
      & " Interval_Table.ROP_Max, Interval_Table.ROP_Average, Interval_Table.Descriptions, " _
      & " Interval_Table.Comments, Interval_Table.Top_Depth_TVD, Interval_Table.Bottom_Depth_TVD " _
      & " FROM (Morning_Report_Table INNER JOIN Interval_Table ON " _
      & "   Morning_Report_Table.MRAuto = Interval_Table.MRAuto) " _
      & " WHERE (Interval_Table.MRAuto = " & SqlChar(lCurrentReport) & ")" _
      & " AND (Morning_Report_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") " _
      & " ORDER BY Interval_Table.Top_Depth "
    
    RWEB_Open
    If Not (rcSet Is Nothing) Then
        If rcSet.State <> adStateClosed Then
            rcSet.Close
        End If
    End If
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close
    
    LithologyCount = rcSet.RecordCount
    
    On Error GoTo err_handler
    
    ReDim Lithology(LithologyCount)       'Depth
    ReDim Lithology1(LithologyCount)      'ROP_Min & Max
    ReDim Lithology2(LithologyCount)      'ROP_Avg
    ReDim Lithology3(LithologyCount)      'Descriptions
    ReDim Lithology4(LithologyCount)       'Depth TVDSS
    
    If rcSet.EOF = True Then
       NoLithology = "No new lithology"
    Else
       rcSet.MoveFirst
       For i = 0 To LithologyCount - 1
           
           X = cu.getX("Interval_Table", "Top_Depth", rcSet("Top_Depth"))
           X2 = cu.getX("Interval_Table", "Bottom_Depth", rcSet("Bottom_Depth"))
           If cu.Label = "ft" Then
                Lithology(i) = Format(IIf(IsNull(X), 0, X), "0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0")
           Else
                Lithology(i) = Format(IIf(IsNull(X), 0, X), "0.0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0.0")
           End If
           If i = 0 Then UnitLabels(8) = cu.Label
       '   Lithology(i) = rcSet("Top_Depth") & " to " & rcSet("Bottom_Depth")
           
          
           X = cu.getX("Interval_Table", "ROP_Min", rcSet("ROP_Min"))
           X2 = cu.getX("Interval_Table", "ROP_Max", rcSet("ROP_Max"))
           If cu.Label = "ft/h" Or cu.Label = "ft/hr" Then
                Lithology1(i) = Format(IIf(IsNull(X), 0, X), "0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0")
           Else
                Lithology1(i) = Format(IIf(IsNull(X), 0, X), "0.0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0.0")
           End If
           If i = 0 Then UnitLabels(9) = cu.Label
       '   Lithology1(i) = rcSet("ROP_Min") & " to " & rcSet("ROP_Max")
       
           X = cu.getX("Interval_Table", "ROP_Average", rcSet("ROP_Average"))
           If cu.Label = "ft/h" Or cu.Label = "ft/hr" Then
                Lithology2(i) = "" & Format(IIf(IsNull(X), 0, X), "0") 'rcSet("ROP_Average")
            Else
                Lithology2(i) = "" & Format(IIf(IsNull(X), 0, X), "0.0") 'rcSet("ROP_Average")
            End If
            
           Lithology3(i) = IIf(IsNull(rcSet("descriptions").Value), "", rcSet("descriptions").Value)
           
           Lithology4(i) = ""
           If Not IsNull(rcSet("Top_Depth_TVD").Value) Then
               X = cu.getX("Interval_Table", "Top_Depth_TVD", rcSet("Top_Depth_TVD").Value)
               Lithology4(i) = Format$(-X, "0.0")
           End If
           If Not IsNull(rcSet("Bottom_Depth_TVD").Value) Then
               X2 = cu.getX("Interval_Table", "Bottom_Depth_TVD", rcSet("Bottom_Depth_TVD").Value)
               If Lithology4(i) <> "" Then
                  Lithology4(i) = Lithology4(i) & " to " & Format$(-X2, "0.0")
               Else
                  Lithology4(i) = Format$(-X2, "0.0")
               End If
           End If
           'Lithology4(i) = Format(IIf(IsNull(X), 0, X), "0.0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0.0")
           
           rcSet.MoveNext
       
       Next i
   
    End If
    
 '  Set rcSet = Nothing
    
End If

'SHOWS*******************************************************************************

If chkRiserless.Value = 0 Then
   ' Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
   ' sSQL = "SELECT MR_Shows_Table.* FROM Morning_Report_Table INNER JOIN " _
   '         & "MR_Shows_Table ON Morning_Report_Table.MRAuto = MR_Shows_Table.MRAuto" _
   '         & " Where (((Morning_Report_Table.[Well Sequence]) = " & WellID & ")" _
   '         & " And ((MR_Shows_Table.MRAuto) = " & lCurrentReport & "))" _
   '         & " ORDER BY MR_Shows_Table.Top_Depth"
   ' Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
   '
   ' On Error Resume Next
   ' rcSet.MoveLast
   ' On Error GoTo err_handler
    
    sSql = "SELECT MR_Shows_Table.Top_Depth, MR_Shows_Table.Bottom_Depth , " _
      & "MR_Shows_Table.Percent_Range, MR_Shows_Table.Shows " _
      & "FROM (MR_Shows_Table INNER JOIN Morning_Report_Table ON " _
      & "MR_Shows_Table.MRAuto = Morning_Report_Table.MRAuto) " _
      & "WHERE (MR_Shows_Table.MRAuto = " & SqlChar(lCurrentReport) & ") " _
      & "AND (Morning_Report_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") ORDER BY MR_Shows_Table.Top_Depth"
    If Not (rcSet Is Nothing) Then
        If rcSet.State <> adStateClosed Then
            rcSet.Close
        End If
    End If
    RWEB_Open
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close
    
    ShowsCount = rcSet.RecordCount
    If ShowsCount > 0 Then
       ReDim Shows(ShowsCount)
       rcSet.MoveFirst
       For i = 0 To ShowsCount - 1
         X = cu.getX("MR_Shows_Table", "Top_Depth", rcSet("Top_Depth"))
         X2 = cu.getX("MR_Shows_Table", "Bottom_Depth", rcSet("Bottom_Depth"))
         If cu.Label = "ft" Then
            Shows(i) = Format(IIf(IsNull(X), 0, X), "0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0") & " " & cu.Label & " (" & rcSet("Percent_Range") & ") " & rcSet("Shows")
         Else
            Shows(i) = Format(IIf(IsNull(X), 0, X), "0.0") & " to " & Format(IIf(IsNull(X2), 0, X2), "0.0") & " " & cu.Label & " (" & rcSet("Percent_Range") & ") " & rcSet("Shows")
         End If
         rcSet.MoveNext
       Next i
    End If
    
  ' Set rcSet = Nothing
    
End If

'GAS************************************************************************************

If chkGas.Value = 0 Then
  '  sSQL = "SELECT Gas_Table.Gas_Type, Gas_Types.Gas_Description" _
  '      & " FROM Morning_Report_Table INNER JOIN (Gas_Types INNER JOIN Gas_Table ON Gas_Types.Gas_Type = Gas_Table.Gas_Type) ON Morning_Report_Table.MRAuto = Gas_Table.MRAuto" _
  '      & " GROUP BY Gas_Table.Gas_Type, Gas_Types.Gas_Description, Gas_Types.Sequence, Gas_Table.MRAuto" _
  '      & " Having((Gas_Table.MRAuto) = " & lCurrentReport & ")" & "ORDER BY Gas_Types.Sequence;"
  '
  '  Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
  '
  '  On Error Resume Next
  '  rcSet.MoveLast
  '  On Error GoTo err_handler
  
    sSql = "SELECT DISTINCT Gas_Table.Gas_Type, Gas_Types.Gas_Description, " _
      & "Gas_Types.Seq FROM (Gas_Types INNER JOIN Gas_Table ON " _
      & "Gas_Types.Gas_Type = Gas_Table.Gas_Type) " _
      & "WHERE (Gas_Table.MRAuto = " & SqlChar(lCurrentReport) & ") ORDER BY Gas_Types.Seq"
    If Not (rcSet Is Nothing) Then
        If rcSet.State <> adStateClosed Then
            rcSet.Close
        End If
    End If
    RWEB_Open
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close
    
    GasCount = rcSet.RecordCount 'will tell us the number of tables needed
    ReDim GasType(GasCount - 0, 1)
    
    If GasCount > 0 Then
      rcSet.MoveFirst
      For i = 0 To rcSet.RecordCount - 1
        GasType(i, 0) = IIf(IsNull(rcSet("Gas_Type").Value), "", rcSet("Gas_Type").Value)
        GasType(i, 1) = IIf(IsNull(rcSet("Gas_Description").Value), "", rcSet("Gas_Description").Value)
        rcSet.MoveNext
      Next i
    End If
'   Set rcSet = Nothing
End If

'CALCIMETRY*****************************************************************************

If chkSection(4).Value = 0 Then
      sSql = "SELECT MR_Calcimetry_Table.Top_Depth, " _
       & "MR_Calcimetry_Table.Bottom_Depth, " _
       & "MR_Calcimetry_Table.Calcite, " _
       & "MR_Calcimetry_Table.Dolomite " _
       & " FROM (Morning_Report_Table INNER JOIN" _
       & " MR_Calcimetry_Table ON Morning_Report_Table.MRAuto = MR_Calcimetry_Table.MRAuto) " _
       & " WHERE ((MR_Calcimetry_Table.MRAuto) = " & SqlChar(lCurrentReport) & ")" _
       & " ORDER BY MR_Calcimetry_Table.Top_Depth"
    If Not (rcSet Is Nothing) Then
        If rcSet.State <> adStateClosed Then
            rcSet.Close
        End If
    End If
    RWEB_Open
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close
   
    CalcimetryCount = rcSet.RecordCount
    If CalcimetryCount > 0 Then
       rcSet.MoveFirst
       CalcimetryData = rcSet.GetRows(CalcimetryCount)
     ' convert UOM
       For i = 0 To CalcimetryCount - 1
         X = cu.getX("MR_Calcimetry_Table", "Top_Depth", CalcimetryData(0, i))
         CalcimetryData(0, i) = IIf(IsNull(X), 0, X)
         X = cu.getX("MR_Calcimetry_Table", "Bottom_Depth", CalcimetryData(1, i))
         CalcimetryData(1, i) = IIf(IsNull(X), 0, X)
         If i = 0 Then UnitLabels(10) = cu.Label
       Next
    End If
    
  ' Set rcSet = Nothing
End If







'BIOSTRATIGRAPHY*****************************************************************************

If chkSection(10).Value = 0 Then
      sSql = "SELECT MR_Biostratigraphy_Table.Top_Depth, " _
       & "MR_Biostratigraphy_Table.Bottom_Depth, " _
       & "MR_Biostratigraphy_Table.Biostrat_Zone, " _
       & "MR_Biostratigraphy_Table.Age " _
       & " FROM (Morning_Report_Table INNER JOIN" _
       & " MR_Biostratigraphy_Table ON Morning_Report_Table.MRAuto = MR_Biostratigraphy_Table.MBAuto) " _
       & " WHERE ((MR_Biostratigraphy_Table.MRAuto) = " & SqlChar(lCurrentReport) & ")" _
       & " ORDER BY MR_Biostratigraphy_Table.Top_Depth"
    If Not (rcSet Is Nothing) Then
        If rcSet.State <> adStateClosed Then
            rcSet.Close
        End If
    End If
    RWEB_Open
    rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rcSet.ActiveConnection = Nothing
    RWEB_Close
   
    BiostratigraphyCount = rcSet.RecordCount
    If BiostratigraphyCount > 0 Then
       rcSet.MoveFirst
       BiostratigraphyData = rcSet.GetRows(BiostratigraphyCount)
     ' convert UOM
       For i = 0 To BiostratigraphyCount - 1
         X = cu.getX("MR_Biostratigraphy_Table", "Top_Depth", BiostratigraphyData(0, i))
         CalcimetryData(0, i) = IIf(IsNull(X), 0, X)
         X = cu.getX("MR_Biostratigraphy_Table", "Bottom_Depth", BiostratigraphyData(1, i))
         BiostratigraphyData(1, i) = IIf(IsNull(X), 0, X)
         If i = 0 Then UnitLabels(10) = cu.Label
       Next
    End If
    
  ' Set rcSet = Nothing
End If


'WIRELINE********************************************************************************

If chkSection(9) = 0 Then
    LoggingComments = Trim(frmMorning.txtSection(9))
    
    If Len(lLoggingSuite) <> 0 And (lLoggingSuite <> "0") Then
    'Get the Mud data for the logging suite.
    
        sSql = "SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Viscosity, Mud_Weight, " _
          & " Mud_Fluid_Loss, Mud_pH, Mud_PV, Mud_YP, Mud_Solids_pc, Mud_KCL_pc, " _
          & " Mud_Salinity, Mud_Chlorides, Mud_NaCl_Eqv, Mud_Barite_pc, Estimated_Rmf, " _
          & " Electrical_Stability, Ester_Water_Ratio, WP_Salinity, WP_CaCl2, TracerName, " _
          & " TracerValue, Hot_Mud_Weight, Sample_From, Date_Time_Circ_Stopped, Circ_Time, " _
          & " Rm, Rmf, Rmc, Comments, WMAuto FROM Wireline_Mud_Table" _
          & " WHERE (((Wireline_Mud_Table.WHAuto)= " & SqlChar(lLoggingSuite) & "))" _
          & " ORDER BY Wireline_Mud_Table.Date_Mud_Check"
  
  '     Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
  '     On Error Resume Next
  '     rcSet.MoveLast
  '     On Error GoTo err_handler
        rcSet.Close
        RWEB_Open
        rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rcSet.ActiveConnection = Nothing
        RWEB_Close
        
        iMudCount = rcSet.RecordCount
        If iMudCount > 0 Then
            rcSet.MoveFirst
            MudData = rcSet.GetRows(iMudCount)
            For i = 0 To iMudCount - 1
             
              'Values for MudData(1,i) 'O-Oil, W-Water
               
              X = cu.getX("Wireline_Mud_Table", "Mud_Weight", MudData(4, i))
              MudData(4, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(11) = cu.Label
              
              X = cu.getX("Wireline_Mud_Table", "Mud_KCL_pc", MudData(10, i))
              MudData(10, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(12) = cu.Label
               
              X = cu.getX("Wireline_Mud_Table", "Mud_Barite_pc", MudData(14, i))
              MudData(14, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(13) = cu.Label
              
              X = cu.getX("Wireline_Mud_Table", "Mud_Chlorides", MudData(12, i))
              MudData(12, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(14) = cu.Label
                           
              X = cu.getX("Wireline_Mud_Table", "Circ_Time", MudData(25, i))
              MudData(25, i) = IIf(IsNull(X), 0, X)
              'If i = 0 Then UnitLabels(15) = cu.Label
                           
              X = cu.getX("Wireline_Mud_Table", "Rm", MudData(26, i))
              MudData(26, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(15) = cu.Label
              
              X = cu.getX("Wireline_Mud_Table", "Rmf", MudData(27, i))
              MudData(27, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(16) = cu.Label
              
              X = cu.getX("Wireline_Mud_Table", "Rmc", MudData(28, i))
              MudData(28, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(17) = cu.Label
           
               'Hot_Mud_Weight
               X = cu.getX("Wireline_Mud_Table", "Hot_Mud_Weight", MudData(22, i))
               MudData(22, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(36) = cu.Label
               
               'Electrical_Stability
               X = cu.getX("Wireline_Mud_Table", "Electrical_Stability", MudData(16, i))
               MudData(16, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(37) = cu.Label
               
               'Ester_Water_Ratio (no units)
               'X = cu.getX("Wireline_Mud_Table", "Ester_Water_Ratio", MudData(17, i))
               'MudData(17, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(38) = ""
               
               'WP_Salinity
               X = cu.getX("Wireline_Mud_Table", "WP_Salinity", MudData(18, i))
               MudData(18, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(39) = cu.Label
               
               'WP_CaCL2
               X = cu.getX("Wireline_Mud_Table", "WP_CaCL2", MudData(19, i))
               MudData(19, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(40) = cu.Label
           
               'Mud_PV
               X = cu.getX("Wireline_Mud_Table", "Mud_PV", MudData(7, i))
               MudData(7, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(41) = cu.Label
               
               'Mud_YP
               X = cu.getX("Wireline_Mud_Table", "Mud_YP", MudData(8, i))
               MudData(8, i) = IIf(IsNull(X), 0, X)
               If i = 0 Then UnitLabels(42) = cu.Label
           Next
           
        End If
        
    '   Set rcSet = Nothing
        
        
       'Get the Run Data for the Current Logging Suite
        sSql = "SELECT Run_Number, Log_From_Depth, Log_To_Depth, Repeat_From_Depth, " _
          & "Repeat_to_Depth, Comments, Run_Date, Tool_String, Date_Time_On_Bottom, " _
          & "Max_BHT , MaxBHTDepth, WMAuto, Useforhorner FROM Wireline_Run_Table " _
          & "WHERE Wireline_Run_Table.WHAuto = " & SqlChar(lLoggingSuite) _
          & "ORDER BY Wireline_Run_Table.Run_Number"
        rcSet.Close
        RWEB_Open
        rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rcSet.ActiveConnection = Nothing
        RWEB_Close
        
     '  Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
     '  On Error Resume Next
     '  rcSet.MoveLast
     '  On Error GoTo err_handler
        
        iRunCount = rcSet.RecordCount
        If iRunCount > 0 Then
            rcSet.MoveFirst
            RunData = rcSet.GetRows(iRunCount)
            For i = 0 To iRunCount - 1
  
              X = cu.getX("Wireline_Run_Table", "Log_From_Depth", RunData(1, i))
              RunData(1, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(20) = cu.Label
              
              X = cu.getX("Wireline_Run_Table", "Log_To_Depth", RunData(2, i))
              RunData(2, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(21) = cu.Label
              
              X = cu.getX("Wireline_Run_Table", "Repeat_From_Depth", RunData(3, i))
              RunData(3, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(22) = cu.Label
              
              X = cu.getX("Wireline_Run_Table", "Repeat_to_Depth", RunData(4, i))
              RunData(4, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(23) = cu.Label
              
              X = cu.getX("Wireline_Run_Table", "Max_BHT", RunData(9, i))
              RunData(9, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(24) = cu.Label
              
              X = cu.getX("Wireline_Run_Table", "MaxBHTDepth", RunData(10, i))
              RunData(10, i) = IIf(IsNull(X), 0, X)
              If i = 0 Then UnitLabels(25) = cu.Label
            
            Next
            
                         
        End If
 '      Set rcSet = Nothing
    End If
End If

'Geologists*****************************************************************************

If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
   sSql = "SELECT People.SName, People.FName, People.date_on,People.date_off,People.positionid " _
      & " FROM (People INNER JOIN LU_Positions ON People.PositionID=LU_Positions.PositionID AND LU_Positions.PositionType LIKE '%Geol%' )" _
      & " WHERE (People.WellID = " & SqlChar(Current.Well.ID) & ")" _
      & " And (People.Date_On <= " & SqlChar(Format(txtDate.Text, "dd-Mmm-yyyy")) & ")" _
      & " And ((People.Date_Off Is Null) Or (People.Date_Off >= " & SqlChar(Format(txtDate.Text, "dd-Mmm-yyyy")) & "))" _
      '& " And (People.PositionID Like '%Geol%')"
   sSql = sSql & " ORDER BY Seq"
Else
   sSql = "SELECT People.SName, People.FName, People.date_on,People.date_off,People.positionid"
   sSql = sSql & " FROM (People INNER JOIN LU_Positions ON People.PositionID=LU_Positions.PositionID  )"
   sSql = sSql & " WHERE (People.WellID = " & SqlChar(Current.Well.ID) & ")"
   sSql = sSql & " And (People.Date_On <= #" & Format(txtDate.Text, "dd-Mmm-yyyy") & "#)"
   sSql = sSql & " And ((People.Date_Off Is Null) Or (People.Date_Off >= #" & Format(txtDate.Text, "dd-Mmm-yyyy") & "#))"
   sSql = sSql & " AND (LU_Positions.PositionType LIKE '%Geol%')"
   sSql = sSql & " ORDER BY Seq"
End If

'Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
'On Error Resume Next
'rcSet.MoveLast
'On Error GoTo err_handler
If Not (rcSet Is Nothing) Then
   If rcSet.State <> adStateClosed Then
      rcSet.Close
   End If
End If
RWEB_Open
rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
Set rcSet.ActiveConnection = Nothing
RWEB_Close

icount = rcSet.RecordCount
If Not (rcSet.EOF) Then
   sMsg = ""
   bIsFirstGeologist = True
   rcSet.MoveFirst
   Do While Not rcSet.EOF
      If Not bIsFirstGeologist Then
         sMsg = sMsg & " / "
      End If
      
      sMsg = sMsg & rcSet.Fields("FName").Value & " " & rcSet.Fields("SName").Value
      bIsFirstGeologist = False
      rcSet.MoveNext
   Loop
   sMsg = sMsg
Else
   sMsg = ""
End If

GeoCount = rcSet.RecordCount
GeoData = sMsg

'Set rcSet = Nothing


'***************************************************************************************
'**************************************CREATE DOC***************************************
'***************************************************************************************

Dim TemplatePath As String

'Now creating Document so Open Document in word based on template
Err.Number = 0
On Error GoTo notloaded
Set vbWord = CreateObject("Word.Application")

WordLoaded:
On Error GoTo err_handler


'TemplatePath = sDBPath & "\DGR.dot"  'CurDir & "\invoice.dot" 'CurDir & "\invoice.dot"
'TemplatePath = sDBPath & "\" & WordDGRTemplpate
If Right(sDBPath, 1) = "\" Then
    TemplatePath = sDBPath & WordDGRTemplpate
Else
    TemplatePath = sDBPath & "\" & WordDGRTemplpate
End If

With vbWord
   .Visible = True
    
   .Documents.Add Template:=TemplatePath
   
   'insert Details in bookmarks
   .ActiveWindow.WindowState = wdWindowStateMaximize
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("Wellname").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(Current.Well.Name)
'   End If
   BookmarkText "Wellname", Trim$(Current.Well.Name)
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("date").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(strDate)
'   End If
   BookmarkText "date", Trim$(strDate)

'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("ReportNumber").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(ReportNo)
'   End If
   BookmarkText "ReportNumber", Trim$(ReportNo)
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("ReportPeriod").Select
'   If Err.Number = 0 Then
'      If Not b6AM Then
'         .Selection.TypeText "00:00 - 24:00 Hours"
'      Else
'         .Selection.TypeText "06:00 - 06:00 Hours"
'      End If
'   End If
   If Not b6AM Then
      BookmarkText "ReportPeriod", "00:00 - 24:00 Hours"
   Else
      BookmarkText "ReportPeriod", "06:00 - 06:00 Hours"
   End If
  
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("SpudDate").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(SpudDate)
'   End If
   BookmarkText "SpudDate", Trim$(SpudDate)
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("DFS").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(dfs)
'   End If
   BookmarkText "DFS", Trim$(dfs)
    
   If SelectBookmark("Depth") Then
      If Not b6AM Then
         If .Selection.Cells.Count <> 0 Then
            .Selection.Cells(1).Previous.Range.Text = "Depth @ 2400 Hrs:"
            '.Selection.Cells(1).Range.Text = Trim(MidnightDepthMDRT) & " " & UnitLabels(0)
            .Selection.TypeText Trim(MidnightDepthMDRT) & " " & UnitLabels(0)
         End If
      Else
         If .Selection.Cells.Count <> 0 Then
            .Selection.Cells(1).Previous.Range.Text = "Depth @ 0600 Hrs:"
            '.Selection.Cells(1).Range.Text = Trim(SixAMDepthMDRT) & " " & UnitLabels(0)
            .Selection.TypeText Trim(SixAMDepthMDRT) & " " & UnitLabels(0)
         End If
      End If
   End If
    
   On Error GoTo err_handler
   
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("Depth2").Select
'   If Err.Number = 0 Then
'      If Not b6AM Then
'         .Selection.TypeText Trim(MidnightDepthTVDRT) & " " & UnitLabels(0)
'      Else
'         .Selection.TypeText Trim(SixAMDepthTVDRT) & " " & UnitLabels(0)
'      End If
'   End If
   If Not b6AM Then
      BookmarkText "Depth2", Trim$(MidnightDepthTVDRT) & " " & UnitLabels(0)
      BookmarkText "TVDDatum", Trim$(txtCTVDMidnightDepth.Text) & " " & UnitLabels(0)
   Else
      BookmarkText "Depth2", Trim$(SixAMDepthTVDRT) & " " & UnitLabels(0)
      BookmarkText "TVDDatum", Trim$(txtCTVD6AMDepth.Text) & " " & UnitLabels(0)
   End If
   
   BookmarkText "TVDDatumName", lblPermanentDatum.Caption
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("LagDepth").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(LagDepth) & " " & UnitLabels(1)
'   End If
   BookmarkText "LagDepth", Trim$(LagDepth) & " " & UnitLabels(1)
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("LastDepth").Select
'   If Err.Number = 0 Then
'      If Val(PreviousMidnightDepth) > 0 Then
'         .Selection.TypeText Trim(PreviousMidnightDepth) & " " & UnitLabels(0) & " MDRT"
'      Else
'         .Selection.TypeText "N/A"
'      End If
'   End If
   If val(PreviousMidnightDepth) > 0 Then
      BookmarkText "LastDepth", Trim$(PreviousMidnightDepth) & " " & UnitLabels(0) & " MDRT"
   Else
      BookmarkText "LastDepth", "N/A"
   End If
   
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("progress").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(Progress) & " " & UnitLabels(0)
'   End If
   BookmarkText "progress", Trim$(Progress) & " " & UnitLabels(0)
   
   On Error Resume Next
   If SelectBookmark("WaterDepth") Then
      If rs_Well.Fields("Offshore").Value <> 0 Then
         If .Selection.Cells.Count <> 0 Then
            .Selection.Cells(1).Range.Text = Trim(WaterDepth)
         Else
            .Selection.TypeText Trim(WaterDepth)
         End If
      Else
         If .Selection.Cells.Count <> 0 Then
            .Selection.Cells(1).Range.Text = Trim(GLElevation)
            .Selection.Cells(1).Previous.Range.Text = "GL Elevation:"
         Else
            .Selection.TypeText Trim(GLElevation)
         End If
      End If
   End If
    
   On Error GoTo err_handler
   
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("RT").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(RT)
'   End If
   BookmarkText "RT", Trim$(RT)
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("Rig").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(Rig)
'   End If
   BookmarkText "Rig", Trim$(Rig)
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("BitDiameter").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(BitDiameter) & " " & UnitLabels(2)
'   End If
   If Trim$(BitDiameter) <> "" Then
      BookmarkText "BitDiameter", Trim$(BitDiameter) & " " & UnitLabels(2)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("LastCasing").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(LastCasing)
'   End If
   BookmarkText "LastCasing", Trim$(LastCasing)
    
   If SelectBookmark("fit") Then
      If .Selection.Cells.Count <> 0 Then
         .Selection.Cells(1).Range.Text = Trim(FIT)
         .Selection.Cells(1).Previous.Range.Text = Trim$(FITTestType) & ":"
      Else
         .Selection.TypeText Trim(FIT)
      End If
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("MudWeight").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(MudWeight) & " " & UnitLabels(6)
'   End If
   If Trim$(MudWeight) <> "" Then
      BookmarkText "MudWeight", Trim$(MudWeight) & " " & UnitLabels(6)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("ECD").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(ECDTD) & " " & UnitLabels(4)
'   End If
   If Trim$(ECDTD) <> "" Then
      BookmarkText "ECD", Trim$(ECDTD) & " " & UnitLabels(4)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("MudType").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(MudType)
'   End If
   If Trim$(MudType) <> "" Then
      BookmarkText "MudType", Trim$(MudType)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("mudChlorides").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(Chlorides) & " " & UnitLabels(7)
'   End If
   If Trim$(Chlorides) <> "" Then
      BookmarkText "mudChlorides", Trim$(Chlorides) & " " & UnitLabels(7)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("PorePress").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(PorePressure) & " " & UnitLabels(3)
'   End If
   If Trim$(PorePressure) <> "" Then
      BookmarkText "PorePress", Trim$(PorePressure) & " " & UnitLabels(3)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("dxc").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(DXC)
'   End If
   If Trim$(DXC) <> "" Then
      BookmarkText "dxc", Trim$(DXC)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("LastSurvey").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(LastSurveyDepth) & " " & UnitLabels(5)
'   End If
   If Trim$(LastSurveyDepth) <> "" Then
      BookmarkText "LastSurvey", Trim$(LastSurveyDepth) & " " & UnitLabels(5)
   End If
    
'   On Error Resume Next 'Ignore Bookmark error
'   Err.Clear
'   .ActiveDocument.Bookmarks("Deviation").Select
'   If Err.Number = 0 Then
'      .Selection.TypeText Trim(Inclination) & Chr(176)
'   End If
   If Trim$(Inclination) <> "" Then
'      BookmarkText "Deviation", Trim$(Inclination) & Chr(176)
      BookmarkText "Deviation", Trim$(Inclination) & _
        IIf(cu.Label(stbl, "LastSurveyIncLination") = Chr$(176), Chr$(176), " " & cu.Label(stbl, "LastSurveyIncLination"))
   End If
    
   '.ActiveDocument.Bookmarks("Deviation2").Select
   '.Selection.TypeText Trim(Azimuth) & Chr(176)
   If Trim$(Azimuth) <> "" Then
'      BookmarkText "Deviation2", Trim$(Azimuth) & Chr(176)
      BookmarkText "Deviation2", Trim$(Azimuth) & _
        IIf(cu.Label(stbl, "LastSurveyAzimuth") = Chr$(176), Chr$(176), " " & cu.Label(stbl, "LastSurveyAzimuth"))
   End If
   
   'next section
'   .ActiveDocument.Bookmarks("first24hours").Select
'   .Selection.TypeText Trim(Summary)
   BookmarkText "first24hours", Trim$(Summary)
   
'   .ActiveDocument.Bookmarks("currentdate").Select
'   .Selection.TypeText Trim(CurrentDate)
   BookmarkText "currentdate", Trim$(CurrentDate)
   
'   .ActiveDocument.Bookmarks("next24hours").Select
'   .Selection.TypeText Trim(Plan)
   BookmarkText "next24hours", Trim$(Plan)
   
'   .ActiveDocument.Bookmarks("currentoperation").Select
'   .Selection.TypeText Trim(CurrentOps)
   BookmarkText "currentoperation", Trim$(CurrentOps)
    
  
   'lithologysection*******************************************************************
    
   If chkLithology.Value = 0 Then
      If SelectBookmark("Lithology") Then
          'i = Word.ActiveDocument.Tables.Count
          'If i = 8 Then
          '  .ActiveDocument.Tables(3).Range.Select
          'Else
           ' .ActiveDocument.Tables(4).Range.Select
          'End If
          .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdExtend
          .Selection.Copy
          .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
          .Selection.MoveDown unit:=wdLine, Count:=-1, Extend:=wdMove
          For i = 0 To LithologyCount - 2
              .Selection.Paste
          Next i
      
          .ActiveDocument.bookmarks("Lithology").Select
        
         For i = 0 To LithologyCount - 1
            .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.Tables(1).Cell(1, 1).Select
            .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
            If Lithology4(i) = "" Then
               .Selection.TypeText Lithology(i) & " " & UnitLabels(8) & " MDRT"
            Else
               .Selection.TypeText Lithology(i) & " " & UnitLabels(8) & " MDRT" & "   (" & Lithology4(i) & " " & UnitLabels(8) & " TVD" & Current.Well.ElevationCode & ")" ' SS)"
            End If
            .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
            .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
            .Selection.TypeText Lithology1(i) & " " & UnitLabels(9) '& " m/hr"
            
            .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
            .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
            .Selection.TypeText Lithology2(i) & " " & UnitLabels(9)  ' " m/hr"
            
            .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
            .Selection.TypeText Trim(Lithology3(i))
            .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
         Next i
      End If 'If Err.Number = 0 Then
      
   ElseIf chkLithology.Value = 1 Then
      If SelectBookmark("Lithology") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=6, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
        
    
   'Hydrocarbon Shows*******************************************************************
   On Error GoTo err_handler
    
   If chkRiserless.Value = 0 Then
      If SelectBookmark("fluorescence") Then
         If ShowsCount = 0 Then
            .Selection.TypeText "No Shows"
         Else
            For i = 0 To ShowsCount - 1
               .Selection.TypeText Shows(i) & vbLf
            Next i
         End If
      End If
   ElseIf chkRiserless.Value = 1 Then
      If SelectBookmark("fluorescence") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
        
    
   'Gas**********************************************************************************
   On Error GoTo err_handler
    
   If chkGas.Value = 0 And GasCount > 0 Then
      If SelectBookmark("Gas") Then
         
         Dim GasTableID As Integer
      
         UnitLabels(28) = cu.Label("Gas_Table", "Gas_Bottom_Depth")
         UnitLabels(29) = cu.Label("Gas_Table", "Total_Gas")
         UnitLabels(30) = cu.Label("Gas_Table", "C1")
         UnitLabels(31) = cu.Label("Gas_Table", "C2")
         UnitLabels(32) = cu.Label("Gas_Table", "C3")
         UnitLabels(33) = cu.Label("Gas_Table", "iC4")
         UnitLabels(34) = cu.Label("Gas_Table", "nC4")
         UnitLabels(35) = cu.Label("Gas_Table", "nC5")
      
'        .ActiveDocument.Bookmarks("GasInterval").Select
'        .Selection.TypeText Trim(UnitLabels(28) & " MDRT")
         BookmarkText "GasInterval", Trim$(UnitLabels(28) & " MDRT")
        
'        .ActiveDocument.Bookmarks("TotalGas").Select
'        .Selection.TypeText Trim(UnitLabels(29))
         BookmarkText "TotalGas", Trim$(UnitLabels(29))
           
'        .ActiveDocument.Bookmarks("C1Conc").Select
'        .Selection.TypeText Trim(UnitLabels(30))
         BookmarkText "C1Conc", Trim$(UnitLabels(30))
        
'        .ActiveDocument.Bookmarks("C2Conc").Select
'        .Selection.TypeText Trim(UnitLabels(31))
         BookmarkText "C2Conc", Trim$(UnitLabels(31))
        
'        .ActiveDocument.Bookmarks("C3Conc").Select
'        .Selection.TypeText Trim(UnitLabels(32))
         BookmarkText "C3Conc", Trim$(UnitLabels(32))
        
'        .ActiveDocument.Bookmarks("iC4Conc").Select
'        .Selection.TypeText Trim(UnitLabels(33))
         BookmarkText "iC4Conc", Trim$(UnitLabels(33))
        
'        .ActiveDocument.Bookmarks("nC4Conc").Select
'        .Selection.TypeText Trim(UnitLabels(34))
         BookmarkText "nC4Conc", Trim$(UnitLabels(34))
        
'        .ActiveDocument.Bookmarks("C5Conc").Select
'        .Selection.TypeText Trim(UnitLabels(35))
         BookmarkText "C5Conc", Trim$(UnitLabels(35))
        
         .ActiveDocument.bookmarks("Gas").Select
         'ActiveDocument.Tables(4).Range.Select
          
         .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdExtend
         .Selection.Copy
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.TypeText GasType(0, 1)
        
         .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdMove
         Q = 1
        
         For i = 0 To GasCount - 2
            .Selection.Paste
            .Selection.MoveUp unit:=wdLine, Count:=5, Extend:=wdMove
            .Selection.bookmarks.Add ("GasTable_" & GasType(Q, 0))
            .Selection.TypeText GasType(Q, 1)
            Q = Q + 1
            .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdMove
         Next i
        
         .ActiveDocument.bookmarks("Gas").Select
         .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdMove
        
         sSql = "SELECT Gas_Table.Gas_Top_Depth, Gas_Table.Gas_Bottom_Depth," _
            & " Gas_Table.Gas_Type, Gas_Table.Total_Gas, Gas_Table.C1, Gas_Table.C2," _
            & " Gas_Table.C3, Gas_Table.iC4, Gas_Table.nC4, Gas_Table.iC5, Gas_Table.nC5" _
            & " FROM (Morning_Report_Table INNER JOIN Gas_Table ON Morning_Report_Table.MRAuto = Gas_Table.MRAuto) " _
            & " WHERE (Gas_Table.MRAuto= " & SqlChar(lCurrentReport) & ") " _
            & " ORDER BY Gas_Table.Gas_Top_Depth"
         rcSet.Close
         RWEB_Open
         rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         Set rcSet.ActiveConnection = Nothing
         RWEB_Close
        
         For i = 0 To GasCount - 1
          
            rcSet.Filter = "Gas_Type=" & SqlChar(GasType(i, 0))
             
              ' & " (Gas_Table.Gas_Type=" & sqlchar(GasType(i, 0)) & "))" _
          ' Set rcSet = dbDummy.OpenRecordset(sSQL, dbOpenDynaset)
          ' On Error Resume Next
          ' rcSet.MoveLast
          ' On Error GoTo err_handler
            
            If rcSet.RecordCount > 0 Then
               rcSet.MoveFirst
               GasData = rcSet.GetRows(rcSet.RecordCount)
               nGasRows = UBound(GasData, 2)
              
               'Individual column process of UOM for speed
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "Gas_Top_Depth", GasData(0, Y))
                  If cu.Label = "ft" Then
                    GasData(0, Y) = Format(IIf(IsNull(X), 0, X), "0")
                  Else
                    GasData(0, Y) = Format(IIf(IsNull(X), 0, X), "0.0")
                  End If
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "Gas_Bottom_Depth", GasData(1, Y))
                  If cu.Label = "ft" Then
                    GasData(1, Y) = Format(IIf(IsNull(X), 0, X), "0")
                  Else
                    GasData(1, Y) = Format(IIf(IsNull(X), 0, X), "0.0")
                  End If
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "Total_Gas", GasData(3, Y))
                  GasData(3, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "C1", GasData(4, Y))
                  GasData(4, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "C2", GasData(5, Y))
                  GasData(5, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "C3", GasData(6, Y))
                  GasData(6, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "iC4", GasData(7, Y))
                  GasData(7, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "nC4", GasData(8, Y))
                  GasData(8, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "iC5", GasData(9, Y))
                  GasData(9, Y) = IIf(IsNull(X), 0, X)
               Next
              
               For Y = 0 To nGasRows
                  X = cu.getX("Gas_Table", "nC5", GasData(10, Y))
                  GasData(10, Y) = IIf(IsNull(X), 0, X)
               Next
              
'              For Y = 0 To rcSet.RecordCount - 1
'                X = cu.getX("Gas_Table", "Gas_Top_Depth", GasData(0, Y))
'                GasData(0, Y) = Format(IIf(IsNull(X), 0, X), "0.0")
'
'                X = cu.getX("Gas_Table", "Gas_Bottom_Depth", GasData(1, Y))
'                GasData(1, Y) = Format(IIf(IsNull(X), 0, X), "0.0")
'
'                X = cu.getX("Gas_Table", "Total_Gas", GasData(3, Y))
'                GasData(3, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "C1", GasData(4, Y))
'                GasData(4, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "C2", GasData(5, Y))
'                GasData(5, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "C3", GasData(6, Y))
'                GasData(6, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "iC4", GasData(7, Y))
'                GasData(7, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "nC4", GasData(8, Y))
'                GasData(8, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "iC5", GasData(9, Y))
'                GasData(9, Y) = IIf(IsNull(X), 0, X)
'
'                X = cu.getX("Gas_Table", "nC5", GasData(10, Y))
'                GasData(10, Y) = IIf(IsNull(X), 0, X)
'
'              Next
                
            End If
            
            
            Dim a As Integer
              
            If i <> 0 Then
               'Position to correct Gas Table
               If SelectBookmark("GasTable_" & GasType(i, 0)) Then
                  .Selection.MoveDown unit:=wdLine, Count:=3, Extend:=wdMove
               End If
            End If
            
            For Y = 0 To nGasRows 'rcSet.RecordCount - 1
                  
                .Selection.TypeText Trim(GasData(0, Y) & _
                    IIf(Trim(GasData(0, Y)) = Trim(GasData(1, Y)), "", _
                    " - " & GasData(1, Y)))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText Trim(GasData(3, Y))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText "" & Trim(GasData(4, Y))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText "" & Trim(GasData(5, Y))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText "" & Trim(GasData(6, Y))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText "" & Trim(GasData(7, Y))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText "" & Trim(GasData(8, Y))
                .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                .Selection.TypeText "" & Trim((GasData(9, Y) + GasData(10, Y)))
                
                If Y <> nGasRows Then 'rcSet.RecordCount - 1 Then
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                End If
            
            Next Y
            
            If i <> GasCount - 1 Then
               'DoEvents
               'Move to next table
               .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdMove
                
               'Move to left most column
               '.Selection.Tables(1).Cell(3, 1).Select
               .Selection.MoveLeft unit:=wdCell, Count:=7, Extend:=wdMove
             Else
               .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdMove
            End If
        '   Set rcSet = Nothing
         Next i
        
      End If   'If Err.Number = 0 Then
       
    '   Set rcSet = Nothing
        
    ElseIf chkGas.Value = 1 Then
      If SelectBookmark("Gas") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=6, Extend:=wdExtend
         .Selection.Delete
      End If
    ElseIf GasCount = 0 And chkGas.Value = 0 Then
      If SelectBookmark("Gas") Then
         .Selection.TypeText "No Gas Data"
         .Selection.MoveDown unit:=wdLine, Count:=3, Extend:=wdExtend
         .Selection.Delete
      End If
    End If
    
    
   'Calcimetry******************************************************************************
   On Error GoTo err_handler
    
   If chkSection(4).Value = 0 Or CalcimetryCount <> 0 Then
      If SelectBookmark("CalcimetryInterval") Then
         .Selection.TypeText Trim(UnitLabels(10))
         If SelectBookmark("Calcimetry") Then
            .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdMove
            For i = 0 To CalcimetryCount - 1
                If Trim(UnitLabels(10)) = "ft" Then
                    .Selection.TypeText Trim(CStr(Format(CalcimetryData(0, i), "0")) & " - " & CStr(Format(CalcimetryData(1, i), "0")))
               Else
                    .Selection.TypeText Trim(CStr(Format(CalcimetryData(0, i), "0.0")) & " - " & CStr(Format(CalcimetryData(1, i), "0.0")))
               End If
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText Trim("" & CalcimetryData(2, i))
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText Trim("" & CalcimetryData(3, i))
               If i <> CalcimetryCount - 1 Then
                  .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               End If
            Next i
            .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.TypeText Trim("" & txtSection(4).Text)
         End If   'Calcimetry bookmark exist
      End If
    '   Set rcSet = Nothing
    
   ElseIf chkSection(4).Value = 1 Then
      If SelectBookmark("Calcimetry") Then
         .Selection.MoveUp unit:=wdLine, Count:=2, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
   
   
   
   
   
   
   
   
   
   
    
    
    
    
   'Formation_Pressure ESTIMATION********************************************************
   On Error GoTo err_handler
   If chkSection(8).Value = 0 And Len(txtSection(8).Text) <> 0 Then
'      .ActiveDocument.Bookmarks("FormationPressure").Select
'      .Selection.TypeText Trim(CStr(frmMorning.txtSection(8)))
      BookmarkText "FormationPressure", Trim$(CStr(frmMorning.txtSection(8)))
   ElseIf chkSection(8).Value = 1 Or Len(txtSection(8).Text) = 0 Then
      If SelectBookmark("FormationPressure") Then
         .ActiveDocument.bookmarks("FormationPressure").Select
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
    
   'SAMPLE QUALITY***********************************************************************
   On Error GoTo err_handler
   If chkSection(5).Value = 0 And Len(txtSection(5).Text) <> 0 Then
'      .ActiveDocument.Bookmarks("SampleQuality").Select
'      .Selection.TypeText Trim(CStr(frmMorning.txtSection(5)))
      BookmarkText "SampleQuality", Trim$(CStr(frmMorning.txtSection(5)))
   ElseIf chkSection(5).Value = 1 Or Len(txtSection(5).Text) = 0 Then
      If SelectBookmark("SampleQuality") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
    
    
   'MUDLOGGING EQUIPMENT / PERSONELL******************************************************
   On Error GoTo err_handler
    
   If chkSection(7).Value = 0 And Len(txtSection(7).Text) <> 0 Then
'      .ActiveDocument.Bookmarks("MudLogging").Select
'      .Selection.TypeText Trim(CStr(frmMorning.txtSection(7)))
      BookmarkText "MudLogging", Trim$(CStr(frmMorning.txtSection(7)))
   ElseIf chkSection(7).Value = 1 Or Len(txtSection(7).Text) = 0 Then
      If SelectBookmark("Mudlogging") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
    
   'MWD***********************************************************************************
   On Error GoTo err_handler
    
   If chkSection(6).Value = 0 And Len(txtSection(6).Text) <> 0 Then
'      .ActiveDocument.Bookmarks("MWD").Select
'      .Selection.TypeText Trim(CStr(frmMorning.txtSection(6)))
      BookmarkText "MWD", Trim$(CStr(frmMorning.txtSection(6)))
   ElseIf chkSection(6).Value = 1 Or Len(txtSection(6).Text) = 0 Then
      If SelectBookmark("MWD") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
    
   'WIRELINE LOGGING SECTION *************************************************************
   On Error GoTo err_handler
    
   If chkSection(9).Value = 0 Then
      If Len(txtSection(9).Text) <> 0 Then
         '.ActiveDocument.Bookmarks("WirelineText").Select
         '.Selection.TypeText Trim(CStr(frmMorning.txtSection(9)))
         BookmarkText "WirelineText", Trim$(CStr(frmMorning.txtSection(9)))
            
      ElseIf Len(txtSection(9).Text) = 0 Then
         If SelectBookmark("WirelineText") Then
            .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
            .Selection.Delete
         End If
      End If
        
      If Len(lLoggingSuite) <> 0 Then
         '.ActiveDocument.Bookmarks("MudWtUnits").Select
         '.Selection.TypeText Trim(UnitLabels(11))
         BookmarkText "MudWtUnits", Trim$(UnitLabels(11))
            
     '       .ActiveDocument.Bookmarks("MudWeight").Select
     '       .Selection.TypeText Trim(UnitLabels(11))
            
         '.ActiveDocument.Bookmarks("KClConc").Select
         '.Selection.TypeText Trim(UnitLabels(12))
         BookmarkText "KClConc", Trim$(UnitLabels(12))
         
         '.ActiveDocument.Bookmarks("ClConc").Select
         '.Selection.TypeText Trim(UnitLabels(14))
         BookmarkText "ClConc", Trim$(UnitLabels(14))
         
         '.ActiveDocument.Bookmarks("BariteConc").Select
         '.Selection.TypeText Trim(UnitLabels(13))
         BookmarkText "BariteConc", Trim$(UnitLabels(13))
         
         '.ActiveDocument.Bookmarks("ResistivityMudUnit").Select
         '.Selection.TypeText Trim(UnitLabels(15))
         BookmarkText "ResistivityMudUnit", Trim$(UnitLabels(15))
         
         '.ActiveDocument.Bookmarks("ResistivityMudFiltrateUnit").Select
         '.Selection.TypeText Trim(UnitLabels(16))
         BookmarkText "ResistivityMudFiltrateUnit", Trim$(UnitLabels(16))
         
         '.ActiveDocument.Bookmarks("ResistivityMudCakeUnit").Select
         '.Selection.TypeText Trim(UnitLabels(17))
         BookmarkText "ResistivityMudCakeUnit", Trim$(UnitLabels(17))
         
         '.ActiveDocument.Bookmarks("LogFromDepth").Select
         '.Selection.TypeText Trim(UnitLabels(20))
         BookmarkText "LogFromDepth", Trim$(UnitLabels(20))
         
         '.ActiveDocument.Bookmarks("LogToDepth").Select
         '.Selection.TypeText Trim(UnitLabels(21))
         BookmarkText "LogToDepth", Trim$(UnitLabels(21))
         
         '.ActiveDocument.Bookmarks("RepeatFromDepth").Select
         '.Selection.TypeText Trim(UnitLabels(22))
         BookmarkText "RepeatFromDepth", Trim$(UnitLabels(22))
         
         '.ActiveDocument.Bookmarks("RepeatToDepth").Select
         '.Selection.TypeText Trim(UnitLabels(23))
         BookmarkText "RepeatToDepth", Trim$(UnitLabels(23))
        
'Create Oil Based Mud Section
         If SelectBookmark("MudData") Then
            'ActiveDocument.Tables(4).Range.Select
              
            .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdExtend
            .Selection.Copy
            .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
            '.Selection.TypeText GasType(0, 1)
            
            .Selection.MoveDown unit:=wdLine, Count:=5, Extend:=wdMove
            .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.TypeText Chr$(13)
            'Q = 1
        
        
        
            'For i = 0 To GasCount - 2
                .Selection.Paste
                .Selection.MoveUp unit:=wdLine, Count:=5, Extend:=wdMove
                '.Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdMove
                '.Selection.MoveUp Unit:=wdLine, Count:=1, Extend:=wdMove
                
                .Selection.TypeText "OIL BASED " ' GasType(Q, 1)
            '    Q = Q + 1
            '    .Selection.MoveDown Unit:=wdLine, Count:=5, Extend:=wdMove
            'Next i
            
            
            '.ActiveDocument.Bookmarks("gas").Select
            '.Selection.MoveDown Unit:=wdLine, Count:=4, Extend:=wdMove
        
            If SelectBookmark("MudData") Then
               .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
               .Selection.TypeText "WATER BASED " ' GasType(Q, 1)
               .Selection.MoveDown unit:=wdLine, Count:=3, Extend:=wdMove
            End If
            
            If SelectBookmark("MudData") Then
               .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdMove
            
               '                      0                1          2             3             4
               ' sSQL = "SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Viscosity, Mud_Weight, " _
               '             5             6         7         8            9                10
               '   & "[Mud Fluid_Loss], Mud_pH, Mud_PV, Mud_YP, [Mud Solids_pc], [Mud KCL_pc], " _
               '             11             12              13             14                 15
               '   & "Mud_Salinity, Mud_Chlorides, Mud_NaCl_Eqv, Mud_Barite_pc, Estimated_Rmf, " _
               '            16                        17                 18           19         20
               '   & "Electrical_Stability, Ester_Water_Ratio, WP_Salinity, WP_CaCl2, TracerName, " _
               '            21            22             23                  24                    25
               '   & "TracerValue, [Hot_Mud_Weight], Sample_From, Date_Time_Circ_Stopped, Circ_Time, " _
               '       26  27   28    29
               '   & "Rm, Rmf, Rmc, Comments FROM Wireline_Mud_Table"
               
               
               
               
               'Output the Water based Mud
            
               Dim bHaveDoneWaterMud As Boolean
               bHaveDoneWaterMud = False
   
               For i = 0 To iMudCount - 1
                  If MudData(1, i) = "W" Then
                     'Moved and changed from bottom of loop
                     If bHaveDoneWaterMud Then
                        .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     End If
                     
                     .Selection.TypeText Format(MudData(0, i), "dd-Mmm-yyyy") 'Trim(CStr(MudData(0, i)))  ' Date_Mud_Check
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(2, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(2, i))) ' Mud_Name
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(4, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(4, i))) ' Mud_Weight
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(6, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(6, i))) ' pH
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(10, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(10, i))) ' KCL
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(12, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(12, i))) ' Chlorides
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(14, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(14, i))) ' Barite
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(26, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(26, i))) ' Rm
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(27, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(27, i))) ' Rmf
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(28, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(28, i))) ' Rmc
                     End If
   '                  If i <> iMudCount - 1 Then
   '                     .Selection.MoveRight Unit:=wdCell, Count:=1, Extend:=wdMove
   '                  End If
                     bHaveDoneWaterMud = True
                  End If
               
               Next i
               
               'Move to Oil based mud data Headings
               .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdMove
               If bHaveDoneWaterMud Then
                  .Selection.MoveLeft unit:=wdCell, Count:=5, Extend:=wdMove  'Position if printed Water based
               Else
                  .Selection.MoveRight unit:=wdCell, Count:=4, Extend:=wdMove 'Position if no Water based data exists also
               End If
               
               .Selection.TypeText "PV" & vbCr & "(" & UnitLabels(41) & ")"
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText "YP" & vbCr & "(" & UnitLabels(42) & ")"
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText "Elec. Stab." & vbCr & "(" & UnitLabels(37) & ")"
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText "Est. Water. Ratio"
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText "Salinity" & vbCr & "(" & UnitLabels(39) & ")"
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               .Selection.TypeText "CaCl2" & vbCr & "(" & UnitLabels(40) & ")"
               
               'Move to first line
               .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
               '.Selection.MoveDown Unit:=wdLine, Count:=1, Extend:=wdMove
               '.Selection.MoveLeft Unit:=wdCell, Count:=9, Extend:=wdMove
               
               'Oil based Mud headings
               
               'Output the Oil based Mud
               Dim bHaveDoneOilMud As Boolean
               bHaveDoneOilMud = False
               
               For i = 0 To iMudCount - 1
                  If MudData(1, i) = "O" Then
                     If bHaveDoneOilMud Then
                        .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     End If
                     .Selection.TypeText Format(MudData(0, i), "dd-Mmm-yyyy") 'Trim(CStr(MudData(0, i)))  ' Date_Mud_Check
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(2, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(2, i))) ' Mud_Name
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(4, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(4, i))) ' Mud_Weight
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(6, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(6, i))) ' pH
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(7, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(7, i))) ' PV
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(8, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(8, i))) ' YP
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(16, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(16, i))) ' Electrical_Stability
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(17, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(17, i))) ' Ester_Water_Ratio
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(18, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(18, i))) ' WP_Salinity
                     End If
                     .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                     If Not IsNull(MudData(19, i)) Then
                        .Selection.TypeText Trim(CStr(MudData(19, i))) ' WP_CaCl2
                     End If
                     'If i <> iMudCount - 1 Then
                     '   .Selection.MoveRight Unit:=wdCell, Count:=1, Extend:=wdMove
                     'End If
                     bHaveDoneOilMud = True
                  End If
               
               Next i
            End If   'MudData bookmark exist?
            
            '.ActiveDocument.Bookmarks("MaxBHTUnit").Select
            '.Selection.TypeText Trim(UnitLabels(24))
            BookmarkText "MaxBHTUnit", Trim$(UnitLabels(24))
            
            '.ActiveDocument.Bookmarks("MaxBHTDepthUnit").Select
            '.Selection.TypeText Trim(UnitLabels(25))
            BookmarkText "MaxBHTDepthUnit", Trim$(UnitLabels(25))
            
            If SelectBookmark("RunSummary") Then
               .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdMove
         '                         0                1                2                 3
         '      sSQL = "SELECT Run_Number, Log_From_Depth, Log_To_Depth, Repeat_From_Depth, " _
         '                   4              5         6            7                 8
         '        & "Repeat_to_Depth, Comments, Run_Date, Tool_String, Date_Time_On_Bottom, " _
         '               9           10             11               12
         '        & "Max_BHT , MaxBHTDepth, Date_Mud_Check, Useforhorner FROM Wireline_Run_Table" _

               'populate the Wireline_Run_Table
               For i = 0 To iRunCount - 1
                   .Selection.TypeText Trim(CStr(RunData(0, i)))  ' Run_Number
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   .Selection.TypeText Trim(CStr(RunData(7, i))) ' Tool_String
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   .Selection.TypeText Format(RunData(1, i), "###0.0") ' Log_From_Depth
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   .Selection.TypeText Format(RunData(2, i), "###0.0") ' Log_To_Depth
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   .Selection.TypeText Format(RunData(3, i), "###0.0") ' Repeat_From_Depth
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   .Selection.TypeText Format(RunData(4, i), "###0.0") ' Repeat_to_Depth
                   .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   .Selection.TypeText Trim(CStr(RunData(5, i))) ' Comments
                   If i <> iRunCount - 1 Then
                      .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                   End If
               Next i
            End If   'RunSummary bookmark exist
            
            If SelectBookmark("TemperatureData") Then
               '.ActiveDocument.Tables(6).Range.Select
               If iMudCount > 1 Then
                   .Selection.MoveDown unit:=wdLine, Count:=7, Extend:=wdExtend
                   .Selection.Copy
                   .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
                   For i = 0 To iMudCount - 2
                       .Selection.Paste
                   Next i
               End If
            End If
            
            i = 0
            
            If SelectBookmark("TemperatureData") Then
               Dim bDoneRun As Boolean
               
               For Y = 0 To iMudCount - 1
                   Dim sTimeDiff As String
                   i = 0
                   .Selection.EndKey unit:=wdLine
                   .Selection.TypeText Format(MudData(0, Y), "dd-Mmm-yyyy")
                   .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
                   .Selection.EndKey unit:=wdLine
                   .Selection.TypeText Format(MudData(24, Y), "dd-Mmm-yyyy hh:mm AM/PM")
                   .Selection.MoveDown unit:=wdLine, Count:=1, Extend:=wdMove
                   .Selection.EndKey unit:=wdLine
                   .Selection.TypeText Format(MudData(25, Y), "0.00") & " " & cu.Label("Wireline_Mud_Table", "Circ_Time") '" h"
                   .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdMove
                   
                   .Selection.Tables(1).Cell(2, 1).Select
                   bDoneRun = False
                   For i = 0 To iRunCount - 1
                       If RunData(11, i) = MudData(30, Y) Then
                           If bDoneRun Then
                              .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           End If
                           .Selection.TypeText Trim(CStr(RunData(0, i)))  ' Run_Number
                           .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           .Selection.TypeText Trim(CStr(RunData(6, i))) ' Run_Date
                           .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           .Selection.TypeText Trim(CStr(RunData(7, i))) ' Tool_String
                           .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           .Selection.TypeText Format(RunData(9, i), "###0.00") ' Max_BHT
                           .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           .Selection.TypeText Format(RunData(10, i), "###0.0") ' Max_BHT_depth
                           .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           .Selection.TypeText Format(RunData(8, i), "dd-Mmm-yyyy HH:mm") ' Date Time Logger On Bottom
                           .Selection.MoveRight unit:=wdCell, Count:=1, Extend:=wdMove
                           sTimeDiff = ""
                           On Error Resume Next
                           sTimeDiff = Format(CStr((DateDiff("s", MudData(24, Y), RunData(8, i)) / 3600)), "##0.00")
                           .Selection.TypeText Trim(sTimeDiff) ' Date Time Logger On Bottom
                           On Error GoTo err_handler
                           'If i <> iRunCount - 1 Then
                           '   .Selection.MoveRight Unit:=wdCell, Count:=1, Extend:=wdMove
                           'End If
                           bDoneRun = True
                       End If
                   Next i
                   If Y <> iMudCount - 1 Then
                       .Selection.MoveDown unit:=wdLine, Count:=4, Extend:=wdMove
                       If Not bDoneRun Then
                           .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
                       End If
                   End If
               Next Y
            End If   'TemperatureData Bookmark exist
            
         End If   'MudData Bookmark exist?
         
      ElseIf Len(lLoggingSuite) = 0 And Len(txtSection(9).Text) <> 0 Then
         If SelectBookmark("MudData") Then
            .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
            .Selection.MoveDown unit:=wdLine, Count:=19, Extend:=wdExtend
            .Selection.Delete
         End If
      ElseIf Len(lLoggingSuite) = 0 And Len(txtSection(9).Text) = 0 Then
         If SelectBookmark("Wireline") Then
            .Selection.MoveDown unit:=wdLine, Count:=25, Extend:=wdExtend
            .Selection.Delete
         End If
      End If
   ElseIf chkSection(9).Value = 1 Then
      If SelectBookmark("Wireline") Then
         .Selection.MoveDown unit:=wdLine, Count:=25, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
   
   'FORMATION TOPS**************************************************************************
   If chkSection(10).Value = vbChecked Then 'Formation Tops is not selected
      RemoveFormationTopsSectionFromDocument vbWord
   Else
      ShowFormationTops vbWord
   End If
   
  'SURVEYS*********************************************************************************
  If chkSection(11).Value = vbChecked Then
    RemoveWellSurveySectionFromDocument vbWord
  Else
    ShowSurvey vbWord
  End If
    
   'REMARKS*******************************************************************************
   On Error GoTo err_handler
   If chkSection(3).Value = 0 And Len(txtSection(3).Text) <> 0 Then
      '.ActiveDocument.Bookmarks("Remarks").Select
      '.Selection.TypeText Trim(CStr(frmMorning.txtSection(3)))
      BookmarkText "Remarks", Trim$(CStr(frmMorning.txtSection(3)))
   ElseIf chkSection(3).Value = 1 Or Len(txtSection(3).Text) = 0 Then
      If SelectBookmark("Remarks") Then
         .Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
         .Selection.MoveDown unit:=wdLine, Count:=2, Extend:=wdExtend
         .Selection.Delete
      End If
   End If
    

  
    'WELLSITE GEOLOGISTS*******************************************************************
    
'    .ActiveDocument.Bookmarks("Geologists").Select
'    .Selection.TypeText Trim(GeoData)
   BookmarkText "Geologists", Trim$(GeoData)
    
End With

'   Set rcSet = Nothing
'   Set vbWord = Nothing
'   'Set dbdummy = Nothing
'
'   Screen.MousePointer = vbDefault

   GoTo exit_sub

notloaded:
   Screen.MousePointer = vbDefault
   'MsgBox "Not loaded"
   If Err.Number = 429 Then
      'MsgBox "429"
      Err.Number = 0
      On Error GoTo err_handler
      Set vbWord = CreateObject("Word.Application")
      'If Err.Number = 429 Then
      '    MsgBox "429 again"
      '    ThisModule = Me.Name & ".Command1_Click"
      '    LogError Err.Number, Err.Description & vbCrLf & vbCrLf & "Make sure Microsoft Word is installed correctly.", ThisModule
      '    Resume exit_sub
      'End If
      'MsgBox "Loaded"
      GoTo WordLoaded
      'Resume Next
   End If

exit_sub:
   ReleaseObject rcSet
   ReleaseObject vbWord
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
  
err_handler:
   ThisModule = Me.Name & ".Command1_Click"
   
   lErrNo = Err.Number
   sErrDesc = Err.Description
   
   If Err.Number = 429 Then
      'MsgBox "429 again"
      LogError Err.Number, Err.Description & vbCrLf & vbCrLf & "Make sure Microsoft Word is installed correctly.", ThisModule
   Else
      LogError Err.Number, Err.Description, ThisModule
   End If
   
   If lErrNo = 94 Then
      Resume Next
   Else
      Resume exit_sub
   End If
  
End Sub

Private Sub BookmarkText(ByVal szBookmarkName As String, ByVal szText As String)
   
   On Error Resume Next 'Ignore Bookmark error
   With vbWord
      Err.Clear
      .ActiveDocument.bookmarks(szBookmarkName).Select
      If Err.Number = 0 Then
         .Selection.TypeText szText
      End If
   End With
   
End Sub


Private Function SelectBookmark(ByVal szBookmarkName As String) As Boolean
   
   On Error Resume Next 'Ignore Bookmark error
   Err.Clear
   vbWord.ActiveDocument.bookmarks(szBookmarkName).Select
   If Err.Number = 0 Then
      SelectBookmark = True
   End If
   
End Function


Private Sub Form_Activate()
    ControlsChanged Me, bNewDate
    tabMorning.SetFocus
    tabMorning.Tab = 0
    txtMorning(1).SetFocus
End Sub


Private Function getLastTotalCost() As Double
   Dim sSql As String
   Dim rs As ADODB.Recordset
   Dim result As Double
   
   result = 0
   
   sSql = "SELECT TOP 1 * FROM Morning_Report_Table " _
        & " WHERE HoleID = " & SqlChar(Current.Well.HoleID) _
        & " ORDER BY [Report_Date] DESC, Report_Number DESC"

    Set rs = New ADODB.Recordset 'db.OpenRecordset(sSQL, dbOpenDynaset)
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    If rs.RecordCount > 0 Then
      result = IIf(rs.Fields("Daily_Total_Cost") Is Nothing, 0, rs.Fields("Daily_Total_Cost").Value)
    End If
    
    getLastTotalCost = result
End Function

Private Sub Form_Load()

Dim lNewSequence As Long
Dim lNewReportNo As Double
Dim rsDummy As ADODB.Recordset
Dim aMorning As Variant
Dim aFMorning As Variant
Dim aMudCommon As Variant
Dim aFMudCommon As Variant
Dim aWater As Variant
Dim aFWater As Variant
Dim aSection As Variant
Dim aFSection As Variant
Dim i As Integer
Dim sSql As String
Dim newMRAuto As String
Dim X As Variant
Dim sCap As String

   On Error Resume Next
   blnIsLoading = True
   
   'Dummy data binding so we can get DataChanged flag
   Dim objDummy As Data
   mxtxDailyTotalCost.DataField = "Daily_Total_Cost"
   Set mxtxDailyTotalCost.dataSource = objDummy

Screen.MousePointer = vbHourglass

   FontFormControls Me
   tabMud.Enabled = bWriteOK

   tbrInterpolateMidnight.ImageList = mdiGeois.imlInterpolate
   'tbrInterpolateMidnight.DisabledImageList = mdiGeois.imlInterpolateDisabled
   tbrInterpolateMidnight.Buttons(1).Image = 1

   tbrInterpolatePrevious.ImageList = mdiGeois.imlInterpolate
   'tbrInterpolateSixAM.DisabledImageList = mdiGeois.imlInterpolateDisabled
   tbrInterpolatePrevious.Buttons(1).Image = 1

   tbrInterpolateSixAM.ImageList = mdiGeois.imlInterpolate
   'tbrInterpolateSixAM.DisabledImageList = mdiGeois.imlInterpolateDisabled
   tbrInterpolateSixAM.Buttons(1).Image = 1

   tbrSurvey.ImageList = mdiGeois.imlInterpolate
   'tbrInterpolateSixAM.DisabledImageList = mdiGeois.imlInterpolateDisabled
   tbrSurvey.Buttons(1).Image = "imgRefresh" '"imgSurvey"


    On Error GoTo err_handler

    Me.Left = mdiGeois.Left + (mdiGeois.Width - Me.Width) / 2
    Me.Top = mdiGeois.Top + (mdiGeois.Height - Me.Height) / 4


    'set units conversion object
    Set cu = frmMorningDate.cu
    stbl = "Morning_Report_Table"

    bFirstTime = True
    bNewDate = frmMorningDate.bNewDate
    lExistingSequence = frmMorningDate.lExistingSequence
    dDate = frmMorningDate.dDate
    DoValidation = False
    tabMorning.Tab = 0
    frmMorning.Caption = "Daily Geological Report - " & Trim(Current.Well.Name) & " - " & Trim(Str$(dDate)) & "."


'MsgBox ("1")

   'Check Reporting Period
   b6AM = False

   Set rsDummy = New ADODB.Recordset
   'rsDummy.CursorLocation = adUseClient
   sSql = "SELECT ReportPeriod FROM tblAdmin"
   RWEB_Open
   rsDummy.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rsDummy.ActiveConnection = Nothing
   RWEB_Close
   If rsDummy.State = adStateOpen Then
      If Not rsDummy.EOF Then
         If Not IsNull(rsDummy.Fields("ReportPeriod").Value) Then
            If rsDummy.Fields("ReportPeriod").Value = 1 Then
               b6AM = True
            End If
         End If
      End If
   End If
   ReleaseObject rsDummy

'MsgBox ("2")


    ' Setup well data source
    sSql = "SELECT * FROM Well_Table WHERE [Seq] = " & SqlChar(Current.Well.ID)
    Set rs_Well = New ADODB.Recordset  'db.OpenRecordset(sSQL, dbOpenForwardOnly)
    rs_Well.CursorLocation = adUseClient
    RWEB_Open
    rs_Well.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Well.ActiveConnection = Nothing
    RWEB_Close

    'Set datum elevation (should be before displaying any value in text boxes)
    If Not IsNull(rs_Well("Rig_RT_above_Datum")) Then
        dblDatumElevation = ToSelectedUnitSystem(TABLE_NAME_WELL, "Rig_RT_above_Datum", rs_Well("Rig_RT_above_Datum"))
    End If

    ' Pull in all reports with Well/Date key
    sSql = "SELECT * FROM Morning_Report_Table " _
        & " WHERE HoleID = " & SqlChar(Current.Well.HoleID) _
        & " ORDER BY [Report_Date],Report_Number"

    Set rs_Morning = New ADODB.Recordset 'db.OpenRecordset(sSQL, dbOpenDynaset)
    rs_Morning.CursorLocation = adUseClient
    RWEB_Open
    rs_Morning.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Morning.ActiveConnection = Nothing
    RWEB_Close

    ' Setup morning report data source
    If bNewDate Then
        Dim dblTotalCost As Double
        ' Get a new sequence number
        If (rs_Morning.RecordCount = 0) Then
            lNewSequence = 1
            lNewReportNo = 1
        Else
            rs_Morning.MoveFirst
            rs_Morning.Find "Report_Number = " & bExistingReportNo
            
            If rs_Morning.EOF Then
                rs_Morning.MoveLast
                LoadFields
                dblTotalCost = getLastTotalCost 'CDbl(txtDailyTotalCost.Text)
                If Right(rs_Morning.Fields("Report_Number").Value, 2) = 0.5 Then
                    lNewSequence = rs_Morning.Fields("Seq").Value + 1
                    lNewReportNo = rs_Morning.Fields("Report_Number").Value + 0.5
     '              Label2(11).Caption = "Midnight_Depth"
                Else

                    lNewSequence = rs_Morning.Fields("Seq").Value + 1
                    lNewReportNo = rs_Morning.Fields("Report_Number").Value + 1
     '              Label2(11).Caption = "Midnight_Depth"
                End If

            Else
                rs_Morning.MoveLast
                LoadFields
                dblTotalCost = getLastTotalCost 'CDbl(txtDailyTotalCost.Text)
                lNewSequence = rs_Morning.Fields("Seq").Value + 1
                lNewReportNo = bNewReportNumber 'rs_Morning.Fields("Report_Number").Value + 0.5
      '         Label2(11).Caption = "Midnight_Depth"
            End If
        End If
        bNewReportNumber = 0
        bExistingReportNo = 0

        'AS-20130729 show dates
        showDates

        ' Add a new record, fill in defaults
        rs_Morning.AddNew

    On Error Resume Next
TryAgain:
        newMRAuto = CreateGUID
        rs_Morning.Fields("MRAuto").Value = newMRAuto
        If Err.Number = -2147217887 Then
           Err.Clear
           GoTo TryAgain
        End If
    On Error GoTo err_handler

        rs_Morning.Fields("HoleId") = Current.Well.HoleID
        rs_Morning.Fields("Report_Date") = dDate
        rs_Morning.Fields("Seq") = lNewSequence
        rs_Morning.Fields("Report_Number") = lNewReportNo
        rs_Morning.Update
    '   rs_Morning.Bookmark = rs_Morning.LastModified
        LoadFields
        rs_Morning.Fields("Daily_Total_Cost") = dblTotalCost
        rs_Morning.Update
        lExistingSequence = rs_Morning.Fields("MRAuto").Value
    Else
        If bEditMorning = False Then      '  Second report for the Same Day is generated here
            rs_Morning.AddNew
            rs_Morning.Fields("HoleID") = Current.Well.HoleID
            rs_Morning.Fields("Report_Date") = dDate
            rs_Morning.Fields("Seq") = lNewSequence
            rs_Morning.Fields("Report_Number") = CDbl(lNewReportNo) + 0.5
            rs_Morning.Update
        '   rs_Morning.Bookmark = rs_Morning.LastModified
            LoadFields
            lExistingSequence = newMRAuto
         '  Label2(11).Caption = "Midnight_Depth"
        Else
            rs_Morning.MoveFirst
            rs_Morning.Find "[MRAuto] = " & SqlChar(lExistingSequence)
            If rs_Morning.EOF Then
               MsgBox "Error : No records located for this Data " & Str(dDate), vbInformation + vbOKOnly
               blnIsLoading = False
               Exit Sub
            End If
            LoadFields
            If Right(rs_Morning.Fields("Report_Number").Value, 2) = 0.5 Then
     '           Label2(11).Caption = "Midnight_Depth"
            Else
     '           Label2(11).Caption = "Midnight_Depth"
            End If
        End If
    End If

'MsgBox ("3")


    bmCurrentReport = rs_Morning.Bookmark
    'Check Pointer Position in Recordset.
    Dim bm As Variant
    Dim icount As Integer
    With rs_Morning
        bm = .Bookmark
        On Error Resume Next

        .MoveNext
        If .EOF Then
            btnNext.Enabled = False
            bLast = False
        Else
            btnNext.Enabled = True
            bLast = True
        End If
        .Bookmark = bm
        .MovePrevious
        If .BOF Then
            btnPrevious.Enabled = False
            bPrevious = False
        Else
            btnPrevious.Enabled = True
            bPrevious = True
        End If
        .Bookmark = bm
        On Error GoTo err_handler
    End With

    'Set up Calendar
    'calDates.Year = Year(dDate)
    'calDates.Month = Month(dDate)
    'calDates.Day = Day(dDate)
    'calDates.Refresh
    mvCalDates.Year = Year(dDate)
    mvCalDates.Month = Month(dDate)
    mvCalDates.Day = Day(dDate)
    mvCalDates.Refresh
    lblDate.Caption = Format(dDate, "ddd, mmm d yyyy")

   

    ' Set up the correct oil/water tab
    Dim sType As String
    sType = "" & rs_Morning.Fields("Type").Value
    Select Case sType
        Case "W"
            tabMud.Tab = 0
        Case "O"
            tabMud.Tab = 1
        Case ""
            tabMud.Tab = 0
    End Select
    
    

'    ' Setup Days from Location/Spud
'    ' Modified by PB on the 4/7/97 - Added Morning Report_Number Field.
'    If Not IsNull(rs_Well.fields("Date_On_Location")) Then
'        nDec6AMDOL = GetDecimalDigits(Project.ID, "funcAutoCalc", "6AMDOL")
'        sFmt6AMDOL = SetSurveyFieldFormat(nDec6AMDOL)
'        If Not b6AM Then
'            txtDayLocation.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("23:59:59")) - rs_Well.fields("Date_On_Location")), sFmt6AMDOL)) '"###0.00"))
'        Else
'            txtDayLocation.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("05:59:59")) - rs_Well.fields("Date_On_Location")), sFmt6AMDFS)) '"###0.00"))
'        End If
'    Else
'        txtDayLocation.Text = "0.00"
'    End If

'    If Not IsNull(rs_Well.fields("Spud_Date")) Then
'        nDec6AMDFS = GetDecimalDigits(Project.ID, "funcAutoCalc", "6AMDFS")
'        sFmt6AMDFS = SetSurveyFieldFormat(nDec6AMDFS)
'        If Not b6AM Then
'            txtDaySpud.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("23:59:59")) - rs_Well.fields("Spud_Date")), sFmt6AMDFS)) '"###0.00"))
'        Else
'            txtDaySpud.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("05:59:59")) - rs_Well.fields("Spud_Date")), sFmt6AMDFS)) '"###0.00"))
'        End If
'    Else
'        txtDaySpud.Text = "0.00"
'    End If

   ' Setup Days from Location/Spud
    ' Modified by PB on the 4/7/97 - Added Morning Report_Number Field.
    
    DaysFromSpud
    
'    'MsgBox ("1")
'    If IsNull(rs_Well.fields("IsBatchDrilling")) Or rs_Well.fields("IsBatchDrilling") = 0 Then
'      If Not IsNull(rs_Well.fields("Date_On_Location")) Then
'          If Not b6AM Then
'              txtDayLocation.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("23:59:59")) - rs_Well.fields("Date_On_Location")), "###0.00"))
'          Else
'              txtDayLocation.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("05:59:59")) - rs_Well.fields("Date_On_Location")), "###0.00"))
'          End If
'      Else
'          txtDayLocation.Text = "0.00"
'      End If
'      If Not IsNull(rs_Well.fields("Spud_Date")) Then
'          If Not b6AM Then
'              txtDaySpud.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("23:59:59")) - rs_Well.fields("Spud_Date")), "###0.00"))
'          Else
'              txtDaySpud.Text = Str$(Format((rs_Morning.fields("Report_Date").value + (TimeValue("05:59:59")) - rs_Well.fields("Spud_Date")), "###0.00"))
'          End If
'      Else
'          txtDaySpud.Text = "0.00"
'      End If
'    Else
'      'MsgBox ("2")
'      Dim ReportDate As Date
'
'      If Not b6AM Then
'          ReportDate = rs_Morning.fields("Report_Date").value + (TimeValue("23:59:59"))
'      Else
'          ReportDate = rs_Morning.fields("Report_Date").value + (TimeValue("05:59:59"))
'      End If
'
'
'
'      ' Setup well data source
'      Dim rs_Drilling_Phase As ADODB.Recordset
'      sSql = "select * from drilling_phase WHERE HoleId = " & SqlChar(Current.Well.HoleID) & " order by phase, start_section_date"
'      Set rs_Drilling_Phase = New ADODB.Recordset  'db.OpenRecordset(sSQL, dbOpenForwardOnly)
'      rs_Drilling_Phase.CursorLocation = adUseClient
'      RWEB_Open
'      rs_Drilling_Phase.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'      Set rs_Drilling_Phase.ActiveConnection = Nothing
'      RWEB_Close
'
'      Dim intI As Integer
'      Dim dateEndSection As Date
'      Dim selisihDays As Double
'      Dim totalSelisihDays As Double
'      totalSelisihDays = 0
'      If rs_Drilling_Phase.RecordCount > 0 Then
'         rs_Drilling_Phase.MoveFirst
'         For intI = 0 To rs_Drilling_Phase.RecordCount - 1
'            selisihDays = 0
'            If Not IsNull(rs_Drilling_Phase.fields("End_Section_Date")) Then
'               dateEndSection = rs_Drilling_Phase.fields("End_Section_Date")
'               selisihDays = DateDiff("h", rs_Drilling_Phase.fields("Start_Section_Date"), rs_Drilling_Phase.fields("End_Section_Date")) / 24
'            Else
'               dateEndSection = rs_Drilling_Phase.fields("Start_Section_Date")
'            End If
'
'            If dateEndSection < ReportDate Then
'               totalSelisihDays = totalSelisihDays + selisihDays
'            Else
'               selisihDays = DateDiff("h", dateEndSection, ReportDate) / 24
'               totalSelisihDays = totalSelisihDays + selisihDays
'               Exit For
'            End If
'
'            rs_Drilling_Phase.MoveNext
'         Next
'      End If
'
'
'      txtDayLocation.Text = Str$(Format(totalSelisihDays, "###0.00"))
'
'    End If
    
    

    'mxtxDailyCost.Text = "" & rs_Morning.fields("Daily_Cost").value
    
    ' Only allow Cancel when creating a new report
    If bNewDate Then
        btnCancel.Visible = True
    Else
        btnCancel.Visible = False
    End If

    'Get Previous Days Midnight / Six_am_Depth / and TVD Depths
    Set rsDummy = New ADODB.Recordset
    rsDummy.CursorLocation = adUseClient
    sSql = "SELECT * FROM Morning_Report_Table " _
        & " WHERE HoleID = " & SqlChar(Current.Well.HoleID) _
        & " ORDER BY Report_Number"
    RWEB_Open
    rsDummy.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsDummy.ActiveConnection = Nothing
    RWEB_Close

    'Set rsDummy = db.OpenRecordset("SELECT * FROM Morning_Report_Table " _
    ' & "WHERE ([Well Sequence] = " & Str$(WellID) & ")  ORDER BY Report_Number", dbOpenDynaset)

    If rsDummy.RecordCount > 0 Then
        rsDummy.MoveFirst
        rsDummy.Find "[MRAuto] = " & SqlChar(lExistingSequence)

        On Error Resume Next
        rsDummy.MovePrevious
        On Error GoTo err_handler
    End If

    With rsDummy
        If bNewDate And Not rsDummy.BOF Then
            aMorning = Array(3, 4, 9)
            aFMorning = Array("Pore_Pressure", "Dxc", "Bit_Size")
            aMudCommon = Array(0, 1, 2, 3, 4, 5, 6)
            aFMudCommon = Array("Mud_Type", "Mud_Weight", "Viscosity", "PV", "YP", "Fluid_Loss", "Solids_pc")
            aWater = Array(0, 1, 2, 3, 4, 5)
            aFWater = Array("pH", "Chlorides", "KCL_pc", "HGS_pc_or_ppb", "Oil_pc", "Water_pc")
'            aSection = Array(5, 6, 7, 9)
'            aFSection = Array("Sample_Data", "MWD_Data", "Mudlogging", "Wireline_Data", "24 hr Summary")

            'AS-20130812 copy Fm Pressure
            'aSection = Array(5, 6, 7, 8, 9)
            'aFSection = Array("Sample_Data", "MWD_Data", "Mudlogging", "Formation_Pressure", "Wireline_Data", "24 hr Summary")
            '20151012 Erwin -Add array member
            aSection = Array(5, 6, 7, 8, 9, 0, 1)
            aFSection = Array("Sample_Data", "MWD_Data", "Mudlogging", "Formation_Pressure", "Wireline_Data", "24 hr Summary", "Current_Operation")

            If Not .EOF Then

                'Perform output UOM conversions:-
                '--------------------------------
                ' Midnight_Depth
                Set fld = .Fields("Midnight_Depth")
                X = cu.getX(stbl, fld.Name, fld.Value)
                If Not bNewDate Then
                  txtMorning(0).Text = IIf(IsNull(X), "", Format(X, "0.0"))
                End If

                ' Last Survey Depth
                txtLastSurveyDepth.ForeColor = vbRed
                Set fld = .Fields("LastSurveyDepth")
                X = cu.getX(stbl, fld.Name, fld.Value)
                txtLastSurveyDepth.Text = IIf(IsNull(X), "", Format(X, "0.00"))

                ' Last Survey Inclination
                txtInclination.ForeColor = vbRed
                Set fld = .Fields("LastSurveyIncLination")
                X = cu.getX(stbl, fld.Name, fld.Value)
                txtInclination.Text = IIf(IsNull(X), "", Format(X, "0.00"))

                ' Last Survey Azimuth
                txtAzimuth.ForeColor = vbRed
                Set fld = .Fields("LastSurveyAzimuth")
                X = cu.getX(stbl, fld.Name, fld.Value)
                txtAzimuth.Text = IIf(IsNull(X), "", Format(X, "0.00"))

                For i = 0 To 2

                    txtMorning(aMorning(i)).ForeColor = vbRed
                    Set fld = .Fields(aFMorning(i))
                    X = fld.Value
                    If i <> 1 Then X = cu.getX(stbl, fld.Name, fld.Value)
                    If aMorning(i) <> 9 Then
                        If aMorning(i) <> 3 Then
                           txtMorning(aMorning(i)).Text = IIf(IsNull(X), "", Format(X, "0.0"))
                        Else
                           txtMorning(aMorning(i)).Text = IIf(IsNull(X), "", Format(X, "0.00")) 'Pore Pressure
                        End If
                    Else
                        'Bit Size
                        If cu.Label = "mm" Then
                           txtMorning(aMorning(i)).Text = IIf(IsNull(X), "", Format(X, "0"))
                        Else
                           txtMorning(aMorning(i)).Text = IIf(IsNull(X), "", Format(X, "0.00"))
                        End If
                    End If
                    sCap = lblMorning(aMorning(i)).Caption
                    If InStr(sCap, "(x)") > 0 Then
                        lblMorning(aMorning(i)).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
                            & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
                    End If
                Next i

                For i = 0 To 6
                    txtMudCommon(aMudCommon(i)).ForeColor = vbRed
                    Set fld = .Fields(aFMudCommon(i))
                    X = fld.Value
                    If i <> 0 Then X = cu.getX(stbl, fld.Name, fld.Value)
                    txtMudCommon(aMudCommon(i)).Text = IIf(IsNull(X), "", Format(X, "0.00"))
                    sCap = lblMud(i).Caption
                    If InStr(sCap, "(x)") > 0 Then
                        lblMud(aMudCommon(i)).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
                            & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
                    End If
                Next i

                For i = 0 To 5
                    txtWater(aWater(i)).ForeColor = vbRed
                    Set fld = .Fields(aFWater(i))
                    X = fld.Value
                    'If i <> 0 And i <> 2 And (i <> 3) And i <> 4 And i <> 5 Then x = cu.getX(stbl, fld.Name, fld.value)
                    If i <> 0 And i <> 2 And i <> 4 And i <> 5 Then X = cu.getX(stbl, fld.Name, fld.Value)  'AS-20131008, convert txtWater(3) also
                    txtWater(aWater(i)).Text = IIf(IsNull(X), "", Format(X, "0.00"))
                    sCap = lblWater(i).Caption
                    If InStr(sCap, "(x)") > 0 Then
                        lblWater(aWater(i)).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
                            & cu.Label & Mid(sCap, InStr(sCap, "(x") + 2)
                    End If
                Next i

'                For i = 0 To 3
                'AS-20130812 copy Fm Pressure
                For i = 0 To 4   '3
                    txtSection(aSection(i)).ForeColor = vbRed
                    txtSection(aSection(i)).Text = "" & .Fields(aFSection(i)).Value
                Next i
                '20151012 Erwin - Add for copy data previouse date (Cuurent Ops) to New Date (24 Hour)
                txtSection(aSection(6)).ForeColor = vbRed
                txtSection(aSection(6)).Text = "" & .Fields(aFSection(6)).Value
            Else
                txtPreviousDepth.Text = "0"
                txtPreviousTVDDepth.Text = "0"
            End If

            'Added MM 30/10/02
            If Not .BOF Then

               If Not b6AM Then
                  ' Midnight_Depth
                  Set fld = .Fields("Midnight_Depth")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
                  txtMorning(1).Text = IIf(IsNull(X), "", Format(X, "0.0")) 'YFC 20260708 Default Date same with previous data

                  ' Midnight_TVDRT
                  Set fld = .Fields("Midnight_TVDRT")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
                  txtMorning(8).Text = IIf(IsNull(X), "", Format(X, "0.0")) 'YFC 20260708 Default Date same with previous data
               Else
                  ' Midnight_Depth
                  Set fld = .Fields("Six_am_Depth")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
                  txtMorning(1).Text = IIf(IsNull(X), "", Format(X, "0.0")) 'YFC 20260708 Default Date same with previous data

                  ' Midnight_TVDRT
                  Set fld = .Fields("Current_TVD")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
                  txtMorning(8).Text = IIf(IsNull(X), "", Format(X, "0.0")) 'YFC 20260708 Default Date same with previous data
               End If
               txtDailyTotalCost.Text = mxtxDailyTotalCost.Text
            Else
                txtPreviousDepth.Text = "0"
                txtPreviousTVDDepth.Text = "0"
            End If

        Else
            If Not .BOF Then

               If Not b6AM Then
                  ' Midnight_Depth
                  Set fld = .Fields("Midnight_Depth")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
                  
                  
                  ' Midnight_TVDRT
                  Set fld = .Fields("Midnight_TVDRT")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               Else
                  ' Midnight_Depth
                  Set fld = .Fields("Six_am_Depth")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))

                  ' Midnight_TVDRT
                  Set fld = .Fields("Current_TVD")
                  X = cu.getX(stbl, fld.Name, fld.Value)
                  txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               End If

            Else
                txtPreviousDepth.Text = "0"
                txtPreviousTVDDepth.Text = "0"
            End If
        End If
    End With

    'Initialise value if Drilling Riserless Checkbox.
    chkRiserless.Value = 0
    chkLithology.Value = 0
    For i = 3 To 9
        chkSection(i).Value = 0
    Next i
    chkGas.Value = 0
    rsDummy.Close
    Set rsDummy = Nothing

    DoValidation = True


   If bNewDate Then
      ReadLastSurveyPoint
   End If

    'Annotate units labels
'    lblInclination.Caption = lblInclination.Caption & " " & Chr$(176)
'    lblAzimuth.Caption = lblAzimuth.Caption & " " & Chr$(176)

    lblPermanentDatum.Caption = "TVD" & Current.Well.ElevationCode

exit_sub:
    If Not (rs_Morning Is Nothing) Then
        Set rs_Morning.ActiveConnection = Nothing
    End If
    If Not (rs_Well Is Nothing) Then
        Set rs_Well.ActiveConnection = Nothing
    End If
    ReleaseObject rsDummy
    RWEB_Close
   Screen.MousePointer = vbDefault
   blnIsLoading = False
   Exit Sub

err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next 'exit_sub

End Sub

Function SetSurveyFieldFormat(ByVal nDecimals As Integer) As String
   If nDecimals > 0 Then
      SetSurveyFieldFormat = "0." & String$(nDecimals, "0")
   Else
      SetSurveyFieldFormat = "0"
   End If
End Function

Private Sub ReadLastSurveyPoint()
Dim sSql As String
Dim rsTmp As ADODB.Recordset
Dim oFld As ADODB.Field
Dim X As Variant

   On Error GoTo err_handler
   
   sSql = "SELECT Survey_Depth,Azimuth,Inclination,TVDRT ,Survey_Point_Type_ID "
   sSql = sSql & " FROM Dir_Survey_Hdr H INNER JOIN Dir_Survey_Station S ON H.Dir_Survey_ID=S.Dir_Survey_ID "
   sSql = sSql & " AND H.Hole_ID=" & SqlChar(Current.Well.HoleID)
   sSql = sSql & " AND H.Definitive_Survey<>0"
   sSql = sSql & " AND ((S.Survey_Point_Type_ID <>'Int') OR (S.Survey_Point_Type_ID IS NULL))"
   sSql = sSql & " ORDER BY Survey_Depth DESC"
      
   RWEB_Open
   Set rsTmp = New ADODB.Recordset
   rsTmp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rsTmp.ActiveConnection = Nothing
   RWEB_Close
   If rsTmp.State = adStateOpen Then
      If Not rsTmp.EOF Then
         If Not IsNull(rsTmp.Fields("Azimuth").Value) Then
            Set oFld = rsTmp.Fields("Azimuth")
            X = cu.getX("Dir_Survey_Station", oFld.Name, oFld.Value)
            txtAzimuth.Text = IIf(IsNull(X), "", Format(X, "0.00"))
         End If
      
         If Not IsNull(rsTmp.Fields("Inclination").Value) Then
            Set oFld = rsTmp.Fields("Inclination")
            X = cu.getX("Dir_Survey_Station", oFld.Name, oFld.Value)
            txtInclination.Text = IIf(IsNull(X), "", Format(X, "0.00"))
         End If
      
         If Not IsNull(rsTmp.Fields("Survey_Depth").Value) Then
            Set oFld = rsTmp.Fields("Survey_Depth")
            X = cu.getX("Dir_Survey_Station", oFld.Name, oFld.Value)
            txtLastSurveyDepth.Text = IIf(IsNull(X), "", Format(X, "0.00"))
         End If
      End If
   End If

exit_sub:
   ReleaseObject oFld
   ReleaseObject rsTmp
   Exit Sub
   
err_handler:
   Resume exit_sub
Resume
End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
'   rs_Well.Close
'   Set rs_Well = Nothing
   ReleaseObject rs_Well
'   rs_Morning.Close
'   Set rs_Morning = Nothing
   ReleaseObject rs_Morning
 ' db.Close
 ' Set db = Nothing
End Sub


Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame10_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame11_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame12_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame4_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame5_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame6_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame7_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame8_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub Frame9_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub mvCalDates_Click()
'
'Dim dDateClicked As Date
'Dim bError As Boolean
'Dim ctlTextBox As Variant
'Dim dThisDate As Date
'Dim rsClone As ADODB.Recordset
'Dim bm As Variant
'Dim X As Variant
'
'On Error GoTo err_handler
'
'
''dDateClicked = calDates.Value
'dDateClicked = mvCalDates.Value
'
'' Validate the Header tab
'bError = ValidateHeaderTab()
'' Validate the Mud tab
'If Not (bError) Then
'    bError = ValidateMudTab()
'End If
'
'If Not (bError) Then
'    If Not (rs_Morning.EOF) Then
'    'On Error Resume Next
'        UpdateMorning
'    End If
'    Set rsClone = New ADODB.Recordset
'    Set rsClone = rs_Morning.Clone
'    rsClone.Find "Report_Date = #" & Format(dDateClicked, "dd-Mmm-yyyy") & "#"
'    If rsClone.EOF Or rsClone.BOF Then
'        MsgBox "This Date not in record set, select another.", vbInformation + vbOKOnly, "No Record Found"
'       'btnCurrent_Click
'        'calDates = rs_Morning![Report_Date]
'        mvCalDates = rs_Morning![Report_Date]
'        Exit Sub
'    Else
'        bm = rsClone.Bookmark
'        rs_Morning.Bookmark = bm
'        LoadFields
'        lCurrentReport = rs_Morning![MRAuto]
'   '    bm = rs_Morning.Bookmark
'   '    rsClone.Bookmark = bm
'        On Error Resume Next
'        rsClone.MovePrevious
'        On Error GoTo err_handler
'        If Not rsClone.BOF Then
'fixme:
'            'txtPreviousDepth.Text = rsClone.Fields("Midnight_Depth").Value
'            'txtPreviousTVDDepth.Text = rsClone.Fields("Midnight_TVDRT")
'            If Not b6AM Then
'               ' Midnight_Depth
'               Set fld = rsClone.Fields("Midnight_Depth")
'               X = cu.getX(stbl, fld.Name, fld.Value)
'               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'
'               ' Midnight_TVDRT
'               Set fld = rsClone.Fields("Midnight_TVDRT")
'               X = cu.getX(stbl, fld.Name, fld.Value)
'               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'            Else
'               ' Midnight_Depth
'               Set fld = rsClone.Fields("Six_am_Depth")
'               X = cu.getX(stbl, fld.Name, fld.Value)
'               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'
'               ' Midnight_TVDRT
'               Set fld = rsClone.Fields("Current_TVD")
'               X = cu.getX(stbl, fld.Name, fld.Value)
'               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
'            End If
'
'            btnNext.Enabled = True
'            btnPrevious.Enabled = True
'        Else
'            btnNext.Enabled = True
'            btnPrevious.Enabled = False
'            txtPreviousDepth.Text = 0
'            txtPreviousTVDDepth.Text = 0
'        End If
'        Set rsClone = Nothing
'
'        DaysFromSpud
'        If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
'          If bNewDate Then
'            btnCancel.Visible = True
'          Else
'            btnCancel.Visible = False
'          End If
'          For Each ctlTextBox In frmMorning.Controls
'            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
'                If ctlTextBox.Name = "txtDate" Or _
'                            ctlTextBox.Name = "txtDayLocation" Or _
'                            ctlTextBox.Name = "txtDaySpud" Or _
'                            ctlTextBox.Name = "txtInfo" Then
'                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
'                Else
'                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR) 'vbWhite
'                End If
'            End If
'          Next
'        Else
'          btnCancel.Visible = False
'          For Each ctlTextBox In frmMorning.Controls
'            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
'                If ctlTextBox.Name = "txtDate" Or _
'                        ctlTextBox.Name = "txtDayLocation" Or _
'                        ctlTextBox.Name = "txtDaySpud" Or _
'                        ctlTextBox.Name = "txtInfo" Then
'                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
'                Else
'                    ctlTextBox.BackColor = &H80FFFF
'                End If
'            End If
'          Next
'        End If
'        dThisDate = rs_Morning.Fields("Report_Date").Value
'        lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
'        'calDates.Value = dThisDate
'        mvCalDates.Value = dThisDate
'        frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
'          & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
'          & " for the " & rs_Morning.Fields("Report_Date").Value
'
'    End If
'
'End If
'
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  ThisModule = Me.Name & ".calDates_Click"
'  LogError Err.Number, Err.Description, ThisModule
'  Resume exit_sub
End Sub


Private Sub mvCalDates_DateClick(ByVal DateClicked As Date)

Dim dDateClicked As Date
Dim bError As Boolean
Dim ctlTextBox As Variant
Dim dThisDate As Date
Dim rsClone As ADODB.Recordset
Dim bm As Variant
Dim X As Variant

On Error GoTo err_handler


'dDateClicked = calDates.Value
dDateClicked = mvCalDates.Value

' Validate the Header tab
bError = ValidateHeaderTab()
' Validate the Mud tab
If Not (bError) Then
    bError = ValidateMudTab()
End If
    
If Not (bError) Then
    If Not (rs_Morning.EOF) Then
    'On Error Resume Next
        UpdateMorning
    End If
    Set rsClone = New ADODB.Recordset
    Set rsClone = rs_Morning.Clone
    rsClone.Find "Report_Date = #" & Format(dDateClicked, "dd-Mmm-yyyy") & "#"
    If rsClone.EOF Or rsClone.BOF Then
        MsgBox "This Date not in record set, select another.", vbInformation + vbOKOnly, "No Record Found"
       'btnCurrent_Click
        'calDates = rs_Morning![Report_Date]
        mvCalDates = rs_Morning![Report_Date]
        Exit Sub
    Else
        bm = rsClone.Bookmark
        rs_Morning.Bookmark = bm
        LoadFields
        lCurrentReport = rs_Morning![mrAuto]
   '    bm = rs_Morning.Bookmark
   '    rsClone.Bookmark = bm
        On Error Resume Next
        rsClone.MovePrevious
        On Error GoTo err_handler
        If Not rsClone.BOF Then
fixme:
            'txtPreviousDepth.Text = rsClone.Fields("Midnight_Depth").Value
            'txtPreviousTVDDepth.Text = rsClone.Fields("Midnight_TVDRT")
            If Not b6AM Then
               ' Midnight_Depth
               Set fld = rsClone.Fields("Midnight_Depth")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               
               ' Midnight_TVDRT
               Set fld = rsClone.Fields("Midnight_TVDRT")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            Else
               ' Midnight_Depth
               Set fld = rsClone.Fields("Six_am_Depth")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
               
               ' Midnight_TVDRT
               Set fld = rsClone.Fields("Current_TVD")
               X = cu.getX(stbl, fld.Name, fld.Value)
               txtPreviousTVDDepth.Text = IIf(IsNull(X), "", Format(X, "0.0"))
            End If
            
            btnNext.Enabled = True
            btnPrevious.Enabled = True
        Else
            btnNext.Enabled = True
            btnPrevious.Enabled = False
            txtPreviousDepth.Text = 0
            txtPreviousTVDDepth.Text = 0
        End If
        Set rsClone = Nothing
            
        DaysFromSpud
        If rs_Morning.Fields("MRAuto").Value = lExistingSequence Then
          If bNewDate Then
            btnCancel.Visible = True
          Else
            btnCancel.Visible = False
          End If
          For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                            ctlTextBox.Name = "txtDayLocation" Or _
                            ctlTextBox.Name = "txtDaySpud" Or _
                            ctlTextBox.Name = "txtInfo" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR) 'vbWhite
                End If
            End If
          Next
        Else
          btnCancel.Visible = False
          For Each ctlTextBox In frmMorning.Controls
            If TypeOf ctlTextBox Is TextBox Or TypeOf ctlTextBox Is MaskEdBox Then
                If ctlTextBox.Name = "txtDate" Or _
                        ctlTextBox.Name = "txtDayLocation" Or _
                        ctlTextBox.Name = "txtDaySpud" Or _
                        ctlTextBox.Name = "txtInfo" Then
                    ctlTextBox.BackColor = NOEDIT_BACKCOLOUR '&HC0C0C0
                Else
                    ctlTextBox.BackColor = &H80FFFF
                End If
            End If
          Next
        End If
        dThisDate = rs_Morning.Fields("Report_Date").Value
        lblDate.Caption = Format(dThisDate, "ddd, mmm d yyyy")
        'calDates.Value = dThisDate
        mvCalDates.Value = dThisDate
        frmMorning.Caption = Trim(Current.Well.Name) & "   Daily Geological Report - " _
          & " # " & Str(rs_Morning.Fields("Report_Number").Value) _
          & " for the " & rs_Morning.Fields("Report_Date").Value
    
    End If
  
End If
  

exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".mvCalDates_DateClick()"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
End Sub

Private Sub mvCalDates_GotFocus()
lblHelp.Caption = mvCalDates.Tag
End Sub


Private Sub mxtxDailyCost_Change()
    txtDailyCost.Text = val(frmMorning.mxtxDailyCost.Text)
End Sub


Private Sub mxtxDailyCost_GotFocus()
    lblHelp.Caption = mxtxDailyCost.Tag
End Sub

Private Sub mxtxDailyCost_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub UpdateDailyTotalCost()
   Dim sSql As String
   Dim dailyTotalCostBefore As Currency
   Dim dailyCostBefore As Currency
   Dim dailyTotalCost As Currency
   Dim dailyCost As Currency
   Dim mrAuto As String
   Dim rcSet As New ADODB.Recordset
   Dim rcSetBefore As New ADODB.Recordset
   Dim intI As Integer
   
   On Error GoTo errhandler
   
   dailyTotalCostBefore = 0
   dailyCostBefore = 0
   
   sSql = "select top 1 MRAuto, isnull(Daily_Total_Cost,0) as Daily_Total_Cost  from Morning_Report_Table where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date < '" & Format(CDate(txtDate.Text), "yyyy-MM-dd") & "'   ORDER BY Report_Date desc"
   RWEB_Open
   rcSetBefore.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rcSetBefore.ActiveConnection = Nothing
   RWEB_Close
   If rcSetBefore.RecordCount > 0 Then
      rcSetBefore.MoveFirst
      dailyTotalCostBefore = CCur(rcSetBefore.Fields("Daily_Total_Cost"))
      dailyCostBefore = dailyTotalCostBefore - modMain.GetPostDillingCost - modMain.GetPreDillingCost
   End If
   
   
   sSql = "select MRAuto, isnull(Daily_Total_Cost,0) as Daily_Total_Cost  from Morning_Report_Table where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date >= '" & Format(CDate(txtDate.Text), "yyyy-MM-dd") & "'   ORDER BY Report_Date asc"
   RWEB_Open
   rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rcSet.ActiveConnection = Nothing
   RWEB_Close
   
   If rcSet.RecordCount > 0 Then
       rcSet.MoveFirst
       RWEB_Open
       cnRweb.BeginTrans
       
       For intI = 0 To rcSet.RecordCount - 1
         mrAuto = SqlChar(rcSet.Fields("MRAuto"))
         If intI = 0 Then
            dailyTotalCost = CCur(val(mxtxDailyTotalCost.Text))
            dailyCost = (dailyTotalCost - modMain.GetPostDillingCost - modMain.GetPreDillingCost) - dailyCostBefore
         Else
            dailyCostBefore = dailyTotalCostBefore - modMain.GetPostDillingCost - modMain.GetPreDillingCost
            dailyTotalCost = CCur(rcSet.Fields("Daily_Total_Cost"))
            dailyCost = (dailyTotalCost - modMain.GetPostDillingCost - modMain.GetPreDillingCost) - dailyCostBefore
         End If
         
         sSql = "Update Morning_Report_Table set Daily_Total_Cost = " & dailyTotalCost & ", Daily_Cost = " & dailyCost & " where MRAuto = " & mrAuto & ""
         cnRweb.Execute sSql
         RWEB_Close
         
         dailyTotalCostBefore = dailyTotalCost
         
         rcSet.MoveNext
       Next intI
       cnRweb.CommitTrans
       RWEB_Close
   End If
   
   Exit Sub
   
errhandler:
   If Err.Number <> 0 Then
      cnRweb.RollbackTrans
      Err.Raise Err.Number, , Err.Description
   End If
   
   
   
End Sub




Private Sub mxtxDailyTotalCost_Change()
   On Error GoTo ErrorHandler
   
   If blnIsLoading Then
      Exit Sub
   End If
   
   Dim strMethodName As String
   strMethodName = "mxtxDailyTotalCost_Change"
   
   'Get total cost
   Dim curTotalCost As Currency
   If Not modMain.TryGetCurrency(Me.mxtxDailyTotalCost, curTotalCost) Then
      'MsgBox "Could not parse total cost " & Me.txtDailyTotalCost.Text, vbOKOnly, modMain.GetMessageBoxTitle(Me.Name, strMethodName)
      Exit Sub
   End If
   
   Dim dtReportDate As Date
   dtReportDate = GetReportDate()
   
   Dim curPreviousTotalCost As Currency, curDailyCost As Currency
   curPreviousTotalCost = Persistence.GetPreviousTotalDailyCost(dtReportDate)
   curDailyCost = curTotalCost - curPreviousTotalCost
   mxtxDailyCost.Text = modMain.FormatCurrency(curDailyCost)
   
   'Workaround to use txtDailyTotalCost.DataChanged flag since MaskEdBox.DataChanged doesn't change
   txtDailyTotalCost.Text = mxtxDailyTotalCost.Text
   Exit Sub
ErrorHandler:
   MsgBox Err.Description, vbOKOnly, modMain.GetMessageBoxTitle(Me.Name, strMethodName)
End Sub

Private Sub mxtxDailyTotalCost_GotFocus()
   lblHelp.Caption = mxtxDailyTotalCost.Tag
End Sub

Private Sub mxtxDailyTotalCost_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub






Private Sub tabMorning_Click(PreviousTab As Integer)

    ' 0 = header, 1 = mud , 2 = Section data
    
    If (PreviousTab = 0) And (DoValidation) Then
        ' Validate the Header Tab
        ValidateHeaderTab
    ElseIf (PreviousTab = 1) And DoValidation Then
        ' Validate the Mud tab
        ValidateMudTab
    End If
    If tabMorning.Tab = 2 Then
        tabSections.Tab = 0
    End If
    
    
End Sub


Private Sub tabMorning_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub tabMud_Click(PreviousTab As Integer)

    ' 0 =Water, 1=Oil
    If (tabMud.Tab = 0) Then
        txtType.Text = "W"
        tabMud.TabCaption(0) = "Water-based Mud"
        tabMud.TabCaption(1) = "Change to Oil-based Mud"
    Else
        txtType.Text = "O"
        tabMud.TabCaption(0) = "Change to Water-based Mud"
        tabMud.TabCaption(1) = "Oil-based Mud"

    End If
End Sub


Private Sub tabMud_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = ""
End Sub


Private Sub tbrInterpolateMidnight_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtMorning(0).Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtMorning(0).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtMorning(7).Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub


Private Sub tbrInterpolatePrevious_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtPreviousDepth.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtPreviousDepth.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtPreviousTVDDepth.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrInterpolateSixAM_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtMorning(1).Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtMorning(1).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtMorning(8).Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrSurvey_ButtonClick(ByVal Button As MSComctlLib.Button)
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   ReadLastSurveyPoint
   
exit_sub:
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".tbrSurvey_ButtonClick"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
End Sub

Private Sub txtAzimuth_GotFocus()
    txtAzimuth.ForeColor = vbWindowText 'vbBlack
lblHelp.Caption = txtAzimuth.Tag
End Sub

Private Sub txtAzimuth_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtAzimuth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtAzimuth.Tag
End Sub


Private Sub txtCaCl2_Change()
    'ARS-20130122
    If tabMud.Tab = 0 Then
        txtOil(3).Text = txtCaCl2.Text
    End If
End Sub

Private Sub txtCTVD6AMDepth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtCTVD6AMDepth.Tag
End Sub


Private Sub txtCTVDMidnightDepth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtCTVDMidnightDepth.Tag
End Sub


Private Sub txtCTVDPrevDepth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtCTVDPrevDepth.Tag
End Sub


Private Sub txtDailyCost_GotFocus()
    tabMorning.Tab = 0
    Call SelectText(txtDailyCost)
    lblHelp.Caption = txtDailyCost.Tag
End Sub


Private Sub txtDailyCost_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtDailyTotalCost_Change()
   tabMorning.Tab = 0
    Call SelectText(txtDailyTotalCost)
    lblHelp.Caption = txtDailyTotalCost.Tag
End Sub

Private Sub txtDate_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtDate.Tag
End Sub


Private Sub txtDayLocation_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtDayLocation.Tag
End Sub


Private Sub txtDaySpud_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtDaySpud.Tag
End Sub


Private Sub txtInclination_GotFocus()
    txtInclination.ForeColor = vbWindowText 'vbBlack
    lblHelp.Caption = txtInclination.Tag
End Sub


Private Sub txtInclination_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtInclination_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtInclination.Tag
End Sub


Private Sub txtLastSurveyDepth_GotFocus()
    txtLastSurveyDepth.ForeColor = vbWindowText 'vbBlack
    lblHelp.Caption = txtLastSurveyDepth.Tag
End Sub


Private Sub txtLastSurveyDepth_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtLastSurveyDepth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtLastSurveyDepth.Tag
End Sub

Private Sub txtMorning_Change(index As Integer)
    
    'Only care Midnight depth and 6AM depth
    If Not (index = 7 Or index = 8) Then
        Exit Sub
    End If
    
    'Display calculated value
    If index = 7 Then 'Midnight depth changes
        DisplayPermanentDatumTVD txtMorning(index), txtCTVDMidnightDepth
    ElseIf index = 8 Then   '6AM depth changes
        DisplayPermanentDatumTVD txtMorning(index), txtCTVD6AMDepth
    End If
    
End Sub

Private Function CalculatePermanentDatumTVD(ByVal TVDRT As Double) As Double
    
    CalculatePermanentDatumTVD = TVDRT - dblDatumElevation
    
End Function

Private Sub txtMorning_GotFocus(index As Integer)
    tabMorning.Tab = 0
    'Call SelectText(txtMorning(Index))
    txtMorning(index).ForeColor = vbWindowText 'vbBlack
    lblHelp.Caption = txtMorning(index).Tag
End Sub

Private Sub txtMorning_KeyPress(index As Integer, KeyAscii As Integer)
Dim length As Variant
    
    If KeyAscii = 13 Then SendKeys "{TAB}"
    length = Array(6, 6, 6, 7, 7, 7, 49)
    If index >= 0 And index <= 6 Then
        'Call TruncateField(txtMorning(Index), Length(Index))
    End If
End Sub


Private Sub txtMorning_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtMorning(index).Tag
End Sub


Private Sub txtMudCommon_GotFocus(index As Integer)
    tabMorning.Tab = 1
    Call SelectText(txtMudCommon(index))
    txtMudCommon(index).ForeColor = vbWindowText 'vbBlack
    lblHelp.Caption = txtMudCommon(index).Tag
End Sub


Private Sub txtMudCommon_KeyPress(index As Integer, KeyAscii As Integer)
    
    If KeyAscii = 13 Then SendKeys "{TAB}"
    'Dim Length As Variant
    'Length = Array(10, 10, 10, 10, 10, 5)
    'Call TruncateField(txtMudCommon(Index), Length(Index))
End Sub


Private Sub txtMudCommon_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtMudCommon(index).Tag
End Sub


Private Sub txtOil_Change(index As Integer)
    'ARS-20130122
    If index = 3 And tabMud.Tab = 1 Then
        txtCaCl2.Text = txtOil(index).Text
    End If
End Sub

Private Sub txtOil_GotFocus(index As Integer)
    tabMorning.Tab = 1
    tabMud.Tab = 1
    Call SelectText(txtOil(index))
    lblHelp.Caption = txtOil(index).Tag
End Sub


Private Sub txtOil_KeyPress(index As Integer, KeyAscii As Integer)
Dim length As Variant
    
    If KeyAscii = 13 Then SendKeys "{TAB}"
    length = Array(7, 25, 8, 8, 7)
    'Call TruncateField(txtOil(index), Length(index))
End Sub


Private Sub txtOil_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtOil(index).Tag
End Sub


Private Sub txtPreviousDepth_GotFocus()
    lblHelp.Caption = txtPreviousDepth.Tag
End Sub


Private Sub txtPreviousDepth_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtPreviousDepth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtPreviousDepth.Tag
End Sub

Private Sub txtPreviousTVDDepth_Change()
    DisplayPermanentDatumTVD txtPreviousTVDDepth, txtCTVDPrevDepth
End Sub

Private Sub DisplayPermanentDatumTVD(ByRef TVDRT As TextBox, ByRef TVDDatum As TextBox)
            
    'Ignore changes if value is not numeric
    If Not IsNumeric(TVDRT.Text) Then
        Exit Sub
    End If
    
    'Get TVD and offset it with datum elevation
    Dim dblTVD As Double, dblPermanentDatumTVD As Double
    dblTVD = CDbl(TVDRT.Text)
    dblPermanentDatumTVD = CalculatePermanentDatumTVD(dblTVD)
    
    'Display calculated value
    TVDDatum.Text = Format(dblPermanentDatumTVD, FORMAT_ONE_DECIMAL)
        
End Sub

Private Sub txtPreviousTVDDepth_GotFocus()
    lblHelp.Caption = txtPreviousTVDDepth.Tag
End Sub


Private Sub txtPreviousTVDDepth_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtPreviousTVDDepth_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtPreviousTVDDepth.Tag
End Sub


Private Sub txtReportNo_GotFocus()
    tabMorning.Tab = 0
    Call SelectText(txtReportNo)
    lblHelp.Caption = txtReportNo.Tag
End Sub


Private Sub txtReportNo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtReportNo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtReportNo.Tag
End Sub


Private Sub txtSection_GotFocus(index As Integer)
    tabMorning.Tab = 2
    'tabSections.Count = Index
    'Call SelectText(txtSection(Index))
    'txtSection(Index).ForeColor = vbBlack
    txtSection(index).ForeColor = vbWindowText
    lblHelp.Caption = txtSection(index).Tag

End Sub


Private Sub txtSection_LostFocus(index As Integer)
'If Index >= 3 And Index <= 9 Then
'    If Len(txtSection(Index).Text) = 0 Then
'        chkSection(Index).Value = 1
'    Else
'        chkSection(Index).Value = 0
'    End If
'End If
End Sub


Private Sub txtSection_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtSection(index).Tag
End Sub


Private Sub txtWater_GotFocus(index As Integer)
    tabMorning.Tab = 1
    tabMud.Tab = 0
    Call SelectText(txtWater(index))
    txtWater(index).ForeColor = vbWindowText 'vbBlack
    lblHelp.Caption = txtWater(index).Tag

End Sub


Private Sub txtWater_KeyPress(index As Integer, KeyAscii As Integer)
    Dim length As Variant
    
    If KeyAscii = 13 Then SendKeys "{TAB}"
    
    length = Array(5, 10, 5, 10, 5, 5)
    'Call TruncateField(txtWater(index), Length(index))

End Sub


Private Sub PrintMorningReportX(bPreview As Boolean)
    
'    Dim rcSet As ADODB.Recordset
'    Dim i  As Integer
'    Dim sMsg, sMsg1 As String
'    Dim sCrysFile As String
'    Dim iJobNo As Integer
'    Dim bError As Boolean
'    Dim rsGas As ADODB.Recordset
'    Dim sInt As String, sTotal As String, sC1 As String
'    Dim sC2 As String, sC3 As String, siC4 As String
'    Dim snC4 As String, sC5 As String, sBreakdown As String
'    Dim hWndCrystal As Integer
'    Dim lCurrentReport As String
'    Dim sSQL As String
'
'    lCurrentReport = rs_Morning.Fields("MRAuto").Value
'    ' Validate the Header tab
'    bError = ValidateHeaderTab()
'    ' Validate the Mud tab
'    If Not (bError) Then
'        bError = ValidateMudTab()
'    End If
'
'    If Not (bError) Then
'        UpdateMorning
'        'dsMud.UpdateRecord
'
'        If bPEOpen Then
'            crReports.LastErrorNumber = 0
'            If bPreview Then
'                crReports.Destination = 0
'            Else
'                crReports.Destination = 1
'            End If
'            'For i = 0 To 5
'            '    crReports.DataFiles(i) = sDBPathName
'            'Next i
'            sCrysFile = sDBPath & "DGR.rpt"  ' "morning.rpt"
'            If FileExist(sCrysFile) Then
'                crReports.ReportFileName = sCrysFile
'                sMsg = "({Morning_Report_Table.Date} = Date (" _
'                    & Str$(Year(dDate)) & "," _
'                    & Str$(Month(dDate)) & "," _
'                    & Str$(Day(dDate)) & ")) and ({Morning_Report_Table.HoleID} = " & Str$(WellID) & ")"
'                sMsg = "({Morning_Report_Table.Well Sequence} = " & sqlchar(HoleId) _
'                        & ") and ({Morning_Report_Table.MRAuto} = " & sqlchar(lCurrentReport) & ")"
'                crReports.SelectionFormula = sMsg
'                crReports.WindowTitle = "Daily Geological Report Preview"
'                crReports.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'                crReports.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'                crReports.WindowLeft = 25
'                crReports.WindowTop = 25
'                crReports.WindowShowCloseBtn = True
'                crReports.WindowShowCancelBtn = True
'                crReports.WindowShowExportBtn = True
'                crReports.WindowShowNavigationCtls = True
'                crReports.WindowShowPrintBtn = True
'                crReports.WindowShowPrintSetupBtn = True
'                crReports.WindowShowProgressCtls = True
'                crReports.WindowShowZoomCtl = True
'
'
'             ' Get yesterday's Six_am_Depth
'                On Error Resume Next
'                '   Set rcSet = Workspaces(0).OpenDatabase(sdbpathname).OpenRecordset("SELECT * FROM Morning_Report_Table " _
'                '               & "WHERE ([Well Sequence] = " & Str$(WellID) _
'                '               & ")  ORDER BY [Date]")
'                    sSQL = "SELECT * FROM Morning_Report_Table " _
'                        & " WHERE HoleID = " & SqlChar(HoleId) _
'                        & " ORDER BY Report_Date"
'                    Set rcSet = New ADODB.Recordset
'                    Rweb_Open
'                    rcSet.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'                    Set rcSet.ActiveConnection = Nothing
'                    Rweb_Close
'
'                    rcSet.Find "Report_Date = #" & Format(dDate, "mm/dd/yyyy") & "#"
'
'                    sMsg = "0"
'                    sMsg1 = "0"
'
'                    If Not rcSet.EOF Then
'                        rcSet.MovePrevious
'                        If Not rcSet.BOF Then
'                            sMsg = Str(rcSet.Fields("Six_am_Depth").Value)
'                            sMsg1 = Str(rcSet.Fields("Current_TVD").Value)
'                        End If
'                    End If
'                    rcSet.Close
'
'                    'Reset Formulas
'                    For i = 1 To 10
'                        crReports.Formulas(i) = ""
'                    Next i
'                    ' Now re-assign formulas
'                    crReports.Formulas(0) = "Yesterdays6amDepth= " & sMsg
'                    crReports.Formulas(1) = "Date= Date (" & Str$(Year(dDate)) & "," & Str$(Month(dDate)) & "," & Str$(Day(dDate)) & ")"
'                    crReports.Formulas(2) = "Yesterdays6amTVD= " & sMsg1
'                On Error GoTo 0
'                ' Start the Print/Preview
'                i = crReports.PrintReport
'                If (i <> 0) Then
'                    i = MsgBox("Print Engine Error : " & crReports.LastErrorString, _
'                        vbOKOnly + vbExclamation, "Print Engine Error")
'                    Screen.MousePointer = vbDefault
'                Else
'                    ShowStatus ("")
'                    If bPreview Then
'                    'Wait here for the user to close the window
'                        hWndCrystal = GetActiveWindow()
'                        While (IsWindow(hWndCrystal))
'                            DoEvents
'                        Wend
'                        'Close the Report
'                        crReports.ReportFileName = ""
'                        crReports.Reset
'                    End If
'                End If
'            End If
'        End If
'    End If
End Sub


Public Sub PrintFormationTopsX(bPreview As Boolean)
End Sub


Public Sub PrintSummaryReportX(bPreview As Boolean)
End Sub


Public Sub PrintFormationTopsBX(bPreview As Boolean)
End Sub


Private Sub ValidateReportNo()
Dim rsClone As ADODB.Recordset
Dim iInt As Integer
Dim sMsg As String
Dim sSql As String

    'Validate the Report_Number - Added By PB on the 5/8/97
    'Workspaces(0).OpenDatabase(sdbpathname).OpenRecordset (sMsg)  'FixMe ****
    'rsClone.
        
    If Not (IsNumeric(txtReportNo.Text)) Or Len(txtReportNo.Text) = 0 Then
            ' Report_Number not valid
            sMsg = "Report_Number is not valid."
            iInt = MsgBox(sMsg, vbOK + vbExclamation, "Not a valid Number")
            tabMorning.Tab = 0
            Call MoveToTextBox(txtReportNo)
    Else
            ' Report No is valid
            ' A Report_Number should be unique
            sSql = "SELECT Report_Number FROM Morning_Report_Table " _
              & " WHERE HoleID = " & SqlChar(Current.Well.HoleID) _
              & " ORDER BY Seq"
            Set rsClone = New ADODB.Recordset
            rsClone.CursorLocation = adUseClient
            RWEB_Open
            rsClone.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsClone.ActiveConnection = Nothing
            RWEB_Close
            
            If rsClone.RecordCount > 0 Then
                rsClone.Find "Report_Number = " & txtReportNo.Text
                If Not rsClone.EOF Then
                    sMsg = "This Report Number already exists."
                    iInt = MsgBox(sMsg, vbOKCancel + vbExclamation, "Daily Geological Report Setup")
                    If iInt = vbOK Then
                        'rsClone.Close
                        'Exit Sub
                        tabMorning.Tab = 0
                        Call MoveToTextBox(txtReportNo)
                    End If
                End If
            End If
    End If
    rsClone.Close
    Set rsClone = Nothing

End Sub


Private Sub txtWater_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblHelp.Caption = txtWater(index).Tag
End Sub



Private Sub DaysFromSpud()
   Dim dtReportDate As Date
   dtReportDate = rs_Morning.Fields("Report_Date").Value
   
   Dim varDaysOnLocation As Variant
   'varDaysOnLocation = Persistence.GetTotalDaysOnLocation(dtReportDate, rs_Well)
   varDaysOnLocation = Persistence.GetTotalDaysOnLocationRev(dtReportDate, rs_Well)
   txtDayLocation.Text = Format$(varDaysOnLocation, SetSurveyFieldFormat(GetDecimalDigits(Project.ID, "funcAutoCalc", "6AMDOL")))
   
   Dim varDaysSinceSpudDate As Variant
   'varDaysSinceSpudDate = Persistence.GetTotalDaysSinceSpudDate(dtReportDate, rs_Well)
   varDaysSinceSpudDate = Persistence.GetTotalDaysOnSpudRev(dtReportDate, rs_Well)
   txtDaySpud.Text = Format$(varDaysSinceSpudDate, SetSurveyFieldFormat(GetDecimalDigits(Project.ID, "funcAutoCalc", "6AMDFS")))
   
   ShowDailyCost
End Sub


Public Function ToSelectedUnitSystem(ByVal TableName As String, ByVal FieldName As String, ByVal Value As Variant) As Variant
    ToSelectedUnitSystem = cu.getX(TableName, FieldName, Value)
End Function

Private Sub showDates()
Dim Report_Date As Date

   If Not IsDate(txtDate.Text) Then Exit Sub

   Report_Date = CDate(txtDate.Text)
   
   If b6AM Then
      lblMidnightDepthDate.Caption = Format(Report_Date - 1, "DD-MMM 24:00")
      lblPreviousDepthDate.Caption = Format(Report_Date - 1, "DD-MMM 06:00")
      lblPreviousDepthDate.Left = 315
      lbl6AMDepthDate.Caption = Format(Report_Date, "DD-MMM 06:00")
   Else
      lblMidnightDepthDate.Caption = Format(Report_Date, "DD-MMM 24:00")
      lblPreviousDepthDate.Caption = Format(Report_Date, "DD-MMM 00:00")
      lblPreviousDepthDate.Left = 30
      lbl6AMDepthDate.Caption = Format(Report_Date + 1, "DD-MMM 06:00")
   End If
   
   lblMidnightDepthDate.Caption = "[" & lblMidnightDepthDate.Caption & "] -"
   lblPreviousDepthDate.Caption = "[" & lblPreviousDepthDate.Caption & "] -"
   lbl6AMDepthDate.Caption = "[" & lbl6AMDepthDate.Caption & "] -"
   
End Sub

Private Function GetReportDate() As Date
   Dim dtReportDate As Date
   If bNewDate Then
      GetReportDate = dDate
   Else
      GetReportDate = rs_Morning!Report_Date
   End If
End Function

Private Sub ShowDailyCost()
    If Not IsNull(rs_Morning.Fields("Daily_Cost").Value) Then
      mxtxDailyCost.Text = "" & modMain.FormatCurrency(CCur(rs_Morning.Fields("Daily_Cost").Value))  'Format(CCur(rs_Morning.Fields("Daily_Cost").Value), "Currency")
    Else
      mxtxDailyCost.Text = "" & modMain.FormatCurrency(CCur("0")) 'Format(CCur("0"), "Currency")
    End If
    
    If Not IsNull(rs_Morning.Fields("Daily_Total_Cost").Value) Then
      mxtxDailyTotalCost.Text = "" & modMain.FormatCurrency(CCur(rs_Morning.Fields("Daily_Total_Cost").Value)) ' Format(CCur(rs_Morning.Fields("Daily_Total_Cost").Value), "Currency")
    Else
      mxtxDailyTotalCost.Text = "" & modMain.FormatCurrency(CCur("0"))
    End If
End Sub

