VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{2E660B4F-339F-44A0-8173-C1E24C3E6D78}#1.1#0"; "PDSIGraphing.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form Form1 
   Caption         =   "Test Form"
   ClientHeight    =   7965
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   14655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7965
   ScaleWidth      =   14655
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   720
      TabIndex        =   100
      Text            =   "Combo1"
      Top             =   60
      Width           =   2835
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Import Survey"
      Height          =   315
      Left            =   10560
      TabIndex        =   98
      Top             =   7440
      Width           =   1155
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   5700
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Preview"
      Height          =   315
      Left            =   9540
      TabIndex        =   97
      Top             =   7440
      Width           =   975
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Graph XY"
      Height          =   315
      Left            =   8520
      TabIndex        =   96
      Top             =   7440
      Width           =   975
   End
   Begin PDSIGraphing.PDSIGraph PDSIGraph1 
      Height          =   2895
      Left            =   3780
      TabIndex        =   95
      Top             =   240
      Width           =   3435
      _ExtentX        =   6059
      _ExtentY        =   5106
      Appearance      =   0
      BorderStyle     =   0
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Graph TVD"
      Height          =   315
      Left            =   7320
      TabIndex        =   94
      Top             =   7440
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc adoDataCon 
      Height          =   330
      Left            =   12900
      Top             =   7500
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"Form1.frx":0000
      OLEDBString     =   $"Form1.frx":0090
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "tblSurveyData"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin TrueOleDBGrid60.TDBGrid TDBGrid1 
      Bindings        =   "Form1.frx":0120
      Height          =   3495
      Left            =   1740
      OleObjectBlob   =   "Form1.frx":0139
      TabIndex        =   89
      Top             =   3900
      Width           =   12795
   End
   Begin VB.Frame Frame5 
      Caption         =   "Point Above"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   2835
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   7095
      Begin VB.TextBox txtAboveTVD 
         Height          =   315
         Left            =   1560
         TabIndex        =   8
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox txtAboveEasting 
         Height          =   315
         Left            =   4800
         TabIndex        =   24
         Top             =   1680
         Width           =   2055
      End
      Begin VB.TextBox txtAboveNorthing 
         Height          =   315
         Left            =   4800
         TabIndex        =   22
         Top             =   1320
         Width           =   2055
      End
      Begin VB.TextBox txtAboveAz 
         Height          =   315
         Left            =   1560
         TabIndex        =   6
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox txtAboveInc 
         Height          =   315
         Left            =   1560
         TabIndex        =   4
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox txtAboveNorthSouth 
         Height          =   315
         Left            =   1560
         TabIndex        =   12
         Top             =   2040
         Width           =   1815
      End
      Begin VB.TextBox txtAboveEastWest 
         Height          =   315
         Left            =   1560
         TabIndex        =   14
         Top             =   2400
         Width           =   1815
      End
      Begin VB.TextBox txtAboveTurnRate 
         Height          =   315
         Left            =   4800
         TabIndex        =   16
         Top             =   240
         Width           =   2055
      End
      Begin VB.TextBox txtAboveBuildRate 
         Height          =   315
         Left            =   4800
         TabIndex        =   18
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox txtAboveVertSect 
         Height          =   315
         Left            =   1560
         TabIndex        =   10
         Top             =   1680
         Width           =   1815
      End
      Begin VB.TextBox txtAboveDogLegSev 
         Height          =   315
         Left            =   4800
         TabIndex        =   20
         Top             =   960
         Width           =   2055
      End
      Begin VB.TextBox txtAboveDoglegDist 
         Height          =   315
         Left            =   4800
         TabIndex        =   26
         Top             =   2040
         Width           =   2055
      End
      Begin VB.TextBox txtAboveMD 
         Height          =   315
         Left            =   1560
         TabIndex        =   2
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtAboveDogLegUnit 
         Height          =   315
         Left            =   4800
         TabIndex        =   28
         Top             =   2400
         Width           =   2055
      End
      Begin VB.Label Label40 
         Caption         =   "TVD"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1440
         Width           =   330
      End
      Begin VB.Label Label39 
         Caption         =   "Easting"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   23
         Top             =   1800
         Width           =   525
      End
      Begin VB.Label Label38 
         Caption         =   "Northing"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   21
         Top             =   1440
         Width           =   600
      End
      Begin VB.Label Label37 
         Caption         =   "Azimuth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label Label36 
         Caption         =   "Inclination"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   720
         Width           =   720
      End
      Begin VB.Label Label35 
         Caption         =   "North/South"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   2160
         Width           =   885
      End
      Begin VB.Label Label34 
         Caption         =   "East/West"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   2520
         Width           =   765
      End
      Begin VB.Label Label33 
         Caption         =   "Turn Rate"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   15
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label32 
         Caption         =   "Build Rate"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   17
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label31 
         Caption         =   "Vertical Section"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1800
         Width           =   1110
      End
      Begin VB.Label Label30 
         Caption         =   "Dog Leg Severity"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   19
         Top             =   960
         Width           =   1230
      End
      Begin VB.Label Label29 
         Caption         =   "Dogleg Distance"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   25
         Top             =   2160
         Width           =   1185
      End
      Begin VB.Label Label28 
         Caption         =   "Measured Depth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   1185
      End
      Begin VB.Label Label27 
         Caption         =   "Dogleg Unit"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   27
         Top             =   2520
         Width           =   840
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Input to test Extrapolate Function"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   2025
      Left            =   120
      TabIndex        =   45
      Top             =   5820
      Visible         =   0   'False
      Width           =   7095
      Begin VB.CheckBox Check1 
         Caption         =   "Check1"
         Height          =   195
         Left            =   1560
         TabIndex        =   93
         Top             =   1680
         Width           =   915
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Clear Grid"
         Height          =   255
         Left            =   2520
         TabIndex        =   92
         Top             =   1680
         Width           =   1275
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Calc Grid"
         Height          =   315
         Left            =   5760
         TabIndex        =   91
         Top             =   1620
         Width           =   1215
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Calc"
         Height          =   315
         Left            =   4500
         TabIndex        =   90
         Top             =   1620
         Width           =   1215
      End
      Begin VB.TextBox Text21 
         Height          =   315
         Left            =   4680
         TabIndex        =   53
         Top             =   300
         Width           =   1695
      End
      Begin VB.TextBox Text23 
         Height          =   315
         Left            =   4680
         TabIndex        =   57
         Top             =   1020
         Width           =   1695
      End
      Begin VB.TextBox Text20 
         Height          =   315
         Left            =   1560
         TabIndex        =   51
         Top             =   1020
         Width           =   1695
      End
      Begin VB.TextBox Text17 
         Height          =   315
         Left            =   1560
         TabIndex        =   49
         Top             =   660
         Width           =   1695
      End
      Begin VB.TextBox Text22 
         Height          =   315
         Left            =   4680
         TabIndex        =   55
         Top             =   660
         Width           =   1695
      End
      Begin VB.TextBox Text16 
         Height          =   315
         Left            =   1560
         TabIndex        =   47
         Top             =   300
         Width           =   1695
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Extrapolate"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   58
         Top             =   1500
         Width           =   1455
      End
      Begin VB.Label Label23 
         Caption         =   "EastWest"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   56
         Top             =   1140
         Width           =   690
      End
      Begin VB.Label Label22 
         Caption         =   "NorthSouth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   54
         Top             =   780
         Width           =   810
      End
      Begin VB.Label Label21 
         Caption         =   "Dogleg Angle"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   52
         Top             =   420
         Width           =   960
      End
      Begin VB.Label Label17 
         Caption         =   "Inclination"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   50
         Top             =   1140
         Width           =   720
      End
      Begin VB.Label Label16 
         Caption         =   "CalcMode"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   48
         Top             =   780
         Width           =   720
      End
      Begin VB.Label Label9 
         Caption         =   "Depth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   46
         Top             =   420
         Width           =   435
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Input to test Interpolate Function"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   2415
      Left            =   4080
      TabIndex        =   39
      Top             =   3240
      Visible         =   0   'False
      Width           =   3135
      Begin VB.CommandButton Command2 
         Caption         =   "Interpolate"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   840
         TabIndex        =   44
         Top             =   1680
         Width           =   1335
      End
      Begin VB.TextBox Text7 
         Height          =   375
         Left            =   1200
         TabIndex        =   41
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox Text8 
         Height          =   375
         Left            =   1200
         TabIndex        =   43
         Top             =   1080
         Width           =   1695
      End
      Begin VB.Label Label7 
         Caption         =   "Depth"
         ForeColor       =   &H8000000D&
         Height          =   375
         Left            =   120
         TabIndex        =   40
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label8 
         Caption         =   "DepthType "
         ForeColor       =   &H8000000D&
         Height          =   375
         Left            =   120
         TabIndex        =   42
         ToolTipText     =   "0 for MD, 1 for TVD"
         Top             =   1200
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Output"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   3615
      Left            =   7410
      TabIndex        =   59
      Top             =   150
      Visible         =   0   'False
      Width           =   7095
      Begin VB.CommandButton cmdCopyOutputToAbove 
         Caption         =   "<- Copy To Point Above"
         Height          =   375
         Left            =   2610
         TabIndex        =   88
         Top             =   3000
         Width           =   2235
      End
      Begin VB.TextBox Text25 
         Height          =   315
         Left            =   4800
         TabIndex        =   87
         Top             =   2400
         Width           =   2055
      End
      Begin VB.TextBox Text24 
         Height          =   315
         Left            =   1560
         TabIndex        =   61
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox Text11 
         Height          =   315
         Left            =   4800
         TabIndex        =   85
         Top             =   2040
         Width           =   2055
      End
      Begin VB.TextBox Text19 
         Height          =   315
         Left            =   4800
         TabIndex        =   79
         Top             =   960
         Width           =   2055
      End
      Begin VB.TextBox Text18 
         Height          =   315
         Left            =   1560
         TabIndex        =   69
         Top             =   1680
         Width           =   1815
      End
      Begin VB.TextBox Text15 
         Height          =   315
         Left            =   4800
         TabIndex        =   77
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox Text14 
         Height          =   315
         Left            =   4800
         TabIndex        =   75
         Top             =   240
         Width           =   2055
      End
      Begin VB.TextBox Text13 
         Height          =   315
         Left            =   1560
         TabIndex        =   73
         Top             =   2400
         Width           =   1815
      End
      Begin VB.TextBox Text12 
         Height          =   315
         Left            =   1560
         TabIndex        =   71
         Top             =   2040
         Width           =   1815
      End
      Begin VB.TextBox Text10 
         Height          =   315
         Left            =   1560
         TabIndex        =   63
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox Text9 
         Height          =   315
         Left            =   1560
         TabIndex        =   65
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox Text4 
         Height          =   315
         Left            =   4800
         TabIndex        =   81
         Top             =   1320
         Width           =   2055
      End
      Begin VB.TextBox Text5 
         Height          =   315
         Left            =   4800
         TabIndex        =   83
         Top             =   1680
         Width           =   2055
      End
      Begin VB.TextBox Text6 
         Height          =   315
         Left            =   1560
         TabIndex        =   67
         Top             =   1320
         Width           =   1815
      End
      Begin VB.Label Label25 
         Caption         =   "Dogleg Unit"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   86
         Top             =   2520
         Width           =   840
      End
      Begin VB.Label Label24 
         Caption         =   "Measured Depth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   60
         Top             =   360
         Width           =   1185
      End
      Begin VB.Label Label20 
         Caption         =   "Dogleg Distance"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   84
         Top             =   2160
         Width           =   1185
      End
      Begin VB.Label Label19 
         Caption         =   "Dog Leg Severity"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   78
         Top             =   960
         Width           =   1230
      End
      Begin VB.Label Label18 
         Caption         =   "Vertical Section"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   68
         Top             =   1800
         Width           =   1110
      End
      Begin VB.Label Label15 
         Caption         =   "Build Rate"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   76
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label14 
         Caption         =   "Turn Rate"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   74
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label13 
         Caption         =   "East/West"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   72
         Top             =   2520
         Width           =   765
      End
      Begin VB.Label Label12 
         Caption         =   "North/South"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   70
         Top             =   2160
         Width           =   885
      End
      Begin VB.Label Label11 
         Caption         =   "Inclination"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   62
         Top             =   720
         Width           =   720
      End
      Begin VB.Label Label10 
         Caption         =   "Azimuth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   64
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label Label4 
         Caption         =   "Northing"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   80
         Top             =   1440
         Width           =   600
      End
      Begin VB.Label Label5 
         Caption         =   "Easting"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   3480
         TabIndex        =   82
         Top             =   1800
         Width           =   525
      End
      Begin VB.Label Label6 
         Caption         =   "TVD"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   66
         Top             =   1440
         Width           =   330
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Input for Function SurveyCalculation"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   2415
      Left            =   120
      TabIndex        =   29
      Top             =   3240
      Visible         =   0   'False
      Width           =   3735
      Begin VB.TextBox txtGlobalVertSectAz 
         Height          =   315
         Left            =   1800
         TabIndex        =   31
         Top             =   300
         Width           =   1695
      End
      Begin VB.CommandButton Command1 
         Caption         =   "SurveyCalc"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   180
         TabIndex        =   38
         Top             =   1920
         Width           =   1335
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   1800
         TabIndex        =   33
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox Text2 
         Height          =   315
         Left            =   1800
         TabIndex        =   35
         Top             =   1080
         Width           =   1695
      End
      Begin VB.TextBox Text3 
         Height          =   315
         Left            =   1800
         TabIndex        =   37
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label Label26 
         Caption         =   "Vertical Section Azimuth"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   465
         Left            =   240
         TabIndex        =   30
         Top             =   270
         Width           =   1560
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Measured Depth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   32
         Top             =   750
         Width           =   1185
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Inclination"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   34
         Top             =   1140
         Width           =   720
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Azimuth"
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   36
         Top             =   1500
         Width           =   555
      End
   End
   Begin VB.Label Label41 
      Caption         =   "WellID"
      Height          =   255
      Left            =   120
      TabIndex        =   99
      Top             =   60
      Width           =   555
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuFileImport 
         Caption         =   "Import"
      End
   End
   Begin VB.Menu SM 
      Caption         =   "Survey Method"
      Begin VB.Menu MinCurve 
         Caption         =   "Minimum Curvature"
      End
      Begin VB.Menu T 
         Caption         =   "Tangential"
      End
      Begin VB.Menu RC 
         Caption         =   "Radius of Curvature"
      End
      Begin VB.Menu BT 
         Caption         =   "Balanced Tangential"
      End
      Begin VB.Menu AA 
         Caption         =   "Average Angle"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
   End
   Begin VB.Menu DLU 
      Caption         =   "Dogleg Unit"
      Begin VB.Menu m 
         Caption         =   "m"
      End
      Begin VB.Menu ft 
         Caption         =   "ft"
      End
   End
   Begin VB.Menu dldistance 
      Caption         =   "Dogleg Distance"
      Begin VB.Menu meter30 
         Caption         =   "30 m"
      End
      Begin VB.Menu ft100 
         Caption         =   "100 ft"
      End
   End
   Begin VB.Menu Help 
      Caption         =   "Help"
      Begin VB.Menu inter 
         Caption         =   "Interpolate"
      End
      Begin VB.Menu extra 
         Caption         =   "Extrapolate"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim globals As cSurveyGlobals
Public cnRS As ADODB.Connection
Dim sDBName As String
Dim stblName As String
Dim rsSQL As ADODB.Recordset
Dim rsWell As ADODB.Recordset
Dim sSQL As String
Dim strConn As String




   
   

Private Sub BT_Click()
   
globals.SurveyMethod = 3

End Sub

Private Sub Check1_Click()
Dim i As Integer
If Check1.Value = 0 Then
   For i = 4 To 13
      TDBGrid1.Columns(i).NumberFormat = "General Number"
   Next i
Else
   For i = 4 To 13
      TDBGrid1.Columns(i).NumberFormat = "Fixed"
   Next i
End If
TDBGrid1.Refresh
End Sub

Private Sub cmdCopyOutputToAbove_Click()
   txtAboveNorthing.Text = Text4.Text     'ptnewpoint.Northing
   txtAboveEasting.Text = Text5.Text      'ptnewpoint.Easting
   txtAboveTVD.Text = Text6.Text          'ptnewpoint.TrueVerticalDepth
   txtAboveInc.Text = Text10.Text         'ptnewpoint.inclination
   txtAboveAz.Text = Text9.Text           'ptnewpoint.azimuth
   txtAboveNorthSouth.Text = Text12.Text  'ptnewpoint.northsouth
   txtAboveEastWest.Text = Text13.Text    'ptnewpoint.eastwest
   txtAboveTurnRate.Text = Text14.Text    'ptnewpoint.turnrate
   txtAboveBuildRate.Text = Text15.Text   'ptnewpoint.buildrate
   txtAboveVertSect.Text = Text18.Text    'ptnewpoint.VerticalSection
   txtAboveDogLegSev.Text = Text19.Text   'ptnewpoint.DogLegSeverity
   txtAboveDoglegDist.Text = Text11.Text  'globals.DogLegDistance
   txtAboveMD.Text = Text24.Text
   txtAboveDogLegUnit.Text = Text25.Text  'globals.DogLegUnit
End Sub

Private Sub Combo1_Change()


'Do While Not rsWell.EOF
'   rsWell.Fields("WellID").Value = Trim(Combo1.Text)
'   rsWell.Update
'   rsWell.MoveNext
'Loop
'Set rsSQL = New ADODB.Recordset
'sSQL = "SELECT * FROM tblSurveyData WHERE WELLID = '" & Combo1.Text & "' ORDER By MeasuredDepth"
'rsSQL.Open sSQL, cnRS, adOpenStatic, adLockReadOnly, adCmdText
'If rsSQL.RecordCount > 0 Then
'   TDBGrid1.Visible = True
'Else
'   TDBGrid1.Visible = False
'   MsgBox "Error No Data"
'End If

End Sub

Private Sub Combo1_Click()
Set rsSQL = New ADODB.Recordset
sSQL = "SELECT * FROM tblSurveyData WHERE WELLID = '" & Combo1.Text & "' ORDER By MeasuredDepth"
rsSQL.Open sSQL, cnRS, adOpenStatic, adLockReadOnly, adCmdText
If rsSQL.RecordCount > 0 Then
   TDBGrid1.Visible = True
Else
   TDBGrid1.Visible = False
   MsgBox "Error No Data"
End If

End Sub

Private Sub Combo1_LostFocus()
'Set rsSQL = New ADODB.Recordset
'sSQL = "SELECT * FROM tblSurveyData WHERE WELLID = '" & Combo1.Text & "' ORDER By MeasuredDepth"
'rsSQL.Open sSQL, cnRS, adOpenStatic, adLockReadOnly, adCmdText
'Do While Not rsWell.EOF
'   rsWell.Fields("WellID").Value = Trim(Combo1.Text)
'   rsWell.Update
'   rsWell.MoveNext
'Loop

End Sub

Public Sub Command1_Click()

On Error GoTo errorhandler
Dim ptabove As cSurveyPoint
Dim ptnewpoint As cSurveyPoint
Dim MeasuredDepth As Double, Inclination As Double, Azimuth As Double
Dim ptbelow As cSurveyPoint
Dim BuildRate As Double
Dim turnrate As Double


   Set ptabove = New cSurveyPoint
   Set ptnewpoint = New cSurveyPoint
   Set ptbelow = New cSurveyPoint
   
   ptabove.MeasuredDepth = CDbl(txtAboveMD.Text)   '2300#
   
   ptabove.Inclination = CDbl(txtAboveInc.Text)     '38.82
   ptabove.Azimuth = CDbl(txtAboveAz.Text)     '19.43
   ptabove.TrueVerticalDepth = CDbl(txtAboveTVD.Text)     '2185.65
   
   ptabove.VerticalSection = CDbl(txtAboveVertSect.Text)     '476.42
   
   ptabove.northsouth = CDbl(txtAboveNorthSouth.Text)     '491.42
   ptabove.eastwest = CDbl(txtAboveEastWest.Text)     '82.94
   ptabove.turnrate = CDbl(txtAboveTurnRate.Text)     '1.38
   ptabove.BuildRate = CDbl(txtAboveBuildRate.Text)     '2.62
   ptabove.DogLegSeverity = CDbl(txtAboveDogLegSev.Text)     '2.75
   ptabove.Northing = CDbl(txtAboveNorthing.Text)     '462635.68
   ptabove.Easting = CDbl(txtAboveEasting.Text)     '638754.07
     
   MeasuredDepth = Text1.Text
   Inclination = Text2.Text
   Azimuth = Text3.Text
   

If SurveyCalculation(MeasuredDepth, Inclination, Azimuth, ptabove, ptnewpoint) = 0 Then
       Text4.Text = ptnewpoint.Northing
       Text5.Text = ptnewpoint.Easting
       Text6.Text = ptnewpoint.TrueVerticalDepth
       Text10.Text = ptnewpoint.Inclination
       Text9.Text = ptnewpoint.Azimuth
       
       Text12.Text = ptnewpoint.northsouth
       
       Text13.Text = ptnewpoint.eastwest
       
       Text14.Text = ptnewpoint.turnrate
       Text15.Text = ptnewpoint.BuildRate
       Text18.Text = ptnewpoint.VerticalSection
       Text19.Text = ptnewpoint.DogLegSeverity
       Text11.Text = globals.DogLegDistance
       
       Text24.Text = ptnewpoint.MeasuredDepth
       Text25.Text = globals.DogLegUnit
       
   Else
       Text6.Text = "error"
   End If
   
Exit Sub
errorhandler:
   MsgBox ("Error: Check Input values")
   
End Sub


Private Sub Command10_Click()

Load Form3
'Form3.txtWellID = Form1.txtWellID
Form3.Show
End Sub

Private Sub Command2_Click()
On Error GoTo errorhandler

Dim ptabove As cSurveyPoint
Dim ptnewpoint As cSurveyPoint
Dim depth As Double, depthtype As Integer
Dim ptbelow As cSurveyPoint
   
   Set ptabove = New cSurveyPoint
   Set ptnewpoint = New cSurveyPoint
   Set ptbelow = New cSurveyPoint
   
   ptabove.MeasuredDepth = CDbl(txtAboveMD.Text) '2300#
   ptabove.Inclination = CDbl(txtAboveInc.Text) '.82
   ptabove.Azimuth = CDbl(txtAboveAz.Text) '.43
   ptabove.TrueVerticalDepth = CDbl(txtAboveTVD.Text) '.65
   ptabove.VerticalSection = CDbl(txtAboveVertSect.Text) '.42
   ptabove.northsouth = CDbl(txtAboveNorthSouth.Text) '.42
   ptabove.eastwest = CDbl(txtAboveEastWest.Text) '.94
   ptabove.turnrate = CDbl(txtAboveTurnRate.Text)  '.38
   ptabove.BuildRate = CDbl(txtAboveBuildRate.Text) '.62
   ptabove.DogLegSeverity = CDbl(txtAboveDogLegSev.Text) '.75
   ptabove.Northing = CDbl(txtAboveNorthing.Text) '.68
   ptabove.Easting = CDbl(txtAboveEasting.Text) '.07
 
  
   ptbelow.MeasuredDepth = CDbl(Text24.Text) '2500#
   ptbelow.Inclination = CDbl(Text10.Text) '44.1
   ptbelow.Azimuth = CDbl(Text9.Text) '21.77
   ptbelow.TrueVerticalDepth = CDbl(Text6.Text) '2335.5
   ptbelow.VerticalSection = CDbl(Text18.Text) '608.63
   ptbelow.northsouth = CDbl(Text12.Text) '615.26
   ptbelow.eastwest = CDbl(Text13.Text) '129.63
   ptbelow.turnrate = CDbl(Text14.Text) '1.11
   ptbelow.BuildRate = CDbl(Text15.Text) '2.65
   ptbelow.DogLegSeverity = CDbl(Text19.Text) '2.75
   ptbelow.Northing = CDbl(Text4.Text) '462673.42
   ptbelow.Easting = CDbl(Text5.Text) '638768.3

   
   depth = Text7.Text
   depthtype = Text8.Text
   
   
   If Interpolate(depth, depthtype, ptabove, ptbelow, ptnewpoint) = 0 Then
   
       Text4.Text = ptnewpoint.Northing
       Text5.Text = ptnewpoint.Easting
       Text6.Text = ptnewpoint.TrueVerticalDepth
       Text10.Text = ptnewpoint.Inclination
       Text9.Text = ptnewpoint.Azimuth
       Text12.Text = ptnewpoint.northsouth
       Text13.Text = ptnewpoint.eastwest
       Text14.Text = ptnewpoint.turnrate
       Text15.Text = ptnewpoint.BuildRate
       Text18.Text = ptnewpoint.VerticalSection
       Text19.Text = ptnewpoint.DogLegSeverity
       Text11.Text = globals.DogLegDistance
       Text24.Text = ptnewpoint.MeasuredDepth
       Text25.Text = globals.DogLegUnit
       
   
   
   Else
       Text6.Text = "error"
   End If
   
   Exit Sub
errorhandler:
   MsgBox ("Error: Check Input values")
   

    

End Sub

Private Sub Command3_Click()

On Error GoTo errorhandler

Dim ptlast As cSurveyPoint
Dim ptnewpoint As cSurveyPoint
Dim depth As Double, calcmode As Integer
Dim doglegangle As Double, northsouth As Double, eastwest As Double
Dim ptbeforelast As cSurveyPoint
   
   Set ptlast = New cSurveyPoint
   Set ptnewpoint = New cSurveyPoint
   Set ptbeforelast = New cSurveyPoint
   
   ptlast.MeasuredDepth = CDbl(txtAboveMD.Text) '2300#
   ptlast.Inclination = CDbl(txtAboveInc.Text) '38.82
   ptlast.Azimuth = CDbl(txtAboveAz.Text) '19.43
   ptlast.TrueVerticalDepth = CDbl(txtAboveTVD.Text) '2185.65
   ptlast.VerticalSection = CDbl(txtAboveVertSect.Text) '476.42
   ptlast.northsouth = CDbl(txtAboveNorthSouth.Text) '491.42
   ptlast.eastwest = CDbl(txtAboveEastWest.Text) '82.94
   ptlast.turnrate = CDbl(txtAboveTurnRate.Text) '1.38
   ptlast.BuildRate = CDbl(txtAboveBuildRate.Text) '2.62
   ptlast.DogLegSeverity = CDbl(txtAboveDogLegSev.Text) '2.75
   ptlast.Northing = CDbl(txtAboveNorthing.Text) '462635.68
   ptlast.Easting = CDbl(txtAboveEasting.Text) '638754.07

'   ptabove.measureddepth = CDbl(txtAboveMD.Text) '2300#
'   ptabove.inclination = CDbl(txtAboveInc.Text) '.82
'   ptabove.azimuth = CDbl(txtAboveAz.Text) '.43
'   ptabove.TrueVerticalDepth = CDbl(txtAboveTVD.Text) '.65
'   ptabove.VerticalSection = CDbl(txtAboveVertSect.Text) '.42
'   ptabove.northsouth = CDbl(txtAboveNorthSouth.Text) '.42
'   ptabove.eastwest = CDbl(txtAboveEastWest.Text) '.94
'   ptabove.turnrate = CDbl(txtAboveTurnRate.Text)  '.38
'   ptabove.buildrate = CDbl(txtAboveBuildRate.Text) '.62
'   ptabove.DogLegSeverity = CDbl(txtAboveDogLegSev.Text) '.75
'   ptabove.Northing = CDbl(txtAboveNorthing.Text) '.68
'   ptabove.Easting = CDbl(txtAboveEasting.Text) '.07
   
   depth = Text16.Text
   calcmode = Text17.Text
   Inclination = Text20.Text
   doglegangle = Text21.Text
   northsouth = Text22.Text
   eastwest = Text23.Text
      
    
  If Extrapolate(depth, calcmode, Inclination, doglegangle, northsouth, eastwest, ptlast, ptnewpoint) = 0 Then
       Text4.Text = ptnewpoint.Northing
       Text5.Text = ptnewpoint.Easting
       Text6.Text = ptnewpoint.TrueVerticalDepth
       Text10.Text = ptnewpoint.Inclination
       Text9.Text = ptnewpoint.Azimuth
       Text12.Text = ptnewpoint.northsouth
       Text13.Text = ptnewpoint.eastwest
       Text14.Text = ptnewpoint.turnrate
       Text15.Text = ptnewpoint.BuildRate
       Text18.Text = ptnewpoint.VerticalSection
       Text19.Text = ptnewpoint.DogLegSeverity
       Text11.Text = globals.DogLegDistance
       Text24.Text = ptnewpoint.MeasuredDepth
       Text25.Text = globals.DogLegUnit
   Else
       Text6.Text = "error"
   End If
    
Exit Sub
errorhandler:
   MsgBox ("Error: Check Input values")
   

End Sub

Private Sub Command4_Click()
On Error GoTo errorhandler
Dim ptabove As cSurveyPoint
Dim ptnewpoint As cSurveyPoint
Dim MeasuredDepth As Double, Inclination As Double, Azimuth As Double
Dim ptbelow As cSurveyPoint
Dim BuildRate As Double
Dim turnrate As Double
Dim bkm As Variant

Set ptabove = New cSurveyPoint
Set ptnewpoint = New cSurveyPoint
Set ptbelow = New cSurveyPoint
  
bkm = TDBGrid1.GetBookmark(-1)

'Get the current data from the current row.
MeasuredDepth = CDbl(TDBGrid1.Columns("MeasuredDepth").Value)
Inclination = CDbl(TDBGrid1.Columns("Inclination").Value)
Azimuth = CDbl(TDBGrid1.Columns("Azimuth").Value)

'Get Point above data
ptabove.MeasuredDepth = CDbl(TDBGrid1.Columns("MeasuredDepth").CellValue(bkm))
ptabove.Inclination = CDbl(TDBGrid1.Columns("Inclination").CellValue(bkm))
ptabove.Azimuth = CDbl(TDBGrid1.Columns("Azimuth").CellValue(bkm))
ptabove.TrueVerticalDepth = CDbl(TDBGrid1.Columns("TVD").CellValue(bkm))
ptabove.VerticalSection = CDbl(TDBGrid1.Columns("VerticalSection").CellValue(bkm))
ptabove.northsouth = CDbl(TDBGrid1.Columns("NS").CellValue(bkm))
ptabove.eastwest = CDbl(TDBGrid1.Columns("EW").CellValue(bkm))
ptabove.turnrate = CDbl(TDBGrid1.Columns("WalkRate").CellValue(bkm))
ptabove.BuildRate = CDbl(TDBGrid1.Columns("Buildrate").CellValue(bkm))
ptabove.DogLegSeverity = CDbl(TDBGrid1.Columns("DLS").CellValue(bkm))
ptabove.Northing = CDbl(TDBGrid1.Columns("Northing").CellValue(bkm))
ptabove.Easting = CDbl(TDBGrid1.Columns("Easting").CellValue(bkm))
   

If SurveyCalculation(MeasuredDepth, Inclination, Azimuth, ptabove, ptnewpoint) = 0 Then
   TDBGrid1.Columns("MeasuredDepth").Value = ptnewpoint.MeasuredDepth
   TDBGrid1.Columns("Inclination").Value = ptnewpoint.Inclination
   TDBGrid1.Columns("Azimuth").Value = ptnewpoint.Azimuth
   TDBGrid1.Columns("TVD").Value = ptnewpoint.TrueVerticalDepth
   TDBGrid1.Columns("VerticalSection").Value = ptnewpoint.VerticalSection
   TDBGrid1.Columns("NS").Value = ptnewpoint.northsouth
   TDBGrid1.Columns("EW").Value = ptnewpoint.eastwest
   TDBGrid1.Columns("DLS").Value = ptnewpoint.DogLegSeverity
   TDBGrid1.Columns("BuildRate").Value = ptnewpoint.BuildRate
   TDBGrid1.Columns("WalkRate").Value = ptnewpoint.turnrate
   TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
   TDBGrid1.Columns("Easting").Value = ptnewpoint.Easting
   'TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
   'TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
   'TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
'       Text5.Text = ptnewpoint.Easting
'       Text6.Text = ptnewpoint.TrueVerticalDepth
'       Text10.Text = ptnewpoint.inclination
'       Text9.Text = ptnewpoint.azimuth
'
'       Text12.Text = ptnewpoint.northsouth
'
'       Text13.Text = ptnewpoint.eastwest
'
'       Text14.Text = ptnewpoint.turnrate
'       Text15.Text = ptnewpoint.buildrate
'       Text18.Text = ptnewpoint.VerticalSection
'       Text19.Text = ptnewpoint.DogLegSeverity
'       Text11.Text = globals.DogLegDistance
'
'       Text24.Text = ptnewpoint.measureddepth
'       Text25.Text = globals.DogLegUnit
       
   Else
          MsgBox "An Error has occured"
   End If
   
Exit Sub
errorhandler:
   MsgBox ("Error: Check Input values")
   

End Sub

Private Sub Command5_Click()
On Error GoTo errorhandler
Dim ptabove As cSurveyPoint
Dim ptnewpoint As cSurveyPoint
Dim MeasuredDepth As Double, Inclination As Double, Azimuth As Double
Dim ptbelow As cSurveyPoint
Dim BuildRate As Double
Dim turnrate As Double
Dim bkm As Variant
Dim i As Integer

Set ptabove = New cSurveyPoint
Set ptnewpoint = New cSurveyPoint
Set ptbelow = New cSurveyPoint
  

adoDataCon.Recordset.MoveFirst
adoDataCon.Recordset.MoveNext
Do While Not adoDataCon.Recordset.EOF
bkm = TDBGrid1.GetBookmark(-1)
   
      'Get the current data from the current row.
      MeasuredDepth = CDbl(TDBGrid1.Columns("MeasuredDepth").Value)
      Inclination = CDbl(TDBGrid1.Columns("Inclination").Value)
      Azimuth = CDbl(TDBGrid1.Columns("Azimuth").Value)
      
      'Get Point above data
      ptabove.MeasuredDepth = CDbl(TDBGrid1.Columns("MeasuredDepth").CellValue(bkm))
      ptabove.Inclination = CDbl(TDBGrid1.Columns("Inclination").CellValue(bkm))
      ptabove.Azimuth = CDbl(TDBGrid1.Columns("Azimuth").CellValue(bkm))
      ptabove.TrueVerticalDepth = CDbl(TDBGrid1.Columns("TVD").CellValue(bkm))
      ptabove.VerticalSection = CDbl(TDBGrid1.Columns("VerticalSection").CellValue(bkm))
      ptabove.northsouth = CDbl(TDBGrid1.Columns("NS").CellValue(bkm))
      ptabove.eastwest = CDbl(TDBGrid1.Columns("EW").CellValue(bkm))
      ptabove.turnrate = CDbl(TDBGrid1.Columns("WalkRate").CellValue(bkm))
      ptabove.BuildRate = CDbl(TDBGrid1.Columns("Buildrate").CellValue(bkm))
      ptabove.DogLegSeverity = CDbl(TDBGrid1.Columns("DLS").CellValue(bkm))
      ptabove.Northing = CDbl(TDBGrid1.Columns("Northing").CellValue(bkm))
      ptabove.Easting = CDbl(TDBGrid1.Columns("Easting").CellValue(bkm))
      If SurveyCalculation(MeasuredDepth, Inclination, Azimuth, ptabove, ptnewpoint) = 0 Then
         TDBGrid1.Columns("MeasuredDepth").Value = ptnewpoint.MeasuredDepth
         TDBGrid1.Columns("Inclination").Value = ptnewpoint.Inclination
         TDBGrid1.Columns("Azimuth").Value = ptnewpoint.Azimuth
         TDBGrid1.Columns("TVD").Value = ptnewpoint.TrueVerticalDepth
         TDBGrid1.Columns("VerticalSection").Value = ptnewpoint.VerticalSection
         TDBGrid1.Columns("NS").Value = ptnewpoint.northsouth
         TDBGrid1.Columns("EW").Value = ptnewpoint.eastwest
         TDBGrid1.Columns("DLS").Value = ptnewpoint.DogLegSeverity
         TDBGrid1.Columns("BuildRate").Value = ptnewpoint.BuildRate
         TDBGrid1.Columns("WalkRate").Value = ptnewpoint.turnrate
         TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
         TDBGrid1.Columns("Easting").Value = ptnewpoint.Easting
         'TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
         'TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
         'TDBGrid1.Columns("Northing").Value = ptnewpoint.Northing
      Else
             MsgBox "An Error has occured"
      End If
      adoDataCon.Recordset.MoveNext
Loop
Exit Sub
errorhandler:
   MsgBox ("Error: Check Input values")
   End Sub

Private Sub Command6_Click()
Dim i As Integer
On Error GoTo errorhandler
adoDataCon.Recordset.MoveFirst
adoDataCon.Recordset.MoveNext
Do While Not adoDataCon.Recordset.EOF
   For i = 4 To 13
      adoDataCon.Recordset.Fields(i).Value = Null
   Next i
   adoDataCon.Recordset.MoveNext
Loop
Exit Sub
errorhandler:
   MsgBox ("Error: Check Input values")
End Sub

Private Sub Command7_Click()
Dim oSurveySeries As PDSIGraphing.CSeries
Dim oRS As ADODB.Recordset
Dim sY As Single, sX As Single
Dim sMinX As Single, sMaxX As Single, sMinY As Single, sMaxY As Single
Dim sSQL As String
Dim szRunDesc As String
Dim lVar As Long
Dim sSelectSQL As String

On Error GoTo err_handler
PDSIGraph1.InitGraph
Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
'nSeries = 0
Set oRS = New ADODB.Recordset
oRS.Open adoDataCon.Recordset.Clone
   oRS.MoveFirst
Do While Not oRS.EOF
   sX = oRS.Fields("VerticalSection").Value
   sY = oRS.Fields("TVD").Value
   oSurveySeries.SeriesShapeSize = 1.5 '2
   oSurveySeries.SeriesShape = stCircle
   oSurveySeries.SeriesPoints.Add sX, sY
   oRS.MoveNext
Loop
Call ScaleSurveyGraph
PDSIGraph1.YAxis.Reverse = True
PDSIGraph1.YAxis.ShowScale = True
PDSIGraph1.XAxis.ShowGridlines = True
PDSIGraph1.YAxis.ShowGridlines = True
PDSIGraph1.XAxisLabel.Caption = "Vertical Section (ft)"
PDSIGraph1.YAxisLabel.Caption = "TVDRT (ft)"
PDSIGraph1.Visible = True
exit_sub:
   Set oRS = Nothing
   Exit Sub
   
err_handler:
   MsgBox "An error has occured"
   Resume exit_sub
End Sub

Private Sub Command8_Click()
Dim oSurveySeries As PDSIGraphing.CSeries
Dim oRS As ADODB.Recordset
Dim sY As Single, sX As Single
Dim sMinX As Single, sMaxX As Single, sMinY As Single, sMaxY As Single
Dim sSQL As String
Dim szRunDesc As String
Dim lVar As Long
Dim sSelectSQL As String

On Error GoTo err_handler
PDSIGraph1.InitGraph
PDSIGraph1.ClearGraphPicture
Set oSurveySeries = PDSIGraph1.Series.Add("Difinitive Survey", "")
'nSeries = 0
Set oRS = New ADODB.Recordset
oRS.Open adoDataCon.Recordset.Clone
   oRS.MoveFirst
Do While Not oRS.EOF
   sX = oRS.Fields("EW").Value
   sY = oRS.Fields("NS").Value
   oSurveySeries.SeriesShapeSize = 1.5 '2
   oSurveySeries.SeriesShape = stCircle
   oSurveySeries.SeriesPoints.Add sX, sY
   oRS.MoveNext
Loop
Call ScaleSurveyGraph
PDSIGraph1.YAxis.Reverse = False
PDSIGraph1.YAxis.ShowScale = True
PDSIGraph1.XAxis.ShowGridlines = True
PDSIGraph1.YAxis.ShowGridlines = True
PDSIGraph1.XAxisLabel.Caption = "EW Displacement (ft)"
PDSIGraph1.YAxisLabel.Caption = "NS Displacement (ft)"
PDSIGraph1.Visible = True
exit_sub:
   Set oRS = Nothing
   Set oSurveySeries = Nothing
   Exit Sub
   
err_handler:
   MsgBox "An error has occured"
   Resume exit_sub
End Sub

Private Sub Command9_Click()
Load Form2
Form2.Show
'Unload Form2
End Sub

Private Sub extra_Click()
MsgBox ("Whats this for")
End Sub

Private Sub Form_Load()
   txtAboveMD.Text = CStr(2300#)
   txtAboveInc.Text = CStr(38.82)
   txtAboveAz.Text = CStr(19.43)
   txtAboveTVD.Text = CStr(2185.65)
   txtAboveVertSect.Text = CStr(476.42)
   txtAboveNorthSouth.Text = CStr(491.42)
   txtAboveEastWest.Text = CStr(82.94)
   txtAboveTurnRate.Text = CStr(1.38)
   txtAboveBuildRate.Text = CStr(2.62)
   txtAboveDogLegSev.Text = CStr(2.75)
   txtAboveNorthing.Text = CStr(462635.68)
   txtAboveEasting.Text = CStr(638754.07)

Set cnRS = New ADODB.Connection
         strConn = "Provider=MSDataShape.1;"
         strConn = strConn & "Data Source=" & App.Path & "\TestDBSurvey.mdb" & ";"
         strConn = strConn & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         strConn = strConn & "Persist Security Info=True;"
         strConn = strConn & "Jet OLEDB:Database Password=;"
PDSIGraph1.Visible = False
cnRS.ConnectionString = strConn
cnRS.Open
TDBGrid1.Visible = False
sSQL = "SELECT tblSurveyData.WellID From tblSurveyData GROUP BY tblSurveyData.WellID"
Set rsWell = New ADODB.Recordset
rsWell.Open sSQL, cnRS, adOpenStatic, adLockReadOnly, adCmdText
'cnRS.Close
Do While Not rsWell.EOF
   Combo1.AddItem rsWell.Fields("WellID").Value
   rsWell.MoveNext
Loop
Set rsWell = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set cnRS = Nothing
Set rsSQL = Nothing
End Sub

Private Sub ft_Click()
  
globals.DogLegUnit = 1

End Sub

Private Sub ft100_Click()
globals.DogLegDistance = 100#

End Sub

Private Sub inter_Click()
MsgBox ("0 for Measureddepth, 1 for TVD")
End Sub

Private Sub m_Click()
  
  
globals.DogLegUnit = 0


End Sub

Private Sub meter30_Click()
globals.DogLegDistance = 30#

End Sub

Private Sub MinCurve_Click()
   
   Set globals = New cSurveyGlobals
   
globals.SurveyMethod = 0
globals.VerticalSectionAzimuth = 23.26
txtGlobalVertSectAz.Text = globals.VerticalSectionAzimuth

If globals.SurveyMethod = 0 Then
   Frame1.Visible = True
   Frame2.Visible = True
   Frame3.Visible = True
   Frame4.Visible = True
   
   ' Survey calculation test
   Text1.Text = 2400                'measured depth
   Text2.Text = 41.4511824462644    'inclination
   Text3.Text = 20.6603838591422    'azimuth
   
   ' Interpolate test
   Text7.Text = 2262.09798474894    'depth
   Text8.Text = 1                   'depth type
   
   ' Extrapolate test
   Text16.Text = 2262.09798474894   'depth
   Text17.Text = 5                  'calcmode
   Text20.Text = 41.45              'inclination
   Text21.Text = 2.75               'doglegangle
   Text22.Text = 551.960479496259   'northsouth
   Text23.Text = 105.048278393633   'eastwest
End If
End Sub

Private Sub RC_Click()
   
globals.SurveyMethod = 2

End Sub

Private Sub T_Click()
   
globals.SurveyMethod = 1

End Sub


Private Sub txtGlobalVertSectAz_Change()
   globals.VerticalSectionAzimuth = CDbl(Val(txtGlobalVertSectAz.Text))
End Sub

Private Sub ScaleSurveyGraph()
Dim sMinX As Single, sMaxX As Single
Dim sMinY As Single, sMaxY As Single
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim sX As Single
Dim sY As Single

'   If Not bAutoScale Then
'      Exit Sub
'   End If
   
   sMinX = 99999
   sMinY = 99999

   For Each oSeries In PDSIGraph1.Series
      For Each oPoint In oSeries.SeriesPoints
         sX = oPoint.X
         sY = oPoint.Y
      
         If sX < sMinX And (sX <> 0) Then
            sMinX = sX
         End If
         If sX > sMaxX Then
            sMaxX = sX
         End If
         If sY < sMinY And (sY <> 0) Then
            sMinY = sY
         End If
         If sY > sMaxY Then
            sMaxY = sY
         End If
      Next
   Next
   
   If sMinX = 99999 Then
      sMinX = 0
   End If
   If sMinY = 99999 Then
      sMinY = 0
   End If
   
   sMinX = sMinX \ 100
   'sMinX = Int(sMinX / 1.005)
   sMinX = sMinX * 100
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxX = (sMaxX \ 100) + 1
   'sMaxX = Int(sMaxX * 1.005)
   sMaxX = sMaxX * 100
   
   sMinY = sMinY \ 50 '100
   sMinY = Int(sMinY / 1.005)
   sMinY = sMinY * 50 '100
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxY = (sMaxY \ 50) + 1 '100) + 1
   sMaxY = Int(sMaxY * 1.005)
   sMaxY = sMaxY * 50 '100
   
Dim iUnit As Integer
Dim sDiff As Single

   With PDSIGraph1.XAxis
      .Min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
      sDiff = .Max - .Min
      If (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .Unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .Unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .Unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .Unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .Unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .Unit = 500
      ElseIf (sDiff \ 1000) < 8 Then
         iUnit = (sDiff \ 1000)
         .Unit = 1000
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .Unit = (.Max - .Min) \ iUnit   '200
      End If
      
      .MinorUnit = .Unit / 5
   End With
   
   
   With PDSIGraph1.YAxis
      .Min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
   
      sDiff = .Max - .Min
      If (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .Unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .Unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .Unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .Unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .Unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .Unit = 500
      ElseIf (sDiff \ 1000) < 8 Then
         iUnit = (sDiff \ 1000)
         .Unit = 1000
      ElseIf (sDiff \ 2000) < 8 Then
         iUnit = (sDiff \ 2000)
         .Unit = 2000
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
         .Unit = (.Max - .Min) \ iUnit   '200
      End If
      
      .MinorUnit = .Unit / 5
   End With
End Sub
Public Sub RWEB_Open()
    If cnRS.State <> adStateOpen Then
        cnRS.Open
    End If
End Sub


Public Sub RWEB_Close()
    If cnRS.State <> adStateClosed Then
        cnRS.Close
    End If
End Sub

