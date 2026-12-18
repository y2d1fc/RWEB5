VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmLWD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LWD Screen"
   ClientHeight    =   10380
   ClientLeft      =   -255
   ClientTop       =   435
   ClientWidth     =   13905
   ControlBox      =   0   'False
   HelpContextID   =   18
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   10380
   ScaleWidth      =   13905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   3570
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLWD.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   262
      Top             =   9915
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   4695
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLWD.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   9915
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnReports 
      Caption         =   "Report..."
      Height          =   375
      Left            =   5490
      TabIndex        =   8
      Top             =   9915
      Width           =   1275
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   3945
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLWD.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   9915
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   4305
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLWD.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   9915
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add"
      Enabled         =   0   'False
      Height          =   375
      Left            =   180
      TabIndex        =   3
      Top             =   9915
      Width           =   1275
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   1530
      TabIndex        =   4
      Top             =   9915
      Width           =   1275
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   12630
      TabIndex        =   9
      Top             =   9915
      Width           =   1215
   End
   Begin VB.Frame fraLWDRuns 
      Caption         =   "LWD Runs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9765
      Left            =   120
      TabIndex        =   1
      Top             =   60
      Width           =   2625
      Begin MSComctlLib.TreeView tvwLWD 
         Height          =   9435
         Left            =   90
         TabIndex        =   2
         Top             =   240
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   16642
         _Version        =   393217
         HideSelection   =   0   'False
         Indentation     =   353
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   90
      Top             =   7320
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":0D9B
            Key             =   "Root"
            Object.Tag             =   "Root"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":0EAD
            Key             =   "Root_Selected"
            Object.Tag             =   "Root_Selected"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":11FF
            Key             =   "Ops"
            Object.Tag             =   "Ops"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":1551
            Key             =   "Ops_Selected"
            Object.Tag             =   "Ops_Selected"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":18A3
            Key             =   "Run"
            Object.Tag             =   "Run"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":1BF5
            Key             =   "Run_Selected"
            Object.Tag             =   "Run_Selected"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":1F47
            Key             =   "Tool"
            Object.Tag             =   "Tool"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":2299
            Key             =   "Tool_Selected"
            Object.Tag             =   "Tool_Selected"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":25EB
            Key             =   "Clock"
            Object.Tag             =   "Clock"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":293D
            Key             =   "Ops_new"
            Object.Tag             =   "Ops_new"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLWD.frx":2C8F
            Key             =   "Ops_new_Selected"
            Object.Tag             =   "Ops_new_Selected"
         EndProperty
      EndProperty
   End
   Begin TabDlg.SSTab tabData 
      Height          =   6015
      Left            =   2895
      TabIndex        =   10
      Top             =   285
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   10610
      _Version        =   393216
      Style           =   1
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Header"
      TabPicture(0)   =   "frmLWD.frx":2FE1
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label5"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblLWDpipTag"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label1(3)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label1(1)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "lblMaxCircBHT"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label1(0)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "lblLWDCsgShoe"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label1(5)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label1(7)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "dbBitRun"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "dbContractorName"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "dtpServiceDate"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "cmdSaveHeader"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "txtSCRunNo"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "txtComments"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "txtLWDpipTag"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtLWDCsgShoe"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Picture1"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtMaxCircBHT"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtBitRunNo"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtRunNo"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "cmdShowBitRun"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtToolStringDesc"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtWitnesses"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "cmdWitness"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).ControlCount=   28
      TabCaption(1)   =   "Telemetry Data"
      TabPicture(1)   =   "frmLWD.frx":2FFD
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cboTelType"
      Tab(1).Control(1)=   "cmdSaveTelemetry"
      Tab(1).Control(2)=   "fraPulserPowerType"
      Tab(1).Control(3)=   "fraToolPowerType"
      Tab(1).Control(4)=   "txtPulserFreq"
      Tab(1).Control(5)=   "txtTelemetryRate"
      Tab(1).Control(6)=   "txtPulserAh_In"
      Tab(1).Control(7)=   "txtPulserAh_Out"
      Tab(1).Control(8)=   "txtToolBatteryType"
      Tab(1).Control(9)=   "txtToolBatteryAh_In"
      Tab(1).Control(10)=   "txtToolBatteryAh_Out"
      Tab(1).Control(11)=   "txtStartTimeDelay"
      Tab(1).Control(12)=   "txtPressureDrop"
      Tab(1).Control(13)=   "txtMaxExpectedROP"
      Tab(1).Control(14)=   "txtChokeSize"
      Tab(1).Control(15)=   "txtToolMemoryIn"
      Tab(1).Control(16)=   "txtExpectedFlowRate"
      Tab(1).Control(17)=   "txtMinFlowRate"
      Tab(1).Control(18)=   "Label9"
      Tab(1).Control(19)=   "Label10"
      Tab(1).Control(20)=   "Label13"
      Tab(1).Control(21)=   "lblPulserFreq"
      Tab(1).Control(22)=   "lblTelemetryRate"
      Tab(1).Control(23)=   "lblPulserAh_In"
      Tab(1).Control(24)=   "lblPulserAh_Out"
      Tab(1).Control(25)=   "lblToolBatteryType"
      Tab(1).Control(26)=   "lblToolBatteryAh_In"
      Tab(1).Control(27)=   "lblToolBatteryAh_Out"
      Tab(1).Control(28)=   "lblStartTimeDelay"
      Tab(1).Control(29)=   "lblPressureDrop"
      Tab(1).Control(30)=   "lblMaxExpectedROP"
      Tab(1).Control(31)=   "lblChokeSize"
      Tab(1).Control(32)=   "lblToolMemoryIn"
      Tab(1).Control(33)=   "lblExpectedFlowRate"
      Tab(1).Control(34)=   "lblMinFlowRate"
      Tab(1).ControlCount=   35
      TabCaption(2)   =   "Hole Data"
      TabPicture(2)   =   "frmLWD.frx":3019
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "cmdQueryHoleData"
      Tab(2).Control(1)=   "txtHole_Problems"
      Tab(2).Control(2)=   "txtAzEnd"
      Tab(2).Control(3)=   "txtAzStart"
      Tab(2).Control(4)=   "txtInclEnd"
      Tab(2).Control(5)=   "txtInclStart"
      Tab(2).Control(6)=   "cmdSaveHole"
      Tab(2).Control(7)=   "tbrSurvey"
      Tab(2).Control(8)=   "Label15"
      Tab(2).Control(9)=   "lblAzEnd"
      Tab(2).Control(10)=   "lblAzStart"
      Tab(2).Control(11)=   "lblInclEnd"
      Tab(2).Control(12)=   "lblInclStart"
      Tab(2).ControlCount=   13
      TabCaption(3)   =   "Time Data"
      TabPicture(3)   =   "frmLWD.frx":3035
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "txtTotTrippingTime"
      Tab(3).Control(1)=   "txtTotDownTime"
      Tab(3).Control(2)=   "txtTotLostTime"
      Tab(3).Control(3)=   "txtTotPumpTime"
      Tab(3).Control(4)=   "txtTotWipingTime"
      Tab(3).Control(5)=   "txtTotDrillingTime"
      Tab(3).Control(6)=   "cmdSaveTime"
      Tab(3).Control(7)=   "txtTotInvisibleLostTime"
      Tab(3).Control(8)=   "dtpDateTimeIn"
      Tab(3).Control(9)=   "dtpDateTimeOut"
      Tab(3).Control(10)=   "lblTotDownTime"
      Tab(3).Control(11)=   "lblTotLostTime"
      Tab(3).Control(12)=   "lblTotPumpTime"
      Tab(3).Control(13)=   "Label1(4)"
      Tab(3).Control(14)=   "lblTotInvisibleLostTime"
      Tab(3).Control(15)=   "lblTotTrippingTime"
      Tab(3).Control(16)=   "lblTotWipingTime"
      Tab(3).Control(17)=   "lblTotDrillingTime"
      Tab(3).Control(18)=   "Label1(2)"
      Tab(3).ControlCount=   19
      TabCaption(4)   =   "Mud Data"
      TabPicture(4)   =   "frmLWD.frx":3051
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "fraMudType"
      Tab(4).Control(1)=   "cmdSaveMud"
      Tab(4).Control(2)=   "cmdLoadDGR"
      Tab(4).Control(3)=   "txtYieldPoint"
      Tab(4).Control(4)=   "txtFL_HPHT"
      Tab(4).Control(5)=   "txtFL_API"
      Tab(4).Control(6)=   "txtLCM"
      Tab(4).Control(7)=   "txtMudWeight"
      Tab(4).Control(8)=   "txtCorr_Solids_pc"
      Tab(4).Control(9)=   "txtFViscosity"
      Tab(4).Control(10)=   "txtMudName"
      Tab(4).Control(11)=   "txtPViscosity"
      Tab(4).Control(12)=   "txtHGS_pc"
      Tab(4).Control(13)=   "txtYieldPointMax"
      Tab(4).Control(14)=   "txtYieldPointMin"
      Tab(4).Control(15)=   "txtFL_APIMax"
      Tab(4).Control(16)=   "txtFL_APIMin"
      Tab(4).Control(17)=   "txtFL_HPHTMax"
      Tab(4).Control(18)=   "txtFL_HPHTMin"
      Tab(4).Control(19)=   "txtCorr_Solids_pcMin"
      Tab(4).Control(20)=   "txtCorr_Solids_pcMax"
      Tab(4).Control(21)=   "txtHGS_pcMin"
      Tab(4).Control(22)=   "txtHGS_pcMax"
      Tab(4).Control(23)=   "txtMudWeightMax"
      Tab(4).Control(24)=   "txtMudWeightMin"
      Tab(4).Control(25)=   "txtFViscosityMax"
      Tab(4).Control(26)=   "txtFViscosityMin"
      Tab(4).Control(27)=   "txtPViscosityMax"
      Tab(4).Control(28)=   "txtPViscosityMin"
      Tab(4).Control(29)=   "txtLCMMax"
      Tab(4).Control(30)=   "txtLCMMin"
      Tab(4).Control(31)=   "picMudOil"
      Tab(4).Control(31).Enabled=   0   'False
      Tab(4).Control(32)=   "picMudWater"
      Tab(4).Control(32).Enabled=   0   'False
      Tab(4).Control(33)=   "Line1(0)"
      Tab(4).Control(34)=   "Line1(1)"
      Tab(4).Control(35)=   "Label16"
      Tab(4).Control(36)=   "lblFL_HPHT"
      Tab(4).Control(37)=   "lblFL_API"
      Tab(4).Control(38)=   "lblLCM"
      Tab(4).Control(39)=   "lblMudWeight"
      Tab(4).Control(40)=   "lblCorr_Solids_pc"
      Tab(4).Control(41)=   "lblFViscosity"
      Tab(4).Control(42)=   "Label17"
      Tab(4).Control(43)=   "lblPViscosity"
      Tab(4).Control(44)=   "lblYieldPoint"
      Tab(4).Control(45)=   "lblHGS_pc"
      Tab(4).Control(46)=   "Label6"
      Tab(4).Control(47)=   "Label14"
      Tab(4).Control(48)=   "Label18"
      Tab(4).Control(49)=   "Label19"
      Tab(4).Control(50)=   "Label20"
      Tab(4).Control(51)=   "Label21"
      Tab(4).ControlCount=   52
      Begin VB.CommandButton cmdWitness 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   8745
         Picture         =   "frmLWD.frx":306D
         Style           =   1  'Graphical
         TabIndex        =   265
         Top             =   2415
         Width           =   270
      End
      Begin VB.TextBox txtWitnesses 
         Height          =   300
         Left            =   5820
         TabIndex        =   264
         Top             =   2385
         Width           =   3225
      End
      Begin VB.TextBox txtTotTrippingTime 
         Height          =   315
         Left            =   -73080
         Locked          =   -1  'True
         TabIndex        =   248
         Top             =   2310
         Width           =   1410
      End
      Begin VB.TextBox txtTotDownTime 
         Height          =   315
         Left            =   -68535
         Locked          =   -1  'True
         TabIndex        =   254
         Top             =   1920
         Width           =   1410
      End
      Begin VB.TextBox txtTotLostTime 
         Height          =   315
         Left            =   -68535
         Locked          =   -1  'True
         TabIndex        =   258
         Top             =   2685
         Width           =   1410
      End
      Begin VB.TextBox txtTotPumpTime 
         Height          =   315
         Left            =   -68535
         Locked          =   -1  'True
         TabIndex        =   252
         Top             =   1530
         Width           =   1410
      End
      Begin VB.TextBox txtTotWipingTime 
         Height          =   315
         Left            =   -73080
         Locked          =   -1  'True
         TabIndex        =   246
         Top             =   1920
         Width           =   1410
      End
      Begin VB.TextBox txtTotDrillingTime 
         Height          =   315
         Left            =   -73080
         Locked          =   -1  'True
         TabIndex        =   244
         Top             =   1530
         Width           =   1410
      End
      Begin VB.CommandButton cmdSaveTime 
         Caption         =   "&Save"
         Enabled         =   0   'False
         Height          =   375
         Left            =   -65550
         TabIndex        =   260
         Top             =   2925
         Width           =   1215
      End
      Begin VB.TextBox txtTotInvisibleLostTime 
         Height          =   315
         Left            =   -68535
         Locked          =   -1  'True
         TabIndex        =   256
         Top             =   2295
         Width           =   1410
      End
      Begin VB.Frame fraMudType 
         Height          =   435
         Left            =   -73830
         TabIndex        =   150
         Top             =   2740
         Width           =   2355
         Begin VB.OptionButton optMudType 
            Caption         =   "Water Base"
            Height          =   225
            Index           =   1
            Left            =   150
            TabIndex        =   151
            Top             =   150
            Width           =   1185
         End
         Begin VB.OptionButton optMudType 
            Caption         =   "Oil Base"
            Height          =   225
            Index           =   0
            Left            =   1335
            TabIndex        =   152
            Top             =   150
            Width           =   945
         End
      End
      Begin VB.CommandButton cmdSaveMud 
         Caption         =   "&Save"
         Enabled         =   0   'False
         Height          =   375
         Left            =   -65505
         TabIndex        =   154
         Top             =   2940
         Width           =   1215
      End
      Begin VB.CommandButton cmdLoadDGR 
         Caption         =   "&Auto Query"
         Height          =   375
         Left            =   -66795
         TabIndex        =   153
         Top             =   2910
         Width           =   1215
      End
      Begin VB.TextBox txtYieldPoint 
         Height          =   315
         Left            =   -67365
         TabIndex        =   135
         Top             =   1200
         Width           =   1000
      End
      Begin VB.TextBox txtFL_HPHT 
         Height          =   315
         Left            =   -67365
         TabIndex        =   141
         Top             =   1865
         Width           =   1000
      End
      Begin VB.TextBox txtFL_API 
         Height          =   315
         Left            =   -67365
         TabIndex        =   138
         Top             =   1535
         Width           =   1000
      End
      Begin VB.TextBox txtLCM 
         Height          =   315
         Left            =   -72795
         TabIndex        =   132
         Top             =   2195
         Width           =   1000
      End
      Begin VB.TextBox txtMudWeight 
         Height          =   315
         Left            =   -72795
         TabIndex        =   123
         Top             =   1220
         Width           =   1000
      End
      Begin VB.TextBox txtCorr_Solids_pc 
         Height          =   315
         Left            =   -67365
         TabIndex        =   144
         Top             =   2195
         Width           =   1000
      End
      Begin VB.TextBox txtFViscosity 
         Height          =   315
         Left            =   -72795
         TabIndex        =   126
         Top             =   1535
         Width           =   1000
      End
      Begin VB.TextBox txtMudName 
         Height          =   315
         Left            =   -72975
         ScrollBars      =   2  'Vertical
         TabIndex        =   122
         Top             =   555
         Width           =   3360
      End
      Begin VB.TextBox txtPViscosity 
         Height          =   315
         Left            =   -72795
         TabIndex        =   129
         Top             =   1865
         Width           =   1000
      End
      Begin VB.TextBox txtHGS_pc 
         Height          =   315
         Left            =   -67365
         TabIndex        =   147
         Top             =   2510
         Width           =   1000
      End
      Begin VB.TextBox txtYieldPointMax 
         Height          =   315
         Left            =   -65310
         TabIndex        =   137
         Top             =   1200
         Width           =   1000
      End
      Begin VB.TextBox txtYieldPointMin 
         Height          =   315
         Left            =   -66345
         TabIndex        =   136
         Top             =   1200
         Width           =   1000
      End
      Begin VB.TextBox txtFL_APIMax 
         Height          =   315
         Left            =   -65310
         TabIndex        =   140
         Top             =   1535
         Width           =   1000
      End
      Begin VB.TextBox txtFL_APIMin 
         Height          =   315
         Left            =   -66345
         TabIndex        =   139
         Top             =   1535
         Width           =   1000
      End
      Begin VB.TextBox txtFL_HPHTMax 
         Height          =   315
         Left            =   -65310
         TabIndex        =   143
         Top             =   1865
         Width           =   1000
      End
      Begin VB.TextBox txtFL_HPHTMin 
         Height          =   315
         Left            =   -66345
         TabIndex        =   142
         Top             =   1865
         Width           =   1000
      End
      Begin VB.TextBox txtCorr_Solids_pcMin 
         Height          =   315
         Left            =   -66345
         TabIndex        =   145
         Top             =   2195
         Width           =   1000
      End
      Begin VB.TextBox txtCorr_Solids_pcMax 
         Height          =   315
         Left            =   -65310
         TabIndex        =   146
         Top             =   2175
         Width           =   1000
      End
      Begin VB.TextBox txtHGS_pcMin 
         Height          =   315
         Left            =   -66345
         TabIndex        =   148
         Top             =   2520
         Width           =   1000
      End
      Begin VB.TextBox txtHGS_pcMax 
         Height          =   315
         Left            =   -65310
         TabIndex        =   149
         Top             =   2510
         Width           =   1000
      End
      Begin VB.TextBox txtMudWeightMax 
         Height          =   315
         Left            =   -70695
         TabIndex        =   125
         Top             =   1200
         Width           =   1000
      End
      Begin VB.TextBox txtMudWeightMin 
         Height          =   315
         Left            =   -71745
         TabIndex        =   124
         Top             =   1220
         Width           =   1000
      End
      Begin VB.TextBox txtFViscosityMax 
         Height          =   315
         Left            =   -70695
         TabIndex        =   128
         Top             =   1535
         Width           =   1000
      End
      Begin VB.TextBox txtFViscosityMin 
         Height          =   315
         Left            =   -71745
         TabIndex        =   127
         Top             =   1535
         Width           =   1000
      End
      Begin VB.TextBox txtPViscosityMax 
         Height          =   315
         Left            =   -70695
         TabIndex        =   131
         Top             =   1865
         Width           =   1000
      End
      Begin VB.TextBox txtPViscosityMin 
         Height          =   315
         Left            =   -71730
         TabIndex        =   130
         Top             =   1865
         Width           =   1000
      End
      Begin VB.TextBox txtLCMMax 
         Height          =   315
         Left            =   -70695
         TabIndex        =   134
         Top             =   2195
         Width           =   1000
      End
      Begin VB.TextBox txtLCMMin 
         Height          =   315
         Left            =   -71730
         TabIndex        =   133
         Top             =   2195
         Width           =   1000
      End
      Begin VB.CommandButton cmdQueryHoleData 
         Caption         =   "Auto Query"
         Height          =   330
         Left            =   -67860
         TabIndex        =   54
         Top             =   1050
         Width           =   1215
      End
      Begin VB.TextBox txtToolStringDesc 
         Height          =   315
         Left            =   5820
         TabIndex        =   25
         Top             =   2010
         Width           =   2985
      End
      Begin VB.TextBox txtHole_Problems 
         Height          =   735
         Left            =   -73950
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   56
         Top             =   2280
         Width           =   7695
      End
      Begin VB.TextBox txtAzEnd 
         Height          =   315
         Left            =   -69330
         TabIndex        =   53
         Top             =   1440
         Width           =   1205
      End
      Begin VB.TextBox txtAzStart 
         Height          =   315
         Left            =   -69330
         TabIndex        =   52
         Top             =   1050
         Width           =   1205
      End
      Begin VB.TextBox txtInclEnd 
         Height          =   315
         Left            =   -72270
         TabIndex        =   51
         Top             =   1440
         Width           =   1205
      End
      Begin VB.TextBox txtInclStart 
         Height          =   315
         Left            =   -72270
         TabIndex        =   50
         Top             =   1065
         Width           =   1205
      End
      Begin VB.CommandButton cmdSaveHole 
         Caption         =   "&Save"
         Enabled         =   0   'False
         Height          =   375
         Left            =   -65430
         TabIndex        =   57
         Top             =   3090
         Width           =   1215
      End
      Begin VB.ComboBox cboTelType 
         Height          =   315
         ItemData        =   "frmLWD.frx":310F
         Left            =   -73680
         List            =   "frmLWD.frx":3111
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   840
         Width           =   1755
      End
      Begin VB.CommandButton cmdSaveTelemetry 
         Caption         =   "&Save"
         Enabled         =   0   'False
         Height          =   375
         Left            =   -65430
         TabIndex        =   48
         Top             =   3180
         Width           =   1215
      End
      Begin VB.Frame fraPulserPowerType 
         Height          =   435
         Left            =   -70720
         TabIndex        =   34
         Top             =   720
         Width           =   2450
         Begin VB.OptionButton optPulserPowerType 
            Caption         =   "Both"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   2
            Left            =   1665
            TabIndex        =   120
            Top             =   150
            Width           =   660
         End
         Begin VB.OptionButton optPulserPowerType 
            Caption         =   "Turbine"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   1
            Left            =   840
            TabIndex        =   36
            Top             =   150
            Width           =   855
         End
         Begin VB.OptionButton optPulserPowerType 
            Caption         =   "Battery"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   0
            Left            =   30
            TabIndex        =   35
            Top             =   150
            Width           =   855
         End
      End
      Begin VB.Frame fraToolPowerType 
         Height          =   435
         Left            =   -67060
         TabIndex        =   40
         Top             =   720
         Width           =   2450
         Begin VB.OptionButton optToolPower 
            Caption         =   "Both"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   2
            Left            =   1740
            TabIndex        =   119
            Top             =   150
            Width           =   660
         End
         Begin VB.OptionButton optToolPower 
            Caption         =   "Turbine"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   1
            Left            =   840
            TabIndex        =   42
            Top             =   150
            Width           =   855
         End
         Begin VB.OptionButton optToolPower 
            Caption         =   "Battery"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   0
            Left            =   30
            TabIndex        =   41
            Top             =   150
            Width           =   855
         End
      End
      Begin VB.TextBox txtPulserFreq 
         Height          =   315
         Left            =   -70170
         TabIndex        =   37
         Top             =   1230
         Width           =   1205
      End
      Begin VB.TextBox txtTelemetryRate 
         Height          =   315
         Left            =   -73140
         TabIndex        =   28
         Top             =   1230
         Width           =   1205
      End
      Begin VB.TextBox txtPulserAh_In 
         Height          =   315
         Left            =   -70170
         TabIndex        =   38
         Top             =   1620
         Width           =   1205
      End
      Begin VB.TextBox txtPulserAh_Out 
         Height          =   315
         Left            =   -70170
         TabIndex        =   39
         Top             =   2010
         Width           =   1205
      End
      Begin VB.TextBox txtToolBatteryType 
         Height          =   315
         Left            =   -66550
         ScrollBars      =   2  'Vertical
         TabIndex        =   43
         Top             =   1230
         Width           =   1205
      End
      Begin VB.TextBox txtToolBatteryAh_In 
         Height          =   315
         Left            =   -66550
         TabIndex        =   44
         Top             =   1620
         Width           =   1205
      End
      Begin VB.TextBox txtToolBatteryAh_Out 
         Height          =   315
         Left            =   -66550
         TabIndex        =   45
         Top             =   2010
         Width           =   1205
      End
      Begin VB.TextBox txtStartTimeDelay 
         Height          =   315
         Left            =   -66550
         TabIndex        =   46
         Top             =   2400
         Width           =   1205
      End
      Begin VB.TextBox txtPressureDrop 
         Height          =   315
         Left            =   -73140
         TabIndex        =   30
         Top             =   2010
         Width           =   1205
      End
      Begin VB.TextBox txtMaxExpectedROP 
         Height          =   315
         Left            =   -73140
         TabIndex        =   31
         Top             =   2400
         Width           =   1205
      End
      Begin VB.TextBox txtChokeSize 
         Height          =   315
         Left            =   -73140
         TabIndex        =   29
         Top             =   1620
         Width           =   1205
      End
      Begin VB.TextBox txtToolMemoryIn 
         Height          =   315
         Left            =   -66525
         TabIndex        =   47
         Top             =   2790
         Width           =   1205
      End
      Begin VB.TextBox txtExpectedFlowRate 
         Height          =   315
         Left            =   -72870
         TabIndex        =   33
         Top             =   3180
         Width           =   930
      End
      Begin VB.TextBox txtMinFlowRate 
         Height          =   315
         Left            =   -72870
         TabIndex        =   32
         Top             =   2790
         Width           =   930
      End
      Begin VB.CommandButton cmdShowBitRun 
         Height          =   255
         Left            =   5280
         Picture         =   "frmLWD.frx":3113
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   810
         UseMaskColor    =   -1  'True
         Width           =   255
      End
      Begin VB.TextBox txtRunNo 
         Height          =   315
         Left            =   1065
         TabIndex        =   11
         Top             =   810
         Width           =   1215
      End
      Begin VB.TextBox txtBitRunNo 
         Height          =   315
         Left            =   4080
         TabIndex        =   19
         Top             =   780
         Width           =   1485
      End
      Begin VB.TextBox txtMaxCircBHT 
         Height          =   315
         Left            =   7320
         TabIndex        =   23
         Top             =   780
         Width           =   1485
      End
      Begin VB.PictureBox Picture1 
         Height          =   315
         Left            =   1050
         ScaleHeight     =   255
         ScaleWidth      =   3525
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   2340
         Width           =   3585
         Begin VB.TextBox txtEngineers 
            BorderStyle     =   0  'None
            Height          =   255
            Left            =   0
            TabIndex        =   16
            Top             =   0
            Width           =   3225
         End
         Begin VB.CommandButton cmdEngineer 
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3240
            Picture         =   "frmLWD.frx":31A5
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   0
            Width           =   270
         End
      End
      Begin VB.TextBox txtLWDCsgShoe 
         Height          =   315
         Left            =   7320
         TabIndex        =   24
         Top             =   1170
         Width           =   1485
      End
      Begin VB.TextBox txtLWDpipTag 
         Height          =   315
         Left            =   4080
         TabIndex        =   22
         Top             =   1170
         Width           =   1485
      End
      Begin VB.TextBox txtComments 
         Height          =   735
         Left            =   1050
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   18
         Top             =   2730
         Width           =   7785
      End
      Begin VB.TextBox txtSCRunNo 
         Height          =   315
         Left            =   1050
         TabIndex        =   12
         Top             =   1170
         Width           =   1215
      End
      Begin VB.CommandButton cmdSaveHeader 
         Caption         =   "&Save"
         Enabled         =   0   'False
         Height          =   375
         Left            =   9570
         TabIndex        =   26
         Top             =   3090
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpServiceDate 
         Height          =   315
         Left            =   1050
         TabIndex        =   13
         Top             =   1560
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy"
         DateIsNull      =   -1  'True
         Format          =   16056323
         CurrentDate     =   36710
      End
      Begin TrueDBGrid80.TDBGrid dbContractorName 
         Height          =   315
         Left            =   1050
         TabIndex        =   14
         Top             =   1950
         Width           =   3345
         _ExtentX        =   5900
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
         _StyleDefs(18)  =   "RecordSelectorStyle:id=315,.parent=2,.namedParent=317"
         _StyleDefs(19)  =   "FilterBarStyle:id=318,.parent=1,.namedParent=324"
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
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=316,.parent=315"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=323,.parent=318"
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
         _StyleDefs(53)  =   "Named:id=317:RecordSelector"
         _StyleDefs(54)  =   ":id=317,.parent=30"
         _StyleDefs(55)  =   "Named:id=324:FilterBar"
         _StyleDefs(56)  =   ":id=324,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid dbBitRun 
         Height          =   1485
         Left            =   4065
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   1110
         Visible         =   0   'False
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   2619
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "BitRunID"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Bit Run #"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Bit Size (x)"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Depth In (x)"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Depth Out (x)"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   5
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   953
         Splits(0).ScrollBars=   2
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=5"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1535"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1455"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(12)=   "Column(2).Width=1879"
         Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=1799"
         Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(17)=   "Column(3).Width=1984"
         Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=1905"
         Splits(0)._ColumnProps(20)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(22)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(23)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(24)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(25)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(26)=   "Column(4).Order=5"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         Appearance      =   0
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=61,.parent=2,.namedParent=63"
         _StyleDefs(17)  =   "FilterBarStyle:id=64,.parent=1,.namedParent=66"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=62,.parent=61"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=65,.parent=64"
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
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=56,.parent=11"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=53,.parent=12"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=54,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=55,.parent=15"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=60,.parent=11"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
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
         _StyleDefs(67)  =   "Named:id=63:RecordSelector"
         _StyleDefs(68)  =   ":id=63,.parent=30"
         _StyleDefs(69)  =   "Named:id=66:FilterBar"
         _StyleDefs(70)  =   ":id=66,.parent=29"
      End
      Begin MSComctlLib.Toolbar tbrSurvey 
         Height          =   390
         Left            =   -66510
         TabIndex        =   55
         Top             =   1020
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
      Begin MSComCtl2.DTPicker dtpDateTimeIn 
         Height          =   315
         Left            =   -73065
         TabIndex        =   243
         Top             =   1140
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         DateIsNull      =   -1  'True
         Format          =   16056323
         CurrentDate     =   36494
      End
      Begin MSComCtl2.DTPicker dtpDateTimeOut 
         Height          =   315
         Left            =   -68535
         TabIndex        =   250
         Top             =   1125
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         DateIsNull      =   -1  'True
         Format          =   16056323
         CurrentDate     =   36710
      End
      Begin VB.PictureBox picMudOil 
         Height          =   2535
         Left            =   -74910
         ScaleHeight     =   2475
         ScaleWidth      =   10740
         TabIndex        =   223
         TabStop         =   0   'False
         Top             =   3390
         Width           =   10800
         Begin VB.TextBox txtCaCl2Min 
            Height          =   315
            Left            =   3120
            TabIndex        =   192
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtEsterWaterRatioMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   187
            Top             =   1005
            Width           =   500
         End
         Begin VB.TextBox txtWaterPhaseSalMin 
            Height          =   315
            Left            =   3105
            TabIndex        =   183
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtElectricalStability 
            Height          =   315
            Left            =   2070
            TabIndex        =   179
            Top             =   330
            Width           =   1000
         End
         Begin VB.TextBox txtHotMudWeightMin 
            Height          =   315
            Left            =   8550
            TabIndex        =   195
            Top             =   330
            Width           =   1000
         End
         Begin VB.TextBox txtNaClMin 
            Height          =   315
            Left            =   8550
            TabIndex        =   204
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtLimeMin 
            Height          =   315
            Left            =   8550
            TabIndex        =   201
            Top             =   1005
            Width           =   1000
         End
         Begin VB.TextBox txtAlkalinityMin 
            Height          =   315
            Left            =   8550
            TabIndex        =   198
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtElectricalStabilityMax 
            Height          =   315
            Left            =   4155
            TabIndex        =   181
            Top             =   330
            Width           =   1000
         End
         Begin VB.TextBox txtElectricalStabilityMin 
            Height          =   315
            Left            =   3105
            TabIndex        =   180
            Top             =   330
            Width           =   1000
         End
         Begin VB.TextBox txtWaterPhaseSalMax 
            Height          =   315
            Left            =   4155
            TabIndex        =   184
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtWaterPhaseSal 
            Height          =   315
            Left            =   2070
            TabIndex        =   182
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtEsterWaterRatioMax 
            Height          =   315
            Left            =   4155
            TabIndex        =   189
            Top             =   1005
            Width           =   500
         End
         Begin VB.TextBox txtEsterWaterRatio 
            Height          =   315
            Left            =   2070
            TabIndex        =   185
            Top             =   1005
            Width           =   500
         End
         Begin VB.TextBox txtCaCl2Max 
            Height          =   315
            Left            =   4155
            TabIndex        =   193
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtCaCl2 
            Height          =   315
            Left            =   2070
            TabIndex        =   191
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtHotMudWeightMax 
            Height          =   315
            Left            =   9590
            TabIndex        =   196
            Top             =   330
            Width           =   1000
         End
         Begin VB.TextBox txtHotMudWeight 
            Height          =   315
            Left            =   7520
            TabIndex        =   194
            Top             =   330
            Width           =   1000
         End
         Begin VB.TextBox txtAlkalinityMax 
            Height          =   315
            Left            =   9590
            TabIndex        =   199
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtAlkalinity 
            Height          =   315
            Left            =   7520
            TabIndex        =   197
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtLimeMax 
            Height          =   315
            Left            =   9590
            TabIndex        =   202
            Top             =   1005
            Width           =   1000
         End
         Begin VB.TextBox txtLime 
            Height          =   315
            Left            =   7520
            TabIndex        =   200
            Top             =   1005
            Width           =   1000
         End
         Begin VB.TextBox txtNaClMax 
            Height          =   315
            Left            =   9590
            TabIndex        =   205
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtNaCl 
            Height          =   315
            Left            =   7520
            TabIndex        =   203
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtWaterRatio 
            Height          =   315
            Left            =   2595
            TabIndex        =   186
            Top             =   1005
            Width           =   500
         End
         Begin VB.TextBox txtWaterRatioMin 
            Height          =   315
            Left            =   3630
            TabIndex        =   188
            Top             =   1005
            Width           =   500
         End
         Begin VB.TextBox txtWaterRatioMax 
            Height          =   315
            Left            =   4660
            TabIndex        =   190
            Top             =   1005
            Width           =   500
         End
         Begin VB.Label lblCaCl2 
            Alignment       =   1  'Right Justify
            Caption         =   "CaCl2 (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   231
            Top             =   1380
            Width           =   1775
         End
         Begin VB.Label lblEsterWaterRatio 
            Alignment       =   1  'Right Justify
            Caption         =   "Ester Water Ratio"
            Height          =   255
            Left            =   240
            TabIndex        =   230
            Top             =   1050
            Width           =   1775
         End
         Begin VB.Label lblWaterPhaseSal 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Phase Sal (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   229
            Top             =   720
            Width           =   1775
         End
         Begin VB.Label lblElectricalStability 
            Alignment       =   1  'Right Justify
            Caption         =   "Electrical Stability (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   228
            Top             =   390
            Width           =   1775
         End
         Begin VB.Label lblHotMudWeight 
            Alignment       =   1  'Right Justify
            Caption         =   "Hot Mud Weight (x)"
            Height          =   255
            Left            =   5690
            TabIndex        =   227
            Top             =   390
            Width           =   1770
         End
         Begin VB.Label lblNaCl 
            Alignment       =   1  'Right Justify
            Caption         =   "NaCl (x)"
            Height          =   255
            Left            =   5690
            TabIndex        =   226
            Top             =   1380
            Width           =   1775
         End
         Begin VB.Label lblLime 
            Alignment       =   1  'Right Justify
            Caption         =   "Lime (x)"
            Height          =   255
            Left            =   5690
            TabIndex        =   225
            Top             =   1050
            Width           =   1775
         End
         Begin VB.Label lblAlkalinity 
            Alignment       =   1  'Right Justify
            Caption         =   "Alkalinity (x)"
            Height          =   255
            Left            =   5690
            TabIndex        =   224
            Top             =   720
            Width           =   1775
         End
      End
      Begin VB.PictureBox picMudWater 
         Height          =   2535
         Left            =   -74925
         ScaleHeight     =   2475
         ScaleWidth      =   10725
         TabIndex        =   232
         TabStop         =   0   'False
         Top             =   3405
         Width           =   10785
         Begin VB.TextBox txtWater_pc 
            Height          =   315
            Left            =   2070
            TabIndex        =   167
            Top             =   1680
            Width           =   1000
         End
         Begin VB.TextBox txtOil_pc 
            Height          =   315
            Left            =   2060
            TabIndex        =   164
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtPH 
            Height          =   315
            Left            =   2060
            TabIndex        =   155
            Top             =   315
            Width           =   1000
         End
         Begin VB.TextBox txtRmf_Temp 
            Height          =   315
            Left            =   8550
            TabIndex        =   174
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtRmf 
            Height          =   315
            Left            =   7520
            TabIndex        =   173
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtChlorides 
            Height          =   315
            Left            =   2060
            TabIndex        =   158
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtKCL_pc 
            Height          =   315
            Left            =   2060
            TabIndex        =   161
            Top             =   975
            Width           =   1000
         End
         Begin VB.TextBox txtRm 
            Height          =   315
            Left            =   7520
            TabIndex        =   175
            Top             =   975
            Width           =   1000
         End
         Begin VB.TextBox txtRm_Temp 
            Height          =   315
            Left            =   8550
            TabIndex        =   176
            Top             =   975
            Width           =   1000
         End
         Begin VB.TextBox txtRmc_Temp 
            Height          =   315
            Left            =   8550
            TabIndex        =   178
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtRmc 
            Height          =   315
            Left            =   7520
            TabIndex        =   177
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtPHMax 
            Height          =   315
            Left            =   4145
            TabIndex        =   157
            Top             =   315
            Width           =   1000
         End
         Begin VB.TextBox txtPHMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   159
            Top             =   315
            Width           =   1000
         End
         Begin VB.TextBox txtChloridesMax 
            Height          =   315
            Left            =   4145
            TabIndex        =   160
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtChloridesMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   156
            Top             =   660
            Width           =   1000
         End
         Begin VB.TextBox txtKCL_pcMax 
            Height          =   315
            Left            =   4145
            TabIndex        =   163
            Top             =   990
            Width           =   1000
         End
         Begin VB.TextBox txtKCL_pcMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   162
            Top             =   990
            Width           =   1000
         End
         Begin VB.TextBox txtOil_pcMax 
            Height          =   315
            Left            =   4145
            TabIndex        =   166
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtOil_pcMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   165
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtWater_pcMax 
            Height          =   315
            Left            =   4145
            TabIndex        =   169
            Top             =   1680
            Width           =   1000
         End
         Begin VB.TextBox txtWater_pcMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   168
            Top             =   1680
            Width           =   1000
         End
         Begin VB.TextBox txtCaCl2Water 
            Height          =   315
            Left            =   2060
            TabIndex        =   170
            Top             =   2015
            Width           =   1000
         End
         Begin VB.TextBox txtCaCl2WaterMax 
            Height          =   315
            Left            =   4145
            TabIndex        =   172
            Top             =   2015
            Width           =   1000
         End
         Begin VB.TextBox txtCaCl2WaterMin 
            Height          =   315
            Left            =   3120
            TabIndex        =   171
            Top             =   2015
            Width           =   1000
         End
         Begin VB.Label lblWater_pc 
            Alignment       =   1  'Right Justify
            Caption         =   "Water (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   242
            Top             =   1710
            Width           =   1775
         End
         Begin VB.Label lblOil_pc 
            Alignment       =   1  'Right Justify
            Caption         =   "Oil (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   241
            Top             =   1380
            Width           =   1775
         End
         Begin VB.Label lblPH 
            Alignment       =   1  'Right Justify
            Caption         =   "pH"
            Height          =   255
            Left            =   240
            TabIndex        =   240
            Top             =   375
            Width           =   1770
         End
         Begin VB.Label lblChlorides 
            Alignment       =   1  'Right Justify
            Caption         =   "Chlorides (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   238
            Top             =   705
            Width           =   1775
         End
         Begin VB.Label lblKCL_pc 
            Alignment       =   1  'Right Justify
            Caption         =   "KCL (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   237
            Top             =   1050
            Width           =   1775
         End
         Begin VB.Label lblRm 
            Alignment       =   1  'Right Justify
            Caption         =   "Rm (x)"
            Height          =   255
            Left            =   6050
            TabIndex        =   236
            Top             =   1050
            Width           =   1395
         End
         Begin VB.Label lblRmc 
            Alignment       =   1  'Right Justify
            Caption         =   "Rmc (x)"
            Height          =   255
            Left            =   6050
            TabIndex        =   235
            Top             =   1380
            Width           =   1395
         End
         Begin VB.Label lblCaCl2Water 
            Alignment       =   1  'Right Justify
            Caption         =   "CaCl2 (x)"
            Height          =   255
            Left            =   240
            TabIndex        =   234
            Top             =   2085
            Width           =   1775
         End
         Begin VB.Label lblRm_Temp 
            Alignment       =   2  'Center
            Caption         =   "Temp (x)"
            Height          =   225
            Left            =   8550
            TabIndex        =   233
            Top             =   375
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label lblRmf 
            Alignment       =   1  'Right Justify
            Caption         =   "Rmf (x)"
            Height          =   255
            Left            =   6050
            TabIndex        =   239
            Top             =   720
            Width           =   1395
         End
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Witnesses"
         Height          =   255
         Index           =   7
         Left            =   4830
         TabIndex        =   263
         Top             =   2400
         Width           =   915
      End
      Begin VB.Label lblTotDownTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Down Time (x)"
         Height          =   255
         Left            =   -70680
         TabIndex        =   261
         Top             =   1980
         Width           =   2100
      End
      Begin VB.Label lblTotLostTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Lost Time (x)"
         Height          =   255
         Left            =   -70680
         TabIndex        =   259
         Top             =   2750
         Width           =   2100
      End
      Begin VB.Label lblTotPumpTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Pump Time (x)"
         Height          =   255
         Left            =   -70680
         TabIndex        =   257
         Top             =   1590
         Width           =   2100
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date Time Out"
         Height          =   255
         Index           =   4
         Left            =   -70680
         TabIndex        =   255
         Top             =   1200
         Width           =   2100
      End
      Begin VB.Label lblTotInvisibleLostTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Invisible Lost Time (x)"
         Height          =   255
         Left            =   -70680
         TabIndex        =   253
         Top             =   2370
         Width           =   2100
      End
      Begin VB.Label lblTotTrippingTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Tripping Time (x)"
         Height          =   255
         Left            =   -74940
         TabIndex        =   251
         Top             =   2370
         Width           =   1815
      End
      Begin VB.Label lblTotWipingTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Wiping Time (x)"
         Height          =   255
         Left            =   -74850
         TabIndex        =   249
         Top             =   1980
         Width           =   1725
      End
      Begin VB.Label lblTotDrillingTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Drilling Time (x)"
         Height          =   255
         Left            =   -74820
         TabIndex        =   247
         Top             =   1590
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date Time In"
         Height          =   255
         Index           =   2
         Left            =   -74100
         TabIndex        =   245
         Top             =   1200
         Width           =   945
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000010&
         Index           =   0
         X1              =   -74865
         X2              =   -67185
         Y1              =   3315
         Y2              =   3315
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000014&
         Index           =   1
         X1              =   -74865
         X2              =   -67185
         Y1              =   3285
         Y2              =   3285
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Type"
         Height          =   255
         Left            =   -74805
         TabIndex        =   222
         Top             =   2870
         Width           =   855
      End
      Begin VB.Label lblFL_HPHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Fluid Loss HPHT (x)"
         Height          =   255
         Left            =   -69570
         TabIndex        =   221
         Top             =   1925
         Width           =   2145
      End
      Begin VB.Label lblFL_API 
         Alignment       =   1  'Right Justify
         Caption         =   "Fluid Loss API (x)"
         Height          =   255
         Left            =   -69570
         TabIndex        =   220
         Top             =   1595
         Width           =   2145
      End
      Begin VB.Label lblLCM 
         Alignment       =   1  'Right Justify
         Caption         =   "LCM (x)"
         Height          =   255
         Left            =   -74850
         TabIndex        =   219
         Top             =   2255
         Width           =   1995
      End
      Begin VB.Label lblMudWeight 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Weight (x)"
         Height          =   255
         Left            =   -74850
         TabIndex        =   218
         Top             =   1265
         Width           =   1995
      End
      Begin VB.Label lblCorr_Solids_pc 
         Alignment       =   1  'Right Justify
         Caption         =   "Corrected Solids (x)"
         Height          =   255
         Left            =   -69270
         TabIndex        =   217
         Top             =   2255
         Width           =   1845
      End
      Begin VB.Label lblFViscosity 
         Alignment       =   1  'Right Justify
         Caption         =   "Funnel Viscosity (x)"
         Height          =   255
         Left            =   -74850
         TabIndex        =   216
         Top             =   1595
         Width           =   1995
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Name"
         Height          =   255
         Left            =   -73995
         TabIndex        =   215
         Top             =   630
         Width           =   945
      End
      Begin VB.Label lblPViscosity 
         Alignment       =   1  'Right Justify
         Caption         =   "Plastic Viscosity (x)"
         Height          =   255
         Left            =   -74850
         TabIndex        =   214
         Top             =   1940
         Width           =   1995
      End
      Begin VB.Label lblYieldPoint 
         Alignment       =   1  'Right Justify
         Caption         =   "Yield Point (x)"
         Height          =   255
         Left            =   -69570
         TabIndex        =   213
         Top             =   1265
         Width           =   2145
      End
      Begin VB.Label lblHGS_pc 
         Alignment       =   1  'Right Justify
         Caption         =   "High Gravity Solids (x)"
         Height          =   255
         Left            =   -69285
         TabIndex        =   212
         Top             =   2550
         Width           =   1815
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   "Minimum"
         Height          =   255
         Left            =   -66330
         TabIndex        =   211
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Caption         =   "Maximum"
         Height          =   255
         Left            =   -65310
         TabIndex        =   210
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         Caption         =   "Average"
         Height          =   255
         Left            =   -67395
         TabIndex        =   209
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         Caption         =   "Minimum"
         Height          =   255
         Left            =   -71745
         TabIndex        =   208
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label20 
         Alignment       =   2  'Center
         Caption         =   "Maximum"
         Height          =   255
         Left            =   -70695
         TabIndex        =   207
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         Caption         =   "Average"
         Height          =   255
         Left            =   -72810
         TabIndex        =   206
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool String"
         Height          =   255
         Index           =   5
         Left            =   4830
         TabIndex        =   107
         Top             =   2010
         Width           =   915
      End
      Begin VB.Label lblLWDCsgShoe 
         Alignment       =   1  'Right Justify
         Caption         =   "Casing Shoe (x)"
         Height          =   255
         Left            =   5610
         TabIndex        =   106
         Top             =   1200
         Width           =   1665
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         Caption         =   "Problems"
         Height          =   285
         Left            =   -74820
         TabIndex        =   105
         Top             =   2310
         Width           =   795
      End
      Begin VB.Label lblAzEnd 
         Alignment       =   1  'Right Justify
         Caption         =   "Azimuth Max (x)"
         Height          =   255
         Left            =   -71070
         TabIndex        =   60
         Top             =   1500
         Width           =   1695
      End
      Begin VB.Label lblAzStart 
         Alignment       =   1  'Right Justify
         Caption         =   "Azimuth Min (x)"
         Height          =   255
         Left            =   -71040
         TabIndex        =   59
         Top             =   1110
         Width           =   1665
      End
      Begin VB.Label lblInclEnd 
         Alignment       =   1  'Right Justify
         Caption         =   "Inclination Max (x)"
         Height          =   255
         Left            =   -74160
         TabIndex        =   58
         Top             =   1500
         Width           =   1815
      End
      Begin VB.Label lblInclStart 
         Alignment       =   1  'Right Justify
         Caption         =   "Inclination Min (x)"
         Height          =   255
         Left            =   -74160
         TabIndex        =   49
         Top             =   1110
         Width           =   1815
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Telemetry Type"
         Height          =   255
         Left            =   -74970
         TabIndex        =   104
         Top             =   900
         Width           =   1245
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Pulser Power"
         Height          =   255
         Left            =   -71850
         TabIndex        =   103
         Top             =   900
         Width           =   1065
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Power"
         Height          =   255
         Left            =   -68050
         TabIndex        =   102
         Top             =   900
         Width           =   885
      End
      Begin VB.Label lblPulserFreq 
         Alignment       =   1  'Right Justify
         Caption         =   "Pulser Frequency (x)"
         Height          =   255
         Left            =   -71880
         TabIndex        =   101
         Top             =   1290
         Width           =   1665
      End
      Begin VB.Label lblTelemetryRate 
         Alignment       =   1  'Right Justify
         Caption         =   "Telemetry Rate (bits/s)"
         Height          =   255
         Left            =   -74970
         TabIndex        =   100
         Top             =   1290
         Width           =   1785
      End
      Begin VB.Label lblPulserAh_In 
         Alignment       =   1  'Right Justify
         Caption         =   "Pulser Power In (x)"
         Height          =   255
         Left            =   -71910
         TabIndex        =   99
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label lblPulserAh_Out 
         Alignment       =   1  'Right Justify
         Caption         =   "Pulser Power Out (x)"
         Height          =   255
         Left            =   -71880
         TabIndex        =   98
         Top             =   2070
         Width           =   1665
      End
      Begin VB.Label lblToolBatteryType 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Battery Type"
         Height          =   255
         Left            =   -68080
         TabIndex        =   97
         Top             =   1290
         Width           =   1485
      End
      Begin VB.Label lblToolBatteryAh_In 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Power In (x)"
         Height          =   255
         Left            =   -68080
         TabIndex        =   96
         Top             =   1680
         Width           =   1485
      End
      Begin VB.Label lblToolBatteryAh_Out 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Power Out (x)"
         Height          =   255
         Left            =   -68140
         TabIndex        =   95
         Top             =   2070
         Width           =   1545
      End
      Begin VB.Label lblStartTimeDelay 
         Alignment       =   1  'Right Justify
         Caption         =   "Start Time Delay (x)"
         Height          =   255
         Left            =   -68290
         TabIndex        =   94
         Top             =   2460
         Width           =   1695
      End
      Begin VB.Label lblPressureDrop 
         Alignment       =   1  'Right Justify
         Caption         =   "Pressure Drop (x)"
         Height          =   255
         Left            =   -74910
         TabIndex        =   93
         Top             =   2070
         Width           =   1725
      End
      Begin VB.Label lblMaxExpectedROP 
         Alignment       =   1  'Right Justify
         Caption         =   "Max. Exp. ROP (x)"
         Height          =   255
         Left            =   -74940
         TabIndex        =   92
         Top             =   2460
         Width           =   1755
      End
      Begin VB.Label lblChokeSize 
         Alignment       =   1  'Right Justify
         Caption         =   "Choke Size (x)"
         Height          =   255
         Left            =   -74640
         TabIndex        =   91
         Top             =   1680
         Width           =   1455
      End
      Begin VB.Label lblToolMemoryIn 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Memory In (Mb)"
         Height          =   255
         Left            =   -68230
         TabIndex        =   90
         Top             =   2850
         Width           =   1635
      End
      Begin VB.Label lblExpectedFlowRate 
         Alignment       =   1  'Right Justify
         Caption         =   "Exp. Flow Rate (x)"
         Height          =   225
         Left            =   -74940
         TabIndex        =   89
         Top             =   3240
         Width           =   2025
      End
      Begin VB.Label lblMinFlowRate 
         Alignment       =   1  'Right Justify
         Caption         =   "Min. Flow Rate (x)"
         Height          =   255
         Left            =   -74940
         TabIndex        =   88
         Top             =   2850
         Width           =   2025
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Date"
         Height          =   255
         Index           =   0
         Left            =   30
         TabIndex        =   87
         Top             =   1620
         Width           =   945
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Run #"
         Height          =   285
         Left            =   3180
         TabIndex        =   86
         Top             =   840
         Width           =   795
      End
      Begin VB.Label lblMaxCircBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Max Circ BHT (x)"
         Height          =   255
         Left            =   5520
         TabIndex        =   85
         Top             =   840
         Width           =   1755
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Co."
         Height          =   255
         Index           =   1
         Left            =   90
         TabIndex        =   84
         Top             =   2010
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Engineers"
         Height          =   255
         Index           =   3
         Left            =   210
         TabIndex        =   83
         Top             =   2400
         Width           =   765
      End
      Begin VB.Label lblLWDpipTag 
         Alignment       =   1  'Right Justify
         Caption         =   "Pip Tag (x)"
         Height          =   255
         Left            =   3030
         TabIndex        =   82
         Top             =   1230
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   285
         Left            =   210
         TabIndex        =   81
         Top             =   2730
         Width           =   795
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Co. Run #"
         Height          =   465
         Left            =   120
         TabIndex        =   80
         Top             =   1140
         Width           =   885
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Run #"
         Height          =   255
         Left            =   240
         TabIndex        =   79
         Top             =   780
         Width           =   765
      End
   End
   Begin VB.Frame fraTool 
      Caption         =   "Run #x Tool y Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3285
      Left            =   2850
      TabIndex        =   61
      Top             =   60
      Width           =   10965
      Begin VB.TextBox txtModelNo 
         Height          =   315
         Left            =   6210
         TabIndex        =   67
         Top             =   1050
         Width           =   2295
      End
      Begin VB.TextBox txtSerialNo 
         Height          =   315
         Left            =   6210
         TabIndex        =   66
         Top             =   570
         Width           =   2295
      End
      Begin VB.TextBox txtDataDensity 
         Height          =   315
         Left            =   1680
         TabIndex        =   65
         Top             =   1950
         Width           =   1485
      End
      Begin VB.TextBox txtDataRate 
         Height          =   315
         Left            =   1680
         TabIndex        =   64
         Top             =   1500
         Width           =   1485
      End
      Begin VB.TextBox txtDistToBit 
         Height          =   315
         Left            =   1680
         TabIndex        =   63
         Top             =   1050
         Width           =   1485
      End
      Begin VB.CommandButton cmdSaveTool 
         Caption         =   "&Save"
         Enabled         =   0   'False
         Height          =   375
         Left            =   9570
         TabIndex        =   68
         Top             =   2790
         Width           =   1215
      End
      Begin VB.TextBox txtToolID 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   62
         Top             =   600
         Width           =   3405
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Model No."
         Height          =   255
         Left            =   4890
         TabIndex        =   76
         Top             =   1080
         Width           =   1245
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Serial No."
         Height          =   255
         Left            =   4890
         TabIndex        =   75
         Top             =   630
         Width           =   1245
      End
      Begin VB.Label lblDataDensity 
         Alignment       =   1  'Right Justify
         Caption         =   "Data Density (x)"
         Height          =   255
         Left            =   360
         TabIndex        =   74
         Top             =   2010
         Width           =   1245
      End
      Begin VB.Label lblDataRate 
         Alignment       =   1  'Right Justify
         Caption         =   "Data Rate (x)"
         Height          =   255
         Left            =   360
         TabIndex        =   73
         Top             =   1560
         Width           =   1245
      End
      Begin VB.Label lblDistToBit 
         Alignment       =   1  'Right Justify
         Caption         =   "Dist. to Bit (x)"
         Height          =   255
         Left            =   360
         TabIndex        =   72
         Top             =   1110
         Width           =   1245
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Description"
         Height          =   255
         Left            =   450
         TabIndex        =   71
         Top             =   660
         Width           =   1155
      End
   End
   Begin VB.Frame fraGrid 
      Caption         =   "LWD Detailed Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3690
      Left            =   2865
      TabIndex        =   108
      Top             =   6135
      Width           =   10965
      Begin TrueOleDBGrid80.TDBDropDown ddDataSubClass 
         Height          =   2415
         Left            =   1845
         TabIndex        =   121
         TabStop         =   0   'False
         Top             =   1185
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   4260
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Column0"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
         Splits.Count    =   1
         AllowRowSizing  =   0   'False
         Appearance      =   0
         BorderStyle     =   1
         ColumnHeaders   =   0   'False
         DataMode        =   0
         DefColWidth     =   0
         Enabled         =   -1  'True
         HeadLines       =   1
         RowDividerStyle =   0
         LayoutName      =   ""
         LayoutFileName  =   ""
         LayoutURL       =   ""
         EmptyRows       =   0   'False
         ListField       =   ""
         DataField       =   ""
         IntegralHeight  =   0   'False
         FetchRowStyle   =   0   'False
         AlternatingRowStyle=   0   'False
         DataMember      =   ""
         ColumnFooters   =   0   'False
         FootLines       =   1
         DeadAreaBackColor=   -2147483643
         ValueTranslate  =   0   'False
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=40,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=37,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=38,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=39,.parent=15"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0"
         _StyleDefs(40)  =   "Named:id=30:Heading"
         _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=30,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=31:Footing"
         _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=32:Selected"
         _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=33:Caption"
         _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(49)  =   "Named:id=34:HighlightRow"
         _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(51)  =   "Named:id=35:EvenRow"
         _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=36:OddRow"
         _StyleDefs(54)  =   ":id=36,.parent=29"
         _StyleDefs(55)  =   "Named:id=43:RecordSelector"
         _StyleDefs(56)  =   ":id=43,.parent=30"
         _StyleDefs(57)  =   "Named:id=46:FilterBar"
         _StyleDefs(58)  =   ":id=46,.parent=29"
      End
      Begin VB.CheckBox chkApplyToToolString 
         Caption         =   "Apply to Tool String"
         Height          =   195
         Left            =   330
         TabIndex        =   109
         Top             =   420
         Width           =   1905
      End
      Begin VB.Frame fraLogMode 
         Caption         =   "Logging Mode"
         Height          =   585
         Left            =   4230
         TabIndex        =   111
         Top             =   150
         Width           =   3105
         Begin VB.OptionButton optLogMode 
            Caption         =   "Both"
            Height          =   255
            Index           =   2
            Left            =   2280
            TabIndex        =   114
            Top             =   270
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton optLogMode 
            Caption         =   "Drilling"
            Height          =   225
            Index           =   0
            Left            =   90
            TabIndex        =   112
            Top             =   270
            Width           =   1005
         End
         Begin VB.OptionButton optLogMode 
            Caption         =   "Wiping"
            Height          =   255
            Index           =   1
            Left            =   1110
            TabIndex        =   113
            Top             =   270
            Width           =   1095
         End
      End
      Begin VB.Frame fraLogType 
         Caption         =   "Logging Type"
         Height          =   585
         Left            =   7500
         TabIndex        =   115
         Top             =   150
         Width           =   3375
         Begin VB.OptionButton optLogType 
            Caption         =   "Both"
            Height          =   255
            Index           =   2
            Left            =   2550
            TabIndex        =   118
            Top             =   270
            Value           =   -1  'True
            Width           =   765
         End
         Begin VB.OptionButton optLogType 
            Caption         =   "Real Time"
            Height          =   225
            Index           =   0
            Left            =   60
            TabIndex        =   116
            Top             =   270
            Width           =   1275
         End
         Begin VB.OptionButton optLogType 
            Caption         =   "Recorded"
            Height          =   255
            Index           =   1
            Left            =   1320
            TabIndex        =   117
            Top             =   270
            Width           =   1215
         End
      End
      Begin MSComCtl2.DTPicker dtpDateTime 
         Height          =   285
         Left            =   1830
         TabIndex        =   77
         TabStop         =   0   'False
         Top             =   3240
         Visible         =   0   'False
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         DateIsNull      =   -1  'True
         Format          =   16056323
         CurrentDate     =   37505
      End
      Begin TrueOleDBGrid80.TDBDropDown ddData 
         Height          =   2415
         Left            =   165
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   1155
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   4260
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Column0"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
         Splits.Count    =   1
         AllowRowSizing  =   0   'False
         Appearance      =   0
         BorderStyle     =   1
         ColumnHeaders   =   0   'False
         DataMode        =   0
         DefColWidth     =   0
         Enabled         =   -1  'True
         HeadLines       =   1
         RowDividerStyle =   0
         LayoutName      =   ""
         LayoutFileName  =   ""
         LayoutURL       =   ""
         EmptyRows       =   0   'False
         ListField       =   ""
         DataField       =   ""
         IntegralHeight  =   0   'False
         FetchRowStyle   =   0   'False
         AlternatingRowStyle=   0   'False
         DataMember      =   ""
         ColumnFooters   =   0   'False
         FootLines       =   1
         DeadAreaBackColor=   -2147483643
         ValueTranslate  =   0   'False
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=40,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=37,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=38,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=39,.parent=15"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0"
         _StyleDefs(40)  =   "Named:id=30:Heading"
         _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=30,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=31:Footing"
         _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=32:Selected"
         _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=33:Caption"
         _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(49)  =   "Named:id=34:HighlightRow"
         _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(51)  =   "Named:id=35:EvenRow"
         _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=36:OddRow"
         _StyleDefs(54)  =   ":id=36,.parent=29"
         _StyleDefs(55)  =   "Named:id=43:RecordSelector"
         _StyleDefs(56)  =   ":id=43,.parent=30"
         _StyleDefs(57)  =   "Named:id=46:FilterBar"
         _StyleDefs(58)  =   ":id=46,.parent=29"
      End
      Begin TrueOleDBGrid80.TDBGrid dbgData 
         Height          =   2745
         Left            =   150
         TabIndex        =   70
         Top             =   615
         Width           =   10785
         _ExtentX        =   19024
         _ExtentY        =   4842
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   953
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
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
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         TabAction       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=38,.parent=2,.namedParent=40"
         _StyleDefs(17)  =   "FilterBarStyle:id=41,.parent=1,.namedParent=43"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=39,.parent=38"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=42,.parent=41"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Named:id=29:Normal"
         _StyleDefs(35)  =   ":id=29,.parent=0"
         _StyleDefs(36)  =   "Named:id=30:Heading"
         _StyleDefs(37)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(38)  =   ":id=30,.wraptext=-1"
         _StyleDefs(39)  =   "Named:id=31:Footing"
         _StyleDefs(40)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(41)  =   "Named:id=32:Selected"
         _StyleDefs(42)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(43)  =   "Named:id=33:Caption"
         _StyleDefs(44)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(45)  =   "Named:id=34:HighlightRow"
         _StyleDefs(46)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(47)  =   "Named:id=35:EvenRow"
         _StyleDefs(48)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(49)  =   "Named:id=36:OddRow"
         _StyleDefs(50)  =   ":id=36,.parent=29"
         _StyleDefs(51)  =   "Named:id=37:Lesson"
         _StyleDefs(52)  =   ":id=37,.parent=36,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(53)  =   "Named:id=40:RecordSelector"
         _StyleDefs(54)  =   ":id=40,.parent=30"
         _StyleDefs(55)  =   "Named:id=43:FilterBar"
         _StyleDefs(56)  =   ":id=43,.parent=29"
         _StyleDefs(57)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(58)  =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(59)  =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(60)  =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(61)  =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(62)  =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(63)  =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(64)  =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(65)  =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(66)  =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(67)  =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(68)  =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(69)  =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(70)  =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(71)  =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
      End
   End
   Begin VB.Frame fraOverview 
      Caption         =   "LWD Overview"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9780
      Left            =   2865
      TabIndex        =   69
      Top             =   60
      Width           =   10965
      Begin TrueOleDBGrid80.TDBGrid dbgOverview 
         Height          =   9210
         Left            =   135
         TabIndex        =   110
         Top             =   450
         Width           =   10725
         _ExtentX        =   18918
         _ExtentY        =   16245
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Splits(0)._UserFlags=   0
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   953
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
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
         DeadAreaBackColor=   14215660
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=38,.parent=2,.namedParent=40"
         _StyleDefs(17)  =   "FilterBarStyle:id=41,.parent=1,.namedParent=43"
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
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=39,.parent=38"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=42,.parent=41"
         _StyleDefs(30)  =   "Named:id=29:Normal"
         _StyleDefs(31)  =   ":id=29,.parent=0"
         _StyleDefs(32)  =   "Named:id=30:Heading"
         _StyleDefs(33)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(34)  =   ":id=30,.wraptext=-1"
         _StyleDefs(35)  =   "Named:id=31:Footing"
         _StyleDefs(36)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(37)  =   "Named:id=32:Selected"
         _StyleDefs(38)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(39)  =   "Named:id=33:Caption"
         _StyleDefs(40)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(41)  =   "Named:id=34:HighlightRow"
         _StyleDefs(42)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(43)  =   "Named:id=35:EvenRow"
         _StyleDefs(44)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(45)  =   "Named:id=36:OddRow"
         _StyleDefs(46)  =   ":id=36,.parent=29"
         _StyleDefs(47)  =   "Named:id=37:Lesson"
         _StyleDefs(48)  =   ":id=37,.parent=36,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(49)  =   "Named:id=40:RecordSelector"
         _StyleDefs(50)  =   ":id=40,.parent=30"
         _StyleDefs(51)  =   "Named:id=43:FilterBar"
         _StyleDefs(52)  =   ":id=43,.parent=29"
         _StyleDefs(53)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(54)  =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(55)  =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(56)  =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(57)  =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(58)  =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(59)  =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(60)  =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(61)  =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(62)  =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(63)  =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(64)  =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(65)  =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(66)  =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(67)  =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
      End
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Pulser Power Type"
      Height          =   255
      Left            =   0
      TabIndex        =   78
      Top             =   150
      Width           =   1485
   End
End
Attribute VB_Name = "frmLWD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 18
Option Explicit

#If False Then
   Dim index
   Dim XCont
#End If

'20151012 - Erwin
'Insert End Interval

'20151012 - Erwin
'Add button Esc at grid

'20151013 - Erwin , add MaxROP

'20151014 - Erwin
'Modify , set readonly

'20151014 - Erwin
'Modify SQL Operations

'20151014 - Erwin
'Procedure Count Time for Drill, Trip, Wipe, Down, Lost, Pump

'20151019 - Erwin
'Add column button Delete , show image

'Add YFC 20251009 variable for Export to Excel Grid
Private mCaptionForExport As String
Private dbgGrid As TDBGrid
'Add YFC 20251009 variable for Export to Excel Grid


Dim isFirstLoad As Boolean

Private mvarInitialHeader As String
Private mvarLWDHeaderID As String
Private mvarToolID As String
Private mvarHoleID As String
Private mvarWellID As String

Private mvarMode As Integer
Private mvarCurRunNo As Long
Private mvarCurContext As String
Private mvarCurDataGridContext As String
Private mvarAddNew As Boolean
Private mvarSaving As Boolean

Private mvarLWDCurNode As Node
Private mvarDetailsCurNode As Node
Private mvarBitRunId As String
Private mvarServiceCoID As String

Private bKeepOpen As Boolean
Private dbgDataChanged As Boolean ' has data grid data changed?
Private dbContractorName_DataChanged As Boolean
Private optPulserPowerTypeChanged As Boolean
Private optToolPowerChanged As Boolean
Private optMudTypeChanged As Boolean
Private mvarLoading As Boolean

Private rsddDataClass As ADODB.Recordset
Private rsddDataSubClass As ADODB.Recordset
Private rs_Details As ADODB.Recordset
Private rs As ADODB.Recordset  'Recordset for populating grids only (allows conversion of UOM data)

Private XBitData As XArrayDB
Private XCont As XArrayDB
Private cu As PDSIUOM.UOM

Private TabHeaderId(5) As String 'Set this every time to LWDHEaderId when a tab is loaded

Private MeasTypeArr() As String
Private TelTypeArr() As String

'Always assuming that all columns are in correct order in recordset to populate grid and
'starting at recordset position in mvarFirstGridField. The fields in front are not put in the grid
Private mvarFirstGridField As Integer
Private GridFields As CFields

Private Const C_MODE_VIEW = 0
Private Const C_MODE_EDIT = 1
Private Const C_MODE_UPDATE = 2
Private Const C_MODE_INSERT = 3
Private Const C_MODE_DELETE = 4

Private Const C_ROOT_NODE = "RT_"
Private Const C_NODE_RUN = "RU_"
Private Const C_NODE_TOOLS = "TS_"
Private Const C_NODE_TOOL = "TL_"
Private Const C_NODE_OPERATIONS = "OP_"

'YFC20251009 Add Variable untuk export grid to excel========
Private Const C_EXPORT_ROOT_NODE = "LWD_Overview"
Private Const C_EXPORT_NODE_RUN = "LWD_Tool Information"
Private Const C_EXPORT_NODE_TOOLS = "LWD_Tool Information"
Private Const C_EXPORT_NODE_TOOL = "LWD_Log Data"
Private Const C_EXPORT_NODE_OPERATIONS = "LWD_Operation_Info"
'YFC20251009 Add Variable untuk export grid to excel========

Private Const C_KEY_SEP = "^"
Private Const C_NODE_RUN_NEW = "RU_NEW"
Private Const C_NODE_TOOL_NEW = "TL_NEW"
Private Const C_NODE_TOOLS_NEW = "TS_NEW"
Private Const C_NODE_OPERATIONS_NEW = "OP_NEW"


Private Const C_TAB_HEADER = 0
Private Const C_TAB_TELEMETRY = 1
Private Const C_TAB_HOLE = 2
Private Const C_TAB_MUD = 4
Private Const C_TAB_TIME = 3

Private Const C_IMAGE_ROOT = "Root"
Private Const C_IMAGE_ROOT_SEL = "Root_Selected"
Private Const C_IMAGE_RUN = "Run"
Private Const C_IMAGE_RUN_SEL = "Run_Selected"
Private Const C_IMAGE_TOOL = "Tool"
Private Const C_IMAGE_TOOL_SEL = "Tool_Selected"
Private Const C_IMAGE_OPS = "Ops_new"
Private Const C_IMAGE_OPS_SEL = "Ops_new_Selected"

Private Const C_LOGGING_REALTIME = False
Private Const C_LOGGING_RECORDED = True
Private Const C_MODE_DRILL = False
Private Const C_MODE_WIPE = True

Dim lBackColor As Long

Dim bInTimePicker As Boolean

Dim bNeedRefreshAll As Boolean

Dim rs_class As ADODB.Recordset
Dim blnGeneralFishing As Boolean
Dim strcallingobject As String

'20151013 - Erwin
'Variable utk cek kondisi row , New or Exists
Dim bNewRow As Boolean

'Private Declare Function CreateRectRgn Lib "gdi32" (ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
'Private Declare Function FillRgn Lib "gdi32" (ByVal hDC As Long, ByVal hRgn As Long, ByVal hbrush As Long) As Long

Public Property Let EditMode(vData As Integer)
    mvarMode = vData
End Property

Public Property Let Hole(vData As String)
    mvarHoleID = vData
End Property

Public Property Let Well(vData As String)
    mvarWellID = vData
End Property

Public Property Let InitialHeader(vData As String)
    mvarInitialHeader = vData
End Property

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    
    Dim index As Long
    Dim savebm As Variant
    Dim X As Variant
    Dim fld As ADODB.Field
    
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
        savebm = rs_Details.Bookmark
        On Error GoTo err_handler
        
        rs_Details.AbsolutePosition = index
        rs.AbsolutePosition = index
        
        'If a conversion field then use rs to get data
        If GridFields(Col + 1).Properties And C_PROPERTY_UOM Then
            GetUserData = GetFormattedValue(rs.Fields(GridFields(Col + 1).Name))
        Else
            GetUserData = GetFormattedValue(rs_Details.Fields(GridFields(Col + 1).Name))
        End If

        On Error Resume Next
        rs_Details.Bookmark = savebm
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
   If Not (rs_Details.EOF Or rs_Details.BOF Or rs.EOF Or rs.BOF) Then
      If Err.Number <> 3265 Then  'Item cannot be found in the collection corresponding to the requested name or ordinal.
          LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
      End If
      Resume exit_function
   Else
      Resume Next
   End If
End Function

Private Function StoreUserData(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
    ' StoreUserData is called from UnboundWriteData to
    ' write the newly changed information in the grid to
    ' the array.  This function is called once for each
    ' field that needs to be stored.  The grid cell that
    ' this function is called to store is referenced in
    ' the same way as in GetUserData.

    Dim index As Long
    Dim X As Variant
    Dim fNAME As String
    Dim sToolID As String
    
    On Error GoTo err_handler
    
    ' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
        Col >= MaxCol Then
        ' Cell position is invalid, so just return null to indicate failure
        StoreUserData = False
    Else
        'When get new bookmark set mvarAddNew then reset after going into AddNew mode on rs.
        If mvarAddNew Then
            'Go into Addnew mode on recordsets
            rs_Details.AddNew
            rs.AddNew
            
            'set correct fields based on mode of Grid
            Select Case mvarCurDataGridContext
                
                Case C_NODE_TOOLS, C_NODE_RUN, C_NODE_TOOLS_NEW, C_NODE_RUN_NEW 'Tools recordset in Grid
                        'A.Tool_ID, A.Well_ID, A.Hole_ID, A.Telemetry_ID, A.LWDHeader_ID,
                        rs_Details.Fields("Tool_ID").Value = CreateGUID
                        'rs.Fields("Tool_ID").Value = rs_Details.Fields("Well_ID").Value
                        rs.Fields("Tool_ID").Value = rs_Details.Fields("Tool_ID").Value
                        rs_Details.Fields("Well_ID").Value = Current.Well.ID
                        rs.Fields("Well_ID").Value = rs_Details.Fields("Well_ID").Value
                        rs_Details.Fields("Hole_ID").Value = mvarHoleID
                        rs.Fields("Hole_ID").Value = rs_Details.Fields("Hole_ID").Value
                        rs_Details.Fields("LWDHeader_ID").Value = mvarLWDHeaderID
                        rs.Fields("LWDHeader_ID").Value = rs_Details.Fields("LWDHeader_ID").Value
                        rs_Details.Fields("LU_Tool_ID").Value = getLUToolId()
                        rs.Fields("LU_Tool_ID").Value = getLUToolId()
                        
                Case C_NODE_TOOL, C_NODE_TOOL_NEW    'Data Acquisitions in Grid
                       'A.ToolData_ID, A.Well_ID, A.Hole_ID, A.Tool_ID as Tool,
                        rs_Details.Fields("ToolData_ID").Value = CreateGUID
                        rs.Fields("ToolData_ID").Value = rs_Details.Fields("ToolData_ID").Value
                        rs_Details.Fields("Well_ID").Value = Current.Well.ID
                        rs.Fields("Well_ID").Value = rs_Details.Fields("Well_ID").Value
                        rs_Details.Fields("Hole_ID").Value = mvarHoleID
                        rs.Fields("Hole_ID").Value = rs_Details.Fields("Hole_ID").Value
                        rs_Details.Fields("Tool_ID").Value = mvarToolID
                        rs.Fields("Tool_ID").Value = rs_Details.Fields("Tool_ID").Value
                        If optLogMode(0).Value = True Then
                            rs_Details.Fields("LoggingMode").Value = False
                            rs.Fields("LoggingMode").Value = rs_Details.Fields("LoggingMode").Value
                        ElseIf optLogMode(1).Value = True Then
                            rs_Details.Fields("LoggingMode").Value = True
                            rs.Fields("LoggingMode").Value = rs_Details.Fields("LoggingMode").Value
                        End If
                        If optLogType(0).Value = True Then
                            rs_Details.Fields("LoggingType").Value = False
                            rs.Fields("LoggingType").Value = rs_Details.Fields("LoggingType").Value
                        ElseIf optLogType(1).Value = True Then
                            rs_Details.Fields("LoggingType").Value = True
                            rs.Fields("LoggingType").Value = rs_Details.Fields("LoggingType").Value
                        End If
                                                
                Case C_NODE_OPERATIONS, C_NODE_OPERATIONS_NEW 'Operation Elements in Grid
                       'A.Ops_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID,
                        rs_Details.Fields("Ops_ID").Value = CreateGUID
                        rs.Fields("Ops_ID").Value = rs_Details.Fields("Ops_ID").Value
                        rs_Details.Fields("Well_ID").Value = Current.Well.ID
                        rs.Fields("Well_ID").Value = rs_Details.Fields("Well_ID").Value
                        rs_Details.Fields("Hole_ID").Value = mvarHoleID
                        rs.Fields("Hole_ID").Value = rs_Details.Fields("Hole_ID").Value
                        rs_Details.Fields("LWDHeader_ID").Value = mvarLWDHeaderID
                        rs.Fields("LWDHeader_ID").Value = rs_Details.Fields("LWDHeader_ID").Value
                        
                Case Else
                    Debug.Assert False
            End Select
            
            mvarAddNew = False
        End If
        
        rs_Details.AbsolutePosition = index
        rs.AbsolutePosition = index
       
        'If a conversion field then Store changed data in rs as well
        If GridFields(Col + 1).Properties And C_PROPERTY_UOM Then
            
            X = Userval
            If Len(Userval) = 0 Then
                rs_Details.Fields(GridFields(Col + 1).Name).Value = Null
                rs.Fields(GridFields(Col + 1).Name).Value = Null
            Else
                rs_Details.Fields(GridFields(Col + 1).Name).Value = cu.storeY(rs_Details.Fields(GridFields(Col + 1).Name).Properties("BASETABLENAME").Value, CStr(GridFields(Col + 1).Name), X)
                rs.Fields(GridFields(Col + 1).Name).Value = Userval
            End If
        
        Else
            
            rs_Details.Fields(GridFields(Col + 1).Name).Value = IIf(Len(Userval) = 0, Null, Userval)
            rs.Fields(GridFields(Col + 1).Name).Value = IIf(Len(Userval) = 0, Null, Userval)
        End If
    
        StoreUserData = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
   If Not (rs_Details.EOF Or rs_Details.BOF Or rs.EOF Or rs.BOF) Then
      LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
      Resume Next 'exit_function
   Else
      Resume Next
   End If
      
End Function


Private Sub cboMeasType_Click()
    cmdSaveTool.Enabled = True
End Sub


Private Sub cmdDeleteGrid_Click()
  Dim bm_next As Variant
  Dim rpos As Long
    
  On Error GoTo err_handler
  
  dbgData.Delete

'  rpos = IndexFromBookmark(dbgData.GetBookmark(0), 0)
'
'      If (MsgBox("Delete this data?", vbYesNo + vbQuestion, "Delete Confirmation") = vbYes) Then
'         rs_Details.AbsolutePosition = rpos
'         rs_Details.Delete
'         'DataChanged = True
'
'        RWEB_Open
'        Set rs_Details.ActiveConnection = cnRweb
'        rs_Details.UpdateBatch
'        Set rs_Details.ActiveConnection = Nothing
'        RWEB_Close
'        'DataChanged = False
'
'         MaxRow = rs_Details.RecordCount
'         dbgData.ReBind
'         If MaxRow > 0 Then
'         ' move bookmark off the deleted record!
'           If MaxRow < rpos Then
'             dbgData.MoveLast
'             dbgData.Bookmark = MakeBookmark(rs_Details.AbsolutePosition)
'           Else
'             dbgData.ApproxCount = MaxRow
'           End If
'         End If
'      End If
      
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
  Resume exit_sub
    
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

Private Sub btnReports_Click()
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
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunToolId=" & Replace(LCase(SqlReportChar(mvarLWDHeaderID)), "'", "") & """ ""DefaultReport=Default_MWD_FEWD_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=MWDFEWD"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   
'   btnReports.Enabled = False 'Don't allow double-click
'
'   If Len(Trim$(mvarLWDHeaderID)) = 0 Then
'      MsgBox "No LWD Run has been selected for printing.", vbInformation, "LWD Print"
'      GoTo exit_sub
'   End If
'
'   ShowStatus "Loading Well FEWD Report..."
'   Screen.MousePointer = vbHourglass
'
'   frmCRViewer.ReportName = "FEWD.rpt"
'   frmCRViewer.RecordSelectionFormula = "{LWD_HEADER.LWDHeader_ID}=" & SqlReportChar(mvarLWDHeaderID) ' "{63E3F6E4-F83C-41D5-B39E-CC6935D8D897}")
'   Load frmCRViewer
'   frmCRViewer.Caption = "Crystal Reports - FEWD"
'   ShowStatus "Ready"
'   frmCRViewer.Show vbModal

exit_sub:
   On Error Resume Next
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   'Unload frmCRViewer
   
   'ReleaseObject frmCRViewer
   btnReports.Enabled = True
   Exit Sub
End Sub


Private Sub cboTelType_Click()
    cmdSaveTelemetry.Enabled = True
End Sub


Private Sub cmdAdd_Click()

    If Not SaveChangedData Then Exit Sub
    
    On Error GoTo err_handler

    Select Case mvarCurContext
        Case C_ROOT_NODE, C_NODE_RUN  'Add new Run
            
            mvarLWDHeaderID = ""  'make save run think that there is no run currently selected
            SaveHeaderInfo
            SetupTreeView True 'Reloads tree and points to new run
           
           'Save Default records for new run (new runs' LWDHEaderID is loaded after setting up tree)
            SaveTelemetryInfo mvarLWDHeaderID
            SaveHoleInfo mvarLWDHeaderID
            SaveMudInfo mvarLWDHeaderID
            SaveTimeInfo mvarLWDHeaderID
            
        Case C_NODE_TOOLS, C_NODE_TOOL, C_NODE_OPERATIONS
            dbgData.SetFocus
            If dbgData.ApproxCount < dbgData.VisibleRows Then
               dbgData.row = dbgData.ApproxCount
            Else
               'dbgData.row = dbgData.VisibleRows  ' dbgData.ApproxCount
               dbgData.MoveLast
               dbgData.row = dbgData.row + 1
            End If
            
            If mvarCurContext = C_NODE_OPERATIONS Then
               dbgData.Col = 0
            End If
            dbgData.EditActive = True
    End Select
    
    bNeedRefreshAll = True
    
exit_sub:
    Exit Sub
    
err_handler:
    If Err.Number = 6160 Then
        Resume exit_sub
    Else
        LogError Err.Number, Err.Description, Me.Name & ".cmdAdd_Click"
        Resume exit_sub
    End If

End Sub


Private Sub cmdClose_Click()
    On Error GoTo err_handler
    
    If SaveChangedData Then Unload Me

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click"
    Resume exit_sub

End Sub


Private Sub cmdDelete_Click()
    If Not SaveChangedData Then Exit Sub
 
    Select Case mvarCurContext
        Case C_NODE_TOOL
            If MsgBox("Deleting the current Tool will remove all associated acquisition information as well." & vbCrLf & " Are you sure you want to Delete?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            
            If Not DeleteTool(mvarToolID, TypeName(cmdDelete)) Then Exit Sub
            
            UpdateTreeView C_MODE_DELETE, TypeName(cmdDelete)
            
        Case C_NODE_RUN
            If MsgBox("Deleting the current Run will remove all associated Tools and Operations information as well." & vbCrLf & " Are you sure you want to Delete?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            
            'YFC 20260702 == Valid Delete Run LWD
            If Not IsValidDeleteRun(NodeHeaderId(mvarLWDCurNode)) Then
                 MsgBox ("Cannot delete because there is pressure data recorded for this Run.")
                 Exit Sub
            End If
            
            If Not DeleteRun(NodeHeaderId(mvarLWDCurNode)) Then Exit Sub
            
            UpdateTreeView C_MODE_DELETE, TypeName(cmdDelete)
            
    End Select

   bNeedRefreshAll = True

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
'   frm.LinkModule = LWD
   Discussions LWD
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
   OpenDocumentLinks
End Sub


Private Sub cmdEngineer_Click()
Dim sTxt As String
Dim frm As frmPeople
Dim lOldMaxRow As Long
Dim lOldMaxCol As Long

   On Error GoTo err_handler
   
   lOldMaxRow = MaxRow
   lOldMaxCol = MaxCol
    
   sTxt = Trim(txtEngineers.Text)
   
   Set frm = New frmPeople
   
   frm.ShowPeople ptEngineer, sTxt
   
   If frm.bPeopleOK Then
      txtEngineers.Text = frm.sPeople
   End If
    
exit_sub:
   ReleaseObject frm
   
   MaxRow = lOldMaxRow
   MaxCol = lOldMaxCol
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdEngineer_Click"
   Resume exit_sub


End Sub

Private Function ValidateHoleInfo() As Boolean
    ValidateHoleInfo = False
    
    If Not IsValidDouble(txtInclStart.Text) Then
        txtInclStart.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtInclEnd.Text) Then
        txtInclEnd.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtAzStart.Text) Then
        txtAzStart.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtAzEnd.Text) Then
        txtAzEnd.SetFocus
        GoTo exit_function
    End If

    ValidateHoleInfo = True
    
exit_function:
    If Not ValidateHoleInfo Then
        MsgBox "Value must be empty or a valid number.", vbOKOnly, "Input Error"
    End If
    
    Exit Function
End Function

Private Function ValidateTimeInfo() As Boolean
    Dim typeDate As Boolean
    
    ValidateTimeInfo = False
    
    typeDate = True
    If Not (IsDate(dtpDateTimeIn.Value) Or IsNull(dtpDateTimeIn.Value)) Then
        dtpDateTimeIn.SetFocus
        GoTo exit_function
    End If
    If Not (IsDate(dtpDateTimeOut.Value) Or IsNull(dtpDateTimeOut.Value)) Then
        dtpDateTimeOut.SetFocus
        GoTo exit_function
    End If
    
    typeDate = False
    If Not IsValidDouble(txtTotDrillingTime.Text) Then
        txtTotDrillingTime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtTotWipingTime.Text) Then
        txtTotWipingTime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtTotTrippingTime.Text) Then
        txtTotTrippingTime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtTotPumpTime.Text) Then
        txtTotDrillingTime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtTotDownTime.Text) Then
        txtTotDownTime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtTotInvisibleLostTime.Text) Then
        txtTotInvisibleLostTime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtTotLostTime.Text) Then
        txtTotLostTime.SetFocus
        GoTo exit_function
    End If
    
    ValidateTimeInfo = True
    
exit_function:
    If Not ValidateTimeInfo Then
        If typeDate Then
            MsgBox "Value must be empty or a valid date.", vbOKOnly, "Input Error"
        Else
            MsgBox "Value must be empty or a valid number.", vbOKOnly, "Input Error"
        End If
    End If
    
    Exit Function
End Function

Private Function ValidateToolInfo() As Boolean
    ValidateToolInfo = False
    
    If Not IsValidDouble(txtDistToBit.Text) Then
        txtDistToBit.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtDataRate.Text) Then
        txtDataRate.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtDataDensity.Text) Then
        txtDataDensity.SetFocus
        GoTo exit_function
    End If
    
    ValidateToolInfo = True
    
exit_function:
    If Not ValidateToolInfo Then
        MsgBox "value must be empty or a valid number.", vbOKOnly, "Input Error"
    End If
    
    Exit Function
End Function

Private Function ValidateMudInfo() As Boolean
    Dim strEsterWaterRatio As String
    ValidateMudInfo = False
    
    
    If Not IsValidDouble(txtMudWeight.Text) Then
        txtMudWeight.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtMudWeightMin.Text) Then
        txtMudWeightMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtMudWeightMax.Text) Then
        txtMudWeightMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtFViscosity.Text) Then
        txtFViscosity.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtFViscosityMin.Text) Then
        txtFViscosityMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtFViscosityMax.Text) Then
        txtFViscosityMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtChlorides.Text) Then
        txtChlorides.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtChloridesMin.Text) Then
        txtChloridesMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtChloridesMax.Text) Then
        txtChloridesMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtLCM.Text) Then
        txtLCM.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtLCMMin.Text) Then
        txtLCMMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtLCMMax.Text) Then
        txtLCMMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtKCL_pc.Text) Then
        txtKCL_pc.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtKCL_pcMin.Text) Then
        txtKCL_pcMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtKCL_pcMax.Text) Then
        txtKCL_pcMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtCorr_Solids_pc.Text) Then
        txtCorr_Solids_pc.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtCorr_Solids_pcMin.Text) Then
        txtCorr_Solids_pcMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtCorr_Solids_pcMax.Text) Then
        txtCorr_Solids_pcMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtFL_API.Text) Then
        txtFL_API.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtFL_APIMin.Text) Then
        txtFL_APIMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtFL_APIMax.Text) Then
        txtFL_APIMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtFL_HPHT.Text) Then
        txtFL_HPHT.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtFL_HPHTMin.Text) Then
        txtFL_HPHTMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtFL_HPHTMax.Text) Then
        txtFL_HPHTMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtHGS_pc.Text) Then
        txtHGS_pc.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtHGS_pcMin.Text) Then
        txtHGS_pcMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtHGS_pcMax.Text) Then
        txtHGS_pcMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtRm.Text) Then
        txtRm.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtRm_Temp.Text) Then
        txtRm_Temp.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtRmf.Text) Then
        txtRmf.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtRmf_Temp.Text) Then
        txtRmf_Temp.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtRmc.Text) Then
        txtRmc.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtRmc_Temp.Text) Then
        txtRmc_Temp.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtPViscosity.Text) Then
        txtPViscosity.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPViscosityMin.Text) Then
        txtPViscosityMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPViscosityMax.Text) Then
        txtPViscosityMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtYieldPoint.Text) Then
        txtYieldPoint.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtYieldPointMin.Text) Then
        txtYieldPointMax.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtYieldPointMax.Text) Then
        txtYieldPointMin.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtPH.Text) Then
        txtPH.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPHMin.Text) Then
        txtPHMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPHMax.Text) Then
        txtPHMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtOil_pc.Text) Then
        txtOil_pc.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtOil_pcMin.Text) Then
        txtOil_pcMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtOil_pcMax.Text) Then
        txtOil_pcMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtWater_pc.Text) Then
        txtWater_pc.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtWater_pcMin.Text) Then
        txtWater_pcMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtWater_pcMax.Text) Then
        txtWater_pcMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtElectricalStability.Text) Then
        txtElectricalStability.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtElectricalStabilityMin.Text) Then
        txtElectricalStabilityMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtElectricalStabilityMax.Text) Then
        txtElectricalStabilityMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtWaterPhaseSal.Text) Then
        txtWaterPhaseSal.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtWaterPhaseSalMin.Text) Then
        txtWaterPhaseSalMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtWaterPhaseSalMax.Text) Then
        txtWaterPhaseSalMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtEsterWaterRatio.Text) Then
        txtEsterWaterRatio.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtEsterWaterRatioMin.Text) Then
        txtEsterWaterRatioMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtEsterWaterRatioMax.Text) Then
        txtEsterWaterRatioMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtWaterRatio.Text) Then
        txtWaterRatio.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtWaterRatioMin.Text) Then
        txtWaterRatioMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtWaterRatioMax.Text) Then
        txtWaterRatioMax.SetFocus
        GoTo exit_function
    End If
    
'    If txtEsterWaterRatio.Text <> "" And txtWaterRatio.Text <> "" Then
'        If (CDbl(txtEsterWaterRatio.Text) + CDbl(txtWaterRatio.Text) <> 100) Then
'        txtEsterWaterRatio.SetFocus
'            GoTo exit_error_function
'        End If
'    End If
    Dim validasiPercentage As Double
    If txtEsterWaterRatioMin.Text <> "" And txtWaterRatioMin.Text <> "" Then
         validasiPercentage = CDbl(txtEsterWaterRatioMin.Text) + CDbl(txtWaterRatioMin.Text)
         If (validasiPercentage < 100) Then
             txtEsterWaterRatioMin.SetFocus
             GoTo exit_error_function
         End If
         If (validasiPercentage > 100) Then
             txtEsterWaterRatioMin.SetFocus
             GoTo exit_error_function
         End If
    End If
    validasiPercentage = 0
    If txtEsterWaterRatioMax.Text <> "" And txtWaterRatioMax.Text <> "" Then
         validasiPercentage = CDbl(txtEsterWaterRatioMax.Text) + CDbl(txtWaterRatioMax.Text)
         If (validasiPercentage < 100) Then
             txtEsterWaterRatioMax.SetFocus
             GoTo exit_error_function
         End If
         If (validasiPercentage > 100) Then
             txtEsterWaterRatioMax.SetFocus
             GoTo exit_error_function
         End If
      
    End If
    validasiPercentage = 0
    If txtEsterWaterRatio.Text <> "" And txtWaterRatio.Text <> "" Then
         validasiPercentage = CDbl(txtEsterWaterRatio.Text) + CDbl(txtWaterRatio.Text)
         If (validasiPercentage < 100) Then
             txtEsterWaterRatio.SetFocus
             GoTo exit_error_function
         End If
         If (validasiPercentage > 100) Then
             txtEsterWaterRatio.SetFocus
             GoTo exit_error_function
         End If
      
    End If
    
    
    
    If Not IsValidDouble(txtCaCl2.Text) Then
        txtCaCl2.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtCaCl2Min.Text) Then
        txtCaCl2Min.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtCaCl2Max.Text) Then
        txtCaCl2Max.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtCaCl2Water.Text) Then
        txtCaCl2Water.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtCaCl2WaterMin.Text) Then
        txtCaCl2WaterMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtCaCl2WaterMax.Text) Then
        txtCaCl2WaterMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtHotMudWeight.Text) Then
        txtHotMudWeight.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtHotMudWeightMin.Text) Then
        txtHotMudWeightMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtHotMudWeightMax.Text) Then
        txtHotMudWeightMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtAlkalinity.Text) Then
        txtAlkalinity.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtAlkalinityMin.Text) Then
        txtAlkalinityMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtAlkalinityMax.Text) Then
        txtAlkalinityMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtLime.Text) Then
        txtLime.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtLimeMin.Text) Then
        txtLimeMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtLimeMax.Text) Then
        txtLimeMax.SetFocus
        GoTo exit_function
    End If
    
    If Not IsValidDouble(txtNaCl.Text) Then
        txtNaCl.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtNaClMin.Text) Then
        txtNaClMin.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtNaClMax.Text) Then
        txtNaClMax.SetFocus
        GoTo exit_function
    End If
    
    
    ValidateMudInfo = True
    
exit_function:
    If Not ValidateMudInfo Then
        MsgBox "Value must be empty or a valid number.", vbOKOnly, "Input Error"
    End If
    Exit Function
    
exit_error_function:
   If Not ValidateMudInfo Then
        MsgBox "Ester ratio plus Water ratio Value must 100.", vbOKOnly, "Input Error"
    End If
    Exit Function
End Function

Private Function ValidateTelemetryInfo() As Boolean
    ValidateTelemetryInfo = False
    
    If Not IsValidDouble(txtTelemetryRate.Text) Then
        MsgBox "Telemetry rate must be empty or a valid number.", vbOKOnly, "Input Error"
        txtTelemetryRate.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtChokeSize.Text) Then
        MsgBox "Choke size must be empty or a valid number.", vbOKOnly, "Input Error"
        txtChokeSize.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPressureDrop.Text) Then
        MsgBox "Pressure drop must be empty or a valid number.", vbOKOnly, "Input Error"
        txtPressureDrop.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtMaxExpectedROP.Text) Then
        MsgBox "Maximum expected ROP must be empty or a valid number.", vbOKOnly, "Input Error"
        txtMaxExpectedROP.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtMinFlowRate.Text) Then
        MsgBox "Minimum flow rate must be empty or a valid number.", vbOKOnly, "Input Error"
        txtMinFlowRate.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtExpectedFlowRate.Text) Then
        MsgBox "Expected flow rate must be empty or a valid number.", vbOKOnly, "Input Error"
        txtExpectedFlowRate.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPulserFreq.Text) Then
        MsgBox "Pulser frequency must be empty or a valid number.", vbOKOnly, "Input Error"
        txtPulserFreq.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPulserAh_In.Text) Then
        MsgBox "Pulser power must be empty or a valid number.", vbOKOnly, "Input Error"
        txtPulserAh_In.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtPulserAh_Out.Text) Then
        MsgBox "Pulser power must be empty or a valid number.", vbOKOnly, "Input Error"
        txtPulserAh_Out.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtToolBatteryAh_In.Text) Then
        MsgBox "Tool battery power must be empty or a valid number.", vbOKOnly, "Input Error"
        txtToolBatteryAh_In.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtToolBatteryAh_Out.Text) Then
        MsgBox "Tool battery power must be empty or a valid number.", vbOKOnly, "Input Error"
        txtToolBatteryAh_Out.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtStartTimeDelay.Text) Then
        MsgBox "Start time delay must be empty or a valid number.", vbOKOnly, "Input Error"
        txtStartTimeDelay.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtToolMemoryIn.Text) Then
        MsgBox "Tool memory size must be empty or a valid number.", vbOKOnly, "Input Error"
        txtToolMemoryIn.SetFocus
        GoTo exit_function
    End If
    
    ValidateTelemetryInfo = True
    
exit_function:
    Exit Function
End Function

Private Function ValidateHeaderInfo() As Boolean
    Dim tmpint As Integer
    Dim rsTmp As ADODB.Recordset
    Dim sSql As String
    
    ValidateHeaderInfo = False
    
    If txtRunNo.DataChanged Then
        
        If IsNumeric(txtRunNo.Text) Then
            tmpint = CInt(IIf(Len(txtRunNo.Text) = 0, 0, CLng(txtRunNo.Text)))
            If tmpint = 0 Then
                MsgBox "Run # must be a valid number greater than 0.", vbOKOnly, "Input Error"
                txtRunNo.SetFocus
                GoTo exit_function
            End If
        Else
            MsgBox "Run # must be a valid number greater than 0.", vbOKOnly, "Input Error"
            txtRunNo.SetFocus
            GoTo exit_function
        End If
            
        'Check that run no. not in use if Run No is not the same as current run!
        If mvarCurRunNo <> tmpint Then
            sSql = "SELECT Count(RunNo) as CountRunNo FROM LWD_HEADER WHERE Hole_ID = " & SqlChar(mvarHoleID) & " AND RunNo = " & tmpint
            Set rsTmp = New ADODB.Recordset
            rsTmp.CursorLocation = adUseClient
            RWEB_Open
            rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set rsTmp.ActiveConnection = Nothing
            RWEB_Close
            If Not IsNull(rsTmp.Fields("CountRunNo")) Then
                If rsTmp.Fields("CountRunNo") > 0 Then
                    MsgBox "Entered run # is already in use.", vbOKOnly, "Input Error"
                    txtRunNo.SetFocus
                    GoTo exit_function
                End If
            End If
        End If
    End If
    
    If Not IsValidDouble(txtLWDpipTag.Text) Then
        MsgBox "Pip tag must be empty or a valid number.", vbOKOnly, "Input Error"
        txtLWDpipTag.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtMaxCircBHT.Text) Then
        MsgBox "Maximum circulating BHT must be empty or a valid number.", vbOKOnly, "Input Error"
        txtMaxCircBHT.SetFocus
        GoTo exit_function
    End If
    If Not IsValidDouble(txtLWDCsgShoe.Text) Then
        MsgBox "Casing shoe depth must be empty or a valid number.", vbOKOnly, "Input Error"
        txtLWDCsgShoe.SetFocus
        GoTo exit_function
    End If

    ValidateHeaderInfo = True

exit_function:
    Set rsTmp = Nothing
    Exit Function
End Function

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = mCaptionForExport
   Call ConvertGridToExcel(Me, dbgGrid, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdLessons_Click()
   OpenLessonsLearned dbgOverview, "LWD Run", dbgOverview.Columns(GridFields("RunNo").ColIndex).Text

'    'Lessons Learnt Code
'    Dim rpos As Long
'    Dim frm As frmLessonsLearnt
'
'    On Error GoTo err_handler
'
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Lessons Learnt...")
'
'    Set frm = New frmLessonsLearnt
'
'    rpos = IndexFromBookmark(dbgLoggingRuns.GetBookmark(0), 0)
'    If rpos >= abs_Start Then
'        rs_LoggingRuns.AbsolutePosition = rpos
'
'        frm.Well = WellID
'        frm.Hole = HoleId
'
'        frm.SourceKeyId = rs_LoggingRuns.Fields("WRAuto").Value
'        frm.SourceTableName = "Wireline_Run_Table"
'
'        frm.SourceTitle = "Logging Run"
'        frm.SourceItem = rs_LoggingRuns.Fields("Run_Number").Value
'
'        frm.Show vbModal, Me
'
'        SetupGridRecordSet rs_LoggingRuns.Fields("WRAuto").Value
'
'    End If
'
'
'exit_sub:
'    Set frm = Nothing
'
'    Screen.MousePointer = vbDefault
'    ShowStatus ("Ready")
'
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
'    Resume exit_sub

End Sub


'//ARS-20111224
Private Function selectLWD_DATA_ACQUISITION(fieldQuery As String) As ADODB.Recordset
Dim sSql As String
Dim oRS As ADODB.Recordset

    If mvarBitRunId <> "" Then
        'find Start_Interval and End_Interval
        'get the lowest value as Start_Interval and highest value as End_Interval
        sSql = "select " & fieldQuery & " from LWD_DATA_ACQUISITION where Tool_ID in ("
        sSql = sSql & " select Tool_ID from LWD_Tools A inner join LWD_Header B on"
        sSql = sSql & " A.LWDHeader_ID = b.LWDHeader_ID"
        sSql = sSql & " where B.BitRun_ID = '" & mvarBitRunId & "')"
    
        RWEB_Open
        Set oRS = New ADODB.Recordset
        oRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        Set oRS.ActiveConnection = Nothing
        RWEB_Close
    End If

    Set selectLWD_DATA_ACQUISITION = oRS
End Function

'//ARS-20111224
Private Sub selectAZIMUTH(ByVal StartInterval As Double, ByVal EndInterval As Double, ByRef AzimuthMin As Double, ByRef AzimuthMax As Double)
Dim sSql As String
Dim oRS As ADODB.Recordset

    sSql = "SELECT Top 1 Azimuth "
    sSql = sSql & " FROM Dir_Survey_Station S INNER JOIN Dir_Survey_Hdr H ON S.Dir_Survey_ID=H.Dir_Survey_ID "
    sSql = sSql & " WHERE (Definitive_Survey<>0 AND Definitive_Survey IS NOT NULL) "
    sSql = sSql & " AND Hole_ID=" & SqlChar(Current.Well.HoleID)
    sSql = sSql & " AND Survey_Depth >= " & (StartInterval)
    sSql = sSql & " AND Survey_Depth <= " & (EndInterval)
    sSql = sSql & " ORDER BY Survey_Depth "
    
    RWEB_Open
    
    Set oRS = New ADODB.Recordset
    oRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If oRS.RecordCount > 0 Then
        AzimuthMin = oRS(0)
    End If
    oRS.Close
    Set oRS.ActiveConnection = Nothing
    
    sSql = sSql & " DESC"
    
    Set oRS = New ADODB.Recordset
    oRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If oRS.RecordCount > 0 Then
        AzimuthMax = oRS(0)
    End If
    oRS.Close
    Set oRS.ActiveConnection = Nothing
    
    RWEB_Close

End Sub



Private Sub cmdLoadDGR_Click()
Dim orsMorning As ADODB.Recordset
Dim orsMorningEsterWater As ADODB.Recordset
Dim orsMaxMorning As ADODB.Recordset
Dim orsCountMorning As ADODB.Recordset
Dim sSql As String
Dim sDateStart As String
Dim sDateEnd As String
Dim XMin As Variant
Dim XMax As Variant
Dim XAve As Variant

On Error GoTo err_Handle
   Screen.MousePointer = vbHourglass
   
   If (IsNull(dtpDateTimeIn.Value)) Then
      MsgBox "Please re-check Date Time In on Time Data tab.", vbExclamation, "Date Time"
      GoTo exit_sub
   End If
   
   If (IsNull(dtpDateTimeOut.Value)) Then
      MsgBox "Please re-check Date Time Out on Time Data tab.", vbExclamation, "Date Time"
      GoTo exit_sub
   End If
   
   sDateStart = Format(CDate(dtpDateTimeIn.Value), "yyyy-MM-dd")
   sDateEnd = Format(CDate(dtpDateTimeOut.Value), "yyyy-MM-dd")
   
   Call MudInfoEmpty
   
   Set orsMorning = New ADODB.Recordset
   sSql = "Select MIN(Mud_Weight) as Mud_WeightMin, MAX(Mud_Weight) as Mud_WeightMax, MIN(Viscosity) as ViscosityMin, MAX(Viscosity) as ViscosityMax,  MIN(PV) as PVMin, MAX(PV) as PVMax, MIN(LCM) as LCMMin, MAX(LCM) as LCMMax, MIN(YP) as YPMin, MAX(YP) as YPMax, MIN(Fluid_Loss) as Fluid_LossMin, MAX(Fluid_Loss) as Fluid_LossMax, MIN(Fluid_Loss_API) as Fluid_Loss_APIMin, MAX(Fluid_Loss_API) as Fluid_Loss_APIMax, MIN(Solids_pc) as Solids_pcMin, MAX(Solids_pc) as Solids_pcMax, MIN(HGS_pc_or_ppb) as HGS_pc_or_ppbMin, MAX(HGS_pc_or_ppb) as HGS_pc_or_ppbMax, MIN(pH) as pHMin, MAX(pH) as pHMax, MIN(Chlorides) as ChloridesMin, MAX(Chlorides) as ChloridesMax, " _
            & "MIN(KCL_pc) as KCL_pcMin, MAX(KCL_pc) as KCL_pcMax, MIN(Oil_pc) as Oil_pcMin, MAX(Oil_pc) as Oil_pcMax,  MIN(Water_pc) as Water_pcMin, MAX(Water_pc) as Water_pcMax, MIN(WP_CaCl2) as WP_CaCl2Min, MAX(WP_CaCl2) as WP_CaCl2Max, MIN(Electrical_Stability) as Electrical_StabilityMin, MAX(Electrical_Stability) as Electrical_StabilityMax, MIN(Water_Phase_Sal) as Water_Phase_SalMin, MAX(Water_Phase_Sal) as Water_Phase_SalMax, MIN(Ester_Water_Ratio) as Ester_Water_RatioMin, MAX(Ester_Water_Ratio) as Ester_Water_RatioMax, " _
            & "MIN(Hot_Mud_Weight) as Hot_Mud_WeightMin, MAX(Hot_Mud_Weight) as Hot_Mud_WeightMax, MIN(Alkalinity) as AlkalinityMin, MAX(Alkalinity) as AlkalinityMax, MIN(Lime) as LimeMin, MAX(Lime) as LimeMax, MIN(NaCl) as NaClMin, MAX(NaCl) as NaClMax " _
         & "From Morning_Report_Table " _
         & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' "
   
   RWEB_Open
   orsMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set orsMorning.ActiveConnection = Nothing
   RWEB_Close
   
   Set orsMorningEsterWater = New ADODB.Recordset
   sSql = "select Ester_Water_Ratio from Morning_Report_Table " _
         & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' and  not Ester_Water_Ratio is null order by Ester_Water_Ratio asc "
         
   RWEB_Open
   orsMorningEsterWater.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set orsMorningEsterWater.ActiveConnection = Nothing
   RWEB_Close
   
   Set orsMaxMorning = New ADODB.Recordset
   sSql = " select sum(Mud_Weight) as Mud_Weight, sum(Viscosity) as Viscosity, sum(PV) as PV, sum(LCM) as LCM, sum(YP) as YP, sum(Fluid_Loss) as Fluid_Loss " _
            & ", sum(Fluid_Loss_API) as Fluid_Loss_API, sum(Solids_pc) as Solids_pc, sum(HGS_pc_or_ppb) as HGS_pc_or_ppb, sum(pH) as pH, sum(Chlorides) as Chlorides " _
            & ", sum(KCL_pc) as KCL_pc, sum(Oil_pc) as Oil_pc, sum(Water_pc) as Water_pc, sum(WP_CaCl2) as WP_CaCl2, sum(Electrical_Stability) as Electrical_Stability " _
            & ", sum(Water_Phase_Sal) as Water_Phase_Sal,  sum(Hot_Mud_Weight) as Hot_Mud_Weight, sum(Alkalinity) as Alkalinity, sum(Lime) as Lime, sum(NaCl) as NaCl " _
         & "From Morning_Report_Table " _
         & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' "
   
   RWEB_Open
   orsMaxMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set orsMaxMorning.ActiveConnection = Nothing
   RWEB_Close
   
'   Set orsCountMorning = New ADODB.Recordset
'   sSql = "select count(Mud_Weight) as CountRows from Morning_Report_Table " _
'         & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' "
'
'   RWEB_Open
'   orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set orsCountMorning.ActiveConnection = Nothing
'   RWEB_Close
   
   If orsMorning.State = adStateOpen Then
      If Not orsMorning.EOF Then
         If (Not IsNull(orsMorning.Fields("Mud_WeightMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "MudWeightMin", orsMorning.Fields("Mud_WeightMin").Value)
            txtMudWeightMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Mud_WeightMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "MudWeightMax", orsMorning.Fields("Mud_WeightMax").Value)
            txtMudWeightMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Mud_WeightMin").value)) And (Not IsNull(orsMorning.fields("Mud_WeightMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtMudWeight.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
               
'         If (Not IsNull(orsMaxMorning.fields("Mud_Weight").value)) Then
'            XAve = (CDbl(orsMaxMorning.fields("Mud_Weight").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
'            txtMudWeight.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
'

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Mud_Weight) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Mud_Weight Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("Mud_Weight").Value)) Then
            XAve = (cu.getX("MUD_DATA", "MudWeight", orsMaxMorning.Fields("Mud_Weight").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtMudWeight.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
               
         If (Not IsNull(orsMorning.Fields("ViscosityMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "FViscosityMin", orsMorning.Fields("ViscosityMin").Value)
            txtFViscosityMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0"))
         End If
            
         If (Not IsNull(orsMorning.Fields("ViscosityMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "FViscosityMax", orsMorning.Fields("ViscosityMax").Value)
            txtFViscosityMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0"))
         End If
         
'         If (Not IsNull(orsMorning.fields("ViscosityMin").value)) And (Not IsNull(orsMorning.fields("ViscosityMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtFViscosity.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Viscosity) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Viscosity Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Viscosity").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Viscosity").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "FViscosity", orsMaxMorning.Fields("Viscosity").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtFViscosity.Text = IIf(IsNull(XAve), "", Format(XAve, "0"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("PVMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "PViscosityMin", orsMorning.Fields("PVMin").Value)
            txtPViscosityMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("PVMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "PViscosityMax", orsMorning.Fields("PVMax").Value)
            txtPViscosityMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("PVMin").value)) And (Not IsNull(orsMorning.fields("PVMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtPViscosity.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(PV) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not PV Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("PV").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("PV").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "PViscosity", orsMaxMorning.Fields("PV").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtPViscosity.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("LCMMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "LCMMin", orsMorning.Fields("LCMMin").Value)
            txtLCMMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("LCMMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "LCMMax", orsMorning.Fields("LCMMax").Value)
            txtLCMMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("LCMMin").value)) And (Not IsNull(orsMorning.fields("LCMMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtLCM.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(LCM) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not LCM Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("LCM").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("LCM").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "LCM", orsMaxMorning.Fields("LCM").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtLCM.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("YPMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "YieldPointMin", orsMorning.Fields("YPMin").Value)
            txtYieldPointMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("YPMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "YieldPointMax", orsMorning.Fields("YPMax").Value)
            txtYieldPointMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("YPMin").value)) And (Not IsNull(orsMorning.fields("YPMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtYieldPoint.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(YP) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not YP Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("YP").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("YP").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "YieldPoint", orsMaxMorning.Fields("YP").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtYieldPoint.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("Fluid_LossMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "FL_HPHTMin", orsMorning.Fields("Fluid_LossMin").Value)
            txtFL_HPHTMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Fluid_LossMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "FL_HPHTMax", orsMorning.Fields("Fluid_LossMax").Value)
            txtFL_HPHTMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Fluid_LossMin").value)) And (Not IsNull(orsMorning.fields("Fluid_LossMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtFL_HPHT.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Fluid_Loss) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Fluid_Loss Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Fluid_Loss").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Fluid_Loss").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "FL_HPHT", orsMaxMorning.Fields("Fluid_Loss").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtFL_HPHT.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("Fluid_Loss_APIMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "FL_APIMin", orsMorning.Fields("Fluid_Loss_APIMin").Value)
            txtFL_APIMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Fluid_Loss_APIMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "FL_APIMax", orsMorning.Fields("Fluid_Loss_APIMax").Value)
            txtFL_APIMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Fluid_Loss_APIMin").value)) And (Not IsNull(orsMorning.fields("Fluid_Loss_APIMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtFL_API.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Fluid_Loss_API) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Fluid_Loss_API Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Fluid_Loss_API").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Fluid_Loss_API").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "FL_API", orsMaxMorning.Fields("Fluid_Loss_API").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtFL_API.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("Solids_pcMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "Corr_Solids_pcMin", orsMorning.Fields("Solids_pcMin").Value)
            txtCorr_Solids_pcMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Solids_pcMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "Corr_Solids_pcMax", orsMorning.Fields("Solids_pcMax").Value)
            txtCorr_Solids_pcMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Solids_pcMin").value)) And (Not IsNull(orsMorning.fields("Solids_pcMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtCorr_Solids_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Solids_pc) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Solids_pc Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("Solids_pc").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Solids_pc").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "Corr_Solids_pc", orsMaxMorning.Fields("Solids_pc").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtCorr_Solids_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("HGS_pc_or_ppbMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "HGS_pcMin", orsMorning.Fields("HGS_pc_or_ppbMin").Value)
            txtHGS_pcMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("HGS_pc_or_ppbMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "HGS_pcMax", orsMorning.Fields("HGS_pc_or_ppbMax").Value)
            txtHGS_pcMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("HGS_pc_or_ppbMin").value)) And (Not IsNull(orsMorning.fields("HGS_pc_or_ppbMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtHGS_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(HGS_pc_or_ppb) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not HGS_pc_or_ppb Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("HGS_pc_or_ppb").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("HGS_pc_or_ppb").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "HGS_pc", orsMaxMorning.Fields("HGS_pc_or_ppb").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtHGS_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("pHMin").Value)) Then
            XMin = orsMorning.Fields("pHMin").Value 'cu.getX("MUD_DATA", "PHMin", orsMorning.fields("pHMin").value)
            txtPHMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("pHMax").Value)) Then
            XMax = orsMorning.Fields("pHMax").Value 'cu.getX("MUD_DATA", "PHMax", orsMorning.fields("pHMax").value)
            txtPHMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("pHMin").value)) And (Not IsNull(orsMorning.fields("pHMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtPH.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(pH) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not pH Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("pH").Value)) Then
            XAve = (CDbl(orsMaxMorning.Fields("pH").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            'XAve = (cu.getX("MUD_DATA", "pH", orsMaxMorning.fields("pH").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            txtPH.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("ChloridesMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "ChloridesMin", orsMorning.Fields("ChloridesMin").Value)
            txtChloridesMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("ChloridesMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "ChloridesMax", orsMorning.Fields("ChloridesMax").Value)
            txtChloridesMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("ChloridesMin").value)) And (Not IsNull(orsMorning.fields("ChloridesMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtChlorides.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Chlorides) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Chlorides Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close


         If (Not IsNull(orsMaxMorning.Fields("Chlorides").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Chlorides").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "Chlorides", orsMaxMorning.Fields("Chlorides").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtChlorides.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("KCL_pcMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "KCL_pcMin", orsMorning.Fields("KCL_pcMin").Value)
            txtKCL_pcMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("KCL_pcMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "KCL_pcMax", orsMorning.Fields("KCL_pcMax").Value)
            txtKCL_pcMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("KCL_pcMin").value)) And (Not IsNull(orsMorning.fields("KCL_pcMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtKCL_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(KCL_pc) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not KCL_pc Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("KCL_pc").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("KCL_pc").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "KCL_pc", orsMaxMorning.Fields("KCL_pc").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtKCL_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("Oil_pcMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "Oil_pcMin", orsMorning.Fields("Oil_pcMin").Value)
            txtOil_pcMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Oil_pcMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "Oil_pcMax", orsMorning.Fields("Oil_pcMax").Value)
            txtOil_pcMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Oil_pcMin").value)) And (Not IsNull(orsMorning.fields("Oil_pcMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtOil_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Oil_pc) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Oil_pc Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("Oil_pc").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Oil_pc").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "Oil_pc", orsMaxMorning.Fields("Oil_pc").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtOil_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("Water_pcMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "Water_pcMin", orsMorning.Fields("Water_pcMin").Value)
            txtWater_pcMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Water_pcMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "Water_pcMax", orsMorning.Fields("Water_pcMax").Value)
            txtWater_pcMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Water_pcMin").value)) And (Not IsNull(orsMorning.fields("Water_pcMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtWater_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Water_pc) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Water_pc Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Water_pc").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Water_pc").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "Water_pc", orsMaxMorning.Fields("Water_pc").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtWater_pc.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("WP_CaCl2Min").Value)) Then
            XMin = cu.getX("MUD_DATA", "CaCl2_WaterMin", orsMorning.Fields("WP_CaCl2Min").Value)
            txtCaCl2WaterMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("WP_CaCl2Max").Value)) Then
            XMax = cu.getX("MUD_DATA", "CaCl2_WaterMax", orsMorning.Fields("WP_CaCl2Max").Value)
            txtCaCl2WaterMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("WP_CaCl2Min").value)) And (Not IsNull(orsMorning.fields("WP_CaCl2Max").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtCaCl2Water.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(WP_CaCl2) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not WP_CaCl2 Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("WP_CaCl2").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("WP_CaCl2").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "CaCl2_Water", orsMaxMorning.Fields("WP_CaCl2").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtCaCl2Water.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("Electrical_StabilityMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "ElectricalStabilityMin", orsMorning.Fields("Electrical_StabilityMin").Value)
            txtElectricalStabilityMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Electrical_StabilityMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "ElectricalStabilityMax", orsMorning.Fields("Electrical_StabilityMax").Value)
            txtElectricalStabilityMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Electrical_StabilityMin").value)) And (Not IsNull(orsMorning.fields("Electrical_StabilityMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtElectricalStability.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Electrical_Stability) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Electrical_Stability Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Electrical_Stability").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Electrical_Stability").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "ElectricalStability", orsMaxMorning.Fields("Electrical_Stability").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtElectricalStability.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("Water_Phase_SalMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "WaterPhaseSalMin", orsMorning.Fields("Water_Phase_SalMin").Value)
            txtWaterPhaseSalMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Water_Phase_SalMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "WaterPhaseSalMax", orsMorning.Fields("Water_Phase_SalMax").Value)
            txtWaterPhaseSalMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Water_Phase_SalMin").value)) And (Not IsNull(orsMorning.fields("Water_Phase_SalMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtWaterPhaseSal.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Water_Phase_Sal) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Water_Phase_Sal Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Water_Phase_Sal").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Water_Phase_Sal").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "WaterPhaseSal", orsMaxMorning.Fields("Water_Phase_Sal").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtWaterPhaseSal.Text = IIf(IsNull(XAve), "", Format(XAve, "0"))
         End If
         
         Dim splitEsterWaterRatio() As String
         Dim bflagSplit As Boolean
         Dim XEsterMin As Variant
         Dim XWaterMin As Variant
         bflagSplit = False
         If (Not IsNull(orsMorning.Fields("Ester_Water_RatioMin").Value)) Then
            If InStr(1, orsMorning.Fields("Ester_Water_RatioMin").Value, ":") > 0 Then   '  Mid(orsMorning.fields("Ester_Water_RatioMin").value, 3, 1) = ":" Then
               splitEsterWaterRatio = Split(orsMorning.Fields("Ester_Water_RatioMin").Value, ":")
            ElseIf InStr(1, orsMorning.Fields("Ester_Water_RatioMin").Value, "/") > 0 Then  ' Mid(orsMorning.fields("Ester_Water_RatioMin").value, 3, 1) = "/" Then
               splitEsterWaterRatio = Split(orsMorning.Fields("Ester_Water_RatioMin").Value, "/")
            Else
               bflagSplit = True
            End If
            
            If Not bflagSplit Then
               XEsterMin = Round((CDbl(splitEsterWaterRatio(0))), 1)
               XWaterMin = 100 - XEsterMin
            
'               XEsterMin = splitEsterWaterRatio(0)
'               XWaterMin = splitEsterWaterRatio(1)
               'XMin = orsMorning.fields("Ester_Water_RatioMin").value 'cu.getX("MUD_DATA", "EsterWaterRatioMin", orsMorning.fields("Ester_Water_RatioMin").value)
               'txtEsterWaterRatioMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
               
               txtEsterWaterRatioMin.Text = IIf(IsNull(XEsterMin), "", Format(XEsterMin, "0.0"))
               txtWaterRatioMin.Text = IIf(IsNull(XWaterMin), "", Format(XWaterMin, "0.0"))
            End If
         End If
            
         Dim XEsterMax As Variant
         Dim XWaterMax As Variant
         bflagSplit = False
         If (Not IsNull(orsMorning.Fields("Ester_Water_RatioMax").Value)) Then
            If InStr(1, orsMorning.Fields("Ester_Water_RatioMax").Value, ":") > 0 Then 'Mid(orsMorning.fields("Ester_Water_RatioMax").value, 3, 1) = ":" Then
               splitEsterWaterRatio = Split(orsMorning.Fields("Ester_Water_RatioMax").Value, ":")
            ElseIf InStr(1, orsMorning.Fields("Ester_Water_RatioMax").Value, "/") > 0 Then ' Mid(orsMorning.fields("Ester_Water_RatioMax").value, 3, 1) = "/" Then
               splitEsterWaterRatio = Split(orsMorning.Fields("Ester_Water_RatioMax").Value, "/")
            Else
               bflagSplit = True
            End If
                        
            If Not bflagSplit Then
               XEsterMax = Round((CDbl(splitEsterWaterRatio(0))), 1)
               XWaterMax = 100 - XEsterMax '(CDbl(XWaterSum)) / (CDbl(orsCountMorning.fields("CountRows").value))
            
'               XEsterMax = splitEsterWaterRatio(0)
'               XWaterMax = splitEsterWaterRatio(1)
   '            XMax = orsMorning.fields("Ester_Water_RatioMax").value 'cu.getX("MUD_DATA", "EsterWaterRatioMax", orsMorning.fields("Ester_Water_RatioMax").value)
   '            txtEsterWaterRatioMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
   
               txtEsterWaterRatioMax.Text = IIf(IsNull(XEsterMax), "", Format(XEsterMax, "0.0"))
               txtWaterRatioMax.Text = IIf(IsNull(XWaterMax), "", Format(XWaterMax, "0.0"))
            End If
         End If
         
         If orsMorningEsterWater.RecordCount > 0 Then
            Dim XEsterSum As Double
            Dim XWaterSum As Double
            Dim XEsterAve As Double
            Dim XWaterAve As Double
            Dim i As Integer
            bflagSplit = False
            orsMorningEsterWater.MoveFirst
            For i = 0 To orsMorningEsterWater.RecordCount - 1
                'splitEsterWaterRatio = Split(orsMorningEsterWater.fields("Ester_Water_Ratio").value, ":")
                If InStr(1, orsMorningEsterWater.Fields("Ester_Water_Ratio").Value, ":") > 0 Then ' Mid(orsMorningEsterWater.fields("Ester_Water_Ratio").value, 3, 1) = ":" Then
                  splitEsterWaterRatio = Split(orsMorningEsterWater.Fields("Ester_Water_Ratio").Value, ":")
                ElseIf InStr(1, orsMorningEsterWater.Fields("Ester_Water_Ratio").Value, "/") > 0 Then 'Mid(orsMorningEsterWater.fields("Ester_Water_Ratio").value, 3, 1) = "/" Then
                  splitEsterWaterRatio = Split(orsMorningEsterWater.Fields("Ester_Water_Ratio").Value, "/")
                Else
                  bflagSplit = True
                End If
                
                If Not bflagSplit Then
                  XEsterSum = XEsterSum + CDbl(splitEsterWaterRatio(0))
                  XWaterSum = XWaterSum + CDbl(splitEsterWaterRatio(1))
                End If
                orsMorningEsterWater.MoveNext
            Next
            
            Set orsCountMorning = New ADODB.Recordset
            sSql = "select count(Ester_Water_Ratio) as CountRows from Morning_Report_Table " _
                  & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Ester_Water_Ratio Is Null "
                  
            RWEB_Open
            orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set orsCountMorning.ActiveConnection = Nothing
            RWEB_Close
            
            XEsterAve = Round((CDbl(XEsterSum)) / (CDbl(orsCountMorning.Fields("CountRows").Value)), 1)
            XWaterAve = 100 - XEsterAve '(CDbl(XWaterSum)) / (CDbl(orsCountMorning.fields("CountRows").value))
            
            txtEsterWaterRatio.Text = IIf(IsNull(XEsterAve), "", Format(XEsterAve, "0.0"))
            txtWaterRatio.Text = IIf(IsNull(XWaterAve), "", Format(XWaterAve, "0.0"))
         End If
'         If (Not IsNull(orsMorning.fields("Ester_Water_RatioMin").value)) And (Not IsNull(orsMorning.fields("Ester_Water_RatioMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtEsterWaterRatio.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
'
         
         If (Not IsNull(orsMorning.Fields("WP_CaCl2Min").Value)) Then
            XMin = cu.getX("MUD_DATA", "CaCl2Min", orsMorning.Fields("WP_CaCl2Min").Value)
            txtCaCl2Min.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("WP_CaCl2Max").Value)) Then
            XMax = cu.getX("MUD_DATA", "CaCl2Max", orsMorning.Fields("WP_CaCl2Max").Value)
            txtCaCl2Max.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("WP_CaCl2Min").value)) And (Not IsNull(orsMorning.fields("WP_CaCl2Max").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtCaCl2.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(WP_CaCl2) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not WP_CaCl2 Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
            
         If (Not IsNull(orsMaxMorning.Fields("WP_CaCl2").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("WP_CaCl2").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "CaCl2", orsMaxMorning.Fields("WP_CaCl2").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtCaCl2.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("Hot_Mud_WeightMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "HotMudWeightMin", orsMorning.Fields("Hot_Mud_WeightMin").Value)
            txtHotMudWeightMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("Hot_Mud_WeightMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "HotMudWeightMax", orsMorning.Fields("Hot_Mud_WeightMax").Value)
            txtHotMudWeightMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("Hot_Mud_WeightMin").value)) And (Not IsNull(orsMorning.fields("Hot_Mud_WeightMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtHotMudWeight.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Hot_Mud_Weight) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Hot_Mud_Weight Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Hot_Mud_Weight").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Hot_Mud_Weight").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "HotMudWeight", orsMaxMorning.Fields("Hot_Mud_Weight").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtHotMudWeight.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("AlkalinityMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "AlkalinityMin", orsMorning.Fields("AlkalinityMin").Value)
            txtAlkalinityMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("AlkalinityMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "AlkalinityMax", orsMorning.Fields("AlkalinityMax").Value)
            txtAlkalinityMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("AlkalinityMin").value)) And (Not IsNull(orsMorning.fields("AlkalinityMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtAlkalinity.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Alkalinity) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Alkalinity Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("Alkalinity").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Alkalinity").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "Alkalinity", orsMaxMorning.Fields("Alkalinity").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtAlkalinity.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         If (Not IsNull(orsMorning.Fields("LimeMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "LimeMin", orsMorning.Fields("LimeMin").Value)
            txtLimeMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("LimeMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "LimeMax", orsMorning.Fields("LimeMax").Value)
            txtLimeMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("LimeMin").value)) And (Not IsNull(orsMorning.fields("LimeMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtLime.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If

         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(Lime) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not Lime Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close

         If (Not IsNull(orsMaxMorning.Fields("Lime").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("Lime").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "Lime", orsMaxMorning.Fields("Lime").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtLime.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
         
         
         If (Not IsNull(orsMorning.Fields("NaClMin").Value)) Then
            XMin = cu.getX("MUD_DATA", "NaClMin", orsMorning.Fields("NaClMin").Value)
            txtNaClMin.Text = IIf(IsNull(XMin), "", Format(XMin, "0.00"))
         End If
            
         If (Not IsNull(orsMorning.Fields("NaClMax").Value)) Then
            XMax = cu.getX("MUD_DATA", "NaClMax", orsMorning.Fields("NaClMax").Value)
            txtNaClMax.Text = IIf(IsNull(XMax), "", Format(XMax, "0.00"))
         End If
         
'         If (Not IsNull(orsMorning.fields("NaClMin").value)) And (Not IsNull(orsMorning.fields("NaClMax").value)) Then
'            XAve = (XMin + XMax) / 2
'            txtNaCl.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
'         End If
         
         Set orsCountMorning = New ADODB.Recordset
         sSql = "select count(NaCl) as CountRows from Morning_Report_Table " _
               & "where HoleID = " & SqlChar(Current.Well.HoleID) & " and Report_Date Between '" & sDateStart & "' and '" & sDateEnd & "' And Not NaCl Is Null "
               
         RWEB_Open
         orsCountMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsCountMorning.ActiveConnection = Nothing
         RWEB_Close
         
         If (Not IsNull(orsMaxMorning.Fields("NaCl").Value)) Then
            'XAve = (CDbl(orsMaxMorning.fields("NaCl").value)) / (CDbl(orsCountMorning.fields("CountRows").value))
            XAve = (cu.getX("MUD_DATA", "NaCl", orsMaxMorning.Fields("NaCl").Value)) / (CDbl(orsCountMorning.Fields("CountRows").Value))
            txtNaCl.Text = IIf(IsNull(XAve), "", Format(XAve, "0.00"))
         End If
      End If
   
   End If
   
exit_sub:
   ReleaseObject orsMorning
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_Handle:
   LogError Err.Number, Err.Description, Me.Name & ".cmdLoadDGR_Click()"
   Resume exit_sub
   Resume
End Sub

Private Sub cmdQueryHoleData_Click()
'MsgBox mvarBitRunId
Dim oRS As ADODB.Recordset
Dim sSql As String
Dim dblDepthIn As Double
Dim dblDepthOut As Double
Dim bHaveDepthData As Boolean

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oRS = New ADODB.Recordset
   If mvarBitRunId <> "" Then
      sSql = "SELECT DepthIn, DepthOut"
      sSql = sSql & " FROM BitRunData "
      sSql = sSql & " WHERE BitRun_ID=" & SqlChar(mvarBitRunId)
      RWEB_Open
      On Error Resume Next
      oRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set oRS.ActiveConnection = Nothing
      RWEB_Close
   End If
   
   On Error GoTo err_handler
   If oRS.State = adStateOpen Then
      If Not oRS.EOF Then
         
         If (Not IsNull(oRS.Fields("DepthIn").Value)) And (Not IsNull(oRS.Fields("DepthOut").Value)) Then
            bHaveDepthData = True
            'dblDepthIn = cu.getX("BitRunData", "DepthIn", oRS.Fields("DepthIn").Value)
            dblDepthIn = oRS.Fields("DepthIn").Value
            'dblDepthIn = cu.getX("BitRunData", "DepthOut", oRS.Fields("DepthOut").Value)
            dblDepthOut = oRS.Fields("DepthOut").Value
         End If
      
      End If
   
   End If
   
   ReleaseObject oRS
   
   If bHaveDepthData Then
    
        '//ARS-20111227
        Dim oMin As ADODB.Recordset
        Dim oMax As ADODB.Recordset
        Dim dblStartInterval As Double
        Dim dblEndInterval As Double
        Dim dblAzimuthMin As Double
        Dim dblAzimuthMax As Double

        Set oMin = selectLWD_DATA_ACQUISITION("min(Start_Interval)")
        Set oMax = selectLWD_DATA_ACQUISITION("max(End_Interval)")

        If Not (oMin Is Nothing) And Not (oMin(0) = Null) Then
            dblStartInterval = oMin(0)
        Else
            dblStartInterval = 0
        End If
        
        If Not (oMax Is Nothing) And Not (oMax(0) = Null) Then
            dblEndInterval = oMax(0)
        Else
            dblEndInterval = 0
        End If
        
        selectAZIMUTH dblStartInterval, dblEndInterval, dblAzimuthMin, dblAzimuthMax
        '//end of ARS-20111227
      
      
      '//ARS-20111227
      'since query for azimuth was changed, so we took out the azimuth field from this query below
      
      sSql = "SELECT MIN(Inclination) MinInc,MAX(Inclination) MaxInc,MIN(Azimuth) MinAz,MAX(Azimuth) MaxAz "
      'sSQL = "SELECT MIN(Inclination) MinInc,MAX(Inclination) MaxInc "
      sSql = sSql & " FROM Dir_Survey_Station S INNER JOIN Dir_Survey_Hdr H ON S.Dir_Survey_ID=H.Dir_Survey_ID "
      sSql = sSql & " WHERE (Definitive_Survey<>0 AND Definitive_Survey IS NOT NULL) "
      sSql = sSql & " AND Hole_ID=" & SqlChar(Current.Well.HoleID)
      sSql = sSql & " AND Survey_Depth >= " & (dblDepthIn - 0.001)
      sSql = sSql & " AND Survey_Depth <= " & (dblDepthOut + 0.001)
   
      Set oRS = New ADODB.Recordset
      RWEB_Open
      oRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set oRS.ActiveConnection = Nothing
      RWEB_Close
   
      If oRS.State = adStateOpen Then
         If Not oRS.EOF Then
            
            If (Not IsNull(oRS.Fields("MinInc").Value)) And (Not IsNull(oRS.Fields("MaxInc").Value)) Then
               
               If (Not IsNull(oRS.Fields("MinInc").Value)) Then
                  txtInclStart.Text = Format$(cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("MinInc").Value), "0.00")
               End If
            
               If (Not IsNull(oRS.Fields("MaxInc").Value)) Then
                  txtInclEnd.Text = Format$(cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("MaxInc").Value), "0.00")
               End If
            
               '//ARS-20111227 remarked
               If (Not IsNull(oRS.Fields("MinAz").Value)) Then
                  txtAzStart.Text = Format$(cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("MinAz").Value), "0.00")
               End If

               If (Not IsNull(oRS.Fields("MaxAz").Value)) Then
                  txtAzEnd.Text = Format$(cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("MaxAz").Value), "0.00")
               End If
               
'               '//ARS-20111227 modify remarked code below with these 2 lines below
'                    txtAzStart.Text = Format$(cu.getX("Dir_Survey_Station", "Azimuth", dblAzimuthMin), "0.00")
'                    txtAzEnd.Text = Format$(cu.getX("Dir_Survey_Station", "Azimuth", dblAzimuthMax), "0.00")
'               '//end of ARS-20111227
               
            Else
               MsgBox "No Survey data found for the depth interval for this LWD run.", vbExclamation, "Inclination/Azimuth Query"
            End If
         Else
            MsgBox "No Survey data found for the depth interval for this LWD run.", vbExclamation, "Inclination/Azimuth Query"
         End If
      Else
         MsgBox "No Survey data found for the depth interval for this LWD run.", vbExclamation, "Inclination/Azimuth Query"
      End If
   Else
      MsgBox "No Depth data found.  Check Bit Run.", vbExclamation, "Inclination/Azimuth Query"
   End If
   
exit_sub:
   ReleaseObject oRS
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdQueryHoleData_Click()"
   Resume exit_sub
Resume
End Sub

Private Sub cmdSaveHeader_Click()
    'ValidateHeaderInfo
    SaveChangedData "cmdSaveHeader"
End Sub

Private Sub cmdSaveHole_Click()
    'ValidateHoleInfo
    SaveChangedData "cmdSaveHole"
End Sub

Private Sub cmdSaveMud_Click()
    'ValidateMudInfo
    SaveChangedData "cmdSaveMud"
End Sub

Private Sub cmdSaveTelemetry_Click()
    'ValidateTelemetryInfo
    SaveChangedData "cmdSaveTelemetry"
End Sub

Private Sub cmdSaveTime_Click()
    'ValidateTimeInfo
    SaveChangedData "cmdSaveTime"
End Sub

Private Sub cmdSaveTool_Click()
    'ValidateToolInfo
    SaveChangedData "cmdSaveTool"
End Sub

Private Sub cmdShowBitRun_Click()
    If dbBitRun.Visible Then
      dbBitRun.Visible = False
    Else
      dbBitRun.Visible = True
      dbBitRun.ZOrder
      dbBitRun.SetFocus
    End If

End Sub

'YFC20251016 Add Witnesses====
Private Sub cmdWitness_Click()
   Dim sTxt As String
   Dim frm As frmPeople
   Dim lOldMaxRow As Long
   Dim lOldMaxCol As Long
   
      On Error GoTo err_handler
      
      lOldMaxRow = MaxRow
      lOldMaxCol = MaxCol
       
      sTxt = Trim(txtWitnesses)
      
      Set frm = New frmPeople
      
      frm.ShowPeople ptWitness, sTxt
      
      If frm.bPeopleOK Then
         txtWitnesses.Text = frm.sPeople
      End If
       
exit_sub:
      ReleaseObject frm
      
      MaxRow = lOldMaxRow
      MaxCol = lOldMaxCol
      Exit Sub
       
err_handler:
      LogError Err.Number, Err.Description, Me.Name & ".cmdEngineer_Click"
      Resume exit_sub

End Sub

Private Sub dbBitRun_DblClick()
    If (Not bWriteOK) Or (Not modMain.blnWriteLWD) Then Exit Sub
    
    txtBitRunNo.Text = dbBitRun.Columns(1)
    mvarBitRunId = dbBitRun.Columns(0)
    If Not bKeepOpen Then
        txtBitRunNo.SetFocus
        txtBitRunNo_Click
    Else
        bKeepOpen = False
    End If

End Sub

Private Sub dbBitRun_LostFocus()
    dbBitRun.Visible = False
End Sub

Private Sub dbBitRun_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If (Not bWriteOK) Or (Not modMain.blnWriteLWD) Then Exit Sub
    
    txtBitRunNo.Text = dbBitRun.Columns(1)
    mvarBitRunId = dbBitRun.Columns(0)
    If Not bKeepOpen Then
        txtBitRunNo.SetFocus
        txtBitRunNo_Click
    Else
        bKeepOpen = False
    End If

End Sub

Private Sub dbBitRun_SelChange(Cancel As Integer)
    dbBitRun.SetFocus
End Sub


Private Function isToolExist(LWDHeaderID As Variant) As Boolean
'//ARS-20120102
'check if selected run is already has tool
Dim ndTools As Node
    
    On Error Resume Next
    isToolExist = False
    Set ndTools = tvwLWD.Nodes.Item("TS_" & mvarLWDHeaderID)
    If Err.Number = 0 Then
        If Not ndTools Is Nothing Then
            If ndTools.children > 0 Then
                isToolExist = True
            End If
        End If
    End If
    Err.Clear
End Function

Private Sub dbContractorName_ButtonClick(ByVal ColIndex As Integer)
'//ARS-20120102
'Dim blnIsNotAllowed As Boolean
'    dbContractorName.Splits(0).Locked = False
'    If isToolExist(mvarLWDHeaderID) Then
'        blnIsNotAllowed = True
'    Else
'        If isToolGrid Or isToolsGrid Then
'            If dbgData.VisibleRows > 1 Then blnIsNotAllowed = True
'        End If
'    End If
    
'    If Not isdbContractorNameChangingAllowed Then
'        'dbContractorName.Splits(0).Locked = True
'        MsgBox "Changing Service Company is not allowed when Tool data is already exist"
'    End If
End Sub

Private Sub dbContractorName_Change()
    dbContractorName_DataChanged = True
    cmdSaveHeader.Enabled = True
End Sub

Private Sub dbContractorName_ComboSelect(ByVal ColIndex As Integer)
    mvarServiceCoID = dbContractorName.Columns(0).Value

    dbContractorName_DataChanged = True
    cmdSaveHeader.Enabled = True

    'Change the Tool Specifications available by rebuilding the grid column
    'GridFields("LU_Tool_ID").WhereVariable = sqlchar(mvarServiceCoId)
    'BuildGridColumn GridFields("LU_Tool_ID")
    
End Sub

Private Function ValidValue(FieldType As ADODB.DataTypeEnum, FieldValue As Variant) As Boolean
    ValidValue = False
    
    If IsNull(FieldValue) Or Len(FieldValue) = 0 Then
        ValidValue = True
        GoTo exit_function
    End If
    
    Select Case FieldType
    
        Case adDate, adDBDate, adDBTime, adDBTimeStamp
            If Not IsDate(FieldValue) Then GoTo exit_function
        
        Case adInteger, adSmallInt, adTinyInt, adUnsignedBigInt, adUnsignedInt, adUnsignedSmallInt, adUnsignedTinyInt
            If Not IsNumeric(FieldValue) Then GoTo exit_function
            
        Case adDecimal, adDouble, adNumeric, adSingle
            If Not IsNumeric(FieldValue) Then GoTo exit_function
        
        Case adLongVarChar, adLongVarWChar, adVarChar, adVarWChar, adChar, adWChar
            'No checking???
            
        Case Else
            'Don't know!
            
    End Select
    
    ValidValue = True
    
exit_function:
    Exit Function
    
End Function

Private Function isdbContractorNameChangingAllowed() As Boolean
'//ARS-20120102
Dim blnIsNotAllowed As Boolean
    DoEvents
    'dbContractorName.Splits(0).Locked = False
    dbContractorName.Columns(0).Locked = False
    
    If isToolExist(mvarLWDHeaderID) Then
        'there is already data
        blnIsNotAllowed = True
    Else
'        If isToolGrid Or isToolsGrid Then
'            If dbgData.VisibleRows > 1 Then blnIsNotAllowed = True
'        End If
        If isToolGrid Then
            If dbgData.VisibleRows > 1 Then blnIsNotAllowed = True
        End If
    End If
    
    If blnIsNotAllowed Then
'        dbContractorName.Splits(0).Locked = True
        dbContractorName.Columns(0).Locked = True
        DoEvents
    Else
'        dbContractorName.Splits(0).Locked = False
        dbContractorName.Columns(0).Locked = False
        DoEvents
    End If
    isdbContractorNameChangingAllowed = Not blnIsNotAllowed
End Function


Private Sub dbContractorName_KeyDown(KeyCode As Integer, Shift As Integer)
'    If Not isdbContractorNameChangingAllowed Then
'        KeyCode = 0
'    End If
End Sub

'Private Sub dbContractorName_KeyUp(KeyCode As Integer, Shift As Integer)
'    If Not isdbContractorNameChangingAllowed Then
'        KeyCode = 0
'    End If
'End Sub

Private Sub dbgData_AfterColUpdate(ByVal ColIndex As Integer)
    Dim f As CField
    Dim Start_Depth As Double
    Dim End_Depth As Double
    Dim Interval_Depth As Double
    Dim rs_dummy As ADODB.Recordset
    Dim sSql As String
    Dim intCounter As Integer
    Dim intRow As Integer
    
    If Len(GridFields(ColIndex + 1).DependantField) > 0 Then
        
        Set f = GridFields(GridFields(ColIndex + 1).DependantField)
        
        'F.WhereVariable = "Class_ID"
    
        'Clear the existing dependent fields value
        dbgData.Columns(f.ColIndex).Value = ""
        
        rs_class.MoveFirst
        rs_class.Find "Class_ID='" & dbgData.Columns(ColIndex).Value & "'"
        
        If Not rs_class.EOF Then
           If rs_class.Fields("Class_Name").Value = "Tripping" Then
               dbgData.Columns(5).Value = 0
               dbgData.Columns(6).Value = 0
               dbgData.Columns(7).Value = 1
               dbgData.Columns(8).Value = 0
               dbgData.Columns(9).Value = 0
               dbgData.Columns(10).Value = 0
               dbgData.Columns(11).Value = 0
               subSummaryTimebyClass "Trip"
            End If
           If rs_class.Fields("Class_Name").Value = "Down Time" Then
               dbgData.Columns(5).Value = 0
               dbgData.Columns(6).Value = 0
               dbgData.Columns(7).Value = 0
               dbgData.Columns(8).Value = 0
               dbgData.Columns(9).Value = 1
               dbgData.Columns(10).Value = 0
               dbgData.Columns(11).Value = 0
               subSummaryTimebyClass "Down"
            End If
            If rs_class.Fields("Class_Name").Value = "Invisible" Then
               dbgData.Columns(5).Value = 0
               dbgData.Columns(6).Value = 0
               dbgData.Columns(7).Value = 0
               dbgData.Columns(8).Value = 0
               dbgData.Columns(9).Value = 0
               dbgData.Columns(10).Value = 1
               dbgData.Columns(11).Value = 0
               subSummaryTimebyClass "Invisible"
            End If
           If rs_class.Fields("Class_Name").Value = "Lost Time" Then
               dbgData.Columns(5).Value = 0
               dbgData.Columns(6).Value = 0
               dbgData.Columns(7).Value = 0
               dbgData.Columns(8).Value = 0
               dbgData.Columns(9).Value = 0
               dbgData.Columns(10).Value = 0
               dbgData.Columns(11).Value = 1
               subSummaryTimebyClass "Lost"
            End If
           If rs_class.Fields("Class_Name").Value = "Fishing" Or rs_class.Fields("Class_Name").Value = "General Operations" Then
               dbgData.Columns(5).Value = 0
               dbgData.Columns(6).Value = 0
               dbgData.Columns(7).Value = 0
               dbgData.Columns(8).Value = 0
               dbgData.Columns(9).Value = 0
               dbgData.Columns(10).Value = 0
               dbgData.Columns(11).Value = 0
               blnGeneralFishing = True
            End If
        End If
        
    ElseIf GridFields(ColIndex + 1).Name = "Start_Interval" Or GridFields(ColIndex + 1).Name = "End_Interval" Then
        'Check valid value entered (must be < to end interval)
        If dbgData.Columns(GridFields("Start_Interval").ColIndex).Value = "" Or dbgData.Columns(GridFields("End_Interval").ColIndex).Value = "" Then
           dbgData.Columns(GridFields("Interval_Logged").ColIndex).Value = ""
        Else
           Start_Depth = CDbl(IIf(Len(dbgData.Columns(GridFields("Start_Interval").ColIndex).Value) = 0, 0, dbgData.Columns(GridFields("Start_Interval").ColIndex).Value))
           End_Depth = CDbl(IIf(Len(dbgData.Columns(GridFields("End_Interval").ColIndex).Value) = 0, 0, dbgData.Columns(GridFields("End_Interval").ColIndex).Value))
           Interval_Depth = End_Depth - Start_Depth
           dbgData.Columns(GridFields("Interval_Logged").ColIndex).Value = Interval_Depth
        End If
'        If Interval_Depth > 0 Then
'            dbgData.Columns(GridFields("Interval_Logged").ColIndex).value = Interval_Depth
'        Else
'            If Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) = 0 Then
'                dbgData.Columns(GridFields("Interval_Logged").ColIndex).value = ""
'            Else
'                dbgData.Columns(GridFields("Interval_Logged").ColIndex).value = 0
'            End If
'        End If
    ElseIf (ColIndex >= 5 And ColIndex <= 11) Then
        If Left(mvarLWDCurNode.Key, 3) = C_NODE_OPERATIONS Then
            On Error Resume Next 'AS-20151102
            dbgData.Update
            Select Case ColIndex
               Case 5
                   subSummaryTimebyClass "Drill"
               Case 6
                   subSummaryTimebyClass "Wipe"
               Case 7
                   subSummaryTimebyClass "Trip"
               Case 8
                   subSummaryTimebyClass "Pump"
               Case 9
                   subSummaryTimebyClass "Down"
               Case 10
                   subSummaryTimebyClass "Invisible"
               Case 11
                   subSummaryTimebyClass "Lost"
            End Select
        End If
    End If
    
End Sub

Function isAllCheckboxNull(adr As ADODB.Recordset) As Boolean
   If IsNull(adr("Drill")) And IsNull(adr("Wipe")) And IsNull(adr("Trip")) And _
      IsNull(adr("Pump")) And IsNull(adr("Down")) And IsNull(adr("Invisible")) And IsNull(adr("Lost")) Then
      isAllCheckboxNull = True
   End If
End Function

'20151014 - Erwin
'Procedure Count Time for Drill, Trip, Wipe, Down, Lost, Pump
Private Sub subSummaryTimebyClass(ByVal pstrClass As String)
   Dim rs_dummy As ADODB.Recordset
   Dim dblDrill As Double
   Dim dblWipe As Double
   Dim dblTrip As Double
   Dim dblPump As Double
   Dim dblDown As Double
   Dim dblInvisible As Double
   Dim dblLost As Double
   Dim dblDifferent As Double
   '
   
   If isFirstLoad Then Exit Sub
   
   If rs_Details.RecordCount > 0 Then
      dblDrill = 0
      dblWipe = 0
      dblTrip = 0
      dblPump = 0
      dblDown = 0
      dblInvisible = 0
      dblLost = 0
      Set rs_dummy = rs_Details.Clone
      rs_dummy.MoveFirst
      While Not rs_dummy.EOF
            If Not (IsNull(rs_dummy.Fields("DateTimeStart"))) And Not (IsNull(rs_dummy.Fields("DateTimeEnd"))) Then
            dblDifferent = DateDiff("n", rs_dummy.Fields("DateTimeStart"), rs_dummy.Fields("DateTimeEnd"))
            Select Case UCase(pstrClass)
               Case "DRILL"
                  If (rs_dummy.Fields("Drill") <> 0) Then
                     dblDrill = dblDrill + dblDifferent
                  End If
               Case "WIPE"
                  If (rs_dummy.Fields("Wipe") <> 0) Then
                     dblWipe = dblWipe + dblDifferent
                  End If
               Case "TRIP"
                  If (rs_dummy.Fields("Trip") <> 0) Then
                     dblTrip = dblTrip + dblDifferent
                  End If
               Case "PUMP"
                  If (rs_dummy.Fields("Pump") <> 0) Then
                     dblPump = dblPump + dblDifferent
                  End If
               Case "DOWN"
                  If (rs_dummy.Fields("Down") <> 0) Then
                     dblDown = dblDown + dblDifferent
                  End If
               Case "INVISIBLE"
                  If (rs_dummy.Fields("Invisible") <> 0) Then
                     dblInvisible = dblInvisible + dblDifferent
                  End If
               Case "LOST"
                  If (rs_dummy.Fields("Lost") <> 0) Then
                     dblLost = dblLost + dblDifferent
                  End If
               Case "ALL"
                  If (rs_dummy.Fields("Drill") <> 0) Then
                     dblDrill = dblDrill + dblDifferent
                  End If
                  If (rs_dummy.Fields("Wipe") <> 0) Then
                     dblWipe = dblWipe + dblDifferent
                  End If
                  If (rs_dummy.Fields("Trip") <> 0) Then
                     dblTrip = dblTrip + dblDifferent
                  End If
                  If (rs_dummy.Fields("Pump") <> 0) Then
                     dblPump = dblPump + dblDifferent
                  End If
                  If (rs_dummy.Fields("Down") <> 0) Then
                     dblDown = dblDown + dblDifferent
                  End If
                  If (rs_dummy.Fields("Invisible") <> 0) Then
                     dblInvisible = dblInvisible + dblDifferent
                  End If
                  If (rs_dummy.Fields("Lost") <> 0) Then
                     dblLost = dblLost + dblDifferent
                  End If
            End Select
         End If
         rs_dummy.MoveNext
      Wend
      
      Select Case UCase(pstrClass)
         Case "DRILL"
            txtTotDrillingTime.Text = Round(dblDrill / 60, 2)
         Case "WIPE"
            txtTotWipingTime.Text = Round(dblWipe / 60, 2)
         Case "TRIP"
            txtTotTrippingTime.Text = Round(dblTrip / 60, 2)
         Case "PUMP"
            txtTotPumpTime.Text = Round(dblPump / 60, 2)
         Case "DOWN"
            txtTotDownTime.Text = Round(dblDown / 60, 2)
         Case "INVISIBLE"
            txtTotInvisibleLostTime.Text = Round(dblInvisible / 60, 2)
         Case "LOST"
            txtTotLostTime.Text = Round(dblLost / 60, 2)
         Case "ALL"
            txtTotDrillingTime.Text = Round(dblDrill / 60, 2)
            txtTotWipingTime.Text = Round(dblWipe / 60, 2)
            txtTotTrippingTime.Text = Round(dblTrip / 60, 2)
            txtTotPumpTime.Text = Round(dblPump / 60, 2)
            txtTotDownTime.Text = Round(dblDown / 60, 2)
            txtTotInvisibleLostTime.Text = Round(dblInvisible / 60, 2)
            txtTotLostTime.Text = Round(dblLost / 60, 2)
      End Select
   End If
   'SaveChangedData "cmdSaveTime"

End Sub

Private Sub dbgData_AfterDelete()
    bNewRow = False
    DoUpdateBatch
    dbgData.ReBind
    If mvarCurDataGridContext = C_NODE_OPERATIONS Then subSummaryTimebyClass "All"
End Sub

Private Sub dbgData_AfterInsert()
    Dim sSql As String
    Dim N As Node
    
Dim rsTools As String
Dim rsTemp As ADODB.Recordset

   On Error GoTo err_handler

   bNewRow = False

   DoUpdateBatch
   UpdateTreeView C_MODE_INSERT, TypeName(dbgData)
   
   'Add new column to all tools in string
   If mvarCurDataGridContext = C_NODE_TOOL And chkApplyToToolString.Value = 1 Then
        
      'tmpToolId = NodeToolId(mvarLWDCurNode)
      If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
        
         sSql = "INSERT INTO LWD_DATA_ACQUISITION " & _
            " (Well_ID, Hole_ID, Tool_ID, " & _
            " LoggingMode, LoggingType, " & _
            " Start_Interval, End_Interval, Interval_Logged) " & _
            " SELECT Well_ID, Hole_ID, Tool_ID, " & _
               IIf(rs_Details.Fields("LoggingMode").Value, 1, 0) & ", " & _
               IIf(rs_Details.Fields("LoggingType").Value, 1, 0) & ", " & _
               IIf(IsNull(rs_Details.Fields("Start_Interval").Value), "NULL", rs_Details.Fields("Start_Interval").Value) & ", " & _
               IIf(IsNull(rs_Details.Fields("End_Interval").Value), "NULL", rs_Details.Fields("End_Interval").Value) & ", " & _
               IIf(IsNull(rs_Details.Fields("Interval_Logged").Value), "NULL", rs_Details.Fields("Interval_Logged").Value) & _
            " FROM LWD_TOOLS " & _
            " WHERE LWDHEader_ID = " & SqlChar(mvarLWDHeaderID) & _
            " AND Tool_ID <> " & SqlChar(rs_Details.Fields("Tool_ID").Value)
        
         RWEB_Open
         cnRweb.Execute sSql
      Else
         sSql = "SELECT Well_ID, Hole_ID, Tool_ID "
         sSql = sSql & " FROM LWD_TOOLS "
         sSql = sSql & " WHERE LWDHEader_ID = " & SqlChar(mvarLWDHeaderID)
         sSql = sSql & " AND Tool_ID <> " & SqlChar(rs_Details.Fields("Tool_ID").Value)
         Set rsTemp = New ADODB.Recordset
         RWEB_Open
         rsTemp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         If rsTemp.State = adStateOpen Then
            Do While Not rsTemp.EOF
               
               sSql = "INSERT INTO LWD_DATA_ACQUISITION "
               sSql = sSql & " (ToolData_ID,Well_ID, Hole_ID, Tool_ID, "
               sSql = sSql & " LoggingMode, LoggingType, Start_Interval, End_Interval, Interval_Logged) "
               sSql = sSql & " VALUES ("
               sSql = sSql & SqlChar(CreateGUID)
               sSql = sSql & "," & SqlChar(rsTemp.Fields("Well_ID").Value)
               sSql = sSql & "," & SqlChar(rsTemp.Fields("Hole_ID").Value)
               sSql = sSql & "," & SqlChar(rsTemp.Fields("Tool_ID").Value)
               sSql = sSql & "," & IIf(rs_Details.Fields("LoggingMode").Value, 1, 0)
               sSql = sSql & "," & IIf(rs_Details.Fields("LoggingType").Value, 1, 0)
               sSql = sSql & "," & IIf(IsNull(rs_Details.Fields("Start_Interval").Value), "NULL", rs_Details.Fields("Start_Interval").Value)
               sSql = sSql & "," & IIf(IsNull(rs_Details.Fields("End_Interval").Value), "NULL", rs_Details.Fields("End_Interval").Value)
               sSql = sSql & "," & IIf(IsNull(rs_Details.Fields("Interval_Logged").Value), "NULL", rs_Details.Fields("Interval_Logged").Value)
               sSql = sSql & ")"
               
               cnRweb.Execute sSql
               rsTemp.MoveNext
            Loop
         End If
      End If
   End If

exit_sub:
    chkApplyToToolString.Value = 0
    ReleaseObject rsTemp
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "dbgData.AfterInsert"
    Resume exit_sub
Resume Next
End Sub

Private Sub UpdateTreeView(Mode As Integer, Optional callingobject As String = "")
    Dim rpos As Integer
    Dim tmpKey As String
    Dim tmpHeaderID As String
    Dim ToolID As String
    Dim N As Node
    
    Select Case Mode
    
        Case C_MODE_UPDATE
                
            'Can only update from Grid
           If (mvarCurDataGridContext = C_NODE_TOOLS Or mvarCurDataGridContext = C_NODE_RUN) Then
                    
                'Get ToolId
                rpos = IndexFromBookmark(dbgData.GetBookmark(0), 0)
                If rpos >= abs_Start Then
                    rs_Details.AbsolutePosition = rpos
                    ToolID = rs_Details("Tool_Id").Value
                End If
                
                'Get Header Id.
                tmpHeaderID = NodeHeaderId(mvarLWDCurNode)
                
                'Build up node key
                tmpKey = C_NODE_TOOL & ToolID & C_KEY_SEP & C_NODE_RUN & tmpHeaderID
                
                On Error Resume Next
                'tvwLWD.Nodes(tmpKey).Text = dbgData.Columns(2).Text
                tvwLWD.Nodes(tmpKey).Text = dbgData.Columns(3).Text
                On Error GoTo 0
                    
            End If

        
        Case C_MODE_INSERT
        
            'Inserting new run only from command button
            If (mvarCurDataGridContext = C_NODE_RUN Or mvarCurContext = C_ROOT_NODE) And callingobject = "CommandButton" Then
                
                'Add a new run to tree!!!
            
            'Can only insert tools from Grid
            ElseIf (mvarCurDataGridContext = C_NODE_TOOLS Or mvarCurDataGridContext = C_NODE_RUN) And callingobject = "TDBGrid" Then
        
                'Get ToolId
                rpos = IndexFromBookmark(MaxRow, 0)
                
                On Error Resume Next
                dbgData.Bookmark = rpos 'MaxRow - 1
                On Error GoTo 0
                
                If rpos >= abs_Start Then
                    rs_Details.AbsolutePosition = rpos
                    ToolID = rs_Details("Tool_Id").Value
                End If
                
                'Get HeaderID.
                tmpHeaderID = NodeHeaderId(mvarLWDCurNode)
                
                'Build up node key
                tmpKey = C_NODE_TOOL & ToolID & C_KEY_SEP & C_NODE_RUN & tmpHeaderID
                
                On Error Resume Next
                    Set N = tvwLWD.Nodes.Add(C_NODE_TOOLS & tmpHeaderID, tvwChild, tmpKey, dbgData.Splits(0).Columns(3).Text, C_IMAGE_TOOL)
                    tvwLWD.Nodes(C_NODE_TOOLS & tmpHeaderID).Sorted = True
                On Error GoTo 0
                
            End If
            
        Case C_MODE_DELETE
            
            'Delete Tool from Grid if Working with Tools (removes from recordset)
            If (mvarCurContext = C_NODE_TOOLS Or mvarCurContext = C_NODE_RUN) And callingobject = "TDBGrid" Then
        
                'ToolId already saved in mvarToolId before deleted record
                                    
                'Get HEader Id.
                tmpHeaderID = NodeHeaderId(mvarLWDCurNode)
                
                'Build up node key
                tmpKey = C_NODE_TOOL & mvarToolID & C_KEY_SEP & C_NODE_RUN & tmpHeaderID
                
                On Error Resume Next
                tvwLWD.Nodes.Remove tmpKey
                On Error GoTo 0
                    
            ElseIf (mvarCurContext = C_NODE_TOOLS) And callingobject = "CommandButton" Then
                tmpHeaderID = NodeHeaderId(mvarLWDCurNode)
                
                'Build up node key
                tmpKey = C_NODE_TOOL & mvarToolID & C_KEY_SEP & C_NODE_RUN & tmpHeaderID
                
                On Error Resume Next
                tvwLWD.Nodes.Remove tmpKey
                On Error GoTo 0
                    
            'Delete current selected tool
            ElseIf (mvarCurContext = C_NODE_TOOL And callingobject = "CommandButton") Or _
                   (mvarCurContext = C_NODE_RUN And callingobject = "CommandButton") Then
            
                On Error Resume Next
                Set N = mvarLWDCurNode.parent
                tvwLWD.Nodes.Remove mvarLWDCurNode.Key
                Set mvarLWDCurNode = Nothing
                If Not N.Child Is Nothing Then Set N = N.Child
                N.Selected = True
                If mvarLWDCurNode Then Set mvarLWDCurNode = N
                ChangeSelectedNode tvwLWD, N
                On Error GoTo 0
                
            End If
    End Select
      
    'tvwLWD.Sorted = True
End Sub

Private Sub dbgData_AfterUpdate()
    DoUpdateBatch
    If mvarCurContext = C_NODE_OPERATIONS Then
        If rs_Details("drill") <> 0 Then
            subSummaryTimebyClass "Drill"
        End If
        If rs_Details("wipe") <> 0 Then
            subSummaryTimebyClass "Wipe"
        End If
        If rs_Details("trip") <> 0 Then
            subSummaryTimebyClass "Trip"
        End If
        If rs_Details("pump") <> 0 Then
            subSummaryTimebyClass "Pump"
        End If
        If rs_Details("down") <> 0 Then
            subSummaryTimebyClass "Down"
        End If
        If rs_Details("invisible") <> 0 Then
            subSummaryTimebyClass "Invisible"
        End If
        If rs_Details("lost") <> 0 Then
            subSummaryTimebyClass "Lost"
        End If
        If blnGeneralFishing Then
            blnGeneralFishing = False
            subSummaryTimebyClass "All"
        End If
    End If
    UpdateTreeView C_MODE_UPDATE, TypeName(dbgData)
End Sub

Private Sub DoUpdateBatch()

    On Error GoTo err_handler

    If dbgDataChanged Then
        RWEB_Open
        Set rs_Details.ActiveConnection = cnRweb
        rs_Details.UpdateBatch
        Set rs_Details.ActiveConnection = Nothing
        RWEB_Close
    End If
   dbgDataChanged = False
exit_sub:
   
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoUpdateBatch"
    Err.Clear
    Unload Me
  
End Sub

Private Sub dbgData_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    Dim Col As TrueOleDBGrid80.Column
   
    dtpDateTime.Visible = False
    DoEvents
    
'    If dbContractorName.Text = "" Then
'         MsgBox "Please select a service company before adding any tools.", vbOKOnly
'         dbContractorName.SetFocus
'         Cancel = True
'    End If
    
    
    If Len(GridFields(ColIndex + 1).ParentField) > 0 Then
        
        If Len(dbgData.Splits(0).Columns(GridFields(GridFields(ColIndex + 1).ParentField).ColIndex).Value) = 0 Then
            Cancel = True
        End If
    
    ElseIf GridFields(ColIndex + 1).Properties And C_PROPERTY_DATE Then
        
        dtpDateTime.Left = dbgData.Splits(0).Columns(ColIndex).Left + dbgData.Left '90
        dtpDateTime.Top = dbgData.RowTop(dbgData.row) + dbgData.Top '400
        dtpDateTime.Width = dbgData.Splits(0).Columns(ColIndex).Width + (Screen.TwipsPerPixelX * 3) '40
        dtpDateTime.Value = dbgData.Splits(0).Columns(ColIndex).Value
         If IsNull(dtpDateTime.Value) Then
               If ColIndex = 3 Then
                  If GridFields(ColIndex).Properties And C_PROPERTY_DATE Then
                     If dbgData.Splits(0).Columns(ColIndex - 1).Value <> "" Then
                        dtpDateTime.Value = dbgData.Splits(0).Columns(ColIndex - 1).Value
                        dtpDateTime.Value = Null
                     Else
                        dtpDateTime.Value = Now()
                        dtpDateTime.Value = Null
                     End If
                  Else
                     dtpDateTime.Value = Now()
                     dtpDateTime.Value = Null
                  End If
               Else
                     
                  If dbgData.Columns(ColIndex + 1).CellValue(dbgData.GetBookmark(-1)) <> "" Then
                     dtpDateTime.Value = dbgData.Columns(ColIndex + 1).CellValue(dbgData.GetBookmark(-1))   'rs.Fields("DateTimeEnd").Value 'dbgData.Splits(0).Columns(ColIndex + 1).Value
                     dtpDateTime.Value = Null
                  Else
                     dtpDateTime.Value = Now()
                     dtpDateTime.Value = Null
                  End If
               End If
         End If
        dtpDateTime.Visible = True
        dtpDateTime.TabIndex = dbgData.TabIndex - 1
        dtpDateTime.SetFocus
        Cancel = True
    
    End If




End Sub

Private Sub dbgData_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
Dim dStart As Double
Dim dEnd As Double
Dim sName As String

On Error GoTo err_handler

    'Check that the value is a valid value to put into the database
    If Not ValidValue(rs_Details(GridFields(ColIndex + 1).Name).Type, dbgData.Columns(ColIndex).Value) Then
        MsgBox GridFields(ColIndex + 1).Caption & " must be a valid value.", vbOKOnly
        Cancel = True
    End If
    
    '//ARS-20120101 - remarked
    'moved to BeforeUpdate method
''    sName = GridFields(ColIndex + 1).Name
''    If sName = "Start_Interval" Or sName = "End_Interval" Then
''        dStart = 0
''        dEnd = 0
''        If IsNumeric(dbgData.Columns(GridFields("Start_Interval").ColIndex).value) Then
''            dStart = CDbl(dbgData.Columns(GridFields("Start_Interval").ColIndex).value)
''        End If
''        If IsNumeric(dbgData.Columns(GridFields("End_Interval").ColIndex).value) Then
''            dEnd = CDbl(dbgData.Columns(GridFields("End_Interval").ColIndex).value)
''        End If
''
''        'extra checks for special cases
''        If GridFields(ColIndex + 1).Name = "Start_Interval" Then
''            'Check valid value entered (must be < to end interval)
''            'If (dStart >= dEnd) And Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) >= 0 Then    '//ARS-20111222
''            If (dStart >= dEnd) And Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) > 0 Then
''                MsgBox "Start Depth must be less than End Depth.", vbOKOnly
''                Cancel = True
''                Exit Sub
''            End If
''
''        ElseIf GridFields(ColIndex + 1).Name = "End_Interval" Then
''            'Check valid value entered (must be >= to start interval)
'''            If (dEnd <= dStart) And (Len(dbgData.Columns(GridFields("Start_Interval").ColIndex).Value) > 0) And (Len(dbgData.Columns(GridFields("End_Interval").ColIndex).Value) > 0) Then
''            If (dEnd <= dStart) And (Len(dbgData.Columns(GridFields("Start_Interval").ColIndex).value) >= 0) And _
''                (Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) >= 0) Then
''                MsgBox "End Depth must be greater than Start Depth.", vbOKOnly
''                Cancel = True
''                Exit Sub
''            End If
''        End If
''
''        If dbgData.Columns(GridFields("Start_Interval").ColIndex).value = "" Then
''            dbgData.Columns(GridFields("Start_Interval").ColIndex).value = 0
''        End If
''        If dbgData.Columns(GridFields("End_Interval").ColIndex).value = "" Then
''            dbgData.Columns(GridFields("End_Interval").ColIndex).value = 0
''        End If
''
''    End If
    '//end of ARS-20120101 - remarked

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgData_BeforeColUpdate"
    Cancel = True
    Resume exit_sub

End Sub


Private Sub dbgData_BeforeDelete(Cancel As Integer)
    Dim rpos As String
    
'    strcallingobject = "grid"
'    On Error Resume Next
'    dbgData_ButtonClick 0
'    On Error Resume Next
'    Cancel = True
    Select Case mvarCurDataGridContext

        Case C_NODE_TOOLS, C_NODE_RUN

            'Cancel = True

            If MsgBox("Deleting the current Tool will remove all associated acquisition information as well." & vbCrLf & " Are you sure you want to Delete?", vbQuestion + vbYesNo) = vbNo Then
               Cancel = True
               Exit Sub
            End If
            'Get ToolId
            rpos = IndexFromBookmark(dbgData.RowBookmark(dbgData.row), 0)
            If rpos >= abs_Start Then
                rs_Details.AbsolutePosition = rpos
                mvarToolID = rs_Details("Tool_Id").Value
            End If

            If Not DeleteTool(mvarToolID, TypeName(dbgData)) Then Exit Sub

            UpdateTreeView C_MODE_DELETE, TypeName(dbgData)

            'Cancel = False

        Case C_NODE_TOOL

            Cancel = True
            If MsgBox("Are you sure you want to Delete the current logging record?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            Cancel = False

        Case C_NODE_OPERATIONS

            Cancel = True
            If MsgBox("Are you sure you want to Delete the current operation element?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            Cancel = False

        Case C_NODE_TOOL_NEW, C_NODE_OPERATIONS_NEW, C_NODE_TOOLS_NEW, C_NODE_RUN_NEW
            Cancel = True
            'MsgBox "You have delete the new inserted current logging record", vbOKOnly, "Information"
            Cancel = False

    End Select

End Sub

Private Function DeleteTool(ToolID As String, callingobject As String) As Boolean
    Dim sSql As String
    Dim bInTrans As Boolean
    
    On Error GoTo err_handler
    DeleteTool = False
    
    RWEB_Open
    cnRweb.BeginTrans
    bInTrans = True
    
    sSql = "DELETE FROM LWD_DATA_ACQUISITION WHERE Tool_ID = " & SqlChar(ToolID)
    cnRweb.Execute sSql
    
'    sSql = "DELETE FROM LESSONS_LEARNT WHERE LLSourceID = " & SqlChar(ToolID)
'    cnRweb.Execute sSql
    
    If callingobject = "CommandButton" Then
        sSql = "DELETE FROM LWD_TOOLS WHERE Tool_ID = " & SqlChar(ToolID)
        cnRweb.Execute sSql
    End If
    
    cnRweb.CommitTrans
    bInTrans = False
    
    DeleteTool = True
    
exit_function:
    RWEB_Close
    Exit Function
  
err_handler:
    If bInTrans Then cnRweb.RollbackTrans
    
    LogError Err.Number, Err.Description, Me.Name & ".DeleteTool"
    Resume exit_function

End Function


Private Function DeleteRun(LWDHeaderID As String) As Boolean
Dim sSql As String
Dim bInTrans As Boolean
    
    On Error GoTo err_handler
    DeleteRun = False
    
   RWEB_Open
   cnRweb.BeginTrans
   bInTrans = True
    
    'Delete Data Acquisition info for all tools in run
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      sSql = "DELETE LWD_DATA_ACQUISITION " _
         & "  FROM (LWD_DATA_ACQUISITION A INNER JOIN LWD_TOOLS T ON A.Tool_Id = T.Tool_Id) " _
         & "  WHERE T.LWDHeader_ID = " & SqlChar(LWDHeaderID)
   Else
      sSql = "DELETE A.* " _
         & "  FROM (LWD_DATA_ACQUISITION A INNER JOIN LWD_TOOLS T ON A.Tool_Id = T.Tool_Id) " _
         & "  WHERE T.LWDHeader_ID = " & SqlChar(LWDHeaderID)
   End If
   cnRweb.Execute sSql
    
'    'Delete Lesson Learned for all tools in run
'   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
'      sSql = "DELETE LESSONS_LEARNT " _
'         & "  FROM (LESSONS_LEARNT LL INNER JOIN LWD_TOOLS T ON LL.LLSourceID = T.Tool_Id) " _
'         & "  WHERE T.LWDHeader_ID = " & SqlChar(LWDHeaderID)
'   Else
'      sSql = "DELETE LL.* " _
'         & "  FROM (LESSONS_LEARNT LL INNER JOIN LWD_TOOLS T ON LL.LLSourceID = T.Tool_Id) " _
'         & "  WHERE T.LWDHeader_ID = " & SqlChar(LWDHeaderID)
'   End If
'   cnRweb.Execute sSql
   
   'Delete all tools in run
   sSql = "DELETE FROM LWD_TOOLS WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
   cnRweb.Execute sSql
   
   'Don't Delete mud data associated with run!!!
   
   'Delete telemetry data for run
   sSql = "DELETE FROM LWD_TELEMETRY WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
   cnRweb.Execute sSql
   
   'Delete time data for run
   sSql = "DELETE FROM LWD_TIME_DATA WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
   cnRweb.Execute sSql
   
   'Delete ops data for run
   sSql = "DELETE FROM LWD_OPS WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
   cnRweb.Execute sSql
   
   'Delete LWD_HOLE_DATA for run
   sSql = "DELETE FROM LWD_HOLE_DATA WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
   cnRweb.Execute sSql
   
   'Delete header record for run
   sSql = "DELETE FROM LWD_HEADER WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
   cnRweb.Execute sSql
   
   cnRweb.CommitTrans
   bInTrans = False
   
   DeleteRun = True
   
exit_function:
   RWEB_Close
   Exit Function
   
err_handler:
   If bInTrans Then cnRweb.RollbackTrans
   
   LogError Err.Number, Err.Description, Me.Name & ".DeleteRun"
   Resume exit_function

End Function

'Private Function isToolsGrid() As Boolean
''//ARS-20120101
''this function will return TRUE value when the shown grid is a grid
''when a TOOLSTRING node was selected
'Dim i As Integer
'    For i = 1 To GridFields.Count
'        If GridFields(i).Name = "LLSourceId" Then
'            isToolsGrid = True
'            Exit Function
'        End If
'    Next
'End Function

Private Function isToolGrid() As Boolean
'//ARS-20120101
'this function will return TRUE value when the shown grid is a grid
'when a specific TOOL was selected (not ToolString grid)
Dim i As Integer
    For i = 1 To GridFields.Count
        If GridFields(i).Name = "Start_Interval" Or GridFields(i).Name = "End_Interval" Then
            isToolGrid = True
            Exit Function
        End If
    Next
End Function

Private Sub dbgData_BeforeUpdate(Cancel As Integer)
    Dim f As CField
    Dim i As Integer
    
'    'Dim F As CField
'    Set F = GridFields(dbgData.Col + 1)
'
''    If Len(F.ParentField) > 0 Then
''
''    ElseIf Len(F.WhereVariable) > 0 Then
''      Select Case F.WhereVariable
''         Case "ServiceCo_Id"
''            If Len(mvarServiceCoID) = 0 Then
''               MsgBox "Please select a service company before adding any tools.", vbInformation
''               Cancel = True
''               Exit Sub
''            End If
''      End Select
''    End If

'    If dbContractorName.Text = "" Then
'          MsgBox "Please select a service company before adding any tools.", vbOKOnly
'          dbContractorName.SetFocus
'          Cancel = True
'          Exit Sub
'    End If
        
    For i = 1 To GridFields.Count
        Set f = GridFields(i)
        If Not f.Name = "LWDClassId" And Not f.Name = "LWDSubClassId" Then
            If Not f.AllowBlank And Len(dbgData.Columns(i - 1).Value) = 0 Then
                MsgBox "Please enter a value for " & f.Caption, vbInformation
                Cancel = True
                Exit Sub
            End If
        End If
        
    Next i


'//ARS-20120101, moved from BeforeColUpdate
Dim dStart As Double
Dim dEnd As Double
Dim sName As String
Dim ColIndex As Integer

On Error GoTo err_handler

''    'Check that the value is a valid value to put into the database
''    If Not ValidValue(rs_Details(GridFields(ColIndex + 1).Name).Type, dbgData.Columns(ColIndex).value) Then
''        MsgBox GridFields(ColIndex + 1).Caption & " must be a valid value.", vbOKOnly
''        Cancel = True
''    End If
    
'    sName = GridFields(ColIndex + 1).Name
'    If sName = "Start_Interval" Or sName = "End_Interval" Then
    If isToolGrid Then
        dStart = 0
        dEnd = 0
        
        
        
'        If dbgData.Columns(GridFields("Start_Interval").ColIndex).value = vbEmpty Then
'            MsgBox "Please fill Start Depth.", vbOKOnly
'            Cancel = True
'            Exit Sub
'        End If
        
'        If dbgData.Columns(GridFields("End_Interval").ColIndex).value = vbEmpty Then
'            MsgBox "Please fill End Depth.", vbOKOnly
'            Cancel = True
'            Exit Sub
'        End If
        
'        If IsNumeric(dbgData.Columns(GridFields("Start_Interval").ColIndex).value) Then
'            dStart = CDbl(dbgData.Columns(GridFields("Start_Interval").ColIndex).value)
'        End If
'
'        If IsNumeric(dbgData.Columns(GridFields("End_Interval").ColIndex).value) Then
'            dEnd = CDbl(dbgData.Columns(GridFields("End_Interval").ColIndex).value)
'        End If
                
        
'        If (dStart >= dEnd) Then    '//ARS-20111222
'            MsgBox "Start Depth must be less than End Depth.", vbOKOnly
'            Cancel = True
'            Exit Sub
'        End If
                
                
        'extra checks for special cases
'        If GridFields(ColIndex + 1).Name = "Start_Interval" Then
'            'Check valid value entered (must be < to end interval)
'            If (dStart >= dEnd) And Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) >= 0 Then    '//ARS-20111222
'            'If (dStart >= dEnd) And Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) > 0 Then
'                MsgBox "Start Depth must be less than End Depth.", vbOKOnly
'                Cancel = True
'                Exit Sub
'            End If
'
'        ElseIf GridFields(ColIndex + 1).Name = "End_Interval" Then
'            'Check valid value entered (must be >= to start interval)
''            If (dEnd <= dStart) And (Len(dbgData.Columns(GridFields("Start_Interval").ColIndex).Value) > 0) And (Len(dbgData.Columns(GridFields("End_Interval").ColIndex).Value) > 0) Then
'            If (dEnd <= dStart) And (Len(dbgData.Columns(GridFields("Start_Interval").ColIndex).value) >= 0) And _
'                (Len(dbgData.Columns(GridFields("End_Interval").ColIndex).value) >= 0) Then
'                MsgBox "End Depth must be greater than Start Depth.", vbOKOnly
'                Cancel = True
'                Exit Sub
'            End If
'        End If
        
'        If dbgData.Columns(GridFields("Start_Interval").ColIndex).value = "" Then
'            dbgData.Columns(GridFields("Start_Interval").ColIndex).value = 0
'        End If
'        If dbgData.Columns(GridFields("End_Interval").ColIndex).value = "" Then
'            dbgData.Columns(GridFields("End_Interval").ColIndex).value = 0
'        End If
        
    End If

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgData_BeforeColUpdate"
    Cancel = True
    Resume exit_sub

End Sub

Private Sub dbgData_ButtonClick(ByVal ColIndex As Integer)
    Dim intCounter As Integer
    Dim intRow As Integer
    Dim rpos As String
    On Error Resume Next
    Select Case GridFields(ColIndex + 1).Properties
        Case C_PROPERTY_LONGTEXT
            dbgData.EditActive = True
    End Select
    If ColIndex = 0 Then
       If Not SaveChangedData Then Exit Sub
       Select Case mvarCurContext
          Case C_NODE_OPERATIONS
            If dbgData.row < rs_Details.RecordCount Then
               If MsgBox("Are you sure you want to Delete the current operation element?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
               intRow = dbgData.Bookmark
               intCounter = 1
               rs_Details.MoveFirst
               While intCounter < intRow
                  rs_Details.MoveNext
                  intCounter = intCounter + 1
               Wend
               On Error Resume Next
               If Not DeleteOps(rs_Details.Fields(0)) Then Exit Sub
            End If
          Case C_NODE_RUN, C_NODE_TOOLS
            If dbgData.row < rs_Details.RecordCount Then
               If MsgBox("Deleting the current Tool will remove all associated acquisition information as well." & vbCrLf & " Are you sure you want to Delete?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
               rpos = IndexFromBookmark(dbgData.RowBookmark(dbgData.row), 0)
               If rpos >= abs_Start Then
                  rs_Details.AbsolutePosition = rpos
                  mvarToolID = rs_Details("Tool_Id").Value
               End If
               intRow = dbgData.Bookmark
               intCounter = 1
               rs_Details.MoveFirst
               While intCounter < intRow
                  rs_Details.MoveNext
                  intCounter = intCounter + 1
               Wend
               
               If Not DeleteTool(rs_Details.Fields(0), TypeName(cmdDelete)) Then Exit Sub
               'SetupTreeView
               UpdateTreeView C_MODE_DELETE, TypeName(dbgData)
               LoadToolInfo
            End If
          
          Case C_NODE_TOOL  'Tool Log Data Acquisition
            If dbgData.row < rs_Details.RecordCount Then
               If MsgBox("Are you sure you want to Delete the current logging record?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
               intRow = dbgData.Bookmark
               intCounter = 1
               rs_Details.MoveFirst
               While intCounter < intRow
                  rs_Details.MoveNext
                  intCounter = intCounter + 1
               Wend
               If Not DeleteAcq(rs_Details.Fields(0)) Then Exit Sub
            End If


       End Select
 
       bNeedRefreshAll = True

    End If
End Sub

Private Function DeleteOps(Ops_ID As String) As Boolean
Dim sSql As String
Dim bInTrans As Boolean
    
    On Error GoTo err_handler
    DeleteOps = False
    
   RWEB_Open
   cnRweb.BeginTrans
   bInTrans = True
    
   sSql = "DELETE LWD_OPS WHERE OPS_ID = " & SqlChar(Ops_ID)
   cnRweb.Execute sSql
    
   cnRweb.CommitTrans
   bInTrans = False
   DoUpdateBatch
   'rs_Details.ActiveConnection = cnRweb
   'rs_Details.Requery
   On Error Resume Next
   'dbgData.Refresh
   'rs_Details.ActiveConnection = Nothing
   DeleteOps = True
   LoadOperationsInfo
   subSummaryTimebyClass "All"
exit_function:
   RWEB_Close
   Exit Function
   
err_handler:
   If bInTrans Then cnRweb.RollbackTrans
   
   LogError Err.Number, Err.Description, Me.Name & ".DeleteOps"
   Resume exit_function

End Function

Private Function DeleteAcq(ToolData_ID As String) As Boolean
Dim sSql As String
Dim bInTrans As Boolean
    
    On Error GoTo err_handler
    DeleteAcq = False
    
   RWEB_Open
   cnRweb.BeginTrans
   bInTrans = True
    
   sSql = "DELETE LWD_DATA_ACQUISITION WHERE ToolData_ID = " & SqlChar(ToolData_ID)
   cnRweb.Execute sSql
    
   cnRweb.CommitTrans
   bInTrans = False
   DoUpdateBatch
   'rs_Details.ActiveConnection = cnRweb
   'rs_Details.Requery
   dbgData.ReBind
   'dbgData.Refresh
   'rs_Details.ActiveConnection = Nothing
   DeleteAcq = True
   LoadAcquisitionInfo
exit_function:
   RWEB_Close
   Exit Function
   
err_handler:
   If bInTrans Then cnRweb.RollbackTrans
   
   LogError Err.Number, Err.Description, Me.Name & ".DeleteAcq"
   Resume exit_function

End Function

Private Sub dbgData_Click()
'Dim Col As TrueOleDBGrid80.Column
'Dim rpos As Long
'
'Exit Sub
'
'    'If GridFields(dbgData.Col + 1).Properties And C_PROPERTY_DATE And bWriteOK And modMain.blnWriteLWD Then
'    If GridFields(dbgData.Col + 1).Properties And C_PROPERTY_DATE And bWriteOK And modMain.blnWriteLWD Then
'
'    dtpDateTime.Visible = False
'    DoEvents
'
'    rpos = IndexFromBookmark(dbgData.FirstRow, 0)
'    If rpos <> -9999 Then
'         On Error Resume Next
'        dbgData.Bookmark = rpos
'        On Error GoTo 0
'    End If
'
'        'Set Col = dbgData.Columns(dbgData.Col)
'        dtpDateTime.Left = dbgData.Splits(0).Columns(dbgData.Col).Left + dbgData.left'90
'        dtpDateTime.Top = dbgData.RowTop(dbgData.row) + dbgData.top'400
'        dtpDateTime.Width = dbgData.Splits(0).Columns(dbgData.Col).Width + (screen.twipsperpixelx*3)40
'        dtpDateTime.Value = dbgData.Splits(0).Columns(dbgData.Col).Value
'         If IsNull(dtpDateTime.Value) Then
'             dtpDateTime.Value = Now()
'             dtpDateTime.Value = Null
'         End If
'        dtpDateTime.Visible = True
'        dtpDateTime.TabIndex = dbgData.TabIndex - 1
'        dtpDateTime.SetFocus
'
'    End If
End Sub


Private Sub dbgData_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim Col As TrueOleDBGrid80.Column
   
    dtpDateTime.Visible = False
    DoEvents
    
    If GridFields(ColIndex + 1).Properties And C_PROPERTY_DATE Then
        
        Set Col = dbgData.Columns(ColIndex)
        dtpDateTime.Left = dbgData.Splits(0).Columns(ColIndex).Left + dbgData.Left '90
        'dtpDateTime.Top = dbgData.RowTop(dbgData.row) + dbgData.Top '400
        dtpDateTime.Width = dbgData.Splits(0).Columns(ColIndex).Width + (Screen.TwipsPerPixelX * 3) '40
        dtpDateTime.Value = dbgData.Splits(0).Columns(ColIndex).Value
         If IsNull(dtpDateTime.Value) Then
               If ColIndex = 3 Then
                  If GridFields(ColIndex).Properties And C_PROPERTY_DATE Then
                     If dbgData.Splits(0).Columns(ColIndex - 1).Value <> "" Then
                        dtpDateTime.Value = dbgData.Splits(0).Columns(ColIndex - 1).Value
                        dtpDateTime.Value = Null
                     Else
                        dtpDateTime.Value = Now()
                        dtpDateTime.Value = Null
                     End If
                  Else
                     dtpDateTime.Value = Now()
                     dtpDateTime.Value = Null
                  End If
               Else
                     
                  If dbgData.Columns(ColIndex + 1).CellValue(dbgData.GetBookmark(-1)) <> "" Then
                     dtpDateTime.Value = dbgData.Columns(ColIndex + 1).CellValue(dbgData.GetBookmark(-1))   'rs.Fields("DateTimeEnd").Value 'dbgData.Splits(0).Columns(ColIndex + 1).Value
                     dtpDateTime.Value = Null
                  Else
                     dtpDateTime.Value = Now()
                     dtpDateTime.Value = Null
                  End If
               End If
         End If
        dtpDateTime.Visible = True
        dtpDateTime.TabIndex = dbgData.TabIndex - 1
        dtpDateTime.SetFocus
        
    End If

'    If dbgData.Columns(ColIndex).DropDown = "ddDataClass" Then
'        ddDataClass.Width = dbgData.Columns(ColIndex).Width
'        ddDataClass.Columns(1).Width = dbgData.Columns(ColIndex).Width
'    End If
    
    If dbgData.Columns(ColIndex).DropDown = "ddDataClass" Then
        ddData.Width = dbgData.Columns(ColIndex).Width
        ddData.Columns(1).Width = dbgData.Columns(ColIndex).Width
    End If
    
'    If dbgData.Columns(ColIndex).DropDown = "ddDataSubClass" Then
'        ddDataSubClass.Width = dbgData.Columns(ColIndex).Width
'        ddDataSubClass.Columns(1).Width = dbgData.Columns(ColIndex).Width
'    End If
End Sub

Private Sub dbgData_ComboSelect(ByVal ColIndex As Integer)
    dbgData.RefetchCol ColIndex
End Sub

Private Sub dbgData_DblClick()
    'If dbgData.Bookmark = 0 Then Exit Sub
If dbgDataChanged Or dbgData.DataChanged Then
   On Error Resume Next
   dbgData.Update
   On Error GoTo 0
End If
'Debug.Print mvarAddNew
    'Open a form if grid column has functionality
    'If GridFields(dbgData.Col+1).Properties And C_PROPERTY_LESSONLOOKUP Then
    'If GridFields(dbgData.Col + 1).Properties And C_PROPERTY_TOOLFAILLOOKUP Then
'    If GridFields(1).Properties And C_PROPERTY_TOOLFAILLOOKUP Then
'        'OpenLessonsLearned dbgData, "Tool Failure", dbgData.Columns(GridFields("LU_Tool_ID").ColIndex).Text
'        OpenLessonsLearned dbgData, "Tool Failure", dbgData.Columns(GridFields("LU_Tool_ID").ColIndex).Text
'    End If
End Sub

Private Sub OpenDocumentLinks()
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Document Links...")

    Set frm = New frmDocLinks

    'rpos = IndexFromBookmark(dbgData.GetBookmark(0), 0)
    rpos = IndexFromBookmark(dbgOverview.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Details.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = mvarHoleID
        frm.EditMode = 1
        
        frm.SourceKeyId = rs_Details.Fields(0).Value
        frm.SourceTableName = rs_Details.Fields(0).Properties("BASETABLENAME").Value

        frm.SourceTitle = "LWD Run"
        'frm.SourceItem = dbgData.Columns(GridFields("RunNo").ColIndex).Text
        frm.SourceItem = dbgOverview.Columns(GridFields("RunNo").ColIndex).Text

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents

'       SetupGridRecordSet , rs_Details.Fields("LWDHEader_ID").Value
        SetupGridRecordSet , rs_Details.Fields("LWDHeader_ID").Value, , rs_Details.Properties("Unique Table").Value, dbgOverview
    
    End If
  

exit_sub:
    
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".OpenDocumentLinks"
    Resume exit_sub

End Sub


Private Sub OpenLessonsLearned(Grd As TrueOleDBGrid80.TDBGrid, SourceTitle As String, SourceItem As String)
    'Lessons Learned Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    If mvarCurContext = C_ROOT_NODE Then
        ShowStatus ("Loading Lessons Learned...")
    Else
        ShowStatus ("Loading Tool Failures...")
    End If
    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(Grd.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Details.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = mvarHoleID
        frm.EditMode = 1
        
        frm.SourceKeyId = rs_Details.Fields(0).Value 'unique ID for rs_Details
        frm.SourceTableName = rs_Details.Fields(0).Properties("BASETABLENAME").Value

        frm.SourceTitle = SourceTitle
        frm.SourceItem = SourceItem

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
      If mvarCurContext = C_ROOT_NODE Then
'          SetupGridRecordSet , rs_Details.Fields("LWDHEader_ID").Value
          SetupGridRecordSet , rs_Details.Fields("LWDHEader_ID").Value, , rs_Details.Properties("Unique Table").Value, dbgOverview
      Else
          SetupGridRecordSet , rs_Details.Fields("Tool_ID").Value, , rs_Details.Properties("Unique Table").Value
      End If
    
    End If
  

exit_sub:
    
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".OpenLessonsLearned"
    Resume exit_sub

End Sub

'Private Sub SetupGridRecordSet(Optional sSql As String = "", Optional RecordId As String = "", Optional ForceGridRebuild As Boolean = False, Optional UniqueTable As String = "", Optional Grd As TrueOleDBGrid80.TDBGrid = Nothing)
'    Dim fld As ADODB.Field
'    Dim F As CField
'    Dim intCounter As Integer
'    'On Error GoTo err_handler
'    If Grd Is Nothing Then Set Grd = dbgData
'
'    If sSql = "" Then sSql = rs_Details.Source
'
'    'Remove COlumns From grid if required
'    If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Or ForceGridRebuild Then
'        While Grd.Columns.Count > 0
'            Grd.Columns.Remove 0
'        Wend
'    End If
'
'    'Build up recordsets
'    Set rs_Details = Nothing
'    Set rs_Details = New ADODB.Recordset
'    rs_Details.CursorLocation = adUseClient
'    RWEB_Open
'    rs_Details.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    If Len(UniqueTable) = 0 Then
'        rs_Details.Properties("Update Criteria") = adCriteriaKey
'    Else
'        rs_Details.Properties("Unique Table") = UniqueTable
'    End If
'    Set rs_Details.ActiveConnection = Nothing
'    RWEB_Close
'
'    'UOM clone  - for displaying initial values in grid only
'    Set rs = New ADODB.Recordset
'    RWEB_Open
'    rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    'rs.Properties("Update Criteria") = adCriteriaKey
'    '''rs.Properties("Unique Table") = "LWD_TOOLS"
'    If Len(UniqueTable) = 0 Then
'        rs.Properties("Update Criteria") = adCriteriaKey
'    Else
'        rs.Properties("Unique Table") = UniqueTable
'    End If
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
'
'    'Go through displaying recordset and convert all necessary data
'    While Not rs.EOF
'        For Each F In GridFields
'            If F.Properties And C_PROPERTY_UOM Then
'                Set fld = rs.fields(F.Name)
'                rs.fields(F.Name).value = cu.getX(fld.Properties("BASETABLENAME").value, fld.Name, fld.value)
'            End If
'        Next
'        rs.MoveNext
'    Wend
'
'   If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Or ForceGridRebuild Then
'        SetupGridColumns Grd.Columns, GridFields, rs_Details, rsddDataClass, ddDataClass, cu
'    End If
'
''    'Display tool information in grid
''    If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Or ForceGridRebuild Then
''        SetupGridLWDColumns Grd.Columns, GridFields, rs_Details, rsddDataClass, rsddDataSubClass, ddDataClass, ddDataSubClass, cu
''    End If
'
'    MaxRow = rs_Details.RecordCount
'    MaxCol = GridFields.Count
'
'    Grd.ApproxCount = MaxRow
'    Grd.ReBind
'
'    If MaxRow > 0 And Not mvarLoading Then
'        If RecordId <> "" Then
'            rs_Details.MoveFirst
'            rs_Details.Find rs_Details(0).Name & " = " & SqlChar(RecordId)
'            If rs_Details.EOF Then rs_Details.MoveLast
'        Else
'            rs_Details.MoveLast
'        End If
'        Grd.Bookmark = MakeBookmark(rs_Details.AbsolutePosition)
'    End If
'
'exit_sub:
'    Set Grd = Nothing
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
'    Resume exit_sub
'
'End Sub

Private Sub SetupGridRecordSet(Optional sSql As String = "", Optional RecordId As String = "", Optional ForceGridRebuild As Boolean = False, Optional UniqueTable As String = "", Optional Grd As TrueOleDBGrid80.TDBGrid = Nothing)
    Dim fld As ADODB.Field
    Dim f As CField
    Dim intCounter As Integer
    'On Error GoTo err_handler
    If Grd Is Nothing Then Set Grd = dbgData
    
    If sSql = "" Then sSql = rs_Details.Source
    
    'Remove COlumns From grid if required
    If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Or ForceGridRebuild Then
        While Grd.Columns.Count > 0
            Grd.Columns.Remove 0
        Wend
    End If
    
    'Build up recordsets
    Set rs_Details = Nothing
    Set rs_Details = New ADODB.Recordset
    rs_Details.CursorLocation = adUseClient
    RWEB_Open
    rs_Details.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    If Len(UniqueTable) = 0 Then
        rs_Details.Properties("Update Criteria") = adCriteriaKey
    Else
        rs_Details.Properties("Unique Table") = UniqueTable
    End If
    Set rs_Details.ActiveConnection = Nothing
    RWEB_Close
            
    'UOM clone  - for displaying initial values in grid only
    Set rs = New ADODB.Recordset
    RWEB_Open
    rs.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    'rs.Properties("Update Criteria") = adCriteriaKey
    '''rs.Properties("Unique Table") = "LWD_TOOLS"
    If Len(UniqueTable) = 0 Then
        rs.Properties("Update Criteria") = adCriteriaKey
    Else
        rs.Properties("Unique Table") = UniqueTable
    End If
    Set rs.ActiveConnection = Nothing
    RWEB_Close
        
    'Go through displaying recordset and convert all necessary data
    While Not rs.EOF
        For Each f In GridFields
            If f.Properties And C_PROPERTY_UOM Then
                Set fld = rs.Fields(f.Name)
                rs.Fields(f.Name).Value = cu.getX(fld.Properties("BASETABLENAME").Value, fld.Name, fld.Value)
            End If
        Next
        rs.MoveNext
    Wend

    'Display tool information in grid
    If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Or ForceGridRebuild Then
        SetupGridColumns Grd.Columns, GridFields, rs_Details, rsddDataClass, ddData, cu
    End If

    MaxRow = rs_Details.RecordCount
    MaxCol = GridFields.Count

    Grd.ApproxCount = MaxRow
    Grd.ReBind

    If MaxRow > 0 And Not mvarLoading Then
        If RecordId <> "" Then
            rs_Details.MoveFirst
            rs_Details.Find rs_Details(0).Name & " = " & SqlChar(RecordId)
            If rs_Details.EOF Then rs_Details.MoveLast
        Else
            rs_Details.MoveLast
        End If
        Grd.Bookmark = MakeBookmark(rs_Details.AbsolutePosition)
    End If
    
exit_sub:
    Set Grd = Nothing
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
    
End Sub

Private Sub dbgData_Error(ByVal DataError As Integer, Response As Integer)
    If DataError = 16389 Or DataError = 3662 Or DataError = 3617 Or DataError = 3619 Then
        Response = 0  'data error generated by cancel delete
    Else
        MsgBox "Error from True DBGrid: " & dbgData.ErrorText
        Response = 0
    End If

End Sub

Private Sub dbgData_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim rpos As Long
    
    On Error GoTo err_handler
   
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Details.AbsolutePosition = rpos
        
'        If GridFields(Col + 1).Properties And C_PROPERTY_TOOLFAILLOOKUP Then
'            If Not IsNull(rs_Details.fields("LLSourceID").value) Then
'                CellStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("ToolFailure").Picture
'                CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
'                CellStyle.TransparentForegroundPicture = False
'            End If
'        End If
        If GridFields(Col + 1).Properties And C_PROPERTY_UOM Then
            If Not IsNull(rs_Details.Fields("Interval_Logged").Value) Then
                If IsNumeric(rs_Details.Fields("Interval_Logged").Value) Then
                   If (rs_Details.Fields("Interval_Logged").Value < 0) Then
                      CellStyle.ForeColor = vbRed
                   Else
                      CellStyle.ForeColor = vbBlack
                   End If
                Else
                   CellStyle.ForeColor = vbBlack
                End If
            End If
        End If
        '20151019 - Erwin
        'Add column button Delete , show image
        If GridFields(Col + 1).Properties And C_PROPERTY_BUTTON Then
            CellStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("imgDelete").Picture
            CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
            CellStyle.BorderSize = 0
            CellStyle.TransparentForegroundPicture = False
        End If
    End If

exit_sub:
    Exit Sub
    
err_handler:
    Resume exit_sub
    
End Sub

Private Sub dbgData1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim rpos As Long
    
    On Error GoTo err_handler
   
    rpos = IndexFromBookmark(Bookmark, 0)
   
exit_sub:
    Exit Sub
    
err_handler:
    Resume exit_sub
   
End Sub

'20151012 - Erwin
'Add button Esc at grid
Private Sub dbgData_KeyPress(KeyAscii As Integer)
   If KeyAscii = 27 Then
      If bNewRow = True Then
         If mvarCurDataGridContext = C_NODE_RUN Then
            mvarCurDataGridContext = C_NODE_RUN_NEW
            dbgData.DataChanged = False
            mvarCurDataGridContext = C_NODE_RUN
         End If
         If mvarCurDataGridContext = C_NODE_TOOLS Then
            mvarCurDataGridContext = C_NODE_TOOLS_NEW
            dbgData.DataChanged = False
            mvarCurDataGridContext = C_NODE_TOOLS
         End If
         If mvarCurDataGridContext = C_NODE_TOOL Then
            mvarCurDataGridContext = C_NODE_TOOL_NEW
            dbgData.DataChanged = False
            mvarCurDataGridContext = C_NODE_TOOL
         End If
         If mvarCurDataGridContext = C_NODE_OPERATIONS Then
            mvarCurDataGridContext = C_NODE_OPERATIONS_NEW
            dbgData.DataChanged = False
            mvarCurDataGridContext = C_NODE_OPERATIONS
         End If
      End If
   End If
End Sub

Private Sub dbgData_LostFocus()
    
    DoEvents
    
    If dbgData.DataChanged Then
        On Error Resume Next
        If Not bInTimePicker Then
            dbgData.Update
            If Err.Number <> 0 Then
                dbgData.SetFocus
            End If
        End If
    End If
    bInTimePicker = False
End Sub

Private Sub dbgData_OnAddNew()
        Dim rpos As Long
        Dim Start_Depth As Double
        
        Select Case mvarCurDataGridContext
            Case C_NODE_TOOL

                rpos = MaxRow
                If rpos >= abs_Start Then
                    rs_Details.MoveLast
                    
                    If Not IsNull(rs_Details.Fields("End_Interval").Value) Then
                        Start_Depth = IIf(Len(rs_Details.Fields("End_Interval").Value) = 0, 0, CDbl(rs_Details.Fields("End_Interval").Value))
                        If Start_Depth > 0 Then
                            Start_Depth = cu.getX("LWD_DATA_ACQUISITION", "End_Interval", Start_Depth)
                            dbgData.Columns(GridFields("Start_Interval").ColIndex).Value = Start_Depth
                            '20151012 - Erwin
                            'Insert End Interval
                            'dbgData.Columns(GridFields("End_Interval").ColIndex).value = Start_Depth + 1
                            'dbgData.Columns(GridFields("Interval_Logged").ColIndex).value = 1
                        End If
                    End If
                End If
                
        End Select
        bNewRow = True

End Sub

'Private Sub dbgData_OwnerDrawCell(ByVal hDC As Long, ByVal Bookmark As Variant, ByVal Split As Integer, ByVal Col As Integer, ByVal Left As Integer, ByVal Top As Integer, ByVal Right As Integer, ByVal Bottom As Integer, Done As Integer)
'Dim BackBrush As Long
'Dim BackRegion As Long
'
'   BackBrush = CreateSolidBrush(&HC0C0C0) 'vbBlack)
'
'   BackRegion = CreateRectRgn(Left, Top, Right, Bottom)
'   FillRgn hDC, BackRegion, BackBrush
'   DeleteObject BackRegion
'
'   DeleteObject BackBrush
'   Done = True
'End Sub

Private Sub dbgData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    Dim Col As TrueOleDBGrid80.Column
    Dim ColIndex As Long
    
Dim orpos As Long

    On Error GoTo err_handler
    
    
    If rs_Details Is Nothing Then GoTo exit_sub

   dtpDateTime.Visible = False
   DoEvents
       
    
    ColIndex = dbgData.Col
    If ColIndex >= 0 Then
       
       Set Col = dbgData.Columns(ColIndex)
       
       If GridFields(ColIndex + 1).Properties And C_PROPERTY_DATE And bWriteOK And modMain.blnWriteLWD Then
    
         'If dbgData.DataChanged Then
         '   On Error GoTo exit_sub
         '   dbgData.Update
         'End If
         'dbgData.Text
         
If LastRow <> dbgData.row Then
    rpos = IndexFromBookmark(dbgData.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Details.AbsolutePosition = rpos
        rs.AbsolutePosition = rpos
    End If
End If
           Set Col = dbgData.Columns(ColIndex)
           dtpDateTime.Left = dbgData.Splits(0).Columns(ColIndex).Left + dbgData.Left '90
           dtpDateTime.Top = dbgData.RowTop(dbgData.row) + dbgData.Top '400
           dtpDateTime.Width = dbgData.Splits(0).Columns(ColIndex).Width + (Screen.TwipsPerPixelX * 3) '40
           dtpDateTime.Value = dbgData.Splits(0).Columns(ColIndex).Value
           If IsNull(dtpDateTime.Value) Then
               If ColIndex = 4 Then  '3
                  If GridFields(ColIndex).Properties And C_PROPERTY_DATE Then
                     If dbgData.Splits(0).Columns(ColIndex - 1).Value <> "" Then
                        dtpDateTime.Value = dbgData.Splits(0).Columns(ColIndex - 1).Value
                        dtpDateTime.Value = Null
                     Else
                        dtpDateTime.Value = Now()
                        dtpDateTime.Value = Null
                     End If
                  Else
                     dtpDateTime.Value = Now()
                     dtpDateTime.Value = Null
                  End If
               Else
                  ' Ada bug disini saat isi grid operation saat tidak ada row, langsung isi start date
                  On Error Resume Next
                  If dbgData.Columns(ColIndex + 1).CellValue(dbgData.GetBookmark(-1)) <> "" Then
                     dtpDateTime.Value = dbgData.Columns(ColIndex + 1).CellValue(dbgData.GetBookmark(-1))   'rs.Fields("DateTimeEnd").Value 'dbgData.Splits(0).Columns(ColIndex + 1).Value
                     dtpDateTime.Value = Null
                  Else
                     dtpDateTime.Value = Now()
                     dtpDateTime.Value = Null
                  End If
               End If
           End If
           
           dtpDateTime.Visible = True
           dtpDateTime.TabIndex = dbgData.TabIndex - 1
           dtpDateTime.SetFocus
   
       End If
    End If
    
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgData_RowColChange"
    Resume exit_sub
Resume
End Sub

Private Function DeleteRow(Bookmark As Variant) As Boolean
    ' DeleteRow is called to logically delete a record
    ' (row) from the array.  The row to be deleted is
    ' given by the Bookmark parameter.
    Dim lErr As Long
    Dim sErr As String

    On Error GoTo err_handler

    Dim i As Long, index As Long
    Dim j As Integer

    ' Figure out which row index the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    
    rs_Details.AbsolutePosition = index
    rs.AbsolutePosition = index
    
    'Get tool_id to delete from treeview
    Select Case mvarCurDataGridContext
        Case C_NODE_RUN, C_NODE_TOOLS
            mvarToolID = rs_Details.Fields("Tool_ID").Value
    End Select
    
    rs_Details.Delete
    rs.Delete
    
    dbgDataChanged = True
    DoUpdateBatch

    DeleteRow = True
    
    ' Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
    
    ' Calibrate scroll bars based on new dataset size
    dbgData.ApproxCount = MaxRow
    
exit_function:
    Set rs_Details.ActiveConnection = Nothing
    Exit Function
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    LogError lErr, sErr, Me.Name & ".DeleteRow"
    Resume exit_function
  
End Function


Private Function GetNewBookmark() As Variant

    ' GetNewBookmark is called when we need to create a
    ' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

    ' Since the grid row index of the last record is
    ' (MaxRow), the next available index for the row
    ' to be added is (MaxRow+1), so create a bookmark for
    ' the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    ' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
    ' Calibrate the scroll bars based on the new dataset
    ' size.
    mvarAddNew = True
    dbgData.ApproxCount = MaxRow
    dbgDataChanged = True
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function
      
End Function


Private Sub dbgData_Scroll(Cancel As Integer)
    dtpDateTime.Visible = False
    DoEvents
End Sub


Private Sub dbgData_SelChange(Cancel As Integer)
    Dim rpos As Long
      
    On Error GoTo err_handler
      
    If rs_Details Is Nothing Then GoTo exit_sub
    
    dbgData.SetFocus
    rpos = IndexFromBookmark(dbgData.GetBookmark(0), 0)
      
    If rpos >= abs_Start Then
        rs_Details.AbsolutePosition = rpos
        rs.AbsolutePosition = rpos
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgData_SelChange"
    Resume exit_sub
             
    End Sub

Private Sub dbgData_UnboundAddData(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, NewRowBookmark As Variant)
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
    Dim i As Integer
    Dim non_null As Integer
    Dim icount As Integer
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

'   Loop over all the columns of the row, storing
'   non-Null values

   icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.Value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            'NewVal = dbgPressures.Columns(i).DefaultValue
       Else
      '   Now store the new values.
          If Not StoreUserData(NewRowBookmark, i, NewVal) Then
          ' Storage of the data has failed.  Delete the
          ' added row using a function, DeleteRow, which
          ' takes a bookmark as an argument.  Also,
          ' indicate that the update has failed by setting
          ' RowCount to 0.
            DeleteRow NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          Else
            icount = icount + 1
          End If
       End If
    Next i
  
   If icount > 0 Then
      rs_Details.Update
      rs.Update
      dbgDataChanged = True
      DoUpdateBatch
   End If
   

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgData_UnboundAddData"
  Resume exit_sub
  

End Sub

Private Sub dbgData_UnboundDeleteRow(Bookmark As Variant)
    ' UnboundDeleteRow is fired when the user deletes an
    ' existing row in the Unbound grid.  This event alerts
    ' the user that the program must delete the row
    ' specified by the Bookmark parameter from the dataset.
    ' Here, an auxiliary function (DeleteRow) is used to do
    ' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null


End Sub

Private Sub dbgData_UnboundReadDataEx(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer
    Dim j As Integer
    Dim RowsFetched As Integer
    Dim i As Long
    Dim NewPosition As Long
    Dim Bookmark As Variant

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
            RowBuf.Value(i, j) = GetUserData(Bookmark, _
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
      dbgData.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgData_UnboundReadDataEx"
  Resume exit_sub


End Sub

Private Sub dbgData_UnboundWriteData(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, WriteLocation As Variant)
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
    
    Dim i As Integer
    Dim iColsUpdated As Integer
    Dim oStyle As TrueOleDBGrid80.Style
    
    On Error GoTo err_handler
    
    ' Loop over all the columns of the row, storing
    ' all values
    iColsUpdated = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.Value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, _
                RowBuf.Value(0, i)) _
            Then
                ' Tell the grid the update failed, so exit the event.
                RowBuf.RowCount = 0
                Exit Sub
            Else
                iColsUpdated = iColsUpdated + 1
            End If
        End If
    Next i
    
    If iColsUpdated > 0 Then
        rs_Details.Update
        rs.Update
        dbgDataChanged = True
        
        'DoUpdateBatch???
        'dbgPressures.RefreshRow WriteLocation???
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgPressures_UnboundWriteData"
  Resume Next 'exit_sub
      

End Sub


Private Sub dbgOverview_DblClick()
    
    If GridFields(dbgOverview.Col + 1).Properties And C_PROPERTY_LESSONLOOKUP Then
        OpenLessonsLearned dbgOverview, "LWD Run", dbgOverview.Columns(GridFields("RunNo").ColIndex).Text
    ElseIf GridFields(dbgOverview.Col + 1).Properties And C_PROPERTY_DOCLOOKUP Then
        OpenDocumentLinks
    End If

End Sub

Private Sub dbgOverview_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim rpos As Long
    
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Details.AbsolutePosition = rpos
        
'        If GridFields(Col + 1).Properties And C_PROPERTY_LESSONLOOKUP Then
'            If Not IsNull(rs_Details.fields("LLSourceID").value) Then
'                CellStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Lesson").Picture
'                CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
'                CellStyle.TransparentForegroundPicture = True
'            End If
'        End If
    
        If GridFields(Col + 1).Properties And C_PROPERTY_DOCLOOKUP Then
            If Not IsNull(rs_Details.Fields("SourceID").Value) Then
                CellStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Document").Picture
                CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
                CellStyle.TransparentForegroundPicture = True
            End If
        End If
    
    End If


End Sub

Private Sub dbgOverview_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
   If dbgOverview.Columns.Count > 0 Then
      If Not IsNull(dbgOverview.Columns(0).Value) Then
         mvarLWDHeaderID = dbgOverview.Columns(0).Value
      End If
   End If
End Sub

Private Sub dbgOverview_UnboundReadDataEx(ByVal RowBuf As TrueOleDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer
    Dim j As Integer
    Dim RowsFetched As Integer
    Dim i As Long
    Dim NewPosition As Long
    Dim Bookmark As Variant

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
            RowBuf.Value(i, j) = GetUserData(Bookmark, _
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
    If NewPosition >= 0 Then ApproximatePosition = NewPosition
    dbgOverview.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgOverview_UnboundReadDataEx"
  Resume exit_sub



End Sub

'Private Sub ddDataClass_DropDownClose()
''   'Dim F As CField
''   Dim rs_dropdownLWDClass  As ADODB.Recordset
''   Dim sSql As String
''
''
''
''   'Set F = GridFields(dbgData.Col + 1)
''
''   'Dim a As String
''   'a = ddDataClass.Columns(0).value
''
''   With dbgOverview.Columns
'''      .DropDown = ddDataSubClass.Name
'''      .DropDownList = True
'''      .Button = True
''
''      Set rs_dropdownLWDClass = Nothing
''      Set rs_dropdownLWDClass = New ADODB.Recordset
''      RWEB_Open
''      sSql = "SELECT LWDSubClassId, LWDSubClassDescription, LWDClassId FROM LU_LWDSubClass Where  LWDClassId = '" & ddDataClass.Columns(0).value & "'"
''      rs_dropdownLWDClass.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
''      rs_dropdownLWDClass.Properties("Update Criteria") = adCriteriaKey
''      Set rs_dropdownLWDClass.ActiveConnection = Nothing
''      RWEB_Close
''
''      'ddDataSubClass.Width = .Width
''      ddDataSubClass.Columns(0).Caption = rs_dropdownLWDClass.fields(0).Name
''      ddDataSubClass.Columns(0).DataField = rs_dropdownLWDClass.fields(0).Name
''      ddDataSubClass.Columns(0).Visible = False
''      ddDataSubClass.Columns(1).Caption = rs_dropdownLWDClass.fields(1).Name
''      ddDataSubClass.Columns(1).DataField = rs_dropdownLWDClass.fields(1).Name
''      ddDataSubClass.Columns(1).Visible = True
''      'ddDataSubClass.Columns(1).Width = .Width
''
''
''      Set ddDataSubClass.dataSource = rs_dropdownLWDClass
''   End With
''
''
'
'End Sub

'Private Sub ddData_DropDownOpen()
'    Dim F As CField
'
'    Set F = GridFields(dbgData.Col + 1)
'
'
'    'If Based on a parent column in grid
'    If Len(F.ParentField) > 0 Then
'        If Trim$(dbgData.Columns(GridFields(F.ParentField).ColIndex).value) <> "" Then
'            rsddData.Filter = F.ParentField & " = " & SqlChar(dbgData.Columns(GridFields(F.ParentField).ColIndex).value)
'        Else
'            rsddData.Filter = F.ParentField & " = '{00000000-0000-0000-0000-000000000000}'"
'            'rsddData.Filter = "True = False"
'        End If
'    'If based on where from somewhere else
'    ElseIf Len(F.WhereVariable) > 0 Then
'
'        Select Case F.WhereVariable
'            'Tools info context of grid (can only select a tool that belongs to the current service company)
'
'            Case "ServiceCo_Id"
'                If Len(mvarServiceCoID) = 0 Then
'                    rsddData.Filter = F.WhereVariable & " = '{00000000-0000-0000-0000-000000000000}'"   '//ARS-20111227 so the dropdown will not shown any data if the Service Co field was empty
'                    MsgBox "Please select a service company before adding any tools.", vbInformation
'                    dbgData.DataChanged = False
'                    dbContractorName.SetFocus
'                    Exit Sub
'                End If
'                rsddData.Filter = F.WhereVariable & " = " & SqlChar(mvarServiceCoID)
'                If rsddData.RecordCount = 0 Then
'                    MsgBox "There are no tool specifications defined for the current service company.", vbInformation
'                    dbgData.DataChanged = False
'                End If
'        End Select
'
'    End If
'End Sub

Private Sub ddData_DropDownOpen()
    Dim f As CField

    Set f = GridFields(dbgData.Col + 1)


    'If Based on a parent column in grid
    If Len(f.ParentField) > 0 Then
        If Trim$(dbgData.Columns(GridFields(f.ParentField).ColIndex).Value) <> "" Then
            rsddDataClass.Filter = f.ParentField & " = " & SqlChar(dbgData.Columns(GridFields(f.ParentField).ColIndex).Value)
        Else
            rsddDataClass.Filter = f.ParentField & " = '{00000000-0000-0000-0000-000000000000}'"
            'rsddData.Filter = "True = False"
        End If
   End If
End Sub


'Private Sub ddDataClass_DropDownOpen()
'   Dim F As CField
'
'    Set F = GridFields(dbgData.Col + 1)
'    'If based on where from somewhere else
'    If Len(F.WhereVariable) > 0 Then
'        Select Case F.WhereVariable
'            'Tools info context of grid (can only select a tool that belongs to the current service company)
'
'            Case "LWDClassId"
'                If Len(dbgData.Columns(dbgData.Col - 1).value) = 0 Then
'                    rsddDataSubClass.Filter = F.WhereVariable & " = '{00000000-0000-0000-0000-000000000000}'"   '//ARS-20111227 so the dropdown will not shown any data if the Service Co field was empty
'                    MsgBox "Please select a LWD class tools.", vbInformation
'                    dbgData.DataChanged = False
'                    Exit Sub
'                End If
'                rsddDataSubClass.Filter = F.WhereVariable & " = " & SqlChar(dbgData.Columns(dbgData.Col - 1).value)
'                If rsddDataSubClass.RecordCount = 0 Then
'                    MsgBox "There are no LWD sub class tool defined.", vbInformation
'                    dbgData.DataChanged = False
'                End If
'        End Select
'
'    End If
'End Sub



'Private Sub ddDataSubClass_DropDownOpen()
'   Dim F As CField
'
'    Set F = GridFields(dbgData.Col + 1)
'    'If based on where from somewhere else
'    If Len(F.WhereVariable) > 0 Then
'        Select Case F.WhereVariable
'            'Tools info context of grid (can only select a tool that belongs to the current service company)
'
'            Case "LWDClassId"
'                If Len(dbgData.Columns(dbgData.Col - 1).value) = 0 Then
'                    rsddDataSubClass.Filter = F.WhereVariable & " = '{00000000-0000-0000-0000-000000000000}'"   '//ARS-20111227 so the dropdown will not shown any data if the Service Co field was empty
'                    MsgBox "Please select a LWD class tools.", vbInformation
'                    dbgData.DataChanged = False
'                    Exit Sub
'                End If
'                rsddDataSubClass.Filter = F.WhereVariable & " = " & SqlChar(dbgData.Columns(dbgData.Col - 1).value)
'                If rsddDataSubClass.RecordCount = 0 Then
'                    MsgBox "There are no LWD sub class tool defined.", vbInformation
'                    dbgData.DataChanged = False
'                End If
'        End Select
'
'    End If
'End Sub

Private Sub dtpDateTime_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    'dtpDateTime.DataChanged = True
End Sub

Private Sub dtpDateTime_Change()
'    dtpDateTime.DataChanged = True
    If Not IsNull(dtpDateTime.Value) Then
        dbgData.Splits(0).Columns(dbgData.Col).Value = Format(dtpDateTime.Value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
    Else
        On Error Resume Next
        dbgData.Splits(0).Columns(dbgData.Col).Value = ""
        On Error GoTo 0
    End If
    dtpDateTime.DataChanged = False
End Sub

Private Sub dtpDateTime_Click()
    'dtpDateTime.DataChanged = True
End Sub

Private Sub dtpDateTime_CloseUp()
    dtpDateTime.DataChanged = True
    If Not IsNull(dtpDateTime.Value) Then
        dbgData.Splits(0).Columns(dbgData.Col).Value = Format(dtpDateTime.Value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
    Else
        On Error Resume Next
        dbgData.Splits(0).Columns(dbgData.Col).Value = ""
        On Error GoTo 0
    End If
    dtpDateTime.Visible = False
    DoEvents
End Sub

Private Sub dtpDateTime_DropDown()
'MsgBox ""
End Sub

Private Sub dtpDateTime_GotFocus()
    bInTimePicker = True
End Sub

Private Sub dtpDateTime_KeyDown(KeyCode As Integer, Shift As Integer)
    'dtpDateTime.DataChanged = True

End Sub

Private Sub dtpDateTime_KeyPress(KeyAscii As Integer)
    dtpDateTime.DataChanged = True

End Sub

Private Sub dtpDateTime_KeyUp(KeyCode As Integer, Shift As Integer)
'    dtpDateTime.DataChanged = True
End Sub

Private Sub dtpDateTime_LostFocus()
    dtpDateTime.Visible = False
    DoEvents
End Sub

Private Sub dtpDateTime_Validate(Cancel As Boolean)
    If Not dtpDateTime.DataChanged Then Exit Sub
    If Not IsNull(dtpDateTime.Value) Then
        dbgData.Splits(0).Columns(dbgData.Col).Value = Format(dtpDateTime.Value, "dd-Mmm-yyyy HH:mm") ' AM/PM")
    Else
        On Error Resume Next
        dbgData.Splits(0).Columns(dbgData.Col).Value = ""
        On Error GoTo 0
    End If
    dtpDateTime.DataChanged = False
    dtpDateTime.Visible = False
    DoEvents
End Sub

Private Sub dtpDateTimeIn_Change()
    cmdSaveTime.Enabled = True
    dtpDateTimeIn.DataChanged = True
    '20151013 - Erwin
    dtpDateTimeOut.Value = dtpDateTimeIn.Value
End Sub

Private Sub dtpDateTimeIn_Click()
    cmdSaveTime.Enabled = True
    dtpDateTimeIn.DataChanged = True
End Sub

Private Sub dtpDateTimeOut_Change()
    cmdSaveTime.Enabled = True
    dtpDateTimeOut.DataChanged = True
End Sub

Private Sub dtpDateTimeOut_Click()
    cmdSaveTime.Enabled = True
    dtpDateTimeOut.DataChanged = True
End Sub

Private Sub dtpServiceDate_Change()
    cmdSaveHeader.Enabled = True
    dtpServiceDate.DataChanged = True
End Sub

Private Sub Form_Click()
    dbBitRun.Visible = False
End Sub

Private Sub Form_Initialize()
    Set mvarLWDCurNode = Nothing
    Set mvarDetailsCurNode = Nothing
    Dim sSql As String
    
    dbgDataChanged = False
    mvarCurRunNo = 0
    mvarLWDHeaderID = ""
    mvarMode = C_MODE_EDIT
    bKeepOpen = True
    mvarSaving = False
    
    ReDim MeasTypeArr(0)
    ReDim TelTypeArr(0)
    
    isFirstLoad = True
    
    Set rs_class = Nothing
    Set rs_class = New ADODB.Recordset
    RWEB_Open
    sSql = "Select A.Class_ID, A.Class_Name from LU_LWD_CLASS A "
    rs_class.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_class.ActiveConnection = Nothing
    RWEB_Close
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'MsgBox ""
End Sub

Private Function checkOptionNode(ByVal N As Node) As Boolean
    Dim dblValue As Boolean
    Dim rs As ADODB.Recordset
    Dim sSql As String
    
    dblValue = False
    Set rs = New ADODB.Recordset
    sSql = "SELECT " & _
                "A.ToolData_ID " & _
            "FROM LWD_DATA_ACQUISITION A " & _
            "WHERE  A.Tool_ID = " & SqlChar(NodeToolId(N)) & " " & _
            "ORDER BY A.Start_Interval "
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then
        dblValue = True
    End If
    Set rs.ActiveConnection = Nothing
    RWEB_Close

    checkOptionNode = dblValue
End Function

Private Sub CheckOption()
'AS-20140523 remark CheckOption, so default value is always 'Both' for all condition

'    Dim CheckOption As Boolean
'    CheckOption = checkOptionNode(mvarLWDCurNode)
'    If CheckOption Then
        optLogMode(2).Value = True
        optLogMode(2).FontBold = True
        optLogType(2).Value = True
        optLogType(2).FontBold = True
'    Else
'        optLogMode(0).value = True
'        optLogMode(0).FontBold = True
'        optLogType(0).value = True
'        optLogType(0).FontBold = True
'    End If
End Sub

Private Sub Form_Load()
    Dim sCap As String
    Dim sSql As String
    
    
    
    FontFormControls Me
    
    mvarLoading = True
    
    picMudWater.BorderStyle = vbBSNone
    picMudOil.BorderStyle = vbBSNone
    
    With picMudWater
        picMudOil.Move .Left, .Top, .Width, .Height
    End With
    
    fraGrid.Visible = False
    fraTool.Visible = False
    fraOverview.Visible = True
    tabData.Visible = False
    
    'Update set option to default "Both"
    'Update YFC 20140128
    'Logging Mode and Type options defaults
    
    'Call CheckOption
    
    'Telemetry defaults
    optPulserPowerType(0).Value = True
    optToolPower(0).Value = True
    
    cmdSaveTelemetry.Enabled = False
    cmdSaveHeader.Enabled = False
    cmdSaveTool.Enabled = False
    cmdSaveHole.Enabled = False
    cmdSaveMud.Enabled = False
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
   
    'Change caption for Tabs
    tabData.Tab = 0 'Set first tab
    
    tabData.TabCaption(C_TAB_HEADER) = "Header" 'mvarLWDCurNode.Text &
    tabData.TabCaption(C_TAB_TELEMETRY) = "Telemetry Data" 'mvarLWDCurNode.Text &
    tabData.TabCaption(C_TAB_HOLE) = "Hole Data" 'mvarLWDCurNode.Text &
    tabData.TabCaption(C_TAB_MUD) = "Mud Data" 'mvarLWDCurNode.Text &
    tabData.TabCaption(C_TAB_TIME) = "Time Data" 'mvarLWDCurNode.Text &

    'Do Control conversion to user units of measure
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    
    'On Error GoTo err_handler
    Screen.MousePointer = vbHourglass
    
    'Build up drop downs...
    LoadBitData
    LoadContractorData
    
    'Populate Tree for current Well / Sidetrack
    SetupTreeView
    
    'Load any header information for current run if any
    LoadHeaderInfo

    'SetupGridRecordSet
    
'Header
'-------
lBackColor = IIf(bWriteOK And modMain.blnWriteLWD, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
txtRunNo.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRunNo.BackColor = lBackColor

txtBitRunNo.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtBitRunNo.BackColor = lBackColor
cmdShowBitRun.Enabled = bWriteOK And modMain.blnWriteLWD
'cmdShowBitRun.Visible = bWriteOK And modMain.blnWriteLWD
    
txtMaxCircBHT.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMaxCircBHT.BackColor = lBackColor

txtSCRunNo.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtSCRunNo.BackColor = lBackColor

txtLWDpipTag.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLWDpipTag.BackColor = lBackColor

txtLWDCsgShoe.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLWDCsgShoe.BackColor = lBackColor

dtpServiceDate.Enabled = bWriteOK And modMain.blnWriteLWD

dbContractorName.AllowUpdate = bWriteOK And modMain.blnWriteLWD
dbContractorName.Enabled = bWriteOK And modMain.blnWriteLWD
dbContractorName.BackColor = lBackColor

txtEngineers.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtEngineers.BackColor = lBackColor
cmdEngineer.Enabled = bWriteOK And modMain.blnWriteLWD

'YFC20251016 Add Witnesses====
txtWitnesses.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWitnesses.BackColor = lBackColor
cmdWitness.Enabled = bWriteOK And modMain.blnWriteLWD

txtToolStringDesc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtToolStringDesc.BackColor = lBackColor

txtComments.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtComments.BackColor = lBackColor

'Telemetry
'----------
cboTelType.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
cboTelType.BackColor = lBackColor
cboTelType.Enabled = bWriteOK And modMain.blnWriteLWD

fraPulserPowerType.Enabled = bWriteOK And modMain.blnWriteLWD
'optPulserPowerType(0).Enabled = bWriteOK And modMain.blnWriteLWD
'optPulserPowerType(1).Enabled = bWriteOK And modMain.blnWriteLWD

fraToolPowerType.Enabled = bWriteOK And modMain.blnWriteLWD
'optToolPower(0).Enabled = bWriteOK And modMain.blnWriteLWD
'optToolPower(1).Enabled = bWriteOK And modMain.blnWriteLWD

'txtTelemetryRate
txtTelemetryRate.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTelemetryRate.BackColor = lBackColor
'txtChokeSize
txtChokeSize.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtChokeSize.BackColor = lBackColor
'txtPressureDrop
txtPressureDrop.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPressureDrop.BackColor = lBackColor
'txtMaxExpectedROP
txtMaxExpectedROP.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMaxExpectedROP.BackColor = lBackColor
'txtMinFlowRate
txtMinFlowRate.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMinFlowRate.BackColor = lBackColor
'txtExpectedFlowRate
txtExpectedFlowRate.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtExpectedFlowRate.BackColor = lBackColor

'txtPulserFreq
txtPulserFreq.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPulserFreq.BackColor = lBackColor
'txtPulserAh_In
txtPulserAh_In.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPulserAh_In.BackColor = lBackColor
'txtPulserAh_Out
txtPulserAh_Out.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPulserAh_Out.BackColor = lBackColor

'txtToolBatteryType
txtToolBatteryType.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtToolBatteryType.BackColor = lBackColor
'txtToolBatteryAh_In
txtToolBatteryAh_In.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtToolBatteryAh_In.BackColor = lBackColor
'txtToolBatteryAh_Out
txtToolBatteryAh_Out.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtToolBatteryAh_Out.BackColor = lBackColor
'txtStartTimeDelay
txtStartTimeDelay.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtStartTimeDelay.BackColor = lBackColor
'txtToolMemoryIn
txtToolMemoryIn.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtToolMemoryIn.BackColor = lBackColor

'Hole Data
'----------
'txtInclStart
txtInclStart.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtInclStart.BackColor = lBackColor
'txtInclEnd
txtInclEnd.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtInclEnd.BackColor = lBackColor
'txtAzStart
txtAzStart.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtAzStart.BackColor = lBackColor
'txtAzEnd
txtAzEnd.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtAzEnd.BackColor = lBackColor
'txtHole_Problems
txtHole_Problems.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHole_Problems.BackColor = lBackColor

   cmdQueryHoleData.Enabled = bWriteOK And modMain.blnWriteLWD
   
   tbrSurvey.ImageList = mdiGeois.imlInterpolate
   'tbrInterpolateSixAM.DisabledImageList = mdiGeois.imlInterpolateDisabled
   tbrSurvey.Buttons(1).Image = "imgSurvey"
   tbrSurvey.Buttons(1).Enabled = bWriteOK And modMain.blnWriteLWD

'Mud Data
'---------
fraMudType.Enabled = bWriteOK And modMain.blnWriteLWD

'txtMudName
txtMudName.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMudName.BackColor = lBackColor

'txtMudWeight
txtMudWeight.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMudWeight.BackColor = lBackColor
txtMudWeightMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMudWeightMin.BackColor = lBackColor
txtMudWeightMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtMudWeightMax.BackColor = lBackColor

'txtFViscosity
txtFViscosity.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFViscosity.BackColor = lBackColor
txtFViscosityMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFViscosityMin.BackColor = lBackColor
txtFViscosityMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFViscosityMax.BackColor = lBackColor

'txtPViscosity
txtPViscosity.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPViscosity.BackColor = lBackColor
txtPViscosityMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPViscosityMin.BackColor = lBackColor
txtPViscosityMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPViscosityMax.BackColor = lBackColor

'txtChlorides
txtChlorides.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtChlorides.BackColor = lBackColor
txtChloridesMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtChloridesMin.BackColor = lBackColor
txtChloridesMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtChloridesMax.BackColor = lBackColor

'txtLCM
txtLCM.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLCM.BackColor = lBackColor
txtLCMMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLCMMin.BackColor = lBackColor
txtLCMMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLCMMax.BackColor = lBackColor

'txtKCL_pc
txtKCL_pc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtKCL_pc.BackColor = lBackColor
txtKCL_pcMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtKCL_pcMin.BackColor = lBackColor
txtKCL_pcMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtKCL_pcMax.BackColor = lBackColor

'txtCorr_Solids_pc
txtCorr_Solids_pc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCorr_Solids_pc.BackColor = lBackColor
txtCorr_Solids_pcMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCorr_Solids_pcMin.BackColor = lBackColor
txtCorr_Solids_pcMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCorr_Solids_pcMax.BackColor = lBackColor

'txtYieldPoint
txtYieldPoint.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtYieldPoint.BackColor = lBackColor
txtYieldPointMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtYieldPointMin.BackColor = lBackColor
txtYieldPointMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtYieldPointMax.BackColor = lBackColor

'Mud Data - Water based

'txtFL_API
txtFL_API.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFL_API.BackColor = lBackColor
txtFL_APIMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFL_APIMin.BackColor = lBackColor
txtFL_APIMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFL_APIMax.BackColor = lBackColor

'txtFL_HPHT
txtFL_HPHT.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFL_HPHT.BackColor = lBackColor
txtFL_HPHTMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFL_HPHTMin.BackColor = lBackColor
txtFL_HPHTMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtFL_HPHTMax.BackColor = lBackColor

'txtHGS_pc
txtHGS_pc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHGS_pc.BackColor = lBackColor
txtHGS_pcMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHGS_pcMin.BackColor = lBackColor
txtHGS_pcMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHGS_pcMax.BackColor = lBackColor

'txtPH
txtPH.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPH.BackColor = lBackColor
txtPHMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPHMin.BackColor = lBackColor
txtPHMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtPHMax.BackColor = lBackColor

'txtOil_pc
txtOil_pc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtOil_pc.BackColor = lBackColor
txtOil_pcMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtOil_pcMin.BackColor = lBackColor
txtOil_pcMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtOil_pcMax.BackColor = lBackColor

'txtWater_pc
txtWater_pc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWater_pc.BackColor = lBackColor
txtWater_pcMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWater_pcMin.BackColor = lBackColor
txtWater_pcMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWater_pcMax.BackColor = lBackColor

'txtRmf
txtRmf.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRmf.BackColor = lBackColor
'txtRmf_Temp
txtRmf_Temp.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRmf_Temp.BackColor = lBackColor
'txtRm
txtRm.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRm.BackColor = lBackColor
'txtRm_Temp
txtRm_Temp.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRm_Temp.BackColor = lBackColor
'txtRmc
txtRmc.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRmc.BackColor = lBackColor
'txtRmc_Temp
txtRmc_Temp.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtRmc_Temp.BackColor = lBackColor

txtCaCl2Water.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCaCl2Water.BackColor = lBackColor
txtCaCl2WaterMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCaCl2WaterMin.BackColor = lBackColor
txtCaCl2WaterMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCaCl2WaterMax.BackColor = lBackColor

'Mud Data - Oil based

'txtElectricalStability
txtElectricalStability.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtElectricalStability.BackColor = lBackColor
txtElectricalStabilityMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtElectricalStabilityMin.BackColor = lBackColor
txtElectricalStabilityMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtElectricalStabilityMax.BackColor = lBackColor

'txtWaterPhaseSal
txtWaterPhaseSal.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWaterPhaseSal.BackColor = lBackColor
txtWaterPhaseSalMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWaterPhaseSalMin.BackColor = lBackColor
txtWaterPhaseSalMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWaterPhaseSalMax.BackColor = lBackColor

'txtEsterWaterRatio
txtEsterWaterRatio.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtEsterWaterRatio.BackColor = lBackColor
txtEsterWaterRatioMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtEsterWaterRatioMin.BackColor = lBackColor
txtEsterWaterRatioMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtEsterWaterRatioMax.BackColor = lBackColor

txtWaterRatio.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWaterRatio.BackColor = lBackColor
txtWaterRatioMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWaterRatioMin.BackColor = lBackColor
txtWaterRatioMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtWaterRatioMax.BackColor = lBackColor

'txtCaCl2
txtCaCl2.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCaCl2.BackColor = lBackColor
txtCaCl2Min.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCaCl2Min.BackColor = lBackColor
txtCaCl2Max.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtCaCl2Max.BackColor = lBackColor

'txtHotMudWeight
txtHotMudWeight.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHotMudWeight.BackColor = lBackColor
txtHotMudWeightMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHotMudWeightMin.BackColor = lBackColor
txtHotMudWeightMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtHotMudWeightMax.BackColor = lBackColor

'txtAlkalinity
txtAlkalinity.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtAlkalinity.BackColor = lBackColor
txtAlkalinityMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtAlkalinityMin.BackColor = lBackColor
txtAlkalinityMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtAlkalinityMax.BackColor = lBackColor

'txtLime
txtLime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLime.BackColor = lBackColor
txtLimeMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLimeMin.BackColor = lBackColor
txtLimeMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtLimeMax.BackColor = lBackColor

'txtNaCl
txtNaCl.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtNaCl.BackColor = lBackColor
txtNaClMin.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtNaClMin.BackColor = lBackColor
txtNaClMax.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtNaClMax.BackColor = lBackColor

'Time Data
'----------
dtpDateTimeIn.Enabled = bWriteOK And modMain.blnWriteLWD
dtpDateTimeOut.Enabled = bWriteOK And modMain.blnWriteLWD

'20151014 - Erwin
'Modify , set readonly
'txtTotDrillingTime
txtTotDrillingTime.Locked = True
'txtTotDrillingTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotDrillingTime.BackColor = lBackColor
'txtTotWipingTime
txtTotWipingTime.Locked = True
'txtTotWipingTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotWipingTime.BackColor = lBackColor
'txtTotTrippingTime
txtTotTrippingTime.Locked = True
'txtTotTrippingTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotTrippingTime.BackColor = lBackColor

'txtTotPumpTime
txtTotPumpTime.Locked = True
'txtTotPumpTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotPumpTime.BackColor = lBackColor
'txtTotDownTime
txtTotDownTime.Locked = True
'txtTotDownTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotDownTime.BackColor = lBackColor
'txtTotLostTime
txtTotLostTime.Locked = True
'txtTotLostTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotLostTime.BackColor = lBackColor
txtTotInvisibleLostTime.Locked = True
'txtTotInvisibleLostTime.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtTotInvisibleLostTime.BackColor = lBackColor

'Tool Information
'-----------------
'txtDistToBit
txtDistToBit.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtDistToBit.BackColor = lBackColor
'txtDataRate
txtDataRate.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtDataRate.BackColor = lBackColor
'txtDataDensity
txtDataDensity.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtDataDensity.BackColor = lBackColor
'txtSerialNo
txtSerialNo.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtSerialNo.BackColor = lBackColor
'txtModelNo
txtModelNo.Locked = (Not bWriteOK) Or (Not modMain.blnWriteLWD)
txtModelNo.BackColor = lBackColor

'LWD Detailed Data
'------------------
chkApplyToToolString.Enabled = bWriteOK And modMain.blnWriteLWD

dbgData.AllowUpdate = bWriteOK And modMain.blnWriteLWD
dbgData.AllowDelete = bWriteOK And modMain.blnWriteLWD
dbgData.AllowAddNew = bWriteOK And modMain.blnWriteLWD



    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
exit_sub:
    mvarLoading = False
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
  
End Sub

Private Sub LoadContractorData()
    Dim rs_Contractor As ADODB.Recordset
    Dim sSql As String
    Dim cItem As TrueDBGrid80.ValueItem
    
    On Error GoTo err_handler
    
    InitGridCombo dbContractorName
    
    'Set contractors name and address columns
    sSql = "SELECT DISTINCT MC.ContractorID, MC.ContractorName " _
        & " FROM (LU_MasterContractors MC INNER JOIN LU_ContractorTypeLink CT ON MC.ContractorID = CT.ContractorID) " _
        & " ORDER BY MC.ContractorName "
    
    Set rs_Contractor = New ADODB.Recordset
    rs_Contractor.CursorLocation = adUseClient
    RWEB_Open
    rs_Contractor.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_Contractor.ActiveConnection = Nothing
    RWEB_Close
    
    dbContractorName.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs_Contractor.RecordCount > 0 Then
        rs_Contractor.MoveFirst
        While Not rs_Contractor.EOF
            cItem.Value = rs_Contractor!ContractorID
            cItem.DisplayValue = rs_Contractor!contractorName
            dbContractorName.Columns(0).ValueItems.Add cItem
            rs_Contractor.MoveNext
        Wend
    End If

exit_sub:
    Set rs_Contractor = Nothing
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".LoadContractorData"
    Resume exit_sub
  
End Sub

Private Sub LoadBitData()
    Dim rsTmp As ADODB.Recordset
    Dim sSql As String
    Dim i As Integer
    
    On Error GoTo err_handler
    
    sSql = "SELECT BitRun_ID, BitRunNo, BitSize, DepthIn, DepthOut " _
        & " FROM BitRunData " _
        & " WHERE Hole_ID = " & SqlChar(mvarHoleID) _
        & " ORDER BY BitRunNo "
    
    Set rsTmp = New ADODB.Recordset
    RWEB_Open
    rsTmp.CursorLocation = adUseClient
    rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsTmp.ActiveConnection = Nothing
    RWEB_Close
    
    dbBitRun.Columns(2).Caption = Mid(dbBitRun.Columns(2).Caption, 1, InStr(dbBitRun.Columns(2).Caption, "(x")) & _
                cu.Label("BitRunData", "BitSize") & Mid(dbBitRun.Columns(2).Caption, InStr(dbBitRun.Columns(2).Caption, "(x") + 2)
    dbBitRun.Columns(3).Caption = Mid(dbBitRun.Columns(3).Caption, 1, InStr(dbBitRun.Columns(3).Caption, "(x")) & _
                cu.Label("BitRunData", "DepthIn") & Mid(dbBitRun.Columns(3).Caption, InStr(dbBitRun.Columns(3).Caption, "(x") + 2)
    dbBitRun.Columns(4).Caption = Mid(dbBitRun.Columns(4).Caption, 1, InStr(dbBitRun.Columns(4).Caption, "(x")) & _
                cu.Label("BitRunData", "DepthOut") & Mid(dbBitRun.Columns(4).Caption, InStr(dbBitRun.Columns(4).Caption, "(x") + 2)
    
    Set XBitData = New XArrayDB
    XBitData.ReDim 0, 0, 0, 4
    
    Set dbBitRun.Array = XBitData
    
    i = 0
    If Not rsTmp.EOF Then
        rsTmp.MoveFirst
        While Not rsTmp.EOF
            XBitData(i, 0) = rsTmp.Fields("BitRun_ID").Value
            XBitData(i, 1) = rsTmp.Fields("BitRunNo").Value
            XBitData(i, 2) = cu.getX("BitRunData", "BitSize", rsTmp.Fields("BitSize").Value)
            XBitData(i, 3) = cu.getX("BitRunData", "DepthIn", rsTmp.Fields("DepthIn").Value)
            XBitData(i, 4) = cu.getX("BitRunData", "DepthOut", rsTmp.Fields("DepthOut").Value)
            
            rsTmp.MoveNext
            
            If Not rsTmp.EOF Then
                i = i + 1
                XBitData.AppendRows 1
            End If
        Wend
    End If
    
    dbBitRun.ReBind
    
exit_sub:
    Set rsTmp = Nothing
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".LoadBitData"
    Resume exit_sub
  
End Sub

Private Sub MudInfoEmpty()
   'Clear All Existing information from Mud Tab
    txtMudWeight.Text = ""
    txtMudWeightMin.Text = ""
    txtMudWeightMax.Text = ""
    
    txtFViscosity.Text = ""
    txtFViscosityMin.Text = ""
    txtFViscosityMax.Text = ""
    
    txtPViscosity.Text = ""
    txtPViscosityMin.Text = ""
    txtPViscosityMax.Text = ""
    
    txtYieldPoint.Text = ""
    txtYieldPointMin.Text = ""
    txtYieldPointMax.Text = ""
    
    txtChlorides.Text = ""
    txtChloridesMin.Text = ""
    txtChloridesMax.Text = ""
    
    txtCorr_Solids_pc.Text = ""
    txtCorr_Solids_pcMin.Text = ""
    txtCorr_Solids_pcMax.Text = ""
    
    txtKCL_pc.Text = ""
    txtKCL_pcMin.Text = ""
    txtKCL_pcMax.Text = ""
    
    
    txtRmf.Text = ""
    txtRmf_Temp.Text = ""
    txtRm.Text = ""
    txtRm_Temp.Text = ""
    txtRmc.Text = ""
    txtRmc_Temp.Text = ""
    
    txtHGS_pc.Text = ""
    txtHGS_pcMin.Text = ""
    txtHGS_pcMax.Text = ""
    
    txtFL_HPHT.Text = ""
    txtFL_HPHTMin.Text = ""
    txtFL_HPHTMax.Text = ""
    
    txtFL_API.Text = ""
    txtFL_APIMin.Text = ""
    txtFL_APIMax.Text = ""
    
    txtLCM.Text = ""
    txtLCMMin.Text = ""
    txtLCMMax.Text = ""
    
    txtPH.Text = ""
    txtPHMin.Text = ""
    txtPHMax.Text = ""
    
    txtOil_pc.Text = ""
    txtOil_pcMin.Text = ""
    txtOil_pcMax.Text = ""
    
    txtWater_pc.Text = ""
    txtWater_pcMin.Text = ""
    txtWater_pcMax.Text = ""
    
    txtCaCl2Water.Text = ""
    txtCaCl2WaterMin.Text = ""
    txtCaCl2WaterMax.Text = ""
    
    txtElectricalStability.Text = ""
    txtElectricalStabilityMax.Text = ""
    txtElectricalStabilityMin.Text = ""
    
    txtWaterPhaseSal.Text = ""
    txtWaterPhaseSalMin.Text = ""
    txtWaterPhaseSalMax.Text = ""
    
    txtEsterWaterRatio.Text = ""
    txtEsterWaterRatioMin.Text = ""
    txtEsterWaterRatioMax.Text = ""
    
    txtWaterRatio.Text = ""
    txtWaterRatioMin.Text = ""
    txtWaterRatioMax.Text = ""
    
    txtCaCl2.Text = ""
    txtCaCl2Min.Text = ""
    txtCaCl2Max.Text = ""
    
    txtHotMudWeight.Text = ""
    txtHotMudWeightMin.Text = ""
    txtHotMudWeightMax.Text = ""
    
    txtAlkalinity.Text = ""
    txtAlkalinityMin.Text = ""
    txtAlkalinityMax.Text = ""
    
    txtLime.Text = ""
    txtLimeMin.Text = ""
    txtLimeMax.Text = ""
    
    txtNaCl.Text = ""
    txtNaClMin.Text = ""
    txtNaClMax.Text = ""
End Sub

Private Sub LoadMudInfo()
    Dim sSql As String
    Dim i As Integer
    Dim X As Variant
    Dim sCap As String
    Dim rs_Mud As ADODB.Recordset
    
    On Error GoTo err_handler
    
    'If same run exit
    If Len(TabHeaderId(C_TAB_MUD)) > 0 Then
        If mvarLWDHeaderID = TabHeaderId(C_TAB_MUD) Then Exit Sub
    End If
    
    'Convert Telemetry Info Tab Captions if not already converted
    If InStr(lblMudWeight.Caption, "(x)") > 0 Then
        sCap = lblMudWeight.Caption
        lblMudWeight.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "MudWeight") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblFViscosity.Caption
        lblFViscosity.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "FViscosity") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblChlorides.Caption
        lblChlorides.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Chlorides") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblCorr_Solids_pc.Caption
        lblCorr_Solids_pc.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Corr_Solids_pc") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblKCL_pc.Caption
        lblKCL_pc.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "KCL_pc") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblRmf.Caption
        lblRmf.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Rmf") & Mid(sCap, InStr(sCap, "(x") + 2)
        'sCap = lblRmf_Temp.Caption
        'lblRmf_Temp.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & CU.Label("MUD_DATA", "Rmf_Temp") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblRm.Caption
        lblRm.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Rm") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblRm_Temp.Caption
        lblRm_Temp.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Rm_Temp") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblRmc.Caption
        lblRmc.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Rmc") & Mid(sCap, InStr(sCap, "(x") + 2)
        'sCap = lblRmc_Temp.Caption
        'lblRmc_Temp.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & CU.Label("MUD_DATA", "Rmc_Temp") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblHGS_pc.Caption
        lblHGS_pc.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "HGS_pc") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblFL_HPHT.Caption
        lblFL_HPHT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "FL_HPHT") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblFL_API.Caption
        lblFL_API.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "FL_API") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblLCM.Caption
        lblLCM.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "LCM") & Mid(sCap, InStr(sCap, "(x") + 2)
        
        sCap = lblPViscosity.Caption
        lblPViscosity.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "PViscosity") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblYieldPoint.Caption
        lblYieldPoint.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "YieldPoint") & Mid(sCap, InStr(sCap, "(x") + 2)
        
        sCap = lblOil_pc.Caption
        lblOil_pc.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Oil_pc") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblWater_pc.Caption
        lblWater_pc.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Water_pc") & Mid(sCap, InStr(sCap, "(x") + 2)
        
        sCap = lblElectricalStability.Caption
        lblElectricalStability.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "ElectricalStability") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblWaterPhaseSal.Caption
        lblWaterPhaseSal.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "WaterPhaseSal") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblCaCl2.Caption
        lblCaCl2.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "CaCl2") & Mid(sCap, InStr(sCap, "(x") + 2)
        
        sCap = lblCaCl2Water.Caption
        lblCaCl2Water.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "CaCl2_Water") & Mid(sCap, InStr(sCap, "(x") + 2)
        
        sCap = lblHotMudWeight.Caption
        lblHotMudWeight.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "HotMudWeight") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblAlkalinity.Caption
        lblAlkalinity.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Alkalinity") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblLime.Caption
        lblLime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "Lime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblNaCl.Caption
        lblNaCl.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("MUD_DATA", "NaCl") & Mid(sCap, InStr(sCap, "(x") + 2)
        
    End If


     optMudType(0).Value = True
     txtMudName.Text = ""

     Call MudInfoEmpty

'    'Clear All Existing information from Mud Tab
'    txtMudWeight.Text = ""
'    txtMudWeightMin.Text = ""
'    txtMudWeightMax.Text = ""
'
'    optMudType(0).value = True
'    txtMudName.Text = ""
'    txtFViscosity.Text = ""
'    txtFViscosityMin.Text = ""
'    txtFViscosityMax.Text = ""
'
'    txtPViscosity.Text = ""
'    txtPViscosityMin.Text = ""
'    txtPViscosityMax.Text = ""
'
'    txtYieldPoint.Text = ""
'    txtYieldPointMin.Text = ""
'    txtYieldPointMax.Text = ""
'
'    txtChlorides.Text = ""
'    txtChloridesMin.Text = ""
'    txtChloridesMax.Text = ""
'
'    txtCorr_Solids_pc.Text = ""
'    txtCorr_Solids_pcMin.Text = ""
'    txtCorr_Solids_pcMax.Text = ""
'
'    txtKCL_pc.Text = ""
'    txtKCL_pcMin.Text = ""
'    txtKCL_pcMax.Text = ""
'
'
'    txtRmf.Text = ""
'    txtRmf_Temp.Text = ""
'    txtRm.Text = ""
'    txtRm_Temp.Text = ""
'    txtRmc.Text = ""
'    txtRmc_Temp.Text = ""
'
'    txtHGS_pc.Text = ""
'    txtHGS_pcMin.Text = ""
'    txtHGS_pcMax.Text = ""
'
'    txtFL_HPHT.Text = ""
'    txtFL_HPHTMin.Text = ""
'    txtFL_HPHTMax.Text = ""
'
'    txtFL_API.Text = ""
'    txtFL_APIMin.Text = ""
'    txtFL_APIMax.Text = ""
'
'    txtLCM.Text = ""
'    txtLCMMin.Text = ""
'    txtLCMMax.Text = ""
'
'    txtPH.Text = ""
'    txtPHMin.Text = ""
'    txtPHMax.Text = ""
'
'    txtOil_pc.Text = ""
'    txtOil_pcMin.Text = ""
'    txtOil_pcMax.Text = ""
'
'    txtWater_pc.Text = ""
'    txtWater_pcMin.Text = ""
'    txtWater_pcMax.Text = ""
'
'    txtCaCl2Water.Text = ""
'    txtCaCl2WaterMin.Text = ""
'    txtCaCl2WaterMax.Text = ""
'
'    txtElectricalStability.Text = ""
'    txtElectricalStabilityMax.Text = ""
'    txtElectricalStabilityMin.Text = ""
'
'    txtWaterPhaseSal.Text = ""
'    txtWaterPhaseSalMin.Text = ""
'    txtWaterPhaseSalMax.Text = ""
'
'    txtEsterWaterRatio.Text = ""
'    txtEsterWaterRatioMin.Text = ""
'    txtEsterWaterRatioMax.Text = ""
'
'    txtWaterRatio.Text = ""
'    txtWaterRatioMin.Text = ""
'    txtWaterRatioMax.Text = ""
'
'    txtCaCl2.Text = ""
'    txtCaCl2Min.Text = ""
'    txtCaCl2Max.Text = ""
'
'    txtHotMudWeight.Text = ""
'    txtHotMudWeightMin.Text = ""
'    txtHotMudWeightMax.Text = ""
'
'    txtAlkalinity.Text = ""
'    txtAlkalinityMin.Text = ""
'    txtAlkalinityMax.Text = ""
'
'    txtLime.Text = ""
'    txtLimeMin.Text = ""
'    txtLimeMax.Text = ""
'
'    txtNaCl.Text = ""
'    txtNaClMin.Text = ""
'    txtNaClMax.Text = ""
    
    'If no runs for hole then exit
    If Len(mvarLWDHeaderID) = 0 Then GoTo exit_sub

    Set rs_Mud = Nothing
   
    sSql = "SELECT  MD.MudData_ID, MD.Well_ID, MD.Hole_ID, H.LWDHeader_ID, " _
        & " MD.MudType, MD.MudName, MD.MudWeight, MD.FViscosity, MD.Chlorides, MD.Corr_Solids_pc, MD.KCL_pc, " _
        & " MD.Rmf, MD.Rmf_Temp, MD.Rm, MD.Rm_Temp, MD.Rmc, MD.Rmc_Temp, " _
        & " MD.HGS_pc, MD.FL_HPHT, MD.FL_API, MD.LCM, MD.PViscosity, MD.YieldPoint, MD.PH, MD.Oil_pc, MD.Water_pc, " _
        & " MD.ElectricalStability, MD.WaterPhaseSal, MD.EsterWaterRatio, MD.CaCl2, MD.HotMudWeight, MD.Alkalinity, MD.Lime, MD.NaCl, " _
        & " MD.MudWeightMin, MD.MudWeightMax, MD.FViscosityMin, MD.FViscosityMax, MD.PViscosityMin, MD.PViscosityMax, MD.LCMMin, MD.LCMMax, MD.YieldPointMin, MD.YieldPointMax " _
        & " , MD.FL_APIMin, MD.FL_APIMax, MD.FL_HPHTMin, MD.FL_HPHTMax, MD.Corr_Solids_pcMin, MD.Corr_Solids_pcMax, MD.HGS_pcMin, MD.HGS_pcMax, MD.PHMin, MD.PHMax " _
        & " , MD.ChloridesMin, MD.ChloridesMax, MD.KCL_pcMin, MD.KCL_pcMax, MD.Oil_pcMin, MD.Oil_pcMax, MD.Water_pcMin, MD.Water_pcMax, MD.CaCl2_Water, MD.CaCl2_WaterMin " _
        & " , MD.CaCl2_WaterMax, MD.ElectricalStabilityMin, MD.ElectricalStabilityMax, MD.WaterPhaseSalMin, MD.WaterPhaseSalMax, MD.EsterWaterRatioMin, MD.EsterWaterRatioMax, MD.CaCl2Min, MD.CaCl2Max, MD.HotMudWeightMin " _
        & " , MD.HotMudWeightMax, MD.AlkalinityMin, MD.AlkalinityMax, MD.LimeMin, MD.LimeMax, MD.NaClMin, MD.NaClMax " _
        & " FROM (MUD_DATA MD LEFT JOIN LWD_HEADER H ON MD.MudData_ID = H.MudData_ID) " _
        & " WHERE H.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)

    RWEB_Open

    Set rs_Mud = New ADODB.Recordset
    rs_Mud.CursorLocation = adUseClient
    rs_Mud.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Mud.ActiveConnection = Nothing
    RWEB_Close
    
    TabHeaderId(C_TAB_MUD) = mvarLWDHeaderID
    
    If Not rs_Mud.EOF Then
        
        If IsNull(rs_Mud.Fields("MudType").Value) Then
            optMudType(0).Value = True
        Else
            If rs_Mud.Fields("MudType").Value Then
                optMudType(0).Value = True
            Else
                optMudType(1).Value = True
            End If
        End If
        optMudTypeChanged = False
        txtMudName.Text = IIf(IsNull(rs_Mud.Fields("MudName").Value), "", rs_Mud.Fields("MudName").Value)
        txtMudName.DataChanged = False
        X = cu.getX(rs_Mud.Fields("MudWeight").Properties("BASETABLENAME").Value, "MudWeight", rs_Mud.Fields("MudWeight").Value)
        txtMudWeight.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtMudWeight.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("MudWeightMin").Properties("BASETABLENAME").Value, "MudWeightMin", rs_Mud.Fields("MudWeightMin").Value)
        txtMudWeightMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtMudWeightMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("MudWeightMax").Properties("BASETABLENAME").Value, "MudWeightMax", rs_Mud.Fields("MudWeightMax").Value)
        txtMudWeightMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtMudWeightMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("FViscosity").Properties("BASETABLENAME").Value, "FViscosity", rs_Mud.Fields("FViscosity").Value)
        txtFViscosity.Text = IIf(IsNull(X), "", Format(X, "0"))
        txtFViscosity.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("FViscosityMin").Properties("BASETABLENAME").Value, "FViscosityMin", rs_Mud.Fields("FViscosityMin").Value)
        txtFViscosityMin.Text = IIf(IsNull(X), "", Format(X, "0"))
        txtFViscosityMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("FViscosityMax").Properties("BASETABLENAME").Value, "FViscosityMax", rs_Mud.Fields("FViscosityMax").Value)
        txtFViscosityMax.Text = IIf(IsNull(X), "", Format(X, "0"))
        txtFViscosityMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Chlorides").Properties("BASETABLENAME").Value, "Chlorides", rs_Mud.Fields("Chlorides").Value)
        txtChlorides.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtChlorides.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("ChloridesMin").Properties("BASETABLENAME").Value, "ChloridesMin", rs_Mud.Fields("ChloridesMin").Value)
        txtChloridesMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtChloridesMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("ChloridesMax").Properties("BASETABLENAME").Value, "ChloridesMax", rs_Mud.Fields("ChloridesMax").Value)
        txtChloridesMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtChloridesMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Corr_Solids_pc").Properties("BASETABLENAME").Value, "Corr_Solids_pc", rs_Mud.Fields("Corr_Solids_pc").Value)
        txtCorr_Solids_pc.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCorr_Solids_pc.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("Corr_Solids_pcMin").Properties("BASETABLENAME").Value, "Corr_Solids_pcMin", rs_Mud.Fields("Corr_Solids_pcMin").Value)
        txtCorr_Solids_pcMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCorr_Solids_pcMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("Corr_Solids_pcMax").Properties("BASETABLENAME").Value, "Corr_Solids_pcMax", rs_Mud.Fields("Corr_Solids_pcMax").Value)
        txtCorr_Solids_pcMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCorr_Solids_pcMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("KCL_pc").Properties("BASETABLENAME").Value, "KCL_pc", rs_Mud.Fields("KCL_pc").Value)
        txtKCL_pc.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtKCL_pc.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("KCL_pcMin").Properties("BASETABLENAME").Value, "KCL_pcMin", rs_Mud.Fields("KCL_pcMin").Value)
        txtKCL_pcMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtKCL_pcMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("KCL_pcMax").Properties("BASETABLENAME").Value, "KCL_pcMax", rs_Mud.Fields("KCL_pcMax").Value)
        txtKCL_pcMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtKCL_pcMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Rmf").Properties("BASETABLENAME").Value, "Rmf", rs_Mud.Fields("Rmf").Value)
        txtRmf.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtRmf.DataChanged = False
        X = cu.getX(rs_Mud.Fields("Rmf_Temp").Properties("BASETABLENAME").Value, "Rmf_Temp", rs_Mud.Fields("Rmf_Temp").Value)
        txtRmf_Temp.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtRmf_Temp.DataChanged = False
        X = cu.getX(rs_Mud.Fields("Rm").Properties("BASETABLENAME").Value, "Rm", rs_Mud.Fields("Rm").Value)
        txtRm.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtRm.DataChanged = False
        X = cu.getX(rs_Mud.Fields("Rm_Temp").Properties("BASETABLENAME").Value, "Rm_Temp", rs_Mud.Fields("Rm_Temp").Value)
        txtRm_Temp.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtRm_Temp.DataChanged = False
        X = cu.getX(rs_Mud.Fields("Rmc").Properties("BASETABLENAME").Value, "Rmc", rs_Mud.Fields("Rmc").Value)
        txtRmc.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtRmc.DataChanged = False
        X = cu.getX(rs_Mud.Fields("Rmc_Temp").Properties("BASETABLENAME").Value, "Rmc_Temp", rs_Mud.Fields("Rmc_Temp").Value)
        txtRmc_Temp.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtRmc_Temp.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("HGS_pc").Properties("BASETABLENAME").Value, "HGS_pc", rs_Mud.Fields("HGS_pc").Value)
        txtHGS_pc.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtHGS_pc.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("HGS_pcMin").Properties("BASETABLENAME").Value, "HGS_pcMin", rs_Mud.Fields("HGS_pcMin").Value)
        txtHGS_pcMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtHGS_pcMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("HGS_pcMax").Properties("BASETABLENAME").Value, "HGS_pcMax", rs_Mud.Fields("HGS_pcMax").Value)
        txtHGS_pcMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtHGS_pcMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("FL_HPHT").Properties("BASETABLENAME").Value, "FL_HPHT", rs_Mud.Fields("FL_HPHT").Value)
        txtFL_HPHT.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtFL_HPHT.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("FL_HPHTMin").Properties("BASETABLENAME").Value, "FL_HPHTMin", rs_Mud.Fields("FL_HPHTMin").Value)
        txtFL_HPHTMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtFL_HPHTMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("FL_HPHTMax").Properties("BASETABLENAME").Value, "FL_HPHTMax", rs_Mud.Fields("FL_HPHTMax").Value)
        txtFL_HPHTMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtFL_HPHTMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("FL_API").Properties("BASETABLENAME").Value, "FL_API", rs_Mud.Fields("FL_API").Value)
        txtFL_API.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtFL_API.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("FL_APIMin").Properties("BASETABLENAME").Value, "FL_APIMin", rs_Mud.Fields("FL_APIMin").Value)
        txtFL_APIMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtFL_APIMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("FL_APIMax").Properties("BASETABLENAME").Value, "FL_APIMax", rs_Mud.Fields("FL_APIMax").Value)
        txtFL_APIMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtFL_APIMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("LCM").Properties("BASETABLENAME").Value, "LCM", rs_Mud.Fields("LCM").Value)
        txtLCM.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLCM.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("LCMMin").Properties("BASETABLENAME").Value, "LCMMin", rs_Mud.Fields("LCMMin").Value)
        txtLCMMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLCMMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("LCMMax").Properties("BASETABLENAME").Value, "LCMMax", rs_Mud.Fields("LCMMax").Value)
        txtLCMMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLCMMax.DataChanged = False
    
        
        X = cu.getX(rs_Mud.Fields("PViscosity").Properties("BASETABLENAME").Value, "PViscosity", rs_Mud.Fields("PViscosity").Value)
        txtPViscosity.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPViscosity.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("PViscosityMin").Properties("BASETABLENAME").Value, "PViscosityMin", rs_Mud.Fields("PViscosityMin").Value)
        txtPViscosityMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPViscosityMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("PViscosityMax").Properties("BASETABLENAME").Value, "PViscosityMax", rs_Mud.Fields("PViscosityMax").Value)
        txtPViscosityMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPViscosityMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("YieldPoint").Properties("BASETABLENAME").Value, "YieldPoint", rs_Mud.Fields("YieldPoint").Value)
        txtYieldPoint.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtYieldPoint.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("YieldPointMin").Properties("BASETABLENAME").Value, "YieldPointMin", rs_Mud.Fields("YieldPointMin").Value)
        txtYieldPointMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtYieldPointMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("YieldPointMax").Properties("BASETABLENAME").Value, "YieldPointMax", rs_Mud.Fields("YieldPointMax").Value)
        txtYieldPointMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtYieldPointMax.DataChanged = False
        
    
        X = rs_Mud.Fields("PH").Value
        txtPH.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPH.DataChanged = False
        
        X = rs_Mud.Fields("PHMin").Value
        txtPHMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPHMin.DataChanged = False
        
        X = rs_Mud.Fields("PHMax").Value
        txtPHMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPHMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Oil_pc").Properties("BASETABLENAME").Value, "Oil_pc", rs_Mud.Fields("Oil_pc").Value)
        txtOil_pc.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtOil_pc.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("Oil_pcMin").Properties("BASETABLENAME").Value, "Oil_pcMin", rs_Mud.Fields("Oil_pcMin").Value)
        txtOil_pcMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtOil_pcMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("Oil_pcMax").Properties("BASETABLENAME").Value, "Oil_pcMax", rs_Mud.Fields("Oil_pcMax").Value)
        txtOil_pcMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtOil_pcMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Water_pc").Properties("BASETABLENAME").Value, "Water_pc", rs_Mud.Fields("Water_pc").Value)
        txtWater_pc.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtWater_pc.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("Water_pcMin").Properties("BASETABLENAME").Value, "Water_pcMin", rs_Mud.Fields("Water_pcMin").Value)
        txtWater_pcMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtWater_pcMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("Water_pcMax").Properties("BASETABLENAME").Value, "Water_pcMax", rs_Mud.Fields("Water_pcMax").Value)
        txtWater_pcMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtWater_pcMax.DataChanged = False
        
    
        X = cu.getX(rs_Mud.Fields("ElectricalStability").Properties("BASETABLENAME").Value, "ElectricalStability", rs_Mud.Fields("ElectricalStability").Value)
        txtElectricalStability.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtElectricalStability.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("ElectricalStabilityMin").Properties("BASETABLENAME").Value, "ElectricalStabilityMin", rs_Mud.Fields("ElectricalStabilityMin").Value)
        txtElectricalStabilityMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtElectricalStabilityMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("ElectricalStabilityMax").Properties("BASETABLENAME").Value, "ElectricalStabilityMax", rs_Mud.Fields("ElectricalStabilityMax").Value)
        txtElectricalStabilityMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtElectricalStabilityMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("WaterPhaseSal").Properties("BASETABLENAME").Value, "WaterPhaseSal", rs_Mud.Fields("WaterPhaseSal").Value)
        txtWaterPhaseSal.Text = IIf(IsNull(X), "", Format(X, "0"))
        txtWaterPhaseSal.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("WaterPhaseSalMin").Properties("BASETABLENAME").Value, "WaterPhaseSalMin", rs_Mud.Fields("WaterPhaseSalMin").Value)
        txtWaterPhaseSalMin.Text = IIf(IsNull(X), "", Format(X, "0"))
        txtWaterPhaseSalMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("WaterPhaseSalMax").Properties("BASETABLENAME").Value, "WaterPhaseSalMax", rs_Mud.Fields("WaterPhaseSalMax").Value)
        txtWaterPhaseSalMax.Text = IIf(IsNull(X), "", Format(X, "0"))
        txtWaterPhaseSalMax.DataChanged = False
        
        
        'X = rs_Mud.Fields("EsterWaterRatio").Value
        Dim strSplitEsterWaterRatio() As String
        Dim bflagSplit As Boolean
        bflagSplit = False
        
        If (IsNull(rs_Mud.Fields("EsterWaterRatio").Value)) Then
            txtEsterWaterRatio.Text = ""
            txtWaterRatio.Text = ""
        Else
            strSplitEsterWaterRatio = Split(LTrim(RTrim(rs_Mud.Fields("EsterWaterRatio").Value)), ":")
            
            If strSplitEsterWaterRatio(0) <> "" Then
               txtEsterWaterRatio.Text = Format(CDbl(strSplitEsterWaterRatio(0)), "0.0")
               txtWaterRatio.Text = Format(CDbl(strSplitEsterWaterRatio(1)), "0.0") 'strSplitEsterWaterRatio(1)

               txtEsterWaterRatio.DataChanged = False
               txtWaterRatio.DataChanged = False
            End If
            
'            If Mid(LTrim(RTrim(rs_Mud.fields("EsterWaterRatio").value)), 3, 1) = ":" Then
'               strSplitEsterWaterRatio = Split(LTrim(RTrim(rs_Mud.fields("EsterWaterRatio").value)), ":")
'            ElseIf Mid(LTrim(RTrim(rs_Mud.fields("EsterWaterRatio").value)), 3, 1) = "/" Then
'               strSplitEsterWaterRatio = Split(LTrim(RTrim(rs_Mud.fields("EsterWaterRatio").value)), "/")
'            Else
'               bflagSplit = True
'            End If
'
'            If Not bflagSplit Then
'               If strSplitEsterWaterRatio(0) <> "" Then
'                  txtEsterWaterRatio.Text = Format(CDbl(strSplitEsterWaterRatio(0)), "0.0")
'                  txtWaterRatio.Text = Format(CDbl(strSplitEsterWaterRatio(1)), "0.0") 'strSplitEsterWaterRatio(1)
'
'                  txtEsterWaterRatio.DataChanged = False
'                  txtWaterRatio.DataChanged = False
'               End If
'            End If
        End If
        
'        txtEsterWaterRatio.Text = IIf(IsNull(rs_Mud.fields("EsterWaterRatio").value), "", rs_Mud.fields("EsterWaterRatio").value)
'        txtEsterWaterRatio.DataChanged = False
        
        Dim strSplitEsterWaterRatioMin() As String
        If (IsNull(rs_Mud.Fields("EsterWaterRatioMin").Value)) Then
            txtEsterWaterRatioMin.Text = ""
            txtWaterRatioMin.Text = ""
        Else
            strSplitEsterWaterRatioMin = Split(LTrim(RTrim(rs_Mud.Fields("EsterWaterRatioMin").Value)), ":")
            If strSplitEsterWaterRatioMin(0) <> "" Then
               txtEsterWaterRatioMin.Text = Format(CDbl(strSplitEsterWaterRatioMin(0)), "0.0")
               txtWaterRatioMin.Text = Format(CDbl(strSplitEsterWaterRatioMin(1)), "0.0")  'strSplitEsterWaterRatioMin(1)
               txtEsterWaterRatioMin.DataChanged = False
               txtWaterRatioMin.DataChanged = False
            End If
         
'         If Mid(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMin").value)), 3, 1) = ":" Then
'               strSplitEsterWaterRatioMin = Split(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMin").value)), ":")
'            ElseIf Mid(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMin").value)), 3, 1) = "/" Then
'               strSplitEsterWaterRatioMin = Split(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMin").value)), "/")
'            Else
'               bflagSplit = True
'            End If
'
'            If Not bflagSplit Then
'               If strSplitEsterWaterRatioMin(0) <> "" Then
'                  txtEsterWaterRatioMin.Text = Format(CDbl(strSplitEsterWaterRatioMin(0)), "0.0")
'                  txtWaterRatioMin.Text = Format(CDbl(strSplitEsterWaterRatioMin(1)), "0.0") 'strSplitEsterWaterRatio(1)
'
'                  txtEsterWaterRatioMin.DataChanged = False
'                  txtWaterRatioMin.DataChanged = False
'               End If
'            End If

        End If
        
'        'X = rs_Mud.Fields("EsterWaterRatioMin").Value
'        txtEsterWaterRatioMin.Text = IIf(IsNull(rs_Mud.fields("EsterWaterRatioMin").value), "", rs_Mud.fields("EsterWaterRatioMin").value)
'        txtEsterWaterRatioMin.DataChanged = False
        
        Dim strSplitEsterWaterRatioMax() As String
        If (IsNull(rs_Mud.Fields("EsterWaterRatioMax").Value)) Then
            txtEsterWaterRatioMax.Text = ""
            txtWaterRatioMax.Text = ""
        Else
            strSplitEsterWaterRatioMax = Split(LTrim(RTrim(rs_Mud.Fields("EsterWaterRatioMax").Value)), ":")
            If strSplitEsterWaterRatioMin(0) <> "" Then
               txtEsterWaterRatioMax.Text = Format(CDbl(strSplitEsterWaterRatioMax(0)), "0.0")
               txtWaterRatioMax.Text = Format(CDbl(strSplitEsterWaterRatioMax(1)), "0.0")  'strSplitEsterWaterRatioMax(1)
               txtEsterWaterRatioMax.DataChanged = False
               txtWaterRatioMax.DataChanged = False
            End If

'            If Mid(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMax").value)), 3, 1) = ":" Then
'               strSplitEsterWaterRatioMax = Split(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMax").value)), ":")
'            ElseIf Mid(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMax").value)), 3, 1) = "/" Then
'               strSplitEsterWaterRatioMax = Split(LTrim(RTrim(rs_Mud.fields("EsterWaterRatioMax").value)), "/")
'            Else
'               bflagSplit = True
'            End If
'
'            If Not bflagSplit Then
'               If strSplitEsterWaterRatioMax(0) <> "" Then
'                  txtEsterWaterRatioMax.Text = Format(CDbl(strSplitEsterWaterRatioMax(0)), "0.0")
'                  txtWaterRatioMax.Text = Format(CDbl(strSplitEsterWaterRatioMax(1)), "0.0") 'strSplitEsterWaterRatio(1)
'
'                  txtEsterWaterRatioMax.DataChanged = False
'                  txtWaterRatioMax.DataChanged = False
'               End If
'            End If
        End If
        
'        'X = rs_Mud.Fields("EsterWaterRatioMax").Value
'        txtEsterWaterRatioMax.Text = IIf(IsNull(rs_Mud.fields("EsterWaterRatioMax").value), "", rs_Mud.fields("EsterWaterRatioMax").value)
'        txtEsterWaterRatioMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("CaCl2").Properties("BASETABLENAME").Value, "CaCl2", rs_Mud.Fields("CaCl2").Value)
        txtCaCl2.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCaCl2.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("CaCl2Min").Properties("BASETABLENAME").Value, "CaCl2Min", rs_Mud.Fields("CaCl2Min").Value)
        txtCaCl2Min.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCaCl2Min.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("CaCl2Max").Properties("BASETABLENAME").Value, "CaCl2Max", rs_Mud.Fields("CaCl2Max").Value)
        txtCaCl2Max.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCaCl2Max.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("CaCl2_Water").Properties("BASETABLENAME").Value, "CaCl2_Water", rs_Mud.Fields("CaCl2_Water").Value)
        txtCaCl2Water.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCaCl2Water.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("CaCl2_WaterMin").Properties("BASETABLENAME").Value, "CaCl2_WaterMin", rs_Mud.Fields("CaCl2_WaterMin").Value)
        txtCaCl2WaterMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCaCl2WaterMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("CaCl2_WaterMax").Properties("BASETABLENAME").Value, "CaCl2_WaterMax", rs_Mud.Fields("CaCl2_WaterMax").Value)
        txtCaCl2WaterMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtCaCl2WaterMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("HotMudWeight").Properties("BASETABLENAME").Value, "HotMudWeight", rs_Mud.Fields("HotMudWeight").Value)
        txtHotMudWeight.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtHotMudWeight.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("HotMudWeightMin").Properties("BASETABLENAME").Value, "HotMudWeightMin", rs_Mud.Fields("HotMudWeightMin").Value)
        txtHotMudWeightMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtHotMudWeightMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("HotMudWeightMax").Properties("BASETABLENAME").Value, "HotMudWeightMax", rs_Mud.Fields("HotMudWeightMax").Value)
        txtHotMudWeightMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtHotMudWeightMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Alkalinity").Properties("BASETABLENAME").Value, "Alkalinity", rs_Mud.Fields("Alkalinity").Value)
        txtAlkalinity.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtAlkalinity.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("AlkalinityMin").Properties("BASETABLENAME").Value, "AlkalinityMin", rs_Mud.Fields("AlkalinityMin").Value)
        txtAlkalinityMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtAlkalinityMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("AlkalinityMax").Properties("BASETABLENAME").Value, "AlkalinityMax", rs_Mud.Fields("AlkalinityMax").Value)
        txtAlkalinityMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtAlkalinityMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("Lime").Properties("BASETABLENAME").Value, "Lime", rs_Mud.Fields("Lime").Value)
        txtLime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLime.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("LimeMin").Properties("BASETABLENAME").Value, "LimeMin", rs_Mud.Fields("LimeMin").Value)
        txtLimeMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLimeMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("LimeMax").Properties("BASETABLENAME").Value, "LimeMax", rs_Mud.Fields("LimeMax").Value)
        txtLimeMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLimeMax.DataChanged = False
        
        
        X = cu.getX(rs_Mud.Fields("NaCl").Properties("BASETABLENAME").Value, "NaCl", rs_Mud.Fields("NaCl").Value)
        txtNaCl.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtNaCl.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("NaClMin").Properties("BASETABLENAME").Value, "NaClMin", rs_Mud.Fields("NaClMin").Value)
        txtNaClMin.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtNaClMin.DataChanged = False
        
        X = cu.getX(rs_Mud.Fields("NaClMax").Properties("BASETABLENAME").Value, "NaClMax", rs_Mud.Fields("NaClMax").Value)
        txtNaClMax.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtNaClMax.DataChanged = False
    
    End If

exit_sub:
    cmdSaveMud.Enabled = False
    Set rs_Mud = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadMudInfo"
    Resume Next 'exit_sub

End Sub



Private Sub LoadTelemetryInfo()
    Dim sSql As String
    Dim i As Integer
    Dim X As Variant
    Dim sCap As String
    Dim rs_Telemetry As ADODB.Recordset
    
    On Error GoTo err_handler
    
    'If same run exit
    If Len(TabHeaderId(C_TAB_TELEMETRY)) > 0 Then
        If mvarLWDHeaderID = TabHeaderId(C_TAB_TELEMETRY) Then Exit Sub
    End If
    
    'Convert Telemetry Info Tab Captions if not already converted
    If InStr(lblMinFlowRate.Caption, "(x)") > 0 Then
'        sCap = lblTelemetryRate.Caption
'        lblTelemetryRate.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "TelemetryRate") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblMinFlowRate.Caption
        lblMinFlowRate.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "MinFlowRate") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblExpectedFlowRate.Caption
        lblExpectedFlowRate.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "ExpectedFlowRate") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblChokeSize.Caption
        lblChokeSize.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "ChokeSize") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblPressureDrop.Caption
        lblPressureDrop.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "PressureDrop") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblMaxExpectedROP.Caption
        lblMaxExpectedROP.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "MaxExpectedROP") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblPulserAh_In.Caption
        lblPulserAh_In.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "PulserAh_In") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblPulserAh_Out.Caption
        lblPulserAh_Out.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "PulserAh_Out") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblPulserFreq.Caption
        lblPulserFreq.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "PulserFreq") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblToolBatteryAh_In.Caption
        lblToolBatteryAh_In.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "ToolBatteryAh_In") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblToolBatteryAh_Out.Caption
        lblToolBatteryAh_Out.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "ToolBatteryAh_Out") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblStartTimeDelay.Caption
        lblStartTimeDelay.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TELEMETRY", "StartTimeDelay") & Mid(sCap, InStr(sCap, "(x") + 2)
        
    End If

    'Clear All Existing information from Telemetry Tab
    cboTelType.ListIndex = -1
    txtTelemetryRate.Text = ""
    txtMinFlowRate.Text = ""
    txtExpectedFlowRate.Text = ""
    txtChokeSize.Text = ""
    txtPressureDrop.Text = ""
    txtMaxExpectedROP.Text = ""
    optPulserPowerType(0).Value = True
    optToolPower(0).Value = True
    
    txtToolBatteryAh_In.Text = ""
    txtToolBatteryAh_Out.Text = ""
    txtToolBatteryType.Text = ""
    txtStartTimeDelay.Text = ""
    txtToolMemoryIn.Text = ""
    
    txtPulserAh_In.Text = ""
    txtPulserAh_Out.Text = ""
    txtPulserFreq.Text = ""
    
    'If no runs for hole then exit
    If Len(mvarLWDHeaderID) = 0 Then GoTo exit_sub

    Set rs_Telemetry = Nothing
   
    sSql = "SELECT  TY.Telemetry_ID, TY.Well_ID, TY.Hole_ID, TY.LWDHeader_ID, " _
        & " TY.TelemetryType_ID, " _
        & " TY.PulserPowerType, TY.ToolPower, TY.PulserFreq, TY.TelemetryRate, TY.PulserAh_In, TY.PulserAh_Out, " _
        & " TY.ToolBatteryType, TY.ToolBatteryAh_In," _
        & " TY.ToolBatteryAh_Out, TY.ToolMemoryIn, TY.StartTimeDelay, TY.MinFlowRate, TY.ExpectedFlowRate, " _
        & " TY.PressureDrop, TY.ChokeSize, TY.MaxExpectedROP " _
        & " FROM LWD_TELEMETRY TY " _
        & " WHERE TY.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)

    RWEB_Open

    Set rs_Telemetry = New ADODB.Recordset
    rs_Telemetry.CursorLocation = adUseClient
    rs_Telemetry.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Telemetry.ActiveConnection = Nothing
    RWEB_Close
    
    TabHeaderId(C_TAB_TELEMETRY) = mvarLWDHeaderID
    
    'Setup Telemetry Type Combo if required
    SetupTelemetryTypeCombo
    
    If Not rs_Telemetry.EOF Then
        If Not IsNull(rs_Telemetry.Fields("TelemetryType_ID").Value) Then
            For i = 0 To UBound(TelTypeArr)
                If TelTypeArr(i) = rs_Telemetry.Fields("TelemetryType_ID").Value Then
                    cboTelType.ListIndex = i
                    Exit For
                End If
            Next i
        End If
        
        txtTelemetryRate.Text = IIf(IsNull(rs_Telemetry.Fields("TelemetryRate").Value), "", Format(rs_Telemetry.Fields("TelemetryRate").Value, "0.00"))
        txtTelemetryRate.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("MinFlowRate").Properties("BASETABLENAME").Value, "MinFlowRate", rs_Telemetry.Fields("MinFlowRate").Value)
        txtMinFlowRate.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtMinFlowRate.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("ExpectedFlowRate").Properties("BASETABLENAME").Value, "ExpectedFlowRate", rs_Telemetry.Fields("ExpectedFlowRate").Value)
        txtExpectedFlowRate.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtExpectedFlowRate.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("ChokeSize").Properties("BASETABLENAME").Value, "ChokeSize", rs_Telemetry.Fields("ChokeSize").Value)
        txtChokeSize.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtChokeSize.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("PressureDrop").Properties("BASETABLENAME").Value, "PressureDrop", rs_Telemetry.Fields("PressureDrop").Value)
        txtPressureDrop.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPressureDrop.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("MaxExpectedROP").Properties("BASETABLENAME").Value, "MaxExpectedROP", rs_Telemetry.Fields("MaxExpectedROP").Value)
        txtMaxExpectedROP.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtMaxExpectedROP.DataChanged = False
        
        If IsNull(rs_Telemetry.Fields("PulserPowerType").Value) Then
            'optPulserPowerType(0).value = True
            'YFC 20241230 Update jika nilai PulserPowerType = null maka isi option checked yang both, jika nilai PulserPowerType = 1 maka option checked battery , jika nilai PulserPowerType = 0 maka option checked turbine
            optPulserPowerType(2).Value = True
        Else
            If rs_Telemetry.Fields("PulserPowerType").Value Then
                optPulserPowerType(0).Value = True
            Else
                optPulserPowerType(1).Value = True
            End If
        End If
        optPulserPowerTypeChanged = False
        X = cu.getX(rs_Telemetry.Fields("PulserFreq").Properties("BASETABLENAME").Value, "PulserFreq", rs_Telemetry.Fields("PulserFreq").Value)
        txtPulserFreq.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPulserFreq.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("PulserAh_In").Properties("BASETABLENAME").Value, "PulserAh_In", rs_Telemetry.Fields("PulserAh_In").Value)
        txtPulserAh_In.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPulserAh_In.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("PulserAh_Out").Properties("BASETABLENAME").Value, "PulserAh_Out", rs_Telemetry.Fields("PulserAh_Out").Value)
        txtPulserAh_Out.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtPulserAh_Out.DataChanged = False

        If IsNull(rs_Telemetry.Fields("ToolPower").Value) Then
            'optToolPower(0).value = True
            'YFC 20241230 Update jika nilai ToolPower = null maka isi option checked yang both, jika nilai ToolPower = 1 maka option checked battery , jika nilai ToolPower = 0 maka option checked turbine
            optToolPower(2).Value = True
        Else
            If rs_Telemetry.Fields("ToolPower").Value Then
                optToolPower(0).Value = True
            Else
                optToolPower(1).Value = True
            End If
        End If
        optToolPowerChanged = False
        txtToolBatteryType.Text = IIf(IsNull(rs_Telemetry.Fields("ToolBatteryType").Value), "", rs_Telemetry.Fields("ToolBatteryType").Value)
        txtToolBatteryType.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("ToolBatteryAh_In").Properties("BASETABLENAME").Value, "ToolBatteryAh_In", rs_Telemetry.Fields("ToolBatteryAh_In").Value)
        txtToolBatteryAh_In.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtToolBatteryAh_In.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("ToolBatteryAh_Out").Properties("BASETABLENAME").Value, "ToolBatteryAh_Out", rs_Telemetry.Fields("ToolBatteryAh_Out").Value)
        txtToolBatteryAh_Out.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtToolBatteryAh_Out.DataChanged = False
        X = cu.getX(rs_Telemetry.Fields("StartTimeDelay").Properties("BASETABLENAME").Value, "StartTimeDelay", rs_Telemetry.Fields("StartTimeDelay").Value)
        txtStartTimeDelay.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtStartTimeDelay.DataChanged = False
        txtToolMemoryIn.Text = IIf(IsNull(rs_Telemetry.Fields("ToolMemoryIn").Value), "", Format(rs_Telemetry.Fields("ToolMemoryIn").Value, "0.00"))
        txtToolMemoryIn.DataChanged = False
    
    End If

exit_sub:
    cmdSaveTelemetry.Enabled = False
    Set rs_Telemetry = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadTelemetryInfo"
    Resume exit_sub

End Sub

Private Sub LoadHoleInfo()
    Dim sSql As String
    Dim i As Integer
    Dim X As Variant
    Dim sCap As String
    Dim rs_Hole As ADODB.Recordset
    
    On Error GoTo err_handler
    
    'If same run exit
    If Len(TabHeaderId(C_TAB_HOLE)) > 0 Then
        If mvarLWDHeaderID = TabHeaderId(C_TAB_HOLE) Then Exit Sub
    End If
    
    'Convert HOLE Info Tab Captions if not already converted
    If InStr(lblInclStart.Caption, "(x)") > 0 Then
        sCap = lblInclStart.Caption
        lblInclStart.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HOLE_DATA", "InclStart") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblInclEnd.Caption
        lblInclEnd.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HOLE_DATA", "InclEnd") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblAzStart.Caption
        lblAzStart.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HOLE_DATA", "AzStart") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblAzEnd.Caption
        lblAzEnd.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HOLE_DATA", "AzEnd") & Mid(sCap, InStr(sCap, "(x") + 2)
    End If
    
    'Clear All Existing information from Telemetry Tab
    txtInclStart.Text = ""
    txtInclEnd.Text = ""
    txtAzStart.Text = ""
    txtAzEnd.Text = ""
    txtHole_Problems.Text = ""
    
    'If no runs for hole then exit
    If Len(mvarLWDHeaderID) = 0 Then GoTo exit_sub

    Set rs_Hole = Nothing
   
    sSql = "SELECT  HD.HoleData_ID, HD.Well_ID, HD.Hole_ID, HD.LWDHeader_ID, " _
        & " HD.InclStart, HD.InclEnd, HD.AzStart, HD.AzEnd, " _
        & " HD.Hole_Problems " _
        & " FROM LWD_HOLE_DATA HD " _
        & " WHERE HD.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)

    RWEB_Open

    Set rs_Hole = New ADODB.Recordset
    rs_Hole.CursorLocation = adUseClient
    rs_Hole.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Hole.ActiveConnection = Nothing
    RWEB_Close
    
    TabHeaderId(C_TAB_HOLE) = mvarLWDHeaderID
    
    If Not rs_Hole.EOF Then
        
        X = cu.getX(rs_Hole.Fields("InclStart").Properties("BASETABLENAME").Value, "InclStart", rs_Hole.Fields("InclStart").Value)
        txtInclStart.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtInclStart.DataChanged = False
        X = cu.getX(rs_Hole.Fields("InclEnd").Properties("BASETABLENAME").Value, "InclEnd", rs_Hole.Fields("InclEnd").Value)
        txtInclEnd.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtInclEnd.DataChanged = False
        X = cu.getX(rs_Hole.Fields("AzStart").Properties("BASETABLENAME").Value, "AzStart", rs_Hole.Fields("AzStart").Value)
        txtAzStart.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtAzStart.DataChanged = False
        X = cu.getX(rs_Hole.Fields("AzEnd").Properties("BASETABLENAME").Value, "AzEnd", rs_Hole.Fields("AzEnd").Value)
        txtAzEnd.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtAzEnd.DataChanged = False
        txtHole_Problems.Text = IIf(IsNull(rs_Hole.Fields("Hole_Problems").Value), "", rs_Hole.Fields("Hole_Problems").Value)
        txtHole_Problems.DataChanged = False
    
    End If

exit_sub:
    cmdSaveHole.Enabled = False
    Set rs_Hole = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadHoleInfo"
    Resume exit_sub

End Sub

'//ARS-20111229
Private Sub showDefaultTotalTime()
'this function will show default value for:
'* Tripping Time
'* Down Time
'* Lost Time
'
'Default value will be shown in each textbox when the Time Data tab is clicked
'and the textbox is empty
'
Dim X As Variant
        '//ARS-20120101
        Dim lngTotalMin As Long
        If Trim(txtTotDrillingTime.Text) = "" Or Trim(txtTotDrillingTime.Text) = "0.00" Then
            Dim dtTotalDrillingTime As Date

            dtTotalDrillingTime = getTotalTimeForClass("Drilling Time")
            lngTotalMin = DateDiff("s", 0, dtTotalDrillingTime)

            X = cu.getX("LWD_TIME_DATA", "TotDrillingTime", lngTotalMin)
            txtTotDrillingTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotDrillingTime.DataChanged = True
            txtTotDrillingTime_Change
            'txtTotDrillingTime.Text = Hour(dtTotalLostTime) & ":" & Minute(dtTotalLostTime)
        End If
        
        If Trim(txtTotWipingTime.Text) = "" Or Trim(txtTotWipingTime.Text) = "0.00" Then
            Dim dtTotalWipingTime As Date

            dtTotalWipingTime = getTotalTimeForClass("Wiping Time")
            lngTotalMin = DateDiff("s", 0, dtTotalWipingTime)

            X = cu.getX("LWD_TIME_DATA", "TotWipingTime", lngTotalMin)
            txtTotWipingTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotWipingTime.DataChanged = True
            txtTotWipingTime_Change
            'txtTotWipingTime.Text = Hour(dtTotalLostTime) & ":" & Minute(dtTotalLostTime)
        End If
        
        If Trim(txtTotPumpTime.Text) = "" Or Trim(txtTotPumpTime.Text) = "0.00" Then
            Dim dtTotalPumpTime As Date

            dtTotalPumpTime = getTotalTimeForClass("Pump Time")
            lngTotalMin = DateDiff("s", 0, dtTotalPumpTime)

            X = cu.getX("LWD_TIME_DATA", "TotPumpTime", lngTotalMin)
            txtTotPumpTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotPumpTime.DataChanged = True
            txtTotPumpTime_Change
            'txtTotPumpTime.Text = Hour(dtTotalLostTime) & ":" & Minute(dtTotalLostTime)
        End If
        
        If Trim(txtTotLostTime.Text) = "" Or Trim(txtTotLostTime.Text) = "0.00" Then
            Dim dtTotalLostTime As Date

            dtTotalLostTime = getTotalTimeForClass("Lost Time")
            lngTotalMin = DateDiff("s", 0, dtTotalLostTime)

            X = cu.getX("LWD_TIME_DATA", "TotLostTime", lngTotalMin)
            txtTotLostTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotLostTime.DataChanged = True
            txtTotLostTime_Change
            'txtTotLostTime.Text = Hour(dtTotalLostTime) & ":" & Minute(dtTotalLostTime)
        End If

        If Trim(txtTotTrippingTime.Text) = "" Or Trim(txtTotTrippingTime.Text) = "0.00" Then
            Dim dtTotalTrippingTime As Date
            dtTotalTrippingTime = getTotalTimeForClass("Tripping")
            lngTotalMin = DateDiff("s", 0, dtTotalTrippingTime)

            X = cu.getX("LWD_TIME_DATA", "TotTrippingTime", lngTotalMin)
            txtTotTrippingTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotTrippingTime.DataChanged = True
            txtTotTrippingTime_Change
            'txtTotTrippingTime.Text = Hour(dtTotalTrippingTime) & ":" & Minute(dtTotalTrippingTime)
        End If

        If Trim(txtTotDownTime.Text) = "" Or Trim(txtTotDownTime.Text) = "0.00" Then
            Dim dtTotalDownTime As Date
            dtTotalDownTime = getTotalTimeForClass("Down Time")
            lngTotalMin = DateDiff("s", 0, dtTotalDownTime)

            X = cu.getX("LWD_TIME_DATA", "TotDownTime", lngTotalMin)
            txtTotDownTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotDownTime.DataChanged = True
            txtTotDownTime_Change
            'txtTotDownTime.Text = Hour(dtTotalDownTime) & ":" & Minute(dtTotalDownTime)
        End If
        
        If Trim(txtTotInvisibleLostTime.Text) = "" Or Trim(txtTotInvisibleLostTime.Text) = "0.00" Then
            Dim dtTotalInvisibleLostTime As Date
            dtTotalInvisibleLostTime = getTotalTimeForClass("Invisible Lost Time")
            lngTotalMin = DateDiff("s", 0, dtTotalDownTime)

            X = cu.getX("LWD_TIME_DATA", "TotInvisibleLostTime", lngTotalMin)
            txtTotInvisibleLostTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtTotInvisibleLostTime.DataChanged = True
            txtTotInvisibleLostTime_Change
            'txtTotInvisibleLostTime.Text = Hour(dtTotalDownTime) & ":" & Minute(dtTotalDownTime)
        End If

        '//end of ARS-20120101

End Sub

Private Sub LoadTimeInfo()
    Dim sSql As String
    Dim i As Integer
    Dim X As Variant
    Dim sCap As String
    Dim rs_Time As ADODB.Recordset
    
    On Error GoTo err_handler
    
'    'Clear All Existing information from Time Tab
'    dtpDateTimeIn = Null
'    dtpDateTimeOut = Null
    
    'If same run exit
    If Len(TabHeaderId(C_TAB_TIME)) > 0 Then
'        dtpDateTimeIn.CheckBox = True
'        dtpDateTimeOut.CheckBox = True
        If mvarLWDHeaderID = TabHeaderId(C_TAB_TIME) Then Exit Sub
    End If
    
    'Convert TIME Info Tab Captions if not already converted
    If InStr(lblTotDrillingTime.Caption, "(x)") > 0 Then
        sCap = lblTotDrillingTime.Caption
        lblTotDrillingTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotDrillingTime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblTotWipingTime.Caption
        lblTotWipingTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotWipingTime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblTotTrippingTime.Caption
        lblTotTrippingTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotTrippingTime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblTotDownTime.Caption
        lblTotDownTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotDownTime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblTotInvisibleLostTime.Caption
        lblTotInvisibleLostTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotInvisibleLostTime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblTotLostTime.Caption
        lblTotLostTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotLostTime") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblTotPumpTime.Caption
        lblTotPumpTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TIME_DATA", "TotPumpTime") & Mid(sCap, InStr(sCap, "(x") + 2)
    End If
    
    'Clear All Existing information from Time Tab
'    dtpDateTimeIn = Now 'Null
'    dtpDateTimeOut = Now 'Null

    'Clear All Existing information from Time Tab
    dtpDateTimeIn = Null
    dtpDateTimeOut = Null
        
    txtTotDrillingTime.Text = ""
    txtTotWipingTime.Text = ""
    txtTotTrippingTime.Text = ""
    txtTotDownTime.Text = ""
    txtTotInvisibleLostTime.Text = ""
    txtTotLostTime.Text = ""
    txtTotPumpTime.Text = ""
    
    'If no runs for hole then exit
    If Len(mvarLWDHeaderID) = 0 Then GoTo exit_sub

    Set rs_Time = Nothing
   
    sSql = "SELECT TD.TimeData_ID, TD.Well_ID, TD.Hole_ID, TD.LWDHeader_ID, " _
        & " TD.DateTimeIn, TD.DateTimeOut, " _
        & " TD.TotDrillingTime, TD.TotWipingTime, TD.TotTrippingTime, TD.TotDownTime, TD.TotInvisibleLostTime, TD.TotLostTime, TD.TotPumpTime  " _
        & " FROM LWD_TIME_DATA TD " _
        & " WHERE TD.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)
    
    RWEB_Open

    Set rs_Time = New ADODB.Recordset
    rs_Time.CursorLocation = adUseClient
    rs_Time.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Time.ActiveConnection = Nothing
    RWEB_Close
    
    TabHeaderId(C_TAB_TIME) = mvarLWDHeaderID
    
    If Not rs_Time.EOF Then
        dtpDateTimeIn.Value = IIf(IsNull(rs_Time.Fields("DateTimeIn").Value), Null, rs_Time.Fields("DateTimeIn").Value)
        'dtpDateTimeIn.Value = IIf(IsNull(rs_Time.Fields("DateTimeIn").Value), Now(), rs_Time.Fields("DateTimeIn").Value)
        dtpDateTimeIn.DataChanged = False
        dtpDateTimeOut.Value = IIf(IsNull(rs_Time.Fields("DateTimeOut").Value), Null, rs_Time.Fields("DateTimeOut").Value)
        'dtpDateTimeOut.Value = IIf(IsNull(rs_Time.Fields("DateTimeOut").Value), Now, rs_Time.Fields("DateTimeOut").Value)
        dtpDateTimeOut.DataChanged = False
        X = cu.getX(rs_Time.Fields("TotDrillingTime").Properties("BASETABLENAME").Value, "TotDrillingTime", rs_Time.Fields("TotDrillingTime").Value)
        txtTotDrillingTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotDrillingTime.DataChanged = False
        X = cu.getX(rs_Time.Fields("TotWipingTime").Properties("BASETABLENAME").Value, "TotWipingTime", rs_Time.Fields("TotWipingTime").Value)
        txtTotWipingTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotWipingTime.DataChanged = False
        X = cu.getX(rs_Time.Fields("TotTrippingTime").Properties("BASETABLENAME").Value, "TotTrippingTime", rs_Time.Fields("TotTrippingTime").Value)
        txtTotTrippingTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotTrippingTime.DataChanged = False
        X = cu.getX(rs_Time.Fields("TotDownTime").Properties("BASETABLENAME").Value, "TotDownTime", rs_Time.Fields("TotDownTime").Value)
        txtTotDownTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotDownTime.DataChanged = False
        
        X = cu.getX(rs_Time.Fields("TotInvisibleLostTime").Properties("BASETABLENAME").Value, "TotInvisibleLostTime", rs_Time.Fields("TotInvisibleLostTime").Value)
        txtTotInvisibleLostTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotInvisibleLostTime.DataChanged = False
        
        X = cu.getX(rs_Time.Fields("TotLostTime").Properties("BASETABLENAME").Value, "TotLostTime", rs_Time.Fields("TotLostTime").Value)
        txtTotLostTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotLostTime.DataChanged = False
        X = cu.getX(rs_Time.Fields("TotPumpTime").Properties("BASETABLENAME").Value, "TotPumpTime", rs_Time.Fields("TotPumpTime").Value)
        txtTotPumpTime.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtTotPumpTime.DataChanged = False
    

    End If

exit_sub:
    cmdSaveTime.Enabled = False
    Set rs_Time = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadTimeInfo"
    Resume exit_sub

End Sub



Private Sub LoadHeaderInfo()
    Dim sSql As String
    Dim i As Integer
    Dim X As Variant
    Dim sCap As String
    Dim rs_Header As ADODB.Recordset
    
    On Error GoTo err_handler
    
    'If same run exit
    If Len(TabHeaderId(C_TAB_HEADER)) > 0 Then
        If mvarLWDHeaderID = TabHeaderId(C_TAB_HEADER) Then Exit Sub
    End If
    
    
    'Convert Header Tab Label Captions if not already converted
    If InStr(lblLWDCsgShoe.Caption, "(x)") > 0 Then
        sCap = lblLWDCsgShoe.Caption
        lblLWDCsgShoe.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HEADER", "LWDCsgShoe") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblLWDpipTag.Caption
        lblLWDpipTag.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HEADER", "LWDpipTag") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblMaxCircBHT.Caption
        lblMaxCircBHT.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_HEADER", "MaxCircBHT") & Mid(sCap, InStr(sCap, "(x") + 2)
    End If

    'Clear All Existing information from Header Frame
    txtRunNo.Text = ""
    txtBitRunNo = ""
    mvarBitRunId = ""
    txtMaxCircBHT.Text = ""
    txtSCRunNo.Text = ""
    txtLWDpipTag.Text = ""
    txtLWDCsgShoe.Text = ""
    dtpServiceDate.Value = Now()
    Set XCont = New XArrayDB
    XCont.ReDim 0, 0, 0, 0
    XCont(0, 0) = ""
    Set dbContractorName.Array = XCont
    dbContractorName.ReBind
    dbContractorName_DataChanged = False
    txtEngineers.Text = ""
    txtWitnesses.Text = "" 'YFC20251016 Add Witnesses====
    txtComments.Text = ""
    txtToolStringDesc.Text = "Tool String"
    
    'If no runs for hole then exit
    If Len(mvarLWDHeaderID) = 0 Then GoTo exit_sub
        
    Set rs_Header = Nothing
   
    'YFC20251016 Add Witnesses====
    sSql = "SELECT  HE.LWDHeader_ID, HE.Well_ID, HE.Hole_ID, HE.ServiceDate, HE.ServiceCo_ID, MC.ContractorName, HE.RunNo, HE.SCRunNo, " _
        & " HE.BitRun_ID, HE.MaxCircBHT, HE.LWDCsgShoe, HE.LWDpipTag, HE.Engineers, HE.Witnesses, HE.Comments, HE.ToolString_Desc " _
        & " FROM (LWD_HEADER HE " _
        & " LEFT JOIN LU_MASTERCONTRACTORS MC ON HE.ServiceCo_ID = MC.ContractorId) " _
        & " WHERE HE.Hole_Id = " & SqlChar(mvarHoleID) _
        & " AND HE.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)

    RWEB_Open

    Set rs_Header = New ADODB.Recordset
    'rs_Header.CursorLocation = adUseClient
    rs_Header.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    'rs_Header.Properties("Unique Rows").Value = True
    Set rs_Header.ActiveConnection = Nothing
    RWEB_Close
    
    If Not rs_Header.EOF Then
        txtRunNo.Text = IIf(IsNull(rs_Header.Fields("RunNo").Value), "", rs_Header.Fields("RunNo").Value)
        txtRunNo.DataChanged = False
        TabHeaderId(C_TAB_HEADER) = mvarLWDHeaderID
        txtSCRunNo.Text = IIf(IsNull(rs_Header.Fields("SCRunNo").Value), "", rs_Header.Fields("SCRunNo").Value)
        txtSCRunNo.DataChanged = False
        'Locate current Bit Run
        If Len(rs_Header.Fields("BitRun_ID").Value) > 0 Then
            i = XBitData.Find(0, 0, rs_Header.Fields("BitRun_ID").Value)
            If i >= 0 Then
                mvarBitRunId = rs_Header.Fields("BitRun_ID").Value
                txtBitRunNo.Text = XBitData(i, 1)
                dbBitRun.Bookmark = i
            End If
        End If
        txtBitRunNo.DataChanged = False
        
        X = cu.getX(rs_Header.Fields("MaxCircBHT").Properties("BASETABLENAME").Value, "MaxCircBHT", rs_Header.Fields("MaxCircBHT").Value)
        txtMaxCircBHT.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtMaxCircBHT.DataChanged = False
        X = cu.getX(rs_Header.Fields("LWDpipTag").Properties("BASETABLENAME").Value, "LWDpipTag", rs_Header.Fields("LWDpipTag").Value)
        txtLWDpipTag.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLWDpipTag.DataChanged = False
        X = cu.getX(rs_Header.Fields("LWDCsgShoe").Properties("BASETABLENAME").Value, "LWDCsgShoe", rs_Header.Fields("LWDCsgShoe").Value)
        txtLWDCsgShoe.Text = IIf(IsNull(X), "", Format(X, "0.00"))
        txtLWDCsgShoe.DataChanged = False
        dtpServiceDate.Value = IIf(IsNull(rs_Header.Fields("ServiceDate").Value), Null, rs_Header.Fields("ServiceDate").Value)
        dtpServiceDate.DataChanged = False

        mvarServiceCoID = IIf(IsNull(rs_Header.Fields("ServiceCo_ID").Value), "", rs_Header.Fields("ServiceCo_ID").Value)
            
        Set XCont = New XArrayDB
        XCont.ReDim 0, 0, 0, 0
        XCont(0, 0) = IIf(IsNull(rs_Header.Fields("ContractorName").Value), "", rs_Header.Fields("ContractorName").Value)
        Set dbContractorName.Array = XCont
        dbContractorName.ReBind
        dbContractorName_DataChanged = False
        
        txtToolStringDesc.Text = IIf(IsNull(rs_Header.Fields("ToolString_Desc").Value), "Tool String", rs_Header.Fields("ToolString_Desc").Value)
        txtToolStringDesc.DataChanged = False
        txtEngineers.Text = IIf(IsNull(rs_Header.Fields("Engineers").Value), "", rs_Header.Fields("Engineers").Value)
        txtEngineers.DataChanged = False
        'YFC20251016 Add Witnesses====
        txtWitnesses.Text = IIf(IsNull(rs_Header.Fields("Witnesses").Value), "", rs_Header.Fields("Witnesses").Value)
        txtWitnesses.DataChanged = False
        txtComments.Text = IIf(IsNull(rs_Header.Fields("Comments").Value), "", rs_Header.Fields("Comments").Value)
        txtEngineers.DataChanged = False
        txtWitnesses.DataChanged = False
    End If

    'Initialise save (not required until someone changes the header)

exit_sub:
    cmdSaveHeader.Enabled = False
    Set rs_Header = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadHeaderInfo"
    Resume exit_sub

End Sub


Private Function SaveHeaderInfo() As Boolean

    Dim sSql As String
    Dim rsTmp As ADODB.Recordset
    Dim numitems As Integer
    Dim ConMaxCircBHT As Double
    Dim ConLWDCsgShoe As Double
    Dim ConLWDpipTag As Double


    On Error GoTo err_handler
    SaveHeaderInfo = False
    
    'Convert Measurements
    ConMaxCircBHT = cu.storeY("LWD_Header", "MaxCircBHT", CDbl(IIf(Len(txtMaxCircBHT.Text) = 0, 0, txtMaxCircBHT.Text)))
    ConLWDCsgShoe = cu.storeY("LWD_Header", "LWDCsgShoe", CDbl(IIf(Len(txtLWDCsgShoe.Text) = 0, 0, txtLWDCsgShoe.Text)))
    ConLWDpipTag = cu.storeY("LWD_Header", "LWDpipTag", CDbl(IIf(Len(txtLWDpipTag.Text) = 0, 0, txtLWDpipTag.Text)))
    
    If Len(mvarLWDHeaderID) = 0 Then
        
        sSql = "SELECT MAX(RunNo) as MaxRunNo FROM LWD_HEADER WHERE Hole_ID = " & SqlChar(mvarHoleID)
        Set rsTmp = New ADODB.Recordset
        rsTmp.CursorLocation = adUseClient
        RWEB_Open
        rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        Set rsTmp.ActiveConnection = Nothing
        RWEB_Close
        If IsNull(rsTmp.Fields("MaxRunNo")) Then
             mvarCurRunNo = 1
        Else
             mvarCurRunNo = rsTmp.Fields("MaxRunNo").Value + 1
        End If
        Set rsTmp = Nothing
        
        'YFC20251016 Add Witnesses====
        sSql = "INSERT INTO LWD_HEADER " & _
                " (LWDHeader_ID,Well_ID, Hole_ID, ServiceDate, ServiceCo_ID, " & _
                "  RunNo, SCRunNo, BitRun_ID, MaxCircBHT, " & _
                "  LWDCsgShoe, LWDpipTag, Engineers, Witnesses, " & _
                "  Comments) " & _
                " VALUES ("
                
        'LWDHeader_ID is created automatrically
        sSql = sSql & SqlChar(CreateGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(mvarHoleID) & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & mvarCurRunNo & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL" & ", "
        sSql = sSql & "NULL"
        sSql = sSql & ")"
        
    Else
        If dtpServiceDate.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "ServiceDate = " & IIf(IsNull(dtpServiceDate.Value), "NULL", SqlChar(Format(dtpServiceDate.Value, "dd-MMM-yyyy")))
        End If
        If dbContractorName_DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "ServiceCo_ID = " & SqlChar(mvarServiceCoID)
        End If
        If txtRunNo.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "RunNo = " & txtRunNo.Text
        End If
        If txtSCRunNo.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "SCRunNo = " & SqlChar(txtSCRunNo.Text)
        End If
        If txtBitRunNo.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitRun_ID = " & IIf(Len(mvarBitRunId) = 0, "NULL", SqlChar(mvarBitRunId))
        End If
        If txtMaxCircBHT.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "MaxCircBHT = " & ConMaxCircBHT
        End If
        If txtLWDCsgShoe.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LWDCsgShoe = " & ConLWDCsgShoe
        End If
        If txtLWDpipTag.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "LWDpipTag = " & ConLWDpipTag
        End If
        If txtEngineers.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "Engineers = " & SqlChar(txtEngineers.Text)
        End If
        'YFC20251016 Add Witnesses====
        If txtWitnesses.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "Witnesses = " & SqlChar(txtWitnesses.Text)
        End If
        If txtComments.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "Comments = " & SqlChar(txtComments.Text)
        End If
        If txtToolStringDesc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "ToolString_Desc = " & SqlChar(txtToolStringDesc.Text)
        End If
        sSql = sSql & " WHERE LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)

        sSql = "UPDATE LWD_HEADER SET " & sSql
    End If
    
    RWEB_Open
    cnRweb.Execute sSql
    SaveHeaderInfo = True

exit_function:
    RWEB_Close
    Set rsTmp = Nothing
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveHeaderInfo"
    Resume exit_function
    
End Function

Private Function SaveToolInfo() As Boolean
    Dim sSql As String
    Dim numitems As Integer
    Dim ConDistanceToBit As Double
    Dim ConDataRate As Double
    Dim ConDataDensity As Double


    On Error GoTo err_handler
    SaveToolInfo = False
    
    'Convert Measurements
    ConDistanceToBit = cu.storeY("LWD_TOOLS", "DistanceToBit", CDbl(IIf(Len(txtDistToBit.Text) = 0, 0, txtDistToBit.Text)))
    ConDataRate = cu.storeY("LWD_TOOLS", "DataRate", CDbl(IIf(Len(txtDataRate.Text) = 0, 0, txtDataRate.Text)))
    ConDataDensity = cu.storeY("LWD_TOOLS", "DataDensity", CDbl(IIf(Len(txtDataDensity.Text) = 0, 0, txtDataDensity.Text)))
    
    sSql = ""
    If txtDistToBit.DataChanged Then
        If Len(sSql) > 0 Then sSql = sSql & ", "
        sSql = sSql & "DistanceToBit = " & ConDistanceToBit
    End If
    If txtDataRate.DataChanged Then
        If Len(sSql) > 0 Then sSql = sSql & ", "
        sSql = sSql & "DataRate = " & ConDataRate
    End If
    If txtDataDensity.DataChanged Then
        If Len(sSql) > 0 Then sSql = sSql & ", "
        sSql = sSql & "DataDensity = " & ConDataDensity
    End If
    
'    If cboMeasType.DataChanged Then
'       If Len(sSQL) > 0 Then sSQL = sSQL & ", "
'       sSQL = sSQL & "ToolMeasType_ID = " & sqlchar(MeasTypeArr(cboMeasType.ListIndex))
'    End If

    If txtSerialNo.DataChanged Then
        If Len(sSql) > 0 Then sSql = sSql & ", "
        sSql = sSql & "ToolSN = " & SqlChar(txtSerialNo.Text)
    End If
    If txtModelNo.DataChanged Then
        If Len(sSql) > 0 Then sSql = sSql & ", "
        sSql = sSql & "ToolMN = " & SqlChar(txtModelNo.Text)
    End If
    
    sSql = sSql & " WHERE Tool_ID = " & SqlChar(mvarToolID)

    sSql = "UPDATE LWD_TOOLS SET " & sSql
    
    RWEB_Open
    cnRweb.Execute sSql
    
    SaveToolInfo = True

exit_function:
    RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveToolInfo"
    Resume exit_function
Resume
End Function

Private Function SaveTelemetryInfo(Optional LWDHeaderID As String = "") As Boolean
    Dim sSql As String
    Dim ConValue As Variant


    On Error GoTo err_handler
    SaveTelemetryInfo = False
    
    If Len(LWDHeaderID) > 0 Then
        
        sSql = "INSERT INTO LWD_TELEMETRY " & _
                " (Telemetry_ID,Well_ID, Hole_ID, LWDHeader_ID) " & _
                " VALUES ("
                
        'Telemetry_ID is created automatically
        sSql = sSql & SqlChar(CreateGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(mvarHoleID) & ", "
        sSql = sSql & SqlChar(LWDHeaderID)
        sSql = sSql & ")"
        
    Else
        
        
        If cboTelType.DataChanged Then
           If Len(sSql) > 0 Then sSql = sSql & ", "
           sSql = sSql & "TelemetryType_ID = " & SqlChar(TelTypeArr(cboTelType.ListIndex))
        End If
        
        If txtTelemetryRate.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "TelemetryRate = " & CDbl(IIf(Len(txtTelemetryRate.Text) = 0, 0, txtTelemetryRate.Text))
        End If
        If txtMinFlowRate.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "MinFlowRate", CDbl(IIf(Len(txtMinFlowRate.Text) = 0, 0, txtMinFlowRate.Text)))
            sSql = sSql & "MinFlowRate = " & ConValue
        End If
        If txtExpectedFlowRate.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "ExpectedFlowRate", CDbl(IIf(Len(txtExpectedFlowRate.Text) = 0, 0, txtExpectedFlowRate.Text)))
            sSql = sSql & "ExpectedFlowRate = " & ConValue
        End If
        If txtChokeSize.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "ChokeSize", CDbl(IIf(Len(txtChokeSize.Text) = 0, 0, txtChokeSize.Text)))
            sSql = sSql & "ChokeSize = " & ConValue
        End If
        If txtPressureDrop.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "PressureDrop", CDbl(IIf(Len(txtPressureDrop.Text) = 0, 0, txtPressureDrop.Text)))
            sSql = sSql & "PressureDrop = " & ConValue
        End If
        If txtMaxExpectedROP.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "MaxExpectedROP", CDbl(IIf(Len(txtMaxExpectedROP.Text) = 0, 0, txtMaxExpectedROP.Text)))
            sSql = sSql & "MaxExpectedROP = " & ConValue
        End If
        If optPulserPowerTypeChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            'YFC 20241230 Update jika nilai PulserPowerType = null maka isi option checked yang both, jika nilai PulserPowerType = 1 maka option checked battery , jika nilai PulserPowerType = 0 maka option checked turbine
            If optPulserPowerType(0).Value Then
               sSql = sSql & "PulserPowerType = 1"
            ElseIf optPulserPowerType(1).Value Then
               sSql = sSql & "PulserPowerType = 0"
            ElseIf optPulserPowerType(2).Value Then
               sSql = sSql & "PulserPowerType = null"
            End If
            'sSql = sSql & "PulserPowerType = " & IIf(optPulserPowerType(0).value, 1, 0)
        End If
        If txtPulserFreq.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "PulserFreq", CDbl(IIf(Len(txtPulserFreq.Text) = 0, 0, txtPulserFreq.Text)))
            sSql = sSql & "PulserFreq = " & ConValue
        End If
        If txtPulserAh_In.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "PulserAh_In", CDbl(IIf(Len(txtPulserAh_In.Text) = 0, 0, txtPulserAh_In.Text)))
            sSql = sSql & "PulserAh_In = " & ConValue
        End If
        If txtPulserAh_Out.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "PulserAh_Out", CDbl(IIf(Len(txtPulserAh_Out.Text) = 0, 0, txtPulserAh_Out.Text)))
            sSql = sSql & "PulserAh_Out = " & ConValue
        End If
        
        If optToolPowerChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            'YFC 20241230 Update jika nilai ToolPower = null maka isi option checked yang both, jika nilai ToolPower = 1 maka option checked battery , jika nilai ToolPower = 0 maka option checked turbine
            If optToolPower(0).Value Then
               sSql = sSql & "ToolPower = 1"
            ElseIf optToolPower(1).Value Then
               sSql = sSql & "ToolPower = 0"
            ElseIf optToolPower(2).Value Then
               sSql = sSql & "ToolPower = null"
            End If
            'sSql = sSql & "ToolPower = " & IIf(optToolPower(0).value, 1, 0)
        End If
        If txtToolBatteryType.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "ToolBatteryType = " & SqlChar(txtToolBatteryType.Text)
        End If
        If txtToolBatteryAh_In.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "ToolBatteryAh_In", CDbl(IIf(Len(txtToolBatteryAh_In.Text) = 0, 0, txtToolBatteryAh_In.Text)))
            sSql = sSql & "ToolBatteryAh_In = " & ConValue
        End If
        If txtToolBatteryAh_Out.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "ToolBatteryAh_Out", CDbl(IIf(Len(txtToolBatteryAh_Out.Text) = 0, 0, txtToolBatteryAh_Out.Text)))
            sSql = sSql & "ToolBatteryAh_Out = " & ConValue
        End If
        If txtStartTimeDelay.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TELEMETRY", "StartTimeDelay", CDbl(IIf(Len(txtStartTimeDelay.Text) = 0, 0, txtStartTimeDelay.Text)))
            sSql = sSql & "StartTimeDelay = " & ConValue
        End If
        If txtToolMemoryIn.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "ToolMemoryIn = " & CDbl(IIf(Len(txtToolMemoryIn.Text) = 0, 0, txtToolMemoryIn.Text))
        End If
        
        sSql = sSql & " WHERE LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)
    
        sSql = "UPDATE LWD_TELEMETRY SET " & sSql
    
    End If
    
    RWEB_Open
    cnRweb.Execute sSql
    
    SaveTelemetryInfo = True

exit_function:
    RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveTelemetryInfo"
    Resume exit_function

End Function

Private Function SaveMudInfo(Optional LWDHeaderID As String = "") As Boolean
    Dim sSql As String
    Dim ConValue As Variant
    Dim tmpGUID As String
    Dim InTrans As Boolean

    On Error GoTo err_handler
    SaveMudInfo = False
    
    If Len(LWDHeaderID) > 0 Then
        tmpGUID = CreateGUID
        
        sSql = "INSERT INTO MUD_DATA " & _
                " (MudData_ID, Well_ID, Hole_ID) " & _
                " VALUES ("
                
        'LWDHeader_ID is created automatrically
        sSql = sSql & SqlChar(tmpGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(mvarHoleID)
        sSql = sSql & ")"
        
        RWEB_Open
        cnRweb.BeginTrans
        InTrans = True
        cnRweb.Execute sSql
        
        sSql = "UPDATE LWD_HEADER SET MudData_ID = " & SqlChar(tmpGUID) & " WHERE LWDHeader_ID = " & SqlChar(LWDHeaderID)
        cnRweb.Execute sSql
        cnRweb.CommitTrans
        InTrans = False
        
    Else
    
        If optMudTypeChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "MudType = " & IIf(optMudType(0).Value, 1, 0)
        End If
        If txtMudName.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "MudName = " & SqlChar(txtMudName.Text)
        End If
        If txtMudWeight.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "MudWeight", CDbl(IIf(Len(txtMudWeight.Text) = 0, 0, txtMudWeight.Text)))
            sSql = sSql & "MudWeight = " & ConValue
        End If
        If txtMudWeightMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "MudWeightMin", CDbl(IIf(Len(txtMudWeightMin.Text) = 0, 0, txtMudWeightMin.Text)))
            sSql = sSql & "MudWeightMin = " & ConValue
        End If
        If txtMudWeightMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "MudWeightMax", CDbl(IIf(Len(txtMudWeightMax.Text) = 0, 0, txtMudWeightMax.Text)))
            sSql = sSql & "MudWeightMax = " & ConValue
        End If
        
        If txtFViscosity.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FViscosity", CDbl(IIf(Len(txtFViscosity.Text) = 0, 0, txtFViscosity.Text)))
            sSql = sSql & "FViscosity = " & ConValue
        End If
        If txtFViscosityMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FViscosityMin", CDbl(IIf(Len(txtFViscosityMin.Text) = 0, 0, txtFViscosityMin.Text)))
            sSql = sSql & "FViscosityMin = " & ConValue
        End If
        If txtFViscosityMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FViscosityMax", CDbl(IIf(Len(txtFViscosityMax.Text) = 0, 0, txtFViscosityMax.Text)))
            sSql = sSql & "FViscosityMax = " & ConValue
        End If
        
        If txtChlorides.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Chlorides", CDbl(IIf(Len(txtChlorides.Text) = 0, 0, txtChlorides.Text)))
            sSql = sSql & "Chlorides = " & ConValue
        End If
        If txtChloridesMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "ChloridesMin", CDbl(IIf(Len(txtChloridesMin.Text) = 0, 0, txtChloridesMin.Text)))
            sSql = sSql & "ChloridesMin = " & ConValue
        End If
        If txtChloridesMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "ChloridesMax", CDbl(IIf(Len(txtChloridesMax.Text) = 0, 0, txtChloridesMax.Text)))
            sSql = sSql & "ChloridesMax = " & ConValue
        End If
        
        If txtCorr_Solids_pc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Corr_Solids_pc", CDbl(IIf(Len(txtCorr_Solids_pc.Text) = 0, 0, txtCorr_Solids_pc.Text)))
            sSql = sSql & "Corr_Solids_pc = " & ConValue
        End If
        If txtCorr_Solids_pcMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Corr_Solids_pcMin", CDbl(IIf(Len(txtCorr_Solids_pcMin.Text) = 0, 0, txtCorr_Solids_pcMin.Text)))
            sSql = sSql & "Corr_Solids_pcMin = " & ConValue
        End If
        If txtCorr_Solids_pcMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Corr_Solids_pcMax", CDbl(IIf(Len(txtCorr_Solids_pcMax.Text) = 0, 0, txtCorr_Solids_pcMax.Text)))
            sSql = sSql & "Corr_Solids_pcMax = " & ConValue
        End If
        
        If txtKCL_pc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "KCL_pc", CDbl(IIf(Len(txtKCL_pc.Text) = 0, 0, txtKCL_pc.Text)))
            sSql = sSql & "KCL_pc = " & ConValue
        End If
        If txtKCL_pcMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "KCL_pcMin", CDbl(IIf(Len(txtKCL_pcMin.Text) = 0, 0, txtKCL_pcMin.Text)))
            sSql = sSql & "KCL_pcMin = " & ConValue
        End If
        If txtKCL_pcMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "KCL_pcMax", CDbl(IIf(Len(txtKCL_pcMax.Text) = 0, 0, txtKCL_pcMax.Text)))
            sSql = sSql & "KCL_pcMax = " & ConValue
        End If
        
        If txtHGS_pc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "HGS_pc", CDbl(IIf(Len(txtHGS_pc.Text) = 0, 0, txtHGS_pc.Text)))
            sSql = sSql & "HGS_pc = " & ConValue
        End If
        If txtHGS_pcMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "HGS_pcMin", CDbl(IIf(Len(txtHGS_pcMin.Text) = 0, 0, txtHGS_pcMin.Text)))
            sSql = sSql & "HGS_pcMin = " & ConValue
        End If
        If txtHGS_pcMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "HGS_pcMax", CDbl(IIf(Len(txtHGS_pcMax.Text) = 0, 0, txtHGS_pcMax.Text)))
            sSql = sSql & "HGS_pcMax = " & ConValue
        End If
        
        If txtLCM.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "LCM", CDbl(IIf(Len(txtLCM.Text) = 0, 0, txtLCM.Text)))
            sSql = sSql & "LCM = " & ConValue
        End If
        If txtLCMMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "LCMMin", CDbl(IIf(Len(txtLCMMin.Text) = 0, 0, txtLCMMin.Text)))
            sSql = sSql & "LCMMin = " & ConValue
        End If
        If txtLCMMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "LCMMax", CDbl(IIf(Len(txtLCMMax.Text) = 0, 0, txtLCMMax.Text)))
            sSql = sSql & "LCMMax = " & ConValue
        End If
        
        If txtFL_HPHT.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FL_HPHT", CDbl(IIf(Len(txtFL_HPHT.Text) = 0, 0, txtFL_HPHT.Text)))
            sSql = sSql & "FL_HPHT = " & ConValue
        End If
        If txtFL_HPHTMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FL_HPHTMin", CDbl(IIf(Len(txtFL_HPHTMin.Text) = 0, 0, txtFL_HPHTMin.Text)))
            sSql = sSql & "FL_HPHTMin = " & ConValue
        End If
        If txtFL_HPHTMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FL_HPHTMax", CDbl(IIf(Len(txtFL_HPHTMax.Text) = 0, 0, txtFL_HPHTMax.Text)))
            sSql = sSql & "FL_HPHTMax = " & ConValue
        End If
        
        If txtFL_API.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FL_API", CDbl(IIf(Len(txtFL_API.Text) = 0, 0, txtFL_API.Text)))
            sSql = sSql & "FL_API = " & ConValue
        End If
        If txtFL_APIMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FL_APIMin", CDbl(IIf(Len(txtFL_APIMin.Text) = 0, 0, txtFL_APIMin.Text)))
            sSql = sSql & "FL_APIMin = " & ConValue
        End If
        If txtFL_APIMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "FL_APIMax", CDbl(IIf(Len(txtFL_APIMax.Text) = 0, 0, txtFL_APIMax.Text)))
            sSql = sSql & "FL_APIMax = " & ConValue
        End If
        
        If txtRm.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Rm", CDbl(IIf(Len(txtRm.Text) = 0, 0, txtRm.Text)))
            sSql = sSql & "Rm = " & ConValue
        End If
        If txtRm_Temp.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Rm_Temp", CDbl(IIf(Len(txtRm_Temp.Text) = 0, 0, txtRm_Temp.Text)))
            sSql = sSql & "Rm_Temp = " & ConValue
        End If
        If txtRmc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Rmc", CDbl(IIf(Len(txtRmc.Text) = 0, 0, txtRmc.Text)))
            sSql = sSql & "Rmc = " & ConValue
        End If
        If txtRmc_Temp.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Rmc_Temp", CDbl(IIf(Len(txtRmc_Temp.Text) = 0, 0, txtRmc_Temp.Text)))
            sSql = sSql & "Rmc_Temp = " & ConValue
        End If
        If txtRmf.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Rmf", CDbl(IIf(Len(txtRmf.Text) = 0, 0, txtRmf.Text)))
            sSql = sSql & "Rmf = " & ConValue
        End If
        If txtRmf_Temp.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Rmf_Temp", CDbl(IIf(Len(txtRmf_Temp.Text) = 0, 0, txtRmf_Temp.Text)))
            sSql = sSql & "Rmf_Temp = " & ConValue
        End If
       
        If txtPViscosity.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "PViscosity", CDbl(IIf(Len(txtPViscosity.Text) = 0, 0, txtPViscosity.Text)))
            sSql = sSql & "PViscosity = " & ConValue
        End If
        If txtPViscosityMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "PViscosityMin", CDbl(IIf(Len(txtPViscosityMin.Text) = 0, 0, txtPViscosityMin.Text)))
            sSql = sSql & "PViscosityMin = " & ConValue
        End If
        If txtPViscosityMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "PViscosityMax", CDbl(IIf(Len(txtPViscosityMax.Text) = 0, 0, txtPViscosityMax.Text)))
            sSql = sSql & "PViscosityMax = " & ConValue
        End If
        
        If txtYieldPoint.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "YieldPoint", CDbl(IIf(Len(txtYieldPoint.Text) = 0, 0, txtYieldPoint.Text)))
            sSql = sSql & "YieldPoint = " & ConValue
        End If
        If txtYieldPointMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "YieldPointMin", CDbl(IIf(Len(txtYieldPointMin.Text) = 0, 0, txtYieldPointMin.Text)))
            sSql = sSql & "YieldPointMin = " & ConValue
        End If
        If txtYieldPointMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "YieldPointMax", CDbl(IIf(Len(txtYieldPointMax.Text) = 0, 0, txtYieldPointMax.Text)))
            sSql = sSql & "YieldPointMax = " & ConValue
        End If
       
        If txtPH.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = CDbl(IIf(Len(txtPH.Text) = 0, 0, txtPH.Text))
            sSql = sSql & "PH = " & ConValue
        End If
        If txtPH.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = CDbl(IIf(Len(txtPHMin.Text) = 0, 0, txtPHMin.Text))
            sSql = sSql & "PHMin = " & ConValue
        End If
        If txtPH.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = CDbl(IIf(Len(txtPHMax.Text) = 0, 0, txtPHMax.Text))
            sSql = sSql & "PHMax = " & ConValue
        End If
        
        If txtOil_pc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Oil_pc", CDbl(IIf(Len(txtOil_pc.Text) = 0, 0, txtOil_pc.Text)))
            sSql = sSql & "Oil_pc = " & ConValue
        End If
        If txtOil_pcMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Oil_pc", CDbl(IIf(Len(txtOil_pcMin.Text) = 0, 0, txtOil_pcMin.Text)))
            sSql = sSql & "Oil_pcMin = " & ConValue
        End If
        If txtOil_pcMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Oil_pcMax", CDbl(IIf(Len(txtOil_pcMax.Text) = 0, 0, txtOil_pcMax.Text)))
            sSql = sSql & "Oil_pcMax = " & ConValue
        End If
        
        If txtWater_pc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Water_pc", CDbl(IIf(Len(txtWater_pc.Text) = 0, 0, txtWater_pc.Text)))
            sSql = sSql & "Water_pc = " & ConValue
        End If
        If txtWater_pcMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Water_pcMin", CDbl(IIf(Len(txtWater_pcMin.Text) = 0, 0, txtWater_pcMin.Text)))
            sSql = sSql & "Water_pcMin = " & ConValue
        End If
        If txtWater_pcMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Water_pcMax", CDbl(IIf(Len(txtWater_pcMax.Text) = 0, 0, txtWater_pcMax.Text)))
            sSql = sSql & "Water_pcMax = " & ConValue
        End If
        
        If txtCaCl2Water.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "CaCl2_Water", CDbl(IIf(Len(txtCaCl2Water.Text) = 0, 0, txtCaCl2Water.Text)))
            sSql = sSql & "CaCl2_Water = " & ConValue
        End If
        If txtCaCl2WaterMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "CaCl2_WaterMin", CDbl(IIf(Len(txtCaCl2WaterMin.Text) = 0, 0, txtCaCl2WaterMin.Text)))
            sSql = sSql & "CaCl2_WaterMin = " & ConValue
        End If
        If txtCaCl2WaterMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "CaCl2_WaterMax", CDbl(IIf(Len(txtCaCl2WaterMax.Text) = 0, 0, txtCaCl2WaterMax.Text)))
            sSql = sSql & "CaCl2_WaterMax = " & ConValue
        End If
         
        If txtElectricalStability.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "ElectricalStability", CDbl(IIf(Len(txtElectricalStability.Text) = 0, 0, txtElectricalStability.Text)))
            sSql = sSql & "ElectricalStability = " & ConValue
        End If
        If txtElectricalStabilityMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "ElectricalStabilityMin", CDbl(IIf(Len(txtElectricalStabilityMin.Text) = 0, 0, txtElectricalStabilityMin.Text)))
            sSql = sSql & "ElectricalStabilityMin = " & ConValue
        End If
        If txtElectricalStabilityMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "ElectricalStabilityMax", CDbl(IIf(Len(txtElectricalStabilityMax.Text) = 0, 0, txtElectricalStabilityMax.Text)))
            sSql = sSql & "ElectricalStabilityMax = " & ConValue
        End If
        
        If txtWaterPhaseSal.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "WaterPhaseSal", CDbl(IIf(Len(txtWaterPhaseSal.Text) = 0, 0, txtWaterPhaseSal.Text)))
            sSql = sSql & "WaterPhaseSal = " & ConValue
        End If
        If txtWaterPhaseSalMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "WaterPhaseSalMin", CDbl(IIf(Len(txtWaterPhaseSalMin.Text) = 0, 0, txtWaterPhaseSalMin.Text)))
            sSql = sSql & "WaterPhaseSalMin = " & ConValue
        End If
        If txtWaterPhaseSalMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "WaterPhaseSalMax", CDbl(IIf(Len(txtWaterPhaseSalMax.Text) = 0, 0, txtWaterPhaseSalMax.Text)))
            sSql = sSql & "WaterPhaseSalMax = " & ConValue
        End If
        
        Dim strEsterWaterRatio As String
        strEsterWaterRatio = txtEsterWaterRatio.Text & ":" & txtWaterRatio.Text
        If txtEsterWaterRatio.DataChanged Or txtWaterRatio.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            'ConValue = CDbl(IIf(Len(txtEsterWaterRatio.Text) = 0, 0, txtEsterWaterRatio.Text))
            'sSql = sSql & "EsterWaterRatio = " & SqlChar(txtEsterWaterRatio.Text)
            sSql = sSql & "EsterWaterRatio = " & SqlChar(strEsterWaterRatio)
        End If
        Dim strEsterWaterRatioMin As String
        strEsterWaterRatioMin = txtEsterWaterRatioMin.Text & ":" & txtWaterRatioMin.Text
        If txtEsterWaterRatioMin.DataChanged Or txtWaterRatioMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            'ConValue = CDbl(IIf(Len(txtEsterWaterRatioMin.Text) = 0, 0, txtEsterWaterRatioMin.Text))
            'sSql = sSql & "EsterWaterRatioMin = " & SqlChar(txtEsterWaterRatio.Text)
            sSql = sSql & "EsterWaterRatioMin = " & SqlChar(strEsterWaterRatioMin)
        End If
        Dim strEsterWaterRatioMax As String
        strEsterWaterRatioMax = txtEsterWaterRatioMax.Text & ":" & txtWaterRatioMax.Text
        If txtEsterWaterRatioMax.DataChanged Or txtWaterRatioMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            'ConValue = CDbl(IIf(Len(txtEsterWaterRatioMax.Text) = 0, 0, txtEsterWaterRatioMax.Text))
            'sSql = sSql & "EsterWaterRatioMax = " & SqlChar(txtEsterWaterRatio.Text)
            sSql = sSql & "EsterWaterRatioMax = " & SqlChar(strEsterWaterRatioMax)
        End If
        
        If txtCaCl2.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "CaCl2", CDbl(IIf(Len(txtCaCl2.Text) = 0, 0, txtCaCl2.Text)))
            sSql = sSql & "CaCl2 = " & ConValue
        End If
        If txtCaCl2Min.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "CaCl2Min", CDbl(IIf(Len(txtCaCl2Min.Text) = 0, 0, txtCaCl2Min.Text)))
            sSql = sSql & "CaCl2Min = " & ConValue
        End If
        If txtCaCl2Max.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "CaCl2Max", CDbl(IIf(Len(txtCaCl2Max.Text) = 0, 0, txtCaCl2Max.Text)))
            sSql = sSql & "CaCl2Max = " & ConValue
        End If
        
        If txtHotMudWeight.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "HotMudWeight", CDbl(IIf(Len(txtHotMudWeight.Text) = 0, 0, txtHotMudWeight.Text)))
            sSql = sSql & "HotMudWeight = " & ConValue
        End If
        If txtHotMudWeightMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "HotMudWeightMin", CDbl(IIf(Len(txtHotMudWeightMin.Text) = 0, 0, txtHotMudWeightMin.Text)))
            sSql = sSql & "HotMudWeightMin = " & ConValue
        End If
        If txtHotMudWeightMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "HotMudWeightMax", CDbl(IIf(Len(txtHotMudWeightMax.Text) = 0, 0, txtHotMudWeightMax.Text)))
            sSql = sSql & "HotMudWeightMax = " & ConValue
        End If
        
        If txtAlkalinity.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Alkalinity", CDbl(IIf(Len(txtAlkalinity.Text) = 0, 0, txtAlkalinity.Text)))
            sSql = sSql & "Alkalinity = " & ConValue
        End If
        If txtAlkalinityMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "AlkalinityMin", CDbl(IIf(Len(txtAlkalinityMin.Text) = 0, 0, txtAlkalinityMin.Text)))
            sSql = sSql & "AlkalinityMin = " & ConValue
        End If
        If txtAlkalinityMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "AlkalinityMax", CDbl(IIf(Len(txtAlkalinityMax.Text) = 0, 0, txtAlkalinityMax.Text)))
            sSql = sSql & "AlkalinityMax = " & ConValue
        End If
        
        If txtLime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "Lime", CDbl(IIf(Len(txtLime.Text) = 0, 0, txtLime.Text)))
            sSql = sSql & "Lime = " & ConValue
        End If
        If txtLimeMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "LimeMin", CDbl(IIf(Len(txtLimeMin.Text) = 0, 0, txtLimeMin.Text)))
            sSql = sSql & "LimeMin = " & ConValue
        End If
        If txtLimeMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "LimeMax", CDbl(IIf(Len(txtLimeMax.Text) = 0, 0, txtLimeMax.Text)))
            sSql = sSql & "LimeMax = " & ConValue
        End If
        
        If txtNaCl.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "NaCl", CDbl(IIf(Len(txtNaCl.Text) = 0, 0, txtNaCl.Text)))
            sSql = sSql & "NaCl = " & ConValue
        End If
        If txtNaClMin.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "NaClMin", CDbl(IIf(Len(txtNaClMin.Text) = 0, 0, txtNaClMin.Text)))
            sSql = sSql & "NaClMin = " & ConValue
        End If
        If txtNaClMax.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("MUD_DATA", "NaClMax", CDbl(IIf(Len(txtNaClMax.Text) = 0, 0, txtNaClMax.Text)))
            sSql = sSql & "NaClMax = " & ConValue
        End If
       
        sSql = "UPDATE MUD_DATA SET " & sSql
        
        sSql = sSql & " FROM LWD_HEADER WHERE MUD_DATA.MudData_Id = LWD_HEADER.MudData_ID AND LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)
    
        RWEB_Open
        cnRweb.Execute sSql
    
    End If
    
    
    SaveMudInfo = True

exit_function:
    If InTrans Then cnRweb.RollbackTrans
    RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveMudInfo"
    Resume exit_function

End Function


Private Function SaveHoleInfo(Optional LWDHeaderID As String = "") As Boolean
    Dim sSql As String
    Dim ConValue As Variant


    On Error GoTo err_handler
    SaveHoleInfo = False
    
    'If initial save on creating a new run
    If Len(LWDHeaderID) > 0 Then
        
        sSql = "INSERT INTO LWD_HOLE_DATA " & _
                " (HoleData_ID,Well_ID, Hole_ID, LWDHeader_ID) " & _
                " VALUES ("
                
        'HoleData_ID is created automatrically
        sSql = sSql & SqlChar(CreateGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(mvarHoleID) & ", "
        sSql = sSql & SqlChar(LWDHeaderID)
        sSql = sSql & ")"
        
    Else
        
        If txtInclStart.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_HOLE_DATA", "InclStart", CDbl(IIf(Len(txtInclStart.Text) = 0, 0, txtInclStart.Text)))
            sSql = sSql & "InclStart = " & ConValue
        End If
        If txtInclEnd.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_HOLE_DATA", "InclEnd", CDbl(IIf(Len(txtInclEnd.Text) = 0, 0, txtInclEnd.Text)))
            sSql = sSql & "InclEnd = " & ConValue
        End If
        If txtAzStart.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_HOLE_DATA", "AzStart", CDbl(IIf(Len(txtAzStart.Text) = 0, 0, txtAzStart.Text)))
            sSql = sSql & "AzStart = " & ConValue
        End If
        If txtAzEnd.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_HOLE_DATA", "AzEnd", CDbl(IIf(Len(txtAzEnd.Text) = 0, 0, txtAzEnd.Text)))
            sSql = sSql & "AzEnd = " & ConValue
        End If
        If txtHole_Problems.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "Hole_Problems = " & SqlChar(txtHole_Problems.Text)
        End If
        
        sSql = sSql & " WHERE LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)
    
        sSql = "UPDATE LWD_HOLE_DATA SET " & sSql
    
    End If
    
    RWEB_Open
    cnRweb.Execute sSql
    
    SaveHoleInfo = True

exit_function:
    RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveHoleInfo"
    Resume exit_function

End Function

Private Function SaveTimeInfo(Optional LWDHeaderID As String = "") As Boolean
    Dim sSql As String
    Dim ConValue As Variant


    On Error GoTo err_handler
    SaveTimeInfo = False
    
    'If initial save on creating a new run
    If Len(LWDHeaderID) > 0 Then
        
        sSql = "INSERT INTO LWD_TIME_DATA " & _
                " (TimeData_ID,Well_ID, Hole_ID, LWDHeader_ID) " & _
                " VALUES ("
                
        'TimeData_ID is created automatically
        sSql = sSql & SqlChar(CreateGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(mvarHoleID) & ", "
        sSql = sSql & SqlChar(LWDHeaderID)
        sSql = sSql & ")"
        
    Else
        
        If dtpDateTimeIn.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DateTimeIn = " & IIf(IsNull(dtpDateTimeIn.Value), "NULL", SqlChar(Format(dtpDateTimeIn.Value, "dd-Mmm-yyyy hh:mm AM/PM")))
        End If
        If dtpDateTimeOut.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DateTimeOut = " & IIf(IsNull(dtpDateTimeOut.Value), "NULL", SqlChar(Format(dtpDateTimeOut.Value, "dd-Mmm-yyyy hh:mm AM/PM")))
        End If
        If txtTotDrillingTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotDrillingTime", CDbl(IIf(Len(txtTotDrillingTime.Text) = 0, 0, txtTotDrillingTime.Text)))
            sSql = sSql & "TotDrillingTime = " & ConValue
        End If
        If txtTotWipingTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotWipingTime", CDbl(IIf(Len(txtTotWipingTime.Text) = 0, 0, txtTotWipingTime.Text)))
            sSql = sSql & "TotWipingTime = " & ConValue
        End If
        If txtTotTrippingTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotTrippingTime", CDbl(IIf(Len(txtTotTrippingTime.Text) = 0, 0, txtTotTrippingTime.Text)))
            sSql = sSql & "TotTrippingTime = " & ConValue
        End If
        If txtTotDownTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotDownTime", CDbl(IIf(Len(txtTotDownTime.Text) = 0, 0, txtTotDownTime.Text)))
            sSql = sSql & "TotDownTime = " & ConValue
        End If
        If txtTotInvisibleLostTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotInvisibleLostTime", CDbl(IIf(Len(txtTotInvisibleLostTime.Text) = 0, 0, txtTotInvisibleLostTime.Text)))
            sSql = sSql & "TotInvisibleLostTime = " & ConValue
        End If
        If txtTotLostTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotLostTime", CDbl(IIf(Len(txtTotLostTime.Text) = 0, 0, txtTotLostTime.Text)))
            sSql = sSql & "TotLostTime = " & ConValue
        End If
        If txtTotPumpTime.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            ConValue = cu.storeY("LWD_TIME_DATA", "TotPumpTime", CDbl(IIf(Len(txtTotPumpTime.Text) = 0, 0, txtTotPumpTime.Text)))
            sSql = sSql & "TotPumpTime = " & ConValue
        End If
        
        
        sSql = sSql & " WHERE LWDHeader_ID = " & SqlChar(mvarLWDHeaderID)
    
        sSql = "UPDATE LWD_TIME_DATA SET " & sSql
    
    End If
    
    RWEB_Open
    cnRweb.Execute sSql
    
    SaveTimeInfo = True

exit_function:
    RWEB_Close
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveTimeInfo"
    Resume exit_function

End Function

Private Function getLUToolId() As String
   Dim sSql As String
   Dim rs As Recordset
   Dim result As String
   result = ""
   sSql = " select top 1 ToolSpec_ID from LU_LWD_TOOL_SPECS where toolspec_desc = 'DIR' "
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   If rs.RecordCount > 0 Then
      result = rs.Fields("ToolSpec_ID").Value
   Else
      result = CreateGUID
   End If
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   getLUToolId = result
   
   'getLUToolId = Replace(Replace(result, "{", ""), "}", "")
End Function

Private Sub SetupTreeView(Optional SelectRun As Boolean = False)
    Dim sSql As String
    Dim rsTmp As Recordset
    Dim N As Node
    Dim parent As Node
    Dim tmpNode As Node
    
   ' On Error GoTo err_handler
    
    Set rs = Nothing
    
    Set tvwLWD.ImageList = ImageList1
    Set mvarLWDCurNode = Nothing
    tvwLWD.Nodes.Clear
    
    'Root Node (Hole)
    Set N = tvwLWD.Nodes.Add(, , C_ROOT_NODE, Current.Well.Name, C_IMAGE_ROOT)
    N.Expanded = True
    Set tmpNode = N
    
    'Run Nodes and then Wipe Nodes  (use LoggingMode (Data_Aquisition table) to determine what mode a run is)
'    sSql = "SELECT  HE.LWDHeader_ID, HE.RunNo, HE.SCRunNo, HE.ToolString_Desc, TL.Tool_ID, TL.LU_Tool_ID, SP.ToolSpec_ID, " _
'        & " TM.ToolMnemonic + ' (' + SP.ToolSpec_Desc + ')' as ToolMnemonic, DA.ToolData_ID, DA.LoggingMode, DA.LoggingType " _
'        & " FROM ((((LWD_HEADER HE " _
'        & " LEFT JOIN LWD_TOOLS TL ON HE.LWDHeader_ID = TL.LWDHeader_ID) " _
'        & " LEFT JOIN LU_LWD_TOOL_SPECS SP ON TL.LU_Tool_ID = SP.ToolSpec_ID) " _
'        & " LEFT JOIN LU_LWD_TOOL_MNEMONICS TM ON SP.ToolMnemonic_Id = TM.ToolMnemonic_Id) " _
'        & " LEFT JOIN LWD_DATA_ACQUISITION DA ON TL.Tool_ID = DA.Tool_ID) " _
'        & " WHERE HE.Hole_Id = " & SqlChar(mvarHoleID) _
'        & " ORDER BY HE.RunNo, TM.ToolMnemonic "
        
        
        
   sSql = "SELECT  HE.LWDHeader_ID, HE.RunNo, HE.SCRunNo, HE.ToolString_Desc, TL.Tool_ID, TL.LU_Tool_ID, Null As ToolSpec_ID, " _
        & " TL.ToolDescription as ToolMnemonic, DA.ToolData_ID, DA.LoggingMode, DA.LoggingType " _
        & " FROM ((LWD_HEADER HE " _
        & " LEFT JOIN LWD_TOOLS TL ON HE.LWDHeader_ID = TL.LWDHeader_ID) " _
        & " LEFT JOIN LWD_DATA_ACQUISITION DA ON TL.Tool_ID = DA.Tool_ID) " _
        & " WHERE HE.Hole_Id = " & SqlChar(mvarHoleID) _
        & " ORDER BY HE.RunNo, TL.ToolDescription "


        
    'Open new recordset
    RWEB_Open
    Set rsTmp = New ADODB.Recordset
    rsTmp.CursorLocation = adUseClient
    rsTmp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsTmp.ActiveConnection = Nothing
    RWEB_Close
    
    
    'Add all records to tree (use resume next to handle duplicates)
    If Not rsTmp.EOF Then
        
        rsTmp.MoveFirst
        
        While Not rsTmp.EOF
            mvarLWDHeaderID = rsTmp.Fields("LWDHeader_ID").Value
            Err.Clear
            
            'Add The Run Node
            On Error Resume Next
            Set N = tvwLWD.Nodes.Add(C_ROOT_NODE, tvwChild, C_NODE_RUN & rsTmp.Fields("LWDHeader_Id").Value, "Run #" & rsTmp.Fields("RunNo").Value, C_IMAGE_RUN)
            If Err = 0 Then
                If SelectRun Then
                    Set tmpNode = N
                ElseIf mvarInitialHeader = rsTmp.Fields("LWDHeader_Id").Value Then
                    Set tmpNode = N
                End If
                N.Tag = rsTmp.Fields("LWDHeader_Id").Value
            End If
            
            'Add the Tool String Node if not yet added
            Set N = tvwLWD.Nodes.Add(C_NODE_RUN & rsTmp.Fields("LWDHeader_Id").Value, tvwChild, C_NODE_TOOLS & rsTmp.Fields("LWDHeader_Id").Value, IIf(IsNull(rsTmp.Fields("ToolString_Desc").Value), "Tool String", rsTmp.Fields("ToolString_Desc").Value), C_IMAGE_TOOL)
            'Add the operations Node if not yet added
            Set N = tvwLWD.Nodes.Add(C_NODE_RUN & rsTmp.Fields("LWDHeader_Id").Value, tvwChild, C_NODE_OPERATIONS & rsTmp.Fields("LWDHeader_Id").Value, "Operations", C_IMAGE_OPS)
            'Add the individual tool node
            Set N = tvwLWD.Nodes.Add(C_NODE_TOOLS & rsTmp.Fields("LWDHeader_Id").Value, tvwChild, C_NODE_TOOL & rsTmp.Fields("Tool_ID").Value & C_KEY_SEP & C_NODE_RUN & rsTmp.Fields("LWDHeader_Id").Value, rsTmp.Fields("ToolMnemonic").Value, C_IMAGE_TOOL)
            tvwLWD.Nodes(C_NODE_TOOLS & rsTmp.Fields("LWDHeader_Id").Value).Sorted = True
            
            ' On Error GoTo err_handler
            

            rsTmp.MoveNext
        Wend
    
    End If
    
    
    
    
    tmpNode.Selected = True
    ChangeSelectedNode tvwLWD, tmpNode
    Set mvarLWDCurNode = tmpNode
 
exit_sub:
    RWEB_Close
    Set rsTmp = Nothing
    Set N = Nothing
    Set parent = Nothing
    
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".SetupTreeView"
    Resume exit_sub

End Sub

Private Sub Form_Resize()
   cmdClose.Left = Me.ScaleWidth - cmdClose.Width - (Screen.TwipsPerPixelX * 6)

   cmdAdd.Left = fraLWDRuns.Left
   cmdDelete.Left = cmdAdd.Left + cmdAdd.Width + (Screen.TwipsPerPixelX * 8)
   cmdExportToExcel.Left = cmdDelete.Left + cmdDelete.Width + (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdExportToExcel.Left + cmdExportToExcel.Width + (Screen.TwipsPerPixelX * 8)
   cmdDocs.Left = cmdLessons.Left + cmdLessons.Width + (Screen.TwipsPerPixelX * 8)
   cmdDiscuss.Left = cmdDocs.Left + cmdDocs.Width + (Screen.TwipsPerPixelX * 8)
   btnReports.Left = cmdDiscuss.Left + cmdDiscuss.Width + (Screen.TwipsPerPixelX * 8)
End Sub

Private Sub Form_Terminate()
    Set mvarLWDCurNode = Nothing
End Sub


Private Sub ChangeSelectedNode(t As TreeView, newnode As Node)
    Dim curNode As Node
    
    'Set up current node
    Select Case t.Name
        Case "tvwLWD"
            Set curNode = mvarLWDCurNode
    End Select

    'Change images of old node
    If Not curNode Is Nothing Then
    
        Select Case Left(curNode.Key, 3)
            Case C_ROOT_NODE
                curNode.Image = C_IMAGE_ROOT
            Case C_NODE_RUN
                curNode.Image = C_IMAGE_RUN
            Case C_NODE_TOOLS
                curNode.Image = C_IMAGE_TOOL
            Case C_NODE_TOOL
                curNode.Image = C_IMAGE_TOOL
            Case C_NODE_OPERATIONS
                curNode.Image = C_IMAGE_OPS
        End Select
                
    End If
    
    'Change images of new node
    Set curNode = newnode
    If Not curNode Is Nothing Then
        Select Case Left(curNode.Key, 3)
            Case C_ROOT_NODE
                curNode.Image = C_IMAGE_ROOT_SEL
            Case C_NODE_RUN
                curNode.Image = C_IMAGE_RUN_SEL
            Case C_NODE_TOOLS
                curNode.Image = C_IMAGE_TOOL_SEL
            Case C_NODE_TOOL
                curNode.Image = C_IMAGE_TOOL_SEL
            Case C_NODE_OPERATIONS
                curNode.Image = C_IMAGE_OPS_SEL
        End Select
    End If

    'Setup form information for new node
    Select Case t.Name
        
        Case "tvwLWD"
            Set mvarLWDCurNode = curNode
            
            mvarLWDHeaderID = NodeHeaderId(mvarLWDCurNode)
            mvarCurRunNo = NodeRunNo(mvarLWDCurNode)
            
            'Show details for current node (context)
            Select Case Left(mvarLWDCurNode.Key, 3)
                
                Case C_ROOT_NODE
                    cmdAdd.Caption = "&Add Run"
                    cmdDelete.Caption = "&Delete"
                    cmdAdd.Enabled = bWriteOK And modMain.blnWriteLWD 'True
                    cmdDelete.Enabled = False
                    
                    'cmdDeleteGrid.Enabled = True
                    
                    fraOverview.ZOrder
                    
                    
                    fraGrid.Visible = False
                    fraTool.Visible = False
                    fraOverview.Visible = True
                    
                    cmdLessons.Enabled = True And modMain.blnReadLessons
                    cmdLessons.Visible = True
                    cmdDocs.Enabled = True And modMain.blnReadLinkedDocument
                    cmdDocs.Visible = True
                    
                    tabData.Visible = False
DoEvents
                    LoadOverviewInfo
                    
                    mvarCurContext = C_ROOT_NODE        'Set data grid context and form in overview
                    
                    mCaptionForExport = C_EXPORT_ROOT_NODE 'YFC20251009 for export to excel grid
                    Set dbgGrid = dbgOverview 'YFC20251009 for export to excel grid
        
                    
                
                Case C_NODE_RUN
                    cmdAdd.Caption = "&Add Run"
                    cmdDelete.Caption = "&Delete Run"
                    cmdAdd.Enabled = bWriteOK And modMain.blnWriteLWD 'True
                    cmdDelete.Enabled = bWriteOK And modMain.blnWriteLWD 'True

                    'cmdDeleteGrid.Enabled = True

                    tabData.ZOrder
                    fraGrid.ZOrder
                    
                    fraGrid.Caption = mvarLWDCurNode.Text & " Tool Information"
                    chkApplyToToolString.Visible = False
                    fraLogMode.Visible = False
                    fraLogType.Visible = False
                    dbgData.Top = fraLogMode.Top + 200
                    dbgData.Height = fraGrid.Height - dbgData.Top - 100

                    fraGrid.Visible = True
                    fraTool.Visible = False
                    fraOverview.Visible = False
                    tabData.Visible = True
                    
                    cmdLessons.Enabled = False
                    cmdLessons.Visible = False
                    cmdDocs.Enabled = False
                    cmdDocs.Visible = False
                    
DoEvents

                    'Prevent Saving Changed Data on Tab_click
                    tabData_Click tabData.Tab
                    LoadToolInfo
                    
                    'Always Load Header Info when changing run - need info for grid
                    If Not tabData.Tab = C_TAB_HEADER Then LoadHeaderInfo
                    
                    mvarCurContext = C_NODE_RUN        'Set context of data grid as list of Tools
                    mvarCurDataGridContext = C_NODE_RUN
                    
                    mCaptionForExport = C_EXPORT_NODE_RUN 'YFC20251009 for export to excel grid
                    Set dbgGrid = dbgData 'YFC20251009 for export to excel grid
                    
                Case C_NODE_OPERATIONS
                    cmdAdd.Caption = "&Add Operation"
                    cmdDelete.Caption = "&Delete"
                    cmdAdd.Enabled = bWriteOK And modMain.blnWriteLWD 'True
                    cmdDelete.Enabled = False
                    
                    'cmdDeleteGrid.Enabled = True

                    tabData.ZOrder
                    fraGrid.ZOrder
                    
                    fraGrid.Caption = mvarLWDCurNode.parent.Text & " Operations Information"
                    chkApplyToToolString.Visible = False
                    fraLogMode.Visible = False
                    fraLogType.Visible = False
                    dbgData.Top = fraLogMode.Top + 200
                    dbgData.Height = fraGrid.Height - dbgData.Top - 100
                    
                    fraGrid.Visible = True
                    fraTool.Visible = False
                    fraOverview.Visible = False
                    tabData.Visible = True
                    
                    cmdLessons.Enabled = False
                    cmdLessons.Visible = False
                    cmdDocs.Enabled = False
                    cmdDocs.Visible = False
                    
DoEvents
                    tabData_Click tabData.Tab
                    LoadOperationsInfo
                    
                    'Always Load Header Info when changing run - need info for grid
                    If Not tabData.Tab = C_TAB_HEADER Then LoadHeaderInfo
                    
                    
                    mvarCurContext = C_NODE_OPERATIONS        'Set context of data grid as list of Tools
                    mvarCurDataGridContext = C_NODE_OPERATIONS
                    
                    mCaptionForExport = C_EXPORT_NODE_OPERATIONS 'YFC20251009 for export to excel grid
                    Set dbgGrid = dbgData 'YFC20251009 for export to excel grid
                
                Case C_NODE_TOOLS
                    cmdAdd.Caption = "&Add Tool"
                    cmdDelete.Caption = "&Delete"
                    cmdAdd.Enabled = bWriteOK And modMain.blnWriteLWD 'True
                    cmdDelete.Enabled = False
                    
                    'cmdDeleteGrid.Enabled = True

                    'Load all tools for current run drilling mode into BOUND LWD Grid
                    tabData.ZOrder
                    fraGrid.ZOrder
                    
                    fraGrid.Caption = mvarLWDCurNode.parent.Text & " Tool Information"
                    chkApplyToToolString.Visible = False
                    fraLogMode.Visible = False
                    fraLogType.Visible = False
                    dbgData.Top = fraLogMode.Top + 200
                    dbgData.Height = fraGrid.Height - dbgData.Top - 100
                    
                    fraGrid.Visible = True
                    fraTool.Visible = False
                    fraOverview.Visible = False
                    tabData.Visible = True
                    
                    cmdLessons.Enabled = False
                    cmdLessons.Visible = False
                    cmdDocs.Enabled = False
                    cmdDocs.Visible = False
DoEvents
                    tabData_Click tabData.Tab
                    LoadToolInfo
                    
                    'Always Load Header Info when changing run - need info for grid
                    If Not tabData.Tab = C_TAB_HEADER Then LoadHeaderInfo

                    mvarCurContext = C_NODE_TOOLS        'Set context of data grid as list of Tools
                    mvarCurDataGridContext = C_NODE_TOOLS
                    
                    mCaptionForExport = C_EXPORT_NODE_TOOLS 'YFC20251009 for export to excel grid
                    Set dbgGrid = dbgData 'YFC20251009 for export to excel grid
                    
                Case C_NODE_TOOL
                    cmdAdd.Caption = "&Add Acquisition"
                    cmdDelete.Caption = "&Delete Tool"
                    cmdAdd.Enabled = bWriteOK And modMain.blnWriteLWD 'True
                    cmdDelete.Enabled = bWriteOK And modMain.blnWriteLWD 'True

                    'cmdDeleteGrid.Enabled = True

                    'Load acquisitions for current tool in the current run
                    fraTool.ZOrder
                    fraGrid.ZOrder
                    
                    fraTool.Caption = "Tool " & mvarLWDCurNode.Text & " Information"
                    fraGrid.Caption = "Tool " & mvarLWDCurNode.Text & " Logged Data"
                    chkApplyToToolString.Visible = True
                    fraLogMode.Visible = True
                    fraLogType.Visible = True
                    dbgData.Top = fraLogMode.Top + fraLogMode.Height + 50
                    dbgData.Height = fraGrid.Height - dbgData.Top - 100

                    fraGrid.Visible = True
                    fraTool.Visible = True
                    fraOverview.Visible = False
                    tabData.Visible = False

                    cmdLessons.Enabled = False
                    cmdLessons.Visible = False
                    cmdDocs.Enabled = False
                    cmdDocs.Visible = False
DoEvents
                    LoadToolInfo
                    LoadAcquisitionInfo
                    
                    mvarCurContext = C_NODE_TOOL        'Set context of grid as list of data acwuisitions
                    mvarCurDataGridContext = C_NODE_TOOL
                    
                    mCaptionForExport = C_EXPORT_NODE_TOOL 'YFC20251009 for export to excel grid
                    Set dbgGrid = dbgData 'YFC20251009 for export to excel grid
            End Select
            
        Case "tvwDetails"
            Set mvarDetailsCurNode = curNode
            
            
    End Select
    
    Set curNode = Nothing
End Sub

Private Sub LoadToolInfo()
    Dim i As Integer
    Dim sSql As String
    Dim tmpSQL As String
    Dim tmpSQLLWDClass As String
    Dim tmpSQLLWDSubClass As String
    Dim sCap As String
    Dim X As Variant
    Dim f As CField
    Dim fld As ADODB.Field
    Dim rs_tool As ADODB.Recordset
    
    'On Error GoTo err_handler
    
    'Convert Tool Info Frame Captions if not already converted
    If InStr(lblDistToBit.Caption, "(x)") > 0 Then
        sCap = lblDistToBit.Caption
        lblDistToBit.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TOOLS", "DistanceToBit") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblDataRate.Caption
        lblDataRate.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TOOLS", "DataRate") & Mid(sCap, InStr(sCap, "(x") + 2)
        sCap = lblDataDensity.Caption
        lblDataDensity.Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("LWD_TOOLS", "DataDensity") & Mid(sCap, InStr(sCap, "(x") + 2)
    End If


    Select Case Left(mvarLWDCurNode.Key, 3)
        
        Case C_NODE_RUN, C_NODE_TOOLS
            
'            sSql = "SELECT A.Tool_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
'            & " L.LLSourceId, A.LU_Tool_ID, A.LWDClassId, A.LWDSubClassId, A.ToolDescription, " _
'            & " A.DistanceToBit, A.DataRate, A.DataDensity, A.ToolSN, A.ToolMN, A.Max_ROP " _
'            & " FROM (LWD_TOOLS A " _
'            & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on A.Tool_ID = L.LLSourceId) " _
'            & " WHERE A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
'            & " ORDER BY A.DistanceToBit"
            
            sSql = "SELECT A.Tool_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
            & " A.LU_Tool_ID, A.LWDClassId, A.LWDSubClassId, A.ToolDescription, " _
            & " A.DistanceToBit, A.DataRate, A.DataDensity, A.ToolSN, A.ToolMN, A.Max_ROP " _
            & " FROM LWD_TOOLS A " _
            & " WHERE A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
            & " ORDER BY A.DistanceToBit"
            

            'Clean up Fields collection if required
            Set GridFields = New CFields

            'Add new fields to grid fields collection
            
'            GridFields.Add "Class_ID", 1, 5, "Class", getSQLLWDClass(), , , False, False, C_PROPERTY_SQL, , "SubClass_ID"
'            GridFields.Add "SubClass_ID", 2, 6, "Sub-Class", "SELECT SubClass_ID, SubClass_Name, Class_Id FROM LU_LWD_SubClass Order By SubClass_Name", , , False, False, C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, , , "Class_ID"
    
    
            
            '20151015 - Erwin
            'Add column
            GridFields.Add "Delete", 0, 0, "", , , , , , C_PROPERTY_BUTTON, 300
'            GridFields.Add "LLSourceId", 1, 5, "", , , , , , C_PROPERTY_TOOLFAILLOOKUP
'            tmpSQL = "SELECT S.ToolSpec_ID, M.ToolMnemonic + ' (' + S.ToolSpec_Desc + ')', S.ServiceCo_Id " & _
'                     "FROM (LU_LWD_Tool_Specs S INNER JOIN LU_LWD_TOOL_MNEMONICS M ON S.ToolMnemonic_Id = M.ToolMnemonic_Id) ORDER BY M.ToolMnemonic + ' (' + S.ToolSpec_Desc + ')' "
'            GridFields.Add "LU_Tool_ID", 2, 6, "Tool", tmpSQL, , , False, , C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, 3000, , , "ServiceCo_Id"
            
            tmpSQLLWDClass = "SELECT '{00000000-0000-0000-0000-000000000000}' AS LWDClassId, '' AS LWDClassDescription " _
                              & " Union " _
                              & "SELECT LWDClassId, LWDClassDescription FROM LU_LWDClass "
                           
            
            'GridFields.Add "LWDClassId", 1, 5, "Tool Class", tmpSQLLWDClass, , , False, , C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, 1500, , , "LWDSubClassId"
            GridFields.Add "LWDClassId", 1, 5, "Class", tmpSQLLWDClass, , , False, False, C_PROPERTY_SQL, , "LWDSubClassId"
            
            tmpSQLLWDSubClass = "SELECT '{00000000-0000-0000-0000-000000000000}' AS LWDSubClassId, '' AS LWDSubClassDescription, '{00000000-0000-0000-0000-000000000000}' AS LWDClassId " _
                              & " Union " _
                              & "SELECT LWDSubClassId, LWDSubClassDescription, LWDClassId FROM LU_LWDSubClass "
                              
            'GridFields.Add "LWDSubClassId", 2, 6, "Tool Sub Class", tmpSQLLWDSubClass, , , False, , C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, 1500, , , "LWDClassId"
            GridFields.Add "LWDSubClassId", 2, 6, "Sub-Class", tmpSQLLWDSubClass, , , False, False, C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, , , "LWDClassId"
            
            GridFields.Add "ToolDescription", 3, 7, "Tool Description", , , , , , C_PROPERTY_NONE
            
            
            GridFields.Add "DistanceToBit", 4, 8, "Dist. to Bit (x)", , , , , , C_PROPERTY_UOM
            GridFields.Add "DataRate", 5, 9, "Data Rate (x)", , , , , , C_PROPERTY_UOM
            GridFields.Add "DataDensity", 6, 10, "Data Density units/(x)", , , , , , C_PROPERTY_UOM, 1750
            'GridFields.Add "ToolSN", 5, 10, "Serial No.", , , , , , C_PROPERTY_NONE
            'GridFields.Add "ToolMN", 6, 11, "Model No.", , , , , , C_PROPERTY_NONE
            
            '20151013 - Erwin , add MaxROP
            GridFields.Add "Max_ROP", 7, 13, "@Max ROP/(x)", , , , , , C_PROPERTY_UOM
            
            GridFields.Add "ToolSN", 8, 11, "Serial No.", , , , , , C_PROPERTY_NONE
            GridFields.Add "ToolMN", 9, 12, "Model No.", , , , , , C_PROPERTY_NONE
            
            'GridFields.Add "LU_Tool_ID", 10, 14, "Tool", , , , , , C_PROPERTY_NONE
        
        Case C_NODE_TOOL
            
            mvarToolID = NodeToolId(mvarLWDCurNode)

'            sSql = "SELECT A.Tool_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
'            & " A.LU_Tool_ID , A.LWDClassId, A.LWDSubClassId, A.ToolDescription, " _
'            & " A.DistanceToBit, A.DataRate, A.DataDensity, A.ToolSN, A.ToolMN, " _
'            & " D.ToolMnemonic + ' (' + C.ToolSpec_Desc + ')' as ToolMnemonic " _
'            & " FROM (LWD_TOOLS A " _
'            & " INNER JOIN LU_LWD_Tool_Specs C ON A.LU_Tool_ID = C.ToolSpec_ID) " _
'            & " INNER JOIN LU_LWD_TOOL_MNEMONICS D on C.ToolMnemonic_Id = D.TOolMnemonic_Id " _
'            & " WHERE A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
'            & " AND A.Tool_ID = " & SqlChar(mvarToolID)
            
            sSql = "SELECT A.Tool_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
            & " A.LU_Tool_ID , A.LWDClassId, A.LWDSubClassId, A.ToolDescription, " _
            & " A.DistanceToBit, A.DataRate, A.DataDensity, A.ToolSN, A.ToolMN, " _
            & " A.ToolDescription as ToolMnemonic " _
            & " FROM LWD_TOOLS A " _
            & " WHERE A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
            & " AND A.Tool_ID = " & SqlChar(mvarToolID)

    End Select
    
   
  
    Select Case Left(mvarLWDCurNode.Key, 3)
        
        Case C_NODE_RUN, C_NODE_TOOLS
            
            SetupGridRecordSet sSql, "", , "LWD_TOOLS"
                
        Case C_NODE_TOOL
                    
            'Clear all existing fields
            txtToolID.Text = ""
            txtDistToBit.Text = ""
            txtDataRate.Text = ""
            txtDataDensity.Text = ""
            txtSerialNo.Text = ""
            txtModelNo.Text = ""
            
            'Build up recordset
            Set rs_tool = Nothing
            Set rs_tool = New ADODB.Recordset
            RWEB_Open
            rs_tool.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
            rs_tool.Properties("Update Criteria") = adCriteriaKey
            Set rs_tool.ActiveConnection = Nothing
            RWEB_Close
                
            txtToolID.Text = IIf(IsNull(rs_tool.Fields("ToolMnemonic").Value), "", rs_tool.Fields("ToolMnemonic").Value)
            txtToolID.Locked = True
            X = cu.getX(rs_tool.Fields("DistanceToBit").Properties("BASETABLENAME").Value, "DistanceToBit", rs_tool.Fields("DistanceToBit").Value)
            txtDistToBit.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtDistToBit.DataChanged = False
            X = cu.getX(rs_tool.Fields("DataRate").Properties("BASETABLENAME").Value, "DataRate", rs_tool.Fields("DataRate").Value)
            txtDataRate.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtDataRate.DataChanged = False
            X = cu.getX(rs_tool.Fields("DataDensity").Properties("BASETABLENAME").Value, "DataDensity", rs_tool.Fields("DataDensity").Value)
            txtDataDensity.Text = IIf(IsNull(X), "", Format(X, "0.00"))
            txtDataDensity.DataChanged = False
            
          
            txtSerialNo.Text = IIf(IsNull(rs_tool.Fields("ToolSN").Value), "", rs_tool.Fields("ToolSN").Value)
            txtSerialNo.DataChanged = False
            txtModelNo.Text = IIf(IsNull(rs_tool.Fields("ToolMN").Value), "", rs_tool.Fields("ToolMN").Value)
            txtModelNo.DataChanged = False
        
    End Select
    
    
    
exit_sub:
    cmdSaveTool.Enabled = False
    Set rs_tool = Nothing

    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadToolInfo"
    Resume exit_sub
    
End Sub

Private Sub LoadOverviewInfo()
    Dim i As Integer
    Dim sSql As String
    Dim sCap As String
    Dim X As Variant
    Dim f As CField
    Dim fld As ADODB.Field
    
    'On Error GoTo err_handler
    
'    sSql = "SELECT  A.LWDHeader_ID, A.Well_ID, A.Hole_ID, " _
'    & " L.LLSourceId, D.SourceId, A.RunNo, A.SCRunNo, BR.BitRunNo, A.MaxCircBHT,A.LWDpipTag, " _
'    & " A.LWDCsgShoe,A.ServiceDate, MC.ContractorName, A.Engineers, A.ToolString_Desc " _
'    & " FROM ((((LWD_HEADER A LEFT OUTER JOIN LU_MasterContractors MC ON A.ServiceCo_ID = MC.ContractorID) LEFT OUTER JOIN BitRunData BR ON A.BitRun_ID = BR.BitRun_ID) " _
'    & " LEFT OUTER JOIN (SELECT DISTINCT LLSourceId FROM Lessons_Learnt) L ON A.LWDHeader_ID = L.LLSourceId) " _
'    & " LEFT OUTER JOIN (SELECT DISTINCT SourceId FROM Linked_Docs) D ON A.LWDHeader_ID = D.SourceId) " _
'    & " WHERE (A.Hole_ID = " & SqlChar(mvarHoleID) & ")" _
'    & " ORDER BY A.RunNo"

   'YFC20251016 Add Witnesses====
   sSql = "SELECT  A.LWDHeader_ID, A.Well_ID, A.Hole_ID, " _
    & " D.SourceId, A.RunNo, A.SCRunNo, BR.BitRunNo, A.MaxCircBHT,A.LWDpipTag, " _
    & " A.LWDCsgShoe,A.ServiceDate, MC.ContractorName, A.Engineers, A.Witnesses, A.ToolString_Desc " _
    & " FROM (((LWD_HEADER A LEFT OUTER JOIN LU_MasterContractors MC ON A.ServiceCo_ID = MC.ContractorID) LEFT OUTER JOIN BitRunData BR ON A.BitRun_ID = BR.BitRun_ID) " _
    & " LEFT OUTER JOIN (SELECT DISTINCT SourceId FROM Linked_Docs) D ON A.LWDHeader_ID = D.SourceId) " _
    & " WHERE (A.Hole_ID = " & SqlChar(mvarHoleID) & ")" _
    & " ORDER BY A.RunNo"
    
    'Clean up Fields collection if required
    Set GridFields = New CFields

    'Add new fields to grid fields collection
    GridFields.Add "LWDHeader_ID", 0, 0, "", , , , , , C_PROPERTY_NONE, 0
    'GridFields.Add "LLSourceId", 1, 3, "", , , , , , C_PROPERTY_LESSONLOOKUP
    GridFields.Add "SourceId", 1, 3, "", , , , , , C_PROPERTY_DOCLOOKUP
    GridFields.Add "RunNo", 2, 4, "Run #", , , , , , C_PROPERTY_NONE, 600
    GridFields.Add "SCRunNo", 3, 5, "Service Co. Run #", , , , , , C_PROPERTY_NONE, 900
    GridFields.Add "BitRunNo", 4, 6, "Bit Run #", , , , , , C_PROPERTY_NONE, 600
    GridFields.Add "MaxCircBHT", 5, 7, "Max BHT (x)", , , , , , C_PROPERTY_UOM, 800
    GridFields.Add "LWDpipTag", 6, 8, "Pip Tag (x)", , , , , , C_PROPERTY_UOM, 800
    GridFields.Add "LWDCsgShoe", 7, 9, "Casing Shoe (x)", , , , , , C_PROPERTY_UOM, 800
    GridFields.Add "ToolString_Desc", 8, 13, "Tool String", , , , , , C_PROPERTY_NONE, 1000
    GridFields.Add "ServiceDate", 9, 10, "Service Date", , , 4, , , C_PROPERTY_DATE, 1050
    GridFields.Add "ContractorName", 9, 12, "Service Company", , , , , , C_PROPERTY_NONE, 2500
    GridFields.Add "Engineers", 11, 12, "Engineers", , , , , , C_PROPERTY_NONE, 2500
    GridFields.Add "Witnesses", 12, 12, "Witnesses", , , , , , C_PROPERTY_NONE, 2500 'YFC20251016 Add Witnesses====
    
  
   dbgOverview.HeadLines = 2
   dbgOverview.HeadingStyle.Alignment = dbgCenter
   
    SetupGridRecordSet sSql, "", , "LWD_HEADER", dbgOverview

exit_sub:

    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadOverviewInfo"
    Resume exit_sub
    
End Sub

Private Function getTotalTimeForClass(strClassName As String) As Date
'//ARS-20120101
Dim sSql As String
Dim adrClass As ADODB.Recordset
Dim adrOps As ADODB.Recordset
Dim strClassId As String

Dim dtStart As Date
Dim dtEnd As Date
Dim dtTotal As Date
Dim lngTotalMin As Long

    sSql = getSQLLWDClass()
    Set adrClass = New ADODB.Recordset
    RWEB_Open
    adrClass.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    

    If adrClass.RecordCount > 0 Then
        adrClass.Filter = "Class_Name = '" & strClassName & "'"
        If adrClass.RecordCount > 0 Then
        
            If Not IsNull(adrClass("Class_ID")) Then
            
                strClassId = adrClass("Class_ID")
            
                sSql = getSQLOperations
                Set adrOps = New ADODB.Recordset
                
                adrOps.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            
                adrOps.Filter = "Class_ID = '" & strClassId & "'"
                If adrOps.RecordCount > 0 Then
                    lngTotalMin = 0
                    adrOps.MoveFirst
                    Do While Not adrOps.EOF
                        dtStart = adrOps("DateTimeStart")
                        dtEnd = adrOps("DateTimeEnd")
                        
                        lngTotalMin = lngTotalMin + DateDiff("n", dtStart, dtEnd)
                    
                        adrOps.MoveNext
                    Loop
                End If
                
            End If
        End If
    End If

    RWEB_Close
    
    Set adrOps = Nothing
    Set adrClass = Nothing
    
    dtTotal = DateAdd("n", lngTotalMin, dtTotal)
    
    getTotalTimeForClass = dtTotal
    
    
End Function

Private Function getSQLOperations() As String
'//ARS-20120101
Dim sSql As String
'20151014 - Erwin
'Modify SQL Operations

    'sSql = "SELECT A.Ops_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
    & " A.Class_ID, B.Class_name, A.SubClass_ID, " _
    & " A.DateTimeStart, A.DateTimeEnd, " _
    & " 0 as Drill, " _
    & " 0 as Wipe, " _
    & " Case B.Class_name " _
    & "   When 'Tripping' then 1 " _
    & "   else 0 " _
    & " End as Trip, " _
    & " 0 as Pump, " _
    & " Case B.Class_name " _
    & "   When 'Down Time' then 1 " _
    & "   else 0 " _
    & " End as Down, " _
    & " Case B.Class_name " _
    & "   When 'Lost Time' then 1 " _
    & "   else 0 " _
    & " End as Lost, " _
    & " A.Description " _
    & " FROM LWD_OPS A , LU_LWD_CLASS B " _
    & " WHERE B.Class_ID = A.Class_ID and A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
    & " ORDER BY A.DateTimeStart"
    
    sSql = "SELECT A.Ops_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
    & " A.Class_ID, A.SubClass_ID, " _
    & " A.DateTimeStart, A.DateTimeEnd, " _
    & " A.Drill, " _
    & " A.Wipe, " _
    & " A.Trip, " _
    & " A.Pump, " _
    & " A.Down, " _
    & " A.Invisible, " _
    & " A.Lost, " _
    & " A.Description " _
    & " FROM LWD_OPS A " _
    & " WHERE A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
    & " ORDER BY A.DateTimeStart"
    getSQLOperations = sSql
End Function

Private Function getSQLLWDClass() As String
'//ARS-20120101
Dim sSql As String

    sSql = "SELECT Class_ID, Class_Name FROM LU_LWD_Class Order By Seq"
    getSQLLWDClass = sSql
End Function

Private Sub LoadOperationsInfo()
    Dim i As Integer
    Dim sSql As String
    Dim sCap As String
    Dim X As Variant
    Dim f As CField
    Dim fld As ADODB.Field
    Dim FilterSQL As String
    Dim rs_dummy As ADODB.Recordset
    Dim blnChanged As Boolean
    Dim blnExistTrip As Boolean
    Dim blnExistDown As Boolean
    Dim blnExistLost As Boolean

    On Error GoTo err_handler
    
    'Set up recordset SQL
        
'    sSQL = "SELECT A.Ops_ID, A.Well_ID, A.Hole_ID, A.LWDHeader_ID, " _
'    & " A.Class_ID, A.SubClass_ID, " _
'    & " A.DateTimeStart, A.DateTimeEnd, A.Description " _
'    & " FROM LWD_OPS A " _
'    & " WHERE A.LWDHeader_ID = " & SqlChar(mvarLWDHeaderID) _
'    & " ORDER BY A.DateTimeStart"
    
    '//ARS-20120101
    'move sql query to another function so we can use it from other methods
    sSql = getSQLOperations()
    
    'Clean up Fields collection if required
    Set GridFields = New CFields
            
    'Add new fields to grid fields collection
    '20151015 - Erwin
    'Add column
    GridFields.Add "Delete", 0, 0, "", , , , , , C_PROPERTY_BUTTON, 300
    GridFields.Add "Class_ID", 1, 5, "Class", getSQLLWDClass(), , , False, False, C_PROPERTY_SQL, , "SubClass_ID"
    GridFields.Add "SubClass_ID", 2, 6, "Sub-Class", "SELECT SubClass_ID, SubClass_Name, Class_Id FROM LU_LWD_SubClass Order By SubClass_Name", , , False, False, C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, , , "Class_ID"
    GridFields.Add "DateTimeStart", 3, 7, "Start Date", , , , , , C_PROPERTY_DATE, 2000 '2200
    GridFields.Add "DateTimeEnd", 4, 8, "Finish Date", , , , , , C_PROPERTY_DATE, 2000   '2200
    '20151015 - Erwin
    'Add column
    GridFields.Add "Drill", 5, 15, "Drill", , , , , , C_PROPERTY_CHECKBOX, 600
    GridFields.Add "Wipe", 6, 16, "Wipe", , , , , , C_PROPERTY_CHECKBOX, 600
    GridFields.Add "Trip", 7, 17, "Trip", , , , , , C_PROPERTY_CHECKBOX, 600
    GridFields.Add "Pump", 8, 18, "Pump", , , , , , C_PROPERTY_CHECKBOX, 600
    GridFields.Add "Down", 9, 19, "Down", , , , , , C_PROPERTY_CHECKBOX, 600
    GridFields.Add "Invisible", 10, 20, "Invisible", , , , , , C_PROPERTY_CHECKBOX, 600
    GridFields.Add "Lost", 11, 21, "Lost", , , , , , C_PROPERTY_CHECKBOX, 600
    
    GridFields.Add "Description", 12, 9, "Description", , , , , , C_PROPERTY_LONGTEXT, 5000
        
'    'Add new fields to grid fields collection
'    GridFields.Add "Class_ID", 0, 5, "Class", getSQLLWDClass(), , , False, False, C_PROPERTY_SQL, , "SubClass_ID"
'    GridFields.Add "SubClass_ID", 1, 6, "Sub-Class", "SELECT SubClass_ID, SubClass_Name, Class_Id FROM LU_LWD_SubClass Order By Seq", , , False, False, C_PROPERTY_SQL + C_PROPERTY_DROPDOWN, , , "Class_ID"
'    GridFields.Add "DateTimeStart", 2, 7, "Start Date", , , , , , C_PROPERTY_DATE, 1600 '2200
'    GridFields.Add "DateTimeEnd", 3, 8, "Finish Date", , , , , , C_PROPERTY_DATE, 1600   '2200
'    '20151015 - Erwin
'    'Add column
'    GridFields.Add "Drill", 4, 15, "Drill", , , , , , C_PROPERTY_CHECKBOX, 600
'    GridFields.Add "Wipe", 5, 16, "Wipe", , , , , , C_PROPERTY_CHECKBOX, 600
'    GridFields.Add "Trip", 6, 17, "Trip", , , , , , C_PROPERTY_CHECKBOX, 600
'    GridFields.Add "Pump", 7, 18, "Pump", , , , , , C_PROPERTY_CHECKBOX, 600
'    GridFields.Add "Down", 8, 19, "Down", , , , , , C_PROPERTY_CHECKBOX, 600
'    GridFields.Add "Lost", 9, 20, "Lost", , , , , , C_PROPERTY_CHECKBOX, 600
'
'    GridFields.Add "Description", 10, 9, "Description", , , , , , C_PROPERTY_LONGTEXT, 5000
'    GridFields.Add "Delete", 11, 0, "Delete", , , , , , C_PROPERTY_BUTTON, 700
        
        
    FilterSQL = NodeSQL(mvarLWDCurNode)
    If Len(FilterSQL) > 0 Then sSql = sSql & " AND " & FilterSQL
   
    SetupGridRecordSet sSql
    
    If rs_Details.RecordCount > 0 Then
        Set rs_dummy = Nothing
        Set rs_dummy = New ADODB.Recordset
        RWEB_Open
        sSql = "Select A.Class_ID, A.Class_Name from LU_LWD_CLASS A Where A.Class_Name='Tripping' or A.Class_Name='Down Time' or A.Class_Name='Lost Time'"
        rs_dummy.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
        Set rs_dummy.ActiveConnection = Nothing
        RWEB_Close
        blnChanged = False
        rs_Details.MoveFirst
        While Not rs_Details.EOF
            If IsNull(rs_Details("drill")) And IsNull(rs_Details("wipe")) And IsNull(rs_Details("trip")) And IsNull(rs_Details("pump")) And IsNull(rs_Details("down")) And IsNull(rs_Details("lost")) And IsNull(rs_Details("invisible")) Then
               rs_dummy.MoveFirst
               rs_dummy.Find "Class_ID='" & rs_Details("Class_ID") & "'"
               If Not rs_dummy.EOF Then
                  Select Case rs_dummy("Class_Name")
                     Case "Tripping"
                        rs_Details("trip") = 1
                        blnChanged = True
                     Case "Down Time"
                        rs_Details("down") = 1
                        blnChanged = True
                     Case "Lost Time"
                        rs_Details("lost") = 1
                        blnChanged = True
                  End Select
               End If
            End If
            rs_Details.MoveNext
        Wend
        If blnChanged = True Then
           On Error Resume Next 'AS-20151102
           rs_Details.Update
           dbgData.ReBind
        End If
    End If
    
   
    'autocalculation will be active from now
    isFirstLoad = False
    blnExistTrip = False
    blnExistDown = False
    blnExistLost = False
    If rs_Details.RecordCount > 0 Then
        rs_Details.MoveFirst
        While Not rs_Details.EOF
            If Not IsNull(rs_Details("trip")) Then
               If rs_Details("trip") <> 0 Then blnExistTrip = True
            End If
            If Not IsNull(rs_Details("down")) Then
               If rs_Details("down") <> 0 Then blnExistDown = True
            End If
            If Not IsNull(rs_Details("lost")) Then
               If rs_Details("lost") <> 0 Then blnExistLost = True
            End If
            rs_Details.MoveNext
        Wend
    End If
    If blnExistTrip Then
      subSummaryTimebyClass "Trip"
      SaveChangedData "cmdSaveTime"
    End If
    If blnExistDown Then
      subSummaryTimebyClass "Down"
      SaveChangedData "cmdSaveTime"
    End If
    If blnExistLost Then
      subSummaryTimebyClass "Lost"
      SaveChangedData "cmdSaveTime"
    End If
'    '(Top line of fields are invisible in grid)
'    If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Then
'        While dbgData.Columns.Count > 0
'            dbgData.Columns.Remove 0
'        Wend
'    End If
'
'    'Build up recordsets
'    Set rs_Details = Nothing
'    Set rs_Details = New ADODB.Recordset
'    rs_Details.CursorLocation = adUseClient
'    RWEB_Open
'    rs_Details.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    rs_Details.Properties("Update Criteria") = adCriteriaKey
'    Set rs_Details.ActiveConnection = Nothing
'    RWEB_Close
'
'    'Display OPERATIONS information in grid
'    If mvarCurDataGridContext <> Left(mvarLWDCurNode.Key, 3) Then SetupGridColumns dbgData.Columns, GridFields, rs_Details, rsddData, ddData, CU
'
'    'UOM clone  - for displaying initial values in grid only
'    Set rs = New ADODB.Recordset
'    RWEB_Open
'    rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    rs.Properties("Update Criteria") = adCriteriaKey
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
'
'    'Go through displaying recordset and convert all necessary data
'    While Not rs.EOF
'        For Each F In GridFields
'            If F.Properties And C_PROPERTY_UOM Then
'                Set fld = rs.Fields(F.Name)
'                rs.Fields(F.Name).Value = CU.getX(fld.Properties("BASETABLENAME").Value, fld.Name, fld.Value)
'            End If
'        Next
'        rs.MoveNext
'    Wend
'
'    MaxRow = rs_Details.RecordCount
'    MaxCol = GridFields.Count
'
'    dbgData.Rebind
'    If MaxRow > 0 Then
'        rs_Details.MoveFirst
'        dbgData.Bookmark = MakeBookmark(rs_Details.AbsolutePosition)
'    End If
    
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadOperationsInfo"
    Resume exit_sub
    
End Sub

Private Sub SetupTelemetryTypeCombo()
    Dim sSql As String
    Dim rsTmp As ADODB.Recordset
            
    If UBound(TelTypeArr) > 0 Then Exit Sub
    
    
    sSql = "SELECT TelemetryType_ID as ID, TelemetryType_Desc  FROM LU_LWD_TELEMETRYTYPES"
    Set rsTmp = New ADODB.Recordset
    rsTmp.CursorLocation = adUseClient
    RWEB_Open
    rsTmp.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsTmp.Properties("Update Criteria") = adCriteriaKey
    Set rsTmp.ActiveConnection = Nothing
    RWEB_Close
        
    If Not rsTmp.EOF Then
        rsTmp.MoveFirst
        
        'Reset Primary Array (holds guids against names)
        ReDim TelTypeArr(0)
        
        While Not rsTmp.EOF
            If Not IsNull(rsTmp.Fields("ID").Value) Then
              cboTelType.AddItem rsTmp.Fields("TelemetryType_Desc").Value
              TelTypeArr(UBound(TelTypeArr)) = rsTmp.Fields("ID").Value
              ReDim Preserve TelTypeArr(UBound(TelTypeArr) + 1)
            End If
            rsTmp.MoveNext
        Wend
    End If

End Sub

Private Sub SetupMeasurementTypeCombo()
    Dim sSql As String
    Dim rsTmp As ADODB.Recordset
            
    If UBound(MeasTypeArr) > 0 Then Exit Sub
    
    
    sSql = "SELECT ToolMeasType_ID as ID, ToolMeasType_Desc  FROM LU_LWD_TOOL_MEASTYPE"
    Set rsTmp = New ADODB.Recordset
    rsTmp.CursorLocation = adUseClient
    RWEB_Open
    rsTmp.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsTmp.Properties("Update Criteria") = adCriteriaKey
    Set rsTmp.ActiveConnection = Nothing
    RWEB_Close
        
    If Not rsTmp.EOF Then
        rsTmp.MoveFirst
        
        'Reset Primary Array (holds guids against names)
        ReDim mvarMeasType(0)
        
        While Not rsTmp.EOF
            If Not IsNull(rsTmp.Fields("ID").Value) Then
              'cboMeasType.AddItem rstmp.Fields("ToolMeasType_Desc").Value
              MeasTypeArr(UBound(MeasTypeArr)) = rsTmp.Fields("ID").Value
              ReDim Preserve MeasTypeArr(UBound(MeasTypeArr) + 1)
            End If
            rsTmp.MoveNext
        Wend
    End If

End Sub

Private Sub LoadAcquisitionInfo(Optional ForceGridRebuild As Boolean = False)
    Dim i As Integer
    Dim sSql As String
    Dim sCap As String
    Dim X As Variant
    Dim f As CField
    Dim fld As ADODB.Field
    Dim FilterSQL As String
    Dim colidx As Integer
    
    On Error GoTo err_handler
    
    'Set up recordset SQL
    '(Top line of fields are invisible in grid)

    If Left(mvarLWDCurNode.Key, 3) = C_NODE_TOOL Then
        If Not ForceGridRebuild Then
            Call CheckOption
        End If
    
                
        FilterSQL = NodeSQL(mvarLWDCurNode)
            
        sSql = " SELECT A.ToolData_ID, A.Well_ID, A.Hole_ID, A.Tool_ID," _
            & " A.LoggingMode, A.LoggingType, " _
            & " A.Start_Interval, A.End_Interval, A.Interval_Logged, A.Data_Quality, A.Comments " _
            & " FROM LWD_DATA_ACQUISITION A "
        
        If Len(FilterSQL) > 0 Then
            sSql = sSql & " WHERE " & FilterSQL
            sSql = sSql & " ORDER BY A.Start_Interval"
        End If
        
        
        
        'Clean up Fields collection if required
        Set GridFields = New CFields
        colidx = 0
        'Add new fields to grid fields collection
        
        '20151015 - Erwin
        'Add column
        GridFields.Add "Delete", colidx, 0, "", , , , , , C_PROPERTY_BUTTON, 300
        colidx = colidx + 1
        
        If optLogMode(2).Value = True Then
            GridFields.Add "LoggingMode", colidx, 5, "Log Mode", "Drilling,Wiping", , , , , C_PROPERTY_BOOL_LIST
            colidx = colidx + 1
        End If
        If optLogType(2).Value = True Then
            GridFields.Add "LoggingType", colidx, 6, "Log Type", "Real Time,Recorded", , , , , C_PROPERTY_BOOL_LIST
            colidx = colidx + 1
        End If
        GridFields.Add "Start_Interval", colidx, 7, "Start Depth (x)", , , , , , C_PROPERTY_UOM, 1300
        colidx = colidx + 1
        GridFields.Add "End_Interval", colidx, 8, "End Depth (x)", , , , , , C_PROPERTY_UOM, 1300
        colidx = colidx + 1
        GridFields.Add "Interval_Logged", colidx, 9, "Log Interval (x)", , , , , , C_PROPERTY_UOM, 1300
        colidx = colidx + 1
        GridFields.Add "Data_Quality", colidx, 10, "Data Quality", "SELECT Data_Quality_Id, Data_Quality_Desc FROM LU_LWD_DATAQUALITY Order By Seq", , , , , C_PROPERTY_SQL
        colidx = colidx + 1
        GridFields.Add "Comments", colidx, 11, "Comments", , , , , , C_PROPERTY_LONGTEXT, 5000
   
        SetupGridRecordSet sSql, , ForceGridRebuild
                
    End If
    
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".LoadAcquisitionInfo"
    Resume exit_sub
End Sub

Private Function NodeSQL(N As Node) As String
    Dim sSql As String
    
    sSql = ""
    
    Select Case Left(N.Key, 3)
        
        Case C_NODE_TOOL
            
            If optLogMode(0).Value = True Then
                sSql = " LoggingMode = 0"
            ElseIf optLogMode(1).Value = True Then
                sSql = " LoggingMode <> 0" '= 1"
            End If
                        
            If optLogType(0).Value = True Then
                If Len(sSql) > 0 Then sSql = sSql & " AND "
                sSql = sSql & " LoggingType = 0"
            ElseIf optLogType(1).Value = True Then
                If Len(sSql) > 0 Then sSql = sSql & " AND "
                sSql = sSql & " LoggingType <> 0" '= 1"
            End If

            If Len(sSql) > 0 Then sSql = sSql & " AND "
            sSql = sSql & " A.Tool_ID = " & SqlChar(NodeToolId(N))
    
    End Select

    NodeSQL = sSql
    
End Function

Private Function NodeType(N) As String
    NodeType = Left(N.Key, 3)
End Function

Private Function NodeHeaderId(N As Node) As String
    Dim pos As Integer
    
    If N Is Nothing Then
        NodeHeaderId = ""
        Exit Function
    End If
    
    If Left(N.Key, 3) = C_NODE_RUN Then
        NodeHeaderId = N.Tag
    Else
        If N.parent Is Nothing Then
            NodeHeaderId = ""
            Exit Function
        Else
            NodeHeaderId = NodeHeaderId(N.parent)
        End If
    End If
    
End Function

Private Function NodeRunNo(N As Node) As Long
    Dim pos As Integer 'position of run no in key
    Dim tmpstr As String
    
    If N Is Nothing Then
        NodeRunNo = 0
        Exit Function
    End If
    
    tmpstr = Right(N.Text, Len(N.Text) - InStr(N.Text, "#"))
    
    If Left(N.Key, 3) = C_NODE_RUN Then
        NodeRunNo = CLng(IIf(Len(tmpstr) = 0, 0, tmpstr))
    Else
        If N.parent Is Nothing Then
            NodeRunNo = 0
            Exit Function
        Else
            NodeRunNo = NodeRunNo(N.parent)
        End If
    End If
    
End Function

Private Function NodeToolId(N As Node) As String
    Dim pos As Integer 'position of run no in key
    Dim sep_pos As Integer
    
    NodeToolId = ""
    If N Is Nothing Then Exit Function
    
    sep_pos = InStr(N.Key, C_KEY_SEP)
    pos = InStr(N.Key, C_NODE_TOOL) + 3
    If pos = 0 Or sep_pos = 0 Then Exit Function
    
    NodeToolId = Mid(N.Key, pos, sep_pos - pos)
    
End Function

Private Sub refreshWellSketch()
   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         
         .GetLWDData
         
         oldMaxDepth = .MaxY
         .DetermineDepthScale
         newMaxDepth = .MaxY
         
         If Not bNeedRefreshAll And oldMaxDepth = newMaxDepth Then
            .DrawLWD .picSketch
         Else
            .DrawSketch .picSketch
         End If
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   
   bNeedRefreshAll = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
   
   refreshWellSketch
   
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'
'         .GetLWDData
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
End Sub

Private Sub fraLWDRuns_Click()
    dbBitRun.Visible = False
End Sub




Private Sub optLogMode_Click(index As Integer)
    Dim i As Integer
    
    For i = 0 To optLogMode.Count - 1
        optLogMode(i).FontBold = index = i
    Next i
    
    Select Case mvarCurDataGridContext
        Case C_NODE_TOOL
            LoadAcquisitionInfo True
    End Select
End Sub

Private Sub optLogType_Click(index As Integer)
    Dim i As Integer
    
    For i = 0 To optLogType.Count - 1
        optLogType(i).FontBold = index = i
    Next i
    
    Select Case mvarCurDataGridContext
        Case C_NODE_TOOL
            LoadAcquisitionInfo True
    End Select

End Sub

Private Sub optMudType_Click(index As Integer)
'   If optMudType(Index).Value = True Then
'      Exit Sub
'   End If
   
   If index = 1 Then
      If picMudWater.Enabled <> True Then
         cmdSaveMud.Enabled = True
         optMudTypeChanged = True
      End If
   Else
      If picMudOil.Enabled <> True Then
         cmdSaveMud.Enabled = True
         optMudTypeChanged = True
      End If
   End If
   
'    cmdSaveMud.Enabled = True
'    optMudTypeChanged = True
    
    If optMudType(1).Value = True Then
        picMudWater.Visible = True
        picMudWater.Enabled = True
        
        lblRm_Temp.Visible = True
        
        picMudOil.Visible = False
        picMudOil.Enabled = False
    Else
        picMudOil.Visible = True
        picMudOil.Enabled = True
        
        picMudWater.Visible = False
        picMudWater.Enabled = False
        lblRm_Temp.Visible = False
    End If
End Sub

Private Sub optPulserPowerType_Click(index As Integer)
   If index = 0 Then
      txtPulserAh_In.Enabled = True
      lblPulserAh_In.Enabled = True
    
      txtPulserAh_Out.Enabled = True
      lblPulserAh_Out.Enabled = True
    
      txtPulserFreq.Enabled = True
      lblPulserFreq.Enabled = True
      
   ElseIf index = 1 Then
      txtPulserAh_In.Enabled = False
      lblPulserAh_In.Enabled = False
      txtPulserAh_In.Text = ""
    
      txtPulserAh_Out.Enabled = False
      lblPulserAh_Out.Enabled = False
      txtPulserAh_Out.Text = ""
    
      txtPulserFreq.Enabled = True
      lblPulserFreq.Enabled = True
      
   ElseIf index = 2 Then
      txtPulserAh_In.Enabled = True
      lblPulserAh_In.Enabled = True
    
      txtPulserAh_Out.Enabled = True
      lblPulserAh_Out.Enabled = True
    
      txtPulserFreq.Enabled = True
      lblPulserFreq.Enabled = True
   End If
   
   

'    txtPulserAh_In.Enabled = index = 0
'    lblPulserAh_In.Enabled = index = 0
'
'    txtPulserAh_Out.Enabled = index = 0
'    lblPulserAh_Out.Enabled = index = 0
    
    
    
    optPulserPowerTypeChanged = True
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub optToolPower_Click(index As Integer)

   If index = 0 Then
      txtToolBatteryAh_In.Enabled = True
      lblToolBatteryAh_In.Enabled = True

      txtToolBatteryAh_Out.Enabled = True
      lblToolBatteryAh_Out.Enabled = True

      txtToolBatteryType.Enabled = True
      lblToolBatteryType.Enabled = True
      
      txtStartTimeDelay.Enabled = True
      lblStartTimeDelay.Enabled = True
      
      txtToolMemoryIn.Enabled = True
      lblToolMemoryIn.Enabled = True
      
   ElseIf index = 1 Then
      txtToolBatteryAh_In.Enabled = False
      lblToolBatteryAh_In.Enabled = False
      txtToolBatteryAh_In.Text = ""

      txtToolBatteryAh_Out.Enabled = False
      lblToolBatteryAh_Out.Enabled = False
      txtToolBatteryAh_Out.Text = ""

      txtToolBatteryType.Enabled = False
      lblToolBatteryType.Enabled = False
      txtToolBatteryType.Text = ""
      
      txtStartTimeDelay.Enabled = True
      lblStartTimeDelay.Enabled = True
      
      txtToolMemoryIn.Enabled = True
      lblToolMemoryIn.Enabled = True
      
   ElseIf index = 2 Then
      txtToolBatteryAh_In.Enabled = True
      lblToolBatteryAh_In.Enabled = True

      txtToolBatteryAh_Out.Enabled = True
      lblToolBatteryAh_Out.Enabled = True

      txtToolBatteryType.Enabled = True
      lblToolBatteryType.Enabled = True
      
      txtStartTimeDelay.Enabled = True
      lblStartTimeDelay.Enabled = True
      
      txtToolMemoryIn.Enabled = True
      lblToolMemoryIn.Enabled = True
   End If
    
'    txtToolBatteryAh_In.Enabled = index = 0
'    lblToolBatteryAh_In.Enabled = index = 0
'
'    txtToolBatteryAh_Out.Enabled = index = 0
'    lblToolBatteryAh_Out.Enabled = index = 0
'
'    txtToolBatteryType.Enabled = index = 0
'    lblToolBatteryType.Enabled = index = 0
    
    optToolPowerChanged = True
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub tabData_Click(PreviousTab As Integer)
        
        If mvarSaving Then Exit Sub
                    
        If PreviousTab <> tabData.Tab Then
            If Not SaveChangedData Then
                mvarSaving = True
                tabData.Tab = PreviousTab
                mvarSaving = False
            End If
        End If
        
        dbBitRun.Visible = False
        Select Case tabData.Tab
            
            Case C_TAB_HEADER
                LoadHeaderInfo
            Case C_TAB_TELEMETRY
                LoadTelemetryInfo
            Case C_TAB_HOLE
                LoadHoleInfo
            Case C_TAB_MUD
                LoadMudInfo
            Case C_TAB_TIME
                LoadTimeInfo
        End Select
End Sub
Private Function SaveChangedData(Optional CallingObjectName As String = "") As Boolean
    
    On Error GoTo err_handler
    
    mvarSaving = True
    SaveChangedData = False
    
    If cmdSaveHeader.Enabled Then
        If CallingObjectName <> "cmdSaveHeader" Then
            If MsgBox("Do you want to save changes made to Header for Run #" & mvarCurRunNo & "?", vbYesNo) = vbNo Then
                'Force Header to reload itself
                TabHeaderId(C_TAB_HEADER) = 0
                LoadHeaderInfo
                SaveChangedData = True
                GoTo exit_function
            End If
        End If
        
        If Not ValidateHeaderInfo Then GoTo exit_function
            
        If Not SaveHeaderInfo Then
            MsgBox "Unable to save Run #" & mvarCurRunNo & " header information. Please check you have entered valid information", vbOK, "Input Error"
            GoTo exit_function
        Else
            'Save the changed Tool String Description and RunNo to the tree
            On Error Resume Next
            tvwLWD.Nodes(C_NODE_RUN & mvarLWDHeaderID).Text = "Run #" & CLng(txtRunNo.Text)
            tvwLWD.Nodes(C_NODE_TOOLS & mvarLWDHeaderID).Text = txtToolStringDesc.Text
            On Error GoTo err_handler
        End If
        
        cmdSaveHeader.Enabled = False
        ControlsChanged Me, False
        dbContractorName_DataChanged = False
    End If
    
    If cmdSaveHole.Enabled Then
        If CallingObjectName <> "cmdSaveHole" Then
            If MsgBox("Do you want to save changes made to Hole information for Run #" & mvarCurRunNo & "?", vbYesNo) = vbNo Then
                'Force Hole to reload itself
                TabHeaderId(C_TAB_HOLE) = 0
                LoadHoleInfo
                SaveChangedData = True
                GoTo exit_function
            End If
        End If
        
        If Not ValidateHoleInfo Then GoTo exit_function
        
        If Not SaveHoleInfo Then
            MsgBox "Unable to save Run #" & mvarCurRunNo & " hole information. Please check you have entered valid information", vbOK, "Input Error"
            GoTo exit_function
        End If
        
        cmdSaveHole.Enabled = False
        ControlsChanged Me, False
    End If
    
    If cmdSaveTool.Enabled Then
        If CallingObjectName <> "cmdSaveTool" Then
            If MsgBox("Do you want to save changes made to Tool Data for Tool " & txtToolID.Text & "?", vbYesNo) = vbNo Then
                'Force Tool to reload itself
                LoadToolInfo
                SaveChangedData = True
                GoTo exit_function
            End If
        End If
            
        If Not ValidateToolInfo Then GoTo exit_function
    
        If Not SaveToolInfo Then
            MsgBox "Unable to save Tool " & txtToolID.Text & " information. Please check you have entered valid information", vbOK, "Input Error"
            GoTo exit_function
        End If
        
        cmdSaveTool.Enabled = False
        ControlsChanged Me, False
    End If
    
    If cmdSaveTelemetry.Enabled Then
        If CallingObjectName <> "cmdSaveTelemetry" Then
            If MsgBox("Do you want to save changes made to Telemetry information for Run #" & mvarCurRunNo & "?", vbYesNo) = vbNo Then
                'Force Telemetry to reload itself
                TabHeaderId(C_TAB_TELEMETRY) = 0
                LoadTelemetryInfo
                SaveChangedData = True
                GoTo exit_function
            End If
        End If
        If Not ValidateTelemetryInfo Then GoTo exit_function
        
        If Not SaveTelemetryInfo Then
            MsgBox "Unable to save Run #" & mvarCurRunNo & " telemetry information. Please check you have entered valid information", vbOK, "Input Error"
            GoTo exit_function
        End If
        
        cmdSaveTelemetry.Enabled = False
        ControlsChanged Me, False
        optToolPowerChanged = False
        optPulserPowerTypeChanged = False
    End If
    
    If cmdSaveMud.Enabled Then
        If CallingObjectName <> "cmdSaveMud" Then
            If MsgBox("Do you want to save changes made to Mud information for Run #" & mvarCurRunNo & "?", vbYesNo) = vbNo Then
                'Force Mud to reload itself
                TabHeaderId(C_TAB_MUD) = 0
                LoadMudInfo
                SaveChangedData = True
                GoTo exit_function
            End If
        End If
        
        If Not ValidateMudInfo Then GoTo exit_function
        
        If Not SaveMudInfo Then
            MsgBox "Unable to save  Run #" & mvarCurRunNo & " mud information. Please check you have entered valid information", vbOK, "Input Error"
            GoTo exit_function
        End If
        
        cmdSaveMud.Enabled = False
        ControlsChanged Me, False
        optMudTypeChanged = False
    
    End If
    
    If cmdSaveTime.Enabled Then
        If CallingObjectName <> "cmdSaveTime" Then
            If MsgBox("Do you want to save changes made to Time information for Run #" & mvarCurRunNo & "?", vbYesNo) = vbNo Then
                'Force Time to reload itself
                TabHeaderId(C_TAB_TIME) = 0
                LoadTimeInfo
                SaveChangedData = True
                GoTo exit_function
            End If
        End If
        
        If Not ValidateTimeInfo Then GoTo exit_function
        
        If Not SaveTimeInfo Then
            MsgBox "Unable to save  Run #" & mvarCurRunNo & " time information. Please check you have entered valid information", vbOK, "Input Error"
            GoTo exit_function
        End If
        
        cmdSaveTime.Enabled = False
        ControlsChanged Me, False
    
    End If

    SaveChangedData = True

exit_function:
    mvarSaving = False
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveChangedData"
    Resume exit_function

End Function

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


Private Sub tvwLWD_NodeClick(ByVal Node As MSComctlLib.Node)
    Dim firstnode As Boolean
    
    On Error GoTo 0

    'Prepare current node for change
    If mvarLWDCurNode Is Nothing Then
        
        Set mvarLWDCurNode = Node
        firstnode = True
    
    Else
        
        If mvarLWDCurNode.Child Is Nothing Then mvarLWDCurNode.Expanded = False
            
        'Check if any info for run has changed and moving to new run
        If Node.Key <> mvarLWDCurNode.Key And Len(mvarLWDHeaderID) > 0 Then
            If Not SaveChangedData Then
                GoTo exit_sub
            End If
        End If
    End If
    
    'If moved to a new tree node change the current selected node and perform necessary
    'form changes
    If Node.Key <> mvarLWDCurNode.Key Then
'        tvwLWD.Visible = False
        ChangeSelectedNode tvwLWD, tvwLWD.SelectedItem
        If Not Node.Expanded Then Node.Expanded = True
        tvwLWD.Visible = True
    End If
    
    Set mvarLWDCurNode = Node
    
exit_sub:
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".tvwLWD_NodeClick"
    Resume exit_sub

End Sub

Private Sub txtAlkalinity_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtAlkalinityMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtAlkalinityMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtAzEnd_Change()
    cmdSaveHole.Enabled = True
End Sub

Private Sub txtAzStart_Change()
    cmdSaveHole.Enabled = True
End Sub

Private Sub txtBitRunNo_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtBitRunNo_Click()
    dbBitRun.Visible = False
End Sub

Private Sub txtCaCl2_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtCaCl2Min_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtCaCl2Max_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtCaCl2Water_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtCaCl2WaterMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtCaCl2WaterMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtChlorides_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtChloridesMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtChloridesMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtChokeSize_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtComments_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtCorr_Solids_pc_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtCorr_Solids_pcMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtCorr_Solids_pcMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtDataDensity_Change()
    cmdSaveTool.Enabled = True
End Sub

Private Sub txtDataRate_Change()
    cmdSaveTool.Enabled = True
End Sub

Private Sub txtDistToBit_Change()
    cmdSaveTool.Enabled = True
End Sub

Private Sub txtElectricalStability_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtElectricalStabilityMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtElectricalStabilityMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtEngineers_Change()
    cmdSaveHeader.Enabled = True
End Sub

'YFC20251016 Add Witnesses====
Private Sub txtWitnesses_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtEsterWaterRatio_Change()
'    Dim Angka As Integer
'    If txtEsterWaterRatio.Text <> "" Then
'      Angka = 100 - CInt(txtEsterWaterRatio.Text)
'      txtWaterRatio.Text = CStr(Angka)
'    End If
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtEsterWaterRatioMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtEsterWaterRatioMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtWaterRatio_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtWaterRatioMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtWaterRatioMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtExpectedFlowRate_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtFL_API_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtFL_APIMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtFL_APIMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtFL_HPHT_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtFL_HPHTMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtFL_HPHTMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtFViscosity_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtFViscosityMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtFViscosityMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtHGS_pc_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtHGS_pcMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtHGS_pcMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtHole_Problems_Change()
    cmdSaveHole.Enabled = True
End Sub

Private Sub txtHotMudWeight_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtHotMudWeightMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtHotMudWeightMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtInclEnd_Change()
    cmdSaveHole.Enabled = True

End Sub

Private Sub txtInclStart_Change()
    cmdSaveHole.Enabled = True
End Sub

Private Sub txtKCL_pc_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtKCL_pcMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtKCL_pcMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtLCM_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtLCMMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtLCMMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtLime_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtLimeMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtLimeMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtLWDCsgShoe_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtLWDpipTag_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtMaxCircBHT_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtMaxExpectedROP_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtMinFlowRate_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtModelNo_Change()
    cmdSaveTool.Enabled = True
End Sub

Private Sub txtMudName_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtMudWeight_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtMudWeightMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtMudWeightMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtNaCl_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtNaClMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtNaClMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtOil_pc_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtOil_pcMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtOil_pcMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtPH_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtPHMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtPHMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtPressureDrop_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtPulserAh_In_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtPulserAh_Out_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtPulserFreq_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtPViscosity_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtPViscosityMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtPViscosityMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRm_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRm_Temp_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRmc_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRmc_Temp_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRmf_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRmf_Temp_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtRunNo_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtSCRunNo_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtSerialNo_Change()
    cmdSaveTool.Enabled = True
End Sub

Private Sub txtStartTimeDelay_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtTelemetryRate_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtToolBatteryAh_In_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtToolBatteryAh_Out_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtToolBatteryType_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtToolMemoryIn_Change()
    cmdSaveTelemetry.Enabled = True
End Sub

Private Sub txtToolStringDesc_Change()
    cmdSaveHeader.Enabled = True
End Sub

Private Sub txtTotDownTime_Change()
    cmdSaveTime.Enabled = True
End Sub



Private Sub txtTotDownTime_LostFocus()
'//ARS-20120101
    showDefaultTotalTime
End Sub

Private Sub txtTotInvisibleLostTime_Change()
    cmdSaveTime.Enabled = True
End Sub

Private Sub txtTotInvisibleLostTime_LostFocus()
'//ARS-20120101
    showDefaultTotalTime
End Sub


Private Sub txtTotDrillingTime_Change()
    cmdSaveTime.Enabled = True
End Sub

Private Sub txtTotLostTime_Change()
    cmdSaveTime.Enabled = True
End Sub

Private Sub txtTotLostTime_LostFocus()
'//ARS-20120101
    showDefaultTotalTime
End Sub

Private Sub txtTotPumpTime_Change()
    cmdSaveTime.Enabled = True
End Sub

Private Sub txtTotTrippingTime_Change()
    cmdSaveTime.Enabled = True
End Sub

Private Sub txtTotTrippingTime_LostFocus()
'//ARS-20120101
    showDefaultTotalTime
End Sub

Private Sub txtTotWipingTime_Change()
    cmdSaveTime.Enabled = True
End Sub

Private Sub txtWater_pc_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtWater_pcMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtWater_pcMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtWaterPhaseSal_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtWaterPhaseSalMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtWaterPhaseSalMax_Change()
    cmdSaveMud.Enabled = True
End Sub

Private Sub txtYieldPoint_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtYieldPointMin_Change()
    cmdSaveMud.Enabled = True
End Sub
Private Sub txtYieldPointMax_Change()
    cmdSaveMud.Enabled = True
End Sub
