VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmMain 
   AutoRedraw      =   -1  'True
   Caption         =   "R-WEB Replication Manager"
   ClientHeight    =   9150
   ClientLeft      =   1725
   ClientTop       =   2460
   ClientWidth     =   11400
   ForeColor       =   &H80000017&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9150
   ScaleWidth      =   11400
   Begin MSComctlLib.Toolbar tlbMain 
      Align           =   1  'Align Top
      Height          =   810
      Left            =   0
      TabIndex        =   48
      Top             =   0
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   1429
      ButtonWidth     =   1402
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imlToolbar"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   14
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "New"
            Key             =   "ButtonNewDB"
            Object.ToolTipText     =   "New Database"
            ImageKey        =   "DBNew"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Publish"
            Key             =   "ButtonPublishDB"
            Object.ToolTipText     =   "Publish Database"
            ImageKey        =   "DBPublish"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Subscribe"
            Key             =   "ButtonSubscribe"
            Object.ToolTipText     =   "Subscribe to a Publication"
            ImageKey        =   "DBSubscribe"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Backup"
            Key             =   "ButtonBackup"
            Object.ToolTipText     =   "Backup Database"
            ImageKey        =   "Backup"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Restore"
            Key             =   "ButtonRestore"
            Object.ToolTipText     =   "Restore Database"
            ImageKey        =   "Restore"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Schedule"
            Key             =   "ButtonScheduledBackup"
            Object.ToolTipText     =   "Schedule Backup"
            ImageKey        =   "ScheduledBackup"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "View Job"
            Key             =   "ButtonViewJob"
            Object.ToolTipText     =   "View Job"
            ImageKey        =   "ViewJob"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Exec Job"
            Key             =   "ButtonExecuteJob"
            Object.ToolTipText     =   "Execute Job"
            ImageKey        =   "ExecuteJob"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Clear Job"
            Key             =   "ButtonClearJob"
            Object.ToolTipText     =   "Clear Job"
            ImageKey        =   "ClearJob"
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   "Upgrade"
            Key             =   "ButtonUpgradeDB"
            Object.ToolTipText     =   "Upgrade R-WEB Database"
            ImageKey        =   "UpgradeDB"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar sbrReplicate 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   5
      Top             =   8850
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   529
      SimpleText      =   "Ready"
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   17039
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Picture         =   "frmMain.frx":0442
            Key             =   "Server"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.ImageList imlToolbar 
      Left            =   8940
      Top             =   3360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   255
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":0894
            Key             =   "DBNew"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":14E6
            Key             =   "DBPublish"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2138
            Key             =   "DBSubscribe"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2D8A
            Key             =   "Backup"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":39DC
            Key             =   "Restore"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":462E
            Key             =   "ScheduledBackup"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":5280
            Key             =   "ViewJobs"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":5ED2
            Key             =   "UpgradeDB"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":6B24
            Key             =   "ViewJob"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":7776
            Key             =   "ExecuteJob"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":83C8
            Key             =   "ClearJob"
         EndProperty
      EndProperty
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   10000
      Left            =   8250
      Top             =   3630
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   315
      Left            =   0
      TabIndex        =   32
      Top             =   8850
      Visible         =   0   'False
      Width           =   5385
      _ExtentX        =   9499
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin MSComctlLib.ImageList imgServer32 
      Left            =   8190
      Top             =   2430
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":901A
            Key             =   "imgDatabase"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":92AC
            Key             =   "imgDatabaseShared"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":953E
            Key             =   "imgTable"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":97B0
            Key             =   "imgView"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":9A42
            Key             =   "imgStoredProc"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":9CD4
            Key             =   "imgUser"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":9F66
            Key             =   "imgRole"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":A1F8
            Key             =   "imgRule"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":A48A
            Key             =   "imgTableShared"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":A6FC
            Key             =   "imgPublication"
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picSplitter 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      FillColor       =   &H00808080&
      Height          =   4800
      Left            =   2880
      ScaleHeight     =   2090.126
      ScaleMode       =   0  'User
      ScaleWidth      =   780
      TabIndex        =   8
      Top             =   660
      Visible         =   0   'False
      Width           =   72
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   2985
      Left            =   3090
      TabIndex        =   7
      Top             =   1290
      Width           =   5025
      _ExtentX        =   8864
      _ExtentY        =   5265
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin MSComctlLib.ImageList imgServer 
      Left            =   8190
      Top             =   1860
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   35
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":A98E
            Key             =   "imgServer"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":AAA0
            Key             =   "imgCloseFolder"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":ABB2
            Key             =   "imgOpenFolder"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":ACC4
            Key             =   "imgDatabase"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":ADD6
            Key             =   "imgDatabaseShared"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":AEE8
            Key             =   "imgTable"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":AFFA
            Key             =   "imgView"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B10C
            Key             =   "imgStoredProc"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B21E
            Key             =   "imgUser"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B330
            Key             =   "imgRole"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B442
            Key             =   "imgRule"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B554
            Key             =   "imgDefault"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B666
            Key             =   "imgPublication"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B778
            Key             =   "imgSnapshotAgent"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B88A
            Key             =   "imgSubscriptionAgent"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":B99C
            Key             =   "imgSubscription"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":BAAE
            Key             =   "imgTableShared"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":BBC0
            Key             =   "imgAgentNotRunning"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":C112
            Key             =   "imgAgentRunning"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":C664
            Key             =   "imgAgentRunningError"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":CBB6
            Key             =   "imgAgentRunningRetry"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":CCC8
            Key             =   "imgSubscriptionAgentNotRunning"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":CDDA
            Key             =   "imgSubscriptionAgentRunning"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":CEEC
            Key             =   "imgSubscriptionAgentRunningError"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":CFFE
            Key             =   "imgSubscriptionAgentRunningRetry"
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D110
            Key             =   "imgSnapshotAgentNotRunning"
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D222
            Key             =   "imgSnapshotAgentRunning"
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D334
            Key             =   "imgSnapshotAgentRunningError"
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D446
            Key             =   "imgSnapshotAgentRunningRetry"
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D558
            Key             =   "imgReplicationMonitor"
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D66A
            Key             =   "imgPublisher"
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D77C
            Key             =   "imgMergePublication"
         EndProperty
         BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D88E
            Key             =   "imgArticle"
         EndProperty
         BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":D9A0
            Key             =   "imgDBObsolete"
         EndProperty
         BeginProperty ListImage35 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":DCF2
            Key             =   "imgDBNonRWeb"
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtStatus 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1140
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   6810
      Width           =   11475
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   8190
      Top             =   3030
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   2985
      Left            =   60
      TabIndex        =   2
      Top             =   840
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   5265
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   353
      LabelEdit       =   1
      Style           =   7
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.ListBox List2 
      Height          =   2790
      Left            =   5460
      TabIndex        =   1
      Top             =   1470
      Visible         =   0   'False
      Width           =   2265
   End
   Begin VB.ListBox List1 
      Height          =   2790
      Left            =   3060
      Sorted          =   -1  'True
      TabIndex        =   0
      Top             =   1470
      Visible         =   0   'False
      Width           =   2295
   End
   Begin MSComctlLib.ImageList imgSort 
      Left            =   8190
      Top             =   1290
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   8
      ImageHeight     =   8
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":E044
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":E0F6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picButtons 
      Height          =   2055
      Left            =   60
      ScaleHeight     =   1995
      ScaleWidth      =   11415
      TabIndex        =   9
      Top             =   4410
      Visible         =   0   'False
      Width           =   11475
      Begin VB.CommandButton btnScheduleBackup 
         Caption         =   "Schedule Backup"
         Height          =   945
         Left            =   6480
         Picture         =   "frmMain.frx":E1A8
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   780
         Width           =   1575
      End
      Begin VB.CommandButton cmdPrimaryKeys 
         Caption         =   "Primary Key Check"
         Enabled         =   0   'False
         Height          =   435
         Left            =   9210
         TabIndex        =   46
         Top             =   780
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdIntegrity 
         Caption         =   "Integrity Check"
         Enabled         =   0   'False
         Height          =   435
         Left            =   7860
         TabIndex        =   45
         Top             =   780
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdCreateDatabase 
         Caption         =   "New Database"
         Height          =   945
         Left            =   3150
         MaskColor       =   &H00FF00FF&
         Picture         =   "frmMain.frx":F50A
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   510
         UseMaskColor    =   -1  'True
         Width           =   1245
      End
      Begin VB.CommandButton cmdBackupLog 
         Caption         =   "Backup Log"
         Enabled         =   0   'False
         Height          =   435
         Left            =   3570
         TabIndex        =   43
         Top             =   1560
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdShrink 
         Caption         =   "Shrink"
         Enabled         =   0   'False
         Height          =   435
         Left            =   4650
         TabIndex        =   42
         Top             =   1560
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdRWEBPublicationProperties 
         Caption         =   "Well Filter"
         Enabled         =   0   'False
         Height          =   945
         Left            =   2700
         MaskColor       =   &H00FF00FF&
         Picture         =   "frmMain.frx":1086C
         Style           =   1  'Graphical
         TabIndex        =   41
         ToolTipText     =   "Publish a database"
         Top             =   510
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdConflict 
         Caption         =   "Conflict"
         Enabled         =   0   'False
         Height          =   345
         Left            =   7590
         TabIndex        =   34
         Top             =   1410
         Visible         =   0   'False
         Width           =   675
      End
      Begin VB.CommandButton cmdStartSync 
         Caption         =   "Start/Stop Sync"
         Enabled         =   0   'False
         Height          =   435
         Left            =   6450
         TabIndex        =   11
         Top             =   1350
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdSnapshot 
         Caption         =   "Snapshot"
         Enabled         =   0   'False
         Height          =   375
         Left            =   10500
         TabIndex        =   29
         Top             =   1590
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdRemoveTables 
         Caption         =   "Un-Publish"
         Enabled         =   0   'False
         Height          =   375
         Left            =   10290
         TabIndex        =   30
         Top             =   1290
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdRemoveArticle 
         Caption         =   "Remove Article"
         Enabled         =   0   'False
         Height          =   435
         Left            =   9240
         TabIndex        =   36
         Top             =   1470
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdDropSubscriber 
         Caption         =   "Drop Subscriber"
         Enabled         =   0   'False
         Height          =   435
         Left            =   8580
         TabIndex        =   19
         Top             =   1260
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton cmdUnSubscribeDatabase 
         Caption         =   "Un-Subscribe Database"
         Enabled         =   0   'False
         Height          =   435
         Left            =   3990
         TabIndex        =   24
         Top             =   780
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Publish All Articles"
         Enabled         =   0   'False
         Height          =   435
         Left            =   7410
         TabIndex        =   10
         Top             =   870
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdPublish 
         Caption         =   "Publish Article"
         Enabled         =   0   'False
         Height          =   435
         Left            =   6300
         TabIndex        =   31
         Top             =   870
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdRemovePublication 
         Caption         =   "Remove Publication"
         Enabled         =   0   'False
         Height          =   435
         Left            =   5250
         TabIndex        =   35
         Top             =   780
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdUnPublishDatabase 
         Caption         =   "Un-Publish Database"
         Enabled         =   0   'False
         Height          =   435
         Left            =   6390
         TabIndex        =   26
         Top             =   450
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdRemoveColumn 
         Caption         =   "Remove Column from Publication"
         Enabled         =   0   'False
         Height          =   435
         Left            =   7770
         TabIndex        =   40
         Top             =   360
         Visible         =   0   'False
         Width           =   2115
      End
      Begin VB.CommandButton cmdAddColumn 
         Caption         =   "Add Column to Publication"
         Enabled         =   0   'False
         Height          =   435
         Left            =   7770
         TabIndex        =   39
         Top             =   0
         Visible         =   0   'False
         Width           =   2115
      End
      Begin VB.CommandButton cmdRWEBSubscription 
         Caption         =   "Subscription"
         Height          =   945
         Left            =   1380
         MaskColor       =   &H00FF00FF&
         Picture         =   "frmMain.frx":11BCE
         Style           =   1  'Graphical
         TabIndex        =   38
         ToolTipText     =   "Subscribe to a Published database"
         Top             =   510
         Width           =   1245
      End
      Begin VB.CommandButton cmdRWEBPublication 
         Caption         =   "Publication"
         Height          =   945
         Left            =   60
         MaskColor       =   &H00FF00FF&
         Picture         =   "frmMain.frx":12F30
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Publish a database"
         Top             =   510
         Width           =   1245
      End
      Begin VB.CommandButton cmdBackup 
         Caption         =   "Backup"
         Height          =   945
         Left            =   510
         Picture         =   "frmMain.frx":14292
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   1020
         Width           =   1245
      End
      Begin VB.CommandButton cmdRWEB_Login 
         Caption         =   "RWEB Login"
         Enabled         =   0   'False
         Height          =   435
         Left            =   3480
         TabIndex        =   33
         Top             =   0
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdMerge 
         BackColor       =   &H00008000&
         Caption         =   "Merge"
         Enabled         =   0   'False
         Height          =   435
         Left            =   10170
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   60
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdPublishDatabase 
         Caption         =   "Publish Database"
         Enabled         =   0   'False
         Height          =   435
         Left            =   5310
         TabIndex        =   27
         Top             =   450
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdSubscribeDatabase 
         Caption         =   "Subscribe Database"
         Enabled         =   0   'False
         Height          =   435
         Left            =   8580
         TabIndex        =   25
         Top             =   840
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdSubscribePull 
         Caption         =   "Subscribe Pull"
         Enabled         =   0   'False
         Height          =   435
         Left            =   5340
         TabIndex        =   23
         Top             =   1350
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdMergePull 
         Caption         =   "Merge Pull"
         Enabled         =   0   'False
         Height          =   945
         Left            =   4140
         Picture         =   "frmMain.frx":155F4
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Synchronise a Subscription with it's Publisher"
         Top             =   510
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdUninstallDistributor 
         Caption         =   "Drop Distributor"
         Enabled         =   0   'False
         Height          =   435
         Left            =   1140
         TabIndex        =   21
         Top             =   0
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdInstallDistributor 
         Caption         =   "Create Distibutor"
         Enabled         =   0   'False
         Height          =   435
         Left            =   0
         TabIndex        =   20
         Top             =   0
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.CommandButton cmdRestore 
         Caption         =   "Restore"
         Height          =   945
         Left            =   1890
         Picture         =   "frmMain.frx":16956
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   1050
         Width           =   1245
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Enabled         =   0   'False
         Height          =   435
         Left            =   5790
         TabIndex        =   16
         Top             =   1560
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.CommandButton cmdViewJob 
         Caption         =   "View Job"
         Height          =   435
         Left            =   4710
         TabIndex        =   15
         Top             =   0
         Width           =   975
      End
      Begin VB.CommandButton cmdExecuteJob 
         Caption         =   "Execute Job"
         Height          =   435
         Left            =   5700
         TabIndex        =   14
         Top             =   0
         Width           =   1005
      End
      Begin VB.CommandButton cmdClearJob 
         Caption         =   "Clear Job"
         Height          =   435
         Left            =   6720
         TabIndex        =   13
         Top             =   0
         Width           =   1005
      End
      Begin VB.CommandButton cmdWorkDir 
         Caption         =   "Working Directory"
         Enabled         =   0   'False
         Height          =   435
         Left            =   2280
         TabIndex        =   12
         Top             =   0
         Visible         =   0   'False
         Width           =   1125
      End
   End
   Begin VB.TextBox txtServer 
      BackColor       =   &H80000018&
      ForeColor       =   &H80000017&
      Height          =   555
      Left            =   3060
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   690
      Visible         =   0   'False
      Width           =   5025
   End
   Begin VB.Image imgSplitter 
      Height          =   4785
      Left            =   2730
      MousePointer    =   9  'Size W E
      Top             =   660
      Width           =   150
   End
   Begin VB.Label lblConnection 
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000017&
      Height          =   315
      Left            =   840
      TabIndex        =   3
      Top             =   870
      Visible         =   0   'False
      Width           =   1905
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'modification history
'AS-20150916:
'  support create subscriber on SQL Server 2014 by adding publisher as Linked Server first,
'  before running the normal process.

Option Explicit


'Private WithEvents SQLMerge1 As SQLMerge

Private Const TOOLBAR_KEY_NEW_DB As String = "ButtonNewDB"
Private Const TOOLBAR_KEY_PUBLISH_DB As String = "ButtonPublishDB"
Private Const TOOLBAR_KEY_SUBSCRIBE As String = "ButtonSubscribe"
Private Const TOOLBAR_KEY_BACKUP As String = "ButtonBackup"
Private Const TOOLBAR_KEY_RESTORE As String = "ButtonRestore"
Private Const TOOLBAR_KEY_SCHEDULED_BACKUP As String = "ButtonScheduledBackup"
Private Const TOOLBAR_KEY_VIEW_JOB As String = "ButtonViewJob"
Private Const TOOLBAR_KEY_EXECUTE_JOB As String = "ButtonExecuteJob"
Private Const TOOLBAR_KEY_CLEAR_JOB As String = "ButtonClearJob"
Private Const TOOLBAR_KEY_UPGRADE_DB As String = "ButtonUpgradeDB"
Private Const EXPRESS_EDITION_VERSION As String = "Express Edition"

Dim mbMoving As Boolean
Const sglSplitLimit = 500
Dim ServerDBVersion As String

'Dim dmoApp As SQLDMO.Application

Dim dmoSvrs As SQLDMO.RegisteredServers
Dim aSvr As SQLDMO.RegisteredServer
'Dim aSQLSvr As SQLDMO.SQLServer
Dim aRep As SQLDMO.Replication
'Dim aMrg As MergeArticle
'Dim aMrg2 As MergeArticle


Dim bPubBold As Boolean
Dim lPubColr As Long

Dim bSubBold As Boolean
Dim lSubColr As Long

Dim bSubPullBold As Boolean
Dim lSubPullColr As Long

Dim bJobBold As Boolean
Dim lJobColr As Long

Dim WithEvents aBackup As SQLDMO.Backup
Attribute aBackup.VB_VarHelpID = -1
Dim WithEvents aRestore As SQLDMO.Restore
Attribute aRestore.VB_VarHelpID = -1

Dim frmRestoreProgress As frmRestore
Dim frmBackupProgress As frmProgress

Dim vwDatabase As MSComctlLib.ListViewConstants
Dim vwTable As MSComctlLib.ListViewConstants
Dim vwView As MSComctlLib.ListViewConstants
Dim vwStoredProc As MSComctlLib.ListViewConstants
Dim vwUser As MSComctlLib.ListViewConstants
Dim vwRole As MSComctlLib.ListViewConstants
Dim vwRule As MSComctlLib.ListViewConstants
Dim vwDefault As MSComctlLib.ListViewConstants

Dim sCompleteMsg As String

#If False Then
   Dim sSql
   Dim Value
#End If




Private Sub aBackup_Complete(ByVal Message As String)
'    'sbrReplicate.SimpleText = Message
'    If Not (frmBackupProgress Is Nothing) Then
'        On Error Resume Next
'        Unload frmBackupProgress
'        ReleaseObject frmBackupProgress
'    End If
'
'    MsgBox "The backup operation has been completed successfully.", vbInformation
    sCompleteMsg = "The backup operation has been completed successfully."
End Sub

Private Sub aBackup_PercentComplete(ByVal Message As String, ByVal Percent As Long)
    'sbrReplicate.SimpleText = Message & ": " & Percent
    frmBackupProgress.ProgressVal Percent
    DoEvents
End Sub


Private Sub aRestore_Complete(ByVal Message As String)
    'sbrReplicate.SimpleText = Message
    If Not (frmRestoreProgress Is Nothing) Then
        On Error Resume Next
        Unload frmRestoreProgress
        ReleaseObject frmRestoreProgress
    End If
    
    MsgBox "Restore of database '" & aRestore.Database & "' completed successfully.", vbInformation
End Sub


Private Sub aRestore_PercentComplete(ByVal Message As String, ByVal Percent As Long)
    'sbrReplicate.SimpleText = Message & ": " & Percent
    frmRestoreProgress.ProgressVal Percent
    DoEvents
End Sub


Private Sub btnScheduleBackup_Click()
Dim aDatabase As SQLDMO.Database
Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String

Dim oJob As SQLDMO.Job
Dim oJobStepBackup As SQLDMO.JobStep
Dim oSchedule As SQLDMO.JobSchedule
Dim oJobStepClearLog As SQLDMO.JobStep
Dim oJobStepShrinkDB As SQLDMO.JobStep
Dim sBackupLocation As String


   On Error Resume Next
   Err.Clear
   Set aNode = TreeView1.SelectedItem
   'sDatabase = TreeView1.SelectedItem.Text
   If Err <> 0 Or (aNode Is Nothing) Then
      If Not (aNode Is Nothing) Then
         Set aNode = Nothing
      End If
      GoTo exit_sub
   End If
   On Error GoTo 0
   
   If (aNode.Parent Is Nothing) Then
      GoTo exit_sub
   End If
   
   If aNode.Parent.key <> "DatabaseRoot" Then
      GoTo exit_sub
   End If
   
   sDatabase = aNode.Text
   
   'Does backup already exist
   On Error Resume Next
   ReleaseObject oJob
   objServer.JobServer.Jobs.Refresh
   Set oJob = objServer.JobServer.Jobs(sDatabase & " Backup")
   On Error GoTo err_handler
   If Not (oJob Is Nothing) Then
      MsgBox "A backup job already exists", vbExclamation, "Schedule Backup"
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
   If MsgBox("Create backup schedule for database '" & sDatabase & "' to run every day at midnight and noon?", vbQuestion + vbYesNo, "Schedule Backup") = vbNo Then
      GoTo exit_sub
   End If
   frmBackupLocation.Show vbModal, Me

   If frmBackupLocation.DialogResult = False Then
      GoTo exit_sub
   End If

   DoEvents
   sBackupLocation = frmBackupLocation.BackupPath
   sBackupLocation = Trim$(sBackupLocation)
   
   
   Set oJob = New SQLDMO.Job
   oJob.Name = sDatabase & " Backup"
   On Error Resume Next
   oJob.Category = objServer.JobServer.JobCategories("Database Maintenance").Name
   On Error GoTo err_handler
   
   'Add job to JobServer
   objServer.JobServer.Jobs.Add oJob
   oJob.ApplyToTargetServer objServer.Name
   
   'create - Backup step
   Set oJobStepBackup = New SQLDMO.JobStep
   With oJobStepBackup
      .Name = "Backup database"
      .Command = "BACKUP DATABASE [" & sDatabase & "] TO  DISK = N'" & sBackupLocation & "' WITH  INIT ,  NOUNLOAD ,  NAME = N'RWEB_Rig backup',  NOSKIP ,  STATS = 10,  NOFORMAT "
      .OnSuccessAction = SQLDMOJobStepAction_GotoNextStep
      .OnFailAction = SQLDMOJobStepAction_QuitWithFailure
   End With
   oJob.AddStepToJob oJobStepBackup
   
'   'create - Clear transaction log step
'   Set oJobStepClearLog = New SQLDMO.JobStep
'   With oJobStepClearLog
'      .Name = "Clear transaction log"
'      .Command = "DUMP TRANSACTION " & sDatabase & " WITH NO_LOG"
'      .OnSuccessAction = SQLDMOJobStepAction_GotoNextStep
'      .OnFailAction = SQLDMOJobStepAction_QuitWithFailure
'   End With
'   oJob.AddStepToJob oJobStepClearLog
   
   'create - Shrink database step
   Set oJobStepShrinkDB = New SQLDMO.JobStep
   With oJobStepShrinkDB
      .Name = "Shrink database"
      .Command = "DBCC SHRINKDATABASE (N'" & sDatabase & "',0,TRUNCATEONLY)"
      .OnSuccessAction = SQLDMOJobStepAction_QuitWithSuccess
      .OnFailAction = SQLDMOJobStepAction_QuitWithFailure
   End With
   oJob.AddStepToJob oJobStepShrinkDB
   
   'create schedule
   Set oSchedule = New SQLDMO.JobSchedule
   oSchedule.Name = "Backup schedule"
   oSchedule.Schedule.FrequencyType = SQLDMOFreq_Daily      'Every day
   oSchedule.Schedule.FrequencyInterval = 1                 'Every 1 day
   oSchedule.Schedule.FrequencySubDay = SQLDMOFreqSub_Hour  'Hour interval type
   oSchedule.Schedule.FrequencySubDayInterval = 12          'Every 12 hours
   oSchedule.Schedule.ActiveStartDate = Format$(Now, "yyyymmdd")
   oJob.JobSchedules.Add oSchedule

'Finished

   MsgBox "Scheduled backup job created", vbInformation, "Schedule Backup"
exit_sub:
    
   ReleaseObject frmBackupLocation
   ReleaseObject aBackupDevice
   ReleaseObject aBackup
   ReleaseObject aDatabase
   ReleaseObject aNode
   Screen.MousePointer = vbDefault
   Exit Sub
    
err_handler:
   MsgBox Err.Number & ": " & Err.Description
   Resume exit_sub
Resume
End Sub


Private Sub cmdAddColumn_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim sPublication As String
Dim sPublisher As String
Dim iOfs As Long
Dim oRepTable As SQLDMO.ReplicationTable2

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sPublication = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.Image <> "imgPublication") Then
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    
    iOfs = InStr(1, sPublication, ":")
    If iOfs <> 0 Then
        sDatabase = Mid$(sPublication, iOfs + 1)
        sPublication = Left$(sPublication, iOfs - 1)
    End If
    
    Set aRepDBase = aRep.ReplicationDatabases(sDatabase)
    Set oRepTable = Nothing
    For iVar = 1 To aRepDBase.ReplicationTables.Count
        If aRepDBase.ReplicationTables(iVar).Name = "Well_Table" Then
            Set oRepTable = aRepDBase.ReplicationTables(iVar)
            Exit For
        End If
    Next
    If Not (oRepTable Is Nothing) Then
        oRepTable.ReplicationAddColumn "NewStuff", "char(10)", "all"
    Else
        MsgBox "Didn't find 'Well_Table'"
    End If
    
    ShowDatabaseTree
    
    ReleaseObject aNode
    ReleaseObject oRepTable
    ReleaseObject aRepDBase
    
    Screen.MousePointer = vbDefault
Exit Sub

    Set aGoodPub = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    'Set aDistPub.r = Nothing
    Set aDistPub = New SQLDMO.DistributionPublication
    
    aDistPub.Name = sDatabase
    aDistPub.PublicationDB = sDatabase
    aDistPub.PublicationType = SQLDMOPublication_Merge
    
    'aDistPub.PublicationAttributes
    'aDistPub.VendorName
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    aMergePub.Name = sDatabase
    aMergePub.Description = "Merge publication of RWEBDB_Pub database from Publisher MIKEM."
    aMergePub.Enabled = True
    'aMergePub.PublicationAttributes
    
    'aMergePub.SnapshotMethod =
    Set aMrgArt = New MergeArticle
    aMrgArt.ArticleType = SQLDMORep_TableBased
    aMrgArt.Name = "Contractors Table"
    aMrgArt.SourceObjectName = "Contractors Table"
    aMrgArt.SourceObjectOwner = "dbo"
    aMergePub.MergeArticles.Add aMrgArt
    
    'aMergePub.
    
    'aRep.Distributor.DistributionPublishers(1).DistributionPublications.Add aDistPub
   '
    'Set aArticle = New SQLDMO.DistributionArticle
    'aArticle.Name = "Contractors Table"
    'aArticle.SourceObjectName = "Contractors Table"
    'aArticle.SourceObjectOwner = "dbo"
    'aDistPub.DistributionArticles.Add aArticle
End Sub


Private Sub cmdBackup_Click()
Dim aDatabase As SQLDMO.Database
Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
Dim sBackupFile As String


sCompleteMsg = ""

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
    If (aNode.ForeColor <> lJobColr) Then
        If MsgBox("Backup Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If

    'Set aDatabase = aSQLSvr.Databases("RWebCopy")
    'Debug.Print aDatabase.Script
    'Debug.Print aDatabase.ScriptTransfer
    
    Err.Clear
    dlgFile.CancelError = True
    dlgFile.InitDir = objServer.Registry.SQLDataRoot & "\BACKUP\"
    dlgFile.Filter = "Backup Files (*.bak)|*.bak"
    dlgFile.ShowOpen
    DoEvents
    sBackupFile = dlgFile.FileName
    
'    objServer.BackupDevices.Refresh
'    On Error Resume Next
'    Set aBackupDevice = objServer.BackupDevices(sDatabase & "_Bak")
'    On Error GoTo 0
'    If (aBackupDevice Is Nothing) Then
'    'If objServer.BackupDevices.Count = 0 Then
'        Set aBackupDevice = New SQLDMO.BackupDevice
'        aBackupDevice.Name = sDatabase & "_Bak" '"RWebCopy_Bak"
'        aBackupDevice.PhysicalLocation = objServer.Registry.SQLDataRoot & "\BACKUP\" & sDatabase & "_Bakup.Bak"
'        aBackupDevice.Type = SQLDMODevice_DiskDump
'
'        'aBackupDevice.Properties.Count
'        objServer.BackupDevices.Add aBackupDevice
'    'Else
'    '    Set aBackupDevice = aSQLSvr.BackupDevices(1)
'    '    aBackupDevice.Remove
'    End If

    Set aBackup = New SQLDMO.Backup
    aBackup.Database = sDatabase '"RWebCopy"
'    aBackup.Devices = objServer.BackupDevices(sDatabase & "_Bak").Name
    aBackup.Files = "[" & sBackupFile & "]"
    aBackup.Action = SQLDMOBackup_Database
    'aBackup.Files = "C:\Program Files\Microsoft SQL Server\MSSQL\BACKUP\" & sDatabase & "_Bakup.Bak"
    'aBackup.Files = sDatabase & "_Bakup.Bak"
    aBackup.Initialize = True
    'aBackup.
    'aBackup.MediaName = "RWebCopy_Bak"
    'aBackup.MediaDescription = "RWebCopy_Bak"
    'aBackup.Action = SQLDMOBackup_Database
    'aBackup.BackupSetName = "RWebCopy_Bak"
    aBackup.PercentCompleteNotification = 1

    Set frmBackupProgress = New frmProgress
    With frmBackupProgress
        '.Caption = "Backing up database - " & sDatabase
        .Caption = "Backup Progess"
        .lblProgress.Caption = "Backup in Progress..."
        If aBackup.Devices <> "" Then
            .lblDatabase.Caption = "Backing up database: " & aBackup.Database & " to device(s):"
            .lblDevice.Caption = "[" & aBackup.Devices & "]"
        Else
            .lblDatabase.Caption = "Backing up database: " & aBackup.Database & " to file:"
            '.lblDevice.Caption = "[" & aBackup.Files & "]"
            .lblDevice.Caption = sBackupFile
        End If
        
        .Show
    End With
    
    DoEvents
    
    aBackup.SQLBackup objServer


    'Add Yadi 20130321
    If objServer.VersionMajor < 10 Then
       frmBackupProgress.lblDevice.Caption = "Truncating Log"
       DoEvents
    
       Set aBackup = New SQLDMO.Backup
       aBackup.Database = sDatabase
       aBackup.TruncateLog = SQLDMOBackup_Log_NoLog
       aBackup.Action = SQLDMOBackup_Log
       aBackup.Initialize = True
       aBackup.PercentCompleteNotification = 1
       aBackup.SQLBackup objServer
    End If


   
   
   frmBackupProgress.lblDevice.Caption = "Shrinking Database"
   DoEvents
   Set aDatabase = objServer.Databases(sDatabase)
   aDatabase.Shrink 0, SQLDMOShrink_TruncateOnly
   
exit_sub:
    
   If Not (frmBackupProgress Is Nothing) Then
      On Error Resume Next
      Unload frmBackupProgress
      ReleaseObject frmBackupProgress
   End If
   
   If sCompleteMsg <> "" Then
      MsgBox sCompleteMsg, vbInformation
   End If
   
   ReleaseObject aBackupDevice
   ReleaseObject aBackup
   ReleaseObject aDatabase
   ReleaseObject aNode
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   If Err.Number <> 32755 Then
      MsgBox Err.Number & ": " & Err.Description
      sCompleteMsg = ""
   End If
   Resume exit_sub

End Sub


Private Sub cmdBackupLog_Click()
Dim aDatabase As SQLDMO.Database
'Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
    If (aNode.ForeColor <> lJobColr) Then
        If MsgBox("Backup Database Log '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If

'    'Set aDatabase = aSQLSvr.Databases("RWebCopy")
'    'Debug.Print aDatabase.Script
'    'Debug.Print aDatabase.ScriptTransfer
'    objServer.BackupDevices.Refresh
'    On Error Resume Next
'    Set aBackupDevice = objServer.BackupDevices(sDatabase & "_Bak")
'    On Error GoTo 0
'    If (aBackupDevice Is Nothing) Then
'    'If objServer.BackupDevices.Count = 0 Then
'        Set aBackupDevice = New SQLDMO.BackupDevice
'        aBackupDevice.Name = sDatabase & "_Bak" '"RWebCopy_Bak"
'        aBackupDevice.PhysicalLocation = objServer.Registry.SQLDataRoot & "\BACKUP\" & sDatabase & "_Bakup.Bak"
'        aBackupDevice.Type = SQLDMODevice_DiskDump
'
'        'aBackupDevice.Properties.Count
'        objServer.BackupDevices.Add aBackupDevice
'    'Else
'    '    Set aBackupDevice = aSQLSvr.BackupDevices(1)
'    '    aBackupDevice.Remove
'    End If

    Set aBackup = New SQLDMO.Backup
    aBackup.Database = sDatabase '"RWebCopy"
    aBackup.TruncateLog = SQLDMOBackup_Log_NoLog
    aBackup.Action = SQLDMOBackup_Log
    
    
'    aBackup.Devices = objServer.BackupDevices(sDatabase & "_Bak").Name
    'aBackup.Files = "C:\Program Files\Microsoft SQL Server\MSSQL\BACKUP\" & sDatabase & "_Bakup.Bak"
    'aBackup.Files = sDatabase & "_Bakup.Bak"
    aBackup.Initialize = True
    'aBackup.
    'aBackup.MediaName = "RWebCopy_Bak"
    'aBackup.MediaDescription = "RWebCopy_Bak"
    'aBackup.Action = SQLDMOBackup_Database
    'aBackup.BackupSetName = "RWebCopy_Bak"
    aBackup.PercentCompleteNotification = 1

    Set frmBackupProgress = New frmProgress
    With frmBackupProgress
        '.Caption = "Backing up database - " & sDatabase
        .Caption = "Backup Progess"
        .lblProgress.Caption = "Backup in Progress..."
        .lblDatabase.Caption = "Backing up database: " & aBackup.Database & " to device(s):"
        If aBackup.Devices <> "" Then
            .lblDevice.Caption = "[" & aBackup.Devices & "]"
        Else
            .lblDatabase.Caption = "Backing up database: " & aBackup.Database & " to file:"
            .lblDevice.Caption = "[" & aBackup.Files & "]"
        End If
        
        .Show
    End With
    
    DoEvents
    
    aBackup.SQLBackup objServer

exit_sub:
    
    If Not (frmBackupProgress Is Nothing) Then
        On Error Resume Next
        Unload frmBackupProgress
        ReleaseObject frmRestoreProgress
    End If
    
'    ReleaseObject aBackupDevice
    ReleaseObject aBackup
    ReleaseObject aDatabase
    ReleaseObject aNode
    
    Exit Sub
    
err_handler:
    MsgBox Err.Number & ": " & Err.Description
    Resume exit_sub

End Sub

Private Sub cmdClear_Click()
    ClearStatus
End Sub


Private Sub cmdClearJob_Click()
Dim aNode As MSComctlLib.Node
Dim sJobID As String
Dim aJob As SQLDMO.Job

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    If (aNode.ForeColor <> lJobColr) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
        
    sJobID = aNode.key
        
    'If Not (aMrgPullSubs Is Nothing) Then
    '    sJobID = aMrgPullSubs.MergeJobID
    
        Me.MousePointer = vbHourglass
        'MsgBox "JobServer.Status - " & objServer.JobServer.Status

        If objServer.JobServer.Status <> SQLDMOSvc_Running Then
            If objServer.JobServer.Status <> SQLDMOSvc_Starting Then
                If MsgBox("The SQLServerAgent is not currently running." & vbCrLf & vbCrLf & "Do you want to try and start it?", vbQuestion + vbYesNo) = vbYes Then
                    objServer.JobServer.Start
                    GoTo exit_sub
                Else
                    GoTo exit_sub
                End If
            Else
                MsgBox "The SQLServerAgent is currently starting."
                GoTo exit_sub
            End If
        End If
        
        Set aJob = objServer.JobServer.GetJobByID(sJobID)
        aJob.Refresh
        
        aJob.PurgeHistory
        
exit_sub:
    If Not (aJob Is Nothing) Then
        Set aJob = Nothing
    End If
    
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
        
    Me.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdClearJob_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdClearJob_Click"
    Resume exit_sub
End Sub


Private Sub cmdConflict_Click()
    Debug.Print objServer.Replication.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSubscriptionViews.Rows
    
End Sub

Private Sub cmdCreateDatabase_Click()
    frmNewDB.Show vbModal, Me
    
    If Not frmNewDB.IsCancel Then
        DoEvents
        objServer.Databases.Refresh
        ShowDatabaseTree
    End If
    
End Sub

Private Sub cmdDropSubscriber_Click()
    If aRep.Publisher.RegisteredSubscribers.Count > 0 Then
        'aRep.Publisher.RegisteredSubscribers("MIKEM").Remove
        aRep.Publisher.RegisteredSubscribers(objServer.Name).Remove
    End If

End Sub


Private Sub cmdExecuteJob_Click()
Dim aNode As MSComctlLib.Node
Dim sJobID As String
Dim aJob As SQLDMO.Job
Dim aQryResult As SQLDMO.QueryResults

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    If (aNode.ForeColor <> lJobColr) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
        
    sJobID = aNode.key
        
    'If Not (aMrgPullSubs Is Nothing) Then
    '    sJobID = aMrgPullSubs.MergeJobID
    
        Me.MousePointer = vbHourglass
        'MsgBox "JobServer.Status - " & objServer.JobServer.Status

        If objServer.JobServer.Status <> SQLDMOSvc_Running Then
            If objServer.JobServer.Status <> SQLDMOSvc_Starting Then
                If MsgBox("The SQLServerAgent is not currently running." & vbCrLf & vbCrLf & "Do you want to try and start it?", vbQuestion + vbYesNo) = vbYes Then
                    objServer.JobServer.Start
                    GoTo exit_sub
                Else
                    GoTo exit_sub
                End If
            Else
                MsgBox "The SQLServerAgent is currently starting."
                GoTo exit_sub
            End If
        End If
        
        Set aJob = objServer.JobServer.GetJobByID(sJobID)
        aJob.Refresh
        
        Set aQryResult = aJob.EnumHistory
        'On Error Resume Next
        
        'SQLDMOJobExecution_Idle=4
        'SQLDMOJobExecution_Executing=1
        
        If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
            aJob.Invoke
        End If
    
       ' aJob.Refresh
       ' Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
       '     aJob.Refresh
       '     DoEvents
       ' Loop
        
    'End If
    
exit_sub:
    If Not (aJob Is Nothing) Then
        Set aJob = Nothing
    End If
    
    If Not (aQryResult Is Nothing) Then
        Set aQryResult = Nothing
    End If
    
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
        
    Me.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdExecuteJob_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdExecuteJob_Click"
    Resume exit_sub
            
End Sub


Private Sub cmdInstallDistributor_Click()
Dim aDistDataBase As SQLDMO.DistributionDatabase
Dim aDistPublisher As SQLDMO.DistributionPublisher
Dim sPubDir As String
'Dim aSQLSvr As SQLDMO.SQLServer

    On Error GoTo err_handler
    
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
    'Set aSQLSvr = New SQLServer
    'aSQLSvr.Connect aSvr.Name, "sa", "sa"
    'aRep.Uninstall
    
    AddToStatus "--Install Distributor--"
    AddToStatus "DistributorAvailable=" & aRep.Distributor.DistributorAvailable
    AddToStatus "DistributorInstalled=" & aRep.Distributor.DistributorInstalled
    
    If aRep.Distributor.DistributorInstalled <> True Then
    
        Set aDistDataBase = New SQLDMO.DistributionDatabase
        aDistDataBase.Name = "RWeb_Dist"
        aDistDataBase.SecurityMode = SQLDMOSecurity_Normal
        aDistDataBase.StandardLogin = objServer.TrueLogin  '"sa"
        aDistDataBase.StandardPassword = objServer.Password '"sa"
        aDistDataBase.DataFolder = objServer.Registry.SQLDataRoot & "\DATA\" '"C:\Program Files\Microsoft SQL Server\MSSQL\data\"
        aDistDataBase.DataFile = "RWeb_Dist_Data.MDF"
        'aDistDataBase.DataFileSize = 15
        aDistDataBase.LogFolder = objServer.Registry.SQLDataRoot & "\DATA\" '"C:\Program Files\Microsoft SQL Server\MSSQL\data\"
        aDistDataBase.LogFile = "RWeb_Dist_Log.LDF"
        'aDistDataBase.LogFileSize = 15
        aRep.Distributor.DistributionDatabases.Add aDistDataBase
        aRep.Distributor.DistributionServer = objServer.TrueName
        
        aRep.Distributor.Install
        
    End If
    
    If aRep.Distributor.DistributionPublishers.Count <= 0 Then
        Set aDistPublisher = New SQLDMO.DistributionPublisher
        aDistPublisher.Name = objServer.TrueName
        aDistPublisher.DistributionDatabase = "RWeb_Dist"
        'aDistPublisher.DistributionWorkingDirectory = "C:\Program Files\Microsoft SQL Server\MSSQL\REPLDATA"
        'aDistPublisher.DistributionWorkingDirectory = "\\" & objServer.TrueName & "\C$\Work\Data" '"\\MIKEM\C$\Program Files\Microsoft SQL Server\MSSQL\ReplData"
        sPubDir = "\\" & objServer.TrueName & "\" & objServer.Registry.SQLRootPath & "\REPLDATA\"
        sPubDir = Replace(sPubDir, ":", "$")
        aDistPublisher.DistributionWorkingDirectory = sPubDir
        aDistPublisher.TrustedDistributorConnection = False
        aDistPublisher.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        aDistPublisher.PublisherSecurity.StandardLogin = objServer.TrueLogin '"sa"
        aDistPublisher.PublisherSecurity.StandardPassword = objServer.Password '"sa"
                
        aRep.Distributor.DistributionPublishers.Add aDistPublisher
    End If
    
    'aRep.Distributor.DistributionPublishers("MIKEM").BeginAlter
    'aRep.Distributor.DistributionPublishers("MIKEM").PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
    'aRep.Distributor.DistributionPublishers("MIKEM").PublisherSecurity.StandardLogin = "sa"
    'aRep.Distributor.DistributionPublishers("MIKEM").PublisherSecurity.StandardPassword = "sa"
    'aRep.Distributor.DistributionPublishers("MIKEM").DoAlter
    
exit_sub:
    If Not (aDistPublisher Is Nothing) Then
        Set aDistPublisher = Nothing
    End If
    If Not (aDistDataBase Is Nothing) Then
        Set aDistDataBase = Nothing
    End If

    'If Not (aSQLSvr Is Nothing) Then
    '    Set aSQLSvr = Nothing
    'End If

    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdInstallDistributor_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdInstallDistributor_Click"
    Resume exit_sub
End Sub


Private Sub cmdIntegrity_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim objJob As SQLDMO.Job
Dim sPublicationName As String

Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMrgArticles As SQLDMO.MergeArticles
'Dim aRepTable As ReplicationTable
Dim objRepTables As SQLDMO.ReplicationTables
Dim objRepTable As SQLDMO.ReplicationTable
Dim sTable As String
Dim sOwner As String
'Dim objMergeFilter As SQLDMO.MergeSubsetFilter

Dim sJobID As String
Dim objQryResult As SQLDMO.QueryResults
Dim nRetry As Integer
Dim frmNewPub As frmPublication
'Dim iUsage As Integer
'Dim fPriority As Single
Dim sSQLWellFilter As String
Dim lWell As Long, nWells As Long
Dim oDatabase As SQLDMO.Database

    Me.MousePointer = vbHourglass
    cmdIntegrity.Enabled = False

ClearStatus

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        GoTo exit_sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    On Error GoTo exit_sub
    If aNode.Parent.key <> "DatabaseRoot" Then
        GoTo exit_sub
    End If
    On Error GoTo err_handler
    
    sDatabase = aNode.Text
Dim oTable As SQLDMO.Table
Dim oKey As SQLDMO.key
Dim oPrimaryTable As SQLDMO.Table
Dim oPrimaryKey As SQLDMO.key
Dim sSql As String
Dim sThisTablePKField As String

   Set oDatabase = objServer.Databases(sDatabase)
       
   For Each oTable In oDatabase.Tables
      If Not oTable.SystemObject Then
         
         AddToStatus "--Checking [" & oTable.Name & "]--"
         
         sThisTablePKField = ""
         For Each oKey In oTable.Keys
            If oKey.Type = SQLDMOKey_Primary Then
               sThisTablePKField = oKey.KeyColumns(1)
            End If
         Next
         
         If sThisTablePKField = "" Then
            sThisTablePKField = oTable.Columns(1).Name
         End If
         
         For Each oKey In oTable.Keys
            If oKey.Type = SQLDMOKey_Foreign Then
               'AddToStatus "   [" & oKey.Name & "]"
               Set oPrimaryTable = oDatabase.Tables(oKey.ReferencedTable)
               If oPrimaryTable.Name <> oTable.Name Then 'Check this out against NorthWind/pubs
                  Set oPrimaryKey = oPrimaryTable.Keys(oKey.ReferencedKey)
                  sSql = "SELECT [" & oTable.Name & "]." & sThisTablePKField & ",[" & oTable.Name & "]." & oKey.KeyColumns(1)
                  sSql = sSql & " FROM [" & oTable.Name & "] LEFT JOIN [" & oPrimaryTable.Name & "]"
                  sSql = sSql & " ON [" & oTable.Name & "]." & oKey.KeyColumns(1) & "=[" & oPrimaryTable.Name & "]." & oPrimaryKey.KeyColumns(1)
                  sSql = sSql & " WHERE [" & oPrimaryTable.Name & "]." & oPrimaryKey.KeyColumns(1) & " IS NULL"
                  sSql = sSql & " AND [" & oTable.Name & "]." & oKey.KeyColumns(1) & " IS NOT NULL"
                  Set objQryResult = oDatabase.ExecuteWithResults(sSql)
                  If objQryResult.Rows > 0 Then
                     'MsgBox "Stop"
                     For iVar = 1 To objQryResult.Rows
                        'AddToStatus "   -== Orphan ==- " & oTable.Name & "." & sThisTablePKField & " = '" & objQryResult.GetColumnString(iVar, 1) & "'"     'sSQL
                        AddToStatus "   -== Orphan ==- " & oTable.Name & "." & oKey.KeyColumns(1) & " = '" & objQryResult.GetColumnString(iVar, 2) & "'"     'sSQL
                     Next
                  End If
               End If   'If oPrimaryTable.Name <> oTable.Name Then
            End If
         Next
         
      End If   'If Not oTable.SystemObject Then
  
   Next

GoTo exit_sub
    
    'If MsgBox("Create a Publication for Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
    '    ReleaseObject aNode
    '    GoTo exit_sub
    'End If
    
    sPublicationName = sDatabase & "_Pub"
    'sPublicationName = InputBox("Publication Name", "New Publication", sPublicationName)
    'sPublicationName = Trim$(sPublicationName)
    
    Set frmNewPub = New frmPublication
    
    With frmNewPub
        .sPublication = sPublicationName
        .sDatabase = sDatabase
    
        .Initialise
        
        .Show vbModal, Me
    
        If .bOK = False Then
            GoTo exit_sub
        End If
        
        sPublicationName = .sPublication
            
        sSQLWellFilter = ""
        If .bAllWells = False Then
            If Not (.cWells Is Nothing) Then
                nWells = .cWells.Count
            Else
                nWells = 0
            End If
                
            sSQLWellFilter = ""
            For lWell = 1 To nWells
                 
                If nWells <= 3 Then
                    '"Seq IN ('75F83C52-39DB-428A-8D74-41F504F25B3F')"
                    If sSQLWellFilter <> "" Then
                        sSQLWellFilter = sSQLWellFilter & " OR (Seq = '" & .cWells(lWell) & "')"
                    Else
                        sSQLWellFilter = " (Seq = '" & .cWells(lWell) & "')"
                    End If
                Else
                    If sSQLWellFilter <> "" Then
                        sSQLWellFilter = sSQLWellFilter & ",'" & .cWells(lWell) & "'"
                    Else
                        sSQLWellFilter = " Seq IN  ('" & .cWells(lWell) & "'"
                    End If
                End If
            Next lWell
            
            If nWells <= 3 Then
                If sSQLWellFilter <> "" Then
                    sSQLWellFilter = "(" & sSQLWellFilter & ")"
                End If
            Else
                If sSQLWellFilter <> "" Then
                    sSQLWellFilter = sSQLWellFilter & ")"
                End If
            End If
            
        End If
    End With
    
    
    'iUsage = frmNewPub.iUsage
    'If iUsage = 1 Then
    '    fPriority = 90  'Rig Usage
    'Else
    '    fPriority = 20  'Office Usage
    'End If
    
    If sPublicationName = "" Then
        GoTo exit_sub
    End If
    
    ReleaseObject aMergePub
    On Error Resume Next
    Set aMergePub = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName)
    On Error GoTo 0
    If Not (aMergePub Is Nothing) Then
        MsgBox "The specified publication name '" & sPublicationName & "' has already been used.", vbExclamation
        GoTo exit_sub
    End If
    
    AddToStatus "--Publish Database [" & sDatabase & "]--"
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    With aMergePub
        .Name = sPublicationName
        .Description = "Merge publication of " & sDatabase & " database from Publisher " & aRep.Distributor.DistributionPublishers(1).Name '  MIKEM."
        .Enabled = True
        '.PublicationAttributes = SQLDMOPubAttrib_ImmediateSync Or SQLDMOPubAttrib_Default Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous
        .PublicationAttributes = .PublicationAttributes Or SQLDMOPubAttrib_AllowPull 'Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_InternetEnabled
        'aMergePub.PublicationAttributes
        .SnapshotSchedule.FrequencyType = SQLDMOFreq_OneTime
        .CentralizedConflicts = False
        '.RetentionPeriod = 60 'Days
        .RetentionPeriod = 0  'Snapshot never expires
'        .Priority = 90
        aRep.ReplicationDatabases(sDatabase).MergePublications.Add aMergePub
        
        sJobID = .SnapshotJobID
        Set objJob = objServer.JobServer.GetJobByID(sJobID, True)
        
        objJob.Enabled = False
    End With
    
    
    Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).MergeArticles
    Set objRepTables = aRep.ReplicationDatabases(sDatabase).ReplicationTables
    
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).BeginAlter
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).Enabled = False
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).DoAlter
    
    For Each objRepTable In objRepTables
        
        sOwner = objRepTable.Owner
        sTable = objRepTable.Name
    
        Set objMrgArticle = Nothing
    
    
        On Error Resume Next
        Err.Clear
        AddToStatus "--Publish Article " & "[" & sTable & "]" & "--"
        Set objMrgArticle = objMrgArticles(sTable)
        If Err <> 0 And Err <> &H80045510 Then
            ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
            AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
        Else
            If (objMrgArticle Is Nothing) Then
            
                'Publish Replication Table
                Set objMrgArticle = New SQLDMO.MergeArticle
                'Set objMergeFilter = Nothing
                
                With objMrgArticle
                    .Name = sTable
                    .ArticleType = SQLDMORep_TableBased
                    .SourceObjectName = sTable
                    .SourceObjectOwner = sOwner
                    .PreCreationMethod = SQLDMOPreArt_DropTable 'SQLDMOPreArt_None
                    
                    'Keep subscription data intact
                    '.PreCreationMethod = SQLDMOPreArt_None
                    
                    If sTable = "Well_Table" Then
                        .SubsetFilterClause = sSQLWellFilter
                    End If
                    
                    .ColumnTracking = True
                            
                    Err.Clear
                    objMrgArticles.Add objMrgArticle
                    If Err <> 0 Then 'And Err <> &H80045510 Then
                        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
                        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
                    End If
                
                
                End With
            End If
        End If
    
        'ListView1.ListItems(sTable).Icon = "imgTableShared"
        'ListView1.ListItems(sTable).SmallIcon = "imgTableShared"
        
        'Me.MousePointer = vbDefault
    Next
    
''''''''''''''''''''''''''''''''''''''''
    
   'Set up the filtering
   '=====================
                   
   'Dependencies of Well_Table
    
   If sSQLWellFilter <> "" Then
          
      'tblSideTrack
      AddMergeFilter objMrgArticles, "tblSideTrack", "Well_Table", "Seq", "WellID"
      'Well_Diary_Table
      AddMergeFilter objMrgArticles, "Well_Diary_Table", "Well_Table", "Seq", "WellID"
      'People
      AddMergeFilter objMrgArticles, "People", "Well_Table", "Seq", "WellID"
      
      'Dependencies of tblSidetrack
      '=============================
      
      'tblMLGasData
      AddMergeFilter objMrgArticles, "tblMLGasData", "tblSidetrack", "HoleID", "HoleID"
      'tblMLData
      AddMergeFilter objMrgArticles, "tblMLData", "tblSidetrack", "HoleID", "HoleID"
      'Wireline_Header_Table
      AddMergeFilter objMrgArticles, "Wireline_Header_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Targets_Table
      AddMergeFilter objMrgArticles, "Well_Targets_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Partner_Table
      AddMergeFilter objMrgArticles, "Well_Partner_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Formation_Tops_Table
      AddMergeFilter objMrgArticles, "Well_Formation_Tops_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Casing_Table
      AddMergeFilter objMrgArticles, "Well_Casing_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Abandonment_Plug_Table
      AddMergeFilter objMrgArticles, "Well_Abandonment_Plug_Table", "tblSidetrack", "HoleID", "HoleID"
      'Survey_Header_File
      AddMergeFilter objMrgArticles, "Survey_Header_File", "tblSidetrack", "HoleID", "HoleID"
      'Morning_Report_Table
      AddMergeFilter objMrgArticles, "Morning_Report_Table", "tblSidetrack", "HoleID", "HoleID"
      'Cuttings_Description_Header_Table
      AddMergeFilter objMrgArticles, "Cuttings_Description_Header_Table", "tblSidetrack", "HoleID", "HoleID"
      'Contractors_Table
      AddMergeFilter objMrgArticles, "Contractors_Table", "tblSidetrack", "HoleID", "HoleID"
                      
      'LWD_Header
      AddMergeFilter objMrgArticles, "LWD_Header", "tblSidetrack", "HoleID", "Hole_ID"
                      
      ''''''''''''''''''''''''''''''''''''''''
      
   End If
      
   aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).BeginAlter
   aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).Enabled = True
   aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).DoAlter
       

    'Starting the snapshot
    '======================

    If objServer.JobServer.Status <> SQLDMOSvc_Running Then
        
        nRetry = 0
        
        If objServer.JobServer.Status <> SQLDMOSvc_Starting Then
        '    If MsgBox("The SQLServerAgent is not currently running." & vbCrLf & vbCrLf & "Do you want to try and start it?", vbQuestion + vbYesNo) = vbYes Then
                objServer.JobServer.Start
        '        DoEvents
        '        GoTo exit_sub
        '    Else
        '        GoTo exit_sub
        '    End If
        'Else
        '    MsgBox "The SQLServerAgent is currently starting."
        '    GoTo exit_sub
        End If
    
        Do While (objServer.JobServer.Status <> SQLDMOSvc_Running) And (nRetry < 5)
            Timer1.Enabled = True
            Do While Timer1.Enabled = True
                DoEvents
            Loop
            nRetry = nRetry + 1
        Loop
    End If
        
    If objServer.JobServer.Status <> SQLDMOSvc_Running Then
        GoTo exit_sub
    End If
    
    Set objJob = objServer.JobServer.GetJobByID(sJobID)
    
    objJob.Refresh
    objJob.BeginAlter
    objJob.Enabled = True
    objJob.DoAlter
    
    objJob.Refresh
    objJob.BeginAlter
    
    'objJob.JobSchedules(1).Schedule.FrequencyType =SQLDMOFreq_OneTime
    objJob.JobSchedules(1).Refresh
    objJob.JobSchedules(1).BeginAlter
    'objJob.JobSchedules(1).Schedule.BeginAlter
    objJob.JobSchedules(1).Schedule.FrequencyType = SQLDMOFreq_Weekly
    objJob.JobSchedules(1).Schedule.FrequencyRecurrenceFactor = 1
    objJob.JobSchedules(1).Schedule.FrequencyInterval = SQLDMOWeek_Sunday
    objJob.JobSchedules(1).Schedule.FrequencySubDay = SQLDMOFreqSub_Once  'SQLDMOFreqSub_Hour
    objJob.JobSchedules(1).Schedule.ActiveStartTimeOfDay = 20000  '2 AM '0-Midnight
    'objJob.JobSchedules(1).Schedule.FrequencySubDayInterval = 1
    objJob.JobSchedules(1).Enabled = True
    objJob.JobSchedules(1).DoAlter
    objJob.DoAlter
    
    
    objJob.Refresh
'    Set objQryResult = objJob.EnumHistory
    'On Error Resume Next
    
    'SQLDMOJobExecution_Idle=4
    'SQLDMOJobExecution_Executing=1
    
    If objJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        objJob.Invoke
    End If
    
    ' aJob.Refresh
    ' Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
    '     aJob.Refresh
    '     DoEvents
    ' Loop
     
    
    ShowDatabaseTree
    
    
exit_sub:
    ReleaseObject frmNewPub
    ReleaseObject aMergePub
    ReleaseObject aRepDBase
    ReleaseObject aNode
    ReleaseObject objJob
    ReleaseObject objQryResult

    ReleaseObject objMrgArticle
    ReleaseObject objMrgArticles
    ReleaseObject objRepTables
    ReleaseObject objRepTable

    cmdIntegrity.Enabled = True
    Me.MousePointer = vbDefault
    
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdIntegrity"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdIntegrity"
    Resume exit_sub
Resume
End Sub


Private Sub cmdMerge_Click()
Dim aDistPublication As SQLDMO.DistributionPublication
Dim aMrgPullSubs As SQLDMO.MergePullSubscription
Dim aJobSvr As SQLDMO.JobServer
Dim aJob As SQLDMO.Job
Dim sJobID As String
Dim sPublicationName As String

Dim sSubscriber As String
Dim sPublisher As String
Dim iVar As Integer
Dim aNode As MSComctlLib.Node
Dim aQryResult As SQLDMO.QueryResults
Dim aMrgSub As SQLDMO.MergeSubscription
Dim aTmpSub As SQLDMO.MergeSubscription

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo Error_Handler

    sSubscriber = aNode.Text  '"RWEBDB_Sub"
    If (aNode.ForeColor <> lSubColr) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If

    'Set aDistPublication = Nothing
    
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    
        
        
    'Debug.Print aRep.Distributor.DistributionDatabases(1).AgentsStatus
    
    'aDistPublication.SnapshotAgent = "MIKEM-RWEBDB-RWEBDB-2"
    
    'sWorkDB = "RWEBDB_Sub"
    sPublisher = "RWEBDB_Pub"
    
    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).SnapshotAvailable = True Then
        
        If MsgBox("Merger of Database '" & sSubscriber & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
        
        'Print aRep.ReplicationDatabases(3).MergePublications(1).SnapshotAvailable
        'Print aRep.ReplicationDatabases(4).MergePullSubscriptions(1).Publication
        
        'sPublicationName = aRep.ReplicationDatabases(sWorkDB).MergePullSubscriptions(1).Publication
        
        Set aJobSvr = objServer.JobServer
        
        'For iVar = 1 To aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions.Count
        '    If aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar).Publication = sPublisher Then
        '        Set aMrgPullSubs = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar)
        '        Exit For
        '    End If
        'Next iVar
        
        
        'For iVar = 1 To aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions.Count
        '    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar).SubscriptionDB = sSubscriber Then
        '        Set aMrgSub = aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar)
        '        Exit For
        '    End If
        'Next iVar
        For Each aTmpSub In aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions
            If aTmpSub.SubscriptionDB = sSubscriber Then
                Set aMrgSub = aTmpSub
                Exit For
            End If
        Next
        
        
        'If Not (aMrgPullSubs Is Nothing) Then
        '    sJobID = aMrgPullSubs.MergeJobID
        '
        '    Set aJob = aJobSvr.GetJobByID(sJobID)
        '    Set aQryResult = aJob.EnumHistory
        '    On Error Resume Next
        '    'If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        '        aJob.Invoke
        '    'End If
        'End If
        If Not (aMrgSub Is Nothing) Then
            sJobID = aMrgSub.MergeJobID
            
            Set aJob = aJobSvr.GetJobByID(sJobID)
            Set aQryResult = aJob.EnumHistory
            On Error Resume Next
            'If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
                aJob.Invoke
            'End If
            Set aQryResult = aJob.EnumHistory
        End If
        
        
    Else
        MsgBox "No snapshot available to merge."
    End If
    
exit_sub:
    If Not (aJob Is Nothing) Then
        Set aJob = Nothing
    End If
    If Not (aMrgPullSubs Is Nothing) Then
        Set aMrgPullSubs = Nothing
    End If
    If Not (aJobSvr Is Nothing) Then
        Set aJobSvr = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Exit Sub

Error_Handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdMerge_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdMerge_Click"
    Resume exit_sub
End Sub


Private Sub cmdMergePull_Click()
'Dim aDistPublication As SQLDMO.DistributionPublication
Dim aMrgPullSubs As SQLDMO.MergePullSubscription
'Dim aMrgPullSubs2 As SQLDMO.MergePullSubscription2
Dim aJobSvr As SQLDMO.JobServer
'Dim aJobSvr2 As SQLDMO.JobServer2
Dim aJob As SQLDMO.Job
Dim sJobID As String
'Dim sPublicationName As String

Dim sSubscriber As String
Dim sPublisher As String
Dim sPublication As String
Dim sPublicationDB As String
Dim iVar As Integer
Dim aNode As MSComctlLib.Node
Dim aQryResult As SQLDMO.QueryResults
'xDim aMrgSub As SQLDMO.MergeSubscription
'xDim aTmpSub As SQLDMO.MergeSubscription
'Dim objPubServer As SQLDMO.SQLServer
'Dim objRepSecurity As SQLDMO.ReplicationSecurity
Dim sSubscriberDB As String

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        ReleaseObject aNode
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo Error_Handler

    sSubscriberDB = aNode.Text   '"RWEBDB_Sub"
    If (aNode.ForeColor <> lSubPullColr) Then
        ReleaseObject aNode
        Exit Sub
    End If

On Error GoTo 0
    
    If aRep.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions.Count > 0 Then
        
        ProgressBar1.Max = 100
        ProgressBar1.Min = 0
        ProgressBar1.Value = 0
        ProgressBar1.Top = sbrReplicate.Top + (Screen.TwipsPerPixelY * 2)
        ProgressBar1.Height = sbrReplicate.Height - (Screen.TwipsPerPixelY * 2)
        ProgressBar1.Left = sbrReplicate.Left
        
        ProgressBar1.Visible = True
        ProgressBar1.ZOrder 0   'Put at front
        
'x        Set SQLMerge1 = New SQLMerge
        Set aMrgPullSubs = aRep.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions(1)
        
'x        SQLMerge1.Distributor = aMrgPullSubs.Distributor
        If aMrgPullSubs.DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal Then
'x            SQLMerge1.DistributorSecurityMode = DB_AUTHENTICATION
'x            SQLMerge1.DistributorLogin = "RWEB_Login" '"guest" 'aMrgPullSubs.DistributorSecurity.StandardLogin
'x            SQLMerge1.DistributorPassword = "power" 'aMrgPullSubs.DistributorSecurity.StandardPassword
        Else
'x            SQLMerge1.DistributorSecurityMode = NT_AUTHENTICATION
        End If
        
'x        SQLMerge1.Publisher = aMrgPullSubs.Publisher '"STENSRV2" '"MIKEM"
'x        SQLMerge1.PublisherDatabase = aMrgPullSubs.PublicationDB '"RWEB_Demo_Pub" '"rwebDB_pub"
'x        SQLMerge1.Publication = aMrgPullSubs.Publication '"RWEB_Demo_Pub" '"rwebdb_pub"
        If aMrgPullSubs.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal Then
'x            SQLMerge1.PublisherSecurityMode = DB_AUTHENTICATION
'x            SQLMerge1.PublisherLogin = "RWEB_Login" 'aMrgPullSubs.PublisherSecurity.StandardLogin '"sa"
'x            SQLMerge1.PublisherPassword = "power" 'aMrgPullSubs.PublisherSecurity.StandardPassword '"" 'sa"
        Else
'x            SQLMerge1.PublisherSecurityMode = NT_AUTHENTICATION
        End If
        
'x        SQLMerge1.Subscriber = objServer.TrueName '"TOSHIBA4100" '"MIKEM"
'x        SQLMerge1.SubscriberDatasourceType = SQL_SERVER
'x        SQLMerge1.SubscriberDatabase = sSubscriberDB '"RWEB_Demo_Sub" '"rwebdb_sub"
        If aMrgPullSubs.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal Then
'x            SQLMerge1.SubscriberSecurityMode = DB_AUTHENTICATION
'x            SQLMerge1.SubscriberLogin = "RWEB_Login" 'objServer.TrueLogin 'aMrgPullSubs.SubscriberLogin 'objServer.TrueLogin '"sa"
'x            SQLMerge1.SubscriberPassword = "power" 'objServer.Password 'aMrgPullSubs.SubscriberPassword 'objServer.Password '"" 'sa"
        Else
'x            SQLMerge1.SubscriberSecurityMode = NT_AUTHENTICATION
        End If
        
'x        SQLMerge1.SubscriptionType = PULL
        'SQLMerge1.SubscriptionType = ANONYMOUS
        
        ClearStatus

On Error GoTo Finish_Merge
'x        SQLMerge1.Initialize
'x        SQLMerge1.Run
'x        SQLMerge1.Terminate
    
    End If

Finish_Merge:
    ProgressBar1.Value = 100


GoTo exit_sub

    'Set aDistPublication = Nothing
    
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    
        
        
    'Debug.Print aRep.Distributor.DistributionDatabases(1).AgentsStatus
    
    'aDistPublication.SnapshotAgent = "MIKEM-RWEBDB-RWEBDB-2"
    
    'sWorkDB = "RWEBDB_Sub"
    
    'SQLMerge1.Distributor
    
    aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions.Refresh
    Set aMrgPullSubs = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(1)
    
    sPublisher = aMrgPullSubs.Publisher
    sPublication = aMrgPullSubs.Publication
    sPublicationDB = aMrgPullSubs.PublicationDB
    
    objServer.JobServer.Refresh
    objServer.JobServer.Jobs.Refresh
    
    'Set objPubServer = New SQLDMO.SQLServer
    '
    'Set objRepSecurity = aMrgPullSubs.PublisherSecurity 'New SQLDMO.ReplicationSecurity
    
    'objPubServer.Connect aMrgPullSubs.Publisher ', objRepSecurity.StandardLogin, objRepSecurity.StandardPassword
    
    'If objPubServer.Replication.ReplicationDatabases(sPublication).MergePublications(sPublicationDB).SnapshotAvailable = True Then
        
        If MsgBox("Pull Merger of Database '" & sSubscriber & "'.", vbQuestion + vbYesNo) = vbNo Then
            ReleaseObject aMrgPullSubs
            ReleaseObject aNode
            Exit Sub
        End If
        
        'Print aRep.ReplicationDatabases(3).MergePublications(1).SnapshotAvailable
        'Print aRep.ReplicationDatabases(4).MergePullSubscriptions(1).Publication
        
        'sPublicationName = aRep.ReplicationDatabases(sWorkDB).MergePullSubscriptions(1).Publication
        
        Set aJobSvr = objServer.JobServer
        aJobSvr.Refresh
        'Set aJobSvr = aSQLSvr.JobServer2
        
        
     '   For iVar = 1 To aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions.Count
     '       If aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar).Publication = sPublisher Then
     '           Set aMrgPullSubs = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar)
     '           'Set aMrgPullSubs2 = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar)
     '           Exit For
     '       End If
     '   Next iVar
        
        
        ''For iVar = 1 To aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions.Count
        ''    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar).SubscriptionDB = sSubscriber Then
        ''        Set aMrgSub = aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar)
        ''        Exit For
        ''    End If
        ''Next iVar
        'For Each aTmpSub In aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions
        '    If aTmpSub.SubscriptionDB = sSubscriber Then
        '        Set aMrgSub = aTmpSub
        '        Exit For
        '    End If
        'Next
        
        
        If Not (aMrgPullSubs Is Nothing) Then
            sJobID = aMrgPullSubs.MergeJobID
        
            Set aJob = aJobSvr.GetJobByID(sJobID)
            aJob.Refresh
            
            Set aQryResult = aJob.EnumHistory
            'On Error Resume Next
            
            'SQLDMOJobExecution_Idle=4
            'SQLDMOJobExecution_Executing=1
            Me.MousePointer = vbHourglass
            
            If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
                aJob.Invoke
            End If
        
            aJob.Refresh
            Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
                aJob.Refresh
                DoEvents
            Loop
            
        End If
        'If Not (aMrgSub Is Nothing) Then
        '    sJobID = aMrgSub.MergeJobID
        '
        '    Set aJob = aJobSvr.GetJobByID(sJobID)
        '    Set aQryResult = aJob.EnumHistory
        '    On Error Resume Next
        '    'If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        '        aJob.Invoke
        '    'End If
        '    Set aQryResult = aJob.EnumHistory
        'End If
        
        
    'Else
    '    MsgBox "No snapshot available to merge."
    'End If
    
    'objPubServer.DisConnect
    'objPubServer.Close


exit_sub:
    'If Not (objRepSecurity Is Nothing) Then
    '    Set objRepSecurity = Nothing
    'End If
    'If Not (objPubServer Is Nothing) Then
    '    Set objPubServer = Nothing
    'End If
'x    ReleaseObject SQLMerge1
    ReleaseObject aQryResult
    ReleaseObject aJob
    ReleaseObject aMrgPullSubs
    ReleaseObject aJobSvr
    ReleaseObject aNode
    
    ProgressBar1.Visible = False
    
    Me.MousePointer = vbDefault
    
    Exit Sub

Error_Handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdMergePull_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdMergePull_Click"
    Resume exit_sub
    
End Sub


Private Sub cmdPrimaryKeys_Click()
Dim sDatabase As String
'Dim aMergePub As SQLDMO.MergePublication
Dim iVar
Dim aNode As MSComctlLib.Node
'Dim aRepDBase As SQLDMO.ReplicationDatabase
'Dim objJob As SQLDMO.Job
'Dim sPublicationName As String

'Dim objMrgArticle As SQLDMO.MergeArticle
'Dim objMrgArticles As SQLDMO.MergeArticles
'Dim aRepTable As ReplicationTable
'Dim objRepTables As SQLDMO.ReplicationTables
'Dim objRepTable As SQLDMO.ReplicationTable
Dim sTable As String
Dim sOwner As String
'Dim objMergeFilter As SQLDMO.MergeSubsetFilter

'Dim sJobID As String
Dim objQryResult As SQLDMO.QueryResults
'Dim nRetry As Integer
'Dim frmNewPub As frmPublication
'Dim iUsage As Integer
'Dim fPriority As Single
'Dim sSQLWellFilter As String
'Dim lWell As Long, nWells As Long
Dim oDatabase As SQLDMO.Database

    Me.MousePointer = vbHourglass
    cmdPrimaryKeys.Enabled = False

ClearStatus

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        GoTo exit_sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    On Error GoTo exit_sub
    If aNode.Parent.key <> "DatabaseRoot" Then
        GoTo exit_sub
    End If
    On Error GoTo err_handler
    
    sDatabase = aNode.Text
Dim oTable As SQLDMO.Table
Dim oKey As SQLDMO.key
Dim oPrimaryTable As SQLDMO.Table
Dim oPrimaryKey As SQLDMO.key
Dim sSql As String
Dim sThisTablePKField As String
Dim bHasPrimaryKey As Boolean
Dim bHasCompositePrimaryKey As Boolean
Dim bIsPrimaryKeyGUID As Boolean

Dim sKeyDetails As String

   Set oDatabase = objServer.Databases(sDatabase)
       
   For Each oTable In oDatabase.Tables
      If Not oTable.SystemObject Then
         
         AddToStatus "--Checking [" & oTable.Name & "]--"
         
         sThisTablePKField = ""
         bHasPrimaryKey = False
         bHasCompositePrimaryKey = False
         bIsPrimaryKeyGUID = False
         sKeyDetails = ""
         For Each oKey In oTable.Keys
            If oKey.Type = SQLDMOKey_Primary Then
               bHasPrimaryKey = True
           
               'Check if composite
               If oKey.KeyColumns.Count > 1 Then
                  bHasCompositePrimaryKey = True
                  For iVar = 1 To oKey.KeyColumns.Count
                     If sKeyDetails <> "" Then
                        sKeyDetails = sKeyDetails & ","
                     End If
                     sKeyDetails = sKeyDetails & oKey.KeyColumns(iVar)
                  Next
               End If
               
               'Check if GUID
               If Not bHasCompositePrimaryKey Then
                  sThisTablePKField = oKey.KeyColumns(1)
                  If oTable.Columns(sThisTablePKField).DataType = "uniqueidentifier" Then
                     bIsPrimaryKeyGUID = True
                  End If
               End If
               
               'sThisTablePKField = oKey.KeyColumns(1)
               Exit For
            End If
         Next
         
         If Not bHasPrimaryKey Then
            'Flag no Primary Key
            AddToStatus "   -== No Primary Key ==- "
         Else
            If bHasCompositePrimaryKey Then
               'Flag composite Primary Key
               AddToStatus "   -== Composite Primary Key ==- (" & sKeyDetails & ")"
            Else
               If Not bIsPrimaryKeyGUID Then
                  'Flag not Primary Key not GUID
                  AddToStatus "   -== Primary Key not GUID ==- (" & sThisTablePKField & ")"
               End If
            End If
         End If
         
         
'         If sThisTablePKField = "" Then
'            sThisTablePKField = oTable.Columns(1).Name
'         End If
'
'         For Each oKey In oTable.Keys
'            If oKey.Type = SQLDMOKey_Foreign Then
'               'AddToStatus "   [" & oKey.Name & "]"
'               Set oPrimaryTable = oDataBase.Tables(oKey.ReferencedTable)
'               If oPrimaryTable.Name <> oTable.Name Then 'Check this out against NorthWind/pubs
'                  Set oPrimaryKey = oPrimaryTable.Keys(oKey.ReferencedKey)
'                  sSQL = "SELECT [" & oTable.Name & "]." & sThisTablePKField & ",[" & oTable.Name & "]." & oKey.KeyColumns(1)
'                  sSQL = sSQL & " FROM [" & oTable.Name & "] LEFT JOIN [" & oPrimaryTable.Name & "]"
'                  sSQL = sSQL & " ON [" & oTable.Name & "]." & oKey.KeyColumns(1) & "=[" & oPrimaryTable.Name & "]." & oPrimaryKey.KeyColumns(1)
'                  sSQL = sSQL & " WHERE [" & oPrimaryTable.Name & "]." & oPrimaryKey.KeyColumns(1) & " IS NULL"
'                  sSQL = sSQL & " AND [" & oTable.Name & "]." & oKey.KeyColumns(1) & " IS NOT NULL"
'                  Set objQryResult = oDataBase.ExecuteWithResults(sSQL)
'                  If objQryResult.Rows > 0 Then
'                     'MsgBox "Stop"
'                     For iVar = 1 To objQryResult.Rows
'                        'AddToStatus "   -== Orphan ==- " & oTable.Name & "." & sThisTablePKField & " = '" & objQryResult.GetColumnString(iVar, 1) & "'"     'sSQL
'                        AddToStatus "   -== Orphan ==- " & oTable.Name & "." & oKey.KeyColumns(1) & " = '" & objQryResult.GetColumnString(iVar, 2) & "'"     'sSQL
'                     Next
'                  End If
'               End If   'If oPrimaryTable.Name <> oTable.Name Then
'            End If
'         Next
         
      End If   'If Not oTable.SystemObject Then
  
   Next

exit_sub:
    'ReleaseObject frmNewPub
    'ReleaseObject aMergePub
    'ReleaseObject aRepDBase
    ReleaseObject aNode
    'ReleaseObject objJob
    ReleaseObject objQryResult

    'ReleaseObject objMrgArticle
    'ReleaseObject objMrgArticles
    'ReleaseObject objRepTables
    'ReleaseObject objRepTable

    cmdPrimaryKeys.Enabled = True
    Me.MousePointer = vbDefault
    
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdPrimaryKeys"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdPrimaryKeys"
    Resume exit_sub
Resume
End Sub

Private Sub cmdPublish_Click()
Dim sTable As String
Dim sOwner As String
Dim aMrgArticle As MergeArticle
Dim aRepTable As ReplicationTable
Dim sPublication As String
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
Dim objMergeFilter As SQLDMO.MergeSubsetFilter

    'sTable = List1.Text
    
    If aRep.Distributor.DistributorInstalled <> True Then
        MsgBox "Distributer is not installed"
        Exit Sub
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    If aNode.Text <> "Tables" Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    
    If (aNode.Parent.ForeColor <> lPubColr) Then
        MsgBox "Database '" & aNode.Parent.Text & "' has not been published"
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    'sDatabase = aNode.Text
    
    sDatabase = aNode.Parent.Text  'TreeView1.SelectedItem.Text
    sPublication = sDatabase & "_Pub"
    
    sTable = ListView1.SelectedItem.key
    sOwner = objServer.Databases(sDatabase).Tables(sTable).Owner
    
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) And (aNode.ForeColor <> lJobColr) Then
    '    If aNode.Parent = "Databases" Then
    '        If MsgBox("Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
    '            If Not (aNode Is Nothing) Then
    '                Set aNode = Nothing
    '            End If
    '            Exit Sub
    '        End If
    '    Else
    '        If Not (aNode Is Nothing) Then
    '            Set aNode = Nothing
    '        End If
    '        Exit Sub
    '    End If
    'Else
    '    If Not (aNode Is Nothing) Then
    '        Set aNode = Nothing
    '    End If
    '    Exit Sub
    'End If
    
    If objServer.Databases(sDatabase).Tables(sTable).SystemObject = True Then
        MsgBox "The selected table is a System Object and cannont be selected for replication", vbInformation
        Exit Sub
    End If
    If MsgBox("Publish table '" & sTable & "'.", vbQuestion + vbYesNo) = vbNo Then
        Exit Sub
    End If

    'Set aRepTable = aRep.ReplicationDatabases(3).ReplicationTables(sTable)
    'sOwner = aRep.ReplicationDatabases(3).ReplicationTables(List1.ListIndex + 1).Owner
    'sPublication = aNode.Parent.Text 'TreeView1.SelectedItem.Text
    'sOwner = aRep.ReplicationDatabases(sPublication).ReplicationTables(List1.ListIndex + 1).Owner
    'sOwner = aRep.ReplicationDatabases(3).ReplicationTables(sTable).c
    
    Set aMrgArticle = Nothing
    
    Me.MousePointer = vbHourglass
    
    On Error Resume Next
    Err.Clear
    AddToStatus "--Publish Article--"
    Set aMrgArticle = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).MergeArticles(sTable)
    If Err <> 0 And Err <> &H80045510 Then
        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
    Else
        
        aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).BeginAlter
        aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).Enabled = False
        aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).DoAlter
        
        If (aMrgArticle Is Nothing) Then
        
            'Publish Replication Table
            Set aMrgArticle = New MergeArticle
            
            With aMrgArticle
            
                .Name = sTable
                .ArticleType = SQLDMORep_TableBased
                .SourceObjectName = sTable
                .SourceObjectOwner = sOwner
                .PreCreationMethod = SQLDMOPreArt_DropTable 'SQLDMOPreArt_None
                
                .ColumnTracking = True
                
                If sTable = "Well_Table" Then
                    .SubsetFilterClause = "Seq IN ('75F83C52-39DB-428A-8D74-41F504F25B3F')"
                End If
                
                
                Err.Clear
                aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).MergeArticles.Add aMrgArticle
                If Err <> 0 Then 'And Err <> &H80045510 Then
                    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
                    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
                End If
            
                Select Case sTable
                    
                    'Well_Table dependencies
                    Case "tblSideTrack"
                    Case "Well_Diary_Table"
                    Case "People"
                    'tblSidetrack dependencies
                    Case "tblMLGasData"
                    Case "tblMLData"
                    Case "Wireline_Header_Table"
                    Case "Well_Targets_Table"
                    Case "Well_Partner_Table"
                    Case "Well_Formation_Tops_Table"
                    Case "Well_Casing_Table"
                    Case "Well_Abandonment_Plug_Table"
                    Case "Survey_Header_File"
                    Case "Morning_Report_Table"
                    Case "Cuttings_Description_Header_Table"
                    Case "Contractors_Table"
                End Select
                
            End With
        Else
            
            If aMrgArticle.Name = "Well_Table" Then
                
                aMrgArticle.BeginAlter
                aMrgArticle.SubsetFilterClause = " Well_Table.Seq IN ('75F83C52-39DB-428A-8D74-41F504F25B3F')"
                'aMrgArticle.SubsetFilterClause = " Well_Table.Seq IN ('1017B5D8-6355-48E5-9339-58CC8E405564')"
                aMrgArticle.DoAlter
                
            
           
                'aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).BeginAlter
                'aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).Enabled = False
                'aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).DoAlter
            End If
        
        End If
        
        aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).BeginAlter
        aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).Enabled = True
        aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).DoAlter
    
    End If
    
    'Set aRep = Nothing
    'Set aRep = aSQLSvr.Replication
    
    'Refresh list
    '=============
    'List2.Clear
    'For Each aMrgArticle In aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).MergeArticles
    '    List2.AddItem aMrgArticle.Name
    'Next
    ListView1.SelectedItem.Icon = "imgTableShared"
    ListView1.SelectedItem.SmallIcon = "imgTableShared"
    
    Me.MousePointer = vbDefault


'Dim iVar As Integer
'Dim sTable As String
'Dim sOwner As String
'Dim Qry As QueryResults

'    Exit Sub
'
'    'set dmo = new SQLDMO.
'    Set dmoApp = New SQLDMO.Application
'    Debug.Print "Server Count " & dmoApp.SQLServers.Count
'    'set dmoSvrs=dmoApp.SQLServers(0).c
'    'For Each dmoSvr In dmoApp.SQLServers
'
'    'Next
'    Set aSvr = dmoApp.ServerGroups(1).RegisteredServers(2)
'    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
'
'    Set asvr2 = New SQLServer'
'
'    asvr2.Connect "MIKEM", "sa", "sa"
'    Set aRep = asvr2.Replication'
'
''    Set aMrg = New MergeArticle
'
''    Print aMrg.Description
''    Set aMrg = Nothing
''    Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles("Core Chips Table")
'
'    Set Qry = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSnapshotAgentView
'
'    'Publish Replication Tables
'    For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
'
'        sTable = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Name
'        sOwner = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Owner 'dbo
'
'        Set aMrg = Nothing
'        On Error Resume Next
'        Err.Clear
'        Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles(sTable)
'        If Err <> 0 And Err <> &H80045510 Then
'            MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
'        Else
'            If (aMrg Is Nothing) Then
'                Set aMrg = New SQLDMO.MergeArticle
'                aMrg.Name = sTable
'                aMrg.ArticleType = SQLDMORep_TableBased
'                aMrg.SourceObjectName = sTable
'                aMrg.SourceObjectOwner = sOwner
'
'                aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg
'            End If
'        End If
'    Next iVar
'
''    aMrg.Name = "Core Chips Table"
''    aMrg.SourceObjectName = "Core Chips Table"
''    'aMrg.SnapshotObjectName = "Core Chips Table"
''    aMrg.ArticleType = SQLDMORep_TableBased
''    aMrg.SourceObjectOwner = "dbo"
''    aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg'
'
exit_sub:
    Exit Sub

err_handler:
    MsgBox Err.Description
    Resume exit_sub
    
End Sub


Private Sub cmdPublishDatabase_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
'Dim aDistPub As SQLDMO.DistributionPublication
'Dim aGoodPub As SQLDMO.DistributionPublication
'Dim aDistArt As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim objJob As SQLDMO.Job

    If aRep.Distributor.DistributorInstalled <> True Then
        MsgBox "Distributer is not installed"
        Exit Sub
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    sDatabase = aNode.Text
    
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) And (aNode.ForeColor <> lJobColr) Then
        If aNode.Parent = "Databases" Then
            If MsgBox("Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
                If Not (aNode Is Nothing) Then
                    Set aNode = Nothing
                End If
                Exit Sub
            End If
        Else
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    
    'Set aGoodPub = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    
'x    Set aDistPub = Nothing
'x    Set aDistPub = New SQLDMO.DistributionPublication
'x
'x    With aDistPub
'x        .Name = sDatabase
'x        .PublicationDB = sDatabase
'x        .PublicationType = SQLDMOPublication_Merge
'x        .Description = "Sample Publication Definition"
'x        '.PublicationAttributes = SQLDMOPubAttrib_AllowPull + SQLDMOPubAttrib_AllowAnonymous 'SQLDMOPubAttrib_AllowPush
'x        .PublicationAttributes = SQLDMOPubAttrib_IndependentAgent Or SQLDMOPubAttrib_ImmediateSync Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowPush
'x        '.PublicationAttributes = .PublicationAttributes Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_ImmediateSync
'x
'x        '.PublicationAttributes = SQLDMOPubAttrib_AllowPull
'x        '.VendorName = ""
'x
'x'        aRep.Distributor.DistributionPublishers("MIKEM").DistributionPublications.Add aDistPub
'x    End With
    
'x    Set aDistArt = New SQLDMO.DistributionArticle
'x    With aDistArt
'x        .SourceObjectName = "Contactors_Table"
'x        .SourceObjectOwner = "dbo"
'x        .Name = "Contactors_Table"
'x
'x        'aMrgArt.ArticleType = SQLDMORep_TableBased
'x'        aDistPub.DistributionArticles.Add aDistArt
'x    End With
    
    AddToStatus "--Publish Database [" & sDatabase & "]--"
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    With aMergePub
        .Name = sDatabase & "_Pub"
        .Description = "Merge publication of " & sDatabase & " database from Publisher " & aRep.Distributor.DistributionPublishers(1).Name '  MIKEM."
        .Enabled = True
        '.PublicationAttributes = SQLDMOPubAttrib_ImmediateSync Or SQLDMOPubAttrib_Default Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous
        .PublicationAttributes = .PublicationAttributes Or SQLDMOPubAttrib_AllowPull 'Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_InternetEnabled
        'aMergePub.PublicationAttributes
        .SnapshotSchedule.FrequencyType = SQLDMOFreq_OneTime
        .CentralizedConflicts = False
        '.RetentionPeriod = 60 'Days
        .RetentionPeriod = 0  'Snapshot never expires
'        .Priority = 90
        aRep.ReplicationDatabases(sDatabase).MergePublications.Add aMergePub
        
        Set objJob = objServer.JobServer.GetJobByID(.SnapshotJobID, True)
        objJob.Enabled = False
    End With
    
    
    'aMergePub.SnapshotMethod =
'y    Set aMrgArt = New MergeArticle
'y    With aMrgArt
'y        .ArticleType = SQLDMORep_TableBased
'y        .Name = "Contractors_Table"
'y        .SourceObjectName = "Contractors_Table"
'y        .SourceObjectOwner = "dbo"
'y        .PreCreationMethod = SQLDMOPreArt_None
'y
'y        aMergePub.MergeArticles.Add aMrgArt
'y    End With
    
    ShowDatabaseTree
    
    'aMergePub.
    
    'aRep.Distributor.DistributionPublishers(1).DistributionPublications.Add aDistPub
   '
    'Set aArticle = New SQLDMO.DistributionArticle
    'aArticle.Name = "Contractors Table"
    'aArticle.SourceObjectName = "Contractors Table"
    'aArticle.SourceObjectOwner = "dbo"
    'aDistPub.DistributionArticles.Add aArticle
    
exit_sub:
    If Not (aMrgArt Is Nothing) Then
        Set aMrgArt = Nothing
    End If
    If Not (aMergePub Is Nothing) Then
        Set aMergePub = Nothing
    End If
'x    If Not (aDistPub Is Nothing) Then
'x        Set aDistPub = Nothing
'x    End If
    If Not (aRepDBase Is Nothing) Then
        Set aRepDBase = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdPublishDatabase"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdPublishDatabase"
    Resume exit_sub
End Sub


Private Sub cmdRemoveArticle_Click()
Dim sTable As String
Dim sOwner As String
Dim aMrgArticle As MergeArticle
Dim aRepTable As ReplicationTable
Dim sPublication As String
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
Dim objMergeFilter As SQLDMO.MergeSubsetFilter

    'sTable = List1.Text
    
    If aRep.Distributor.DistributorInstalled <> True Then
        MsgBox "Distributer is not installed"
        Exit Sub
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    If aNode.Text <> "Tables" Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    
    If (aNode.Parent.ForeColor <> lPubColr) Then
        MsgBox "Database '" & aNode.Parent.Text & "' has not been published"
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    'sDatabase = aNode.Text
    
    sDatabase = aNode.Parent.Text  'TreeView1.SelectedItem.Text
    sPublication = sDatabase & "_Pub"
    
    sTable = ListView1.SelectedItem.key
    sOwner = objServer.Databases(sDatabase).Tables(sTable).Owner
    
    If objServer.Databases(sDatabase).Tables(sTable).SystemObject = True Then
        MsgBox "The selected table is a System Object and cannont be selected for replication", vbInformation
        Exit Sub
    End If
    If MsgBox("Remove Published table '" & sTable & "'.", vbQuestion + vbYesNo) = vbNo Then
        Exit Sub
    End If

    'Set aRepTable = aRep.ReplicationDatabases(3).ReplicationTables(sTable)
    'sOwner = aRep.ReplicationDatabases(3).ReplicationTables(List1.ListIndex + 1).Owner
    'sPublication = aNode.Parent.Text 'TreeView1.SelectedItem.Text
    'sOwner = aRep.ReplicationDatabases(sPublication).ReplicationTables(List1.ListIndex + 1).Owner
    'sOwner = aRep.ReplicationDatabases(3).ReplicationTables(sTable).c
    
    Set aMrgArticle = Nothing
    
    Me.MousePointer = vbHourglass
    
    On Error Resume Next
    Err.Clear
    AddToStatus "--Remove Published Article--"
    Set aMrgArticle = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).MergeArticles(sTable)
    If Err <> 0 And Err <> &H80045510 Then
        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
    Else
        If (Not aMrgArticle Is Nothing) Then
            aMrgArticle.Remove
        End If
    End If
    
    'Set aRep = Nothing
    'Set aRep = aSQLSvr.Replication
    
    'Refresh list
    '=============
    'List2.Clear
    'For Each aMrgArticle In aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).MergeArticles
    '    List2.AddItem aMrgArticle.Name
    'Next
    ListView1.SelectedItem.Icon = "imgTable"
    ListView1.SelectedItem.SmallIcon = "imgTable"
    
    Me.MousePointer = vbDefault


'Dim iVar As Integer
'Dim sTable As String
'Dim sOwner As String
'Dim Qry As QueryResults

'    Exit Sub
'
'    'set dmo = new SQLDMO.
'    Set dmoApp = New SQLDMO.Application
'    Debug.Print "Server Count " & dmoApp.SQLServers.Count
'    'set dmoSvrs=dmoApp.SQLServers(0).c
'    'For Each dmoSvr In dmoApp.SQLServers
'
'    'Next
'    Set aSvr = dmoApp.ServerGroups(1).RegisteredServers(2)
'    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
'
'    Set asvr2 = New SQLServer'
'
'    asvr2.Connect "MIKEM", "sa", "sa"
'    Set aRep = asvr2.Replication'
'
''    Set aMrg = New MergeArticle
'
''    Print aMrg.Description
''    Set aMrg = Nothing
''    Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles("Core Chips Table")
'
'    Set Qry = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSnapshotAgentView
'
'    'Publish Replication Tables
'    For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
'
'        sTable = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Name
'        sOwner = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Owner 'dbo
'
'        Set aMrg = Nothing
'        On Error Resume Next
'        Err.Clear
'        Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles(sTable)
'        If Err <> 0 And Err <> &H80045510 Then
'            MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
'        Else
'            If (aMrg Is Nothing) Then
'                Set aMrg = New SQLDMO.MergeArticle
'                aMrg.Name = sTable
'                aMrg.ArticleType = SQLDMORep_TableBased
'                aMrg.SourceObjectName = sTable
'                aMrg.SourceObjectOwner = sOwner
'
'                aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg
'            End If
'        End If
'    Next iVar
'
''    aMrg.Name = "Core Chips Table"
''    aMrg.SourceObjectName = "Core Chips Table"
''    'aMrg.SnapshotObjectName = "Core Chips Table"
''    aMrg.ArticleType = SQLDMORep_TableBased
''    aMrg.SourceObjectOwner = "dbo"
''    aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg'
'
exit_sub:
    Exit Sub

err_handler:
    MsgBox Err.Description
    Resume exit_sub
    
End Sub


Private Sub cmdRemoveColumn_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim sPublication As String
Dim sPublisher As String
Dim iOfs As Long
Dim oRepTable As SQLDMO.ReplicationTable2

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sPublication = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.Image <> "imgPublication") Then
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    
    iOfs = InStr(1, sPublication, ":")
    If iOfs <> 0 Then
        sDatabase = Mid$(sPublication, iOfs + 1)
        sPublication = Left$(sPublication, iOfs - 1)
    End If
    
    Set aRepDBase = aRep.ReplicationDatabases(sDatabase)
    Set oRepTable = Nothing
    For iVar = 1 To aRepDBase.ReplicationTables.Count
        If aRepDBase.ReplicationTables(iVar).Name = "Well_Table" Then
            Set oRepTable = aRepDBase.ReplicationTables(iVar)
            Exit For
        End If
    Next
    If Not (oRepTable Is Nothing) Then
        oRepTable.ReplicationDropColumn "New Stuff"
    Else
        MsgBox "Didn't find 'Well_Table'"
    End If
    
    ShowDatabaseTree
    
    ReleaseObject aNode
    ReleaseObject oRepTable
    ReleaseObject aRepDBase
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub cmdRemovePublication_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim sPublication As String
Dim sPublisher As String
Dim iOfs As Long

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sPublication = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.Image = "imgPublication") Then
        If MsgBox("Remove Publication '" & sPublication & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    iOfs = InStr(1, sPublication, ":")
    If iOfs <> 0 Then
        sDatabase = Mid$(sPublication, iOfs + 1)
        sPublication = Left$(sPublication, iOfs - 1)
    End If
    
    aRep.ReplicationDatabases(sDatabase).MergePublications.Remove (sPublication)
    If aRep.ReplicationDatabases(sDatabase).MergePublications.Count = 0 Then
        aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = False
    End If
    'aRep.ReplicationDatabases(sDatabase).AllowMergePublication = False
    'aRep.Distributor.DistributionPublishers("MIKEM").DistributionPublications.Remove (sDatabase)
    
    ShowDatabaseTree
    
    ReleaseObject aNode
    Screen.MousePointer = vbDefault
Exit Sub

    Set aGoodPub = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    'Set aDistPub.r = Nothing
    Set aDistPub = New SQLDMO.DistributionPublication
    
    aDistPub.Name = sDatabase
    aDistPub.PublicationDB = sDatabase
    aDistPub.PublicationType = SQLDMOPublication_Merge
    
    'aDistPub.PublicationAttributes
    'aDistPub.VendorName
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    aMergePub.Name = sDatabase
    aMergePub.Description = "Merge publication of RWEBDB_Pub database from Publisher MIKEM."
    aMergePub.Enabled = True
    'aMergePub.PublicationAttributes
    
    'aMergePub.SnapshotMethod =
    Set aMrgArt = New MergeArticle
    aMrgArt.ArticleType = SQLDMORep_TableBased
    aMrgArt.Name = "Contractors Table"
    aMrgArt.SourceObjectName = "Contractors Table"
    aMrgArt.SourceObjectOwner = "dbo"
    aMergePub.MergeArticles.Add aMrgArt
    
    'aMergePub.
    
    'aRep.Distributor.DistributionPublishers(1).DistributionPublications.Add aDistPub
   '
    'Set aArticle = New SQLDMO.DistributionArticle
    'aArticle.Name = "Contractors Table"
    'aArticle.SourceObjectName = "Contractors Table"
    'aArticle.SourceObjectOwner = "dbo"
    'aDistPub.DistributionArticles.Add aArticle
End Sub


Private Sub cmdRemoveTables_Click()
Dim iVar As Integer
Dim sTable As String
Dim sOwner As String
Dim qry As QueryResults

    Exit Sub
    
    'set dmo = new SQLDMO.
    'Set dmoApp = New SQLDMO.Application
    'Debug.Print "Server Count " & dmoApp.SQLServers.Count
    'set dmoSvrs=dmoApp.SQLServers(0).c
    'For Each dmoSvr In dmoApp.SQLServers
        
    'Next
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers(2)
    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
    
    'Set aSQLSvr = New SQLServer

    'aSQLSvr.Connect "MIKEM", "sa", "sa"
    'Set aRep = aSQLSvr.Replication

'    aRep.ReplicationDatabases(3).MergePublications(1).Remove
    'aRep.ReplicationDatabases(3).MergePullSubscriptions

'    Set aMrg = New MergeArticle
    
'    Print aMrg.Description
'    Set aMrg = Nothing
'    Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles("Core Chips Table")
    
'    Set Qry = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSnapshotAgentView
    
    'Publish Replication Tables
    For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
    
        sTable = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Name
        sOwner = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Owner 'dbo
        
        'Set aMrg = Nothing
        On Error Resume Next
        Err.Clear
'        Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles(sTable)
        aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Remove (sTable)
        If Err <> 0 And Err <> &H80045510 Then
            MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
        Else
'            If (aMrg Is Nothing) Then
'                Set aMrg = New SQLDMO.MergeArticle
'                aMrg.Name = sTable
'                aMrg.ArticleType = SQLDMORep_TableBased
'                aMrg.SourceObjectName = sTable
'                aMrg.SourceObjectOwner = sOwner
'
'                aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg
'            End If
        End If
    Next iVar
    
'    aMrg.Name = "Core Chips Table"
'    aMrg.SourceObjectName = "Core Chips Table"
'    'aMrg.SnapshotObjectName = "Core Chips Table"
'    aMrg.ArticleType = SQLDMORep_TableBased
'    aMrg.SourceObjectOwner = "dbo"
'    aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg

End Sub


Private Sub cmdRestore_Click()
Dim aDatabase As SQLDMO.Database
Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
Dim sRestoreFile As String
Dim sPhysicalDB As String
Dim sPhysicalLog As String
Dim sLogicalDB As String
Dim sLogicalLog As String
Dim qry As SQLDMO.QueryResults

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
    If (aNode.ForeColor <> lJobColr) Then
        If MsgBox("Restore Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If

    Err.Clear
    dlgFile.CancelError = True
    dlgFile.InitDir = objServer.Registry.SQLRootPath & "\BACKUP\"
    dlgFile.Filter = "Backup Files (*.bak)|*.bak"
    dlgFile.ShowOpen
    DoEvents
    
    sRestoreFile = dlgFile.FileName
    'Set aDatabase = aSQLSvr.Databases("RWebCopy")
    'Debug.Print aDatabase.Script
    'Debug.Print aDatabase.ScriptTransfer
'    If objServer.BackupDevices.Count = 0 Then
'        Set aBackupDevice = New SQLDMO.BackupDevice
'        aBackupDevice.Name = sDatabase & "_Bak" '"RWebCopy_Bak"
'        aBackupDevice.PhysicalLocation = "C:\Program Files\Microsoft SQL Server\MSSQL\data\" & sDatabase & "_Bakup.Bak"
'        aBackupDevice.Type = SQLDMODevice_DiskDump
'
'        'aBackupDevice.Properties.Count
'        objServer.BackupDevices.Add aBackupDevice
'    'Else
'    '    Set aBackupDevice = aSQLSvr.BackupDevices(1)
'    '    aBackupDevice.Remove
'    End If
    
'    objServer.BackupDevices.Refresh
'    On Error Resume Next
'    Set aBackupDevice = objServer.BackupDevices(sDatabase & "_Orig_Bak")
'    If (aBackupDevice Is Nothing) Then
'      Set aBackupDevice = New SQLDMO.BackupDevice
'      aBackupDevice.Name = sDatabase & "_Orig_Bak"
'      aBackupDevice.PhysicalLocation = sRestoreFile
'      aBackupDevice.Type = SQLDMODevice_DiskDump
'      objServer.BackupDevices.Add aBackupDevice
'    End If
    
    Set aRestore = New SQLDMO.Restore
     
    'aRestore.Database = aSQLSvr.BackupDevices(1).ReadBackupHeader.GetColumnString(1, 10)  'sDatabase '"RWebCopy"
    aRestore.Database = sDatabase '"RWeb_Mike"
    aRestore.Action = SQLDMORestore_Database
    
    'aRestore.Devices = aSQLSvr.BackupDevices(1).Name 'sDatabase & "_Bak" 'RWebCopy_Bak"
   'aRestore.Devices = "T1_Bak"
   'aRestore.Devices = sDatabase & "_Orig_Bak"

    aRestore.Files = "[" & sRestoreFile & "]" 'Database & "_Bakup.Bak"
    'aRestore.RelocateFiles = "[RWeb_Mike_dat]" + "," + "[C:\Program Files\Microsoft SQL Server\MSSQL\data\RWeb_Mike.mdf]" + "," + "[RWeb_Mike_log]" + "," + "[C:\Program Files\Microsoft SQL Server\MSSQL\data\RWeb_Mike.ldf]"
    

    sPhysicalDB = Trim$(objServer.Databases(sDatabase).FileGroups(1).DBFiles(1).PhysicalName)
'MsgBox "Physical DB - " & sPhysicalDB
    sPhysicalLog = Trim$(objServer.Databases(sDatabase).TransactionLog.LogFiles(1).PhysicalName)
'MsgBox "Physical Log - " & sPhysicalLog
      Err.Clear
        
        aRestore.FileNumber = 1
      
'Set qry = aRestore.ReadFileList(objServer)
'
'   Set qry = aRestore.ReadMediaHeader(objServer) '.Columns
   
        
    On Error Resume Next
    'On Error GoTo 0
    
'MsgBox "Rows - " & aRestore.ReadFileList(objServer).Rows
'MsgBox "Columns - " & aRestore.ReadFileList(objServer).Columns

'MsgBox "aRestore.RelocateFiles - Starting"
    sLogicalDB = aRestore.ReadFileList(objServer).GetColumnString(1, 1)
'MsgBox "Logical DB - " & sLogicalDB
    sLogicalLog = aRestore.ReadFileList(objServer).GetColumnString(2, 1)
    
   If sLogicalDB = "" Then
      sLogicalDB = Trim$(objServer.Databases(sDatabase).FileGroups(1).DBFiles(1).Name)
   End If
   If sLogicalLog = "" Then
      sLogicalLog = Trim$(objServer.Databases(sDatabase).TransactionLog.LogFiles(1).Name)
   End If
   ' sLogicalDB = "T1_Dat"
   ' sLogicalLog = "T1_Log"
    
'MsgBox "Logical Log - " & sLogicalLog
    On Error GoTo err_handler
        
    aRestore.RelocateFiles = "[" & sLogicalDB & "]" + "," + "[" & sPhysicalDB & "]" + "," + "[" & sLogicalLog & "]" + "," + "[" & sPhysicalLog & "]"
    
    'aRestore.RelocateFiles = "[" & aRestore.ReadFileList(objServer).GetColumnString(1, 1) & "]" + "," + "[" & sPhysicalDB & "]" + "," + "[" & aRestore.ReadFileList(objServer).GetColumnString(2, 1) & "]" + "," + "[" & sPhysicalLog & "]"
'MsgBox "aRestore.RelocateFiles - Ended"
    
    
    aRestore.ReplaceDatabase = True
    
    aRestore.PercentCompleteNotification = 1
    
    Set frmRestoreProgress = New frmRestore
    'frmRestoreProgress.Caption = "Restoring database - " & sDatabase
    frmRestoreProgress.Caption = "Restore Progress"
    'frmRestoreProgress.lblProgress = "SQL Server is currently in the process of restoring the backup set."
'    frmRestoreProgress.ProgressBar1.Min = 0
'    frmRestoreProgress.ProgressBar1.Max = 100
'    frmRestoreProgress.ProgressBar1.Value = 0
    frmRestoreProgress.Show
    DoEvents
    
'MsgBox aRestore.RelocateFiles

    aRestore.SQLRestore objServer
    objServer.Databases.Refresh
   
    Dim objDB As SQLDMO.Database2
    Set objDB = GetSelectedDatabase()
    objDB.Tables.Refresh
    
exit_sub:
  tlbMain.Buttons(TOOLBAR_KEY_UPGRADE_DB).Enabled = RWEBDBUtility.IsRWEBDatabaseObsolete(objDB) And Not RWEBDBUtility.IsSubscriberDatabase(objServer, objDB)

clean_up:
    If Not (frmRestoreProgress Is Nothing) Then
        On Error Resume Next
        Unload frmRestoreProgress
        Set frmRestoreProgress = Nothing
    End If
    
    If Not (aBackupDevice Is Nothing) Then
        Set aBackupDevice = Nothing
    End If
    If Not (aRestore Is Nothing) Then
        Set aRestore = Nothing
    End If
    If Not (aDatabase Is Nothing) Then
        Set aDatabase = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Exit Sub
    
err_handler:
    If Err.Number <> 32755 Then
        'MsgBox Err.Number & ": " & Err.Description & vbCrLf & Err.LastDllError & vbCrLf & Err.Source
        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdRestore_Click"
        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdRestore_Click"
    End If
    Resume clean_up

End Sub


Private Sub cmdRWEB_Login_Click()
Dim objLogin As SQLDMO.Login
Dim objServerRole As SQLDMO.ServerRole
Dim sErrMsg As String

Create_RWEB_Login
Exit Sub

    Screen.MousePointer = vbHourglass
    
    Set objLogin = Nothing
    On Error Resume Next
    Set objLogin = objServer.Logins("RWEB_Login")
    If Not (objLogin Is Nothing) Then
        MsgBox "The Login 'RWEB_Login' already exists"
        GoTo exit_sub
    End If
    
    Set objLogin = New SQLDMO.Login
    objLogin.Name = "RWEB_Login"
    'objLogin.NTLoginAccessType = SQLDMONTAccess_NonNTLogin '99 - Standard SQL Server Login
    objLogin.Type = SQLDMOLogin_Standard
    objLogin.SetPassword "", DEFAULT_USER_PWD   '"power"
    
    Err.Clear
    objServer.Logins.Add objLogin
    If Err.Number <> 0 Then
        'AddToStatusErr Err.Number, Err.Description, "cmdRWeb_Login_Click"
        sErrMsg = "Unable to add login account 'RWEB_Login'." & vbCrLf & vbCrLf & "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
        MsgBox sErrMsg, vbExclamation
        GoTo exit_sub
    End If
    
    Set objServerRole = Nothing
    On Error Resume Next
    Set objServerRole = objServer.ServerRoles("sysadmin")
    If (objServerRole Is Nothing) Then
        MsgBox "System Administrator Role does not exist to add 'RWEB_Login' as a member.", vbExclamation
        GoTo exit_sub
    End If
    
    Err.Clear
    objServerRole.AddMember "RWEB_Login"
    If Err.Number <> 0 Then
        'AddToStatusErr Err.Number, Err.Description, "cmdRWeb_Login_Click"
        sErrMsg = "Unable to add login account 'RWEB_Login' to 'SysAdmin' Server Role." & vbCrLf & vbCrLf & "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
        MsgBox sErrMsg, vbExclamation
        GoTo exit_sub
    End If
    
exit_sub:
    ReleaseObject objLogin
    ReleaseObject objServerRole
    Screen.MousePointer = vbDefault
    Exit Sub
End Sub


Private Sub cmdRWEBPublication_Click()
Dim sDatabase As String
'Dim aMergePub As SQLDMO.MergePublication
Dim aMergePub2 As SQLDMO.MergePublication2

Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim objJob As SQLDMO.Job
Dim sPublicationName As String

Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMrgArticles As SQLDMO.MergeArticles
'Dim aRepTable As ReplicationTable
Dim objRepTables As SQLDMO.ReplicationTables
Dim objRepTable As SQLDMO.ReplicationTable
Dim sTable As String
Dim sOwner As String
'Dim objMergeFilter As SQLDMO.MergeSubsetFilter

Dim sJobID As String
Dim objQryResult As SQLDMO.QueryResults
Dim nRetry As Integer
Dim frmNewPub As frmPublication
'Dim iUsage As Integer
'Dim fPriority As Single
Dim sSQLWellFilter As String
Dim lWell As Long, nWells As Long

    Me.MousePointer = vbHourglass
    cmdRWEBPublication.Enabled = False

    If aRep.Distributor.DistributorInstalled <> True Then
        'MsgBox "Distributer is not installed"
        'GoTo exit_sub
        Call cmdInstallDistributor_Click
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        GoTo exit_sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    
    If aNode.Parent.key <> "DatabaseRoot" Then
        GoTo exit_sub
    End If
    
    sDatabase = aNode.Text
    
    
    'If MsgBox("Create a Publication for Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
    '    ReleaseObject aNode
    '    GoTo exit_sub
    'End If
    
    sPublicationName = sDatabase & "_Pub"
    'sPublicationName = InputBox("Publication Name", "New Publication", sPublicationName)
    'sPublicationName = Trim$(sPublicationName)
    
    Set frmNewPub = New frmPublication
    
    With frmNewPub
        .sPublication = sPublicationName
        .sDatabase = sDatabase
    
        .Initialise
        
        .Show vbModal, Me
    
        If .bOK = False Then
            GoTo exit_sub
        End If
        
        sPublicationName = .sPublication
            
        sSQLWellFilter = ""
        If .bAllWells = False Then
            If Not (.cWells Is Nothing) Then
                nWells = .cWells.Count
            Else
                nWells = 0
            End If
                
            sSQLWellFilter = ""
            For lWell = 1 To nWells
                 
                If nWells <= 3 Then
                    '"Seq IN ('75F83C52-39DB-428A-8D74-41F504F25B3F')"
                    If sSQLWellFilter <> "" Then
                        sSQLWellFilter = sSQLWellFilter & " OR (Seq = '" & .cWells(lWell) & "')"
                    Else
                        sSQLWellFilter = " (Seq = '" & .cWells(lWell) & "')"
                    End If
                Else
                    If sSQLWellFilter <> "" Then
                        sSQLWellFilter = sSQLWellFilter & ",'" & .cWells(lWell) & "'"
                    Else
                        sSQLWellFilter = " Seq IN  ('" & .cWells(lWell) & "'"
                    End If
                End If
            Next lWell
            
            If nWells <= 3 Then
                If sSQLWellFilter <> "" Then
                    sSQLWellFilter = "(" & sSQLWellFilter & ")"
                End If
            Else
                If sSQLWellFilter <> "" Then
                    sSQLWellFilter = sSQLWellFilter & ")"
                End If
            End If
            
        End If
    End With
    
    
    'iUsage = frmNewPub.iUsage
    'If iUsage = 1 Then
    '    fPriority = 90  'Rig Usage
    'Else
    '    fPriority = 20  'Office Usage
    'End If
    
    If sPublicationName = "" Then
        GoTo exit_sub
    End If
    
    ReleaseObject aMergePub2
    On Error Resume Next
    Set aMergePub2 = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName)
    On Error GoTo 0
    If Not (aMergePub2 Is Nothing) Then
        MsgBox "The specified publication name '" & sPublicationName & "' has already been used.", vbExclamation
        GoTo exit_sub
    End If
    
    AddToStatus "--Publish Database [" & sDatabase & "]--"
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub2 = New SQLDMO.MergePublication
    With aMergePub2
        .Name = sPublicationName
        .Description = "Merge publication of " & sDatabase & " database from Publisher " & aRep.Distributor.DistributionPublishers(1).Name '  MIKEM."
        .Enabled = True
        '.PublicationAttributes = SQLDMOPubAttrib_ImmediateSync Or SQLDMOPubAttrib_Default Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous
        .PublicationAttributes = .PublicationAttributes Or SQLDMOPubAttrib_AllowPull 'Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_InternetEnabled
        'aMergePub.PublicationAttributes
        .SnapshotSchedule.FrequencyType = SQLDMOFreq_OneTime
        .CentralizedConflicts = False
        '.RetentionPeriod = 60 'Days
        .RetentionPeriod = 0  'Snapshot never expires
'        .Priority = 90
         .AltSnapshotFolder = frmNewPub.sSnapshotLocation 'GetUNCNameNT("D:\Repl_Data")
         '.BrowseSnapshotFolder
         
        aRep.ReplicationDatabases(sDatabase).MergePublications.Add aMergePub2
        
        sJobID = .SnapshotJobID
        Set objJob = objServer.JobServer.GetJobByID(sJobID, True)
        
        objJob.Enabled = False
    End With
    
    
    Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).MergeArticles
    Set objRepTables = aRep.ReplicationDatabases(sDatabase).ReplicationTables
    
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).BeginAlter
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).Enabled = False
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).DoAlter
    
    For Each objRepTable In objRepTables
        
        sOwner = objRepTable.Owner
        sTable = objRepTable.Name
    
        Set objMrgArticle = Nothing
    
    
        On Error Resume Next
        Err.Clear
        AddToStatus "--Publish Article " & "[" & sTable & "]" & "--"
        Set objMrgArticle = objMrgArticles(sTable)
        If Err <> 0 And Err <> &H80045510 Then
            ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
            AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
        Else
            If (objMrgArticle Is Nothing) Then
            
                'Publish Replication Table
                Set objMrgArticle = New SQLDMO.MergeArticle
                'Set objMergeFilter = Nothing
                
                With objMrgArticle
                    .Name = sTable
                    .ArticleType = SQLDMORep_TableBased
                    .SourceObjectName = sTable
                    .SourceObjectOwner = sOwner
                    .PreCreationMethod = SQLDMOPreArt_DropTable 'SQLDMOPreArt_None
                    
                    'Keep subscription data intact
                    '.PreCreationMethod = SQLDMOPreArt_None
                    
                    If sTable = "Well_Table" Then
                        .SubsetFilterClause = sSQLWellFilter
                    End If
                    
                    .ColumnTracking = True
                            
                    Err.Clear
                    objMrgArticles.Add objMrgArticle
                    If Err <> 0 Then 'And Err <> &H80045510 Then
                        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
                        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
                    End If
                
                
                End With
            End If
        End If
    
        'ListView1.ListItems(sTable).Icon = "imgTableShared"
        'ListView1.ListItems(sTable).SmallIcon = "imgTableShared"
        
        'Me.MousePointer = vbDefault
    Next
    
''''''''''''''''''''''''''''''''''''''''
    
   'Set up the filtering
   '=====================
                   
   'Dependencies of Well_Table
    
   If sSQLWellFilter <> "" Then
          
      'tblSideTrack
      AddMergeFilter objMrgArticles, "tblSideTrack", "Well_Table", "Seq", "WellID"
      'Well_Diary_Table
      AddMergeFilter objMrgArticles, "Well_Diary_Table", "Well_Table", "Seq", "WellID"
      'People
      AddMergeFilter objMrgArticles, "People", "Well_Table", "Seq", "WellID"
      
      'Dependencies of tblSidetrack
      '=============================
      
      'tblMLGasData
      AddMergeFilter objMrgArticles, "tblMLGasData", "tblSidetrack", "HoleID", "HoleID"
      'tblMLData
      AddMergeFilter objMrgArticles, "tblMLData", "tblSidetrack", "HoleID", "HoleID"
      'Wireline_Header_Table
      AddMergeFilter objMrgArticles, "Wireline_Header_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Targets_Table
      AddMergeFilter objMrgArticles, "Well_Targets_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Partner_Table
      AddMergeFilter objMrgArticles, "Well_Partner_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Formation_Tops_Table
      AddMergeFilter objMrgArticles, "Well_Formation_Tops_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Casing_Table
      AddMergeFilter objMrgArticles, "Well_Casing_Table", "tblSidetrack", "HoleID", "HoleID"
      'Well_Abandonment_Plug_Table
      AddMergeFilter objMrgArticles, "Well_Abandonment_Plug_Table", "tblSidetrack", "HoleID", "HoleID"
      'Survey_Header_File
      AddMergeFilter objMrgArticles, "Survey_Header_File", "tblSidetrack", "HoleID", "HoleID"
      'Morning_Report_Table
      AddMergeFilter objMrgArticles, "Morning_Report_Table", "tblSidetrack", "HoleID", "HoleID"
      'Cuttings_Description_Header_Table
      AddMergeFilter objMrgArticles, "Cuttings_Description_Header_Table", "tblSidetrack", "HoleID", "HoleID"
      'Contractors_Table
      AddMergeFilter objMrgArticles, "Contractors_Table", "tblSidetrack", "HoleID", "HoleID"
                      
      'LWD_Header
      AddMergeFilter objMrgArticles, "LWD_Header", "tblSidetrack", "HoleID", "Hole_ID"
                      
      ''''''''''''''''''''''''''''''''''''''''
      
   End If
      
   aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).BeginAlter
   aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).Enabled = True
   aRep.ReplicationDatabases(sDatabase).MergePublications(sPublicationName).DoAlter
       

    'Starting the snapshot
    '======================

    If objServer.JobServer.Status <> SQLDMOSvc_Running Then
        
        nRetry = 0
        
        If objServer.JobServer.Status <> SQLDMOSvc_Starting Then
        '    If MsgBox("The SQLServerAgent is not currently running." & vbCrLf & vbCrLf & "Do you want to try and start it?", vbQuestion + vbYesNo) = vbYes Then
                objServer.JobServer.Start
        '        DoEvents
        '        GoTo exit_sub
        '    Else
        '        GoTo exit_sub
        '    End If
        'Else
        '    MsgBox "The SQLServerAgent is currently starting."
        '    GoTo exit_sub
        End If
    
        Do While (objServer.JobServer.Status <> SQLDMOSvc_Running) And (nRetry < 5)
            Timer1.Enabled = True
            Do While Timer1.Enabled = True
                DoEvents
            Loop
            nRetry = nRetry + 1
        Loop
    End If
        
    If objServer.JobServer.Status <> SQLDMOSvc_Running Then
        GoTo exit_sub
    End If
    
    Set objJob = objServer.JobServer.GetJobByID(sJobID)
    
    objJob.Refresh
    objJob.BeginAlter
    objJob.Enabled = True
    objJob.DoAlter
    
    objJob.Refresh
    objJob.BeginAlter
    
    'objJob.JobSchedules(1).Schedule.FrequencyType =SQLDMOFreq_OneTime
    objJob.JobSchedules(1).Refresh
    objJob.JobSchedules(1).BeginAlter
    'objJob.JobSchedules(1).Schedule.BeginAlter
    objJob.JobSchedules(1).Schedule.FrequencyType = SQLDMOFreq_Weekly
    objJob.JobSchedules(1).Schedule.FrequencyRecurrenceFactor = 1
    objJob.JobSchedules(1).Schedule.FrequencyInterval = SQLDMOWeek_Sunday
    objJob.JobSchedules(1).Schedule.FrequencySubDay = SQLDMOFreqSub_Once  'SQLDMOFreqSub_Hour
    objJob.JobSchedules(1).Schedule.ActiveStartTimeOfDay = 20000  '2 AM '0-Midnight
    'objJob.JobSchedules(1).Schedule.FrequencySubDayInterval = 1
    objJob.JobSchedules(1).Enabled = True
    objJob.JobSchedules(1).DoAlter
    objJob.DoAlter
    
    
    objJob.Refresh
'    Set objQryResult = objJob.EnumHistory
    'On Error Resume Next
    
    'SQLDMOJobExecution_Idle=4
    'SQLDMOJobExecution_Executing=1
    
    If objJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        objJob.Invoke
    End If
    
    ' aJob.Refresh
    ' Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
    '     aJob.Refresh
    '     DoEvents
    ' Loop
     
    
    ShowDatabaseTree
    
    
exit_sub:
    ReleaseObject frmNewPub
    ReleaseObject aMergePub2
    ReleaseObject aRepDBase
    ReleaseObject aNode
    ReleaseObject objJob
    ReleaseObject objQryResult

    ReleaseObject objMrgArticle
    ReleaseObject objMrgArticles
    ReleaseObject objRepTables
    ReleaseObject objRepTable

    cmdRWEBPublication.Enabled = True
    Me.MousePointer = vbDefault
    
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdRWEBPublication"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdRWEBPublication"
    Resume exit_sub
End Sub


Private Sub cmdRWEBPublicationProperties_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim objJob As SQLDMO.Job
Dim sPublicationName As String

Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMrgArticles As SQLDMO.MergeArticles
'Dim aRepTable As ReplicationTable
Dim objRepTables As SQLDMO.ReplicationTables
Dim objRepTable As SQLDMO.ReplicationTable
Dim sTable As String
Dim sOwner As String
'Dim objMergeFilter As SQLDMO.MergeSubsetFilter

Dim sJobID As String
Dim objQryResult As SQLDMO.QueryResults
Dim nRetry As Integer
Dim frmNewPub As frmPublication
'Dim iUsage As Integer
'Dim fPriority As Single
Dim sSQLWellFilter As String
Dim lWell As Long, nWells As Long

Dim sOldFilter As String
Dim bFiltersChanged As Boolean
Dim sPublishedDB As String
Dim sWellID As String
Dim lOfs As Long

    Me.MousePointer = vbHourglass
    cmdRWEBPublication.Enabled = False

    If aRep.Distributor.DistributorInstalled <> True Then
        MsgBox "Distributer is not installed"
        GoTo exit_sub
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        GoTo exit_sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    
    If Left$(aNode.Parent.key, 14) <> "REPL-Publisher" Then
        GoTo exit_sub
    End If
    

   sPublicationName = aNode.Text
   If InStr(sPublicationName, ":") > 0 Then
      sPublishedDB = Mid$(sPublicationName, InStr(sPublicationName, ":") + 1)
      sPublicationName = Left$(sPublicationName, InStr(sPublicationName, ":") - 1)
   End If
    
   For iVar = 1 To aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).MergeArticles.Count
      Set objMrgArticle = aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).MergeArticles(iVar)
      If objMrgArticle.Name = "Well_Table" Then
         sSQLWellFilter = objMrgArticle.SubsetFilterClause
         sOldFilter = sSQLWellFilter
         
         Exit For
         'MsgBox "Hi"
      End If
   Next
   
   Set frmNewPub = New frmPublication
   
   With frmNewPub
      .sPublication = sPublicationName
      .sDatabase = sPublishedDB
      .Initialise
      
      .Caption = "Well Filtering"
      .txtPublication.Locked = True
      .txtPublication.BackColor = vb3DFace
      
      Set .cWells = New Collection
      
      lOfs = InStr(1, sSQLWellFilter, "'")
      If lOfs > 0 Then lOfs = lOfs + 1
      Do While lOfs > 0
         sWellID = ""
         If lOfs > 0 Then
            If InStr(lOfs + 1, sSQLWellFilter, "'") > 0 Then
               sWellID = Mid$(sSQLWellFilter, lOfs, InStr(lOfs + 1, sSQLWellFilter, "'") - lOfs)
               lOfs = InStr(lOfs + 1, sSQLWellFilter, "'")
               lOfs = InStr(lOfs + 1, sSQLWellFilter, "'")
               If lOfs > 0 Then lOfs = lOfs + 1
               If (.cWells Is Nothing) Then
                  Set .cWells = New Collection
               End If
               .cWells.Add CStr(sWellID)
            Else
               lOfs = 0
            End If
         End If
      Loop
      
      .ShowFilteredWells
      
      .Show vbModal, Me
      
      If .bOK = False Then
         GoTo exit_sub
      End If
      
        sSQLWellFilter = ""
        If .bAllWells = False Then
            If Not (.cWells Is Nothing) Then
                nWells = .cWells.Count
            Else
                nWells = 0
            End If
                
            sSQLWellFilter = ""
            For lWell = 1 To nWells
                 
                If nWells <= 3 Then
                    '"Seq IN ('75F83C52-39DB-428A-8D74-41F504F25B3F')"
                    If sSQLWellFilter <> "" Then
                        sSQLWellFilter = sSQLWellFilter & " OR (Seq = '" & .cWells(lWell) & "')"
                    Else
                        sSQLWellFilter = " (Seq = '" & .cWells(lWell) & "')"
                    End If
                Else
                    If sSQLWellFilter <> "" Then
                        sSQLWellFilter = sSQLWellFilter & ",'" & .cWells(lWell) & "'"
                    Else
                        sSQLWellFilter = " Seq IN  ('" & .cWells(lWell) & "'"
                    End If
                End If
            Next lWell
            
            If nWells <= 3 Then
                If sSQLWellFilter <> "" Then
                    sSQLWellFilter = "(" & sSQLWellFilter & ")"
                End If
            Else
                If sSQLWellFilter <> "" Then
                    sSQLWellFilter = sSQLWellFilter & ")"
                End If
            End If
            
        End If
      
   End With
   
   If sOldFilter <> sSQLWellFilter Then
   
      For iVar = 1 To aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).MergeArticles.Count
         Set objMrgArticle = aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).MergeArticles(iVar)
         If objMrgArticle.Name = "Well_Table" Then
            If sOldFilter <> sSQLWellFilter Then
               'Set the filter
               objMrgArticle.BeginAlter
               objMrgArticle.SubsetFilterClause = sSQLWellFilter
               objMrgArticle.DoAlter
               
               Exit For
            End If
         End If
      Next
   
      
      Set objMrgArticles = aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).MergeArticles
   
   
      If sSQLWellFilter <> "" Then
         'tblSideTrack
         AddMergeFilter objMrgArticles, "tblSideTrack", "Well_Table", "Seq", "WellID"
         'Well_Diary_Table
         AddMergeFilter objMrgArticles, "Well_Diary_Table", "Well_Table", "Seq", "WellID"
         'People
         AddMergeFilter objMrgArticles, "People", "Well_Table", "Seq", "WellID"
         
         'Dependencies of tblSidetrack
         '=============================
         
         'tblMLGasData
         AddMergeFilter objMrgArticles, "tblMLGasData", "tblSidetrack", "HoleID", "HoleID"
         'tblMLData
         AddMergeFilter objMrgArticles, "tblMLData", "tblSidetrack", "HoleID", "HoleID"
         'Wireline_Header_Table
         AddMergeFilter objMrgArticles, "Wireline_Header_Table", "tblSidetrack", "HoleID", "HoleID"
         'Well_Targets_Table
         AddMergeFilter objMrgArticles, "Well_Targets_Table", "tblSidetrack", "HoleID", "HoleID"
         'Well_Partner_Table
         AddMergeFilter objMrgArticles, "Well_Partner_Table", "tblSidetrack", "HoleID", "HoleID"
         'Well_Formation_Tops_Table
         AddMergeFilter objMrgArticles, "Well_Formation_Tops_Table", "tblSidetrack", "HoleID", "HoleID"
         'Well_Casing_Table
         AddMergeFilter objMrgArticles, "Well_Casing_Table", "tblSidetrack", "HoleID", "HoleID"
         'Well_Abandonment_Plug_Table
         AddMergeFilter objMrgArticles, "Well_Abandonment_Plug_Table", "tblSidetrack", "HoleID", "HoleID"
         'Survey_Header_File
         AddMergeFilter objMrgArticles, "Survey_Header_File", "tblSidetrack", "HoleID", "HoleID"
         'Morning_Report_Table
         AddMergeFilter objMrgArticles, "Morning_Report_Table", "tblSidetrack", "HoleID", "HoleID"
         'Cuttings_Description_Header_Table
         AddMergeFilter objMrgArticles, "Cuttings_Description_Header_Table", "tblSidetrack", "HoleID", "HoleID"
         'Contractors_Table
         AddMergeFilter objMrgArticles, "Contractors_Table", "tblSidetrack", "HoleID", "HoleID"
                         
         'LWD_Header
         AddMergeFilter objMrgArticles, "LWD_Header", "tblSidetrack", "HoleID", "Hole_ID"
      Else
         
         If RemoveMergeFilter(objMrgArticles, "tblSideTrack", "Well_Table") Then                   'tblSideTrack
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Diary_Table", "Well_Table") Then               'Well_Diary_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "People", "Well_Table") Then                         'People
            bFiltersChanged = True
         End If
         
         'Dependencies of tblSidetrack
         '=============================
         
         If RemoveMergeFilter(objMrgArticles, "tblMLGasData", "tblSidetrack") Then                 'tblMLGasData
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "tblMLData", "tblSidetrack") Then                    'tblMLData
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Wireline_Header_Table", "tblSidetrack") Then        'Wireline_Header_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Targets_Table", "tblSidetrack") Then           'Well_Targets_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Partner_Table", "tblSidetrack") Then           'Well_Partner_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Formation_Tops_Table", "tblSidetrack") Then    'Well_Formation_Tops_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Casing_Table", "tblSidetrack") Then            'Well_Casing_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Abandonment_Plug_Table", "tblSidetrack") Then  'Well_Abandonment_Plug_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Survey_Header_File", "tblSidetrack") Then           'Survey_Header_File
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Morning_Report_Table", "tblSidetrack") Then         'Morning_Report_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Cuttings_Description_Header_Table", "tblSidetrack") Then            'Cuttings_Description_Header_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Contractors_Table", "tblSidetrack") Then            'Contractors_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "LWD_Header", "tblSidetrack") Then                   'LWD_Header
            bFiltersChanged = True
         End If
      End If
   
      'Run the Snapshot
      '=================
      
      sJobID = aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).SnapshotJobID
      
      Set objJob = objServer.JobServer.GetJobByID(sJobID)
      objJob.Start
   Else
   
      If sSQLWellFilter = "" Then
         
         Set objMrgArticles = aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).MergeArticles
         
         'aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).RetentionPeriod
         If RemoveMergeFilter(objMrgArticles, "tblSideTrack", "Well_Table") Then                   'tblSideTrack
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Diary_Table", "Well_Table") Then               'Well_Diary_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "People", "Well_Table") Then                         'People
            bFiltersChanged = True
         End If
         
         'Dependencies of tblSidetrack
         '=============================
         
         If RemoveMergeFilter(objMrgArticles, "tblMLGasData", "tblSidetrack") Then                 'tblMLGasData
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "tblMLData", "tblSidetrack") Then                    'tblMLData
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Wireline_Header_Table", "tblSidetrack") Then        'Wireline_Header_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Targets_Table", "tblSidetrack") Then           'Well_Targets_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Partner_Table", "tblSidetrack") Then           'Well_Partner_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Formation_Tops_Table", "tblSidetrack") Then    'Well_Formation_Tops_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Casing_Table", "tblSidetrack") Then            'Well_Casing_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Well_Abandonment_Plug_Table", "tblSidetrack") Then  'Well_Abandonment_Plug_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Survey_Header_File", "tblSidetrack") Then           'Survey_Header_File
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Morning_Report_Table", "tblSidetrack") Then         'Morning_Report_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Cuttings_Description_Header_Table", "tblSidetrack") Then            'Cuttings_Description_Header_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "Contractors_Table", "tblSidetrack") Then            'Contractors_Table
            bFiltersChanged = True
         End If
         If RemoveMergeFilter(objMrgArticles, "LWD_Header", "tblSidetrack") Then                   'LWD_Header
            bFiltersChanged = True
         End If
      
         'Run the Snapshot
         '=================
         If bFiltersChanged Then
            sJobID = aRep.ReplicationDatabases(sPublishedDB).MergePublications(sPublicationName).SnapshotJobID
            
            Set objJob = objServer.JobServer.GetJobByID(sJobID)
            objJob.Start
         End If
      End If
   End If
   
exit_sub:
    ReleaseObject frmNewPub
    ReleaseObject aMergePub
    ReleaseObject aRepDBase
    ReleaseObject aNode
    ReleaseObject objJob
    ReleaseObject objQryResult

    ReleaseObject objMrgArticle
    ReleaseObject objMrgArticles
    ReleaseObject objRepTables
    ReleaseObject objRepTable

    cmdRWEBPublication.Enabled = True
    Me.MousePointer = vbDefault
    
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdRWEBPublication"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdRWEBPublication"
    Resume exit_sub
    Resume
End Sub


Private Sub cmdRWEBSubscription_Click()
Dim frmNewSub As frmSubscription
Dim sDatabase As String
'Dim sDatabase As String
Dim sPublication As String
Dim sPublicationDB As String
Dim sPublisher As String
Dim sPublisherLogin As String
Dim sPublisherPassword As String
Dim sDistributor As String
Dim sDistributorLogin As String
Dim sDistributorPassword As String
Dim dPriority As Long
Dim nRetry As Integer

    cmdRWEBSubscription.Enabled = False
    
    On Error GoTo err_handler
    
    Set frmNewSub = New frmSubscription
    
    With frmNewSub
        '.sPublication = sPublicationName
        '.sDatabase = sDatabase
    
        .Initialise
        
        .Show vbModal, Me
    
        If .bOK = False Then
            GoTo exit_sub
        End If
        
        sDatabase = .sSubscriberDB
        sPublication = .sPublication
        sPublicationDB = .sPublicationDB
        
        sPublisher = .sPublisher
        sPublisherLogin = .sPublisherLogin
        sPublisherPassword = .sPublisherPassword
        sDistributor = .sDistributor
        sDistributorLogin = .sDistributorLogin
        sDistributorPassword = .sDistributorPassword
        
        dPriority = .lPriority
        
    End With
    
'******************************************************************************
Dim aMergePullSub As SQLDMO.MergePullSubscription
'Dim aDistSub As SQLDMO.DistributionSubscription
Dim aRegSub As SQLDMO.RegisteredSubscriber
Dim objPubServer As SQLDMO.SQLServer
Dim objRegServer As SQLDMO.RegisteredServer

Dim objJob As SQLDMO.Job
Dim sJobID As String

Dim bIsExpressEdition As Boolean
Dim bIsNeedLinkedServer As Boolean  'AS-20150916

If (InStr(1, objServer.VersionString, EXPRESS_EDITION_VERSION) > 0) Then
  'is express edition
  bIsExpressEdition = True
Else
  'is not express edition
  bIsExpressEdition = False
End If

If bIsExpressEdition Then
  If (MsgBox("Warning, '" & objServer.Name & "' is running SQL Server Express. " & vbCrLf & "Synchronization will have to be run using Windows Synchronization Manager instead." & vbCrLf & "Do you wish to continue?" & vbCrLf & "Note: If you are unsure, please select 'No' and consult with your IT department first.", vbYesNo, "Warning") = vbNo) Then
    Exit Sub
  End If
End If

'AS-20150916
bIsNeedLinkedServer = checkNeedLinkedServer(sPublisher)

If bIsNeedLinkedServer Then
   If Not addLinkedServer(sPublisher) Then
      Exit Sub
   End If
End If

    'TreeView1.Index
    Screen.MousePointer = vbHourglass
    
    AddToStatus "--Subscribe Pull--"
    
    Screen.MousePointer = vbHourglass
    DoEvents

    Set aMergePullSub = New SQLDMO.MergePullSubscription
    With aMergePullSub
        '.Name = sDatabase
        .EnabledForSyncMgr = bIsExpressEdition
        '.SubscriberType = SQLDMOMergeSubscriber_Anonymous 'SQLDMOMergeSubscriber_Default
        .SubscriberType = SQLDMOMergeSubscriber_Global 'SQLDMOMergeSubscriber_Default
        .SubscriptionType = SQLDMOSubscription_Pull
        .SyncType = SQLDMOSubSync_Auto
        
        .Publisher = sPublisher  '.pu objServer.Name ' "MIKEM"
        .Publication = sPublication '"RWEBDB_Pub"
        .PublicationDB = sPublicationDB '"RWEBDB_Pub"
        
        .Distributor = sDistributor 'objServer.Name ' "MIKEM"
        
        .SubscriberSecurityMode = SQLDMOSecurity_Normal
        .SubscriberLogin = objServer.TrueLogin
        .SubscriberPassword = objServer.Password
        
        .DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        .DistributorSecurity.StandardLogin = sDistributorLogin  'objServer.TrueLogin
        .DistributorSecurity.StandardPassword = sDistributorPassword  'objServer.Password
        
        .PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        .PublisherSecurity.StandardLogin = sPublisherLogin 'objServer.TrueLogin
        .PublisherSecurity.StandardPassword = sPublisherPassword 'objServer.Password
        
        .Priority = dPriority
        If dPriority = 90 Then
            .MergeSchedule.FrequencyType = SQLDMOFreq_OneTime
        Else
            .MergeSchedule.FrequencyType = SQLDMOFreq_Daily
            .MergeSchedule.FrequencyInterval = 1                'Every Day
            .MergeSchedule.FrequencySubDay = SQLDMOFreqSub_Hour
            .MergeSchedule.FrequencySubDayInterval = 1          'Every Hour
        End If

        On Error Resume Next
        aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub
        AddToStatus "--aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub--"
        If Err.Number <> 0 Then
            AddToStatus Error & "-" & Err.Description
            GoTo exit_sub
        End If
        
'AddToStatus "MergePullSub - FTPAddress: " & .FTPAddress
'AddToStatus "MergePullSub - FTPLogin: " & .FTPLogin
''AddToStatus "MergePullSub - FTPPassword: " & .FTPPassword
''AddToStatus "MergePullSub - FTPPort: " & .FTPPort
        sJobID = aMergePullSub.MergeJobID
        Set objJob = objServer.JobServer.GetJobByID(sJobID, True)
        If dPriority = 90 Then
            objJob.Enabled = False
        Else
            objJob.Enabled = True
        End If
    End With
    
    
    'Set aDistSub = New SQLDMO.DistributionSubscription
    'With aDistSub
    '    .Subscriber = objServer.Name ' "MIKEM"
    '    .SubscriptionType = SQLDMOSubscription_Anonymous  'SQLDMOSubscription_Pull
    '    .SubscriptionDB = sDatabase
    '    'Debug.Print .Name
    'End With
    
    On Error Resume Next
    ReleaseObject objPubServer
    Set objPubServer = dmoApp.SQLServers(sPublisher)
    On Error GoTo 0
    
    'aRep.ReplicationDatabases("RWEBDB_Pub").EnableMergeSubscription "MIKEM", sDatabase, "RWEBDB_Pub", SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default
    
    'Set objPubServer = New SQLDMO.SQLServer
    'objPubServer.Connect frmPubConnect.sPublisher, frmPubConnect.sPubLogin, frmPubConnect.sPubPass
    
    'aRep.Distributor.DistributionPublishers("MIKEM").RegisteredSubscribers.Add("RWEBDB_Pub").rDistributionSubscriptions.Add aDistSub
    ReleaseObject aRegSub
    On Error Resume Next
    Set aRegSub = objPubServer.Replication.Publisher.RegisteredSubscribers(objServer.Name)
    On Error GoTo 0
    If (Err.Number <> 0) Or (aRegSub Is Nothing) Then
        Set aRegSub = New SQLDMO.RegisteredSubscriber
        aRegSub.Name = objServer.Name ' "MIKEM"
        
        aRegSub.ReplicationSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        aRegSub.ReplicationSecurity.StandardLogin = objServer.TrueLogin 'sPublisherLogin
        aRegSub.ReplicationSecurity.StandardPassword = objServer.Password 'sPublisherPassword
        '.PublisherSecurity.StandardLogin = sPublisherLogin 'objServer.TrueLogin
        '.PublisherSecurity.StandardPassword = sPublisherPassword 'objServer.Password
    
        On Error Resume Next
        objPubServer.Replication.Publisher.RegisteredSubscribers.Add aRegSub
        AddToStatus "--objPubServer.Replication.Publisher.RegisteredSubscribers.Add aRegSub--"
        If Err.Number <> 0 Then
            AddToStatus Error & "-" & Err.Description
        End If
    End If
    
    'aRep.ReplicationDatabases("RWEBDB_Pub").EnableMergeSubscription objServer.Name, sDatabase, "RWEBDB_Pub", SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default
    AddToStatus "--objPubServer.Replication.ReplicationDatabases(sPublicationDB).EnableMergeSubscription objServer.TrueName, sDatabase, sPublication, SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default--"
    On Error Resume Next
    'sPublicationDB = objPubServer.Replication.Distributor.DistributionPublishers(sPublisher).DistributionPublications(sPublication).PublicationDB
    objPubServer.Replication.ReplicationDatabases(sPublicationDB).EnableMergeSubscription objServer.TrueName, sDatabase, sPublication, SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Global, dPriority
    '?objPubServer.Replication.ReplicationDatabases("RWEB_Rig").MergePullSubscriptions(1).Priority
    If Err.Number <> 0 Then
        AddToStatus Error & "-" & Err.Description
    End If
    
    
    'Starting the Merge Agent
    '=========================

  'No merge agent for sql 2005 express edition!
  If bIsExpressEdition = False Then
    If objServer.JobServer.Status <> SQLDMOSvc_Running Then
        nRetry = 0
        
        If objServer.JobServer.Status <> SQLDMOSvc_Starting Then
        '    If MsgBox("The SQLServerAgent is not currently running." & vbCrLf & vbCrLf & "Do you want to try and start it?", vbQuestion + vbYesNo) = vbYes Then
                objServer.JobServer.Start
        '        DoEvents
        '        GoTo exit_sub
        '    Else
        '        GoTo exit_sub
        '    End If
        'Else
        '    MsgBox "The SQLServerAgent is currently starting."
        '    GoTo exit_sub
        End If
    
        Do While (objServer.JobServer.Status <> SQLDMOSvc_Running) And (nRetry < 5)
            Timer1.Enabled = True
            Do While Timer1.Enabled = True
                DoEvents
            Loop
            nRetry = nRetry + 1
        Loop
    End If
  End If
  
    If objServer.JobServer.Status <> SQLDMOSvc_Running Then
        GoTo exit_sub
    End If
    
    Set objJob = objServer.JobServer.GetJobByID(sJobID)
    objJob.Refresh
    
'    Set objQryResult = objJob.EnumHistory
    'On Error Resume Next
    
    'SQLDMOJobExecution_Idle=4
    'SQLDMOJobExecution_Executing=1
    
    If objJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        objJob.Invoke
    End If
    
    
    ShowDatabaseTree
    
    
'******************************************************************************

exit_sub:
    ReleaseObject frmNewSub
    ReleaseObject objRegServer
    'ReleaseObject aDistSub
    ReleaseObject aMergePullSub
    ReleaseObject aRegSub
    ReleaseObject objPubServer
    'ReleaseObject frmPubConnect
    'ReleaseObject aNode
    
    cmdRWEBSubscription.Enabled = True
    Screen.MousePointer = vbDefault
    
    If bIsExpressEdition Then
      MsgBox "SQL Server Express Edition detected. No SQL Server Agent detected. " & vbCrLf & "Please always use Windows Syncronization Manager to synchronize data.", vbExclamation, "Be Advised"
    End If
    
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdRWEBSubscription"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdRWEBSubscription"
    Resume exit_sub

End Sub


Private Sub cmdShrink_Click()
Dim aDatabase As SQLDMO.Database
Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
    If (aNode.ForeColor <> lJobColr) Then
        If MsgBox("Backup Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If

   Screen.MousePointer = vbHourglass
   Set aDatabase = objServer.Databases(sDatabase)
   aDatabase.Shrink 0, SQLDMOShrink_TruncateOnly

GoTo exit_sub
'
'    'Debug.Print aDatabase.Script
'    'Debug.Print aDatabase.ScriptTransfer
'    objServer.BackupDevices.Refresh
'    On Error Resume Next
'    Set aBackupDevice = objServer.BackupDevices(sDatabase & "_Bak")
'    On Error GoTo 0
'    If (aBackupDevice Is Nothing) Then
'    'If objServer.BackupDevices.Count = 0 Then
'        Set aBackupDevice = New SQLDMO.BackupDevice
'        aBackupDevice.Name = sDatabase & "_Bak" '"RWebCopy_Bak"
'        aBackupDevice.PhysicalLocation = objServer.Registry.SQLDataRoot & "\BACKUP\" & sDatabase & "_Bakup.Bak"
'        aBackupDevice.Type = SQLDMODevice_DiskDump
'
'        'aBackupDevice.Properties.Count
'        objServer.BackupDevices.Add aBackupDevice
'    'Else
'    '    Set aBackupDevice = aSQLSvr.BackupDevices(1)
'    '    aBackupDevice.Remove
'    End If
'
'    Set aBackup = New SQLDMO.Backup
'    aBackup.Database = sDatabase '"RWebCopy"
'    aBackup.Devices = objServer.BackupDevices(sDatabase & "_Bak").Name
'    'aBackup.Files = "C:\Program Files\Microsoft SQL Server\MSSQL\BACKUP\" & sDatabase & "_Bakup.Bak"
'    'aBackup.Files = sDatabase & "_Bakup.Bak"
'    aBackup.Initialize = True
'    'aBackup.
'    'aBackup.MediaName = "RWebCopy_Bak"
'    'aBackup.MediaDescription = "RWebCopy_Bak"
'    'aBackup.Action = SQLDMOBackup_Database
'    'aBackup.BackupSetName = "RWebCopy_Bak"
'    aBackup.PercentCompleteNotification = 1
'
'    Set frmBackupProgress = New frmProgress
'    With frmBackupProgress
'        '.Caption = "Backing up database - " & sDatabase
'        .Caption = "Backup Progess"
'        .lblProgress.Caption = "Backup in Progress..."
'        .lblDatabase.Caption = "Backing up database: " & aBackup.Database & " to device(s):"
'        If aBackup.Devices <> "" Then
'            .lblDevice.Caption = "[" & aBackup.Devices & "]"
'        Else
'            .lblDevice.Caption = "[" & aBackup.Files & "]"
'        End If
'
'        .Show
'    End With
'
'    DoEvents
'
'    aBackup.SQLBackup objServer

exit_sub:
    
'    If Not (frmBackupProgress Is Nothing) Then
'        On Error Resume Next
'        Unload frmBackupProgress
'        ReleaseObject frmRestoreProgress
'    End If
'
    ReleaseObject aBackupDevice
    ReleaseObject aBackup
    ReleaseObject aDatabase
    ReleaseObject aNode
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    MsgBox Err.Number & ": " & Err.Description
    Resume exit_sub
End Sub

Private Sub cmdSnapshot_Click()
Dim sTable As String
Dim sOwner As String
'Dim aMrgArticle As MergeArticle
'Dim aRepTable As ReplicationTable
'Dim aSS As Schedule
'Dim aSchedule As SQLDMO.Schedule

'Dim aDistPublication As SQLDMO.DistributionPublication
'Dim aMrgPullSubs As SQLDMO.MergePullSubscription

Dim aStr As String
Dim aJobSvr As SQLDMO.JobServer
'Dim aJobShedule As JobSchedule
Dim sJobID As String
Dim aJob As SQLDMO.Job

Dim sWorkDB As String
Dim sPublisher As String
Dim iVar As Integer
Dim sPublication As String
Dim aNode As MSComctlLib.Node
'Dim aRepDBase As SQLDMO.ReplicationDatabase

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo Error_Handler
    
    sPublication = aNode.Text '"RWEBDB"

    If (aNode.ForeColor = lPubColr) Then
        If MsgBox("Snapshot of Database '" & sPublication & "'.", vbQuestion + vbYesNo) = vbNo Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If

    sPublisher = objServer.Name '"MIKEM"
    'sPublication = "RWEBDB"

    'Set aDistPublication = Nothing
    
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(sPublisher).DistributionPublications(sPublication)
    
        
        
    'Debug.Print aRep.Distributor.DistributionDatabases(1).AgentsStatus
    
    'aDistPublication.SnapshotAgent = "MIKEM-RWEBDB-RWEBDB-2"
    
    sJobID = ""
    sJobID = aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).SnapshotJobID
    
    Set aJobSvr = objServer.JobServer
    aJobSvr.Refresh
    
    Set aJob = Nothing
    'Set aJob = aJobSvr.Jobs(aDistPublication.SnapshotAgent)
    Set aJob = aJobSvr.GetJobByID(sJobID)
    Me.MousePointer = vbHourglass
    
    aJob.Refresh
    If aJob.CurrentRunStatus = SQLDMOJobExecution_Idle Then
        aJob.Invoke
    End If
    
        aJob.Refresh
        'Debug.Print aJob.CurrentRunStatus
        Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
            aJob.Refresh
        '    Debug.Print aJob.CurrentRunStatus
            DoEvents
        Loop
    
    Me.MousePointer = vbDefault
    
exit_sub:

    ReleaseObject aJob
    ReleaseObject aJobSvr
    ReleaseObject aNode
    
    Me.MousePointer = vbDefault
    Exit Sub

Error_Handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdSnapshot_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdSnapshot_Click"
    Resume exit_sub
End Sub


Private Sub cmdStartSync_Click()
Dim aNode As MSComctlLib.Node
Dim sSubscriber As String

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    If (aNode.ForeColor <> lSubPullColr) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
        
    sSubscriber = aNode.Text  '"RWEBDB_Sub"
        
    Me.MousePointer = vbHourglass
    
    With aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(1)
        .BeginAlter
        If .EnabledForSyncMgr = False Then
            .EnabledForSyncMgr = True
        Else
            .EnabledForSyncMgr = False
        End If
        .DoAlter
        
        If .EnabledForSyncMgr = True Then
            MsgBox "Synchronisation Started"
        Else
            MsgBox "Synchronisation Stopped"
        End If
    End With
    
    
exit_sub:
    
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
        
    Me.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdStartStopSync_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdStartStopSync_Click"
    Resume exit_sub

End Sub


Private Sub cmdSubscribeDatabase_Click()
Dim sDatabase As String
'Dim aMergePub As SQLDMO.MergePublication
'Dim aMergePullSub As SQLDMO.MergePullSubscription
Dim aMergeSub As SQLDMO.MergeSubscription
'Dim aDistPub As SQLDMO.DistributionPublication
'Dim aGoodPub As SQLDMO.DistributionPublication
'Dim aArticle As SQLDMO.DistributionArticle
'Dim aMrgArt As SQLDMO.MergeArticle
'Dim iVar
Dim aNode As MSComctlLib.Node
'Dim aRepDBase As SQLDMO.ReplicationDatabase
'Dim aRepSecurity As SQLDMO.ReplicationSecurity
'Dim aDistSub As SQLDMO.DistributionSubscription

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
        If MsgBox("Subscribe Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Exit Sub
        End If
    Else
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    'Set aMergePullSub = New SQLDMO.MergePullSubscription
    'aMergeSub.Name = sDatabase

    
    'aMergePullSub.SubscriptionType = SQLDMOSubscription_Pull
    'aMergePullSub.PublicationDB = "RWEBDB_Pub"
    'aMergePullSub.Distributor = "MIKEM"
    'aMergePullSub.Publication = "RWEBDB_Pub"
    'aMergePullSub.Publisher = "MIKEM"
    'aMergePullSub.SubscriberSecurityMode = SQLDMOSecurity_Normal
    'aMergePullSub.SubscriberLogin = "sa"
    'aMergePullSub.SubscriberPassword = "sa"
    '
    'aMergePullSub.DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
    'aMergePullSub.DistributorSecurity.StandardLogin = "sa"
    'aMergePullSub.DistributorSecurity.StandardPassword = "sa"
    'aMergePullSub.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
    'aMergePullSub.PublisherSecurity.StandardLogin = "sa"
    'aMergePullSub.PublisherSecurity.StandardPassword = "sa"
    '
    'aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub
    
    Set aMergeSub = New SQLDMO.MergeSubscription
    With aMergeSub
        .SubscriptionDB = sDatabase
        '.SubscriptionType = SQLDMOSubscription_Push    'Pull
        .Subscriber = objServer.Name '"MIKEM"
        .SyncType = SQLDMOSubSync_Auto
        
       ' aMergeSub.PublicationDB = "RWEBDB_Pub"
       ' aMergeSub.Distributor = "MIKEM"
       ' aMergeSub.Publication = "RWEBDB_Pub"
       ' aMergeSub.Publisher = "MIKEM"
       ' aMergeSub.SubscriberSecurityMode = SQLDMOSecurity_Normal
       ' aMergeSub.SubscriberLogin = "sa"
       ' aMergeSub.SubscriberPassword = "sa"
       '
       ' aMergeSub.DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
       ' aMergeSub.DistributorSecurity.StandardLogin = "sa"
       ' aMergeSub.DistributorSecurity.StandardPassword = "sa"
       ' aMergeSub.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
       ' aMergeSub.PublisherSecurity.StandardLogin = "sa"
       ' aMergeSub.PublisherSecurity.StandardPassword = "sa"
        
        'aRep.ReplicationDatabases(sDatabase).MergeSubscriptions.Add aMergeSub
        aRep.ReplicationDatabases("RWEBDB_Pub").MergePublications("RWEBDB_Pub").MergeSubscriptions.Add aMergeSub
        
    End With
    
    'aRep.Distributor.DistributionPublishers(1).Name
    
   ' Set aDistSub = New SQLDMO.DistributionSubscription
   ' aDistSub.SubscriptionType = SQLDMOSubscription_Pull
   ' aDistSub.SubscriptionDB = sDatabase
   '
   ' aRep.Distributor.DistributionPublishers(1).DistributionPublications(2).DistributionSubscriptions.Add aDistSub
    
    ShowDatabaseTree
    
    If Not (aMergeSub Is Nothing) Then
        Set aMergeSub = Nothing
    End If
    
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub cmdSubscribePull_Click()
Dim sDatabase As String
Dim aNode As MSComctlLib.Node
Dim aMergePullSub As SQLDMO.MergePullSubscription
Dim aDistSub As SQLDMO.DistributionSubscription
Dim aRegSub As SQLDMO.RegisteredSubscriber
Dim objPubServer As SQLDMO.SQLServer
Dim objRegServer As SQLDMO.RegisteredServer

Dim frmPubConnect As frmPublisher
Dim sPublisher As String
Dim sPublisherLogin As String
Dim sPublisherPassword As String
Dim objJob As SQLDMO.Job

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        ReleaseObject aNode
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) And (aNode.ForeColor <> lSubPullColr) And (aNode.ForeColor <> lJobColr) Then
        If MsgBox("Pull Subscribe Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            ReleaseObject aNode
            Exit Sub
        End If
    Else
        ReleaseObject aNode
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    AddToStatus "--Subscribe Pull--"
    Set frmPubConnect = New frmPublisher
    Screen.MousePointer = vbDefault
    frmPubConnect.sPubLogin = "RWEB_Login"
    frmPubConnect.sPubPass = DEFAULT_USER_PWD   '"power"
    frmPubConnect.Show vbModal, Me
    If frmPubConnect.bPassBack = False Then
        ReleaseObject frmPubConnect
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    DoEvents

    Set aMergePullSub = New SQLDMO.MergePullSubscription
    With aMergePullSub
        '.Name = sDatabase
        
        '.SubscriberType = SQLDMOMergeSubscriber_Anonymous 'SQLDMOMergeSubscriber_Default
        .SubscriberType = SQLDMOMergeSubscriber_Global 'SQLDMOMergeSubscriber_Default
        .SubscriptionType = SQLDMOSubscription_Pull
        .SyncType = SQLDMOSubSync_Auto
        
        sPublisher = frmPubConnect.sPublisher
        sPublisherLogin = frmPubConnect.sPubLogin
        sPublisherPassword = frmPubConnect.sPubPass
        
        .Publisher = sPublisher  '.pu objServer.Name ' "MIKEM"
        .Publication = frmPubConnect.sPublication '"RWEBDB_Pub"
        .PublicationDB = frmPubConnect.sPublicationDB '"RWEBDB_Pub"
        
        .Distributor = frmPubConnect.sDistributor 'objServer.Name ' "MIKEM"
        
        .SubscriberSecurityMode = SQLDMOSecurity_Normal
        .SubscriberLogin = objServer.TrueLogin
        .SubscriberPassword = objServer.Password
        
        .DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        .DistributorSecurity.StandardLogin = frmPubConnect.sDistLogin 'objServer.TrueLogin
        .DistributorSecurity.StandardPassword = frmPubConnect.sDistPass 'objServer.Password
        
        .PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        .PublisherSecurity.StandardLogin = sPublisherLogin 'objServer.TrueLogin
        .PublisherSecurity.StandardPassword = sPublisherPassword 'objServer.Password
        
        .MergeSchedule.FrequencyType = SQLDMOFreq_OneTime
        .Priority = 99

        On Error Resume Next
        aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub
        AddToStatus "--aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub--"
        If Err.Number <> 0 Then
            AddToStatus Error & "-" & Err.Description
        End If
        
AddToStatus "MergePullSub - FTPAddress: " & .FTPAddress
AddToStatus "MergePullSub - FTPLogin: " & .FTPLogin
'AddToStatus "MergePullSub - FTPPassword: " & .FTPPassword
'AddToStatus "MergePullSub - FTPPort: " & .FTPPort
        
        Set objJob = objServer.JobServer.GetJobByID(aMergePullSub.MergeJobID, True)
        objJob.Enabled = False
    End With
    
    
    Set aDistSub = New SQLDMO.DistributionSubscription
    With aDistSub
        .Subscriber = objServer.Name ' "MIKEM"
        .SubscriptionType = SQLDMOSubscription_Anonymous  'SQLDMOSubscription_Pull
        .SubscriptionDB = sDatabase
        'Debug.Print .Name
    End With
    
    On Error Resume Next
    ReleaseObject objPubServer
    Set objPubServer = dmoApp.SQLServers(sPublisher)
    On Error GoTo 0
    
    'aRep.ReplicationDatabases("RWEBDB_Pub").EnableMergeSubscription "MIKEM", sDatabase, "RWEBDB_Pub", SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default
    
    'Set objPubServer = New SQLDMO.SQLServer
    'objPubServer.Connect frmPubConnect.sPublisher, frmPubConnect.sPubLogin, frmPubConnect.sPubPass
    
    'aRep.Distributor.DistributionPublishers("MIKEM").RegisteredSubscribers.Add("RWEBDB_Pub").rDistributionSubscriptions.Add aDistSub
    ReleaseObject aRegSub
    On Error Resume Next
    Set aRegSub = objPubServer.Replication.Publisher.RegisteredSubscribers(objServer.Name)
    On Error GoTo 0
    If (Err.Number <> 0) Or (aRegSub Is Nothing) Then
        Set aRegSub = New SQLDMO.RegisteredSubscriber
        aRegSub.Name = objServer.Name ' "MIKEM"
        
        aRegSub.ReplicationSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        aRegSub.ReplicationSecurity.StandardLogin = objServer.TrueLogin 'sPublisherLogin
        aRegSub.ReplicationSecurity.StandardPassword = objServer.Password 'sPublisherPassword
        '.PublisherSecurity.StandardLogin = sPublisherLogin 'objServer.TrueLogin
        '.PublisherSecurity.StandardPassword = sPublisherPassword 'objServer.Password
    
        On Error Resume Next
        objPubServer.Replication.Publisher.RegisteredSubscribers.Add aRegSub
        AddToStatus "--objPubServer.Replication.Publisher.RegisteredSubscribers.Add aRegSub--"
        If Err.Number <> 0 Then
            AddToStatus Error & "-" & Err.Description
        End If
    End If
    
    'aRep.ReplicationDatabases("RWEBDB_Pub").EnableMergeSubscription objServer.Name, sDatabase, "RWEBDB_Pub", SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default
    AddToStatus "--objPubServer.Replication.ReplicationDatabases(frmPubConnect.sPublicationDB).EnableMergeSubscription objServer.TrueName, sDatabase, frmPubConnect.sPublication, SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default--"
    On Error Resume Next
    objPubServer.Replication.ReplicationDatabases(frmPubConnect.sPublicationDB).EnableMergeSubscription objServer.TrueName, sDatabase, frmPubConnect.sPublication, SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Global, 99
    '?objPubServer.Replication.ReplicationDatabases("RWEB_Rig").MergePullSubscriptions(1).Priority
    If Err.Number <> 0 Then
        AddToStatus Error & "-" & Err.Description
    End If
    
    ShowDatabaseTree
    
    ReleaseObject objRegServer
    ReleaseObject aDistSub
    ReleaseObject aMergePullSub
    ReleaseObject aRegSub
    ReleaseObject objPubServer
    ReleaseObject frmPubConnect
    ReleaseObject aNode
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub cmdUninstallDistributor_Click()

    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    
    
    DoEvents
    If aRep.Distributor.DistributorInstalled = False Then
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    AddToStatus "--Uninstall Distributor--"
    
    If aRep.Distributor.DistributionDatabases.Count > 0 Then
        'aRep.Distributor.DistributionDatabases("RWeb_Dist").AgentsStatus
        On Error Resume Next
        aRep.Publisher.Uninstall
        If Err.Number <> 0 Then
            AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Publisher.Uninstall"
        End If
        'aRep.Distributor.DistributionDatabases("RWeb_Dist").Remove
    End If
    On Error Resume Next
    aRep.Distributor.Uninstall
    If Err.Number <> 0 Then
        AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Distributor.Uninstall"
    End If

    On Error Resume Next
    'aRep.Uninstall False
    aRep.Uninstall True
    If Err.Number <> 0 Then
        AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Uninstall"
    End If
        
    On Error Resume Next
    aRep.Distributor.CleanUpDistributionPublisherByName objServer.TrueName
    If Err.Number <> 0 Then
        AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Distributor.CleanUpDistributionPublisherByName"
    End If
    
    
exit_sub:
    
    Screen.MousePointer = vbDefault
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdUninstallDistributor"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdUninstallDistributor"
    Resume exit_sub
End Sub


Private Sub cmdUnPublishDatabase_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor = lPubColr) Then
        If MsgBox("Un-Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    aRep.ReplicationDatabases(sDatabase).MergePublications.Remove (sDatabase & "_Pub")
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = False
    'aRep.ReplicationDatabases(sDatabase).AllowMergePublication = False
    'aRep.Distributor.DistributionPublishers("MIKEM").DistributionPublications.Remove (sDatabase)
    
    ShowDatabaseTree
    
    'TreeView1.Nodes.Clear
    'For Each aRepDBase In aRep.ReplicationDatabases
    '    Set aNode = TreeView1.Nodes.Add(, , , aRepDBase.Name)
    '    'aRepDBase.AllowMergePublication = False
    '    'aRep.Distributor.DistributionPublishers.Count
    '
    '    If aRepDBase.MergePublications.Count <> 0 Then
    '        If aRepDBase.EnableMergePublishing = True Then
    '            aNode.ForeColor = lPubColr
    '            aNode.Bold = bPubBold
    '        End If
    '    End If
    '    If aRepDBase.MergePullSubscriptions.Count <> 0 Then
    '        aNode.ForeColor = lSubColr
    '        aNode.Bold = bSubBold
    '    End If
    'Next
    
Exit Sub

    Set aGoodPub = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    'Set aDistPub.r = Nothing
    Set aDistPub = New SQLDMO.DistributionPublication
    
    aDistPub.Name = sDatabase
    aDistPub.PublicationDB = sDatabase
    aDistPub.PublicationType = SQLDMOPublication_Merge
    
    'aDistPub.PublicationAttributes
    'aDistPub.VendorName
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    aMergePub.Name = sDatabase
    aMergePub.Description = "Merge publication of RWEBDB_Pub database from Publisher MIKEM."
    aMergePub.Enabled = True
    'aMergePub.PublicationAttributes
    
    'aMergePub.SnapshotMethod =
    Set aMrgArt = New MergeArticle
    aMrgArt.ArticleType = SQLDMORep_TableBased
    aMrgArt.Name = "Contractors Table"
    aMrgArt.SourceObjectName = "Contractors Table"
    aMrgArt.SourceObjectOwner = "dbo"
    aMergePub.MergeArticles.Add aMrgArt
    
    'aMergePub.
    
    'aRep.Distributor.DistributionPublishers(1).DistributionPublications.Add aDistPub
   '
    'Set aArticle = New SQLDMO.DistributionArticle
    'aArticle.Name = "Contractors Table"
    'aArticle.SourceObjectName = "Contractors Table"
    'aArticle.SourceObjectOwner = "dbo"
    'aDistPub.DistributionArticles.Add aArticle
End Sub


Private Sub cmdUnSubscribeDatabase_Click()
Dim sDatabase As String
Dim aNode As MSComctlLib.Node
Dim sSubName As String
Dim sPubName As String
Dim objPubServer As SQLDMO.SQLServer
Dim sPubDB As String
Dim sPublicationName As String
Dim sLogin As String
Dim sPassword As String

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        ReleaseObject aNode
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor = lSubColr) Or (aNode.ForeColor = lSubPullColr) Then
        If MsgBox("Un-Subscribe Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            ReleaseObject aNode
            Exit Sub
        End If
    Else
        ReleaseObject aNode
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    'aRep.ReplicationDatabases(sDatabase).MergePublications.Remove (sDatabase)
    sSubName = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).Name
    sPubDB = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).PublicationDB
    sPubName = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).Publisher
    sPublicationName = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).Publication
    sLogin = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).PublisherSecurity.StandardLogin
    sPassword = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).PublisherSecurity.StandardPassword
    
    aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Remove 1
    
    'aRep.ReplicationDatabases(sPubName).DisableMergeSubscription sSubName, sDatabase, sPubName
    
    'aRep.ReplicationDatabases(sPubName).DisableMergeSubscription "MIKEM", sDatabase, sPubName
    Set objPubServer = New SQLDMO.SQLServer
    Set objPubServer = Nothing
    Set objPubServer = dmoApp.SQLServers(sPubDB)
    'objPubServer.Connect sPubName, "sa"
    If Not (objPubServer Is Nothing) Then
        objPubServer.Replication.ReplicationDatabases(sPubDB).DisableMergeSubscription objServer.Name, sDatabase, sPublicationName
        'aRep.ReplicationDatabases(sPubDB).DisableMergeSubscription objServer.Name, sDatabase, sPublicationName
    End If
show_databases:
    ShowDatabaseTree
    
    
exit_sub:
    ReleaseObject aNode
    ReleaseObject objPubServer
    Screen.MousePointer = vbDefault
    Exit Sub


err_handler:
    If Err.Number = &H800436E7 Then
        Resume show_databases
    End If
    
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdUnSubscribeDatabase"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdUnSubscribeDatabase"
    Resume Next
    Resume exit_sub
End Sub


Private Sub cmdViewJob_Click()
Dim aNode As MSComctlLib.Node
Dim sJobID As String
Dim frmJob As frmJobs

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        ReleaseObject aNode
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    If (aNode.ForeColor <> lJobColr) Then
        ReleaseObject aNode
        Exit Sub
    End If
        
    sJobID = aNode.key
        
    Set frmJob = New frmJobs
    frmJob.sJobID = sJobID
    frmJob.Show vbModal, Me
    
exit_sub:
    ReleaseObject frmJob
    ReleaseObject aNode
        
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdViewJob_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdViewJob_Click"
    Resume exit_sub
            
End Sub


Private Sub cmdWorkDir_Click()
Dim sWorkDir As String

    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    
    
    DoEvents
    If aRep.Distributor.DistributorInstalled = False Then
      Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    AddToStatus "--Change Working Directory--"
    
    sWorkDir = aRep.Distributor.DistributionPublishers(1).DistributionWorkingDirectory
    
    sWorkDir = InputBox("Working Directory", "Set Publishing Working Directory", sWorkDir)

    If sWorkDir <> "" Then
        aRep.Distributor.DistributionPublishers(1).BeginAlter
        aRep.Distributor.DistributionPublishers(1).DistributionWorkingDirectory = sWorkDir
        aRep.Distributor.DistributionPublishers(1).DoAlter
    End If

exit_sub:
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdWorkDir_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdWorkDir_Click"
    Resume exit_sub
    
End Sub


Private Sub Command1_Click()
Dim sTable As String
Dim sOwner As String
Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMrgArticles As SQLDMO.MergeArticles
'Dim aRepTable As ReplicationTable
Dim sPublication As String
Dim aNode As MSComctlLib.Node
Dim objRepTables As SQLDMO.ReplicationTables
Dim objRepTable As SQLDMO.ReplicationTable
Dim sDatabase As String
Dim objMergeFilter As SQLDMO.MergeSubsetFilter

    
    If aRep.Distributor.DistributorInstalled <> True Then
        MsgBox "Distributer is not installed"
        Exit Sub
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    If aNode.Text <> "Tables" Then
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    
    If (aNode.Parent.ForeColor <> lPubColr) Then
        MsgBox "Database '" & aNode.Parent.Text & "' has not been published"
        If Not (aNode Is Nothing) Then
            Set aNode = Nothing
        End If
        Exit Sub
    End If
    'sDatabase = aNode.Text
    
    sDatabase = aNode.Parent.Text  'TreeView1.SelectedItem.Text
    sPublication = sDatabase & "_Pub"
    
    
    If MsgBox("Publish all tables?", vbQuestion + vbYesNo) = vbNo Then
        Exit Sub
    End If


    Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).MergeArticles
    Set objRepTables = aRep.ReplicationDatabases(sDatabase).ReplicationTables
    
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).BeginAlter
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).Enabled = False
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).DoAlter
    
    For Each objRepTable In objRepTables
        
        sOwner = objRepTable.Owner
        sTable = objRepTable.Name
    
        Set objMrgArticle = Nothing
    
        Me.MousePointer = vbHourglass
    
        On Error Resume Next
        Err.Clear
        AddToStatus "--Publish Article " & "[" & sTable & "]" & "--"
        Set objMrgArticle = objMrgArticles(sTable)
        If Err <> 0 And Err <> &H80045510 Then
            ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
            AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
        Else
            If (objMrgArticle Is Nothing) Then
            
                'Publish Replication Table
                Set objMrgArticle = New SQLDMO.MergeArticle
                Set objMergeFilter = Nothing
                
                With objMrgArticle
                    .Name = sTable
                    .ArticleType = SQLDMORep_TableBased
                    .SourceObjectName = sTable
                    .SourceObjectOwner = sOwner
                    .PreCreationMethod = SQLDMOPreArt_DropTable 'SQLDMOPreArt_None
                    
                    If sTable = "Well_Table" Then
                        .SubsetFilterClause = "Seq IN ('75F83C52-39DB-428A-8D74-41F504F25B3F')"
                    End If
                    
                    .ColumnTracking = True
                            
                    Err.Clear
                    objMrgArticles.Add objMrgArticle
                    If Err <> 0 Then 'And Err <> &H80045510 Then
                        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
                        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
                    End If
                
                
                End With
            End If
        End If
    
        ListView1.ListItems(sTable).Icon = "imgTableShared"
        ListView1.ListItems(sTable).SmallIcon = "imgTableShared"
        
        Me.MousePointer = vbDefault
    Next
    
''''''''''''''''''''''''''''''''''''''''
    
    'Set up the filtering
    '=====================
                    
    'Dependencies of Well_Table
    
    'tblSideTrack
    AddMergeFilter objMrgArticles, "tblSideTrack", "Well_Table", "Seq", "WellID"
    'Well_Diary_Table
    AddMergeFilter objMrgArticles, "Well_Diary_Table", "Well_Table", "Seq", "WellID"
    'People
    AddMergeFilter objMrgArticles, "People", "Well_Table", "Seq", "WellID"

    'Dependencies of tblSidetrack
    '=============================
    
    'tblMLGasData
    AddMergeFilter objMrgArticles, "tblMLGasData", "tblSidetrack", "HoleID", "HoleID"
    'tblMLData
    AddMergeFilter objMrgArticles, "tblMLData", "tblSidetrack", "HoleID", "HoleID"
    'Wireline_Header_Table
    AddMergeFilter objMrgArticles, "Wireline_Header_Table", "tblSidetrack", "HoleID", "HoleID"
    'Well_Targets_Table
    AddMergeFilter objMrgArticles, "Well_Targets_Table", "tblSidetrack", "HoleID", "HoleID"
    'Well_Partner_Table
    AddMergeFilter objMrgArticles, "Well_Partner_Table", "tblSidetrack", "HoleID", "HoleID"
    'Well_Formation_Tops_Table
    AddMergeFilter objMrgArticles, "Well_Formation_Tops_Table", "tblSidetrack", "HoleID", "HoleID"
    'Well_Casing_Table
    AddMergeFilter objMrgArticles, "Well_Casing_Table", "tblSidetrack", "HoleID", "HoleID"
    'Well_Abandonment_Plug_Table
    AddMergeFilter objMrgArticles, "Well_Abandonment_Plug_Table", "tblSidetrack", "HoleID", "HoleID"
    'Survey_Header_File
    AddMergeFilter objMrgArticles, "Survey_Header_File", "tblSidetrack", "HoleID", "HoleID"
    'Morning_Report_Table
    AddMergeFilter objMrgArticles, "Morning_Report_Table", "tblSidetrack", "HoleID", "HoleID"
    'Cuttings_Description_Header_Table
    AddMergeFilter objMrgArticles, "Cuttings_Description_Header_Table", "tblSidetrack", "HoleID", "HoleID"
    'Contractors_Table
    AddMergeFilter objMrgArticles, "Contractors_Table", "tblSidetrack", "HoleID", "HoleID"
                    
''''''''''''''''''''''''''''''''''''''''

do_me:
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).BeginAlter
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).Enabled = True
    aRep.ReplicationDatabases(sDatabase).MergePublications(sPublication).DoAlter
    
    'Set aRep = Nothing
    'Set aRep = aSQLSvr.Replication
    
    'Refresh list
    '=============
    'List2.Clear
    'For Each aMrgArticle In aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).MergeArticles
    '    List2.AddItem aMrgArticle.Name
    'Next
    'ListView1.SelectedItem.Icon = "imgTableShared"


'Dim iVar As Integer
'Dim sTable As String
'Dim sOwner As String
'Dim Qry As QueryResults

'    Exit Sub
'
'    'set dmo = new SQLDMO.
'    Set dmoApp = New SQLDMO.Application
'    Debug.Print "Server Count " & dmoApp.SQLServers.Count
'    'set dmoSvrs=dmoApp.SQLServers(0).c
'    'For Each dmoSvr In dmoApp.SQLServers
'
'    'Next
'    Set aSvr = dmoApp.ServerGroups(1).RegisteredServers(2)
'    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
'
'    Set asvr2 = New SQLServer'
'
'    asvr2.Connect "MIKEM", "sa", "sa"
'    Set aRep = asvr2.Replication'
'
''    Set aMrg = New MergeArticle
'
''    Print aMrg.Description
''    Set aMrg = Nothing
''    Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles("Core Chips Table")
'
'    Set Qry = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSnapshotAgentView
'
'    'Publish Replication Tables
'    For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
'
'        sTable = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Name
'        sOwner = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Owner 'dbo
'
'        Set aMrg = Nothing
'        On Error Resume Next
'        Err.Clear
'        Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles(sTable)
'        If Err <> 0 And Err <> &H80045510 Then
'            MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
'        Else
'            If (aMrg Is Nothing) Then
'                Set aMrg = New SQLDMO.MergeArticle
'                aMrg.Name = sTable
'                aMrg.ArticleType = SQLDMORep_TableBased
'                aMrg.SourceObjectName = sTable
'                aMrg.SourceObjectOwner = sOwner
'
'                aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg
'            End If
'        End If
'    Next iVar
'
''    aMrg.Name = "Core Chips Table"
''    aMrg.SourceObjectName = "Core Chips Table"
''    'aMrg.SnapshotObjectName = "Core Chips Table"
''    aMrg.ArticleType = SQLDMORep_TableBased
''    aMrg.SourceObjectOwner = "dbo"
''    aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg'
'
exit_sub:
    Me.MousePointer = vbDefault
    Exit Sub

err_handler:
    MsgBox Err.Description
    Resume exit_sub

End Sub


Private Sub AddMergeFilter(objMrgArticles As SQLDMO.MergeArticles, ByVal sArticleName As String, ByVal sFilterArticle As String, ByVal sFiltArtJoin As String, ByVal sArtJoin As String)
Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMergeFilter As SQLDMO.MergeSubsetFilter
Dim sMergeFilterName As String

    sMergeFilterName = sArticleName & "_" & sFilterArticle '"tblSideTrack_Well_Table"
    
    ReleaseObject objMrgArticle
    ReleaseObject objMergeFilter
    
    On Error Resume Next
    Set objMrgArticle = objMrgArticles(sFilterArticle)
    If (objMrgArticle Is Nothing) Then
        GoTo exit_sub
    End If
    
    ReleaseObject objMrgArticle
    Set objMrgArticle = objMrgArticles(sArticleName) '"tblSideTrack")
    If Not (objMrgArticle Is Nothing) Then
        Set objMergeFilter = objMrgArticle.MergeSubsetFilters(sMergeFilterName)
        If (objMergeFilter Is Nothing) Then
            Set objMergeFilter = New SQLDMO.MergeSubsetFilter
            objMergeFilter.Name = sMergeFilterName
            objMergeFilter.JoinArticleName = sFilterArticle '"Well_Table"
            objMergeFilter.JoinFilterClause = sFilterArticle & "." & sFiltArtJoin & " = " & sArticleName & "." & sArtJoin   '"Well_Table.Seq = tblSideTrack.WellID"
            
            Err.Clear
            objMrgArticle.BeginAlter
            objMrgArticle.MergeSubsetFilters.Add objMergeFilter
            If Err <> 0 Then 'And Err <> &H80045510 Then
                ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
                AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
            End If
            
            objMrgArticle.DoAlter
        End If
    End If

exit_sub:
    ReleaseObject objMergeFilter
    ReleaseObject objMrgArticle
End Sub


Private Function RemoveMergeFilter(objMrgArticles As SQLDMO.MergeArticles, ByVal sArticleName As String, ByVal sFilterArticle As String) As Boolean
Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMergeFilter As SQLDMO.MergeSubsetFilter
Dim sMergeFilterName As String

Exit Function

    sMergeFilterName = sArticleName & "_" & sFilterArticle '"tblSideTrack_Well_Table"
    
    ReleaseObject objMrgArticle
    ReleaseObject objMergeFilter
    
    On Error Resume Next
    Set objMrgArticle = objMrgArticles(sFilterArticle)
    If (objMrgArticle Is Nothing) Then
        GoTo exit_sub
    End If
    
    ReleaseObject objMrgArticle
    Set objMrgArticle = objMrgArticles(sArticleName) '"tblSideTrack")
    If Not (objMrgArticle Is Nothing) Then
        Set objMergeFilter = objMrgArticle.MergeSubsetFilters(sMergeFilterName)
        If Not (objMergeFilter Is Nothing) Then
            'Set objMergeFilter = New SQLDMO.MergeSubsetFilter
            'objMergeFilter.Name = sMergeFilterName
            'objMergeFilter.JoinArticleName = sFilterArticle '"Well_Table"
            'objMergeFilter.JoinFilterClause = sFilterArticle & "." & sFiltArtJoin & " = " & sArticleName & "." & sArtJoin   '"Well_Table.Seq = tblSideTrack.WellID"
            
            Err.Clear
            
            objMrgArticle.BeginAlter
            objMrgArticle.MergeSubsetFilters(sMergeFilterName).Remove
            
            If Err <> 0 Then 'And Err <> &H80045510 Then
                ErrorMessage Err.Number, Err.Description, Me.Name & ".RemoveMergeFilter"
                AddToStatusErr Err.Number, Err.Description, Me.Name & ".RemoveMergeFilter"
               objMrgArticle.CancelAlter
            Else
               RemoveMergeFilter = True
               objMrgArticle.DoAlter
            End If
            
        End If
    End If

exit_sub:
    ReleaseObject objMergeFilter
    ReleaseObject objMrgArticle
End Function


Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    'ARS-20120702 undocumennted feature
    Dim aNode As MSComctlLib.Node
    Set aNode = TreeView1.SelectedItem
    
    If KeyCode = vbKeyF5 Then
        
        ShowDatabaseTree
        If Not aNode Is Nothing Then
            TreeView1.Nodes.Item(aNode.key).Selected = True
        End If
        
    End If
End Sub


Private Sub Form_Load()
'Dim iVar As Integer
'Dim sTable As String
'Dim sOwner As String
'Dim Qry As QueryResults
'Dim aRepTable As ReplicationTable
'Dim aMrgArticle As MergeArticle
Dim sVersion As String
Dim style As Long
Dim hHeader As Long

'Gue keren!
Dim rsX As New ADODB.Recordset
Dim conX As New ADODB.Connection
conX.ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=" & objServer.Name & ";User ID=" & objServer.Login & ";Password=" & objServer.Password & ";Initial Catalog=master;Data Provider=SQLOLEDB"
conX.Open
rsX.Open "SELECT SERVERPROPERTY('productversion'), SERVERPROPERTY ('productlevel'), SERVERPROPERTY ('edition')", conX, adOpenStatic, adLockReadOnly, adCmdText
If rsX.State <> adStateClosed Then
  If Not rsX.EOF Then
    ServerDBVersion = rsX.Fields(0) & " " & rsX.Fields(1) & " " & rsX.Fields(2)
  End If
End If
conX.Close

Set rsX = Nothing
Set conX = Nothing

Const DEFAULT_CAPTION As String = "R-WEB Replication Manager"

Caption = DEFAULT_CAPTION & "  (Version: " & App.Major & "." & App.Minor & "." & App.Revision & ")"


    'Me.Width = Screen.Width
    
    picButtons.BorderStyle = 0
    
    vwDatabase = lvwIcon
    vwTable = lvwReport
    vwView = lvwReport
    vwStoredProc = lvwReport
    vwUser = lvwReport
    vwRole = lvwReport
    vwRule = lvwReport
    vwDefault = lvwReport

    TreeView1.Left = 0

    TreeView1.ImageList = imgServer
    TreeView1.HideSelection = False
    TreeView1.LabelEdit = lvwManual

    bPubBold = True
    lPubColr = &HC0& '&H80              'Red
    
    bSubBold = True
    lSubColr = &H8000& '&HC000&         'Green

    bSubPullBold = True
    lSubPullColr = &H8080& '&H0000C0C0& 'Yellow

    bJobBold = False
    lJobColr = &HFF0000                 'Blue

    Show
    DoEvents
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
    'set dmo = new SQLDMO.
'    Set dmoApp = New SQLDMO.Application
    'set dmoSvrs=dmoApp.SQLServers(0).c
    'For Each dmoSvr In dmoApp.SQLServers
        
    'Next
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("STENSRV2")
'    Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("MIKEM")
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("DAVIDFJ")
    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
    
'    Set aSQLSvr = New SQLServer

'    aSQLSvr.Connect aSvr.Name, "sa", "sa"
    
    'Setup ListView
    '===============
    ListView1.SmallIcons = imgServer
    ListView1.Icons = imgServer32
    'ListView1.ColumnHeaderIcons = imgSort
    ListView1.Sorted = True
    ListView1.View = lvwReport
    ListView1.FullRowSelect = True
    ListView1.HideSelection = False
    ListView1.LabelEdit = lvwManual
    ListView1.LabelWrap = False 'True
    
    ListView1.FlatScrollBar = False 'True
    ListView1.Appearance = cc3D     'ccFlat
    'ListView1.HoverSelection = True

    'get the handle to the listview header
    hHeader = SendMessage(ListView1.hWnd, LVM_GETHEADER, 0, ByVal 0&)
    
    'get the current style attributes for the header
    style = GetWindowLong(hHeader, GWL_STYLE)
    
    style = style Or HDS_BUTTONS  'Regular buttons
    'style = style And Not (HDS_BUTTONS)  'Flat column header buttons
    
    'set the new style and redraw the listview
    If style Then
        Call SetWindowLong(hHeader, GWL_STYLE, style)
        Call SetWindowPos(ListView1.hWnd, Me.hWnd, 0, 0, 0, 0, SWP_FLAGS)
    End If


    'SetTVBackColour GetTVBackColour
    'TreeView1.Refresh
    
    
    
    With objServer
        lblConnection.Caption = .Name
        lblConnection.ToolTipText = "Version - " & .VersionMajor & "." & .VersionMinor
        sVersion = .VersionString
        sVersion = Replace(sVersion, vbTab, "")
        sVersion = Replace(sVersion, vbLf, vbCrLf)
    End With
    ShowServerInfo
    txtServer.Text = sVersion
    DoEvents
    
    Set aRep = objServer.Replication


    ShowDatabaseTree
    
    Screen.MousePointer = vbDefault
    
End Sub

Private Sub ShowServerInfo()
    Dim RootName As String
    
    If (ServerDBVersion = "") Then
      RootName = objServer.Name
    Else
      RootName = objServer.Name & " (" & ServerDBVersion & ")"
    End If
    
    sbrReplicate.Panels("Server").Text = RootName
    
End Sub

Private Sub ShowReplicationTree()
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim aMrgSub As SQLDMO.MergeSubscription
Dim sPub As String
Dim sSub As String
Dim lOldMousePointer As Long
Dim objJob As SQLDMO.Job
Dim sAgentKey As String
Dim sAgentCatKey As String
Dim sJobKey As String
Dim sReplRoot As String
Dim objDistPublisher As SQLDMO.DistributionPublisher
Dim objDistPublication As SQLDMO.DistributionPublication
Dim sPublishRoot As String
Dim sPublicationRoot As String

'    'ARS-20130203
    On Error Resume Next

    lOldMousePointer = Screen.MousePointer

    Screen.MousePointer = vbHourglass

    objServer.JobServer.Refresh
    objServer.JobServer.Jobs.Refresh True
    objServer.Replication.Distributor.Refresh
    objServer.Replication.Distributor.DistributionPublishers.Refresh True
    
    sReplRoot = "ReplRoot-" & objServer.TrueName
    Set aNode = TreeView1.Nodes.Add("ServerRoot-" & objServer.TrueName, tvwChild, sReplRoot, "Replication", "imgReplicationMonitor")

    sAgentKey = "REPL-Agents"
    
    On Error Resume Next
    TreeView1.Nodes.Remove sAgentKey
    On Error GoTo 0
    
    '    'ARS-20130203
    On Error Resume Next
    
    Set aNode = TreeView1.Nodes.Add(sReplRoot, tvwChild, "REPL-Publishers", "Publishers", "imgCloseFolder")
    aNode.ExpandedImage = "imgOpenFolder"
    For Each objDistPublisher In objServer.Replication.Distributor.DistributionPublishers
        sPublishRoot = "REPL-Publisher-" & objDistPublisher.Name
        Set aNode = TreeView1.Nodes.Add("REPL-Publishers", tvwChild, sPublishRoot, objDistPublisher.Name, "imgPublisher")
        
        For Each objDistPublication In objDistPublisher.DistributionPublications
            If objDistPublication.PublicationType = SQLDMOPublication_Merge Then
                sPublicationRoot = sPublishRoot & "-Publication-" & objDistPublication.Name
                Set aNode = TreeView1.Nodes.Add(sPublishRoot, tvwChild, sPublicationRoot, objDistPublication.Name & ":" & objDistPublication.PublicationDB, "imgPublication")
            End If
        Next
    Next
    
    Set aNode = TreeView1.Nodes.Add(sReplRoot, tvwChild, sAgentKey, "Agents", "imgCloseFolder")
    aNode.ExpandedImage = "imgOpenFolder"
    aNode.ForeColor = lJobColr
    aNode.Bold = bJobBold
    aNode.Expanded = True

    For Each objJob In objServer.JobServer.Jobs
        If Left(objJob.Category, 5) = "REPL-" Then
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            sJobKey = objJob.JobID
            sAgentCatKey = Mid(objJob.Category, 6)
            
            Select Case UCase(sAgentCatKey)
                Case "MERGE"
                    sAgentCatKey = "Merge Agents"
                Case "SNAPSHOT"
                    sAgentCatKey = "Snapshot Agents"
                Case Else
                    sAgentCatKey = "Miscellaneous Agents"
            End Select
            
            'Get category
            On Error Resume Next
            Set aNode = TreeView1.Nodes(sAgentCatKey)
            On Error GoTo 0
            If (Err.Number <> 0) Or (aNode Is Nothing) Then
                'Not there so put add it
                Set aNode = TreeView1.Nodes.Add(sAgentKey, tvwChild, sAgentCatKey, sAgentCatKey, "imgCloseFolder")
                aNode.ExpandedImage = "imgOpenFolder"
                aNode.ForeColor = lJobColr
                aNode.Bold = bJobBold
            End If
            
            If Not (aNode Is Nothing) Then
                Set aNode = Nothing
            End If
            Set aNode = TreeView1.Nodes.Add(sAgentCatKey, tvwChild, objJob.JobID, objJob.Name)
            
            Select Case sAgentCatKey
                Case "Merge Agents"
                    aNode.Image = "imgSubscriptionAgent"
                Case "Snapshot Agents"
                    aNode.Image = "imgSnapshotAgent"
                Case Else
                    aNode.Image = "imgSubscriptionAgent"
            End Select
            
            'Set aNode = TreeView1.Nodes.Add(, , objJob.JobID, objJob.Category & "-" & objJob.Name)
            aNode.ForeColor = lJobColr
            aNode.Bold = bJobBold
        Else
            Set aNode = TreeView1.Nodes.Add("ServerRoot-" & objServer.TrueName, tvwChild, objJob.JobID, objJob.Category & "-" & objJob.Name)
            aNode.ForeColor = lJobColr
            aNode.Bold = bJobBold
        End If
    Next

    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If

    Screen.MousePointer = lOldMousePointer
End Sub


Private Sub ShowDatabaseTree()
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase2
Dim sPub As String
Dim sSub As String
Dim lOldMousePointer As Long
Dim sAgentKey As String
Dim sAgentCatKey As String
Dim sJobKey As String
Dim objDatabase As SQLDMO.Database
Dim sRootKey As String
Dim sDatabaseRootKey As String
Dim objDatabases As SQLDMO.Databases

'    'ARS-20130203
    On Error Resume Next

    lOldMousePointer = Screen.MousePointer

    Screen.MousePointer = vbHourglass

    TreeView1.Nodes.Clear
    
    'objServer.Databases.Refresh True
    
    'objServer.JobServer.Refresh
    
    aRep.ReplicationDatabases.Refresh
    aRep.Distributor.Refresh
    aRep.Publisher.RegisteredSubscribers.Refresh
    
    sRootKey = "ServerRoot-" & objServer.TrueName
    Set aNode = TreeView1.Nodes.Add(, , sRootKey, objServer.TrueName, "imgServer")
    aNode.Expanded = True
    
    sDatabaseRootKey = "DatabaseRoot"
    'Set aNode = TreeView1.Nodes.Add(sRootKey, tvwChild, sDatabaseRootKey, "Databases", "imgCloseFolder", "imgOpenFolder")
    Set aNode = TreeView1.Nodes.Add(sRootKey, tvwChild, sDatabaseRootKey, "Databases", "imgCloseFolder")
    aNode.ExpandedImage = "imgOpenFolder"
    aNode.Expanded = True
    
    'For Each aRepDBase In aRep.ReplicationDatabases
    '    aRepDBase.RefreshChildren
    '
    '    sPub = aRepDBase.Name
    '    Set aNode = TreeView1.Nodes.Add("Root-" & objServer.TrueName, tvwChild, sPub, sPub)
    '    aNode.Expanded = True
    '
    '    If aRepDBase.MergePublications.Count <> 0 Then
    '        If aRepDBase.EnableMergePublishing = True Then
    '            aNode.ForeColor = lPubColr
    '            aNode.Bold = bPubBold
    '        End If
    '
    '        For Each aMrgSub In aRepDBase.MergePublications(sPub).MergeSubscriptions
    '            sSub = aMrgSub.SubscriptionDB
    '            Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, sPub & "/" & sSub, sSub)
    '            aNode.ForeColor = lSubColr
    '            aNode.Bold = bSubBold
    '            'aNode.Expanded = True
    '        Next
    '
    '    End If
    '
    '    If aRepDBase.MergePullSubscriptions.Count <> 0 Then
    '        aNode.ForeColor = lSubPullColr
    '        aNode.Bold = bSubPullBold
    '    End If
    '    DoEvents
    'Next
    
    Dim strDBImage As String
    Set objDatabases = objServer.Databases
    For Each objDatabase In objDatabases
    '    aRepDBase.RefreshChildren
    '
      If Not objDatabase.SystemObject Then 'Or (UCase(objDatabase.Name) = "RWEB_DIST") Or (objDatabase.Name = "master") Or (objDatabase.Name = "msdb") Then  'And UCase(objDatabase.Name) <> "PUBS" And UCase(objDatabase.Name) <> "NORTHWIND" Then
         sPub = objDatabase.Name
         
        strDBImage = GetDatabaseImageKey(objDatabase)
        
        Set aNode = TreeView1.Nodes.Add(sDatabaseRootKey, tvwChild, sPub, sPub, strDBImage)
        aNode.Tag = "Database"
         'aNode.Expanded = True
             
         On Error Resume Next
         If Not (aRepDBase Is Nothing) Then Set aRepDBase = Nothing
         
         Set aRepDBase = aRep.ReplicationDatabases(sPub)
         If Not (aRepDBase Is Nothing) Then
            On Error GoTo 0
            If aRepDBase.EnableMergePublishing = True Then
               aNode.ForeColor = lPubColr
               aNode.Bold = bPubBold
               aNode.Image = "imgDatabaseShared"
            Else
              If aRepDBase.MergePullSubscriptions.Count <> 0 Then
                aNode.ForeColor = lSubPullColr
                aNode.Bold = bSubPullBold
              End If
            End If
         End If
         On Error GoTo 0
          
         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "TABLES-" & sPub, "Tables", "imgTable")
         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "VIEWS-" & sPub, "Views", "imgView")
         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "STOREDPROC-" & sPub, "Stored Procedures", "imgStoredProc")
'         'HIDE BECAUSE IN COMPATIBLE WITH 2005 (90) UNTUK SQL 2014 Ke Atas (Not Support untuk Users)
'         'YFC 20211004
'         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "USERS-" & sPub, "Users", "imgUser")
'         'YFC 20211004
         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "ROLES-" & sPub, "Roles", "imgRole")
         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "RULES-" & sPub, "Rules", "imgRule")
         Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, "DEFAULTS-" & sPub, "Defaults", "imgDefault")
      
      '        If aRepDBase.EnableMergePublishing = True Then
      '            aNode.ForeColor = lPubColr
      '            aNode.Bold = bPubBold
      '        End If
          
      '
      '    If aRepDBase.MergePublications.Count <> 0 Then
      '        If aRepDBase.EnableMergePublishing = True Then
      '            aNode.ForeColor = lPubColr
      '            aNode.Bold = bPubBold
      '        End If
      '
      '        For Each aMrgSub In aRepDBase.MergePublications(sPub).MergeSubscriptions
      '            sSub = aMrgSub.SubscriptionDB
      '            Set aNode = TreeView1.Nodes.Add(sPub, tvwChild, sPub & "/" & sSub, sSub)
      '            aNode.ForeColor = lSubColr
      '            aNode.Bold = bSubBold
      '            'aNode.Expanded = True
      '        Next
      '
      '    End If
      '
      '    If aRepDBase.MergePullSubscriptions.Count <> 0 Then
      '        aNode.ForeColor = lSubPullColr
      '        aNode.Bold = bSubPullBold
      '    End If
         DoEvents
      End If
   Next

    ShowReplicationTree

    ReleaseObject objDatabase
    ReleaseObject aRepDBase
    ReleaseObject aNode
    ReleaseObject objDatabases
    
    Screen.MousePointer = lOldMousePointer

End Sub

Private Function GetDatabaseImageKey(ByRef Database As SQLDMO.Database) As String

    GetDatabaseImageKey = "imgDatabase"
    
'        If IsRWEBDatabase(objDatabase) Then
'          If IsObsolete(objDatabase) Then
'              strDBImage = "imgDBObsolete"
'          Else
'              strDBImage = "imgDatabase"
'          End If
'        Else
'          strDBImage = "imgDBNonRWeb"
'        End If
        
End Function

Private Sub Form_Resize()
    On Error Resume Next
    
    If Me.WindowState = vbMinimized Then
        Exit Sub
    End If
    
    If Me.Width < 9000 Then
        Me.Width = 9000
    End If
    
    SizeControls imgSplitter.Left
    txtStatus.Left = TreeView1.Left
    txtStatus.Width = Me.ScaleWidth - txtStatus.Left
End Sub


Private Sub Form_Unload(Cancel As Integer)
        
    Timer1.Enabled = False
    
    On Error Resume Next
    ReleaseObject aRep
    
    If Not (objServer Is Nothing) Then
        On Error Resume Next
        objServer.Disconnect
        objServer.Close
    End If
    ReleaseObject objServer

    If Not (dmoApp Is Nothing) Then
        dmoApp.Quit
    End If
    ReleaseObject dmoApp
    
    'End
End Sub


Private Sub ListView1_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
Dim i As Long
Static sOrder
'    ListView1.SortOrder = lvwAscending 'ColumnHeader.SubItemIndex
'    'ListView1.Sorted = True
'    ListView1.SortKey = 1
    
'    ListView1.SortKey = ColumnHeader.Index - 1
'    If ListView1.SortOrder = lvwAscending Then
'        ListView1.SortOrder = lvwDescending
'    Else
'        ListView1.SortOrder = lvwAscending
'    End If
'    ListView1.Sorted = True
    
    sOrder = Not sOrder
   
    'Use default sorting to sort the items in the list
    ListView1.SortKey = ColumnHeader.Index - 1
    ListView1.SortOrder = Abs(sOrder)
    ListView1.Sorted = True
   
    'clear the image from the headers not
    'currently selected, and update the
    'header clicked
    For i = 0 To ListView1.ColumnHeaders.Count - 1
      
        'if this is the index of the header clicked
        If i = ListView1.SortKey Then
      
            'ShowHeaderIcon colNo, imgIndex, showFlag
            ShowHeaderIcon ListView1.SortKey, ListView1.SortOrder, True
                           
        Else
            ShowHeaderIcon i, 0, False
        End If
    Next
       
End Sub


Private Sub ListView1_DblClick()
Dim objQueryResults As SQLDMO.QueryResults
Dim sPublisher As String
Dim sAgentName As String
Dim sSubscription As String
Dim sPublication As String

    'Merge
    If UCase(TreeView1.SelectedItem.key) = "MERGE AGENTS" Then
        If ListView1.SelectedItem.key <> "" Then
            sPublisher = ListView1.SelectedItem.SubItems(1)
            sAgentName = ListView1.SelectedItem.key
            sPublication = ListView1.SelectedItem.Text
            sSubscription = ListView1.SelectedItem.SubItems(2)
            
            Load AgentHistory
            With AgentHistory
                .sPublisher = sPublisher
                .sAgentName = sAgentName
                .sPublication = sPublication
                .sSubscription = sSubscription
                
                .ShowMergeAgent
                
                .Show vbModal, Me
            End With
        End If
    End If

    'Snapshot
    If UCase(TreeView1.SelectedItem.key) = "SNAPSHOT AGENTS" Then
        If ListView1.SelectedItem.key <> "" Then
            sPublisher = ListView1.SelectedItem.SubItems(1)
            sAgentName = ListView1.SelectedItem.key
            sPublication = ListView1.SelectedItem.Text
            'sSubscription = ListView1.SelectedItem.SubItems(2)
            
            Load AgentHistory
            With AgentHistory
                .sPublisher = sPublisher
                .sAgentName = sAgentName
                .sPublication = sPublication
                '.sSubscription = sSubscription
                
                .ShowSnapshotAgent
                
                .Show vbModal, Me
            End With
        End If
    End If

End Sub


'Private Function SQLMerge1_Status(ByVal Message As String, ByVal Percent As Long) As SQLMERGXLib.STATUS_RETURN_CODE
'AddToStatus "MRG: " & Percent & " : " & Message
'ProgressBar1.Value = Percent
'End Function


Private Sub Timer1_Timer()
    Timer1.Enabled = False
End Sub

Private Sub tlbMain_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    On Error GoTo ErrorHandler
    
    Select Case Button.key
        Case TOOLBAR_KEY_NEW_DB:
            cmdCreateDatabase_Click
        Case TOOLBAR_KEY_PUBLISH_DB:
            cmdRWEBPublication_Click
        Case TOOLBAR_KEY_SUBSCRIBE:
            cmdRWEBSubscription_Click
        Case TOOLBAR_KEY_BACKUP:
            cmdBackup_Click
        Case TOOLBAR_KEY_RESTORE:
            cmdRestore_Click
        Case TOOLBAR_KEY_SCHEDULED_BACKUP:
            btnScheduleBackup_Click
        Case TOOLBAR_KEY_VIEW_JOB:
            cmdViewJob_Click
        Case TOOLBAR_KEY_EXECUTE_JOB:
            cmdExecuteJob_Click
        Case TOOLBAR_KEY_CLEAR_JOB:
            cmdClearJob_Click
        Case TOOLBAR_KEY_UPGRADE_DB:
            UpgradeDatabase
    End Select
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation
    modMain.AddToStatusErr Err.Number, Err.Description, Err.Source
    
End Sub

Private Sub UpgradeDatabase()
    
    'Get selected database
    Dim objDB As SQLDMO.Database
    Set objDB = GetSelectedDatabase()
    
    'Get confirmation from user
    If vbYes <> MsgBox("Do you want to upgrade database " + objDB.Name + "?" & vbCrLf & vbCrLf & "Note: it is recommended to synchronize and backup database first." & vbCrLf, vbYesNo) Then
        Exit Sub
    End If
    
    'Do upgrade
    MousePointer = vbHourglass
    DBUpdate.UpgradeDatabase objServer, objDB
    
    If (Err.Number = 0) Then
      'Make message (use different message for published database)
      Dim strMsg As String
      strMsg = "Upgrade for database " + objDB.Name + " completed successfully."
      If DMOHelper.IsReplicatedDatabase(objServer, objDB) Then
        Dim objReplDB As SQLDMO.ReplicationDatabase2
        Set objReplDB = DMOHelper.GetReplicationDatabase2(objServer, objDB.Name)
        If objReplDB.MergePublications.Count <> 0 Then
            strMsg = strMsg + vbNewLine + "Publication Snapshots need to be re-created for synchronization to succeed."
        End If
      End If

      MsgBox strMsg, vbInformation
      
    End If
    MousePointer = vbDefault
    tlbMain.Buttons(TOOLBAR_KEY_UPGRADE_DB).Enabled = RWEBDBUtility.IsRWEBDatabaseObsolete(objDB) And Not RWEBDBUtility.IsSubscriberDatabase(objServer, objDB)
      

End Sub

Private Function GetSelectedDatabase() As SQLDMO.Database2
    
    If Not IsDatabaseNodeSelected() Then
        Set GetSelectedDatabase = Nothing
        Exit Function
    End If
    
    Dim objDBs As SQLDMO.Databases
    Set objDBs = objServer.Databases()
    
    'return
    Set GetSelectedDatabase = objDBs.Item(GetSelectedDatabaseName())
    
End Function

Private Function IsDatabaseNodeSelected() As Boolean
    
    If TreeView1.SelectedItem Is Nothing Then
        Exit Function
    End If
    
    IsDatabaseNodeSelected = (TreeView1.SelectedItem.Tag = "Database")
    
End Function

Private Function GetSelectedDatabaseName() As String
    GetSelectedDatabaseName = TreeView1.SelectedItem.key
End Function

'Private Function SQLMerge1_Status(ByVal Message As String, ByVal Percent As Long) As SQLMERGXLibCtl.STATUS_RETURN_CODE
'AddToStatus "MRG: " & Percent & " : " & Message
'End Function

Private Sub TreeView1_DblClick()
  '20080709: Do events commented and On Error Resume Next added to avoid error raised because fast double-clicking
  'DoEvents
  On Error Resume Next
    If TreeView1.SelectedItem.key = "ServerRoot-" & objServer.TrueName Then
        objServer.Databases.Refresh True
        ShowDatabaseTree
    ElseIf TreeView1.SelectedItem.key = "REPL-Agents" Then
        ShowReplicationTree
    End If
  On Error GoTo 0
End Sub


Private Sub TreeView1_DragDrop(Source As Control, x As Single, y As Single)
    If Source = imgSplitter Then
        SizeControls x
    End If
End Sub


Private Sub TreeView1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

Dim p As POINTAPI
Dim i As Integer ', bEnab As Boolean
Dim iSubMenu As Integer
Dim sBuf As String, sDB As String
Dim iRow As Integer

Dim iGo As optAction
        
Dim hMenu As Long

Dim mgMulti As Integer
Dim R As RECT

    If Button = vbRightButton Then
        
        Exit Sub
            
        DoEvents
        
        'iRow = Flex.Row
        On Local Error Resume Next
        sBuf = TreeView1.SelectedItem
        On Local Error GoTo 0
                
        'bEnab = Not objServer.SaLogin
        iGo = act_Null
                
        'Dim M As New cPUpMenu
                
        Select Case sBuf
            Case "Databases"
                iGo = act_DBTasks
                hMenu = CreatePopupMenu()
                AppendMenu hMenu, 0 And (Not MF_DEFAULT), 1, "New Database..."
                AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 2, ""
                AppendMenu hMenu, 0 And (Not MF_DEFAULT), 3, "BackUp Database..."
                AppendMenu hMenu, 0 And (Not MF_DEFAULT), 4, "Restore Database..."
                AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 5, "Delete"
                AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 6, ""
                AppendMenu hMenu, 0 And (Not MF_DEFAULT), 50, "Refresh"
                
                'Call AppendMenu(hMenu, l, o.ID, o.Caption)
                
                    'yIf bSeparator Then lFlags = MF_SEPARATOR
                    'yIf bDisable Then lFlags = MF_DISABLED Or MF_GRAYED

                'xM.Add "New DB", 1, bDisable:=Not GetMembership(DBCreat)
                'xM.Add "", 2, bSeparator:=True
                'xM.Add "BackUp Database", 3, bDisable:=Not GetMembership(SysAdm)      'prob. necessario
                'xM.Add "Restore Database", 4, bDisable:=Not GetMembership(SysAdm)    'meno privilegi, ma...
            Case "BackUp Device"
                iGo = 2 'act_Bck
                'xM.Add "New BackUp Device", 1, bDisable:=Not GetMembership(DiskAdm)
                'xM.Add "", 2, bSeparator:=True
                'xM.Add "Clear BackUp History", 3, bDisable:=Not GetMembership(SysAdm)
            Case "Login"
                iGo = 3 'act_Login
                'xM.Add "New Login", 1, bDisable:=Not GetMembership(SecurAdm)
            Case "Tables"
                iGo = act_Tbl
                'iGo = act_DBTasks
                hMenu = CreatePopupMenu()
                AppendMenu hMenu, 0 And (Not MF_DEFAULT), 1, "New Table..."
                
            Case Else
                On Local Error Resume Next
                sBuf = TreeView1.SelectedItem.Parent
                On Local Error GoTo 0
                If sBuf = "Databases" Then
                    sDB = TreeView1.SelectedItem
                    iGo = act_DBOption
                    hMenu = CreatePopupMenu()
                    AppendMenu hMenu, 0 And (Not MF_DEFAULT), 1, "New Database..."
                    'xM.Add "New DB", 1, bDisable:=Not GetMembership(DBCreat)
                    AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 2, ""
                    'xM.Add "", 2, bSeparator:=True
                    AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 3, "Detach DB"
                    'xM.Add "Detach DB", 3, bDisable:=Not GetMembership(SysAdm) Or Not GetMembership(db_DBO, sDB) Or iRow < 1
                    AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 4, ""
                    'xM.Add "", 4, bSeparator:=True
                    AppendMenu hMenu, 0 And (Not MF_DEFAULT), 5, "Delete"
                    'xM.Add "Remove", 5, bDisable:=Not GetMembership(SysAdm) Or Not GetMembership(db_DBO, sDB) Or iRow < 1
                    AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 6, ""
                    'xM.Add "", 6, bSeparator:=True
                    AppendMenu hMenu, 0 And (Not MF_DEFAULT), 7, "Backup Database..."
                    'xM.Add "Backup Database", 7, bDisable:=Not GetMembership(db_BckOper, sDB) Or iRow < 1
                    AppendMenu hMenu, 0 And (Not MF_DEFAULT), 8, "Restore Database..."
                    'xM.Add "Restore Database", 8, bDisable:=Not GetMembership(db_BckOper, sDB) Or iRow < 1
                    AppendMenu hMenu, 0 And (Not MF_DEFAULT), 9, "Truncate Log..."
                    'xM.Add "Truncate Log", 9, bDisable:=Not GetMembership(db_BckOper, sDB) Or iRow < 1
                    AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 10, ""
                    'xM.Add "", 10, bSeparator:=True
                    AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 11, "Shrink DB >>"
                    'xM.Add "Shrink DB >>", 11, bDisable:=Not GetMembership(db_BckOper, sDB) Or iRow < 1
                    AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 12, "Check Database Integrity >>"
                    'xM.Add "Check Database Integrity >>", 12, bDisable:=Not GetMembership(db_BckOper, sDB) Or iRow < 1
                    AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 13, "CheckPoint Database"
                    'xM.Add "CheckPoint Database", 13, bDisable:=Not GetMembership(db_BckOper, sDB) Or iRow < 1
                    AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 14, ""
                    'xM.Add "", 14, bSeparator:=True
                    AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 15, "Generate SQL Script.."
                    'xM.Add "Generate SQL Script..", 15, bDisable:=iRow < 1
                    AppendMenu hMenu, MF_SEPARATOR And (Not MF_DEFAULT), 16, ""
                    'xM.Add "", 16, bSeparator:=True
                    AppendMenu hMenu, 0 And (Not MF_DEFAULT), 17, "Properties"
                    'xM.Add "Property", 17, bDisable:=Not GetMembership(db_DBO, sDB) Or iRow < 1
                    AppendMenu hMenu, (MF_DISABLED Or MF_GRAYED) And (Not MF_DEFAULT), 18, "Publish"
                End If

'            Case "Databases"
'                iGo = act_DBTasks
'                M.Add "New DB", 1, bDisable:=bEnab
'                M.Add "", 2, bSeparator:=True
'                M.Add "BackUp Database", 3, bDisable:=bEnab
'                M.Add "Restore Database", 4, bDisable:=bEnab
'            Case "BackUp Device"
'                iGo = act_Bck
'                M.Add "New BackUp Device", 1, bDisable:=bEnab
'                M.Add "", 2, bSeparator:=True
'                M.Add "Clear BackUp History", 3, bDisable:=bEnab
'            Case "Login"
'                iGo = act_Login
'                M.Add "New Login", 1, bDisable:=bEnab
'            Case Else
'                On Local Error Resume Next
'                sBuf = tView.SelectedItem.Parent
'                On Local Error GoTo 0
'                If sBuf = "Databases" Then
'                    iGo = act_DBOption
'                    M.Add "New DB", 1, bDisable:=bEnab
'                    M.Add "", 2, bSeparator:=True
'                    M.Add "Detach DB", 3, bDisable:=bEnab
'                    M.Add "", 4, bSeparator:=True
'                    M.Add "Remove", 5, bDisable:=bEnab
'                    M.Add "", 6, bSeparator:=True
'                    M.Add "Backup Database", 7, bDisable:=bEnab
'                    M.Add "Restore Database", 8, bDisable:=bEnab
'                    M.Add "Truncate Log", 9, bDisable:=bEnab
'                    M.Add "", 10, bSeparator:=True
'                    M.Add "Shrink DB >>", 11, bDisable:=bEnab
'                    M.Add "Check Database Integrity >>", 12, bDisable:=bEnab
'                    M.Add "CheckPoint Database", 13, bDisable:=bEnab
'                    M.Add "", 14, bSeparator:=True
'                    M.Add "Generate SQL Script..", 15, bDisable:=bEnab  'Script
'                    M.Add "", 16, bSeparator:=True
'                    M.Add "Property", 17, bDisable:=bEnab
'                End If
        End Select
        
        If iGo <> act_Null Then
            Call GetCursorPos(p)
            
            'i = M.Popup(Me.hWnd, P.x, P.y)
            R.Bottom = 100
            R.Right = 100
            i = TrackPopupMenu(hMenu, &H100, p.x + 1, p.y + 1, 0, Me.hWnd, R)
            
'            M.Clear
            If i = 11 Then
                iSubMenu = 20
                
                'xM.Add "Shrink_Default (prova a 5%)", 1
                'xM.Add "Shrink_TruncateOnly", 2
                'xCall GetCursorPos(P)
                'xi = M.Popup(Me.hWnd, P.x, P.y)
                'xM.Clear
            ElseIf i = 12 Then
                iSubMenu = 30
                                
                'xM.Add "Check DB Repair_None", 1
                'xM.Add "(Single User) " & "Check DB Repair_Fast", 2
                'xM.Add "(Single User) " & "Check DB Repair_Rebuild", 3
                'xM.Add "(Single User) " & "Check DB Repair_Allow_DataLoss", 4

                Call GetCursorPos(p)
                'xi = M.Popup(Me.hWnd, P.x, P.y)
                'xM.Clear
            End If
            
            'xSet M = Nothing
            
            DestroyMenu hMenu
            hMenu = 0
            
            Refresh
            If i <> 0 Then
                'Perform menu action
                If iGo = act_DBOption Then
                    ActMenu i + iSubMenu, iGo, TreeView1.SelectedItem
                ElseIf iGo = act_DBTasks Then
                    ActMenu i, iGo, ""
                ElseIf iGo = act_Bck Then
                    If i = 3 Then i = 9
                    ActMenu i, iGo, TreeView1.SelectedItem
                ElseIf iGo = act_Login Then
                    ActMenu i, iGo, ""
                ElseIf iGo = act_Tbl Then
                    ActMenu i, iGo, ""
                End If
            End If
        End If
    End If

End Sub


Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
Dim aRepTable As SQLDMO.ReplicationTable
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
Dim objTable As SQLDMO.Table
Dim objView As SQLDMO.View
Dim objStoredProc As SQLDMO.StoredProcedure
Dim objUser As SQLDMO.User
Dim objRole As SQLDMO.DatabaseRole
Dim objRule As SQLDMO.Rule
Dim objDefault As SQLDMO.Default
Dim objParentNode As MSComctlLib.Node
Dim objListItem As MSComctlLib.ListItem
Dim objColHeader As MSComctlLib.ColumnHeader
Dim objListSubItem As MSComctlLib.ListSubItem

Dim objMrgArticle As SQLDMO.MergeArticle
Dim objMrgArticles As SQLDMO.MergeArticles
Dim bDBPublished As Boolean


    bDBPublished = False
    tlbMain.Buttons(TOOLBAR_KEY_UPGRADE_DB).Enabled = False
    
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        GoTo exit_sub
    End If
    On Error GoTo 0
    
    Screen.MousePointer = vbHourglass
    
    List1.Clear
    List2.Clear
    
    On Error Resume Next
    Set objParentNode = aNode.Parent
    If Err <> 0 Or (objParentNode Is Nothing) Then
        GoTo exit_sub
    End If
    On Error GoTo 0
    
    sDatabase = objParentNode.Text
    
    'Databases
    '==========
    If aNode.key = "DatabaseRoot" Then
        ListView1.ColumnHeaderIcons = imgSort
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwDatabase
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        ListView1.LabelWrap = True 'False
        ListView1.ToolTipText = "" 'Fart"
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        ListView1.ColumnHeaders.Add , , ""  'Empty one
        
        Dim objDatabase As SQLDMO.Database
        Dim objDatabases As SQLDMO.Databases
        Dim objReplDatabase As SQLDMO.ReplicationDatabase
        
        Set objDatabases = objServer.Databases
        For Each objDatabase In objDatabases
            Set objListItem = ListView1.ListItems.Add(, objDatabase.Name, objDatabase.Name, "imgDatabase", "imgDatabase")
            objListItem.ToolTipText = objDatabase.Name
            
            Set objReplDatabase = Nothing
            On Error Resume Next
            Set objReplDatabase = aRep.ReplicationDatabases(objDatabase.Name)
            If Not (objReplDatabase Is Nothing) Then
                If objReplDatabase.EnableMergePublishing = True Then
                    objListItem.Icon = "imgDatabaseShared"
                    objListItem.SmallIcon = "imgDatabaseShared"
                End If
            End If
            On Error GoTo 0
        Next
    
        ListView1.Arrange = lvwNone
        Dim style As Long
        style = GetWindowLong(ListView1.hWnd, GWL_STYLE)
        style = style And Not (128 + 4)
        style = &H52100248
        Call SetWindowLong(ListView1.hWnd, GWL_STYLE, style)

        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
     '   ShowHeaderIcon 0, 0, True
    End If
    
    'Database Objects
    '=================
    If objParentNode.key = "DatabaseRoot" Then
        ListView1.ColumnHeaderIcons = imgSort
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwDatabase
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        ListView1.ColumnHeaders.Add , , ""  'Empty one
        
        'If (objParentNode.ForeColor = lPubColr) Then
        '    bDBPublished = True
        '    Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sDatabase).MergeArticles
        'End If
        
        Set objListItem = ListView1.ListItems.Add(, "Tables", "Tables", "imgTable", "imgTable")
        Set objListItem = ListView1.ListItems.Add(, "Views", "Views", "imgView", "imgView")
        Set objListItem = ListView1.ListItems.Add(, "Stored Procedures", "Stored Procedures", "imgStoredProc", "imgStoredProc")
        Set objListItem = ListView1.ListItems.Add(, "Users", "Users", "imgUser", "imgUser")
        Set objListItem = ListView1.ListItems.Add(, "Roles", "Roles", "imgRole", "imgRole")
        Set objListItem = ListView1.ListItems.Add(, "Rules", "Rules", "imgRule", "imgRule")
        
        'For Each objTable In objServer.Databases(sDatabase).Tables
        '    Set objListItem = ListView1.ListItems.Add(, objTable.Name, objTable.Name, "imgTable", "imgTable")
        '    If bDBPublished = True Then
        '        Set objMrgArticle = Nothing
        '        On Error Resume Next
        '        Set objMrgArticle = objMrgArticles(objTable.Name)
        '        On Error GoTo 0
        '        If Not (objMrgArticle Is Nothing) Then
        '            objListItem.Icon = "imgTableShared"
        '            objListItem.SmallIcon = "imgTableShared"
        '        End If
        '    End If
        '    Set objListSubItem = objListItem.ListSubItems.Add(, , objTable.Owner)
        '    Set objListSubItem = objListItem.ListSubItems.Add(, , IIf(objTable.SystemObject, "System", "User"))
        '    Set objListSubItem = objListItem.ListSubItems.Add(, , objTable.CreateDate)
        'Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
        
        'TODO: disable/enable upgrade database button
        Dim objSelectedDB As SQLDMO.Database
        Set objSelectedDB = GetSelectedDatabase()
        tlbMain.Buttons(TOOLBAR_KEY_UPGRADE_DB).Enabled = RWEBDBUtility.IsRWEBDatabaseObsolete(objSelectedDB) And Not RWEBDBUtility.IsSubscriberDatabase(objServer, objSelectedDB)
        
    End If
    
    If Left(aNode.key, 7) = "TABLES-" Then
        
        ListView1.ColumnHeaderIcons = imgSort
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwTable
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Owner" ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Type" ', , lvwColumnRight, "imgTable"
        ListView1.ColumnHeaders.Add , , "Creation Date" ', , lvwColumnRight, "imgTable"
        
        If (objParentNode.ForeColor = lPubColr) Then
            bDBPublished = True
            Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sDatabase & "_Pub").MergeArticles
        End If
        
        For Each objTable In objServer.Databases(sDatabase).Tables
            Set objListItem = ListView1.ListItems.Add(, objTable.Name, objTable.Name, "imgTable", "imgTable")
            If bDBPublished = True Then
                Set objMrgArticle = Nothing
                On Error Resume Next
                Set objMrgArticle = objMrgArticles(objTable.Name)
                On Error GoTo 0
                If Not (objMrgArticle Is Nothing) Then
                    objListItem.Icon = "imgTableShared"
                    objListItem.SmallIcon = "imgTableShared"
                End If
            End If
            Set objListSubItem = objListItem.ListSubItems.Add(, , objTable.Owner)
            Set objListSubItem = objListItem.ListSubItems.Add(, , IIf(objTable.SystemObject, "System", "User"))
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(objTable.CreateDate, "d/mm/yyyy h:nn:ss tt"))
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If

    If Left(aNode.key, 6) = "VIEWS-" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwView
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Owner" ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Type" ', , lvwColumnRight, "imgTable"
        ListView1.ColumnHeaders.Add , , "Creation Date" ', , lvwColumnRight, "imgTable"
        
        For Each objView In objServer.Databases(sDatabase).Views
            Set objListItem = ListView1.ListItems.Add(, objView.Name, objView.Name, "imgView", "imgView")
            Set objListSubItem = objListItem.ListSubItems.Add(, , objView.Owner)
            Set objListSubItem = objListItem.ListSubItems.Add(, , IIf(objView.SystemObject, "System", "User"))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objView.CreateDate)
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    If Left(aNode.key, 11) = "STOREDPROC-" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwStoredProc
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Owner" ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Type" ', , lvwColumnRight, "imgTable"
        ListView1.ColumnHeaders.Add , , "Creation Date" ', , lvwColumnRight, "imgTable"
        
        For Each objStoredProc In objServer.Databases(sDatabase).StoredProcedures
            Set objListItem = ListView1.ListItems.Add(, objStoredProc.Name, objStoredProc.Name, "imgStoredProc", "imgStoredProc")
            Set objListSubItem = objListItem.ListSubItems.Add(, , objStoredProc.Owner)
            Set objListSubItem = objListItem.ListSubItems.Add(, , IIf(objStoredProc.SystemObject, "System", "User"))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objStoredProc.CreateDate)
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    If Left(aNode.key, 6) = "USERS-" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwUser
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Login Name" ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Database Access" ', , lvwColumnRight, "imgTable"
        
        For Each objUser In objServer.Databases(sDatabase).Users
            'MsgBox (objUser.Name)
            Set objListItem = ListView1.ListItems.Add(, objUser.Name, objUser.Name, "imgUser", "imgUser")
            'MsgBox (objUser.Login)
            Set objListSubItem = objListItem.ListSubItems.Add(, , objUser.Login)
            'MsgBox (objUser.HasDBAccess)
            Set objListSubItem = objListItem.ListSubItems.Add(, , IIf(objUser.HasDBAccess, "Permit", "Denied"))
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    If Left(aNode.key, 6) = "ROLES-" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwRole
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Role Type" ', , lvwColumnLeft, "imgTable"
        
        For Each objRole In objServer.Databases(sDatabase).DatabaseRoles
            Set objListItem = ListView1.ListItems.Add(, objRole.Name, objRole.Name, "imgRole", "imgRole")
            Set objListSubItem = objListItem.ListSubItems.Add(, , IIf(objRole.AppRole, "App", "Standard"))
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    If Left(aNode.key, 6) = "RULES-" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwRule
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Owner" ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Creation Date" ', , lvwColumnRight, "imgTable"
        
        For Each objRule In objServer.Databases(sDatabase).Rules
            Set objListItem = ListView1.ListItems.Add(, objRule.Name, objRule.Name, "imgRule", "imgRule")
            Set objListSubItem = objListItem.ListSubItems.Add(, , objRule.Owner)
            Set objListSubItem = objListItem.ListSubItems.Add(, , objRule.CreateDate)
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    If Left(aNode.key, 9) = "DEFAULTS-" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwDefault
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.Sorted = True
        End If
        ListView1.Arrange = lvwAutoTop
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Name", , lvwColumnLeft)
        'objColHeader.Width = ListView1.Width / 2
        
        ListView1.ColumnHeaders.Add , , "Owner" ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Creation Date" ', , lvwColumnRight, "imgTable"
        
        For Each objDefault In objServer.Databases(sDatabase).Defaults
            Set objListItem = ListView1.ListItems.Add(, objDefault.Name, objDefault.Name, "imgDefault", "imgDefault")
            Set objListSubItem = objListItem.ListSubItems.Add(, , objDefault.Owner)
            Set objListSubItem = objListItem.ListSubItems.Add(, , objDefault.CreateDate)
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    
Dim objJob As SQLDMO.Job
Dim objQueryResults As SQLDMO.QueryResults
Dim lRows As Long
Dim lStatus As Long
Dim lDuration As Long
Dim fRate As Single
Dim sStatus As String
Dim lCmds As Long
Dim lTrans As Long
Dim lSubType As Long
Dim sSubType As String
Dim lDay As Long, lHour As Long, lMin As Long, lSec As Long

    If UCase(aNode.key) = "SNAPSHOT AGENTS" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwView
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Publication", , lvwColumnLeft) 'objColHeader.Width = ListView1.Width / 2
        ListView1.ColumnHeaders.Add , , "Publisher", , lvwColumnLeft ', , lvwColumnLeft, "imgTable"
        ListView1.ColumnHeaders.Add , , "Status", , lvwColumnLeft ', , lvwColumnRight, "imgTable"
        ListView1.ColumnHeaders.Add , , "Last Action", , lvwColumnLeft ', , lvwColumnRight, "imgTable"
        ListView1.ColumnHeaders.Add , , "Action Time", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Start Time", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Duration", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Delivery Rate (cmds/sec)", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "# Trans", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "# Cmds", , lvwColumnLeft
        
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.SortKey = 3
            ListView1.SortOrder = lvwDescending
            ListView1.Sorted = True
        End If
        
        'listv
        Set objQueryResults = aRep.Distributor.EnumSnapshotAgentViews
        For lRows = 1 To objQueryResults.Rows
            lStatus = objQueryResults.GetColumnLong(lRows, 3)
            Set objListItem = ListView1.ListItems.Add(, objQueryResults.GetColumnString(lRows, 2), objQueryResults.GetColumnString(lRows, 6)) ' , "imgView", "imgView")
            If lStatus = 1 Or lStatus = 3 Then
                objListItem.SmallIcon = "imgSnapshotAgentRunning"
            ElseIf lStatus = 6 Then
                objListItem.SmallIcon = "imgSnapshotAgentRunningError"    'Error
            ElseIf lStatus = 5 Then
                objListItem.SmallIcon = "imgSnapshotAgentRunningRetry"    'Retry
            Else
                objListItem.SmallIcon = "imgSnapshotAgentNotRunning"
            End If
            
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 4))
            lStatus = objQueryResults.GetColumnLong(lRows, 3)
            If lStatus = 0 Then
                sStatus = "Never started"
            ElseIf lStatus = 1 Then
                sStatus = "Starting"
            ElseIf lStatus = 2 Then
                sStatus = "Succeeded"
            ElseIf lStatus = 3 Then
                sStatus = "Running"
            ElseIf lStatus = 5 Then
                sStatus = "Retrying"
            ElseIf lStatus = 6 Then
                sStatus = "Failed"
            Else
                sStatus = lStatus
            End If
            Set objListSubItem = objListItem.ListSubItems.Add(, , sStatus)
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 10))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 8))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 7))
            
            lDuration = objQueryResults.GetColumnLong(lRows, 9)
            lDay = 0: lHour = 0: lMin = 0: lSec = 0
            If lDuration > (3600& * 24&) Then
                lDay = Int(lDuration / (3600& * 24&))
                lDuration = lDuration - (lDay * (3600& * 24&))
            End If
            If lDuration > 3600 Then
                lHour = Int(lDuration / 3600)
                lDuration = lDuration - (lHour * 3600)
            End If
            If lDuration > 60 Then
                lMin = Int(lDuration / 60)
                lDuration = lDuration - (lMin * 60)
            End If
            lSec = lDuration
            If lDay = 0 Then
                Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lHour, "00") & ":" & Format$(lMin, "00") & ":" & Format$(lSec, "00"))
            Else
                Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lDay, "0") & "d, " & Format$(lHour, "00") & ":" & Format$(lMin, "00") & ":" & Format$(lSec, "00"))
            End If
            fRate = objQueryResults.GetColumnFloat(lRows, 13)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(fRate, "0.0000"))
            lTrans = objQueryResults.GetColumnLong(lRows, 11)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lCmds = objQueryResults.GetColumnLong(lRows, 12)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lCmds, "0"))
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        ListView1.SortKey = 0
        ListView1.SortOrder = lvwAscending
        ListView1.Sorted = True
        
        'ShowHeaderIcon colNo, imgIndex, showFlag
        ShowHeaderIcon 0, 0, True
    End If
    
    
    If UCase(aNode.key) = "MERGE AGENTS" Then
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = vwView
        ListView1.Arrange = lvwAutoTop
        
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Publication", , lvwColumnLeft) 'objColHeader.Width = ListView1.Width / 2
        ListView1.ColumnHeaders.Add , , "Publisher", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Subscription", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Type", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Status", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Last Action", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Action Time", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Start Time", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Duration", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Delivery Rate (rows/sec)", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Publisher Inserts", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Publisher Updates", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Publisher Deletes", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Publisher Conflicts", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Subscriber Inserts", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Subscriber Updates", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Subscriber Deletes", , lvwColumnLeft
        ListView1.ColumnHeaders.Add , , "Subscriber Conflicts", , lvwColumnLeft
        
        If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        Else
            ListView1.SortKey = 6
            ListView1.SortOrder = lvwDescending
            ListView1.Sorted = True
        End If
        
        Set objQueryResults = aRep.Distributor.EnumMergeAgentViews
        For lRows = 1 To objQueryResults.Rows
            lStatus = objQueryResults.GetColumnLong(lRows, 3)
            Set objListItem = ListView1.ListItems.Add(, objQueryResults.GetColumnString(lRows, 2), objQueryResults.GetColumnString(lRows, 6), , "imgSubscriptionAgentNotRunning")
            If lStatus = 1 Or lStatus = 3 Then
                objListItem.SmallIcon = "imgSubscriptionAgentRunning"
            ElseIf lStatus = 6 Then
                objListItem.SmallIcon = "imgSubscriptionAgentRunningError"    'Error
            ElseIf lStatus = 5 Then
                objListItem.SmallIcon = "imgSubscriptionAgentRunningRetry"    'Retry
            Else
                objListItem.SmallIcon = "imgSubscriptionAgentNotRunning"
            End If
            
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 4))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 7) & ":" & objQueryResults.GetColumnString(lRows, 8))
            lSubType = objQueryResults.GetColumnLong(lRows, 9)
            If lSubType = 0 Then
                sSubType = "Push"
            ElseIf lSubType = 1 Then
                sSubType = "Pull"
            ElseIf lSubType = 2 Then
                sSubType = "Anonymous"
            Else
                sSubType = lSubType
            End If
            Set objListSubItem = objListItem.ListSubItems.Add(, , sSubType)
            lStatus = objQueryResults.GetColumnLong(lRows, 3)
            If lStatus = 0 Then
                sStatus = "Never started"
            ElseIf lStatus = 1 Then
                sStatus = "Starting"
            ElseIf lStatus = 2 Then
                sStatus = "Succeeded"
            ElseIf lStatus = 3 Then
                sStatus = "Running"
            ElseIf lStatus = 5 Then
                sStatus = "Retrying"
            ElseIf lStatus = 6 Then
                sStatus = "Failed"
            Else
                sStatus = lStatus
            End If
            Set objListSubItem = objListItem.ListSubItems.Add(, , sStatus)
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 13))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 11))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 10))
            
            lDuration = objQueryResults.GetColumnLong(lRows, 12)
            lDay = 0: lHour = 0: lMin = 0: lSec = 0
            If lDuration > (3600& * 24&) Then
                lDay = Int(lDuration / (3600& * 24&))
                lDuration = lDuration - (lDay * (3600& * 24&))
            End If
            If lDuration > 3600 Then
                lHour = Int(lDuration / 3600)
                lDuration = lDuration - (lHour * 3600)
            End If
            If lDuration > 60 Then
                lMin = Int(lDuration / 60)
                lDuration = lDuration - (lMin * 60)
            End If
            lSec = lDuration
            If lDay = 0 Then
                Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lHour, "00") & ":" & Format$(lMin, "00") & ":" & Format$(lSec, "00"))
            Else
                Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lDay, "0") & "d, " & Format$(lHour, "00") & ":" & Format$(lMin, "00") & ":" & Format$(lSec, "00"))
            End If
            
            fRate = objQueryResults.GetColumnFloat(lRows, 14)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(fRate, "0.0000"))
            
            lTrans = objQueryResults.GetColumnLong(lRows, 15)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 16)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 17)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 18)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
        
            lTrans = objQueryResults.GetColumnLong(lRows, 19)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 20)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 21)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 22)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
        Next

        'ListView1.ZOrder
        
        Call lvAutosizeControl(ListView1)

        'ShowHeaderIcon colNo, imgIndex, showFlag
        ListView1.SortKey = 0
        ListView1.SortOrder = lvwAscending
        ListView1.Sorted = True
        
        ShowHeaderIcon 0, 0, True
    End If
    
    'If (aNode.ForeColor = lPubColr) Then
    '    'If MsgBox("Un-Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
    '    '    Exit Sub
    '    'End If
    'Else
    '    If Not (aNode Is Nothing) Then
    '        Set aNode = Nothing
    '    End If
    '    Exit Sub
    'End If

    'Publish Replication Tables
    'For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
    
    
    
    'List1.Clear
    'For Each aRepTable In aRep.ReplicationDatabases(sDatabase).ReplicationTables
    '    List1.AddItem aRepTable.Name
    'Next
    '
    'List2.Clear
    'For Each aMrgArticle In aRep.ReplicationDatabases(sDatabase).MergePublications(sDatabase).MergeArticles
    '    List2.AddItem aMrgArticle.Name
    'Next

exit_sub:
    'If Not (aRepTable Is Nothing) Then
    '    Set aRepTable = Nothing
    'End If
    If Not (objMrgArticle Is Nothing) Then
        Set objMrgArticle = Nothing
    End If
    If Not (objMrgArticles Is Nothing) Then
        Set objMrgArticles = Nothing
    End If
    
    If Not (objTable Is Nothing) Then
        Set objTable = Nothing
    End If
    If Not (objView Is Nothing) Then
        Set objView = Nothing
    End If
    If Not (objStoredProc Is Nothing) Then
        Set objStoredProc = Nothing
    End If
    If Not (objUser Is Nothing) Then
        Set objUser = Nothing
    End If
    If Not (objRole Is Nothing) Then
        Set objRole = Nothing
    End If
    If Not (objRule Is Nothing) Then
        Set objRule = Nothing
    End If
    If Not (objColHeader Is Nothing) Then
        Set objColHeader = Nothing
    End If
    If Not (objListSubItem Is Nothing) Then
        Set objListSubItem = Nothing
    End If
    If Not (objListItem Is Nothing) Then
        Set objListItem = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    If Not (objParentNode Is Nothing) Then
        Set objParentNode = Nothing
    End If
    
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & ".TreeView1_NodeClick"
    AddToStatusErr Err.Number, Err.Description, Me.Name & ".TreeView1_NodeClick"
    Resume exit_sub
    
End Sub



Private Sub ActMenu(ByVal iAct As Integer, ByVal iOpt As optAction, ByVal vDati As Variant)

Dim bRefresh As Boolean
Dim bConfirm As Boolean
Dim lErr As Long, sErr As String
Dim oDB As SQLDMO.Database
Dim sRet As String

    Select Case iOpt
        Case act_Roles
            Select Case iAct
                Case 3  'drop
                    'Set oDB = objServer.Databases(CStr(vDati(0)))
                    'If Not oDB.DatabaseRoles(CStr(vDati(1))).IsFixedRole Then
                    '    Beep
                    '    If MsgBox("Confirm Remove" & " DB Role ['" & vDati(1) & "']", vbQuestion Or vbOKCancel, App.EXEName) = vbOK Then
                    '        Screen.MousePointer = vbHourglass
                    '        On Local Error Resume Next
                    '        oDB.DatabaseRoles.Remove vDati(1)
                    '        If Err.Number <> 0 Then
                    '            lErr = Err.Number
                    '            sErr = Err.Description
                    '        End If
                    '        On Local Error GoTo 0
                    '        Screen.MousePointer = vbDefault
                    '
                    '        If lErr <> 0 Then MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
                    '        bRefresh = lErr = 0
                    '    End If
                    'Else
                    '    MsgBox "It's not possible to remove System Object" & " DB Role ['" & vDati(1) & "']", vbInformation Or vbOKOnly, App.EXEName
                    'End If
                Case 1, 5 'new/property
                    'fRoles.LoadRole vDati(0), IIf(iAct = 1, "", vDati(1))
                    'lErr = fRoles.ErrStat(sErr)
                    'If lErr = 0 Then
                    '    fRoles.Show vbModal, Me
                    'Else
                    '    Unload fRoles
                    '    MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
                    'End If
                    'bRefresh = True
            End Select
            'If bRefresh Then
            '    Screen.MousePointer = vbHourglass
            '    objServer.Databases(CStr(vDati(0))).DatabaseRoles.Refresh True
            '    LoadRoles vDati(0)
            '    Screen.MousePointer = vbDefault
            'End If
            
        Case act_UDT
            'Select Case iAct
            '    Case 1, 7 'new/property
            '        bRefresh = True
            '        fUDT.DBName = CStr(vDati(0))
            '        fUDT.loadUDT IIf(iAct = 1, "", CStr(vDati(1)))
            '
            '        fUDT.Show vbModal, Me
            '
            '    Case 3  'drop
            '        Set oDB = objServer.Databases(CStr(vDati(0)))
            '        Beep
            '        If MsgBox("Confirm Remove" & " UDT ['" & vDati(1) & "']", vbQuestion Or vbOKCancel, App.EXEName) = vbOK Then
            '            Screen.MousePointer = vbHourglass
            '            On Local Error Resume Next
            '            oDB.UserDefinedDatatypes.Remove vDati(1)
            '            If Err.Number <> 0 Then
            '                lErr = Err.Number
            '                sErr = Err.Description
            '            End If
            '            On Local Error GoTo 0
            '            Screen.MousePointer = vbDefault
            '
            '            If lErr <> 0 Then MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
            '            bRefresh = lErr = 0
            '        End If
            '    Case 5  'script
            '        GenerateSQL vDati(0), vDati(1), act_UDT
            '    Case 7  'Property
            '        Beep
            'End Select
            'If bRefresh Then
            '    objServer.Databases(CStr(vDati(0))).UserDefinedDatatypes.Refresh True
            '    loadUDT vDati(0)
            'End If
                
        Case act_SP
            'Select Case iAct
            '    Case 1  'New
            '        fPwd.Action() = act_Tbl
            '        fPwd.Caption = ZLoadResString(25 + mgMulti)
            '        fPwd.Stuff() = "ProcName"
            '        fPwd.Show vbModal, Me
            '        bConfirm = fPwd.Confirm()
            '        If bConfirm Then vDati(1) = fPwd.Stuff()
            '        Unload fPwd
            '        If bConfirm Then
            '            fResult.Caption = "Database '" & vDati(0) & "'" & "- " & ZLoadResString(25 + mgMulti) & " '" & vDati(1) & "'"
            '            fResult.Stuff_SP vDati(0), vDati(1)
            '            fResult.tRes.Text = "CREATE PROCEDURE dbo.[" & vDati(1) & "] AS"
            '            fResult.Action() = act_SP
            '            fResult.Show vbModal, Me
            '        End If
            '        bRefresh = True
            '    Case 3  'Delete
            '        Set oDB = objServer.Databases(CStr(vDati(0)))
            '        If oDB.StoredProcedures(CStr(vDati(1))).SystemObject = 0 Then
            '            Beep
            '            If MsgBox("Confirm Remove" & " Stored Procedure ['" & vDati(1) & "']", vbQuestion Or vbOKCancel, App.EXEName) = vbOK Then
            '                Screen.MousePointer = vbHourglass
            '                On Local Error Resume Next
            '                oDB.StoredProcedures.Remove vDati(1)
            '                If Err.Number <> 0 Then
            '                    lErr = Err.Number
            '                    sErr = Err.Description
            '                End If
            '                On Local Error GoTo 0
            '                Screen.MousePointer = vbDefault
            '
            '                If lErr <> 0 Then MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
            '                bRefresh = lErr = 0
            '            End If
            '        Else
            '            MsgBox ZLoadResString(21 + mgMulti) & " Stored Procedure ['" & vDati(1) & "']", vbInformation Or vbOKOnly, App.EXEName
            '        End If
            '
            '
            '    Case 5
            '        GenerateSQL vDati(0), vDati(1), act_SP
            '    Case 6
            '        LoadPermission vDati(0), vDati(1), act_SP
            '    Case 8  'Property
            '        Screen.MousePointer = vbHourglass
            '        Set oDB = objServer.Databases(CStr(vDati(0)))
            '
            '        fResult.Caption = "Database '" & vDati(0) & "'" & "- Stored Procedure '" & vDati(1) & "'"
            '        fResult.tRes.Text = oDB.StoredProcedures(CStr(vDati(1))).Text
            '        fResult.Action() = act_Null
            '        Screen.MousePointer = vbDefault
            '        fResult.Show vbModal, Me
            'End Select
            'If bRefresh Then
            '    objServer.Databases(CStr(vDati(0))).StoredProcedures.Refresh True
            '    LoadStoredProc vDati(0)
            'End If
        Case act_Tbl
            Screen.MousePointer = vbHourglass
            Select Case iAct
                Case 1
'                    fTBDes.DBName() = TreeView1.SelectedItem.Parent.Text  'vDati(0)
'                    fTBDes.NewTbl() = True
'                    fTBDes.LoadTbl
'                    fTBDes.Show vbModal, Me
'                    bRefresh = True
            
            '    Case 6  'DropTable
            '        Set oDB = objServer.Databases(CStr(vDati(0)))
            '        If oDB.Tables(CStr(vDati(1))).SystemObject = 0 Then
            '            Screen.MousePointer = vbDefault
            '            If MsgBox("Confirm Remove" & " Table ['" & vDati(1) & "']", vbQuestion Or vbOKCancel, App.EXEName) = vbOK Then
            '                Screen.MousePointer = vbHourglass
            '                oDB.Tables.Remove vDati(1)
            '                bRefresh = True
            '                LoadTables vDati(0)
            '                Screen.MousePointer = vbDefault
            '            End If
            '        Else
            '            Screen.MousePointer = vbDefault
            '            MsgBox ZLoadResString(21 + mgMulti) & " Table ['" & vDati(1) & "']", vbInformation Or vbOKOnly, App.EXEName
            '        End If
            '    Case 8
            '        GenerateSQL vDati(0), vDati(1), act_Tbl
            '    Case 9
            '        LoadPermission vDati(0), vDati(1), act_Tbl
            '    Case 11
            '        fTBDes.DBName() = vDati(0)
            '        fTBDes.Stuff() = "[" & vDati(1) & "]"
            '        fTBDes.LoadTbl
            '        fTBDes.Show vbModal, Me
            '        bRefresh = True
            '
            '    Case Else
            '        If iAct = 4 Then
            '
            '            Screen.MousePointer = vbDefault
            '            With fRequest
            '                .Mode() = am_Long
            '                .Messages("") = ZLoadResString(65 + mgMulti)
            '                .ShowValue(100) = 5
            '            End With
            '            fRequest.Show vbModal, Me
            '            bConfirm = Not fRequest.Cancelled()
            '            If bConfirm Then
            '                bConfirm = CLng(fRequest.ReturnValue()) > 0
            '                If bConfirm Then sRet = " TOP " & CLng(fRequest.ReturnValue()) & " "
            '            End If
            '            Unload fRequest
            '        Else
            '            Screen.MousePointer = vbDefault
            '            bConfirm = MsgBox(ZLoadResString(7 + mgMulti) & " " & ZLoadResString(19 + mgMulti) & vbLf & "Table: ['" & vDati(1) & "']", vbQuestion Or vbOKCancel Or vbDefaultButton2, App.EXEName) = vbOK
            '        End If
            '        Screen.MousePointer = vbDefault
            '
            '        If bConfirm Then
            '            Screen.MousePointer = vbHourglass
            '            stbMain.Panels(1).Text = "Fetching..."
            '            Refresh
            '            sRet = "SELECT" & sRet & " * FROM [" & vDati(1) & "]"
            '            fRetSet.DBName() = vDati(0)
            '            fRetSet.SQLstr() = sRet
            '            fRetSet.Execute
            '            fRetSet.Show vbModal, Me
            '        End If
            End Select
            If bRefresh Then
                Screen.MousePointer = vbHourglass
                objServer.Databases(CStr(vDati(0))).Tables.Refresh True
                'LoadTables vDati(0)
                Screen.MousePointer = vbDefault
            End If
            
        Case act_User
            'If iAct = 1 Or iAct = 7 Then
            '    fGenOpt.Caption = "User Database '" & IIf(iAct = 7, vDati(1), ZLoadResString(15 + mgMulti)) & "'"
            '    fGenOpt.DBName() = vDati(0)
            '    If iAct = 7 Then fGenOpt.Stuff() = vDati(1)
            '    fGenOpt.Action() = act_User
            '    fGenOpt.Show vbModal, Me
            'ElseIf iAct = 5 Then
            '    LoadPermission vDati(0), vDati(1), act_User
            '
            'Else
            '    If MsgBox("Confirm Remove" & " User '" & vDati(1) & "'" & vbLf & "Database ['" & vDati(0) & "'] ?", vbOKCancel Or vbQuestion, App.EXEName) = vbOK Then
            '        Screen.MousePointer = vbHourglass
            '        On Local Error Resume Next
            '        objServer.Databases(vDati(0)).Users.Remove vDati(1)
            '        If Err.Number <> 0 Then
            '            lErr = Err.Number
            '            sErr = Err.Description
            '        End If
            '        On Local Error GoTo 0
            '        Screen.MousePointer = vbDefault
            '
            '        If lErr <> 0 Then MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
            '    End If
            'End If
            'Screen.MousePointer = vbHourglass
            'objServer.Databases(CStr(vDati(0))).Users.Refresh True
            'LoadDatabaseUsers vDati(0)
            'Screen.MousePointer = vbDefault
                        
        Case act_Login
            'If iAct = 1 Or iAct = 5 Then
            '    Screen.MousePointer = vbHourglass
            '    stbMain.Panels(1).Text = "Scanning..."
            '    DoEvents
            '    frmLogin.LogName() = vDati
            '    frmLogin.Load_Data
            '    stbMain.Panels(1).Text = "Ready"
            '    DoEvents
            '    frmLogin.Show vbModal, Me
            'Else
            '    If MsgBox("Confirm Remove" & " Login '" & vDati & "' ?", vbOKCancel Or vbQuestion, App.EXEName) = vbOK Then
            '        Screen.MousePointer = vbHourglass
            '        On Local Error Resume Next
            '        objServer.Logins.Remove vDati
            '        If Err.Number <> 0 Then
            '            lErr = Err.Number
            '            sErr = Err.Description
            '        End If
            '        On Local Error GoTo 0
            '        Screen.MousePointer = vbDefault
            '        If lErr <> 0 Then MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
            '    End If
            'End If
            'Screen.MousePointer = vbHourglass
            'objServer.Logins.Refresh True
            'LoadLogin
            'Screen.MousePointer = vbDefault
            
        Case act_DBOption, act_DBTasks
            Select Case iAct
                Case 1
                    frmNewDB.Show vbModal, Me
                    
                    Screen.MousePointer = vbHourglass
                    objServer.Databases.Refresh True
                    'LoadDatabases
                    ShowDatabaseTree
                    Screen.MousePointer = vbDefault
                    
                Case 15     'Generate Script
                '    GenerateSQL vDati, "", act_DBOption
                Case 17     'Property
                '    fGenOpt.Caption = "Database '" & vDati & "'"
                '    fGenOpt.DBName() = vDati
                '    fGenOpt.Action() = iOpt
                '    fGenOpt.Show vbModal, Me
                '    Flex.Refresh
                '    Refresh
                '    Flex.Refresh
                Case Else
                    If iOpt = act_DBTasks Then
                        If iAct = 3 Then
                            iAct = 7
                        ElseIf iAct = 4 Then
                            iAct = 8
                        End If
                    End If
                    Select Case iAct
                    '    Case 3      'Detach
                    '        sErr = ZLoadResString(31 + mgMulti)
                        Case 5      'Drop
                            sErr = "Delete" 'ZLoadResString(8 + mgMulti)
                    '    Case 7      'Backup
                    '        sErr = "BackUp"
                    '    Case 8      'Restore
                    '        sErr = ZLoadResString(24 + mgMulti)
                    '    Case 9      'Truncate Log
                    '        sErr = "Truncate Log"
                    '    Case 13     'CheckPoint
                    '        Set oDB = objServer.Databases(CStr(vDati))
                    '        If Not oDB.DBOption.Offline Then
                    '            oDB.Checkpoint
                    '            sErr = ZLoadResString(22 + mgMulti) & " CheckPoint:" & vbLf & "Database ['" & oDB.Name & "']"
                    '        Else
                    '            sErr = "Database ['" & oDB.Name & "']" & vbLf & " OffLine"
                    '        End If
                    '        Set oDB = Nothing
                    '        MsgBox sErr, vbInformation Or vbOKOnly, App.EXEName
                    '        Exit Sub
                    '    Case 21, 22 'Shrink,Shrink_TruncateOnly,CheckDB,CheckPoint
                    '
                    '        Set oDB = objServer.Databases(CStr(vDati))
                    '        If oDB.DBOption.Offline = False Then
                    '            oDB.Checkpoint
                    '            '               SQLDMOShrink_Default  -- SQLDMOShrink_TruncateOnly
                    '            oDB.Shrink 5, IIf(iAct = 21, SQLDMOShrink_Default, SQLDMOShrink_TruncateOnly)
                    '            sErr = ZLoadResString(2 + mgMulti) & " Pack" & vbLf & "Database ['" & oDB.Name & "']" & vbLf & ZLoadResString(46 + mgMulti)
                    '            If iAct = 21 Then
                    '                sErr = sErr & ZLoadResString(47 + mgMulti)
                    '            Else
                    '                sErr = sErr & ZLoadResString(48 + mgMulti)
                    '            End If
                    '        Else
                    '            sErr = "Database " & oDB.Name & vbLf & " OffLine"
                    '        End If
                    '        Set oDB = Nothing
                    '        MsgBox sErr, vbInformation Or vbOKOnly, App.EXEName
                    '        Exit Sub
                    '
                    '    Case 31, 32, 33, 34
                    '        Set oDB = objServer.Databases(CStr(vDati))
                    '        Screen.MousePointer = vbHourglass
                    '        On Local Error Resume Next
                    '        sErr = oDB.CheckTables(iAct - 31)
                    '        If Err.Number <> 0 Then sErr = "Error " & Err.Number & " - " & Err.Description & vbLf & sErr
                    '        On Local Error GoTo 0
                    '
                    '        fResult.tRes.Text = sErr
                    '        fResult.Action = act_Null
                    '        fResult.Caption = ZLoadResString(22 + mgMulti) & " CheckDB: Database '" & vDati & "' " & sRet
                    '        Screen.MousePointer = vbDefault
                    '        fResult.Show vbModal, Me
                    '
                    '        Exit Sub
                       Case 50
                            objServer.Databases.Refresh True
                            ShowDatabaseTree
                            Exit Sub
                    End Select
                    Beep
                    'If MsgBox(ZLoadResString(7 + mgMulti) & " " & sErr & vbLf & "Database '" & vDati & "'", vbQuestion Or vbOKCancel, App.EXEName) = vbOK Then
                    '    sErr = ""
                        Select Case iAct
                    '        Case 3      'Detach
                    '            On Local Error Resume Next
                    '            Set oDB = objServer.Databases(CStr(vDati))
                    '            lErr = Err.Number
                    '            sErr = Err.Description
                    '            On Local Error GoTo 0
                    '
                    '            If lErr = 0 Then
                    '                If oDB.DBOption.Offline = False Then
                    '                    stbMain.Panels(1).Text = "CheckPoint for DB '" & vDati & "'"
                    '                    Refresh
                    '                    oDB.Checkpoint
                    '                    Set oDB = Nothing
                    '
                    '                    sErr = objServer.DetachDB(vDati, True)
                    '                    fResult.tRes.Text = ZLoadResString(49 + mgMulti) & vbCrLf & sErr
                    '
                    '                    fResult.Action() = act_Null
                    '                    fResult.Caption = "Detach Database '" & vDati & "'"
                    '
                    '                    stbMain.Panels(1).Text = ZLoadResString(31 + mgMulti) & " '" & vDati & "'"
                    '                    Refresh
                    '
                    '                    fResult.Show vbModal, Me
                    '                    Refresh
                    '                    LoadINIT
                    '                    stbMain.Panels(1).Text = "Ready"
                    '                    Refresh
                    '                Else
                    '                    MsgBox "Database " & oDB.Name & vbLf & " OffLine", vbInformation Or vbOKOnly, App.EXEName
                    '                End If
                    '            Else
                    '                MsgBox "Error :" & lErr & vbLf & sErr, vbCritical, App.EXEName
                    '            End If
                            Case 5      'Drop
                                If MsgBox("Are you sure you want to delete database '" & TreeView1.SelectedItem.Text & "'?", vbQuestion + vbYesNo, "Delete Database -- " & TreeView1.SelectedItem.Text) = vbYes Then
                    
                                    Screen.MousePointer = vbHourglass
                    
                                    On Local Error Resume Next
                                    objServer.Databases.Remove (CStr(TreeView1.SelectedItem.Text))
                                    'objServer.KillDatabase CStr(vDati)
                                    lErr = Err.Number
                                    If lErr <> 0 Then sErr = Err.Description
                                    On Local Error GoTo 0
                    
                                    If lErr <> 0 Then
                                        Screen.MousePointer = vbDefault
                                        MsgBox "Error " & lErr & vbLf & sErr, vbInformation + vbOKOnly, App.EXEName
                                    Else
                                        objServer.Databases.Refresh True
                                        ShowDatabaseTree
                    '                    LoadINIT
                                    End If
                                    Screen.MousePointer = vbDefault
                                End If
                    '
                    '        Case 7      'Backup
                    '            fBckMain.InitDB IIf(iOpt = act_DBOption, vDati, "")
                    '            fBckMain.Show ownerform:=Me
                    '
                    '        Case 8      'Restore
                    '            fResMain.InitDB IIf(iOpt = act_DBOption, vDati, "")
                    '            fResMain.Show ownerform:=Me
                    '        Case 9      'Truncate Log
                    '            TruncateLog vDati
                        End Select
                    'End If
            End Select
        Case act_View
            'Select Case iAct
            '    Case 1
            '        fPwd.Action() = act_View
            '        fPwd.Caption = ZLoadResString(600 + mgMulti)
            '        fPwd.Stuff() = "View"
            '        fPwd.Show vbModal, Me
            '        bConfirm = fPwd.Confirm()
            '        If bConfirm Then vDati(1) = fPwd.Stuff()
            '        Unload fPwd
            '        If bConfirm Then
            '            'fQB.ViewStuff() = oViewObject
            '
            '            fQB.DBStuff(vDati(0)) = vDati(1)
            '            fQB.Show vbModal, Me
            '            'fQB.Show vbModeless, Me
            '            bRefresh = True
            '
            '        End If
            '    Case 3  'Drop
            '        Set oDB = objServer.Databases(CStr(vDati(0)))
            '        If oDB.Views(CStr(vDati(1))).SystemObject = 0 Then
            '            If MsgBox(ZLoadResString(17 + mgMulti) & " View '" & vDati(1) & "' ?", vbOKCancel Or vbQuestion, App.EXEName) = vbOK Then
            '                Screen.MousePointer = vbHourglass
            '                On Local Error Resume Next
            '                oDB.Views.Remove CStr(vDati(1))
            '                If Err.Number <> 0 Then
            '                    lErr = Err.Number
            '                    sErr = Err.Description
            '                End If
            '                On Local Error GoTo 0
            '                Screen.MousePointer = vbDefault
            '                If lErr <> 0 Then MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
            '                bRefresh = True
            '            End If
            '        End If
            '        Set oDB = Nothing
            '    Case 5
            '        GenerateSQL vDati(0), vDati(1), act_View
            '    Case 6
            '        LoadPermission vDati(0), vDati(1), act_View
            '    Case 8
            '        Screen.MousePointer = vbHourglass
            '        Set oDB = objServer.Databases(CStr(vDati(0)))
            '
            '        fResult.Caption = "Database '" & vDati(0) & "'" & "- View '" & vDati(1) & "'"
            '        fResult.tRes.Text = oDB.Views(CStr(vDati(1))).Text
            '        fResult.Action() = act_Null
            '        Screen.MousePointer = vbDefault
            '        fResult.Show vbModal, Me
            'End Select
            '
            'If bRefresh Then
            '    Screen.MousePointer = vbHourglass
            '    objServer.Databases(CStr(vDati(0))).Views.Refresh True
            '    LoadView CStr(vDati(0))
            '    Screen.MousePointer = vbDefault
            'End If
            
        Case act_Bck
            'If iAct = 9 Then
            '    With fRequest
            '        .Mode() = am_Date
            '        .Messages(ZLoadResString(395 + mgMulti) & ZLoadResString(396 + mgMulti)) = ZLoadResString(395 + mgMulti)
            '        .ShowValue(Format$(Now - 30, kYEAR)) = 10
            '    End With
            '    fRequest.Show vbModal, Me
            '    bConfirm = Not fRequest.Cancelled()
            '    If bConfirm Then sRet = InvertData(fRequest.ReturnValue())
            '    Unload fRequest
            '
            '    If Len(sRet) Then
            '        Screen.MousePointer = vbHourglass
            '        sRet = "USE MSDB EXEC sp_delete_backuphistory @oldest_date = '" & sRet & "'"
            '        On Local Error Resume Next
            '        Call objServer.ExecuteWithResultsAndMessages(sRet, Messages:=sErr)
            '        lErr = Err.Number
            '        If lErr <> 0 Then sErr = sErr & Err.Description
            '        On Local Error GoTo 0
            '
            '        If lErr <> 0 Then sErr = "Error " & lErr & vbLf & sErr
            '        Screen.MousePointer = vbDefault
            '        MsgBox sErr, vbInformation Or vbOKOnly, App.EXEName
            '
            '    End If
            '    Exit Sub
            '
            'ElseIf iAct = 1 Or iAct = 5 Then
            '    Screen.MousePointer = vbHourglass
            '    If iAct = 5 Then fBckD.LoadDevice vDati
            '    Screen.MousePointer = vbDefault
            '    fBckD.Show vbModal, Me
            'Else
            '    If MsgBox(ZLoadResString(17 + mgMulti) & " Device" & vbLf & vDati & vbLf & "(" & ZLoadResString(50 + mgMulti) & ")", vbCritical Or vbOKCancel, App.EXEName) = vbOK Then
            '
            '        Screen.MousePointer = vbHourglass
            '
            '        On Local Error Resume Next
            '        Call objServer.ExecuteWithResultsAndMessages("sp_dropdevice @logicalname ='" & vDati & "', @delfile = 'delfile'", Messages:=sErr)
            '
            '        lErr = Err.Number
            '        If lErr <> 0 Then sErr = sErr & Err.Description
            '        On Local Error GoTo 0
            '
            '        If lErr <> 0 Then
            '            Screen.MousePointer = vbDefault
            '            MsgBox "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
            '        End If
            '        Screen.MousePointer = vbDefault
            '    End If
            'End If
            'Screen.MousePointer = vbHourglass
            'objServer.BackupDevices.Refresh True
            'LoadBackup
            'Screen.MousePointer = vbDefault
        
    End Select
    
    If Not (oDB Is Nothing) Then
        Set oDB = Nothing
    End If
    
End Sub


Private Sub lvAutosizeControl(lv As MSComctlLib.ListView)    ' ListView)
'Size each column based on the maximum of
'EITHER the columnheader text width, or,
'if the items below it are wider, the
'widest list item in the column
Dim col2adjust As Long

    For col2adjust = 0 To lv.ColumnHeaders.Count - 1
        Call SendMessage(lv.hWnd, LVM_SETCOLUMNWIDTH, col2adjust, ByVal LVSCW_AUTOSIZE_USEHEADER)
    Next
   
End Sub


Private Sub lvAutosizeItems(lv As MSComctlLib.ListView)

  'Size each column based on the width
  'of the widest list item in the column.
  'If the items are shorter than the column
  'header text, the header text is truncated.

  'You may need to lengthen column header
  'captions to see this effect.
   Dim col2adjust As Long

   For col2adjust = 0 To lv.ColumnHeaders.Count - 1
   
      Call SendMessage(lv.hWnd, _
                       LVM_SETCOLUMNWIDTH, _
                       col2adjust, _
                       ByVal LVSCW_AUTOSIZE)
   Next
   
End Sub

Private Sub lvAutosizeMax(lv As MSComctlLib.ListView)
   
  'Because applying the LVSCW_AUTOSIZE_USEHEADER
  'message to the last column in the control always
  'sets its width to the maximum remaining control
  'space, calling SendMessage passing the last column
  'will cause the listview data to utilize the full
  'control width space. For example, if a four-column
  'listview had a total width of 2000, and the first
  'three columns each had individual widths of 250,
  'calling this will cause the last column to widen
  'to cover the remaining 1250.

  'For this message to (visually) work as expected,
  'all columns should be within the viewing rect of the
  'listview control; if the last column is wider than
  'the control the message works, but the columns
  'remain wider than the control.
   Dim col2adjust As Long
   
   col2adjust = lv.ColumnHeaders.Count - 1
   
   Call SendMessage(lv.hWnd, _
            LVM_SETCOLUMNWIDTH, _
            col2adjust, _
            ByVal LVSCW_AUTOSIZE_USEHEADER)
   
End Sub



Public Sub ShowHeaderIcon(colNo As Long, imgIconNo As Long, showImage As Long)

Dim hHeader As Long
Dim HD As HD_ITEM
   
    ListView1.ColumnHeaderIcons = imgSort
   
    'get a handle to the listview header component
    hHeader = SendMessage(ListView1.hWnd, LVM_GETHEADER, 0, ByVal 0)
    
    'set up the required structure members
    With HD
        .mask = HDI_IMAGE Or HDI_FORMAT
        .pszText = ListView1.ColumnHeaders(colNo + 1).Text
        
        If showImage Then
            .fmt = HDF_STRING Or HDF_IMAGE Or HDF_BITMAP_ON_RIGHT
            .iImage = imgIconNo
        Else
            .fmt = HDF_STRING
        End If
    
    End With
    
    'modify the header
    Call SendMessage(hHeader, HDM_SETITEM, colNo, HD)
   
End Sub




Private Sub imgSplitter_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    With imgSplitter
        picSplitter.Move .Left, .Top, .Width \ 2, .Height - 20
    End With
    picSplitter.Visible = True
    mbMoving = True
End Sub


Private Sub imgSplitter_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim sglPos As Single
    

    If mbMoving Then
        sglPos = x + imgSplitter.Left
        If sglPos < sglSplitLimit Then
            picSplitter.Left = sglSplitLimit
        ElseIf sglPos > Me.Width - sglSplitLimit Then
            picSplitter.Left = Me.Width - sglSplitLimit
        Else
            picSplitter.Left = sglPos
        End If
    End If
End Sub


Private Sub imgSplitter_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    SizeControls picSplitter.Left
    picSplitter.Visible = False
    mbMoving = False
End Sub


Sub SizeControls(x As Single)
    
    On Error Resume Next
    
    'set the width
    If x < 1500 Then x = 1500
    If x > (Me.Width - 1500) Then x = Me.Width - 1500
    
    TreeView1.Width = x 'tvTreeView.Width = X
    imgSplitter.Left = x
    ListView1.Left = x + 40
    ListView1.Width = Me.ScaleWidth - TreeView1.Width - 40
'    lblTitle(0).Width = TreeView1.Width
'    lblTitle(1).Left = ListView1.Left + 20
'    lblTitle(1).Width = lvListListView1View.Width - 40


    'set the top
  

'    If tbToolBar.Visible Then
'        TreeView1.Top = tbToolBar.Height + picTitles.Height
'    Else
'        TreeView1.Top = picTitles.Height
'    End If

    ListView1.Top = TreeView1.Top

    'set the height
    
    If sbrReplicate.Visible = True Then
        txtStatus.Top = Me.ScaleHeight - txtStatus.Height - sbrReplicate.Height
    Else
        txtStatus.Top = Me.ScaleHeight - txtStatus.Height  ' - sbrReplicate.Height
    End If

    picButtons.Top = txtStatus.Top - picButtons.Height

    
'    If sbStatusBar.Visible Then
        TreeView1.Height = ScaleHeight - tlbMain.Height - txtStatus.Height - sbrReplicate.Height - 100 ' picButtons.Top - TreeView1.Top - (Screen.TwipsPerPixelY * 6) 'Me.ScaleHeight - (picTitles.Top + picTitles.Height + sbStatusBar.Height)
        ListView1.Height = TreeView1.Height
'    Else
'        TreeView1.Height = Me.ScaleHeight - (picTitles.Top + picTitles.Height)
'    End If
    
    imgSplitter.Top = TreeView1.Top
    imgSplitter.Height = TreeView1.Height
    
    ProgressBar1.Top = sbrReplicate.Top + (Screen.TwipsPerPixelY * 2)
    ProgressBar1.Height = sbrReplicate.Height - (Screen.TwipsPerPixelY * 2)
    ProgressBar1.Left = sbrReplicate.Left
    
    'position buttons
    cmdCreateDatabase.Left = (Screen.TwipsPerPixelX * 4)
    cmdRWEBPublication.Left = cmdCreateDatabase.Left + cmdCreateDatabase.Width + (Screen.TwipsPerPixelX * 6)
    cmdRWEBSubscription.Left = cmdRWEBPublication.Left + cmdRWEBPublication.Width + (Screen.TwipsPerPixelX * 6)

    cmdBackup.Left = cmdRWEBSubscription.Left + cmdRWEBSubscription.Width + (Screen.TwipsPerPixelX * 20)
    cmdBackup.Top = cmdCreateDatabase.Top
    
    cmdRestore.Left = cmdBackup.Left + cmdBackup.Width + (Screen.TwipsPerPixelX * 6)
    cmdRestore.Top = cmdCreateDatabase.Top
    
    btnScheduleBackup.Left = cmdRestore.Left + cmdRestore.Width + (Screen.TwipsPerPixelX * 20)
    btnScheduleBackup.Top = cmdCreateDatabase.Top

End Sub

Function checkNeedLinkedServer(sPublisher As String) As Boolean
Dim bResult As Boolean
Dim minSqlVersion As Integer
Dim adc As ADODB.Connection
Dim sSql As String
Dim sVersion As String

On Error GoTo errhandler

   bResult = False
   minSqlVersion = 12      'SQL-2014

   
   sSql = "SELECT SERVERPROPERTY('productversion')"
   Set adc = CreateADOConnection(objServer, Nothing)
   If Not adc Is Nothing Then
      If adc.State = adStateOpen Then
         sVersion = adc.Execute(sSql)(0)
      End If
   End If
   
   If Len(sVersion) > 0 Then
      sVersion = Left(sVersion, InStr(1, sVersion, ".") - 1)
      If CInt(sVersion) >= minSqlVersion Then
         bResult = True
      End If
   End If
   
   If (UCase(sPublisher) = UCase(objServer.Name)) Then
      bResult = False
   End If
   
   checkNeedLinkedServer = bResult
   
exitfunction:
   adc.Close
   Set adc = Nothing
   Exit Function
   
errhandler:
   GoTo exitfunction
End Function

Function addLinkedServer(pubServerName As String) As Boolean
Dim bResult As Boolean
Dim adc As ADODB.Connection
Dim sSql As String

On Error GoTo errhandler

   bResult = False
   
   sSql = "select count(srvname) from sysservers where srvname='" & pubServerName & "'"
   Set adc = CreateADOConnection(objServer, Nothing)
   If adc.Execute(sSql)(0) = 0 Then
      sSql = "EXEC sp_addlinkedserver N'" & pubServerName & "', N'SQL Server';"
      adc.Execute sSql
   End If
   
   bResult = True
   
   addLinkedServer = bResult
   
exitfunction:
   adc.Close
   Set adc = Nothing
   Exit Function
   
errhandler:
   MsgBox "Adding " & pubServerName & " as linked server failed." & vbNewLine & Err.Description, vbExclamation + vbOKOnly, "Sql Error"
   GoTo exitfunction
End Function
