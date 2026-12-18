VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.MDIForm mdiGeois 
   BackColor       =   &H8000000C&
   Caption         =   "R-WEB"
   ClientHeight    =   6390
   ClientLeft      =   4515
   ClientTop       =   2685
   ClientWidth     =   8715
   Enabled         =   0   'False
   HelpContextID   =   22
   Icon            =   "Geois.frx":0000
   LinkTopic       =   "MDIForm1"
   ScrollBars      =   0   'False
   Begin VB.Timer TimeLoading 
      Left            =   1290
      Top             =   4095
   End
   Begin VB.Timer ResizeTimer 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   5790
      Top             =   2805
   End
   Begin VB.Timer TimerPollCrypKey 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   600
      Top             =   4080
   End
   Begin MSComctlLib.ImageList imlLessonFlag 
      Left            =   4200
      Top             =   2760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   10
      ImageHeight     =   10
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   7
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":08CA
            Key             =   "Critical"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":0D94
            Key             =   "Serious"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":125E
            Key             =   "Minor"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1728
            Key             =   "Suggestion"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1BF2
            Key             =   "Lesson"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1D84
            Key             =   "SidetrackStart"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1E66
            Key             =   "SidetrackJoinsMain"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   0
      Top             =   6090
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   7
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Bevel           =   0
            Object.Width           =   7056
            MinWidth        =   7056
            Key             =   "pnlStatus"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2646
            MinWidth        =   2646
            Key             =   "pnlWell"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2646
            MinWidth        =   2646
            Key             =   "pnlLogin"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Key             =   "pnlServer"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Key             =   "pnlDatabase"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2646
            MinWidth        =   2646
            Key             =   "pnlUnits"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2302
            MinWidth        =   2293
            Key             =   "pnlVersion"
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   60
      Top             =   2730
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      HelpCommand     =   3
      HelpContext     =   100
      HelpFile        =   "RWEB-5.chm"
      HelpKey         =   "F1"
   End
   Begin MSComctlLib.ImageList imlMainDisabled 
      Left            =   2190
      Top             =   2730
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483633
      ImageWidth      =   45
      ImageHeight     =   36
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   25
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1F48
            Key             =   "imgOpenWell"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":32BA
            Key             =   "imgEditWell"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":462C
            Key             =   "imgCuttings"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":599E
            Key             =   "imgR_SWC"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":6D10
            Key             =   "imgP_SWC"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":8082
            Key             =   "imgCoring"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":93F4
            Key             =   "imgMorningReport"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":A766
            Key             =   "imgLogging"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":BAD8
            Key             =   "imgPressures"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":CE4A
            Key             =   "imgComms"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":E1BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":F52E
            Key             =   "imgSync"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":108A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":11C12
            Key             =   "imgLessons"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":12F84
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":142F6
            Key             =   "imgDocLink"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":15668
            Key             =   "imgLWD"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":169DA
            Key             =   "imgSurvey"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":17D4C
            Key             =   "imgDiscuss"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":190BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1A430
            Key             =   "imgREX"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1B7A2
            Key             =   "img1"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1C2E4
            Key             =   "img2"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1CE26
            Key             =   "imgOpenTvsD"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1D968
            Key             =   "imgOpenFTIR"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imgStatus 
      Left            =   3030
      Top             =   2760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483633
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1E47A
            Key             =   "imgDatabase"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1EA14
            Key             =   "imgRWeb"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1EF66
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1F840
            Key             =   "imgWell"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":1FDDA
            Key             =   "imgUser"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":20374
            Key             =   "imgRulers"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2090E
            Key             =   "imgServer"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":20EA8
            Key             =   "Lesson"
            Object.Tag             =   "Lesson"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":211FA
            Key             =   "Document"
            Object.Tag             =   "Document"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2154C
            Key             =   "ToolFailure"
            Object.Tag             =   "ToolFailure"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2189E
            Key             =   "imgDelete"
            Object.Tag             =   "imgDelete"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlTabPics3 
      Left            =   780
      Top             =   2730
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   42
      ImageHeight     =   17
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   7
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":21BCA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":21F63
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":222F0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":22680
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":22A27
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":22DD5
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":23186
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlInterpolate 
      Left            =   4920
      Top             =   2730
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2354C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2365E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":23768
            Key             =   "imgSurvey"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2387A
            Key             =   "imgRefresh"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlTabPics 
      Left            =   1350
      Top             =   3600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   42
      ImageHeight     =   17
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   7
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2398C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":23D25
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":240B5
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":24437
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":247D5
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":24B86
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":24F2A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlMain 
      Left            =   3750
      Top             =   4995
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483633
      ImageWidth      =   45
      ImageHeight     =   36
      MaskColor       =   12632256
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   25
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":252E5
            Key             =   "imgOpenWell"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":26657
            Key             =   "imgEditWell"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":279C9
            Key             =   "imgCuttings"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":28D3B
            Key             =   "imgR_SWC"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2A0AD
            Key             =   "imgP_SWC"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2B41F
            Key             =   "imgCoring"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2C791
            Key             =   "imgMorningReport"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2DB03
            Key             =   "imgLogging"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":2EE75
            Key             =   "imgPressures"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":301E7
            Key             =   "imgComms"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":31559
            Key             =   "imgDetCut"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":328CB
            Key             =   "imgSync"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":33C3D
            Key             =   "imgClosedFldr"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":34FAF
            Key             =   "imgOpenFldr"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":36321
            Key             =   "imgLessons"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":37693
            Key             =   "imgDocLink"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":38A05
            Key             =   "imgLWD"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":39D77
            Key             =   "imgSurvey"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":3B0E9
            Key             =   "imgDiscuss"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":3C45B
            Key             =   "imgBitData"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":3D7CD
            Key             =   "imgREX"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":3EB3F
            Key             =   "img1"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":3FFCD
            Key             =   "img2"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":40B0F
            Key             =   "imgOpenTvsD"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Geois.frx":41C24
            Key             =   "imgOpenFTIR"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbrMain 
      Align           =   1  'Align Top
      Height          =   5070
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   8943
      ButtonWidth     =   1667
      ButtonHeight    =   1482
      AllowCustomize  =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imlMain"
      DisabledImageList=   "imlMainDisabled"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   27
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Wells"
            Key             =   "btnOpenWell"
            Object.ToolTipText     =   "Select Well to Open"
            ImageIndex      =   1
            Style           =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Edit Well"
            Key             =   "btnEditWell"
            Object.ToolTipText     =   "Well Maintenance"
            Object.Tag             =   "1"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Bit Data"
            Key             =   "btnBitData"
            Object.ToolTipText     =   "Bit Data Maintenance"
            Object.Tag             =   "1"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Cuttings"
            Key             =   "btnCuttings"
            Object.ToolTipText     =   "Cuttings Maintenance"
            Object.Tag             =   "2"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "R - SWC"
            Key             =   "btnR_SWC"
            Object.ToolTipText     =   "Rotary Sidewall Core Maintenance"
            Object.Tag             =   "4"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "P - SWC"
            Key             =   "btnP_SWC"
            Object.ToolTipText     =   "Percussion Sidewall Core Maintenance"
            Object.Tag             =   "4"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Coring"
            Key             =   "btnCoring"
            Object.ToolTipText     =   "Coring Maintenance"
            Object.Tag             =   "8"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "6 AM"
            Key             =   "btnMorningReport"
            Object.ToolTipText     =   "Daily Morning Report"
            Object.Tag             =   "16"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Logging"
            Key             =   "btnLogging"
            Object.ToolTipText     =   "Wireline Logging Maintenance"
            Object.Tag             =   "4"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pressures"
            Key             =   "btnPressures"
            Object.ToolTipText     =   "Wireline Pressure Maintenance"
            Object.Tag             =   "32"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "LWD"
            Key             =   "btnLWD"
            Object.ToolTipText     =   "Logging While Drilling"
            Object.Tag             =   "64"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   "Sync Data"
            Key             =   "btnSync"
            Object.ToolTipText     =   "Synchronize Data With Head Office"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Detail Cut"
            Key             =   "btnDetailCut"
            Object.ToolTipText     =   "Detailed Cuttings Maintenance"
            Object.Tag             =   "2"
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Well Events"
            Key             =   "btnLessons"
            Object.ToolTipText     =   "Lessons Learned"
            Object.Tag             =   "128"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Document"
            Key             =   "btnDocLink"
            Object.ToolTipText     =   "Document Linking"
            Object.Tag             =   "2048"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Surveys"
            Key             =   "btnSurvey"
            Object.ToolTipText     =   "Surveys"
            Object.Tag             =   "256"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button21 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Discuss"
            Key             =   "btnDiscuss"
            Object.ToolTipText     =   "Discussions"
            Object.Tag             =   "512"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button22 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "REX"
            Key             =   "btnREX"
            Object.ToolTipText     =   "R-WEB Query and Export"
            Object.Tag             =   "P4"
            ImageIndex      =   21
         EndProperty
         BeginProperty Button23 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button24 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "AdvReport"
            Key             =   "Reporter"
            Object.ToolTipText     =   "Reporting"
            ImageIndex      =   22
         EndProperty
         BeginProperty Button25 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "WellCAD"
            Key             =   "WellCad"
            Object.ToolTipText     =   "WellCAD"
            ImageIndex      =   23
         EndProperty
         BeginProperty Button26 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "TDC"
            Key             =   "btnOpenTvsD"
            Object.ToolTipText     =   "Time Depth Cost"
            ImageIndex      =   24
         EndProperty
         BeginProperty Button27 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "GeoMin"
            Key             =   "btnOpenFTIR"
            Object.ToolTipText     =   "GeoMin"
            ImageIndex      =   25
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuNewPlatform 
         Caption         =   "New Platform"
      End
      Begin VB.Menu mnuNewProject 
         Caption         =   "New Project"
      End
      Begin VB.Menu mnuFileNew 
         Caption         =   "&New Well"
         Tag             =   "P512"
      End
      Begin VB.Menu mnuFileCopyWell 
         Caption         =   "&Copy Well"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuFileBatchCopyWell 
         Caption         =   "&Batch Copy Well"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuNewSideTrack 
         Caption         =   "New &SideTrack"
      End
      Begin VB.Menu mnuFileDelete 
         Caption         =   "&Delete Well"
         Tag             =   "P1024"
      End
      Begin VB.Menu mnuDeleteSideTrack 
         Caption         =   "Delete SideTrac&k"
         Tag             =   "P1024"
      End
      Begin VB.Menu mnuDummy2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileImport 
         Caption         =   "Import Data"
         Begin VB.Menu mnuFileImportMud 
            Caption         =   "Drilling ASCII"
         End
         Begin VB.Menu mnuFileImportGas 
            Caption         =   "Gas ASCII"
         End
         Begin VB.Menu mnuFileImportCuttings 
            Caption         =   "Cuttings Lithology"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuFileExport 
         Caption         =   "Export Data"
      End
      Begin VB.Menu mnuFileQueryExport 
         Caption         =   "Query / Export"
         Tag             =   "P4"
         Begin VB.Menu mnuFileQueryExportNew 
            Caption         =   "New Query Template"
            Tag             =   "P4"
         End
         Begin VB.Menu mnuFileQueryExportSaved 
            Caption         =   "Saved Query Template"
            Tag             =   "P4"
         End
         Begin VB.Menu mnuFileQuerySep1 
            Caption         =   "-"
         End
         Begin VB.Menu mnuFileQueryNewSystem 
            Caption         =   "xxx"
            Index           =   0
            Tag             =   "P4"
         End
      End
      Begin VB.Menu mnudummy1 
         Caption         =   "-"
         HelpContextID   =   1410
      End
      Begin VB.Menu mnuViewConflict 
         Caption         =   "&View Conflict Log"
      End
      Begin VB.Menu mnuViewSyncHistory 
         Caption         =   "View Synchronization &History"
      End
      Begin VB.Menu mnuViewError 
         Caption         =   "View &Error Log"
      End
      Begin VB.Menu mnuViewTransactions 
         Caption         =   "View &Transaction Log"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuViewWellStatus 
         Caption         =   "View &Well Status"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileWellSketch 
         Caption         =   "Well &Sketch"
         Begin VB.Menu mnuFileViewWellSketch 
            Caption         =   "View Sketch"
         End
         Begin VB.Menu mnuFileWellSketch_Sep 
            Caption         =   "-"
         End
         Begin VB.Menu mnuFileWellSketchShowGas 
            Caption         =   "Display Gas Summary"
            Checked         =   -1  'True
         End
         Begin VB.Menu mnuFileWellSketchShowMLGas 
            Caption         =   "Display Gas Curve"
         End
         Begin VB.Menu mnuFileWellSketchInterpretiveLithology_Sep 
            Caption         =   "-"
         End
         Begin VB.Menu mnuFileWellSketchShowHoleSize 
            Caption         =   "Display Hole Size"
            Checked         =   -1  'True
         End
         Begin VB.Menu mnuFileWellSketchShowHoleComments 
            Caption         =   "Display Hole Comments"
         End
         Begin VB.Menu mnuFileWellSketchHole_Sep 
            Caption         =   "-"
         End
         Begin VB.Menu mnuFileWellSketchInterpretiveLithology 
            Caption         =   "Display Interpretive Lithology"
         End
         Begin VB.Menu mnuFileWellSketchInterpretiveLithologyActual 
            Caption         =   "Actual"
            Checked         =   -1  'True
            Visible         =   0   'False
         End
         Begin VB.Menu mnuFileWellSketchInterpretiveLithologyDefinitive 
            Caption         =   "Definitive"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuFileWellSketchInterpretiveLithologyMyInterpretation 
            Caption         =   "My Interpretation"
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuFileROP 
         Caption         =   "&ROP Avg Calculation"
         Begin VB.Menu mnuFileROPStandard 
            Caption         =   "&Standard"
            Checked         =   -1  'True
         End
         Begin VB.Menu mnuFileROPOvertime 
            Caption         =   "&Overtime"
         End
      End
      Begin VB.Menu mnuFileSetup 
         Caption         =   "&Setup"
         Enabled         =   0   'False
         Visible         =   0   'False
         Begin VB.Menu mnuFileSetupUnits 
            Caption         =   "&Units"
            Begin VB.Menu mnuUnitsSelection 
               Caption         =   "S&election"
               Enabled         =   0   'False
            End
            Begin VB.Menu mnuUnitsConversion 
               Caption         =   "&Conversion"
               Enabled         =   0   'False
            End
         End
         Begin VB.Menu mnuFileSetupUser 
            Caption         =   "User &Options"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuDummy5 
         Caption         =   "-"
         HelpContextID   =   1420
      End
      Begin VB.Menu mnuPrintSetup 
         Caption         =   "&Print Setup"
      End
      Begin VB.Menu mnuSep3 
         Caption         =   "-"
         HelpContextID   =   1430
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEditSurvey 
         Caption         =   "Sur&vey"
         Tag             =   "256"
      End
      Begin VB.Menu mnuEditPlatform 
         Caption         =   "Plat&form"
      End
      Begin VB.Menu mnuEditProject 
         Caption         =   "&Project"
      End
      Begin VB.Menu mnuEditDiscuss 
         Caption         =   "Disc&ussion"
         Tag             =   "512"
      End
      Begin VB.Menu mnuline1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEditWell 
         Caption         =   "&Well"
         Tag             =   "1"
      End
      Begin VB.Menu mnuEditSideTrack 
         Caption         =   "&SideTrack"
      End
      Begin VB.Menu mnuEdit_LessonsLearned 
         Caption         =   "&Lessons Learned"
         Tag             =   "128"
      End
      Begin VB.Menu mnuEdit_LinkedDocs 
         Caption         =   "Linked D&ocuments"
         Tag             =   "2048"
      End
      Begin VB.Menu mnuEditBitData 
         Caption         =   "&Bit Run Data"
         HelpContextID   =   1440
         Tag             =   "1"
      End
      Begin VB.Menu mnuMudLogData 
         Caption         =   "&Mudlog Data"
         Begin VB.Menu mnuEditDrillData 
            Caption         =   "&Drilling Data"
         End
         Begin VB.Menu mnuEditGasData 
            Caption         =   "&Gas Data"
         End
      End
      Begin VB.Menu mnuEditLWD 
         Caption         =   "Logging &While Drilling"
         Tag             =   "64"
      End
      Begin VB.Menu mnuEditDesc 
         Caption         =   "&Descriptions"
         Begin VB.Menu mnuEditDescCuttings 
            Caption         =   "&Cuttings"
            Tag             =   "2"
         End
         Begin VB.Menu mnuEditDescSidewall 
            Caption         =   "&Percussion SWC's"
            Tag             =   "4"
         End
         Begin VB.Menu mnuEditDescRSWC 
            Caption         =   "&Rotary SWC's"
            Tag             =   "4"
         End
         Begin VB.Menu mnuEditDescCoreChip 
            Caption         =   "C&ore Chip"
         End
      End
      Begin VB.Menu mnuEditLithology 
         Caption         =   "Lithology"
         Begin VB.Menu mnuEditLithologyDictionary 
            Caption         =   "Lithology Dictionary"
         End
         Begin VB.Menu mnuEditInterpretiveLithology 
            Caption         =   "Interpretive Setup"
         End
         Begin VB.Menu mnuLockInterpretation 
            Caption         =   "Lock Interpretation"
         End
      End
      Begin VB.Menu mnuEditElementDictionary 
         Caption         =   "Element Dictionary"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuReport 
      Caption         =   "&Reports"
      Begin VB.Menu mnuReportDaily 
         Caption         =   "&Daily Geological"
         Tag             =   "16"
      End
      Begin VB.Menu mnuReportFormation 
         Caption         =   "&Formation Tops"
      End
      Begin VB.Menu mnuReportCuttings 
         Caption         =   "&Cuttings Descriptions"
         Tag             =   "2"
      End
      Begin VB.Menu mnuReportSidewall 
         Caption         =   "&Percussion SWC's"
         Tag             =   "4"
      End
      Begin VB.Menu mnuReportRSWC 
         Caption         =   "&Rotary SWC's"
         Tag             =   "4"
      End
      Begin VB.Menu mnuReportCoreChip 
         Caption         =   "C&ore Descriptions"
         Tag             =   "8"
      End
      Begin VB.Menu mnuReportDailyOps 
         Caption         =   "&Daily Operations"
      End
      Begin VB.Menu mnuWellDiary 
         Caption         =   "W&ell Diary"
         HelpContextID   =   1450
         Visible         =   0   'False
      End
      Begin VB.Menu mnuShowReport 
         Caption         =   "S&how Evaluation"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReportUnits 
         Caption         =   "Units"
         Visible         =   0   'False
         Begin VB.Menu mnuReportUnitsSelected 
            Caption         =   "Selected Units"
         End
         Begin VB.Menu mnuReportUnitsAvailable 
            Caption         =   "Category and Units available"
         End
      End
      Begin VB.Menu mnuReportPlatform 
         Caption         =   "Plat&form / Slots"
      End
      Begin VB.Menu mnuReportWireline 
         Caption         =   "&Wireline Logging"
         Tag             =   "4"
         Begin VB.Menu mnuReportWirelineMetrics 
            Caption         =   "&Logging Metrics"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
         Begin VB.Menu mnuReportWirelineLQC 
            Caption         =   "&LQC Report"
         End
         Begin VB.Menu mnuReportWirelinePressure 
            Caption         =   "&Pressure Testing"
            Enabled         =   0   'False
            Visible         =   0   'False
            Begin VB.Menu mnuReportWirelinePressureTesting 
               Caption         =   "&Testing"
            End
            Begin VB.Menu mnuReportWirelineSampling 
               Caption         =   "&Sampling"
            End
         End
      End
      Begin VB.Menu mnuReportLWD 
         Caption         =   "&LWD"
         Tag             =   "64"
      End
      Begin VB.Menu mnuReportDST 
         Caption         =   "&DST"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReportBasic 
         Caption         =   "Well &Index Sheet"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReportWellSketch 
         Caption         =   "Well &Sketch"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuReports_LessonsLearned 
         Caption         =   "Well E&vents"
         Tag             =   "128"
      End
      Begin VB.Menu mnuReports_LinkedDocuments 
         Caption         =   "Lin&ked Documents"
         Tag             =   "2048"
      End
      Begin VB.Menu mnuReportSep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuReportReporting 
         Caption         =   "Reporting"
         Tag             =   "P32"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReportClearAutomationReport 
         Caption         =   "Clear Automation &Report"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReportAdvanceReport 
         Caption         =   "Advanced Reports"
      End
   End
   Begin VB.Menu mnuTools 
      Caption         =   "&Tools"
      Begin VB.Menu mnuHandyConversion 
         Caption         =   "Units Calculator"
      End
      Begin VB.Menu mnuToolsToolBar 
         Caption         =   "&Tool Bar"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu mnuAdmin 
      Caption         =   "&Admin"
      Begin VB.Menu mnuAuthorize 
         Caption         =   "Authorize RWEB..."
      End
      Begin VB.Menu mnuSetConnection 
         Caption         =   "Set database connection..."
      End
      Begin VB.Menu mnuSetUseLastConnection 
         Caption         =   "Use Last Connection"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuAddUser 
         Caption         =   "Add User..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuWellSecurity 
         Caption         =   "R-WEB Security..."
         Tag             =   "P1"
      End
      Begin VB.Menu mnuDailyReportPeriod 
         Caption         =   "Daily Report Period..."
      End
      Begin VB.Menu mnuAdminSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuLookup 
         Caption         =   "Lookup Tables"
         Tag             =   "P2"
         Begin VB.Menu mnuAdminLUContractorType 
            Caption         =   "Contractor Services"
         End
         Begin VB.Menu mnuAdminLUContractors 
            Caption         =   "Contractors"
         End
         Begin VB.Menu mnuAdminLUPositions 
            Caption         =   "Positions"
         End
         Begin VB.Menu mnuAdminLU_LithoType 
            Caption         =   "Lithology Type"
         End
         Begin VB.Menu mnuAdminLU_LithoDictionary 
            Caption         =   "Lithology Dictionary"
         End
         Begin VB.Menu mnuAdminLU_Basin 
            Caption         =   "Basins"
         End
         Begin VB.Menu mnuAdminLU_UserSet 
            Caption         =   "User Sets"
         End
         Begin VB.Menu mnuAdminLU_Formation 
            Caption         =   "Formations"
         End
         Begin VB.Menu mnuAdminLU_GasTypes 
            Caption         =   "Gas Types"
         End
         Begin VB.Menu mnuAdminLU_GeometryTypes 
            Caption         =   "Geometry Types"
         End
         Begin VB.Menu mnuAdminLU_Well 
            Caption         =   "Well"
            Begin VB.Menu mnuAdminLU_WellElevationTypes 
               Caption         =   "Elevation Types"
            End
            Begin VB.Menu mnuAdminLU_WellClassificationTypes 
               Caption         =   "Classification Types"
            End
         End
         Begin VB.Menu mnuAdminLU_Wireline 
            Caption         =   "Wireline"
            Begin VB.Menu mnuAdminLU_WirelineClass 
               Caption         =   "Class"
            End
            Begin VB.Menu mnuAdminLU_WirelineSubClass 
               Caption         =   "Sub Class"
            End
            Begin VB.Menu mnuAdminLU_WirelineSampleTypes 
               Caption         =   "Sample Pressure Types"
            End
            Begin VB.Menu mnuAdminLU_WirelineLogCodes 
               Caption         =   "Log Codes"
            End
            Begin VB.Menu mnuAdminLU_WirelineEventCodes 
               Caption         =   "Event Codes"
            End
         End
         Begin VB.Menu mnuAdminLU_CountryCodes 
            Caption         =   "Country Codes"
         End
         Begin VB.Menu mnuAdminLU_IntegrityCodes 
            Caption         =   "Integrity Codes"
         End
         Begin VB.Menu mnuAdminLU_LessonsLearned 
            Caption         =   "Lessons Learned"
            Begin VB.Menu mnuAdminLU_LLPrimaryCategories 
               Caption         =   "Primary Categories"
            End
            Begin VB.Menu mnuAdminLU_LLMainCategories 
               Caption         =   "Main Categories"
            End
            Begin VB.Menu mnuAdminLU_LLMinorCategories 
               Caption         =   "Minor Categories"
            End
         End
         Begin VB.Menu mnuAdminLU_LinkedDocs 
            Caption         =   "Linked Documents"
            Begin VB.Menu mnuAdminLU_LDPrimaryCategories 
               Caption         =   "Primary Categories"
            End
            Begin VB.Menu mnuAdminLU_LDMainCategories 
               Caption         =   "Main Categories"
            End
            Begin VB.Menu mnuAdminLU_LDMinorCategories 
               Caption         =   "Minor Categories"
            End
         End
         Begin VB.Menu mnuAdminLU_LWD 
            Caption         =   "LWD"
            Begin VB.Menu mnuAdminLU_LWDDataQuality 
               Caption         =   "Data Quality"
            End
            Begin VB.Menu mnuAdminLU_LWDClass 
               Caption         =   "Class"
            End
            Begin VB.Menu mnuAdminLU_LWDSubClass 
               Caption         =   "Sub Class"
            End
            Begin VB.Menu mnuAdminLU_LWDOpsCodes 
               Caption         =   "Operations Codes"
            End
            Begin VB.Menu mnuAdminLU_LWDOpsEvents 
               Caption         =   "Operations Events"
            End
            Begin VB.Menu mnuAdminLU_LWDTelemetryTypes 
               Caption         =   "Telemetry Types"
            End
            Begin VB.Menu mnuAdminLU_LWDMeasType 
               Caption         =   "Tool Measurement Types"
            End
            Begin VB.Menu mnuAdminLU_LWDToolMnemonics 
               Caption         =   "Tool Mnemonics"
            End
            Begin VB.Menu mnuAdminLU_LWDToolSpecs 
               Caption         =   "Tool Specifications"
            End
         End
         Begin VB.Menu mnuAdminLU_Survey 
            Caption         =   "Survey"
            Begin VB.Menu mnuAdminLU_SurveyTypes 
               Caption         =   "Survey Types"
            End
         End
         Begin VB.Menu mnuAdminLU_Discuss 
            Caption         =   "Discussion Categories"
         End
      End
      Begin VB.Menu mnuAdminSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAdminLogo 
         Caption         =   "Company Logo"
      End
   End
   Begin VB.Menu mnuUnits 
      Caption         =   "&Units"
      Begin VB.Menu mnuMetric 
         Caption         =   "Metric"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuImperial 
         Caption         =   "Imperial"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuAPI 
         Caption         =   "API"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuCustom 
         Caption         =   "Custom"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuUnitsOfMeasure 
         Caption         =   "Configuration..."
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelpContents 
         Caption         =   "&Contents..."
      End
      Begin VB.Menu mnuHelpINdex 
         Caption         =   "&Index..."
      End
      Begin VB.Menu mnuHelpSearch 
         Caption         =   "&Search..."
      End
      Begin VB.Menu mnuDummy7 
         Caption         =   "-"
         HelpContextID   =   1460
      End
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About..."
      End
      Begin VB.Menu mnuSep2 
         Caption         =   "-"
         HelpContextID   =   1470
         Visible         =   0   'False
      End
      Begin VB.Menu mnuHelpGeological 
         Caption         =   "&Geological"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuHelpWellsite 
         Caption         =   "&Wellsite"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "mdiGeois"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim shell32
   Dim mnuToolS
   Dim index
   Dim Value
   Dim Options
   Dim Fields
#End If

Dim ThisModule As String
Public CurrentNode As MSComctlLib.Node
Dim frm_Lookup As frmLookupMaint
Public rsWell As ADODB.Recordset
Dim rsLU As ADODB.Recordset
Dim sLU_ListTxt As String
Dim sLU_SQL As String

Private lWinState As Long
Private lWinTop As Long
Private lWinLeft As Long
Private lWinWidth As Long
Private lWinHeight As Long
Private allowREXAccess As Boolean
Private loadReportingAwal As Boolean 'YFC202505 Set flag load awal reporting (for handle reporting.config message if created yet)


'ARS-20120725 ex ARS-20120718
'we use a timer control to give crypkey a heartbeat. the max value of timer.interval is 65535 ms == 1 minute,
'it will make a rweb lagged when client using a network license and license will be checked every 1 minute.
'to make a heartbeat interval longer than 1 minute, we use timerMultiplier variable.
'timerMultiplier cannot exceeds 5 minute, because crypkey service will release its used license if there is no
'heartbeat in 5 minutes.
Private Const timerMultiplier As Integer = 3    'this value represent a minute
Private timerCounter As Integer
'end of ARS-20120725 ex ARS-20120718

Private objMngr As LogManager
Private objTvsD As Object   'ARS-20130504
Private objFTIR As Object   'ARS-20140514

Private WithEvents licenseManager As RWebLicenseManager
Attribute licenseManager.VB_VarHelpID = -1

'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Get Setting from config file
'ER-20140925-2.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Get Setting from config file
'ER-20140925-3.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Set Setting to ROP Overtime
'ER-20140925-4.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Set Setting to ROP Avg Standard


Private Const CSIDL_DESKTOP = &H0 '// The Desktop - virtual folder
Private Const CSIDL_PROGRAMS = 2 '// Program Files
Private Const CSIDL_CONTROLS = 3 '// Control Panel - virtual folder
Private Const CSIDL_PRINTERS = 4 '// Printers - virtual folder
Private Const CSIDL_DOCUMENTS = 5 '// My Documents
Private Const CSIDL_FAVORITES = 6 '// Favourites
Private Const CSIDL_STARTUP = 7 '// Startup Folder
Private Const CSIDL_RECENT = 8 '// Recent Documents
Private Const CSIDL_SENDTO = 9 '// Send To Folder
Private Const CSIDL_BITBUCKET = 10 '// Recycle Bin - virtual folder
Private Const CSIDL_STARTMENU = 11 '// Start Menu
Private Const CSIDL_DESKTOPFOLDER = 16 '// Desktop folder
Private Const CSIDL_DRIVES = 17 '// My Computer - virtual folder
Private Const CSIDL_NETWORK = 18 '// Network Neighbourhood - virtual folder
Private Const CSIDL_NETHOOD = 19 '// NetHood Folder
Private Const CSIDL_FONTS = 20 '// Fonts folder
Private Const CSIDL_SHELLNEW = 21 '// ShellNew folder
Private Const CSIDL_APPDATA = 26 '//App Data User
Private Const CSIDL_COMMONAPPDATA = &H23 '//Common App Data

Private Sub DeleteSideTrack()
Dim iResponse As Integer
Dim iCheck As Integer
Dim sSql As String
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String
Dim sDelWellID As String
Dim sDelHoleId As String
Dim sDelWelName As String
Dim IsDeletingSidetrack As Boolean
Dim sWellName As String
Dim sSidetrackName As String
Dim sDeleteMsgCaption As String
Dim sDeleteMsg As String



   bDeleteWell = True
   IsDeletingSidetrack = False
       
   ShowStatus ("Preparing to delete well data...")
   'WellID = wid(1, lstSelectWell.ListIndex + 1)
   'HoleId = wid(2, lstSelectWell.ListIndex + 1)
   'bMain = wid(3, lstSelectWell.ListIndex + 1) = 1
   mdiGeois.rsWell.Filter = "[Hole_ID]=" & SqlChar(Mid$(mdiGeois.CurrentNode.Key, 2))
   sDelWellID = mdiGeois.rsWell.Fields("Well_Id").Value
   sDelHoleId = mdiGeois.rsWell.Fields("Hole_ID").Value
   sDelWelName = mdiGeois.rsWell.Fields("WellName").Value
   sWellName = sDelWelName
   
   If mdiGeois.rsWell.Fields("Type").Value Then   'Is sidetrack?
      sDelWelName = sDelWelName & " " & mdiGeois.rsWell.Fields("Hole").Value
      sSidetrackName = mdiGeois.rsWell.Fields("Hole").Value
      IsDeletingSidetrack = True
      ShowStatus ("Preparing to delete sidetrack data...")
   End If
           
   If Not IsDeletingSidetrack Then
      sDeleteMsgCaption = "Delete Well"
   Else
      sDeleteMsgCaption = "Delete Sidetrack"
   End If
   
            
   sDeleteMsg = "Are you Absolutely certain you want to " & vbCrLf & vbCrLf
   If IsDeletingSidetrack Then
      sDeleteMsg = sDeleteMsg & "DELETE ALL data for Sidetrack '" & Trim(sSidetrackName) & "' on Well '" & sWellName & "'?"
   Else
      sDeleteMsg = sDeleteMsg & "DELETE ALL Data for Well '" & Trim(sDelWelName) & "'?"
   End If
   iResponse = MsgBox(sDeleteMsg _
      , vbYesNo + vbQuestion, sDeleteMsgCaption)
   
   If iResponse = vbYes Then
      iCheck = MsgBox("Do you REALLY want to do this?", vbYesNo + vbQuestion, sDeleteMsgCaption & "!!!!")
      If iCheck = vbYes Then
        
         Screen.MousePointer = vbHourglass
         
         If IsDeletingSidetrack Then
            ShowStatus ("Deleting sidetrack data...")
         Else
            ShowStatus ("Deleting well data...")
         End If
         
         RWEB_Open
         
         cnRweb.BeginTrans
         bInTrans = True
            
            'x'Delete the hole record (tblsidetrack)
            'xssql = "DELETE FROM tblSideTrack WHERE HoleID = " & SqlChar(HoleId)
            'xcnRweb.Execute ssql
            'x
            'x'If this is the main hole, delete this, too
            'xIf mdiGeois.rsWell!Type = False Then
            'x    ssql = "DELETE FROM Well_Table WHERE Seq = " & SqlChar(WellID)
            'x    cnRweb.Execute ssql
            'xEnd If
            
         'Delete the Well
         If mdiGeois.rsWell.Fields("Type").Value = False Then
                'If this is the main hole, delete this, too
                'NavDeleteForeignKey "Well_Table", WellID, 0, False, True
            If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
               NavDeleteForeignKey "Well_Table", sDelWellID, 0, False, True
            Else
               'wyn 05/08/2003
               sSql = "DELETE FROM Well_User_Sec WHERE Well_ID = " & SqlChar(sDelWellID) 'WellID)
               cnRweb.Execute sSql
               
               sSql = "DELETE FROM Well_Table WHERE Seq = " & SqlChar(sDelWellID) 'WellID)
               cnRweb.Execute sSql
            End If
               
            sSql = "DELETE FROM MUD_DATA WHERE Well_ID = " & SqlChar(sDelWellID) 'WellID)
            On Error Resume Next
            cnRweb.Execute sSql
            On Error GoTo 0
         
         Else
            'Delete the hole record (tblsidetrack)
            If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
               NavDeleteForeignKey "tblSideTrack", sDelHoleId, 0, False, True
            Else
               sSql = "DELETE FROM tblSideTrack WHERE HoleID = " & SqlChar(sDelHoleId) 'HoleId)
               cnRweb.Execute sSql
            End If
               
            sSql = "DELETE FROM MUD_DATA WHERE Hole_ID = " & SqlChar(sDelHoleId) 'HoleId)
            On Error Resume Next
            cnRweb.Execute sSql
            On Error GoTo 0

         End If
            
         
         'AS-20141216
         'delete non-pressure view (tvsd, geomin etc)
         deleteNonPressureView sDelHoleId    'read remark in it
         'end-of AS-20141216
            
         cnRweb.CommitTrans
         bInTrans = False
            
         RWEB_Close
            
         '  this will set the dropdown list to show no selected well
         '  next time this form is loaded
         If sDelHoleId = Current.Well.HoleID Then
            WellSelected False
            Current.Well.ID = "{00000000-0000-0000-0000-000000000000}"
            Current.Well.HoleID = "{00000000-0000-0000-0000-000000000000}"
            
'            mnuDeleteSideTrack.Enabled = False
'            mnuNewSideTrack.Enabled = False
            
            bWellOpen = False
            
            If IsFormLoaded("frmWellSketch") Then
               Unload frmWellSketch
            End If
         Else
            'Update Well Sketch
            Screen.MousePointer = vbHourglass
            ShowStatus ("Updating Well Sketch...")
            If IsFormLoaded("frmWellSketch") Then
                  With frmWellSketch
                     .GetWellData
                     .GetFormationData
                     .GetCasingData
                     .GetPlugData
                     .GetTargetData
                     
                     .GetLoggingData
                     .GetCoringData
                     .GetCuttingsData
                     .GetLithoData  'ARS-20131007
                     .GetFTIRData   'ARS-20140514
                     .GetGasData
                     .GetBitRunData
                     .GetLWDData
                     .GetMudData
                     
                     .GetLessonData
                     
                     .DetermineDepthScale
                     
                     .DrawSketch .picSketch
                  End With
            End If
            Screen.MousePointer = vbDefault
            ShowStatus ("Ready")
         End If
               
         'If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
             frmSelectWell.ReLoad
'            If HoleId = "{00000000-0000-0000-0000-000000000000}" Then
'               mnuDeleteSideTrack.Enabled = False
'               mnuNewSideTrack.Enabled = False
'            End If
         'Else
         '    ShowWellPanel
         'End If
            
      End If
   End If
    
exit_sub:
   Screen.MousePointer = vbDefault
   ShowStatus ("")
   RWEB_Close
   Exit Sub
    
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   If bInTrans Then
      cnRweb.RollbackTrans
      bInTrans = False
   End If
   
   LogError lErr, sErr, Me.Name & ".DeleteSideTrack"
   Resume exit_sub
End Sub


Private Sub deleteNonPressureView(ByVal sDelHoleId)
   'AS-20141216
   'delete non-pressure view (tvsd, geomin etc)
   'since their relation to holeId is not normal (usualy by WRAuto field, but these view hold
   'holeID info in WLPView_DataRun.DataID), so we need to execute these lines below
   
   Dim strDelViewID As String
   Dim sSql As String
   Dim adrViews As ADODB.Recordset
   
   sSql = "Select WLPView.PVAuto from WLPView inner join WLPView_DataRun on " & _
          "WLPView.PVAuto = WLPView_DataRun.PVAuto " & _
          "where WLPView.WRAuto is null and WLPView_DataRun.DataID = " & SqlGUID(sDelHoleId)
   
   Set adrViews = New ADODB.Recordset
   adrViews.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
   If Not adrViews.EOF Then
      Do While Not adrViews.EOF
         strDelViewID = CStr(adrViews("PVAuto"))
         NavDeleteForeignKey "WLPView", strDelViewID, 0, False, True
      
         adrViews.MoveNext
      Loop
   End If

End Sub

Private Sub UpdateUOM_Setting()
    OpenSettingsRS sLocalPath
    UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", Cur_DisplayUnit
    SaveSettingsRS
    CloseSettingsRS

    UpdateParentHoles

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetWellData
         .GetFormationData
         .GetCasingData
         .GetPlugData
         .GetTargetData
         
         .GetBitRunData
         .GetLoggingData
         .GetCoringData
         .GetCuttingsData
         .GetLithoData 'ARS-20131007
         .GetFTIRData   'ARS-20140514
         .GetGasData
         .GetLWDData
         .GetMudData
         .GetDeviationData
         .GetLessonData
         
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

End Sub


Public Sub WellSelected(bSelect As Boolean)
Dim aButton As MSComctlLib.Button
    
    If bSelect Then
        bWellOpen = True
        mnuFile.Visible = True
        mnuEdit.Visible = True
        mnuReport.Visible = True
        mnuToolS.Visible = True
        mnuHelp.Visible = True
        
     '  scmdOpenWell.Enabled = False
'        scmdEditWell.Enabled = True
        mdiGeois.mnuEditWell.Enabled = True
        mdiGeois.mnuEditSideTrack.Enabled = True
        mdiGeois.mnuEditDesc.Enabled = True
        mdiGeois.mnuEdit_LessonsLearned.Enabled = True
        mdiGeois.mnuEdit_LinkedDocs.Enabled = True
        mdiGeois.mnuEditBitData.Enabled = True
        mdiGeois.mnuEditLWD.Enabled = True
        mdiGeois.mnuMudLogData.Enabled = True
        mdiGeois.mnuEditSurvey.Enabled = True
        mdiGeois.mnuEditDiscuss.Enabled = True
        mdiGeois.mnuEditPlatform.Enabled = True
        'mdiGeois.mnuEditProject.Enabled = True
'        scmdMorningReport.Enabled = True
'        scmdCore.Enabled = True
'        scmdPSWC.Enabled = True
'        scmdSideWallCores.Enabled = True
'        scmdCuttingsDescriptions.Enabled = True
'        scmdWirelineLogging.Enabled = True
'        scmdPressures.Enabled = True
        
        mdiGeois.mnuEditInterpretiveLithology.Enabled = True
        
        For Each aButton In tbrMain.Buttons
            aButton.Enabled = True
        Next
         tbrMain.Buttons("btnSync").Enabled = bReplSubscription
        'tbrMain.Buttons("btnOpenWell").Enabled = scmdOpenWell.Enabled
        'tbrMain.Buttons("btnDetailCut").Enabled = False
        

        ManageUserPermission
        
    
        'mdiGeois.Caption = sAppName & " - " & Current.Well.Name
        mdiGeois.StatusBar1.Panels("pnlWell").Text = Current.Well.Name
    
         GetWellElevationCode Current.Well.ID
    Else
        bWellOpen = False
        mnuFile.Visible = True
   '    mnuEdit.Visible = False
        mdiGeois.mnuEditWell.Enabled = False
        mdiGeois.mnuEditSideTrack.Enabled = False
        mdiGeois.mnuEditDesc.Enabled = False
        mdiGeois.mnuEdit_LessonsLearned.Enabled = False
        mdiGeois.mnuEdit_LinkedDocs.Enabled = False
        mdiGeois.mnuEditBitData.Enabled = False
        mdiGeois.mnuEditLWD.Enabled = False
        mdiGeois.mnuMudLogData.Enabled = False
        mdiGeois.mnuEditSurvey.Enabled = False
        mdiGeois.mnuEditDiscuss.Enabled = False
        mdiGeois.mnuEditPlatform.Enabled = False
        'mdiGeois.mnuEditProject.Enabled = False
        
        mnuReport.Visible = False
        mnuToolS.Visible = True
        mnuHelp.Visible = True
        
      ' scmdOpenWell.Enabled = False
'        scmdEditWell.Enabled = False
'        scmdCore.Enabled = False
'        scmdMorningReport.Enabled = False
'        scmdSideWallCores.Enabled = False
'        scmdPSWC.Enabled = False
'        scmdCuttingsDescriptions.Enabled = False
'        scmdWirelineLogging.Enabled = False
'        scmdPressures.Enabled = False
        
        mdiGeois.mnuEditInterpretiveLithology.Enabled = False
        
        For Each aButton In tbrMain.Buttons
            aButton.Enabled = False
        Next
        On Error Resume Next
        tbrMain.Buttons("btnOpenWell").Enabled = True
        tbrMain.Buttons("btnSync").Enabled = bReplSubscription
                
        'mdiGeois.Caption = sAppName
        mdiGeois.StatusBar1.Panels("pnlWell").Text = "No well selected"
        
        Current.Well.ElevationCode = ""
    End If
    
    'TODO:
   mnuFileNew.Enabled = bWriteOK And objCurrentUser.HasAccess(PDSISecurity2.AddNewWell)      'Don't allow NEW if ReadOnly
   mnuReportClearAutomationReport.Enabled = bWriteOK And objCurrentUser.HasAccess(PDSISecurity2.AddNewWell)
   If bSelect Then
      mnuFileCopyWell.Enabled = bWriteOK
      mnuFileBatchCopyWell.Enabled = bWriteOK
      mnuFileImport.Enabled = bWriteOK    'Don't allow IMPORT if ReadOnly
      mnuFileExport.Enabled = False    'Don't allow EXPORT if ReadOnly
      mnuFileExport.Visible = False
      mnuFileQueryExport.Enabled = bWriteOK 'Don't allow Query/EXPORT if ReadOnly
      
   Else
      mnuFileCopyWell.Enabled = False
      mnuFileBatchCopyWell.Enabled = False
      mnuFileImport.Enabled = False
      mnuFileExport.Enabled = False
      mnuFileExport.Visible = False
      mnuFileQueryExport.Enabled = False
   End If
   
   mnuViewConflict.Enabled = bReplSubscription
   mnuViewSyncHistory.Enabled = bReplSubscription
End Sub


Private Sub MDIForm_Load()

Dim sServer As String
Dim sDatabase As String
Dim sSetting As String

Dim oReport As PDSIReport.StdFunctions ' Object 'PDSIReport.StdFunctions 'Object

   'YFC20250115 Setting awal saat load pertama x rweb5 reporting module set belum di akses
   loadReportingAwal = False
   
   FontFormControls Me
   'LogMode=0 - Source
   'LogMode=1 - EXE
   If App.LogMode = 0 Then
      mnuSetUseLastConnection.Visible = True
      mnuSetUseLastConnection.Enabled = True
   Else
      mnuSetUseLastConnection.Enabled = False
      mnuSetUseLastConnection.Visible = False
   End If
   
   
   
   Set oReport = Nothing
   On Error Resume Next
   Set oReport = New PDSIReport.StdFunctions ' CreateObject("PDSIReport.StdFunctions")
   mnuReportReporting.Enabled = (Err.Number = 0)
   On Error GoTo 0
   
   ReleaseObject oReport
   
   OpenSettingsRS sLocalPath
  
   lWinState = GetSettingFromRS(App.Title, "MainWin", "State", "-1")
   lWinLeft = GetSettingFromRS(App.Title, "MainWin", "Left", "-1")
   lWinWidth = GetSettingFromRS(App.Title, "MainWin", "Width", "-1")
   lWinTop = GetSettingFromRS(App.Title, "MainWin", "Top", "-1")
   lWinHeight = GetSettingFromRS(App.Title, "MainWin", "Height", "-1")
   
   ToolbarButtonsDialog.SetDefaults
   
   ToolbarButtonsDialog.AllButtons = GetSettingFromRS("RWeb", "MainWin", "Buttons", ToolbarButtonsDialog.AllButtons)
   
   SetButtonVisibility
   
   mnuEditLithologyDictionary.Visible = bIsVersion5_14
   tbrMain.Buttons(26).Visible = bIsVersion5_14
   
   mnuFileWellSketchInterpretiveLithology.Visible = bUseInterpretiveLithology
   mnuFileWellSketchInterpretiveLithology_Sep.Visible = bUseInterpretiveLithology
   If Not (bUseLithologyLog Or bUseInterpretiveLithology) Then
      mnuEditLithology.Visible = False
   Else
      mnuEditLithologyDictionary.Visible = bUseLithologyLog
      mnuEditInterpretiveLithology.Visible = bUseInterpretiveLithology
   End If
   
   'UpdateSettingInRS App.Title, "MainWin", "State", CStr(lWinState)
   'UpdateSettingInRS App.Title, "MainWin", "Left", CStr(lWinLeft)
   'UpdateSettingInRS App.Title, "MainWin", "Width", CStr(lWinWidth)
   'UpdateSettingInRS App.Title, "MainWin", "Top", CStr(lWinTop)
   'UpdateSettingInRS App.Title, "MainWin", "Height", CStr(lWinHeight)
   'SaveSettingsRS
   CloseSettingsRS
   
   If lWinState <> 0 Then
      ShowWindow Me.hwnd, SW_SHOWMAXIMIZED
   Else
      'TODO: check number of monitors
      Me.Move lWinLeft, lWinTop, lWinWidth, lWinHeight
   End If
   
   
'Exit Sub
    With StatusBar1
    
        .Panels("pnlVersion").Picture = imgStatus.ListImages("imgRWeb").Picture
        .Panels("pnlVersion").Text = "Vers " & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision)
        
        .Panels("pnlStatus").Picture = imgStatus.ListImages("imgDatabase").Picture
        
        .Panels("pnlServer").Picture = imgStatus.ListImages("imgServer").Picture
        .Panels("pnlServer").ToolTipText = "Connected Database Server"
        
        .Panels("pnlDatabase").Picture = imgStatus.ListImages("imgDatabase").Picture
        .Panels("pnlDatabase").ToolTipText = "Connected Database"
        
        .Panels("pnlWell").Picture = imgStatus.ListImages("imgWell").Picture
        .Panels("pnlWell").ToolTipText = "Currently Open Well"
        
        .Panels("pnlLogin").Picture = imgStatus.ListImages("imgUser").Picture
        .Panels("pnlLogin").ToolTipText = "Logged In User"
        .Panels("pnlUnits").Picture = imgStatus.ListImages("imgRulers").Picture
    End With


    'With tbrMain
        '.Appearance = cc3D 'Flat
        '.BorderStyle = ccNone
        '.Style = tbrFlat
        '.AllowCustomize = False 'True
        '.ImageList = imlMain
        '.DisabledImageList = imlMainDisabled
    'End With
    
        
   ' CoolBar1.Refresh

    mdiGeois.Caption = sAppName
    
    'mdiGeois.mnuWellSecurity.Enabled = True
    
End Sub

Private Sub ApplyCrypkeyModularSecurity()
   #If USEMODULARLICENSE = 0 Then
        Exit Sub
    #End If
   
'   Const EditWell = 1
'   Const BitData = 2
'   Const Cuttings = 3
'   Const REX = 4
'   Const TimeVsDepth = 5
'   Const WellCad = 6
'   Const FTIR = 7
'   Const Reporting = 8
   
'   Const RWeb = 1
   Const WellCad = 1
   Const FTIR = 2
   
   Dim i As Integer
   
   For i = 1 To UBound(Authorize.objLicense.LicenseOption.Options)
   
      Select Case i
      
'         Case EditWell:
'            tbrMain.Buttons("btnEditWell").Enabled = Authorize.objLicense.LicenseOption.options(EditWell)
'         Case BitData:
'            tbrMain.Buttons("btnBitData").Enabled = Authorize.objLicense.LicenseOption.options(BitData)
'         Case Cuttings:
'            tbrMain.Buttons("btnCuttings").Enabled = Authorize.objLicense.LicenseOption.options(Cuttings)
'         Case REX:
'            tbrMain.Buttons("btnREX").Enabled = Authorize.objLicense.LicenseOption.options(REX)
'         Case TimeVsDepth:
'            tbrMain.Buttons("btnOpenTvsD").Enabled = Authorize.objLicense.LicenseOption.options(TimeVsDepth)
         Case WellCad:
            tbrMain.Buttons("WellCad").Enabled = Authorize.objLicense.LicenseOption.Options(WellCad)
         Case FTIR:
            tbrMain.Buttons("btnOpenFTIR").Enabled = Authorize.objLicense.LicenseOption.Options(FTIR)
            
      End Select
      
   
   Next
   
   
   
   
End Sub

'Abstract   : Arrange UI (menu, toolbar, buttons) reflecting current logged on user's permissions.
Private Sub ManageUserPermission()
    
    ManageToolbarPermission
    ManageMenuPermission
    
    
    'Set variable uses by Rob to set read or write for each form (it's easier than re-code)
    modMain.blnWriteBitData = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.EditWell)
    modMain.blnWriteCoring = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Coring)
    modMain.blnWriteCuttings = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Cuttings)
    modMain.blnReadDiscussions = objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Discuss)
    modMain.blnWriteDiscussions = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Discuss)
    modMain.blnReadLessons = objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Lessons)
    modMain.blnWriteLessons = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Lessons)
    modMain.blnWriteLWD = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.LWD)
    modMain.blnReadMorningReport = objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.MorningReport)
    modMain.blnWriteMorningReport = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.MorningReport)
    modMain.blnReadPSWC = objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.WirelineLogging)
    modMain.blnWritePSWC = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.WirelineLogging)
    modMain.blnWriteRSWC = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.WirelineLogging)
    modMain.blnWriteSurveys = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Surveys)
    modMain.blnWriteWellMaint = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.EditWell)
    modMain.blnWriteLogging = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.WirelineLogging)
    modMain.blnWritePressure = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Pressures)
    modMain.blnWriteLinkedDocument = objCurrentUser.CanWriteModule(Current.Well.ID, PDSISecurity2.Document)
    modMain.blnReadLinkedDocument = objCurrentUser.CanReadModule(Current.Well.ID, PDSISecurity2.Document)
    
    
    ApplyCrypkeyModularSecurity  'AS-20140418
End Sub

' ## Due to the instantiation of an object within the subroutine itself
' ## the error handler is contained separately to correctly catch the error
' ## rather than getting a system message.

'Abstract   : Enable or disable toolbar buttons depends on user permission.
Public Sub ManageToolbarPermission()

    Dim objButton As MSComctlLib.Button '//, objPermission As UserPermission
    For Each objButton In tbrMain.Buttons
      If (objButton.Key = "btnSync") Then
          'if not replicating, set button to false and process next button
          'because sync button currently is not part of "secure" buttons
        objButton.Enabled = bReplSubscription
      Else
        If IsNumeric(objButton.Tag) Then
            objButton.Enabled = objCurrentUser.CanReadModule(Current.Well.ID, objButton.Tag) _
                Or objCurrentUser.CanWriteModule(Current.Well.ID, objButton.Tag)
        ElseIf IsUserPermissionTag(objButton.Tag) Then
            '//objPermission = GetUserPermissionIdFromTag(objButton.Tag)
            objButton.Enabled = objCurrentUser.HasAccess(GetUserPermissionIdFromTag(objButton.Tag))
            allowREXAccess = objButton.Enabled
            'objButton.Enabled = objCurrentUser.HasAccess(GetUserPermissionIdFromTag(objButton.Tag))
        Else
            objButton.Enabled = True
        End If
      End If
    Next objButton
    
'On Error GoTo myerror
'Dim objMS As New clsModuleUser
    
'    ' ## Open permissions for the current user
'    objMS.OpenModuleSecuritySettings modMain.gUserID, modMain.cnRweb.ConnectionString
'
'    ' ## Check security on Bit Data module
'    tbrMain.Buttons.Item("btnBitData").Enabled = objMS.GetReadStatusByName("BITDATA")
'    modMain.blnWriteBitData = objMS.GetWriteStatusByName("BITDATA")
'    mnuEditBitData.Enabled = tbrMain.Buttons.Item("btnBitData").Enabled
'
'    ' ## Check security on Coring module
'    tbrMain.Buttons.Item("btnCoring").Enabled = objMS.GetReadStatusByName("CORING")
'    modMain.blnWriteCoring = objMS.GetWriteStatusByName("CORING")
'    mnuEditDescCoreChip.Enabled = tbrMain.Buttons.Item("btnCoring").Enabled
'    mnuReportCoreChip.Enabled = tbrMain.Buttons.Item("btnCoring").Enabled
'
'    ' ## Check security on Cuttings module
'    tbrMain.Buttons.Item("btnCuttings").Enabled = objMS.GetReadStatusByName("CUTTINGS")
'    modMain.blnWriteCuttings = objMS.GetWriteStatusByName("CUTTINGS")
'    mnuReportCuttings.Enabled = tbrMain.Buttons.Item("btnCuttings").Enabled
'    mnuEditDescCuttings.Enabled = tbrMain.Buttons.Item("btnCuttings").Enabled
'
'    ' ## Check security on Discussions module
'    modMain.blnReadDiscussions = objMS.GetReadStatusByName("DISCUSSIONS")
'    modMain.blnWriteDiscussions = objMS.GetWriteStatusByName("DISCUSSIONS")
'    tbrMain.Buttons.Item("btnDiscuss").Enabled = modMain.blnReadDiscussions
'    mnuEditDiscuss.Enabled = modMain.blnReadDiscussions
'
'    ' ## Check security on Lessons Learned module
'    modMain.blnReadLessons = objMS.GetReadStatusByName("LESSONS")
'    modMain.blnWriteLessons = objMS.GetWriteStatusByName("LESSONS")
'    tbrMain.Buttons.Item("btnLessons").Enabled = modMain.blnReadLessons
'    mnuEdit_LessonsLearned.Enabled = modMain.blnReadLessons
'    mnuReports_LessonsLearned.Enabled = modMain.blnReadLessons
'
'    ' ## Check security on LWD module
'    tbrMain.Buttons.Item("btnLWD").Enabled = objMS.GetReadStatusByName("LWD")
'    modMain.blnWriteLWD = objMS.GetWriteStatusByName("LWD")
'    mnuEditLWD.Enabled = tbrMain.Buttons.Item("btnLWD").Enabled
'    mnuReportLWD = tbrMain.Buttons.Item("btnLWD").Enabled
'
'    ' ## Check security on Morning Report module
'    modMain.blnReadMorningReport = objMS.GetReadStatusByName("MORNINGREPORT")
'    modMain.blnWriteMorningReport = objMS.GetWriteStatusByName("MORNINGREPORT")
'    tbrMain.Buttons.Item("btnMorningReport").Enabled = modMain.blnReadMorningReport
'    mnuReportDaily.Enabled = modMain.blnReadMorningReport
'
'    ' ## Check security on Percussion SWC module
'    modMain.blnReadPSWC = objMS.GetReadStatusByName("PSWC")
'    modMain.blnWritePSWC = objMS.GetWriteStatusByName("PSWC")
'    tbrMain.Buttons.Item("btnP_SWC").Enabled = modMain.blnReadPSWC
'    mnuEditDescSidewall.Enabled = modMain.blnReadPSWC
'    mnuReportSidewall.Enabled = modMain.blnReadPSWC
'
'    ' ## Check security on Rotary SWC module
'    tbrMain.Buttons.Item("btnR_SWC").Enabled = objMS.GetReadStatusByName("RSWC")
'    modMain.blnWriteRSWC = objMS.GetWriteStatusByName("RSWC")
'    mnuEditDescRSWC.Enabled = tbrMain.Buttons.Item("btnR_SWC").Enabled
'    mnuReportRSWC.Enabled = tbrMain.Buttons.Item("btnR_SWC").Enabled
'
'    ' ## Check security on Surveys module
'    tbrMain.Buttons.Item("btnSurvey").Enabled = objMS.GetReadStatusByName("SURVEYS")
'    modMain.blnWriteSurveys = objMS.GetWriteStatusByName("SURVEYS")
'    mnuEditSurvey.Enabled = tbrMain.Buttons.Item("btnSurvey").Enabled
'
'    ' ## Check security on Well Maintenance module
'    tbrMain.Buttons.Item("btnEditWell").Enabled = objMS.GetReadStatusByName("EDITWELL")
'    modMain.blnWriteWellMaint = objMS.GetWriteStatusByName("EDITWELL")
'    mnuEditWell.Enabled = tbrMain.Buttons.Item("btnEditWell").Enabled
'
'    ' ## Check security on Wireline Logging module
'    tbrMain.Buttons.Item("btnLogging").Enabled = objMS.GetReadStatusByName("LOGGING")
'    modMain.blnWriteLogging = objMS.GetWriteStatusByName("LOGGING")
'    mnuReportWireline.Enabled = tbrMain.Buttons.Item("btnLogging").Enabled
'
'    ' ## Check security on Wireline Pressure module
'    tbrMain.Buttons.Item("btnPressures").Enabled = objMS.GetReadStatusByName("PRESSURE")
'    modMain.blnWritePressure = objMS.GetWriteStatusByName("PRESSURE")
'
'
'    ' ## Check if all the sub menu items are disabled and if so disable the parent menu
'    mnuEditDesc.Enabled = (mnuEditDescCuttings.Enabled Or mnuEditDescSidewall.Enabled _
'    Or mnuEditDescRSWC Or mnuEditDescCoreChip)
'
'
'    ' ## Clean up resources
'    objMS.CloseModuleSecuritySettings
'    Exit Sub
'myerror:
'    ' ## Give user feedback and exit the program
'    MsgBox "This version of R-WEB requires PDSISecurity.dll version 2.0 or higher.", vbInformation, "Security Problem"
'    End
End Sub

Public Sub ManageMenuPermission()
    
    On Error Resume Next
    
    Dim obj As Control
    For Each obj In Me.Controls
      If TypeOf obj Is Menu Then
         If IsNumeric(obj.Tag) Then
            obj.Enabled = objCurrentUser.CanReadModule(Current.Well.ID, obj.Tag) _
                Or objCurrentUser.CanWriteModule(Current.Well.ID, obj.Tag)
         ElseIf IsUserPermissionTag(obj.Tag) Then
            obj.Enabled = objCurrentUser.HasAccess(GetUserPermissionIdFromTag(obj.Tag))
            If obj.Name = "mnuFileDelete" And obj.Enabled Then
               obj.Enabled = (CurrentNode.Tag <> "P" And CurrentNode.Key <> "root")
            ElseIf obj.Name = "mnuDeleteSideTrack" And obj.Enabled Then
                obj.Enabled = (CurrentNode.Tag <> "P" And CurrentNode.Key <> "root" And CurrentNode.Tag <> "Main")
            End If
         End If
      End If
    Next obj
    
    '## Check if all the sub menu items are disabled and if so disable the parent menu
    mnuEditDesc.Enabled = (mnuEditDescCuttings.Enabled _
                            Or mnuEditDescSidewall.Enabled _
                            Or mnuEditDescRSWC Or mnuEditDescCoreChip)
                            
End Sub

Private Function GetUserPermissionIdFromTag(ByVal ControlTag As Variant) As PDSISecurity2.UserPermission
    
    Dim lngTagLength As Long, strTag As String
    strTag = Trim$(ControlTag)
    lngTagLength = Len(strTag)
    
    Dim strTagEnd As String
    strTagEnd = Mid$(strTag, 2, lngTagLength - 1)
    
    GetUserPermissionIdFromTag = CInt(strTagEnd)
    
End Function

Private Function IsUserPermissionTag(ByVal ControlTag As Variant) As Boolean
    
    IsUserPermissionTag = False
    
    Dim lngTagLength As Long, strTag As String
    strTag = Trim$(ControlTag)
    lngTagLength = Len(strTag)
    
    If lngTagLength = 0 Then
        Exit Function
    End If
    
    If Left$(strTag, 1) <> "P" Then
        Exit Function
    End If
    
    Dim strTagEnd As String
    strTagEnd = Mid$(strTag, 2, lngTagLength - 1)
    
    If Not IsNumeric(strTagEnd) Then
        Exit Function
    End If
    
    IsUserPermissionTag = True
    
End Function

Private Sub MDIForm_Resize()
'    ResizeChildren
    ResizeTimer.Enabled = False
    ResizeTimer.Enabled = True
    ShowStatus ("")
End Sub

Private Sub ResizeChildren()
Dim dblFrmSelectWellWidth As Double

   dblFrmSelectWellWidth = 0
   
    If IsFormLoaded("frmSelectWell") Then
      If frmSelectWell.Visible Then
        frmSelectWell.Height = Max(Me.ScaleHeight, 0)
        dblFrmSelectWellWidth = frmSelectWell.Width
      End If
    End If
    
'    Debug.Print "------"
'    Debug.Print "MDIForm.Resize start: " & Time
    
    If IsFormLoaded("frmWellSketch") Then
      Dim dblWidth As Double
      Dim dblHeight As Double

      dblWidth = Max(Me.ScaleWidth - dblFrmSelectWellWidth, 0)
      dblHeight = Max(Me.ScaleHeight, 0)

      frmWellSketch.SetFormSize dblWidth, dblHeight
      frmWellSketch.Left = dblFrmSelectWellWidth
      
'        frmWellSketch.height = Max(Me.ScaleHeight, 0)
'        frmWellSketch.width = Max(Me.ScaleWidth - frmSelectWell.width, 0)
    End If
    
'    Debug.Print "MDIForm.Resize finish: " & Time
End Sub

Private Sub mnuAddUser_Click()
  
'  Dim myAddUser As AddUser
'
'  Set myAddUser = New AddUser
'  myAddUser.ConnectionString = cnRweb.ConnectionString
'  myAddUser.UserLevel = Sec_Level
'
'  myAddUser.AddUser
'
'  If myAddUser.ErrorNumber <> 0 Then
'    LogError myAddUser.ErrorNumber, myAddUser.errorMsg, Me.Name & ".mnuAddUser_Click"
'  End If
'
'  ReleaseObject myAddUser
  
  
End Sub


Private Sub mnuAdminLogo_Click()
Dim frm_Logo As frmLogos

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Company Logo Maintenance...")

    Set frm_Logo = New frmLogos

    With frm_Logo
        If .InitForm = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Logo
    
    Screen.MousePointer = vbDefault

End Sub


Private Sub mnuAdminLU_Basin_Click()

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Basin Maintenance...")
        
    sLU_SQL = "SELECT Country_ID,Country " _
        & " FROM LU_Country " _
        & " ORDER BY Country_ID,Country"
        
    Set rsLU = New ADODB.Recordset
    RWEB_Open
    rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLU.ActiveConnection = Nothing
   RWEB_Close
    sLU_ListTxt = ""
    If rsLU.State <> adStateClosed Then
        Do While Not rsLU.EOF
            If Not IsNull(rsLU.Fields(0).Value) Then
                If Len(sLU_ListTxt) > 0 Then
                    sLU_ListTxt = sLU_ListTxt & "|"
                End If
                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
                If Not IsNull(rsLU.Fields(1).Value) Then
                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
                End If
            End If
            rsLU.MoveNext
        Loop
    End If
    
    ReleaseObject rsLU

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Basins"
        .LU_SQLOrderBy = "Basin_Name"
        '.LU_SQLWhere = ""
        .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "LU_Basins"
        .LU_KEY_TYPE = ftInteger
        
        .AddField "BasinID", "ID", False, 0, True
        .AddField "DataSourceID", "DataSourceID", False, 0, True
        .AddField "Basin_Name", "Basin", True, 50, False, 50
        .AddField "Basin_Short_Name", "Short Name", True, 30, True, 10
        .AddField "Country_ID", "Country", True, 20, True, 2, False, sLU_ListTxt
        
        .AddReference "LU_Formations", "BasinID"
        '.AddReference "LU_Formations", "Alias_Basin_ID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_CountryCodes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Country Code Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Country Codes"
        .LU_SQLOrderBy = "Country_ID"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Country"
        .LU_KEY_TYPE = ftString
        
        .AddField "Country_ID", "Country Code", True, 30, False, 2
        .AddField "Country", "Country", True, 70, True, 50
        
        .AddReference "Well_Table", "Country_ID"
        .AddReference "LU_Basins", "Country_ID"
        
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_Discuss_Click()

   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Discussion Category Maintenance...")
        
'    'First build LithoType list for lookup
'    sLU_SQL = "SELECT Litho_Type_ID,Litho_Type " _
'        & " FROM LU_LithoType " _
'        & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
'        & " ORDER BY Litho_Type"
'
'    Set rsLU = New ADODB.Recordset
'    RWEB_Open
'    rsLU.Open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'    Set rsLU.ActiveConnection = Nothing
'   RWEB_Close
'    sLU_ListTxt = ""
'    If rsLU.State <> adStateClosed Then
'        Do While Not rsLU.EOF
'            If Not IsNull(rsLU.Fields(0).Value) Then
'                If Len(sLU_ListTxt) > 0 Then
'                    sLU_ListTxt = sLU_ListTxt & "|"
'                End If
'                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
'                If Not IsNull(rsLU.Fields(1).Value) Then
'                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
'                End If
'            End If
'            rsLU.MoveNext
'        Loop
'    End If
'
'    ReleaseObject rsLU


   Set frm_Lookup = New frmLookupMaint
   
   With frm_Lookup
      .LU_Caption = "Maintain Discussion Categories"
      '.LU_SQLOrderBy = "wlc.Log_Description,wec.Seq,wec.Event_Description"
      .LU_SQLOrderBy = "DisName"
      .LU_SQLWhere = "" ' DataSourceID = " & SqlChar(Cur_DataSource)
      '.LU_SQLTable = " LU_Litho_Dictionary LD JOIN LU_LithoType LT ON LD.Litho_Type_ID = LT.Litho_Type_ID "
      .LU_SQLTable = " LU_Discuss "
      .LU_KEY_TYPE = ftUID
      
 sLU_ListTxt = "0;None|1;Main Well|2;Logging|3;LWD"
 
      .AddField "DisTypeID", "ID", False, 0, True ',  -1, True, "", ftUID
      .AddField "DisName", "Name", True, 25, False, 30
      .AddField "DisDesc", "Description", True, 50, False, 100
      '.AddField "MapSection", "Module", True, 25, True, , False, sLU_ListTxt ', ftInteger
      .AddField "DateCreated", "DateCreated", False, 0, True ', , , , ftInteger
      .AddField "CreatedByID", "CreatedByID", False, 0, True ', , , , ftInteger
      .AddField "SystemLocked", "SystemLocked", False, 0, True  ', , , , ftInteger
      
      'Don't delete Discuss types that are referenced
      .AddReference "Discuss", "DisTypeID"
      
      '* *
      '* * should also not deleted Discussion lookups that are <SystemLocked> but
      '* * do that another day as could have other implications (XML Imported data)
      '* *
      
      If .InitLookup = True Then
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         
         .Show vbModal, Me
      End If
      ShowStatus ("")
      Screen.MousePointer = vbDefault
   End With
   
   ReleaseObject frm_Lookup
   
   Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_Formation_Click()

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Formation Maintenance...")
        
 '   Set frm_Lookup = New frmFormationMaint
    Load frmFormationMaint
    
    With frmFormationMaint
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_GasTypes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Gas Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Gas Types"
        .LU_SQLOrderBy = "Seq,Gas_Type"
        '.LU_SQLWhere = ""
        .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "Gas_Types"
        .LU_KEY_TYPE = ftUID
        
        .AddField "GTAuto", "ID", False, 0, True
        .AddField "DataSourceID", "DataSourceID", False, 0, True
        .AddField "Seq", "Seq", False, 0, True, , True
        .AddField "Gas_Type", "Gas Type", True, 50, False, 4
        .AddField "Gas_Description", "Description", True, 50, True, 25
        
        .AddReference "Gas_Table", "Gas_Type"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_GeometryTypes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Geometry Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Geometry Types"
        .LU_SQLOrderBy = "GeometryDescr"
        .LU_SQLWhere = ""
        .LU_SQLTable = "GeometryTypes"
        .LU_KEY_TYPE = ftUID
        
        .AddField "GeometryTypeID", "ID", False, 0, True
        .AddField "GeometryTypeCode", "Type", False, 0, True, -1, True
        .AddField "GeometryDescr", "Description", True, 100, True, 25
        
        '.AddReference "Gas_Table", "Gas_Type"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_IntegrityCodes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Integrity Test Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Integrity Test Types"
        .LU_SQLOrderBy = "Seq"
        .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "LU_IntegrityCodeTable"
        .LU_KEY_TYPE = ftInteger
        
        .AddField "Test_Type_Code", "ID", False, 0, True
        .AddField "DataSourceID", "DataSourceID", False, 0, True
        .AddField "Test_Type", "Test Type", True, 35, False, 25
        .AddField "Test_Description", "Description", True, 50, True, 75
        .AddField "Seq", "Sequence", True, 15, True, , True, , ftInteger
        
        .AddReference "Well_Casing_Table", "Test_Type_Code"
        
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_LDMainCategories_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents Main Category Maintenance...")

    'First build Primary Category list for lookup
    sLU_SQL = "SELECT CatID,CatName " _
        & " FROM LU_Doc_Cat_Primary " _
        & " ORDER BY CatSeqNo"
        
    Set rsLU = New ADODB.Recordset
    RWEB_Open
    rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLU.ActiveConnection = Nothing
   RWEB_Close
    sLU_ListTxt = ""
    If rsLU.State <> adStateClosed Then
        Do While Not rsLU.EOF
            If Not IsNull(rsLU.Fields(0).Value) Then
                If Len(sLU_ListTxt) > 0 Then
                    sLU_ListTxt = sLU_ListTxt & "|"
                End If
                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
                If Not IsNull(rsLU.Fields(1).Value) Then
                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
                End If
            End If
            rsLU.MoveNext
        Loop
    End If
    
    ReleaseObject rsLU

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Linked Documents Main Categories"
        .LU_SQLOrderBy = "CatMainSeqNo "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Doc_Cat_Main"
        .LU_KEY_TYPE = ftUID
        
        .AddField "CatMainID", "ID", False, 0, True
        .AddField "CatID", "Primary Category", True, 30, False, -1, False, sLU_ListTxt
        .AddField "CatMainName", "Category Name", True, 20, False, 50
'        .AddField "CatMainShort", "Short Name", True, 10, False, 5
        .AddField "CatMainDesc", "Description", True, 30, False, 200
        .AddField "CatMainSeqNo", "Sequence", True, 10, True, , , , ftInteger
                
        .AddReference "LU_Doc_CAT_Minor", "CatMainID"
                
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault


End Sub

Private Sub mnuAdminLU_LDMinorCategories_Click()
   Dim frm_Minor As frmDocMinorCategoryMaint

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents Minor Category Maintenance...")

    Set frm_Minor = New frmDocMinorCategoryMaint

    With frm_Minor
        If .InitForm = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Minor
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub mnuAdminLU_LDPrimaryCategories_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents Primary Category Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Linked Documents Primary Categories"
        .LU_SQLOrderBy = "CatSeqNo "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Doc_Cat_Primary"
        .LU_KEY_TYPE = ftUID
        
        .AddField "CatID", "ID", False, 0, True
        .AddField "CatName", "Category Name", True, 25, False, 50
        '.AddField "CatShortName", "Short Name", True, 15, False, 5
        .AddField "CatDescription", "Description", True, 45, False, 200
        .AddField "CatSeqNo", "Sequence", True, 15, True, , , , ftInteger
        .AddField "OpenAll", "Open", True, 15, True, , , , ftBoolean
                
        .AddReference "LU_Doc_CAT_Main", "CatID"
                
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault


End Sub

Private Sub mnuAdminLU_LithoDictionary_Click()

   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Lithology Dictionary Maintenance...")
        
   'First build LithoType list for lookup
   sLU_SQL = "SELECT Litho_Type_ID,Litho_Type " _
      & " FROM LU_LithoType " _
      & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
      & " AND (Litho_Type_ID IN (4,38,40,48)) " _
      & " ORDER BY Litho_Type"
        
   Set rsLU = New ADODB.Recordset
   RWEB_Open
   rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rsLU.ActiveConnection = Nothing
   RWEB_Close
   sLU_ListTxt = ""
   If rsLU.State <> adStateClosed Then
      Do While Not rsLU.EOF
         If Not IsNull(rsLU.Fields(0).Value) Then
            If Len(sLU_ListTxt) > 0 Then
               sLU_ListTxt = sLU_ListTxt & "|"
            End If
            sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
            If Not IsNull(rsLU.Fields(1).Value) Then
               sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
            End If
         End If
         rsLU.MoveNext
      Loop
   End If
    
   ReleaseObject rsLU

   Set frm_Lookup = New frmLookupMaint
    
   With frm_Lookup
      .LU_Caption = "Maintain Lithology Dictionary"
      '.LU_SQLOrderBy = "wlc.Log_Description,wec.Seq,wec.Event_Description"
      .LU_SQLOrderBy = "LD.Litho_Type_ID,LD.Litho_Seq,LD.Long_Desc"
      .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
      .LU_SQLWhere = .LU_SQLWhere & " AND (LD.Litho_Type_ID IN (4,38,40,48)) "
      
      '.LU_SQLTable = " LU_Litho_Dictionary LD JOIN LU_LithoType LT ON LD.Litho_Type_ID = LT.Litho_Type_ID "
      .LU_SQLTable = " LU_Litho_Dictionary LD "
      .LU_KEY_TYPE = ftInteger
      
      .AddField "LD.Litho_ID", "ID", False, 0, True, -1, True
      .AddField "LD.DataSourceID", "DataSourceID", False, 0, True
      .AddField "LD.Litho_Type_ID", "Lithology Type", True, 30, False, -1, False, sLU_ListTxt
      .AddField "LD.Long_Desc", "Description", True, 40, False, 50
      .AddField "LD.Short_Desc", "Short Desc.", True, 15, False, 50
      .AddField "LD.Litho_Seq", "Sequence", True, 15, True, , , , ftInteger
      
      .AddReference "Cuttings_Lithology_Table", "Lithology"
      .AddReference "Cuttings_Lithology_Table", "Lithology_Qualifier"
      
'      .AddReference "tblDetailed_Lithology", "hardness_from"
'      .AddReference "tblDetailed_Lithology", "hardness_to"
'      .AddReference "tblDetailed_Lithology", "break_from"
'      .AddReference "tblDetailed_Lithology", "break_to"
      
      If .InitLookup = True Then
         ShowStatus ("")
         Screen.MousePointer = vbDefault
            
         .Show vbModal, Me
      End If
   End With
    
CleanUp:
   ReleaseObject frm_Lookup
   ShowStatus ("")
   Screen.MousePointer = vbDefault

End Sub


Private Sub mnuAdminLU_LithoType_Click()
    
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Lithology Type Maintenance...")

   Set frm_Lookup = New frmLookupMaint
    
   With frm_Lookup
      .LU_Caption = "Maintain Lithology Types"
      .LU_SQLOrderBy = "Litho_Type_ID"
      '.LU_SQLWhere = ""
      .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
      .LU_SQLWhere = .LU_SQLWhere & " AND (Litho_Type_ID IN (4,38,40,48)) "
      .LU_SQLTable = "LU_LithoType"
      .LU_KEY_TYPE = ftInteger
      
      .AddField "Litho_Type_ID", "ID", False, 0, True
      .AddField "DataSourceID", "DataSourceID", False, 0, True
      .AddField "Litho_Type", "Lithology Type", True, 100, False, 50
      
      .AddReference "LU_Litho_Dictionary", "Litho_Type_ID"
      
      If .InitLookup = True Then
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         
         .Show vbModal, Me
      End If
   End With
    
CleanUp:
   ReleaseObject frm_Lookup
   ShowStatus ("")
   Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_LLMainCategories_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned Main Category Maintenance...")

    'First build Primary Category list for lookup
    sLU_SQL = "SELECT CatID,CatName " _
        & " FROM LU_Cat_Primary " _
        & " ORDER BY CatSeqNo"
        
    Set rsLU = New ADODB.Recordset
    RWEB_Open
    rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLU.ActiveConnection = Nothing
   RWEB_Close
    sLU_ListTxt = ""
    If rsLU.State <> adStateClosed Then
        Do While Not rsLU.EOF
            If Not IsNull(rsLU.Fields(0).Value) Then
                If Len(sLU_ListTxt) > 0 Then
                    sLU_ListTxt = sLU_ListTxt & "|"
                End If
                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
                If Not IsNull(rsLU.Fields(1).Value) Then
                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
                End If
            End If
            rsLU.MoveNext
        Loop
    End If
    
    ReleaseObject rsLU

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Lessons Learned Main Categories"
        .LU_SQLOrderBy = "CatMainSeqNo "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Cat_Main"
        .LU_KEY_TYPE = ftUID
        
        .AddField "CatMainID", "ID", False, 0, True
        .AddField "CatID", "Primary Category", True, 30, False, -1, False, sLU_ListTxt
        .AddField "CatMainName", "Category Name", True, 20, False, 50
        .AddField "CatMainShort", "Short Name", True, 10, False, 5
        .AddField "CatMainDesc", "Description", True, 30, False, 200
        .AddField "CatMainSeqNo", "Sequence", True, 10, True, , , , ftInteger
                
        .AddReference "LU_CAT_Minor", "CatMainID"
                
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub mnuAdminLU_LLMinorCategories_Click()
    Dim frm_Minor As frmMinorCategoryMaint

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Minor Category Maintenance...")

    Set frm_Minor = New frmMinorCategoryMaint

    With frm_Minor
        If .InitForm = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Minor
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub mnuAdminLU_LLPrimaryCategories_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned Primary Category Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Lessons Learned Primary Categories"
        .LU_SQLOrderBy = "CatSeqNo "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Cat_Primary"
        .LU_KEY_TYPE = ftUID
        
        .AddField "CatID", "ID", False, 0, True
        .AddField "CatName", "Category Name", True, 25, False, 50
        .AddField "CatShortName", "Short Name", True, 15, False, 5
        .AddField "CatDescription", "Description", True, 45, False, 200
        .AddField "CatSeqNo", "Sequence", True, 15, True, , , , ftInteger
                
        .AddReference "LU_CAT_Main", "CatID"
                
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub mnuAdminLU_LWDClass_Click()
   Screen.MousePointer = vbHourglass
    ShowStatus ("Loading LWD Class Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain LWD Class Categories"
        .LU_SQLOrderBy = "LWDClassDescription"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWDClass"
        .LU_KEY_TYPE = ftUID
        
        .AddField "LWDClassId", "ID", False, 0, True
        .AddField "LWDClassDescription", "Description", True, 60, False, 50
        
        .AddReference "LU_LWDSubClass", "LWDClassId"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub mnuAdminLU_LWDDataQuality_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Data Quality Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Data Quality Types"
        .LU_SQLOrderBy = "Seq,Data_Quality_Desc"
        .LU_SQLWhere = ""
        '.LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "LU_LWD_DATAQUALITY"
        .LU_KEY_TYPE = ftUID
        
        .AddField "Data_Quality_Id", "ID", False, 0, True
        .AddField "Data_Quality_Desc", "Description", True, 80, False, 50
        .AddField "Seq", "Sequence", True, 20, False, , , , ftInteger
        .AddReference "LWD_DATA_ACQUISITION", "Data_Quality"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub mnuAdminLU_LWDMeasType_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Tool Measurement Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Tool Measurement Types"
        .LU_SQLOrderBy = "ToolMeasType_Desc"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWD_TOOL_MEASTYPES"
        .LU_KEY_TYPE = ftUID
        
        .AddField "ToolMeasType_ID", "ID", False, 0, True
        .AddField "ToolMeasType_Desc", "Description", True, 100, False, 50
        
        .AddReference "LU_LWD_TOOL_SPECS", "ToolMeasType_ID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub mnuAdminLU_LWDOpsCodes_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Operations Codes Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Operation Codes"
        .LU_SQLOrderBy = "Seq,Class_Name"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWD_CLASS"
        .LU_KEY_TYPE = ftUID
        
        .AddField "Class_ID", "ID", False, 0, True
        .AddField "Class_Name", "Name", True, 40, False, 100
        .AddField "Class_Desc", "Description", True, 40, False, 200
        .AddField "Seq", "Sequence", True, 20, False, , , , ftInteger

        .AddReference "LWD_OPS", "Class_ID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub mnuAdminLU_LWDOpsEvents_Click()
    Dim sSql As String
    Dim rsTmp As ADODB.Recordset
    Dim tmpstr As String
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Operations Event Codes Maintenance...")
        
    'First build Code list for lookup
    sSql = "SELECT Class_ID,Class_Name FROM LU_LWD_CLASS ORDER BY Seq"
    Set rsTmp = New ADODB.Recordset
    RWEB_Open
    rsTmp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsTmp.ActiveConnection = Nothing
    RWEB_Close
    tmpstr = ""
    If rsTmp.State <> adStateClosed Then
        Do While Not rsTmp.EOF
            If Not IsNull(rsTmp.Fields(0).Value) Then
                If Len(tmpstr) > 0 Then tmpstr = tmpstr & "|"
                tmpstr = tmpstr & rsTmp.Fields(0).Value
                If Not IsNull(rsTmp.Fields(1).Value) Then
                    tmpstr = tmpstr & ";" & rsTmp.Fields(1).Value
                End If
            End If
            rsTmp.MoveNext
        Loop
    End If
    
    ReleaseObject rsTmp

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Operations Event Codes"
        .LU_SQLOrderBy = "Class_ID, Seq"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWD_SUBCLASS"
        .LU_KEY_TYPE = ftUID
        
        .AddField "SubClass_ID", "ID", False, 0, True
        .AddField "Class_ID", "Operation Code", True, 20, False, -1, False, tmpstr
        .AddField "SubClass_Name", "Event Name", True, 30, False, 100
        .AddField "SubClass_Desc", "Event Description", True, 35, False, 200
        .AddField "Seq", "Sequence", True, 15, False, , , , ftInteger
        
        .AddReference "LWD_OPS", "SubClass_ID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault


End Sub

Private Sub mnuAdminLU_LWDSubClass_Click()
   Screen.MousePointer = vbHourglass
    ShowStatus ("Loading LWD Sub Class Category Maintenance...")

    'First build Primary Category list for lookup
    sLU_SQL = "SELECT A.LWDClassId, A.LWDClassDescription " _
        & " FROM LU_LWDClass A " _
        & " ORDER BY A.LWDClassDescription"
        
    Set rsLU = New ADODB.Recordset
    RWEB_Open
    rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLU.ActiveConnection = Nothing
   RWEB_Close
    sLU_ListTxt = ""
    If rsLU.State <> adStateClosed Then
        Do While Not rsLU.EOF
            If Not IsNull(rsLU.Fields(0).Value) Then
                If Len(sLU_ListTxt) > 0 Then
                    sLU_ListTxt = sLU_ListTxt & "|"
                End If
                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
                If Not IsNull(rsLU.Fields(1).Value) Then
                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
                End If
            End If
            rsLU.MoveNext
        Loop
    End If
    
    ReleaseObject rsLU

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain LWD Sub Class Categories"
        .LU_SQLOrderBy = "LWDClassId, LWDSubClassDescription "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWDSubClass"
        .LU_KEY_TYPE = ftUID
        
        .AddField "LWDSubClassId", "ID", False, 0, True
        .AddField "LWDClassId", "LWD Class", True, 50, False, -1, False, sLU_ListTxt
        .AddField "LWDSubClassDescription", "Description", True, 50, False, 60
                
        
                
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub mnuAdminLU_LWDTelemetryTypes_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Telemetry Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Telemetry Types"
        .LU_SQLOrderBy = "TelemetryType_Desc"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWD_TELEMETRYTYPES"
        .LU_KEY_TYPE = ftUID
        
        .AddField "TelemetryType_ID", "ID", False, 0, True
        .AddField "TelemetryType_Desc", "Description", True, 100, False, 50
        
        .AddReference "LWD_TELEMETRY", "TelemetryType_ID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub mnuAdminLU_LWDToolMnemonics_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Tool Mnemonics Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Tool Mnemonics "
        .LU_SQLOrderBy = "ToolMnemonic"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_LWD_TOOL_MNEMONICS"
        .LU_KEY_TYPE = ftUID
        
        .AddField "ToolMnemonic_ID", "ID", False, 0, True
        .AddField "ToolMnemonic", "Mnemonic", True, 30, False, 10
        .AddField "ToolMemonic_Desc", "Description", True, 70, False, 100
        

        .AddReference "LU_LWD_TOOL_SPECS", "ToolMnemonic_Id"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault


End Sub

Private Sub mnuAdminLU_LWDToolSpecs_Click()
    Dim frm As frmToolSpecs
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Tool Specifications Maintenance...")

    Set frm = New frmToolSpecs
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frm.Show vbModal, Me

    ReleaseObject frm
    
    Screen.MousePointer = vbDefault

End Sub


Private Sub mnuAdminLU_SurveyTypes_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Survey Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Survey Types"
        .LU_SQLOrderBy = "Survey_Type "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Srvy_Types"
        .LU_KEY_TYPE = ftUID
        
        .AddField "Survey_Type_ID", "ID", False, 0, True
        .AddField "Survey_Type", "Survey Type", True, 25, False
        .AddField "Survey_Type_Desc", "Description", True, 75, True
        
        '.AddReference "LU_ContractorTypeLink", "ContractorTypeID"
        
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_UserSet_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading User Set Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain User Sets"
        .LU_SQLOrderBy = "UserSetName"
        '.LU_SQLWhere = ""
        .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "LU_UserSet"
        .LU_KEY_TYPE = ftInteger
        
        .AddField "UserSetID", "ID", False, 0, True
        .AddField "DataSourceID", "DataSourceID", False, 0, True
        .AddField "UserSetName", "User Set", True, 50, False, 50
        .AddField "UserSetDescription", "Description", True, 50, True, 255
        
        '.AddReference "LU_Formations", "UserSetID"
        .AddReference "Well_Formation_Tops_Table", "UserSetID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault

            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub


Private Sub mnuAdminLU_WellClassificationTypes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Well Classification Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Well Classification Types"
        .LU_SQLOrderBy = "Class_Name "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Well_Classification"
        .LU_KEY_TYPE = ftUID
        
        .AddField "WellClassID", "ID", False, 0, True
        .AddField "Class_Name", "Classification", True, 25, False, 40
        .AddField "Description", "Description", True, 55, True, 255
        .AddField "Class_Type", "Type", True, 20, False, 1, False, "P;Purpose|H;Hole Type|S;Current Status"
        
        .AddReference "Well_Table", "StatusID"
        .AddReference "Well_Table", "PurposeID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub mnuAdminLU_WellElevationTypes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Well Elevation Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Well Elevation Types"
        .LU_SQLOrderBy = "ElevationType "
        '.LU_SQLWhere = ""
        .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "LU_Well_Elevations"
        .LU_KEY_TYPE = ftUID
        
        .AddField "WEAuto", "ID", False, 0, True
        .AddField "DataSourceID", "DataSourceID", False, 0, True
        .AddField "ElevationType", "Elevation Type", True, 75, False, 50
        .AddField "Elevation_Code", "Short Code", True, 25, True, 6
       
        
        '.AddReference "LU_ContractorTypeLink", "ContractorTypeID"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub mnuAdminLU_WirelineClass_Click()
   Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Class Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Wireline Class Categories"
        .LU_SQLOrderBy = "WirelineClassDescription"
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_WirelineClass"
        .LU_KEY_TYPE = ftUID
        
        .AddField "WirelineClassId", "ID", False, 0, True
        .AddField "WirelineClassDescription", "Description", True, 60, False, 50
        
        .AddReference "LU_WirelineSubClass", "WirelineClassId"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub mnuAdminLU_WirelineEventCodes_Click()

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Event Code Maintenance...")
        
    'First build Log Code list for lookup
    sLU_SQL = "SELECT LCAuto,Log_Description " _
        & " FROM Wireline_Log_Codes " _
        & " WHERE DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY Log_Description"
        
    Set rsLU = New ADODB.Recordset
    RWEB_Open
    rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLU.ActiveConnection = Nothing
   RWEB_Close
    sLU_ListTxt = ""
    If rsLU.State <> adStateClosed Then
        Do While Not rsLU.EOF
            If Not IsNull(rsLU.Fields(0).Value) Then
                If Len(sLU_ListTxt) > 0 Then
                    sLU_ListTxt = sLU_ListTxt & "|"
                End If
                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
                If Not IsNull(rsLU.Fields(1).Value) Then
                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
                End If
            End If
            rsLU.MoveNext
        Loop
    End If
    
    ReleaseObject rsLU

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Wireline Event Codes"
        '.LU_SQLOrderBy = "wlc.Log_Description,wec.Seq,wec.Event_Description"
        .LU_SQLOrderBy = "wec.LCAuto,wec.Seq,wec.Event_Description"
        .LU_SQLWhere = ""
        '.LU_SQLTable = " Wireline_Event_Codes wec JOIN Wireline_Log_Codes wlc ON wec.LCAuto = wlc.LCAuto "
        .LU_SQLTable = " Wireline_Event_Codes wec "
        .LU_KEY_TYPE = ftUID
        
        .AddField "wec.WEAuto", "ID", False, 0, True
        .AddField "wec.LCAuto", "Log Code", True, 30, False, -1, False, sLU_ListTxt
        .AddField "wec.Event_Description", "Event_Description", True, 55, True, 25
        .AddField "wec.Seq", "Sequence", True, 15, True, , , , ftInteger
        
        .AddReference "Wireline_Ops_Table", "WEAuto"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault

End Sub


Private Sub mnuAdminLU_WirelineLogCodes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Log Code Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Wireline Log Codes"
        .LU_SQLOrderBy = "Log_Description "
        '.LU_SQLWhere = ""
        .LU_SQLWhere = " DataSourceID = " & SqlChar(Cur_DataSource)
        .LU_SQLTable = "Wireline_Log_Codes"
        .LU_KEY_TYPE = ftUID
        
        .AddField "LCAuto", "ID", False, 0, True
        .AddField "DataSourceID", "DataSourceID", False, 0, True
        .AddField "Log_Description", "Log Description", True, 100, False, 25
        
        .AddReference "Wireline_Event_Codes", "LCAuto"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub mnuAdminLU_WirelineSampleTypes_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Sample Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Wireline Sample Types"
        .LU_SQLOrderBy = "STCodeType,STDesc "
        .LU_SQLWhere = ""
        .LU_SQLTable = "tblWLSTCodes"
        .LU_KEY_TYPE = ftUID
        
        .AddField "STAuto", "ID", False, 0, True
        .AddField "STCodeType", "Sample Class", True, 35, False, 1, False, "0;Sample Type|1;Hydrocarbon|2;Gas|3;Water/Filtrate/Mud"
        .AddField "STDesc", "Sample Type", True, 65, False, 50
        
        .AddReference "tblWLHCSamples", "Sample_Type"
        .AddReference "tblWLGSamples", "Sample_Type"
        .AddReference "tblWLWSamples", "Sample_Type"
    
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub mnuAdminLU_WirelineSubClass_Click()
   Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Sub Class Category Maintenance...")

    'First build Primary Category list for lookup
    sLU_SQL = "SELECT WirelineClassId, WirelineClassDescription " _
        & " FROM LU_WirelineClass " _
        & " ORDER BY WirelineClassDescription"
        
    Set rsLU = New ADODB.Recordset
    RWEB_Open
    rsLU.open sLU_SQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLU.ActiveConnection = Nothing
   RWEB_Close
    sLU_ListTxt = ""
    If rsLU.State <> adStateClosed Then
        Do While Not rsLU.EOF
            If Not IsNull(rsLU.Fields(0).Value) Then
                If Len(sLU_ListTxt) > 0 Then
                    sLU_ListTxt = sLU_ListTxt & "|"
                End If
                sLU_ListTxt = sLU_ListTxt & rsLU.Fields(0).Value
                If Not IsNull(rsLU.Fields(1).Value) Then
                    sLU_ListTxt = sLU_ListTxt & ";" & rsLU.Fields(1).Value
                End If
            End If
            rsLU.MoveNext
        Loop
    End If
    
    ReleaseObject rsLU

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Wireline Sub Class Categories"
        .LU_SQLOrderBy = "WirelineClassId, WirelineSubClassDescription "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_WirelineSubClass"
        .LU_KEY_TYPE = ftUID
        
        .AddField "WirelineSubClassId", "ID", False, 0, True
        .AddField "WirelineClassId", "Wireline Class", True, 50, False, -1, False, sLU_ListTxt
        .AddField "WirelineSubClassDescription", "Description", True, 50, False, 60
                
        
                
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub mnuAdminLUContractors_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Contractor Maintenance...")
    Load frmContractorMaster
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    frmContractorMaster.Show vbModal, Me
End Sub


Private Sub mnuAdminLUContractorType_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Contractor Services Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Contractor Services"
        .LU_SQLOrderBy = "ContractorType "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_ContractorTypes"
        .LU_KEY_TYPE = ftUID
        
        .AddField "ContractorTypeID", "ID", False, 0, True
        .AddField "ContractorType", "Contractor Service", True, 100, False, 25
        
        .AddReference "LU_ContractorTypeLink", "ContractorTypeID"
        
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub mnuAdminLUPositions_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Postion Type Maintenance...")

    Set frm_Lookup = New frmLookupMaint
    
    With frm_Lookup
        .LU_Caption = "Maintain Position Types"
        .LU_SQLOrderBy = "PositionType "
        .LU_SQLWhere = ""
        .LU_SQLTable = "LU_Positions"
        .LU_KEY_TYPE = ftUID
        
        .AddField "PositionID", "ID", False, 0, True
        .AddField "PositionType", "Position", True, 50, False
        .AddField "PositionDesc", "Description", True, 50, True
        
        '.AddReference "LU_ContractorTypeLink", "ContractorTypeID"
        
        If .InitLookup = True Then
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            
            .Show vbModal, Me
        End If
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    End With
    
    ReleaseObject frm_Lookup
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub mnuAPI_Click()
  mnuAPI.CHECKED = Not mnuAPI.CHECKED
  If mnuAPI.CHECKED Then
    mdiGeois.StatusBar1.Panels("pnlUnits").Text = "API Units"
    mnuMetric.CHECKED = False
    mnuImperial.CHECKED = False
  ' mnuAPI.CHECKED = False
    mnuCustom.CHECKED = False
    Cur_DisplayUnit = "API_Units_Id"
    UpdateUOM_Setting
  End If
End Sub


Private Sub mnuAuthorize_Click()
'Dim frmAuth As frmCrypKeyAuthorize
Dim bAuthChange As Boolean

    If bUseCrypKey Then
        'Set frmAuth = New frmCrypKeyAuthorize
        
        'frmAuth.Show vbModal
        objLicenseManager.Authorize
        bAuthChange = objLicenseManager.AuthorizationChanged ' frmAuth.bAuthorizationChanged
        
        'ReleaseObject frmAuth
        
        If bAuthChange Then
            
            'call GetLicense everytime we need current license information
            Set objLicense = objLicenseManager.GetLicense
    
            'initialize = OK, save LicenseServer path to RWebSetting
            OpenSettingsRS sLocalPath
            UpdateSettingInRS App.Title, "Settings", "LicenseServer", Trim(objLicense.LicenseFolder)
            SaveSettingsRS
            
            MsgBox "This application will now close.  Please restart and log in."
            EndCrypKey
            
            'End
            Goodbye "Authorization changed"
        End If
    Else
        MsgBox "Not using CrypKey", vbInformation
    End If
End Sub

Private Sub mnuCustom_Click()
  mnuCustom.CHECKED = Not mnuCustom.CHECKED
  If mnuCustom.CHECKED Then
    mdiGeois.StatusBar1.Panels("pnlUnits").Text = "Custom Units"
    mnuMetric.CHECKED = False
    mnuImperial.CHECKED = False
    mnuAPI.CHECKED = False
  ' mnuCustom.CHECKED = False
    Cur_DisplayUnit = "CustomUnits_Id"
    UpdateUOM_Setting
  End If
End Sub


Private Sub mnuDailyReportPeriod_Click()
Dim oForm As frmMorningReportPeriod

   Screen.MousePointer = vbHourglass
   
   Set oForm = New frmMorningReportPeriod
   oForm.Show vbModal, Me
   ReleaseObject oForm
   
   Screen.MousePointer = vbDefault
   
End Sub


Private Sub mnuDeleteSideTrack_Click()
   DeleteSideTrack
End Sub

Private Sub mnuEdit_LessonsLearned_Click()
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned Form...")
    Set frm = New frmLessonsLearned
    frm.Hole = Current.Well.HoleID
    frm.Well = Current.Well.ID
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEdit_LessonsLearned_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub

Private Sub mnuEdit_LinkedDocs_Click()
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents Form...")
    Set frm = New frmDocLinks
    frm.Well = Current.Well.ID
    frm.Hole = Current.Well.HoleID
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEdit_LinkedDocs_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    

End Sub

Private Sub mnuEditBitData_Click()
    Dim frm As frmBitRunData
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Bit Run Data Form...")
    Set frm = New frmBitRunData
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEdit_BitRunDAta_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
End Sub

Private Sub mnuEditDescCoreChip_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Core Chip Data for " & Trim(Current.Well.Name) & "...")
    Load frmCoreHeader
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmCoreHeader.Show vbModal, Me
End Sub


Private Sub mnuEditDescCuttings_Click()
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading cuttings and lithologies for " & Trim(Current.Well.Name) & "...")
    CuttingsHeader_bEdit = True      ' Used by sub Initialise, which is now
    CuttingsHeader_bShows = False    ' called by frmCuttingsHeader.Form_Load
                                     ' This change is to allow tdbgrid to initialise
                                     ' properly in unbound extended mode.
    Load frmCuttingsHeader
  ' Call frmCuttingsHeader.Initialise(True, False)  ## see above
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmCuttingsHeader.Show vbModal, Me
    
    Unload frmCuttingsHeader  'AS-20151101 fix bug that still showing previous-well's data
    
End Sub


Private Sub mnuEditDescRSWC_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Rotary Sidewall Core Data for " & Trim(Current.Well.Name) & "...")
    Load frmRSWCMain
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmRSWCMain.Show vbModal, Me
End Sub


Private Sub mnuEditDescSidewall_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Sidewall Core Data for " & Trim(Current.Well.Name) & "...")
    Load frmSWCMain
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmSWCMain.Show vbModal, Me
End Sub


Private Sub mnuEditDiscuss_Click()
'Dim frm As frmDiscussion
'
'    On Error GoTo err_handler
'
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Discussion Form...")
'    Set frm = New frmDiscussion
'
'    frm.LinkModule = None
'
'    frm.Show vbModal, Me
'    Screen.MousePointer = vbDefault
'    ShowStatus ("Ready")
'
'exit_sub:
'    ReleaseObject frm
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".mnuEditDiscuss_Click()"
'    Resume exit_sub
   Discussions None ', Me
End Sub


Private Sub mnuEditDrillData_Click()
    Dim frm As frmDrillingData
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Drilling Data Form...")
    Set frm = New frmDrillingData
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEditDrillData_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
End Sub

Private Sub mnuEditGasData_Click()
    Dim frm As frmGasAsciiData
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Gas Data Form...")
   Set frm = New frmGasAsciiData
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEditGasData_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub

Private Sub mnuEditLithologyDictionary_Click()
'ARS-20130415
Dim dict As New LithoDictionary
Dim isSuccess As Boolean
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lithology Dictionary...")
    dict.connectionString = cnRweb.connectionString
    isSuccess = dict.LoadFromFile(sLithoDictFile)
    
    If isSuccess Then
    
      dict.DefaultFolder = sCommonPath
      
      If dict.Edit Then
         RefreshLithoDictionary
         
         If IsFormLoaded("frmWellSketch") Then
             With frmWellSketch
                '.DrawSketch .picSketch
                .DrawLithology .picSketch
                .DrawFTIR .picSketch
             End With
          End If
      End If
    
    End If
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
exit_sub:
    Set dict = Nothing
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    Screen.MousePointer = vbDefault
    ThisModule = Me.Name & ".mnuEditLithologyDictionary_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
End Sub

Friend Sub EditLithologyPreference(Optional TopDepth As Double = -999, Optional BottomDepth As Double = -999)
   On Error GoTo err_handler
   
   'check if Lithology dictionary file path has been set
   If Trim(sLithoDictFile) = "" Then
      MsgBox "Lithology Dictionary file path is not set", vbExclamation, "Warning"
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Lithology Preferences for " & Trim(Current.Well.Name) & "...")
   Load frmInterpretiveLithology
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   
   If TopDepth = -999 And BottomDepth = -999 Then
      'frmInterpretiveLithology.Show vbModal
      frmInterpretiveLithology.ShowDialog
   ElseIf TopDepth <> -999 And BottomDepth = -999 Then
      frmInterpretiveLithology.ShowDialog TopDepth
   Else
      frmInterpretiveLithology.showAdd TopDepth, BottomDepth
   End If
   
exit_sub:
    Unload frmInterpretiveLithology
    Screen.MousePointer = vbDefault
    ShowStatus ("")
    Exit Sub

err_handler:
   LogError Err.Number, Err.Description, "EditLithologyPreferences"
    Resume exit_sub
End Sub

Private Sub mnuEditInterpretiveLithology_Click()
   EditLithologyPreference
End Sub

Private Sub mnuEditLWD_Click()
    Dim frm As frmLWD
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Logging While Drilling Form...")
    Set frm = New frmLWD
    frm.Well = Current.Well.ID
    frm.Hole = Current.Well.HoleID
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEditLWD_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    


End Sub

Public Sub mnuEditPlatform_Click()
Dim frm_Platform As frmPlatform
Dim bRefresh As Boolean

   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Platform...")
   
   Set frm_Platform = New frmPlatform
   
   With frm_Platform
      If .InitForm("EDIT") = True Then
         .Show vbModal, Me
         bRefresh = .bUpdateSketch
      End If
   End With
   
   ReleaseObject frm_Platform
   DoEvents
   
   If bRefresh Then
   
      Screen.MousePointer = vbHourglass
      If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
         frmSelectWell.ReLoad
      End If
      
      
      
      
      'Update Well Sketch
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetWellData
            '.GetFormationData
            '.GetCasingData
            '.GetPlugData
            '.GetTargetData
            
            .DetermineDepthScale
            
            .DrawSketch .picSketch
         End With
      End If
   
   End If
    
exit_sub:
   ReleaseObject frm_Platform
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".mnuEditPlatform_Click"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub

End Sub

Private Sub mnuEditProject_Click()
Dim frm_Project As frmProject

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Project...")

    Set frm_Project = New frmProject

    With frm_Project
         If .InitForm("EDIT") = True Then
            .Caption = "Edit Project"
            .Show vbModal, Me
        End If
    End With
    
    ShowStatus ("")
    Screen.MousePointer = vbDefault

    
    If Not (frm_Project Is Nothing) Then
        Set frm_Project = Nothing
    End If
    
    Screen.MousePointer = vbDefault

exit_sub:
    ReleaseObject frm_Project
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuEditProject_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub

Private Sub mnuEditSideTrack_Click()
  frmSideTrack.Show vbModal
  If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
    frmSelectWell.ReLoad
  Else
    ShowWellPanel
  End If
' refresh status panel
'
End Sub


Private Sub mnuEditSurvey_Click()
Dim frm_Survey As frmSurvey
Dim bRefresh As Boolean

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Survey...")
   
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
   
'   If bRefresh Then
'      Screen.MousePointer = vbHourglass
'      If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
'         frmSelectWell.ReLoad
'      End If
'
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetWellData
'            '.GetFormationData
'            '.GetCasingData
'            '.GetPlugData
'            '.GetTargetData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'
'   End If
    
exit_sub:
   ReleaseObject frm_Survey
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".mnuEditSurvey_Click"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
End Sub


Private Sub mnuEditWell_Click()
    
On Error GoTo 0
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading " & Trim(Current.Well.Name) & "...")
    DoEvents
    frmWellEdit.NewWell = False
    Load frmWellEdit
    frmWellEdit.Caption = "Edit Well"
    frmWellEdit.btnCancel.Visible = True
    frmWellEdit.Show vbModal, Me
    If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
        If bWriteOK And modMain.blnWriteWellMaint Then 'only refresh if user has write access to well
            frmSelectWell.ReLoad
        End If
    Else
      ShowWellPanel
    End If
  ' refresh status panel
  '
    ShowStatus ("")
    'mdiGeois.Caption = sAppName & " - " & Current.Well.Name
    
    
End Sub


Private Sub mnuFileBatchCopyWell_Click()
Dim oForm As frmWellCopyBatch

   On Error GoTo err_handler

   Set oForm = New frmWellCopyBatch
   oForm.Show vbModal, Me


exit_sub:
   ReleaseObject oForm
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuFileBatchCopyWell_Click()"
   Resume exit_sub
End Sub

Private Sub mnuFileCopyWell_Click()
Dim oForm As frmWellCopy

   On Error GoTo err_handler

   Set oForm = New frmWellCopy
   oForm.Show vbModal, Me


exit_sub:
   ReleaseObject oForm
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuFileCopyWell_Click()"
   Resume exit_sub

End Sub


Private Sub mnuFileDelete_Click()
    
  DeleteSideTrack
     
End Sub


Private Sub mnuFileExit_Click()
    'Close the database and exit the program
    Goodbye "File Menu"
End Sub


Private Sub mnuFileExport_Click()
Dim oExport As PDSIExport.StdFunctions

Exit Sub
   Set oExport = New PDSIExport.StdFunctions

   oExport.connectionString = cnRweb.connectionString
   oExport.HoleID = Current.Well.HoleID
   oExport.WellID = Current.Well.ID
   oExport.UserSet = Cur_UserSet
   oExport.UnitStr = Cur_DisplayUnit
   oExport.Export

   ReleaseObject oExport

Exit Sub

End Sub

Private Sub mnuFileImportCuttings_Click()
' Opens Document import form to select document type, word or excel
' Created by P Boothby on the 06/11/01

'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading document import form... " & Trim(Current.Well.Name) & "...")
'    Load frmImportData1
'
'    ShowStatus ("")
'    Screen.MousePointer = vbDefault
'    frmImportData1.Show vbModal
'    ShowStatus ("")

End Sub


Private Sub mnuFileImportGas_Click()
Dim oImport As PDSIImport.StdFunctions
'Dim bUpdate As Boolean
'
'   Screen.MousePointer = vbHourglass
'
'   frmImportGas.Show vbModal, Me
'   bUpdate = frmImportGas.bDataProcessed
'
'   ReleaseObject frmImportGas

   On Error GoTo err_handler
   
   Set oImport = New PDSIImport.StdFunctions
   With oImport
      .connectionString = cnRweb.connectionString
      .WellID = Current.Well.ID
      .WellName = Current.Well.Name
      .HoleID = Current.Well.HoleID
      .UserSet = Cur_UserSet
      .UnitStr = Cur_DisplayUnit
      .RWEB_Path = sLocalPath 'App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = bWriteOK
      .Sec_Level = Sec_Level '2 'ops_user
      .userId = gUserID
      .UserName = gUserName
      .SetHelp App.HelpFile '"D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      .Import wzGasData
   End With
   ReleaseObject oImport
   
   DoEvents
   
   ShowStatus ("Ready")

   DoEvents

   'If bUpdate Then
      'Update Well Sketch
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetGasData
            .DetermineDepthScale
            '.DrawSketch .picSketch
            .DrawGas .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
   'End If
   
exit_sub:
   ReleaseObject oImport
   ShowStatus ("Ready")
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuFileImportGas_Click()"
   Resume exit_sub
End Sub


Private Sub mnuFileImportMud_Click()
Dim oImport As PDSIImport.StdFunctions
'Dim bUpdate As Boolean
'
'   Screen.MousePointer = vbHourglass
'
'   frmImportMud.Show vbModal, Me
'   bUpdate = frmImportMud.bDataProcessed
'
'   ReleaseObject frmImportMud

   On Error GoTo err_handler
   
   'MsgBox ("Masuk Import Survey 1")
   
   Set oImport = New PDSIImport.StdFunctions
   
   'MsgBox ("Masuk Import Survey 2")
   
   With oImport
      .connectionString = cnRweb.connectionString
      .WellID = Current.Well.ID
      .WellName = Current.Well.Name
      .HoleID = Current.Well.HoleID
      .UserSet = Cur_UserSet
      .UnitStr = Cur_DisplayUnit
      .RWEB_Path = sLocalPath 'App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = bWriteOK
      .Sec_Level = Sec_Level '2 'ops_user
      .userId = gUserID
      .UserName = gUserName
      .SetHelp App.HelpFile '"D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      'MsgBox ("Masuk Import Survey 3")
      
      .Import wzDrillingData
   End With
   
   'MsgBox ("Masuk Import Survey 4")
   
   ReleaseObject oImport
   
   'MsgBox ("Masuk Import Survey 5")
   
   DoEvents
   
exit_sub:
   'MsgBox ("Masuk Import Survey 6 Exit Sub")
   
   ReleaseObject oImport
   ShowStatus ("Ready")
   Exit Sub
   
err_handler:
   'MsgBox ("Masuk Import Survey 7 Error Handler")

   LogError Err.Number, Err.Description, Me.Name & ".mnuFileImportMud_Click()"
   Resume exit_sub
End Sub





Public Sub mnuFileNew_Click()

Dim lTotal As Long      ' Modified by PB on the 15/6/97.
Dim sMessage As String  ' Only Allows the user to have 5 well records in Data base.
Dim i As Integer        ' Modified by PB on the 15/6/97.
Dim sSql As String
Dim lErr As Long, sErrMsg As String
Dim sSetting As String

Dim ls_WellUserID As String

    On Error GoTo err_handler
    
    ShowStatus ("Creating new well...")
    Screen.MousePointer = vbHourglass
    
    RWEB_Open
    
    
'   generate primary keys for new Well and Hole records
retry:
   
   Current.Well.ID = CreateGUID
   Current.Well.HoleID = CreateGUID
   ls_WellUserID = CreateGUID
   
   
   'First create Well_Table Record
   '===============================
   
   On Error Resume Next
   cnRweb.BeginTrans
   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
      sSql = "INSERT INTO Well_Table (Seq, Well, DataSourceID,ArchiveFlag,QC_Flag, StatusID, PurposeID) "
      sSql = sSql & " SELECT " & SqlChar(Current.Well.ID) & "," & SqlChar("NEW WELL") & ", " & SqlGUID(Cur_DataSource) & ",0,0, "
      sSql = sSql & " LU_Well_Classification.WellClassID, LU_Well_Classification_1.WellClassID "
      sSql = sSql & " FROM LU_Well_Classification, LU_Well_Classification AS LU_Well_Classification_1 "
      sSql = sSql & " WHERE (((LU_Well_Classification.Class_Name)=" & SqlChar("Permitted") & ")"
      sSql = sSql & " AND ((LU_Well_Classification_1.Class_Name)=" & SqlChar("Wildcat") & "))"
      sSql = sSql & ""
   Else
      sSql = "INSERT INTO Well_Table (Seq, Well, DataSourceID,ArchiveFlag,QC_Flag, StatusID, PurposeID) " _
          & " SELECT " & SqlChar(Current.Well.ID) & "," & SqlChar("NEW WELL") & ", " & SqlGUID(Cur_DataSource) & ",0,0 " _
          & " ,(SELECT WellClassID FROM LU_Well_Classification WHERE Class_Name = " & SqlChar("Permitted") & ")" _
          & " ,(SELECT WellClassID FROM LU_Well_Classification WHERE Class_Name = " & SqlChar("Wildcat") & ")"
   End If
   Err.Clear
   cnRweb.Errors.Clear

   cnRweb.Execute sSql
    
   If Err.Number <> 0 Then
      lErr = Err.Number
      sErrMsg = Err.Description
      
      cnRweb.RollbackTrans
      
      If lErr = -2147217900 Then
         Err.Clear
         GoTo retry
      End If
      
      LogError lErr, sErrMsg, ThisModule
      GoTo exit_sub
    
   End If
   
   
   'Next create Sidetrack Record
   '=============================
   sSql = "INSERT INTO tblSideTrack (HoleId, WellID, SideTrack, WellType, HoleTypeID) " _
       & " SELECT " & SqlChar(Current.Well.HoleID) & "," & SqlChar(Current.Well.ID) & ",0," & SqlChar("Main") & ",WellClassID " _
       & " FROM LU_Well_Classification " _
       & " WHERE Class_Name = " & SqlChar("Initial")
   cnRweb.Execute sSql
   
   If Err.Number <> 0 Then
      lErr = Err.Number
      sErrMsg = Err.Description
      
      cnRweb.RollbackTrans
      
      If lErr = -2147217900 Then
         Err.Clear
         GoTo retry
      End If
      
      LogError lErr, sErrMsg, Me.Name & ".mnuFileNew_Click"
      
      GoTo exit_sub
   End If
   
   
   'Next assign security for this Well/User combination
   '====================================================
'   sSQL = "INSERT INTO Well_User_Sec (Well_User_ID, Well_ID, Sec_User) " _
'      & "VALUES (" _
'      & SqlChar(ls_WellUserID) _
'      & "," & SqlChar(WellID) _
'      & "," & SqlChar(gUserID) & ")"
'   cnRweb.Execute sSQL
'
'   If Err.Number <> 0 Then
'      lErr = Err.Number
'      sErrMsg = Err.Description
'
'      cnRweb.RollbackTrans
'
'      If lErr = -2147217900 Then
'         Err.Clear
'         GoTo retry
'      End If
'
'      LogError lErr, sErrMsg, Me.Name & ".mnuFileNew_Click"
'
'      GoTo exit_sub
'   End If
   
   
   'Add security for Ops
'   If Sec_Level = WellSite_User Then
'      ls_WellUserID = CreateGUID
'      sSQL = "INSERT INTO Well_User_Sec (Well_User_ID, Well_ID, Sec_User) " _
'         & "VALUES (" _
'         & SqlChar(ls_WellUserID) _
'         & "," & SqlChar(WellID) _
'         & "," & SqlChar(gUserID) & ")"
'      sSQL = "INSERT INTO Well_User_Sec (Well_User_ID, Well_ID, Sec_User) "
'      sSQL = sSQL & " SELECT " & SqlChar(ls_WellUserID)
'      sSQL = sSQL & " ," & SqlChar(WellID)
'      sSQL = sSQL & " ,Sec_User "
'      sSQL = sSQL & " FROM tblSecurity_User WHERE Sec_Level=2"
'      cnRweb.Execute sSQL
'
'      If Err.Number <> 0 Then
'         lErr = Err.Number
'         sErrMsg = Err.Description
'
'         cnRweb.RollbackTrans
'
'         If lErr = -2147217900 Then
'            Err.Clear
'            GoTo retry
'         End If
'
'         LogError lErr, sErrMsg, Me.Name & ".mnuFileNew_Click"
'
'         GoTo exit_sub
'      End If
'   End If
   
   'Finally Commit changes
   '=======================
   cnRweb.CommitTrans
   RWEB_Close
   
   
   On Error GoTo err_handler
   frmWellEdit.NewWell = True
   frmWellEdit.Caption = "Add Well"
   frmWellEdit.btnCancel.Visible = True
   frmWellEdit.optBatchType(0).Value = False '//YFC20230103
   frmWellEdit.optBatchType(1).Value = True '//YFC20230103
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   frmWellEdit.Show vbModal, Me
    If EditWell_Result = ok Then
        
       OpenSettingsRS sLocalPath
       UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
       UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
       
      'OpenSettingsRS
      sSetting = GetSettingFromRS(App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0")
      If val(sSetting) = 1 Then
         UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "1"
         mdiGeois.mnuFileWellSketchShowGas.CHECKED = False
         mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = True
      Else
         UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0"
         mdiGeois.mnuFileWellSketchShowGas.CHECKED = True
         mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = False
      End If
       
'AS-20151015
   sSetting = GetSettingFromRS(App.Title, "HoleSizeText", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      mdiGeois.mnuFileWellSketchShowHoleComments.CHECKED = True
      mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED = False
   Else
      mdiGeois.mnuFileWellSketchShowHoleComments.CHECKED = False
      mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED = True
   End If
   
   
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Get Setting from config file
'-------------------------------------------------------------------------------
    
   sSetting = GetSettingFromRS(App.Title, "ROP Calculation", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "1"
      mdiGeois.mnuFileROPStandard.CHECKED = False
      mdiGeois.mnuFileROPOvertime.CHECKED = True
   Else
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "0"
      mdiGeois.mnuFileROPStandard.CHECKED = True
      mdiGeois.mnuFileROPOvertime.CHECKED = False
   End If
       
      'AS-20130719
      'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1") = "1"
      'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0")
      gInterpretiveLithoVisibility = LithoVisibility(GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0"))
      
      
      If gInterpretiveLithoVisibility Then
         UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1"
         mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = True
      Else
         UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0"
         mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = False
      End If
       
      SaveSettingsRS
      CloseSettingsRS
        
      WellSelected (True)
      UpdateParentHoles
      
      'Update user permission for new well
      PopulateUserPermissionsForNewWell
      objCurrentUser.GetPermissionsForAllWells
      
      If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
        frmSelectWell.ReLoad
      Else
        ShowWellPanel
      End If
        
      'Update Well Sketch
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetWellData
            .GetFormationData
            .GetCasingData
            .GetPlugData
            .GetTargetData
            .GetDeviationData
            .GetLoggingData
            .GetCoringData
            .GetCuttingsData
            .GetLithoData 'ARS-20131007
            .GetFTIRData   'ARS-20140514
            .GetGasData
            .GetBitRunData
            .GetLWDData
            .GetMudData
            
            .GetLessonData
            
            .DetermineDepthScale
            
            .DrawSketch .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
      
      'refresh status panel
      '
        

        
    Else
        'Delete this cancelled well
        'Delete the sidetrack
        WellSelected (False)
        RWEB_Open
        On Error Resume Next
        cnRweb.BeginTrans
        sSql = "DELETE FROM tblSideTrack Where HoleId = " & SqlChar(Current.Well.HoleID)
        cnRweb.Execute sSql
        If Err.Number <> 0 Then
            LogError Err.Number, Err.Description, Me.Name & ".mnuFileNew_Click"
            cnRweb.RollbackTrans
            GoTo exit_sub
        Else
            'delete security against well
            sSql = "DELETE FROM Well_User_Sec Where Well_ID = " & SqlChar(Current.Well.ID)
            cnRweb.Execute sSql
            If Err.Number <> 0 Then
               LogError Err.Number, Err.Description, Me.Name & ".mnuFileNew_Click"
               cnRweb.RollbackTrans
               GoTo exit_sub
            Else
               'delete main hole too
               sSql = "DELETE FROM Well_Table Where Seq = " & SqlChar(Current.Well.ID)
               cnRweb.Execute sSql
               If Err.Number <> 0 Then
                   LogError Err.Number, Err.Description, Me.Name & ".mnuFileNew_Click"
                   cnRweb.RollbackTrans
                   GoTo exit_sub
               Else
                   cnRweb.CommitTrans
                   RWEB_Close
                   'this will set the dropdown list to show no selected well
                   'next time this form is loaded
                   Current.Well.ID = "{00000000-0000-0000-0000-000000000000}"
                   Current.Well.HoleID = "{00000000-0000-0000-0000-000000000000}"
               
               
               End If
            End If
        End If
    End If
    
    
exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuFileNew_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub

Private Sub PopulateUserPermissionsForNewWell()
    
    'create default security
    Dim objFacade As clsSecurityFacade, objSecMngr As clsSecurityManager
    Set objFacade = New clsSecurityFacade
    objFacade.Init cnRweb.connectionString
    Set objSecMngr = objFacade.GetSecurityManager()
    objSecMngr.CreateUserDefaultPermissionForWell Current.Well.ID
        
End Sub

Public Sub mnuFileOpen_Click()
Dim sSetting As String

   'The user must select a well before the
   'well edit screen can be enabled
     
   bDeleteWell = False
   ShowStatus ("Listing Existing Wells...")
   Screen.MousePointer = vbHourglass
   Load frmSelectWell
   frmSelectWell.ReLoad
   
   ShowStatus ("")
   Screen.MousePointer = vbDefault
    
'x   TranslucencyInit frmSelectWell.hwnd
      
   frmSelectWell.Show vbModeless
      
'   frmSelectWell.ZOrder -1
'x   FadeForm frmSelectWell.hwnd, True
    
   OpenSettingsRS sLocalPath
   sSetting = GetSettingFromRS(App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "1"
      mdiGeois.mnuFileWellSketchShowGas.CHECKED = False
      mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = True
   Else
      UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0"
      mdiGeois.mnuFileWellSketchShowGas.CHECKED = True
      mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = False
   End If
   
   
   'AS-20151015
   sSetting = GetSettingFromRS(App.Title, "HoleSizeText", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      mdiGeois.mnuFileWellSketchShowHoleComments.CHECKED = True
      mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED = False
   Else
      mdiGeois.mnuFileWellSketchShowHoleComments.CHECKED = False
      mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED = True
   End If
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-2.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Get Setting from config file
'-------------------------------------------------------------------------------
    
   sSetting = GetSettingFromRS(App.Title, "ROP Calculation", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "1"
      mdiGeois.mnuFileROPStandard.CHECKED = False
      mdiGeois.mnuFileROPOvertime.CHECKED = True
   Else
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "0"
      mdiGeois.mnuFileROPStandard.CHECKED = True
      mdiGeois.mnuFileROPOvertime.CHECKED = False
   End If
    
   'AS-20130719
   'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Display Interpretive Lithology", Current.Well.HoleID, "1") = "1"
   'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Display Interpretive Lithology", Current.Well.HoleID, "0")
   
   gInterpretiveLithoVisibility = LithoVisibility(GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0"))
   
   If gInterpretiveLithoVisibility Then
      UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1"
      mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = True
   Else
      UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0"
      mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = False
   End If
    
   SaveSettingsRS
   CloseSettingsRS
    
   ' Select Case SelectWell_Result
   '     Case OK
   '         WellSelected (True)
   '         MsgBox "" & Trim(Current.Well.Name) & " has been activated.", vbOKOnly + vbInformation, "Well Selected"
   '     Case NEW_WELL
   '         WellSelected (True)
   '         mnuFileNew_Click
   '     Case Else
   '         WellSelected (False)
   ' End SelectOn Error GoTo err_handler
   
    
End Sub


Private Sub mnuFileViewWellStatusWellSketch_Click()

End Sub
'Public Enum UnitTypeEnum
'    UnitTypeImperial = 0
'    UnitTypeMetric = 1
'    UnitTypeAPI = 2
'    UnitTypeCustom = 3
'End Enum
'
'Public Enum DialogMode
'    DialogStart     'first shown (all system folder shown)
'    DialogOpen      'open template (only my exports and my shared shown)
'    DialogSave      'save template (only my exports and my shared shown)
'    DialogNew       'new template (only new folder shown)
'End Enum


Private Sub mnuFileQueryExportNew_Click()
Dim oREX As Object
Dim strRWebConnection As String
Dim strQueryConnection As String
Dim UnitType As Long

   'Sample usage:
   'Dim objQry As RWebQry.QueryExport
   'Set objQry = New RWebQry.QueryExport
   'objQry.Init strRWebConnection, strQueryConnection, strUserID, UnitTypeImperial, strWell
   'objQry.ShowExport DialogNew
   
   If Not IsXML3_Installed Then
      MsgBox "This feature requires MSXML3 to be installed.", vbExclamation + vbOKOnly, "MSXML3 not installed"
      GoTo exit_sub
   End If
   
   On Error Resume Next
   Set oREX = CreateObject("PDSIQry.QueryExport")
   'Set oREX = New PDSIQry.QueryExport
   If oREX Is Nothing Then
        MsgBox "Unable to create REX object.", vbInformation + vbOKOnly, "Object not created"
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
   
   strRWebConnection = cnRweb.connectionString
   If gQryDB = "" Then
      strQueryConnection = strRWebConnection
   Else
      strQueryConnection = "Provider=SQLOLEDB;"
      'strQueryConnection = strQueryConnection & "Data Source=" & "DESKTOP03;" 'cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Data Source=" & cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Initial Catalog=" & gQryDB & ";" '"RWebQry;"
      strQueryConnection = strQueryConnection & "User ID=" & cnRweb.Properties("User ID").Value & ";"
      strQueryConnection = strQueryConnection & "Password=" & cnRweb.Properties("Password").Value & ";"
   End If
   
   Select Case Cur_DisplayUnit
      Case "ImperialUnits_Id": UnitType = 0
      Case "MetricUnits_Id": UnitType = 1
      Case "API_Units_Id": UnitType = 2
      Case "CustomUnits_Id": UnitType = 3
      Case Else
         UnitType = 1
   End Select
   
   Me.MousePointer = vbHourglass
   
   oREX.Init strRWebConnection, strQueryConnection, gUserID, UnitType, Current.Well.HoleID 'sProjectID 'WellID
   oREX.ShowExport 3 'DialogNew
   
exit_sub:
   ReleaseObject oREX
   Me.MousePointer = vbDefault
   'Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuFileQueryExportNew_Click()"
   Resume exit_sub
 Resume
End Sub

Private Sub mnuFileQueryExportSaved_Click()
Dim oREX As Object
Dim strRWebConnection As String
Dim strQueryConnection As String
Dim UnitType As Long

   'Sample usage:
   'Dim objQry As RWebQry.QueryExport
   'Set objQry = New RWebQry.QueryExport
   'objQry.Init strRWebConnection, strQueryConnection, strUserID, UnitTypeImperial, strWell
   'objQry.ShowExport DialogNew
   
   If Not IsXML3_Installed Then
      MsgBox "This feature requires MSXML3 to be installed.", vbExclamation + vbOKOnly, "MSXML3 not installed"
      GoTo exit_sub
   End If
   
   On Error Resume Next
   
   Set oREX = New PDSIQry.QueryExport
   If oREX Is Nothing Then
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
   
   strRWebConnection = cnRweb.connectionString
   If gQryDB = "" Then
      strQueryConnection = strRWebConnection
   Else
      strQueryConnection = "Provider=SQLOLEDB;"
      'strQueryConnection = strQueryConnection & "Data Source=" & "DESKTOP03;" 'cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Data Source=" & cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Initial Catalog=" & gQryDB & ";" '"RWebQry;"
      strQueryConnection = strQueryConnection & "User ID=" & cnRweb.Properties("User ID").Value & ";"
      strQueryConnection = strQueryConnection & "Password=" & cnRweb.Properties("Password").Value & ";"
   End If
   
   Select Case Cur_DisplayUnit
      Case "ImperialUnits_Id": UnitType = 0
      Case "MetricUnits_Id": UnitType = 1
      Case "API_Units_Id": UnitType = 2
      Case "CustomUnits_Id": UnitType = 3
      Case Else
         UnitType = 1
   End Select

   'Screen.MousePointer = vbHourglass
   Me.MousePointer = vbHourglass
   
   oREX.Init strRWebConnection, strQueryConnection, gUserID, UnitType, Current.Well.HoleID 'sProjectID 'WellID
   oREX.ShowExport 1 'DialogOpen
   
exit_sub:
   ReleaseObject oREX
   'Screen.MousePointer = vbDefault
   Me.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuFileQueryExportSaved_Click()"
   Resume exit_sub
 Resume
End Sub


Private Function GetTemplateID(ByVal sTemplateName As String) As String
Dim strRWebConnection As String
Dim strQueryConnection As String
Dim oRS As ADODB.Recordset
Dim oQryCon As ADODB.Connection
Dim sTemplateID As String
Dim sSql As String

   On Error GoTo err_handler
   
   strRWebConnection = cnRweb.connectionString
   If gQryDB = "" Then
      strQueryConnection = strRWebConnection
   Else
      strQueryConnection = "Provider=SQLOLEDB;"
      'strQueryConnection = strQueryConnection & "Data Source=" & "DESKTOP03;" 'cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Data Source=" & cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Initial Catalog=" & gQryDB & ";" '"RWebQry;"
      strQueryConnection = strQueryConnection & "User ID=" & cnRweb.Properties("User ID").Value & ";"
      strQueryConnection = strQueryConnection & "Password=" & cnRweb.Properties("Password").Value & ";"
   End If
   
   Set oQryCon = New ADODB.Connection
   oQryCon.connectionString = strQueryConnection
   oQryCon.open
   
   sSql = "SELECT QRY_TEMPLATEID FROM QUERY_TEMPLATES "
   sSql = sSql & " WHERE CUSTOM_NAME=" & SqlChar(sTemplateName)
   
   Set oRS = New ADODB.Recordset
   oRS.open sSql, oQryCon, adOpenForwardOnly, adLockReadOnly, adCmdText
   If oRS.State = adStateOpen Then
      If Not oRS.EOF Then
         sTemplateID = oRS.Fields(0).Value
      End If
   End If
   
exit_function:
   On Error Resume Next
   ReleaseObject oRS
   ReleaseObject oQryCon
   GetTemplateID = sTemplateID
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetTemplateID()"
   Resume exit_function
 Resume
End Function


Public Sub GenerateTemplateMenu()
Dim oREX As Object
Dim strRWebConnection As String
Dim strQueryConnection As String
Dim UnitType As Long
Dim sTemplates() As String
Dim lVar As Long
Dim sCaption As String

   On Error Resume Next
   Set oREX = New PDSIQry.QueryExport
   If oREX Is Nothing Then
      GoTo exit_sub
   End If
   On Error GoTo err_handler

   strRWebConnection = cnRweb.connectionString
   If gQryDB = "" Then
      strQueryConnection = strRWebConnection
   Else
      strQueryConnection = "Provider=SQLOLEDB;"
      'strQueryConnection = strQueryConnection & "Data Source=" & "DESKTOP03;" 'cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Data Source=" & cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Initial Catalog=" & gQryDB & ";" '"RWebQry;"
      strQueryConnection = strQueryConnection & "User ID=" & cnRweb.Properties("User ID").Value & ";"
      strQueryConnection = strQueryConnection & "Password=" & cnRweb.Properties("Password").Value & ";"
   End If

   Select Case Cur_DisplayUnit
      Case "ImperialUnits_Id": UnitType = 0
      Case "MetricUnits_Id": UnitType = 1
      Case "API_Units_Id": UnitType = 2
      Case "CustomUnits_Id": UnitType = 3
      Case Else
         UnitType = 1
   End Select

   oREX.Init strRWebConnection, strQueryConnection, gUserID, UnitType, Current.Well.ID

   sTemplates = oREX.GetSystemTemplates

'   oREX.ShowExport 1 'DialogOpen
   For lVar = LBound(sTemplates) To UBound(sTemplates)
      Load mnuFileQueryNewSystem(lVar)
      mnuFileQueryNewSystem(lVar).Visible = True
      mnuFileQueryNewSystem(lVar).Enabled = True
      mnuFileQueryNewSystem(lVar).Caption = "New " & sTemplates(lVar)
   Next

exit_sub:
   mnuFileQueryNewSystem(0).Visible = False
   mnuFileQueryNewSystem(0).Enabled = False
   ReleaseObject oREX
   
   'Check to see if any menus loaded
   On Error Resume Next
   sCaption = mnuFileQueryNewSystem(1).Caption
   If Err.Number <> 0 Then
      mnuFileQuerySep1.Enabled = False
      mnuFileQuerySep1.Visible = False
   End If
   Exit Sub

err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".GenerateTemplateMenu()"
   Resume exit_sub
 Resume

End Sub

Private Sub mnuFileQueryNewSystem_Click(index As Integer)
Dim oREX As Object
Dim strRWebConnection As String
Dim strQueryConnection As String
Dim UnitType As Long
Dim sTemplateName As String

'mnuFileQueryNewSystem(Index).Caption

If mnuFileQueryNewSystem(index).Caption <> "xxx" Then
   'Sample usage:
   'Dim objQry As RWebQry.QueryExport
   'Set objQry = New RWebQry.QueryExport
   'objQry.Init strRWebConnection, strQueryConnection, strUserID, UnitTypeImperial, strWell
   'objQry.ShowExport DialogNew
   
   If Not IsXML3_Installed Then
      MsgBox "This feature requires MSXML3 to be installed.", vbExclamation + vbOKOnly, "MSXML3 not installed"
      GoTo exit_sub
   End If
   
   On Error Resume Next
   
   Set oREX = New PDSIQry.QueryExport
   If oREX Is Nothing Then
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
   
   strRWebConnection = cnRweb.connectionString
   If gQryDB = "" Then
      strQueryConnection = strRWebConnection
   Else
      strQueryConnection = "Provider=SQLOLEDB;"
      'strQueryConnection = strQueryConnection & "Data Source=" & "DESKTOP03;" 'cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Data Source=" & cnRweb.Properties("Data Source") & ";"
      strQueryConnection = strQueryConnection & "Initial Catalog=" & gQryDB & ";" '"RWebQry;"
      strQueryConnection = strQueryConnection & "User ID=" & cnRweb.Properties("User ID").Value & ";"
      strQueryConnection = strQueryConnection & "Password=" & cnRweb.Properties("Password").Value & ";"
   End If
   
   Select Case Cur_DisplayUnit
      Case "ImperialUnits_Id": UnitType = 0
      Case "MetricUnits_Id": UnitType = 1
      Case "API_Units_Id": UnitType = 2
      Case "CustomUnits_Id": UnitType = 3
      Case Else
         UnitType = 1
   End Select

   Screen.MousePointer = vbHourglass
   'Me.MousePointer = vbHourglass
   
   oREX.Init strRWebConnection, strQueryConnection, gUserID, UnitType, Current.Well.HoleID 'sProjectID 'WellID
 
   sTemplateName = mnuFileQueryNewSystem(index).Caption
   If Left$(sTemplateName, 4) = "New " Then
      sTemplateName = Mid$(sTemplateName, 5)
   End If
   oREX.ShowExportByTemplateID (GetTemplateID(sTemplateName))
'Else
'   GenerateTemplateMenu
End If

exit_sub:
   ReleaseObject oREX
   Screen.MousePointer = vbDefault
   'Me.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuFileQueryExportSaved_Click()"
   Resume exit_sub
 Resume
End Sub


Private Sub mnuFileROPOvertime_Click()
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-3.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Set Setting to ROP Overtime
'-------------------------------------------------------------------------------
   If mnuFileROPStandard.CHECKED Then
      mnuFileROPOvertime.CHECKED = True
      mnuFileROPStandard.CHECKED = False
   
      OpenSettingsRS sLocalPath
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "1"
      SaveSettingsRS
      CloseSettingsRS
   End If

End Sub

Private Sub mnuFileROPStandard_Click()
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-4.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Set Setting to ROP Avg Standard
'-------------------------------------------------------------------------------
   If mnuFileROPOvertime.CHECKED Then
      mnuFileROPOvertime.CHECKED = False
      mnuFileROPStandard.CHECKED = True
   
      OpenSettingsRS sLocalPath
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "0"
      SaveSettingsRS
      CloseSettingsRS
   End If
End Sub

Public Sub mnuFileViewWellSketch_Click()
      'wyn 05/08/2003
   If gblnWellAuthorisation = True Then
      If Trim$(Current.Well.ID) <> "" Then
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Well Sketch Form for " & Trim(Current.Well.Name) & "...")
         DoEvents
         
         'Load frmWellGraphic
         Load frmWellSketch
         
         ShowStatus ("")
         Screen.MousePointer = vbDefault
         'frmWellGraphic.Show 'vbModal, Me
               
         TranslucencyInit frmWellSketch.hwnd
         
         frmWellSketch.Show 'vbModal, Me
         'frmWellSketch.ZOrder -1
         
         FadeForm frmWellSketch.hwnd, True
         
         ShowStatus ("")
      End If
   End If
End Sub


Private Sub mnuFileWellSketchInterpretiveLithology_Click()
'AS-20130719
   mnuFileWellSketchInterpretiveLithology.CHECKED = Not mnuFileWellSketchInterpretiveLithology.CHECKED
   
   If mnuFileWellSketchInterpretiveLithology.CHECKED Then
      gInterpretiveLithoVisibility = True
   Else
      gInterpretiveLithoVisibility = False
   End If
   
   OpenSettingsRS sLocalPath
   UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, IIf(gInterpretiveLithoVisibility, "1", "0")
   'UpdateSettingInRS App.Title, "Settings", "Lithology Overlay Visibility Hole", HoleID
   
   SaveSettingsRS
   CloseSettingsRS
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .DrawLithology .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Sub mnuFileWellSketchShowGas_Click()
   If mnuFileWellSketchShowMLGas.CHECKED Then
      mnuFileWellSketchShowGas.CHECKED = True
      mnuFileWellSketchShowMLGas.CHECKED = False
      
      OpenSettingsRS sLocalPath
      UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0"
      SaveSettingsRS
      CloseSettingsRS
      
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetGasData
            
            .DetermineDepthScale
            
            '.DrawSketch .picSketch
            .DrawGas .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
   'Else
   '   mnuFileWellSketchShowGas.CHECKED = False
   '   mnuFileWellSketchShowMLGas.CHECKED = True
   End If
   
End Sub


Private Sub mnuFileWellSketchShowHoleComments_Click()
   If mnuFileWellSketchShowHoleSize.CHECKED Then
      mnuFileWellSketchShowHoleSize.CHECKED = False
      mnuFileWellSketchShowHoleComments.CHECKED = True
      
      OpenSettingsRS sLocalPath
      UpdateSettingInRS App.Title, "HoleSizeText", Current.Well.HoleID, "1"
      SaveSettingsRS
      CloseSettingsRS

      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .DrawSketch .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
   End If
End Sub

Private Sub mnuFileWellSketchShowHoleSize_Click()
   If mnuFileWellSketchShowHoleComments.CHECKED Then
      mnuFileWellSketchShowHoleSize.CHECKED = True
      mnuFileWellSketchShowHoleComments.CHECKED = False
      
      OpenSettingsRS sLocalPath
      UpdateSettingInRS App.Title, "HoleSizeText", Current.Well.HoleID, "0"
      SaveSettingsRS
      CloseSettingsRS

      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .DrawSketch .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
   End If
   
End Sub

Private Sub mnuFileWellSketchShowMLGas_Click()
   If mnuFileWellSketchShowGas.CHECKED Then
      mnuFileWellSketchShowGas.CHECKED = False
      mnuFileWellSketchShowMLGas.CHECKED = True

      OpenSettingsRS sLocalPath
      UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "1"
      SaveSettingsRS
      CloseSettingsRS

      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetGasData
            
            .DetermineDepthScale
            
            '.DrawSketch .picSketch
            .DrawGas .picSketch
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
   'Else
   '   mnuFileWellSketchShowGas.CHECKED = True
   '   mnuFileWellSketchShowMLGas.CHECKED = False
   End If
   
End Sub


Private Sub mnuGasProperties_Click()
   Call frmWellSketch.mnuGasProperties_Click
End Sub

Private Sub mnuHandyConversion_Click()
Dim UOM As HandyConversion
  
  On Error GoTo err_handler
  
  
  Set UOM = New HandyConversion
  UOM.connectionString = cnRweb.connectionString
  UOM.HandyConversion
  
  If UOM.ErrorNumber <> 0 Then
    LogError UOM.ErrorNumber, UOM.errorMsg, Me.Name & ".mnuHandyConversion_Click"
  End If
  

exit_sub:
   ReleaseObject UOM
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".mnuHandyConversion_Click"
    Resume Next 'exit_sub
    
End Sub


Private Sub mnuHelpContents_Click()
   Call HtmlHelp(Me.hwnd, App.HelpFile, HH_DISPLAY_TOC, ByVal 0)
End Sub


Private Sub mnuHelpINdex_Click()
   Call HtmlHelp(Me.hwnd, App.HelpFile, HH_DISPLAY_INDEX, ByVal 0)
End Sub


Private Sub mnuHelpSearch_Click()
Dim HH_FTS_QUERY As tagHH_FTS_QUERY

   With HH_FTS_QUERY
      .cbStruct = Len(HH_FTS_QUERY)
      .fStemmedSearch = 0&
      .fTitleOnly = 0&
      .fUniCodeStrings = 0&
      .iProximity = 0&
      .pszSearchQuery = ""
      .pszWindow = ""
      .fExecute = 1&
   End With

   Call HTMLHelpCallSearch(Me.hwnd, App.HelpFile, HH_DISPLAY_SEARCH, HH_FTS_QUERY)
End Sub


Private Sub mnuImperial_Click()
  mnuImperial.CHECKED = Not mnuImperial.CHECKED
  If mnuImperial.CHECKED Then
    mdiGeois.StatusBar1.Panels("pnlUnits").Text = "Imperial Units"
    mnuMetric.CHECKED = False
 '  mnuImperial.CHECKED = False
    mnuAPI.CHECKED = False
    mnuCustom.CHECKED = False
    Cur_DisplayUnit = "ImperialUnits_Id"
    UpdateUOM_Setting
  End If
End Sub


Private Sub mnuLockInterpretation_Click()
'AS-20140428
   Dim sSql As String
   If (Sec_Level = Ops_User) Then
      sSql = "Update Interpretive_Lithology_State set IsLocked="
      If bInterpretiveLithologyLocked Then
         sSql = sSql & "0"
      Else
         sSql = sSql & "-1"
      End If
      sSql = sSql & ", LockedBy=" & SqlChar(gUserID)
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
   End If
   
   modMain.CheckInterpretiveLithology
End Sub

Private Sub mnuMetric_Click()
  mnuMetric.CHECKED = Not mnuMetric.CHECKED
  If mnuMetric.CHECKED Then
    mdiGeois.StatusBar1.Panels("pnlUnits").Text = "Metric Units"
  ' mnuMetric.CHECKED = True
    mnuImperial.CHECKED = False
    mnuAPI.CHECKED = False
    mnuCustom.CHECKED = False
    Cur_DisplayUnit = "MetricUnits_Id"
    UpdateUOM_Setting
  End If
End Sub



Private Sub mnuNewPlatform_Click()
Dim frm_Platform As frmPlatform
Dim bRefresh As Boolean

   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Platform...")
   
   Set frm_Platform = New frmPlatform

   With frm_Platform
      If .InitForm("NEW") = True Then
         .Show vbModal, Me
         bRefresh = .bUpdateSketch
      End If
   End With
    
   ReleaseObject frm_Platform
   DoEvents
   
   If bRefresh Then
      Screen.MousePointer = vbHourglass
      If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
         frmSelectWell.ReLoad
      End If
      
      'Update Well Sketch
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetWellData
            '.GetFormationData
            '.GetCasingData
            '.GetPlugData
            '.GetTargetData
            
            .DetermineDepthScale
            
            .DrawSketch .picSketch
         End With
      End If
   
   End If
    
exit_sub:
   ReleaseObject frm_Platform
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".mnuNewPlatform_Click"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub

End Sub


Private Sub mnuNewProject_Click()
Dim iIndex As Integer
Dim frm_Project As frmProject

   On Error GoTo err_handler

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Project...")

    Set frm_Project = New frmProject

    With frm_Project
         .Caption = "Add Project"
         If .InitForm("ADD") = True Then
            .Show vbModal, Me

         End If
    End With

exit_sub:
    ReleaseObject frm_Project
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    Exit Sub

  
err_handler:
    ThisModule = Me.Name & ".mnuNewProject_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub


Private Sub mnuNewSideTrack_Click()
Dim frmAdd As frmSidetrackAE
Dim NewSidetrackID As String
Dim rsSidetrack As ADODB.Recordset
Dim cu As PDSIUOM.UOM
Dim sSql As String

   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set frmAdd = New frmSidetrackAE
   
   frmAdd.InitialiseAdd
   frmAdd.Show vbModal, Me
   
   If frmAdd.DialogResult = True Then
      Set rsSidetrack = New ADODB.Recordset
      RWEB_Open
      sSql = "SELECT * FROM tblSideTrack WHERE WellID = " & SqlChar(Current.Well.ID)
      rsSidetrack.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      rsSidetrack.Properties.Item("Unique Table") = "tblSideTrack"
      rsSidetrack.Properties("Update Criteria") = adCriteriaKey
      
      With rsSidetrack
         NewSidetrackID = CreateGUID
         .AddNew
         .Fields("HoleId").Value = NewSidetrackID
         .Fields("WellID").Value = Current.Well.ID
         .Fields("Sidetrack").Value = 1
         .Fields("ParentHoleID").Value = frmAdd.ParentHole
         
         'Sidetrack# (WellType)
         .Fields("WellType").Value = frmAdd.txtSidetrackNumber.Text
         'HoleType
         .Fields("HoleTypeID").Value = frmAdd.HoleType
         'Kickoff MD
         .Fields("ko_depth").Value = cu.storeY("tblSideTrack", "ko_depth", frmAdd.txtKickOffMD.Text)
         'Kickoff TVD
         If Len(frmAdd.txtKickOffTVD.Text) > 0 Then
            .Fields("ko_tvd").Value = cu.storeY("tblSideTrack", "ko_tvd", frmAdd.txtKickOffTVD.Text)
         End If
         'Kickoff Date/Time
         If Not IsNull(frmAdd.dtpKickOffDate.Value) Then
            .Fields("ko_date").Value = frmAdd.dtpKickOffDate.Value
         End If
         
         'TD Driller MD
         If Len(frmAdd.txtDrillerMD.Text) > 0 Then
            .Fields("td_drillermd").Value = cu.storeY("tblSideTrack", "td_drillermd", frmAdd.txtDrillerMD.Text)
         End If
         'TD Driller TVD
         If Len(frmAdd.txtDrillerTVD.Text) > 0 Then
            .Fields("td_drillertvdrt").Value = cu.storeY("tblSideTrack", "td_drillertvdrt", frmAdd.txtDrillerTVD.Text)
         End If
         'TD Date/Time
         If Not IsNull(frmAdd.dtpTotalDepthDate.Value) Then
            .Fields("td_datetime").Value = frmAdd.dtpTotalDepthDate.Value
         End If
         'TD Logger MD
         If Len(frmAdd.txtTDLoggerMD.Text) > 0 Then
            .Fields("td_loggermd").Value = cu.storeY("tblSideTrack", "td_loggermd", frmAdd.txtTDLoggerMD.Text)
         End If
           
         .Update
         .UpdateBatch
         
         DoCheckCopySidetrackParent rsSidetrack, NewSidetrackID

      End With
  
   Else
      GoTo exit_sub
   End If
  
  If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
    frmSelectWell.ReLoad
  Else
    ShowWellPanel
  End If

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetWellData
         .GetFormationData
         .GetCasingData
         .GetPlugData
         .GetTargetData
         .GetDeviationData
         .GetLoggingData
         .GetCoringData
         .GetCuttingsData
         .GetLithoData 'ARS-20131007
         .GetFTIRData   'ARS-20140514
         .GetGasData
         .GetBitRunData
         .GetLWDData
         .GetMudData
         
         .GetLessonData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   
exit_sub:

' refresh status panel
'
   ReleaseObject frmAdd
   ReleaseObject cu
   ReleaseObject rsSidetrack
   RWEB_Close
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub

err_handler:
   Resume exit_sub
End Sub


Private Sub mnuPrintSetup_Click()
    CommonDialog1.ShowPrinter
End Sub


Private Sub mnuReportAdvanceReport_Click()
   On Error GoTo rwebReportingError
   tbrMain.Enabled = False
   Screen.MousePointer = vbHourglass
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " """ & dataSource & """ """ & initialCatalog & """ """ & userId & """ """ & password & """ """ & objCurrentUser.User & """ """ & Current.Well.ID & """ """ & Current.Well.HoleID & """"
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbMaximizedFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   If (strWaitMessage <> "") Then
'               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
   End If
   
   Screen.MousePointer = vbDefault
         
   'YFC202505 Set flag load awal reporting (for handle reporting.config message if created yet)
   loadReportingAwal = True
rwebReportingError:
   tbrMain.Enabled = True
   Screen.MousePointer = vbDefault
   
   If Err.Number <> 0 Then
       MsgBox "Error loading RWeb Reporting: " & Err.Description, vbCritical
       Err.Clear
   End If
End Sub

Private Sub mnuReportBasic_Click()
Dim i As Integer
Dim sRepFile As String

'Exit Sub

    sRepFile = "scr_WIS.rpt"
    If Not FileExist(sDBPath & sRepFile) Then
        MsgBox "Couldn't find " & sRepFile & ".  Contact Petroleum Data Systems International Pty Ltd.", _
            vbOKOnly + vbExclamation, "Missing Distribution File"
        Exit Sub
    End If
    
    i = MsgBox("Do you want to Preview the Well Index Sheet?", vbYesNo + vbQuestion, "Print Preview")
    If i = vbYes Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Well Index Report...")
        PrintWellIndexSheet
    Else
        Exit Sub
    End If
    
    ShowStatus ("")
    Screen.MousePointer = vbDefault
End Sub

'Public Function GetINISetting(ByVal sHeading As String, _
'    ByVal sKey As String, _
'    sINIFileName) As String
'
'    Const cparmLen = 50
'    Dim sReturn As String * cparmLen
'    Dim sDefault As String * cparmLen
'    Dim lLength As Long
'    lLength = GetPrivateProfileString(sHeading, _
'            sKey, _
'            sDefault, _
'            sReturn, _
'            cparmLen, _
'            sINIFileName)
'
'    GetINISetting = Mid(sReturn, 1, lLength)
'End Function

Private Function getPathReporting(ByVal pathReportingConfig As String) As String
   Dim file_id As Integer
   Dim strline As String
   Dim splitText() As String
   Dim result As String
   
   'Open file
   file_id = FreeFile
   Open pathReportingConfig For Input As #file_id
   
   Dim iRow As Integer
   iRow = 0
   
   'Loop through the file
   Do Until EOF(file_id)
   
       'read a line from a file
       Line Input #file_id, strline
   
       If InStr(strline, "WellReportPath") > 0 Then
            splitText = Split(strline, "=")
            result = Replace(splitText(1), "/>", "")
            result = Replace(result, """", "")
            Exit Do
       End If
   
       'move to the next row
       iRow = iRow + 1
   Loop
   
   Close #file_id
   
   getPathReporting = Trim(result)
End Function

Private Sub mnuReportClearAutomationReport_Click()
   Dim fso As New FileSystemObject
   Dim fld As Folder
   Dim fil As File
   Dim reportingConfigPath As String
   Dim resultPath As String
   reportingConfigPath = fGetSpecialFolder(CSIDL_APPDATA) & "\RWeb6\Reporting.config"
   'reportingConfigPath = "C:\SVN RWEB\Reporting.config"
   
   If FileExist(reportingConfigPath) Then
      'Path = "C:\SVN RWEB\Reporting.config"
      resultPath = getPathReporting(reportingConfigPath)
      
      'Path = App.Path & "\Reports\WellReports"
      Dim Response As Integer
      Response = MsgBox("Do you want to delete all automation reports under WellReport folder?", vbExclamation + vbYesNo, "Confirmation Delete")
      If (Response = vbYes) Then
         If FileExist(resultPath) Then
            Set fld = fso.GetFolder(resultPath)
            If Not fld Is Nothing Then
               For Each fil In fld.Files
                  If (InStr(fil.Name, "Automation_Report") > 0) Then
                     Kill resultPath & "\" & fil.Name
                     'Kill "C:\Documents and Settings\Administrator\Desktop\WellReports" & "\" & fil.Name
                  End If
               Next
               Shell "explorer " & resultPath, vbNormalFocus
               'Shell "explorer " & "C:\Documents and Settings\Administrator\Desktop\WellReports", vbNormalFocus
            End If
         Else
             MsgBox "Please Reset WellReports Folder on Reporting Template Location", vbInformation + vbOKOnly, "File Path Not Found"
         End If
      End If
   Else
      MsgBox "Please Open Reporting Module First to Set Reporting Template Location", vbInformation + vbOKOnly, "File Path Not Found"
   End If
   
   
   
   Set fil = Nothing
   Set fld = Nothing
   Set fso = Nothing
End Sub

Private Sub mnuReportCoreChip_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading core chip data for " & Trim(Current.Well.Name) & "...")

    'If DOLOAD Then
        Load frmCoreHeader
    'End If
    ' True = allow editing
    'frmCoreHeader.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmCoreHeader.Show vbModal, Me
     
    If DOUNLOAD Then
       Unload frmCoreHeader
    End If

End Sub


Private Sub mnuReportCuttings_Click()
Dim sRepFile As String

'    sRepFile = "cuttings.rpt"
'    If Not FileExist(sDBPath & sRepFile) Then
'        MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'        Exit Sub
'    End If
    
    If DOLOAD Then
        Load frmCuttRep
    End If
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading cuttings selection form...")
    Load frmCuttRep
    frmCuttRep.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    If frmCuttRep.Retval <> Cancel Then
        frmCuttRep.Show vbModal, Me
    End If
    ShowStatus ("")
    Screen.MousePointer = vbDefault
   
End Sub


Private Sub mnuReportDaily_Click()
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading daily reports for " & Trim(Current.Well.Name) & "...")
    Load frmMorningDate
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmMorningDate.Show vbModal, Me
 '  scmdMorningReport.SetFocus
    
    Me.ZOrder
    DoEvents
    Me.SetFocus
    DoEvents
    ShowStatus ("")
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".mnuReportDaily_Click"
    Resume Next 'exit_sub
  
End Sub


Private Sub mnuHelpAbout_Click()
    
    If DOLOAD Then
        Load frmSplash
    End If
    frmSplash.btnSplashOK.Visible = True

   ShowSplashScreen vbModal, Me
    
    'frmSplash.Show vbModal, Me
    frmSplash.btnSplashOK.Visible = False
    ReleaseObject frmSplash
End Sub


Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim sTxt As String

    Select Case UnloadMode
        Case vbFormControlMenu  '0
            'The user chose the Close command from the Control menu on the form.
            sTxt = "vbFormControlMenu" & vbCrLf & vbCrLf & "The user chose the Close command from the Control menu on the form."
        
        Case vbFormCode '1
            'The Unload statement is invoked from code.
            sTxt = "vbFormCode" & vbCrLf & vbCrLf & "The Unload statement is invoked from code."
        
        Case vbAppWindows '2
            'The current Microsoft Windows operating environment session is ending.
            sTxt = "vbAppWindows" & vbCrLf & vbCrLf & "The current Microsoft Windows operating environment session is ending."
        
        Case vbAppTaskManager '3
            'The Microsoft Windows Task Manager is closing the application.
            sTxt = "vbAppTaskManager" & vbCrLf & vbCrLf & "The Microsoft Windows Task Manager is closing the application."
        
        Case vbFormMDIForm '4
            'An MDI child form is closing because the MDI form is closing.
            sTxt = "vbFormMDIForm" & vbCrLf & vbCrLf & "An MDI child form is closing because the MDI form is closing."
        
        Case vbFormOwner '5
            'A form is closing because its owner is closing.
            sTxt = "vbFormOwner" & vbCrLf & vbCrLf & "A form is closing because its owner is closing."
        
        Case Else
            sTxt = "Unknown" & vbCrLf & vbCrLf & ""
    End Select
    
    'MsgBox " UnloadMode: " & UnloadMode & " - " & sTxt
   
   TimerPollCrypKey.Enabled = False

   'Save Window location settings
   OpenSettingsRS sLocalPath
  
   If Me.WindowState = vbNormal Then
      lWinState = vbNormal
      lWinLeft = Me.Left
      lWinWidth = Me.Width
      lWinTop = Me.Top
      lWinHeight = Me.Height
      UpdateSettingInRS App.Title, "MainWin", "Left", CStr(lWinLeft)
      UpdateSettingInRS App.Title, "MainWin", "Width", CStr(lWinWidth)
      UpdateSettingInRS App.Title, "MainWin", "Top", CStr(lWinTop)
      UpdateSettingInRS App.Title, "MainWin", "Height", CStr(lWinHeight)
   Else
      lWinState = vbMaximized
   End If
   UpdateSettingInRS App.Title, "MainWin", "State", CStr(lWinState)
   UpdateSettingInRS "RWeb", "MainWin", "Buttons", ToolbarButtonsDialog.AllButtons
   
   SaveSettingsRS
   CloseSettingsRS

   'YFC202505 Set flag load awal reporting (for handle reporting.config message if created yet)
   If loadReportingAwal = True Then
      ClearAutomationReport
   End If

    

    Goodbye "MDI Unload"
End Sub


Private Sub ClearAutomationReport()
   Dim fso As New FileSystemObject
   Dim fld As Folder
   Dim fil As File
   Dim reportingConfigPath As String
   Dim resultPath As String
   
   On Error GoTo err_handler
   
   reportingConfigPath = fGetSpecialFolder(CSIDL_APPDATA) & "\RWeb6\Reporting.config"
   'reportingConfigPath = "C:\SVN RWEB\Reporting.config"
   
   If FileExist(reportingConfigPath) Then
      'Path = "C:\SVN RWEB\Reporting.config"
      resultPath = getPathReporting(reportingConfigPath)
      
      If FileExist(resultPath) Then
         Set fld = fso.GetFolder(resultPath)
         If Not fld Is Nothing Then
            For Each fil In fld.Files
               If (InStr(fil.Name, "Automation_Report") > 0) Then
                  Kill resultPath & "\" & fil.Name
                  'Kill "C:\Documents and Settings\Administrator\Desktop\WellReports" & "\" & fil.Name
               End If
            Next
            Shell "explorer " & resultPath, vbNormalFocus
            'Shell "explorer " & "C:\Documents and Settings\Administrator\Desktop\WellReports", vbNormalFocus
         End If
      Else
          MsgBox "Please Reset WellReports Folder on Reporting Template Location", vbInformation + vbOKOnly, "File Path Not Found"
      End If
   Else
      MsgBox "Please Open Reporting Module First to Set Reporting Template Location", vbInformation + vbOKOnly, "File Path Not Found"
   End If
   
   Set fil = Nothing
   Set fld = Nothing
   Set fso = Nothing
   
   Exit Sub
   
err_handler:
   MsgBox "Please set authorization"
   
   Set fil = Nothing
   Set fld = Nothing
   Set fso = Nothing
End Sub


Private Sub mnuReportDailyOps_Click()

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
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DefaultReport=Default_Well_Diary_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=DailyOperationSummary"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   
   

'Dim sRepFile As String
'
'    sRepFile = "OpsSummary.rpt"
'    If Not FileExist(sDBPath & sRepFile) Then
'        MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'        Exit Sub
'    End If
'
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading formation tops output device...")
'    If DOLOAD Then
'        Load frmDailyOps
'    End If
'    ShowStatus ("")
'    Screen.MousePointer = vbDefault
'
'    frmDailyOps.Show vbModal, Me

exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuReportDailyOps_Click"
   Resume exit_sub
Resume

End Sub

Private Sub mnuReportFormation_Click()
Dim sRepFile As String
On Error GoTo AA:

'Diremark Karena Menggunakan Aplikasi Reporting==========
'YFC 20220629
'    sRepFile = "tops.rpt"
''    If Not FileExist(sDBPath & sRepFile) Then
''        MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application Error: " + Err.Description + "", _
''            vbOKOnly + vbExclamation, "Missing Distribution File"
''        Exit Sub
''    End If
'   'MsgBox ("Error 1 : " + CStr(sRepFile))
'    If Not FileExistPath(sDBPath & sRepFile) Then
'        MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application Error: " + Err.Description + "", _
'            vbOKOnly + vbExclamation, "Missing Distribution File"
'
'            MsgBox ("Error 2: " + Err.Description)
'        Exit Sub
'    End If
'Diremark Karena Menggunakan Aplikasi Reporting==========

    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading formation tops output device...")
    If DOLOAD Then
        Load frmFormationTops
    End If
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    frmFormationTops.Show vbModal, Me
    
    Exit Sub
AA:
    MsgBox ("Error 3: " + Err.Number + ", " + Err.Description)
End Sub


Private Sub mnuReportLWD_Click()
    On Error Resume Next
    mnuEditLWD_Click
End Sub


Private Sub mnuReportPlatform_Click()
    On Error Resume Next
    mnuEditPlatform_Click
End Sub

Private Sub InitializeImagePlots()
   Set objBag = New PropertyBag
   
   'Well Sketch
   'frmWellSketch.CopySketchToClipboard
   'objBag.WriteProperty "WellSketchImage", Clipboard.GetData
   frmWellSketch.AddWellSketchToPropertyBag
   
   'Time Vs Depth
   'frmTimeDepthChart.CopyChartToClipboard
   'objBag.WriteProperty "TimeDepthImage", Clipboard.GetData
   frmTimeDepthChart.AddTimeDepthChartToPropertyBag
   
   'Horners
   Load frmLoggingSuite
   frmLoggingSuite.AddHornerChartsToPropertyBag
   Unload frmLoggingSuite
   
End Sub

Private Sub mnuReportRemoveAutomationReport_Click()

End Sub

Private Sub mnuReportReporting_Click()
   Dim orep As PDSIReport.StdFunctions 'Object 'PDSIReport.StdFunctions
   InitializeImagePlots
   Set orep = New PDSIReport.StdFunctions 'CreateObject("PDSIReport.StdFunctions") 'New PDSIReport.StdFunctions
   With orep
      .connectionString = cnRweb.connectionString
      .WellID = Current.Well.ID
      .HoleID = Current.Well.HoleID
      .userId = modMain.gUserID
      .allowREXAccess = allowREXAccess
      .IsReadOnly = Not objCurrentUser.HasAccess(FWRTemplateSave)
      .UserSet = Cur_UserSet
      .RWEB_Path = sLocalPath 'App.Path
      If Right$(sLocalPath, 1) = "\" Then
         .RWEB_Path = Mid$(sLocalPath, 1, Len(sLocalPath) - 1) 'App.Path
      End If
      .UnitStr = Cur_DisplayUnit
      .sDBPath = sDBPath
      .TheImages = objBag.Contents
      .Report 'Me
   End With
End Sub

Private Sub mnuReportRSWC_Click()
    mnuEditDescRSWC_Click
End Sub

Private Sub mnuReports_LessonsLearned_Click()
    mnuEdit_LessonsLearned_Click
End Sub

Private Sub mnuReports_LinkedDocuments_Click()
    mnuEdit_LinkedDocs_Click
End Sub


Private Sub mnuReportSidewall_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Sidewall Core Data for " & Trim(Current.Well.Name) & "...")
    Load frmSWCMain
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmSWCMain.Show vbModal, Me
End Sub


Private Sub mnuReportUnitsAvailable_Click()
Dim sRepFile As String
Dim i As Integer

   On Error GoTo err_handler

   sRepFile = "scr_ListOfUnits.rpt"

   If Not FileExist(sDBPath & sRepFile) Then
      MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
          vbOKOnly + vbExclamation, "Missing Distribution File"
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading List Of Available Units Report...")
   frmCRViewer.ReportName = sRepFile
   'frmCRViewer.RecordSelectionFormula = sSQL
   frmCRViewer.Caption = "Crystal Reports - List Of Available Units Report"
   Load frmCRViewer
   frmCRViewer.Show vbModal
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   Unload frmCRViewer
   'frmDailyOps.Enabled = True
   'frmDailyOps.SetFocus

exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuReportUnitsSelected"
   Resume exit_sub
End Sub


Private Sub mnuReportUnitsSelected_Click()
Dim sRepFile As String
Dim sSql As String
Dim sParentFilter As String
Dim i As Integer

   On Error GoTo err_handler
   
   sRepFile = "scr_UnitsOfMeasure.rpt"
   
   If Not FileExist(sDBPath & sRepFile) Then
      MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
         vbOKOnly + vbExclamation, "Missing Distribution File"
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Units of Measure Report...")
   frmCRViewer.ReportName = sRepFile
   'frmCRViewer.RecordSelectionFormula = sSQL
   frmCRViewer.Caption = "Crystal Reports - Units of Measure Report"
   Load frmCRViewer
   frmCRViewer.Show vbModal
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   Unload frmCRViewer
   'frmDailyOps.Enabled = True
   'frmDailyOps.SetFocus

exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuReportUnitsSelected"
   Resume exit_sub
End Sub


Private Sub mnuReportWellSketch_Click()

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
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DefaultReport=Default_Well_Sketch.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=WellSketch"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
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

'Dim i As Integer
'Dim sMsg As String
'Dim sSql As String
'Dim lCurrentLoggingRun As Long
'Dim fLastCasing As Double
'
'
'   ShowStatus ("Loading Well Sketch Report...")
'   Screen.MousePointer = vbHourglass
'   sSql = ""
''   sSQL = "({Wireline_Header_Table.HoleId}=" & SqlChar(HoleId) & ") " _
''          & " AND ({Wireline_Run_Table.WHAuto}= " & SqlChar(frmWLPressureHeader.lCurrentLoggingSuite) & ") " _
''          & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlChar(frmWLPressureHeader.lCurrentLoggingRun) & ") "
'   sSql = "({tblSidetrack.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") "
'   frmCRViewer.ReportName = "WellSketch.rpt"
'   frmCRViewer.RecordSelectionFormula = sSql
'   Load frmCRViewer
'   frmCRViewer.Caption = "Crystal Reports - Well Sketch Report"
'   If frmCRViewer.Retval = ok Then
'       frmCRViewer.Show vbModal
'   End If
'
'   ShowStatus ("Ready")
'   Screen.MousePointer = vbDefault
'
'   Unload frmCRViewer
'
'   ReleaseObject frmCRViewer
'
'   Screen.MousePointer = vbDefault
End Sub


Private Sub mnuReportWirelineLQC_Click()
Dim i As Integer
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline LQC data " & Trim(Current.Well.Name) & "...")
    Load frmLoggingSuite
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmLoggingSuite.Show vbModal, Me
    
End Sub


Private Sub mnuReportWirelineMetrics_Click()
    Dim frm As frmSelectLoggingMetrics
    
    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Logging Metrics Form...")
    Set frm = New frmSelectLoggingMetrics
'    frm.Hole = HoleId
'    frm.Well = WellID
    frm.Show vbModal, Me
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    
exit_sub:
    ReleaseObject frm
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".mnuReportWirelineMetrics_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub

Private Sub mnuReportWirelinePressureTesting_Click()
  
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Wireline Logging run data for " & Trim(Current.Well.Name) & "...")
   Load frmWLPressureHeader
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   'frmWLPressureHeader.Show vbModal, Me
   Me.Enabled = False
   frmWLPressureHeader.Show vbModeless, Me
   
End Sub


Private Sub mnuSetConnection_Click()

On Error GoTo err_handler
    
    'ARS-20130414   trying new form
    'frmSetupOptions.Show vbModal ', Me
    frmSetupOptionsNew.Show vbModal
  
    ShowDBServer
    modMain.RefreshToolbarAndMenuPermissions
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".mnuSetConnection_Click", 1
    Resume exit_sub
End Sub




Private Sub mnuSetUseLastConnection_Click()
Dim sLastConnectionString As String
Dim cn As ADODB.Connection
Dim strConn As String
Dim sMsg As String
'Dim f_Settings As frmSetupOptions
Dim rs As ADODB.Recordset
Dim LoginUser As Object ' PDSISecurity.Login
Dim sSql As String
Dim TempSetting As Variant
Dim bContinue As Boolean
Dim bKeepChecking As Boolean

   OpenSettingsRS sLocalPath

   'Retrieve last
   sLastConnectionString = GetSettingFromRS(App.Title, "Settings", "Last Connection String", cnRweb.connectionString)
   Set cn = New ADODB.Connection
   cn.connectionString = sLastConnectionString

   'Save current as temp
   sLastConnectionString = cnRweb.connectionString

   On Error Resume Next

   cn.open
   If Err.Number <> 0 Then
       MsgBox "Unable to connect." & vbCrLf & Err.Description
       Set cnRweb = Nothing
       GoTo FinishUp
   End If

   Set cnRweb = cn
   strConn = cnRweb.connectionString
   
'                'txtConnection = cnRweb.ConnectionString
'               txtConnection.Text = "Server: " & cnRweb.Properties("Data Source") & vbCrLf
'               txtConnection.Text = txtConnection.Text & "Database: " & cnRweb.Properties("Initial Catalog")
'
'                picConnection.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
   UpdateSettingInRS App.Title, "Settings", "Connection String", cnRweb.connectionString
   UpdateSettingInRS App.Title, "Settings", "Last Connection String", sLastConnectionString
   Current.Well.ID = ""
   Current.Well.HoleID = ""
   UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
   UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
   SaveSettingsRS

   RWEB_Close
   Set cn = Nothing

   ReDim ParentHoles(1 To 5, 0)

   Set cnRweb = New ADODB.Connection
   cnRweb.CursorLocation = adUseClient
   cnRweb.ConnectionTimeout = 60
   
   cnRweb.connectionString = strConn
   On Error Resume Next
   RWEB_Open
   If Err.Number <> 0 Then
      sMsg = "There is a problem connecting to the R-WEB database." & vbCr & vbCr
      sMsg = sMsg & "This application will now close.  Please restart and log in."
      MsgBox sMsg, vbInformation + vbOKOnly, "Can't connect to DB"
      EndCrypKey
      End
   Else
      RWEB_Close
   End If
   
   'Increase the Timeout
   cnRweb.ConnectionTimeout = 60       'Default is 15
   'Increase the Timeout
   cnRweb.CommandTimeout = 120      'Default is 30
   
   bContinue = CheckDBVersion
   'bKeepChecking = True
      
   If bContinue = False Then
      sMsg = "The R-WEB database version you have connected to is not compatible with this version of the R-WEB software." & vbCr & vbCr _
        & vbTab & "Database Version: " & vbTab & Format(DBVer_Major) & "." & Format(DBVer_Minor) & "." & Format(DBVer_Build) & vbCr _
        & vbTab & "R-WEB Version: " & vbTab & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision) & vbCr & vbCr _
        & "This application will now close.  Please restart and log in."
      MsgBox sMsg, vbInformation + vbOKOnly, "Can't connect to DB"
      EndCrypKey
      End
   End If
   
   'Check Schema
   Call CheckSchema
   
User_Log_In:
   'Log in!
   '========
   Screen.MousePointer = vbDefault
   On Error Resume Next
   'Set LoginUser = New PDSISecurity.Login
   If Err.Number <> 0 Then
      MsgBox "Unable to Login." & vbCr & vbCr & "Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Login Error"
      EndCrypKey
      End
   End If
   
   On Error GoTo err_handler
   OpenSettingsRS sLocalPath
   gUserName = GetSettingFromRS(App.Title, "Settings", "UserName", "")
    
    If bAuthorizedDemo Then
      gUserName = "General"
      Sec_Level = General_User
      gUserID = CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='General'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").Value
      End If
        
    ElseIf bLoginOps Then
      gUserName = "Operations"
      Sec_Level = Ops_User
      gUserID = CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='Operations'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").Value
      End If
    Else
   
        LoginUser.connectionString = cnRweb.connectionString
        LoginUser.User = gUserName
        LoginUser.Login

        If LoginUser.LoginSucceeded Then
            Sec_Level = LoginUser.UserLevel
            gUserName = LoginUser.User
            gUserID = LoginUser.userId
            
        Else
            MsgBox LoginUser.errorMsg
            EndCrypKey
'            Unload frmSplash
            End
        End If
    End If
    
    
    
    mdiGeois.StatusBar1.Panels("pnlLogin").Text = gUserName

    bWriteOK = Sec_Level <> General_User And Sec_Level <> Admin_User
    mdiGeois.mnuAddUser.Enabled = (Sec_Level = Admin_User) 'Or (Sec_Level = Ops_User)
    mdiGeois.mnuWellSecurity.Enabled = (Sec_Level = Admin_User) 'Or (Sec_Level = Ops_User)
    mdiGeois.mnuDailyReportPeriod.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuUnitsOfMeasure.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuLookup.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuAdminLogo.Enabled = (Sec_Level = Ops_User) 'Or (Sec_Level = WellSite_User)
    mdiGeois.mnuNewProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    mdiGeois.mnuEditProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    mdiGeois.mnuNewPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditSurvey.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)

   'AS-20140428
   modMain.CheckInterpretiveLithology

'If Not bUsingSurvey Then
'   mdiGeois.mnuNewPlatform.Enabled = False
'   mdiGeois.mnuEditSurvey.Enabled = False
'   mdiGeois.mnuNewPlatform.Visible = False
'   mdiGeois.mnuEditPlatform.Visible = False
'End If

    ReleaseObject LoginUser
    
    If Not bAuthorizedDemo Then
        UpdateSettingInRS App.Title, "Settings", "UserName", gUserName
    End If
    
    ' ## This message box is no longer required with the introduction of module level
    ' ## security at the user level. Commenting out. (Rob 15 June 2006)
    'If Not bWriteOK Then MsgBox "You have restricted access to this application.", vbInformation
  
    'App.StartLogging App.Path & "\Error.log", vbLogToFile Or vbLogOverwrite
    
    If Not (objTextStream Is Nothing) Then
        objTextStream.WriteLine Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " R-WEB version " & App.Major & "." & App.Minor & "." & App.Revision & " connected"
    End If
    
    'Retrieve last well and sidetrack accessed
    Current.Well.ID = GetSettingFromRS(App.Title, "Settings", "Current Well", "")
    Current.Well.HoleID = GetSettingFromRS(App.Title, "Settings", "Current Hole", "")
    
  ' Get current output units display setting
    Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
    If Cur_DisplayUnit = "" Then
        Cur_DisplayUnit = "MetricUnits_Id"
        UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
    End If
    
    UpdateUnitsMenu

  ' Retrieve current reference datasource
    Cur_DataSource = GetSettingFromRS(App.Title, "Settings", "DataSource", "")
    sSql = "Select DataSourceID from tblDataSource"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    If rs.RecordCount = 0 Then
        Err.Raise vbObjectError, , "tblDatasource is empty"
    End If
    If Cur_DataSource <> "" Then
        On Error Resume Next
        rs.Filter = "[DataSourceID]=" & SqlChar(Cur_DataSource)
        If Err.Number = 0 Then
            If rs.RecordCount = 0 Then
                rs.Filter = ""
                Cur_DataSource = rs!DataSourceID
                UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
            End If
         Else
            Cur_DataSource = rs!DataSourceID
            UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
         End If
        On Error GoTo err_handler
        
    Else
        Cur_DataSource = rs!DataSourceID
        UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
    End If
    rs.Close
    Set rs = Nothing
    
   
'  Retrieve current formation tops dataset
    TempSetting = GetSettingFromRS(App.Title, "Settings", "UserSet", "")
    sSql = "SELECT UserSetID FROM LU_UserSet " _
        & " Where DataSourceID = " & SqlGUID(Cur_DataSource)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    If rs.RecordCount = 0 Then
        Err.Raise vbObjectError, , "Table LU_UserSet is empty"
    End If
   
    If TempSetting <> "" Then
        rs.Filter = "[UserSetID]=" & TempSetting
        If rs.RecordCount = 0 Then
            rs.Filter = ""
            Cur_UserSet = rs!UserSetID
            UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
        Else
            Cur_UserSet = TempSetting
        End If
    Else
        Cur_UserSet = rs!UserSetID
        UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
    End If
   
   
   rs.Close
   Set rs = Nothing
   
   SaveSettingsRS
   CloseSettingsRS
   
  
   bPEOpen = True
   bWellOpen = False
   bDeleteWell = False

   CheckReplicationSubscriber
    
   mdiGeois.WellSelected (False)

    ShowDBServer

    ShowStatus ("")
     
     
'   Screen.MousePointer = vbHourglass
'   mdiGeois.mnuFileOpen_Click
'   DoEvents
      If IsFormLoaded("frmWellSketch") Then
         Unload frmWellSketch
      End If
      
      If mdiGeois.tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
         frmSelectWell.ReLoad
      Else
         ShowWellPanel
      End If

'   Screen.MousePointer = vbHourglass
'   mdiGeois.mnuFileViewWellSketch_Click
'   DoEvents
      
   mdiGeois.Enabled = True
   mdiGeois.ZOrder
    
   If bUseCrypKey Then
      mdiGeois.TimerPollCrypKey.Enabled = True
   Else
      mdiGeois.TimerPollCrypKey.Enabled = False
   End If
   RWEB_Close
    
    
    
FinishUp:
   ReleaseObject rs
   ReleaseObject cn
   ReleaseObject LoginUser
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume Next
End Sub

Private Sub mnuToolsToolBar_Click()
    If mnuToolsToolBar.CHECKED = True Then
        mnuToolsToolBar.CHECKED = False
        'picToolBar.Visible = False
        'CoolBar1.Visible = False
        tbrMain.Visible = False
    Else
        mnuToolsToolBar.CHECKED = True
        'picToolBar.Visible = True
        'CoolBar1.Visible = True
        tbrMain.Visible = True
    End If
End Sub


Private Sub mnuUnitsOfMeasure_Click()
   Dim UOM As PDSIUOM.ChangeUnits
   
   If Sec_Level <> Ops_User Then
     MsgBox "Sorry, you do not have access to this module"
     Exit Sub
   Else
     Set UOM = New PDSIUOM.ChangeUnits
     UOM.connectionString = cnRweb.connectionString
     
'MsgBox "App.LogMode=" & App.LogMode
    If App.LogMode <> 0 Then
        UOM.UserLevel = Sec_Level
    Else
        UOM.UserLevel = Programmer
    End If
     
    If bConfigUnits Then
        UOM.UserLevel = Programmer
    End If
    
     UOM.ChangeUnits
     If UOM.ErrorNumber <> 0 Then
       LogError UOM.ErrorNumber, UOM.errorMsg, Me.Name & ".mnuUnitsOfMeasure_Click"
     Else
       Cur_DisplayUnit = UOM.DisplayUnit
       UpdateUnitsMenu
     End If
   End If
   
   ReleaseObject UOM
End Sub


Private Sub mnuViewConflict_Click()
Dim frmConflicts As frmConflictView
'Dim pid As Long
  
'    pid = Shell("Notepad.exe " & sConflictPath, vbNormalFocus)
'    If pid <> 0 Then
'        WaitForTermination pid
'    End If
      
    Set frmConflicts = New frmConflictView
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Conflict Viewer ...")
    Load frmConflicts
    
    frmConflicts.Initialise
    
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    frmConflicts.Show vbModal, Me
    
    ReleaseObject frmConflicts
    
    Screen.MousePointer = vbDefault
    ShowStatus ("")
End Sub


Private Sub mnuViewError_Click()
Dim pid As Long
  
    'pid = Shell("Notepad.exe " & App.Path & "\error.log", vbNormalFocus)
    pid = Shell("Notepad.exe " & sLocalPath & "error.log", vbNormalFocus)
    If pid <> 0 Then
        WaitForTermination pid
    End If

End Sub


Private Sub mnuViewSyncHistory_Click()
Dim frmHist As frmSyncHistory
      
    Set frmHist = New frmSyncHistory
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Synchronization History ...")
    Load frmHist
    
    'frmConflicts.Initialise
    
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    frmHist.Show vbModal, Me
    
    ReleaseObject frmHist
    
    Screen.MousePointer = vbDefault
    ShowStatus ("")
End Sub


Private Sub mnuViewWellStatus_Click()
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Well Status Form for " & Trim(Current.Well.Name) & "...")
'    Load frmWellStatus
'
'    ShowStatus ("")
'    Screen.MousePointer = vbDefault
'    frmWellStatus.Show vbModal, Me
'    ShowStatus ("")

End Sub

Private Sub mnuWellDiary_Click()
Dim dDate As Date
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Well Diary for " & Trim(Current.Well.Name) & "...")
    Load frmWellDiary
    
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmWellDiary.Show vbModal, Me
    ShowStatus ("")
End Sub




Private Sub scmdCore_Click()
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Core Chip data for " & Trim(Current.Well.Name) & "...")
    Load frmCoreHeader
    'frmCoreHeader.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmCoreHeader.Show vbModal, Me
End Sub


Private Sub scmdCuttingsDescriptions_Click()
    mnuEditDescCuttings_Click
End Sub


Private Sub scmdDetailedCuttings_Click()
    
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Loading Detailed Cuttings Form...")
'    Load frmDetailedCuttings
'    'frmDetailedCuttings.InitialiseAdd
'    Screen.MousePointer = vbNormal
'    ShowStatus ("Ready")
'    frmDetailedCuttings.Show vbModal, Me

End Sub


Private Sub scmdEditWell_Click()
    mnuEditWell_Click
End Sub


Private Sub scmdMorningReport_Click()
    mnuReportDaily_Click
End Sub


Private Sub scmdOpenWell_Click()
    mnuFileOpen_Click
End Sub


Private Sub scmdPressures_Click()
On Error Resume Next
    mnuReportWirelinePressureTesting_Click
End Sub


Private Sub scmdPSWC_Click()
    mnuEditDescRSWC_Click
End Sub


Private Sub scmdSidewallCores_Click()
    mnuEditDescSidewall_Click
End Sub


Private Sub scmdWirelineLogging_Click()
    mnuReportWirelineLQC_Click
End Sub


Private Sub PrintWellIndexSheet()
Dim i  As Integer
Dim sMsg As String
Dim sCrysFile As String
Dim bError As Boolean
Dim sSql As String
    
    ShowStatus ("Loading WellIndex Sheet Report...")
    Screen.MousePointer = vbHourglass
    sSql = ""
    sSql = "{Well_Table.Seq}= " & SqlReportChar(Current.Well.ID)
    frmCRViewer.ReportName = "scr_WIS.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    frmCRViewer.Caption = "Crystal Reports - WellIndex Sheet Report"
    Load frmCRViewer
    If frmCRViewer.Retval = ok Then
        frmCRViewer.Show vbModal
    End If
    
    Unload frmCRViewer
   
   ReleaseObject frmCRViewer
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault

End Sub



'=========================================================================
'mnuWellSecurity_Click
'Desc: When the Admin is logged in, they can go to the Admin menu and select
'Well Security which will fire this subroutine/event. The actual form and
'functionality for well security is contained within the PDSISecurity.dll
'Programming by: Mike McPheat
'Documentation date: 14/02/2006
'Documentation by: Rob Francis
'=========================================================================
Private Sub mnuWellSecurity_Click()
'Dim WS As clsWellSecurity
    
    On Error GoTo err_handler
    
    'Screen.MousePointer = vbHourglass
    ShowStatus ""
    Dim objFacade As clsSecurityFacade
    Set objFacade = New clsSecurityFacade
    objFacade.Init cnRweb.connectionString
    objFacade.ReportFolder = sDBPath
    objFacade.ShowWellSecurityDialog
    'Screen.MousePointer = vbDefault
    

    Set objFacade = Nothing
    
    objCurrentUser.GetPermissionsForAllWells
    frmSelectWell.ReLoad
    


'    'Set user feedback. Note: the ShowStatus is not displaying anything right now
'    'and should either be removed here and at the exit sub section or a meaningful
'    'status given. Not changed so as not to introduce any errors at this stage. (Rob)
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("") 'Loading Well Security...")
'
'    'set the actual WellSecurity object to an instance
'    Set WS = New clsWellSecurity
'
'     'initialize the WellSecurity object
'    WS.ConnectionString = cnRweb.ConnectionString
'    WS.UserLevel = Sec_Level
'
'    'Display the Well Security form with users and treeview
'    WS.WellSecurity
'
'    'Check for any errors and log them
'    If WS.ErrorNumber <> 0 Then
'       modMain.LogError WS.ErrorNumber, WS.errorMsg, Me.Name & ".btnWellSecurity"
'    End If
'
'    'If the user has modified well security then we need to update the list of wells
'    'in the main R-WEB well sketch window.
'    If WS.RefreshWellSecurity = True Then
'       frmSelectWell.ReLoad
'    End If
  
exit_sub:
    
    'ReleaseObject WS
    ShowStatus ""
    'Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    modMain.LogError Err.Number, Err.Description, Me.Name & ".mnuWellSecurity"
    Resume exit_sub
End Sub



Private Sub ResizeTimer_Timer()
    ResizeTimer.Enabled = False
    ResizeChildren
End Sub

Private Sub getParameterFromSettings(ByRef pConnectionString As String, _
   ByRef pUserSet As Integer, ByRef pUnitSystem As String, _
   ByRef pHoleId As String, ByRef pDataSource As String, _
   Optional ByRef pRWebFolder As String = "", _
   Optional ByRef pLicenseFolder As String = "")

   modSettingsFile.OpenSettingsRS
            
   'Get connection string
   pConnectionString = modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Connection String", "")
   
   'Get User set id
   pUserSet = CInt(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UserSet", 1))
   
   'Get unit system
   pUnitSystem = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UnitsOfMeasure"))
   
   'Get selected hole
   pHoleId = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Current Hole"))
   
   'Get Datasource
   pDataSource = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Datasource"))
   
   
   'lines below for module that using modular rweb license
   'eq: FTiR
   
   'Get RWeb folder
   pRWebFolder = App.Path
   
   'Get current license folder
   pLicenseFolder = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "LicenseServer"))
   
   
   modSettingsFile.CloseSettingsRS
            
End Sub

Public Function GetUserByName(ByVal UserName As String) As String
    Dim objEncryption As New clsEncryption
    Dim sSql As String
    Dim rsUserSet As ADODB.Recordset
    Dim result As String
    
    sSql = "Select sec_Password From tblSecurity_User Where sec_UserName = '" & UserName & "' "
    Set rsUserSet = New ADODB.Recordset
    rsUserSet.CursorLocation = adUseClient
    RWEB_Open
    rsUserSet.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsUserSet.ActiveConnection = Nothing
    RWEB_Close
    
    result = objEncryption.EncryptDecryptSameSize(Trim$(rsUserSet("sec_Password") & ""))
    
    
'    'Define command
'    Dim cmd As ADODB.Command
'    Dim result As String
'    Set cmd = New ADODB.Command
'    cmd.ActiveConnection = cnRweb
'    cmd.CommandText = "Select * From tblSecurity_User Where sec_UserName = ?"
'    cmd.Parameters.Append cmd.CreateParameter("sec_UserName", adVarWChar, adParamInput, 20, UserName)
'
'    'Execute command
'    Dim adr As ADODB.Recordset
'    Set adr = New ADODB.Recordset
'    adr.CursorLocation = adUseClient
'    adr.LockType = adLockBatchOptimistic
'    Set adr = cmd.Execute()
'
'    If Not (adr.EOF And adr.BOF) Then
'      result = objEncryption.EncryptDecryptSameSize(Trim$(adr("sec_Password") & ""))
'    End If
    
    'Return value
    GetUserByName = result
    
    'Clean up
    rsUserSet.Close
    Set rsUserSet = Nothing
    
End Function

Private Sub tbrMain_ButtonClick(ByVal Button As MSComctlLib.Button)
    
Dim strConnectionString As String
Dim intUserSet As Integer
Dim strUnitSystem As String
Dim strHoleId As String
Dim strDatasource As String
Dim strLicenseFolder As String
Dim strRWebFolder As String
Dim strWaitMessage As String

Static bInHere As Boolean
Dim startTime As Date

Dim sErrMsg As String
Dim sErrTrackingMsg As String
Dim res As Long

   If bInHere Then
      Exit Sub
   End If
    
   bInHere = True
   
    Select Case Button.Key
        Case "btnOpenWell"
            If Button.Value = tbrPressed Then
               mnuFileOpen_Click
               Button.Image = "imgClosedFldr"
            ElseIf Button.Value = tbrUnpressed Then
               Unload frmSelectWell
               Button.Image = "imgOpenFldr"
            End If
        Case "btnEditWell"
            mnuEditWell_Click
        
        Case "btnBitData"
            mnuEditBitData_Click
            
        Case "btnCuttings"
            mnuEditDescCuttings_Click
        
        Case "btnR_SWC"
            mnuEditDescRSWC_Click
        
        Case "btnP_SWC"
            mnuEditDescSidewall_Click
        
        Case "btnCoring"
            Screen.MousePointer = vbHourglass
            ShowStatus ("Loading Core Chip data for " & Trim(Current.Well.Name) & "...")
            Load frmCoreHeader
            'frmCoreHeader.Initialise
            ShowStatus ("")
            Screen.MousePointer = vbDefault
            frmCoreHeader.Show vbModal, Me
        
        Case "btnMorningReport"
            mnuReportDaily_Click

        Case "btnLogging"
            mnuReportWirelineLQC_Click

        Case "btnPressures"
'            On Error Resume Next
'            mnuReportWirelinePressureTesting_Click
            
            On Error GoTo PressureError
            Screen.MousePointer = vbHourglass

            Dim dataSourcePE As String
            Dim initialCatalogPE As String
            Dim userIdPE As String
            Dim passwordPE As String

            sErrTrackingMsg = "Check if PE module loaded"
            If IsProcessRunning("RWebStart.exe") Then
               MsgBox "PE module is already loaded.", vbOKOnly + vbExclamation
               GoTo exit_sub
            End If

            Dim rwebPEPath As String
            Dim passwordApps As String

            passwordApps = GetUserByName(objCurrentUser.User)

            dataSourcePE = SplitConnectionString(cnRweb.connectionString, "Data Source")
            initialCatalogPE = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
            userIdPE = SplitConnectionString(cnRweb.connectionString, "User ID")
            passwordPE = SplitConnectionString(cnRweb.connectionString, "Password")
            rwebPEPath = GetPEPath & " """"""" & dataSourcePE & """"""" """"""" & initialCatalogPE & """"""" """"""" & userIdPE & """"""" """"""" & passwordPE & """"""" """"""" & objCurrentUser.User & """"""" """"""" & passwordApps & """"""" "
            rwebPEPath = Replace(rwebPEPath, "{", "")
            rwebPEPath = Replace(rwebPEPath, "}", "")

            'MessageBox Me.hwnd, "connection passing ke: " + rwebPEPath, "View changed", vbOK

            TimeLoading.Interval = 10
            TimeLoading.Enabled = True
            timerCounter = 0

            Shell rwebPEPath, vbMaximizedFocus
            startTime = Now

            Screen.MousePointer = vbDefault
            
'            'check if Geomin executable file exist?
'            Dim strFTIRPath As String
'            strFTIRPath = txtPatchFile & "\"
'            If Dir(strFTIRPath & txtFileEXE.Text, vbNormal) = "" Then
'               MsgBox "PE executable file is not found."
'               GoTo exit_sub
'            End If
'
'
'            Dim strExecuteFTIR As String
'            Dim strExecuteFTIRParam As String
'
''            TimeLoading.Interval = 10
''            TimeLoading.Enabled = True
''            timerCounter = 0
'
'            'construct command parameter for shell excute
'            sErrTrackingMsg = "construct command parameter for shell excute"
'            strExecuteFTIR = strFTIRPath & txtFileEXE.Text
'
'            strExecuteFTIRParam = txtParam.Text
'
'            sErrTrackingMsg = "shell execute"
'               res = ShellExecute(0&, "open", strExecuteFTIR, strExecuteFTIRParam, strFTIRPath, vbNormalFocus)
            
PressureError:
            
            If Err.Number <> 0 Then
                sErrMsg = "Error loading PE module: " & vbNewLine & _
                "Module is not available or not installed correctly" & _
                vbNewLine & "[" & Err.Description & "]"

                MsgBox sErrMsg, vbCritical

                Err.Clear
            End If
        
        Case "btnLWD"
            On Error Resume Next
            mnuEditLWD_Click
        
        Case "btnSync"
            DoSynchronize

        Case "btnDetailCut"
'            Screen.MousePointer = vbHourglass
'            ShowStatus ("Loading Detailed Cuttings Form...")
'            Load frmDetailedCuttings
'            'frmDetailedCuttings.InitialiseAdd
'            Screen.MousePointer = vbDefault
'            ShowStatus ("Ready")
'            frmDetailedCuttings.Show vbModal, Me

        Case "btnLessons"
            mnuEdit_LessonsLearned_Click
            
        Case "btnDocLink"
            mnuEdit_LinkedDocs_Click
            
        Case "btnSurvey"
            mnuEditSurvey_Click
            
        Case "btnDiscuss"
            mnuEditDiscuss_Click
            
        Case "btnREX"
            mnuFileQueryExportNew_Click
            
        Case "Reporter"
            On Error GoTo rwebReportingError
            tbrMain.Enabled = False
            Screen.MousePointer = vbHourglass
            Dim rwebReportingPath As String
            Dim dataSource As String
            Dim initialCatalog As String
            Dim userId As String
            Dim password As String
            
            sErrTrackingMsg = "Check if Reporting module loaded"
            If modProcessAPI.IsProcessRunning("RWebReporting.exe") Then
               MsgBox "Reporting module is already loaded.", vbOKOnly + vbExclamation
               GoTo exit_sub
            End If

            dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
            initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
            userId = SplitConnectionString(cnRweb.connectionString, "User ID")
            password = SplitConnectionString(cnRweb.connectionString, "Password")
            rwebReportingPath = GetReporterPath & " """ & dataSource & """ """ & initialCatalog & """ """ & userId & """ """ & password & """ """ & objCurrentUser.User & """ """ & Current.Well.ID & """ """ & Current.Well.HoleID & """"
            rwebReportingPath = Replace(rwebReportingPath, "{", "")
            rwebReportingPath = Replace(rwebReportingPath, "}", "")
            'MsgBox rwebReportingPath
            
            'MsgBox "REPORTING - " & rwebReportingPath
            
            TimeLoading.Interval = 10
            TimeLoading.Enabled = True
            timerCounter = 0

            Shell rwebReportingPath, vbMaximizedFocus
            startTime = Now
            
            'MsgBox "Success Reporting"
            
'            Do Until Now > DateAdd("s", 5, startTime)
'            Loop
            
            strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
            If (strWaitMessage <> "") Then
'               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
            End If
            
            Screen.MousePointer = vbDefault
            
rwebReportingError:
            'YFC 20241010 Dipindah di timer jika proses loadingnya selesai - TimeLoading
'            tbrMain.Enabled = True
'            ShowStatus ("")
'            Screen.MousePointer = vbDefault
'===========================================================================================
            
            If Err.Number <> 0 Then
                MsgBox "Error loading RWeb Reporting: " & Err.Description, vbCritical
                Err.Clear
            End If
            
'            On Error GoTo rwebReportingError
'            tbrMain.Enabled = False
'            Screen.MousePointer = vbHourglass
'            ShowStatus ("Loading Reporting Module...")
'            Dim rwebReportingPath As String
'            Dim dataSource As String
'            Dim initialCatalog As String
'            Dim userId As String
'            Dim password As String
'
'
'            sErrTrackingMsg = "Check if Reporting module loaded"
'            If modProcessAPI.IsProcessRunning("RWebReporting.exe") Then
'               MsgBox "Reporting module is already loaded.", vbOKOnly + vbExclamation
'               ShowStatus ("")
'               Screen.MousePointer = vbDefault
'               GoTo exit_sub
'            End If
'
'            dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
'            initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
'            userId = SplitConnectionString(cnRweb.connectionString, "User ID")
'            password = SplitConnectionString(cnRweb.connectionString, "Password")
'
'            Dim strReportingArgs As String
'            strReportingArgs = """" & dataSource & """ """ & initialCatalog & """ """ & userId & """ """ & password & """ """ & objCurrentUser.User & """ """ & Current.Well.ID & """ """ & Current.Well.HoleID & """"
'            strReportingArgs = Replace(strReportingArgs, "{", "") 'Remove { and } from GUID?
'            strReportingArgs = Replace(strReportingArgs, "}", "")
'
'            rwebReportingPath = GetReporterPath & " " & strReportingArgs
'            rwebReportingPath = Replace(rwebReportingPath, "{", "")
'            rwebReportingPath = Replace(rwebReportingPath, "}", "")
'            'MsgBox rwebReportingPath
'
'
'            'MsgBox "REPORTING - " & rwebReportingPath
'
'
'            TimeLoading.Interval = 10
'            TimeLoading.Enabled = True
'            timerCounter = 0
'
'            Dim strExeFilePath, strExeDirPath As String
'            strExeDirPath = App.Path & "\RWebReporting\"
'            strExeFilePath = strExeDirPath & "RWebReporting.exe"
'
'            'strExeFilePath = GetReporterPath()
'            Dim strResult As String
'            strResult = ShellExecute(0&, "open", strExeFilePath, strReportingArgs, strExeDirPath, vbNormalFocus)
'
'
''            startTime = Now
''            TimeLoading.Interval = 10
''            TimeLoading.Enabled = True
''            timerCounter = 0
'
'            'MsgBox "Success Reporting"
'
''            Do Until Now > DateAdd("s", 5, startTime)
''            Loop
'
'            startTime = Now
'            strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
'            If (strWaitMessage <> "") Then
''               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
'            End If
'
''            ShowStatus ("")
''            Screen.MousePointer = vbDefault
'
'            'YFC202505 Set flag load awal reporting (for handle reporting.config message if created yet)
'            loadReportingAwal = True
'
'rwebReportingError:
'            'YFC 20241010 Dipindah di timer jika proses loadingnya selesai - TimeLoading
''            tbrMain.Enabled = True
''            ShowStatus ("")
''            Screen.MousePointer = vbDefault
''===========================================================================================
'
'            If Err.Number <> 0 Then
'                MsgBox "Error loading RWeb Reporting: " & Err.Description, vbCritical
'                Err.Clear
'            End If
            
        Case "WellCad"
            On Error GoTo wellCADError
            tbrMain.Enabled = False
            Screen.MousePointer = vbHourglass
            
'            modSettingsFile.OpenSettingsRS
'
'            'Get connection string
'            strConnectionString = modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Connection String", "")
'
'            'Get User set id
'            intUserSet = CInt(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UserSet", 1))
'
'            'Get unit system
'            strUnitSystem = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UnitsOfMeasure"))
'
'            'Get selected hole
'            strHoleId = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Current Hole"))
'
'            modSettingsFile.CloseSettingsRS
            
            getParameterFromSettings strConnectionString, intUserSet, strUnitSystem, strHoleId, strDatasource
            
            
            If objMngr Is Nothing Then
                Set objMngr = New LogManager
            End If
            'Set objMngr = New LogManager
            
            objMngr.Init strConnectionString, strUnitSystem, intUserSet
            objMngr.ShowDialog strHoleId
            
            startTime = Now
            Do Until Now > DateAdd("s", 2, startTime)
            Loop
            Screen.MousePointer = vbDefault
            
wellCADError:
            tbrMain.Enabled = True
            Screen.MousePointer = vbDefault
            If Err.Number <> 0 Then
                MsgBox "Error loading WellCAD Connector: " & Err.Description, vbCritical
                Err.Clear
            End If
        
        
        
'        'ARS-20130504
'        Case "btnOpenTvsD"
'            On Error GoTo TvsDError
'            tbrMain.Enabled = False
'
'            Screen.MousePointer = vbDefault
'
'            'check litho dictionary file
'            If Trim(sLithoDictFile) = "" Then
'               MsgBox "Please set lithology dictionary file", vbExclamation, "File not found"
'
'               frmSetupOptionsNew.Show vbModal
'
'               sLithoDictFile = GetSettingFromRS(App.Title, "Settings", "Lithology Dictionary", "")
'
'               If Trim(sLithoDictFile) = "" Then
'                  MsgBox "Lithology dictionary is not set", vbExclamation, "Lithology Dictionary"
'                  Exit Sub
'               End If
'            End If
'
'
''            modSettingsFile.OpenSettingsRS
''
''            'Get connection string
''            strConnectionString = modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Connection String", "")
''
''            'Get User set id
''            intUserSet = CInt(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UserSet", 1))
''
''            'Get unit system
''            strUnitSystem = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UnitsOfMeasure"))
''
''            'Get selected hole
''            strHoleId = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Current Hole"))
''
''
''            strDatasource = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Datasource"))
'
'            getParameterFromSettings strConnectionString, intUserSet, strUnitSystem, strHoleId, strDatasource
'
'            If objTvsD Is Nothing Then
'                Set objTvsD = CreateObject("TimeVsDepth.TvsD_COM")
'            End If
'
'            objTvsD.MaxDepth = frmWellSketch.MaxY
'            objTvsD.ShowDialog strConnectionString, gUserID, strHoleId, strUnitSystem, intUserSet, strDatasource
'
'            startTime = Now
'            Do Until Now > DateAdd("s", 2, startTime)
'            Loop
'
'            Screen.MousePointer = vbHourglass
'
'            RefreshLithoDictionary
'            If IsFormLoaded("frmWellSketch") Then
'              With frmWellSketch
'                 .GetLithoData
'                 .DrawSketch .picSketch
'              End With
'            End If
'
'            Screen.MousePointer = vbDefault
'
'
'TvsDError:
'            tbrMain.Enabled = True
'            Screen.MousePointer = vbDefault
'            If Err.Number <> 0 Then
'                MsgBox "Error loading Time vs Depth module: " & vbNewLine & _
'                "Module is not available or not installed correctly" & _
'                vbNewLine & "[" & Err.Description & "]", vbCritical
'                Err.Clear
'            End If
        
'-------------------------------------------------------------------
         'AS-20151030
        Case "btnOpenTvsD"
            On Error GoTo TDCError
            Screen.MousePointer = vbHourglass
            ShowStatus ("Loading TDC Module...")

            sErrTrackingMsg = "Check if TDC module loaded"
            If modProcessAPI.IsProcessRunning("rweb_tdc.exe") Then
               MsgBox "TDC module is already loaded.", vbOKOnly + vbExclamation
'               ShowStatus ("")
'               Screen.MousePointer = vbDefault
               GoTo exit_sub
            End If

            'check if Geomin executable file exist?
            Dim strTDCPath As String
            strTDCPath = App.Path & "\6.0\"
'            If Dir(strFTIRPath & "RWeb_FTiR.Exe", vbNormal) = "" Then
            If Dir(strTDCPath & "RWeb_TDC.Exe", vbNormal) = "" Then
               MsgBox "TDC executable file is not found."
               GoTo exit_sub

            End If

            tbrMain.Enabled = False
            'Screen.MousePointer = vbDefault

            'get all parameters needed from RWeb setting to be passed into Geomin application.
            sErrTrackingMsg = "getParameterFromSettings"
            getParameterFromSettings strConnectionString, intUserSet, _
                  strUnitSystem, strHoleId, strDatasource, _
                  strRWebFolder, strLicenseFolder

            Dim strExecuteTDC As String
            Dim strExecuteTDCParam As String

            TimeLoading.Interval = 10
            TimeLoading.Enabled = True
            timerCounter = 0
            
            'construct command parameter for shell excute
            sErrTrackingMsg = "construct command parameter for shell excute"
            strExecuteTDC = strTDCPath & "RWeb_TDC.EXE"

'REMARK
            strExecuteTDCParam = "ConnectionString=""" & strConnectionString & """"
            strExecuteTDCParam = strExecuteTDCParam & " UserID=" & gUserID
            strExecuteTDCParam = strExecuteTDCParam & " HoleId=" & strHoleId
            strExecuteTDCParam = strExecuteTDCParam & " UnitSystem=" & strUnitSystem
            strExecuteTDCParam = strExecuteTDCParam & " UserSet=" & intUserSet
            strExecuteTDCParam = strExecuteTDCParam & " Dataset=" & strDatasource
            strExecuteTDCParam = strExecuteTDCParam & " RWebFolder=""" & strRWebFolder & """"
            strExecuteTDCParam = strExecuteTDCParam & " LicenseFolder=""" & strLicenseFolder & """"
'REMARK

'            Dim dataSource As String
'            Dim initialCatalog As String
'            Dim userId As String
'            Dim password As String
'            dataSource = SplitConnectionString(strConnectionString, "Data Source")
'            initialCatalog = SplitConnectionString(strConnectionString, "Initial Catalog")
'            userId = SplitConnectionString(strConnectionString, "User ID")
'            password = SplitConnectionString(strConnectionString, "Password")
            Dim strGUID As String
'            strGUID = "{00000000-0000-0000-0000-000000000000}"
'
'            rwebReportingPath = strExecuteTDC & " """ & strConnectionString & """ """ & gUserID & """ """ & strHoleId & """ """ & strUnitSystem & """  " & intUserSet & " """ & strDatasource & """ """ & strRWebFolder & """ """ & strLicenseFolder & """"
'            rwebReportingPath = Replace(rwebReportingPath, "{", "")
'            rwebReportingPath = Replace(rwebReportingPath, "}", "")

            'shell execute
            
'REMARK
            'MsgBox "TVSD - " & strExecuteTDC & " " & strExecuteTDCParam & " " & strTDCPath
            sErrTrackingMsg = "shell execute"
               res = ShellExecute(0&, "open", strExecuteTDC, strExecuteTDCParam, strTDCPath, vbNormalFocus)
                'Shell strExecuteTDC & " " & strExecuteTDCParam, vbNormalFocus 'Testing 1
                'ShellExecute 0&, "runas", strExecuteTDC, strExecuteTDCParam, strTDCPath, vbNormalFocus 'Testing 2
                
'REMARK
            'MsgBox "Success"
            'Shell rwebReportingPath, vbMaximizedFocus
            

'            'show waiting cursor until Geomin window open
'            strWaitMessage = WaitUntilWindowIsOpen("Geomin", 300)
'            If (strWaitMessage <> "") Then
'               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
'            End If

'            ShowStatus ("")
'            Screen.MousePointer = vbDefault
            
'TDCError:
            'YFC 20241010 Dipindah di timer jika proses loadingnya selesai - TimeLoading
'            tbrMain.Enabled = True
'            ShowStatus ("")
'            Screen.MousePointer = vbDefault
'===========================================================================================
            'MsgBox Err.Number
            If Err.Number <> 0 Then

                sErrMsg = "Error loading Time Depth Cost (TDC) module: " & vbNewLine & _
                "Module is not available or not installed correctly" & _
                vbNewLine & "[" & Err.Description & "]"

                MsgBox sErrMsg, vbCritical

                LogError Err.Number, Err.Description, Me.Name & ".tbrMain_ButtonClick"
                LogError Err.Number, "Tracking: " & sErrTrackingMsg, Me.Name & ".tbrMain_ButtonClick"

                Err.Clear
            End If
            
        
'-----------------------------------------
        'ARS-20140830   - invoke FTIR executable in "[RWEB5]\6.0\" folder
        Case "btnOpenFTIR"
            On Error GoTo TDCError
            Screen.MousePointer = vbHourglass
            ShowStatus ("Loading Geomin Module...")

            sErrTrackingMsg = "Check if Geomin module loaded"
            If modProcessAPI.IsProcessRunning("RWeb_FTiR.exe") Then
               MsgBox "Geomin module is already loaded.", vbOKOnly + vbExclamation
               GoTo exit_sub
            End If

            'check if Geomin executable file exist?
            Dim strFTIRPath As String
            strFTIRPath = App.Path & "\Geomin\"
            If Dir(strFTIRPath & "RWeb_FTiR.Exe", vbNormal) = "" Then
               MsgBox "Geomin executable file is not found."
               GoTo exit_sub
            End If

            tbrMain.Enabled = False

            'get all parameters needed from RWeb setting to be passed into Geomin application.
            sErrTrackingMsg = "getParameterFromSettings"
            getParameterFromSettings strConnectionString, intUserSet, _
                  strUnitSystem, strHoleId, strDatasource, _
                  strRWebFolder, strLicenseFolder

            Dim strExecuteFTIR As String
            Dim strExecuteFTIRParam As String

            TimeLoading.Interval = 10
            TimeLoading.Enabled = True
            timerCounter = 0
            
            'construct command parameter for shell excute
            sErrTrackingMsg = "construct command parameter for shell excute"
            strExecuteFTIR = strFTIRPath & "RWeb_FTiR.EXE"

            strExecuteFTIRParam = "ConnectionString=""" & strConnectionString & """"
            strExecuteFTIRParam = strExecuteFTIRParam & " UserID=" & gUserID
            strExecuteFTIRParam = strExecuteFTIRParam & " HoleId=" & strHoleId
            strExecuteFTIRParam = strExecuteFTIRParam & " UnitSystem=" & strUnitSystem
            strExecuteFTIRParam = strExecuteFTIRParam & " UserSet=" & intUserSet
            strExecuteFTIRParam = strExecuteFTIRParam & " Dataset=" & strDatasource
            strExecuteFTIRParam = strExecuteFTIRParam & " RWebFolder=""" & strRWebFolder & """"
            strExecuteFTIRParam = strExecuteFTIRParam & " LicenseFolder=""" & strLicenseFolder & """"

            sErrTrackingMsg = "shell execute"
               res = ShellExecute(0&, "open", strExecuteFTIR, strExecuteFTIRParam, strFTIRPath, vbNormalFocus)
            
TDCError:
            
            If Err.Number <> 0 Then

                sErrMsg = "Error loading Time Depth Cost (Geomin) module: " & vbNewLine & _
                "Module is not available or not installed correctly" & _
                vbNewLine & "[" & Err.Description & "]"

                MsgBox sErrMsg, vbCritical

                LogError Err.Number, Err.Description, Me.Name & ".tbrMain_ButtonClick"
                LogError Err.Number, "Tracking: " & sErrTrackingMsg, Me.Name & ".tbrMain_ButtonClick"

                Err.Clear
            End If
            
'            On Error GoTo FTIRError
'
'            Screen.MousePointer = vbHourglass
'            ShowStatus ("Loading Geomin Module...")
'
'
'            sErrTrackingMsg = "Check if Geomin module loaded"
'            If modProcessAPI.IsProcessRunning("rweb_ftir.exe") Then
'               MsgBox "Geomin module is already loaded.", vbOKOnly + vbExclamation
''               ShowStatus ("")
''               Screen.MousePointer = vbDefault
'               GoTo exit_sub
'            End If
'
'            'check if Geomin executable file exist?
'            Dim strFTIRPath As String
'            strFTIRPath = App.Path & "\Geomin\"
''            If Dir(strFTIRPath & "RWeb_FTiR.Exe", vbNormal) = "" Then
'            If Dir(strFTIRPath & "RWeb_FTiR.Exe", vbNormal) = "" Then
'               MsgBox "GeoMin executable file is not found."
'               GoTo exit_sub
'
'
'
'            End If
'
'            'disable Geomin toolbar. Utk apa?
'            tbrMain.Enabled = False
'            'Screen.MousePointer = vbDefault
'
'            'get all parameters needed from RWeb setting to be passed into Geomin application.
'            sErrTrackingMsg = "getParameterFromSettings"
'            getParameterFromSettings strConnectionString, intUserSet, _
'                  strUnitSystem, strHoleId, strDatasource, _
'                  strRWebFolder, strLicenseFolder
'
'            Dim strExecuteFTIR As String
'            Dim strExecuteFTIRParam As String
'
'            'construct command parameter for shell excute
'            sErrTrackingMsg = "construct command parameter for shell excute"
'            strExecuteFTIR = strFTIRPath & "RWeb_FTiR.EXE"
'
'
'            strExecuteFTIRParam = "ConnectionString=""" & strConnectionString & """"
'            strExecuteFTIRParam = strExecuteFTIRParam & " UserID=" & gUserID
'            strExecuteFTIRParam = strExecuteFTIRParam & " HoleId=" & strHoleId
'            strExecuteFTIRParam = strExecuteFTIRParam & " UnitSystem=" & strUnitSystem
'            strExecuteFTIRParam = strExecuteFTIRParam & " UserSet=" & intUserSet
'            strExecuteFTIRParam = strExecuteFTIRParam & " Dataset=" & strDatasource
'            strExecuteFTIRParam = strExecuteFTIRParam & " RWebFolder=""" & strRWebFolder & """"
'            strExecuteFTIRParam = strExecuteFTIRParam & " LicenseFolder=""" & strLicenseFolder & """"
'
'            'MsgBox "GEOMIN - " & strExecuteFTIR & " " & strExecuteFTIRParam & " " & strFTIRPath
'
'            TimeLoading.Interval = 10
'            TimeLoading.Enabled = True
'            timerCounter = 0
'
'            'shell execute
'            sErrTrackingMsg = "shell execute"
'               res = ShellExecute(0&, "open", strExecuteFTIR, strExecuteFTIRParam, strFTIRPath, vbNormalFocus)
'
'            'MsgBox "Success"
'
''            'show waiting cursor until Geomin window open
''            strWaitMessage = WaitUntilWindowIsOpen("Geomin", 300)
''            If (strWaitMessage <> "") Then
''               MsgBox strWaitMessage, vbOKOnly + vbExclamation, "Open Application"
''            End If
'
'            'MsgBox (sErrTrackingMsg)
'
''            ShowStatus ("")
''            Screen.MousePointer = vbDefault
'
'FTIRError:
'            'YFC 20241010 Dipindah di timer jika proses loadingnya selesai - TimeLoading
''            tbrMain.Enabled = True
''            ShowStatus ("")
''            Screen.MousePointer = vbDefault
''===========================================================================================
'            If Err.Number <> 0 Then
'
'                sErrMsg = "Error loading GeoMin module: " & vbNewLine & _
'                "Module is not available or not installed correctly" & _
'                vbNewLine & "[" & Err.Description & "]"
'
'                MsgBox sErrMsg, vbCritical
'
'                LogError Err.Number, Err.Description, Me.Name & ".tbrMain_ButtonClick"
'                LogError Err.Number, "Tracking: " & sErrTrackingMsg, Me.Name & ".tbrMain_ButtonClick"
'
'                Err.Clear
'            End If
    End Select
    
exit_sub:
   bInHere = False
   tbrMain.Enabled = True
   ShowStatus ("")
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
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


Private Sub DoSynchronize()
Dim objServer As SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
Dim sJobID As String
Dim sLogin As String
Dim sPassword As String
Dim sMsg As String

   Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
   sServer = cnRweb.Properties("Data Source")
   sSubscriberDB = cnRweb.Properties("Initial Catalog")
   
   sLogin = cnRweb.Properties("User ID").Value         ' (RWEB_Login)
   sPassword = cnRweb.Properties("Password").Value     ' (power)
   
   'objServer.Connect sServer, "RWEB_Login", "power"
   objServer.Connect sServer, sLogin, sPassword
   
   If objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions.Count <= 0 Then
      MsgBox "This Database is not a Subscriber in a Replication strategy.", vbInformation
      GoTo exit_sub
   End If
   
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Synchronization Form...")
   Load frmSync
   'frmDetailedCuttings.InitialiseAdd
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   frmSync.Show vbModal, Me

   DoEvents
   
   If CheckDBVersion Then
      
      If tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
         frmSelectWell.ReLoad
      Else
         ShowWellPanel
      End If
      
      'Update Well Sketch
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetWellData
            .GetFormationData
            .GetCasingData
            .GetPlugData
            .GetTargetData
            .GetDeviationData
            .GetLoggingData
            .GetCoringData
            .GetCuttingsData
            .GetLithoData  'ARS-20131007
            .GetFTIRData   'ARS-20140514
            .GetGasData
            .GetBitRunData
            .GetLWDData
            .GetMudData
            
            .GetLessonData
            
            .DetermineDepthScale
            
            .DrawSketch .picSketch
         End With
      End If
   Else
      sMsg = "The R-WEB database version you have connected to is not compatible with this version of the R-WEB software." & vbCr & vbCr _
         & vbTab & "Database Version: " & vbTab & Format(DBVer_Major) & "." & Format(DBVer_Minor) & "." & Format(DBVer_Build) & vbCr _
         & vbTab & "R-WEB Version: " & vbTab & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision) & vbCr & vbCr _
         & "This application will now close."
      
      MsgBox sMsg, vbExclamation + vbOK, "Incompatible Database Version"
'      EndCrypKey
      End
   End If
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

exit_sub:
   ReleaseObject objServer
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoSynchronize"
   Resume exit_sub

End Sub

Private Sub tbrMain_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button And vbRightButton Then
        'Dim dialog As ToolbarButtonsDialog
        'Set dialog = New ToolbarButtonsDialog
        Load ToolbarButtonsDialog
        Dim i As Integer
        
        For i = 1 To tbrMain.Buttons.Count
            ToolbarButtonsDialog.ButtonsChecked(i) = tbrMain.Buttons(i).Visible
        Next i
        ToolbarButtonsDialog.Show vbModal
        
        If ToolbarButtonsDialog.result Then
            SetButtonVisibility
        End If
        
'        Unload dialog
'        Set dialog = Nothing
    End If
End Sub

Private Sub SetButtonVisibility()
        Dim i As Integer
        
        For i = 1 To tbrMain.Buttons.Count
            tbrMain.Buttons(i).Visible = ToolbarButtonsDialog.ButtonsChecked(i)
        Next i

End Sub


Private Sub TimeLoading_Timer()
   timerCounter = timerCounter + 1
   
   If timerCounter = 1000 Then
      TimeLoading.Enabled = False
      
      tbrMain.Enabled = True
      ShowStatus ("")
      Screen.MousePointer = vbDefault
      Exit Sub
   End If
    
End Sub

Private Sub TimerPollCrypKey_Timer()
    
    If timerCounter < timerMultiplier Then
        timerCounter = timerCounter + 1
        Exit Sub
    Else
        timerCounter = 1
    End If


   If bInAuthorization Then
      Exit Sub
   End If
   
   If Not bUseCrypKey Then
      TimerPollCrypKey.Enabled = False
      Exit Sub
   End If
   'TimerPollCrypKey.Enabled = False
   'Exit Sub
   
   On Error Resume Next
   
    'ARS-20121129
    If (Dir(App.Path & "\PDSILicense.async") = "") Then
        If objLicenseManager.GetAuthorization(0) <> CKAuthOk Then
           'MsgBox "CKey.GetAuthorization2(0) = " & objLicenseManager.GetAuthorization(0)
           MsgBox "License verification failed, this application will be closed", vbInformation
           EndCrypKey
           End
        End If
    Else
        If licenseManager Is Nothing Then
             Set licenseManager = objLicenseManager
        End If
        licenseManager.GetAuthorization (-99)
    End If
   
   'If CKey.GetAuthorization(0, 0) <> CKAuthOk Then
   '   MsgBox "CKey.GetAuthorization2(0) = " & CKey.GetAuthorization2(0)
   'End If
End Sub

Private Sub licenseManager_Complete(result As Long)
    If result <> 0 Then
        MsgBox "License verification failed, this application will be closed", vbInformation
        EndCrypKey
        End
    End If
End Sub

'ARS-20130504
Private Sub openTvsDModule()

End Sub
