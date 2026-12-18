VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmWLMudData 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Mud Data"
   ClientHeight    =   8880
   ClientLeft      =   555
   ClientTop       =   75
   ClientWidth     =   10545
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   41
   Icon            =   "WLMUDAE.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8880
   ScaleWidth      =   10545
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optMudType 
      Caption         =   "Oil Base Mud"
      Height          =   255
      Index           =   1
      Left            =   6030
      TabIndex        =   28
      Top             =   3360
      Width           =   1575
   End
   Begin VB.OptionButton optMudType 
      Caption         =   "Water Base Mud"
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   27
      Top             =   3360
      Value           =   -1  'True
      Width           =   1935
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5610
      TabIndex        =   72
      Top             =   8400
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3810
      TabIndex        =   71
      Top             =   8400
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Comments"
      Height          =   915
      Left            =   120
      TabIndex        =   69
      Top             =   7380
      Width           =   10215
      Begin VB.TextBox txtComments 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   70
         Top             =   240
         Width           =   9735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Water / Oil Base Mud Data"
      Height          =   3615
      Left            =   120
      TabIndex        =   29
      Top             =   3690
      Width           =   10215
      Begin TabDlg.SSTab sstMudData 
         Height          =   3105
         Left            =   240
         TabIndex        =   30
         Top             =   300
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   5477
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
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
         TabCaption(0)   =   "Water Base Mud"
         TabPicture(0)   =   "WLMUDAE.frx":000C
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "lblMudKCLpc"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblMudSalinity"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblMudChlorides"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblMudNaCLEquiv"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblEstimatedRmf"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "lblRmf"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "lblRm"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "lblRmc"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label29"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label30"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Label31"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "lblResistivity"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "lblTemperature"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "lblTracerName"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "lblTracerValue"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "txtMudKCLpc"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "txtMudSalinity"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "txtMudChlorides"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "txtMudNaCLEquiv"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "txtEstimatedRmf"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "txtRmf"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "txtRm"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "txtRmc"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "txtRmcTemp"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "txtRmTemp"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "txtRmfTemp"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "txtTracerName"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "txtTracerValue"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).ControlCount=   28
         TabCaption(1)   =   "Oil Base Mud"
         TabPicture(1)   =   "WLMUDAE.frx":0028
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "lblHotMudWeight"
         Tab(1).Control(1)=   "lblElectricalStability"
         Tab(1).Control(2)=   "Label24"
         Tab(1).Control(3)=   "lblWaterPhaseSalinity"
         Tab(1).Control(4)=   "lblWaterPhaseCaCL2"
         Tab(1).Control(5)=   "txtElectricalStability"
         Tab(1).Control(6)=   "txtHotMudWeight"
         Tab(1).Control(7)=   "txtEsterWaterRatio"
         Tab(1).Control(8)=   "txtWaterPhaseSalinity"
         Tab(1).Control(9)=   "txtWaterPhaseCaCL2"
         Tab(1).ControlCount=   10
         Begin VB.TextBox txtTracerValue 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2460
            TabIndex        =   42
            Top             =   2550
            Width           =   1215
         End
         Begin VB.TextBox txtTracerName 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2460
            TabIndex        =   40
            Top             =   2145
            Width           =   1215
         End
         Begin VB.TextBox txtRmfTemp 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   8190
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   930
            Width           =   945
         End
         Begin VB.TextBox txtRmTemp 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   8190
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   1380
            Width           =   945
         End
         Begin VB.TextBox txtRmcTemp 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   8190
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   1860
            Width           =   945
         End
         Begin VB.TextBox txtWaterPhaseCaCL2 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -67500
            TabIndex        =   68
            Top             =   1350
            Width           =   1215
         End
         Begin VB.TextBox txtWaterPhaseSalinity 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -67530
            TabIndex        =   66
            Top             =   720
            Width           =   1215
         End
         Begin VB.TextBox txtEsterWaterRatio 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -72570
            TabIndex        =   64
            Top             =   1950
            Width           =   1215
         End
         Begin VB.TextBox txtHotMudWeight 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -72570
            TabIndex        =   60
            Top             =   720
            Width           =   1215
         End
         Begin VB.TextBox txtElectricalStability 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -72570
            TabIndex        =   62
            Top             =   1350
            Width           =   1215
         End
         Begin VB.TextBox txtRmc 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6780
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   1860
            Width           =   945
         End
         Begin VB.TextBox txtRm 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6780
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   1380
            Width           =   945
         End
         Begin VB.TextBox txtRmf 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6780
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   930
            Width           =   945
         End
         Begin VB.TextBox txtEstimatedRmf 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6780
            TabIndex        =   58
            Top             =   2520
            Width           =   945
         End
         Begin VB.TextBox txtMudNaCLEquiv 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2460
            TabIndex        =   38
            Top             =   1740
            Width           =   1215
         End
         Begin VB.TextBox txtMudChlorides 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2460
            TabIndex        =   36
            Top             =   1340
            Width           =   1215
         End
         Begin VB.TextBox txtMudSalinity 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2460
            TabIndex        =   34
            Top             =   940
            Width           =   1215
         End
         Begin VB.TextBox txtMudKCLpc 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2460
            TabIndex        =   32
            Top             =   540
            Width           =   1215
         End
         Begin VB.Label lblTracerValue 
            Alignment       =   1  'Right Justify
            Caption         =   "Tracer Volume (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   480
            TabIndex        =   41
            Top             =   2610
            Width           =   1905
         End
         Begin VB.Label lblTracerName 
            Alignment       =   1  'Right Justify
            Caption         =   "Tracer Name"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   480
            TabIndex        =   39
            Top             =   2205
            Width           =   1905
         End
         Begin VB.Label lblTemperature 
            Alignment       =   2  'Center
            Caption         =   "Temperature (x)"
            Height          =   435
            Left            =   8160
            TabIndex        =   44
            Top             =   480
            Width           =   1095
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblResistivity 
            Alignment       =   2  'Center
            Caption         =   "Resistivity (x)"
            Height          =   435
            Left            =   6750
            TabIndex        =   43
            Top             =   480
            Width           =   1005
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label31 
            Caption         =   "@"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   7830
            TabIndex        =   55
            Top             =   1920
            Width           =   405
         End
         Begin VB.Label Label30 
            Caption         =   "@"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   7830
            TabIndex        =   51
            Top             =   1440
            Width           =   405
         End
         Begin VB.Label Label29 
            Caption         =   "@"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   7830
            TabIndex        =   47
            Top             =   990
            Width           =   405
         End
         Begin VB.Label lblWaterPhaseCaCL2 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Phase CaCl2 (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -70020
            TabIndex        =   67
            Top             =   1380
            Width           =   2385
         End
         Begin VB.Label lblWaterPhaseSalinity 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Phase Salinity (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -70020
            TabIndex        =   65
            Top             =   780
            Width           =   2385
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            Caption         =   "Ester Water Ratio"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -74700
            TabIndex        =   63
            Top             =   2010
            Width           =   2025
         End
         Begin VB.Label lblElectricalStability 
            Alignment       =   1  'Right Justify
            Caption         =   "Electrical Stability (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -74700
            TabIndex        =   61
            Top             =   1380
            Width           =   2025
         End
         Begin VB.Label lblHotMudWeight 
            Alignment       =   1  'Right Justify
            Caption         =   "Hot Mud Weight (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -74700
            TabIndex        =   59
            Top             =   780
            Width           =   2025
         End
         Begin VB.Label lblRmc 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Cake"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4350
            TabIndex        =   53
            Top             =   1920
            Width           =   2205
         End
         Begin VB.Label lblRm 
            Alignment       =   1  'Right Justify
            Caption         =   " Mud"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4560
            TabIndex        =   49
            Top             =   1440
            Width           =   1995
         End
         Begin VB.Label lblRmf 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Filtrate"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4350
            TabIndex        =   45
            Top             =   960
            Width           =   2205
         End
         Begin VB.Label lblEstimatedRmf 
            Alignment       =   1  'Right Justify
            Caption         =   "Estimated Rmf"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   5310
            TabIndex        =   57
            Top             =   2610
            Width           =   1335
         End
         Begin VB.Label lblMudNaCLEquiv 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud NaCl Equiv. (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   480
            TabIndex        =   37
            Top             =   1800
            Width           =   1905
         End
         Begin VB.Label lblMudChlorides 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Chlorides (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   480
            TabIndex        =   35
            Top             =   1400
            Width           =   1905
         End
         Begin VB.Label lblMudSalinity 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Salinity (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   480
            TabIndex        =   33
            Top             =   1000
            Width           =   1905
         End
         Begin VB.Label lblMudKCLpc 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud KCL (x)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   480
            TabIndex        =   31
            Top             =   600
            Width           =   1905
         End
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "General Mud Data"
      Height          =   3225
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   10215
      Begin VB.TextBox txtMudBaritepc 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   26
         Top             =   2760
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpDateTimeCircStopped 
         Height          =   315
         Left            =   2670
         TabIndex        =   9
         Top             =   1500
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         Format          =   20709377
         CurrentDate     =   36710
      End
      Begin MSComCtl2.DTPicker dtpDateMudCheck 
         Height          =   315
         Left            =   2670
         TabIndex        =   2
         Top             =   240
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         Format          =   20709377
         CurrentDate     =   36710
      End
      Begin VB.TextBox txtMudType 
         Height          =   315
         Left            =   4680
         TabIndex        =   7
         Top             =   1080
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox txtCirculationTime 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2670
         TabIndex        =   11
         Top             =   1920
         Width           =   1695
      End
      Begin VB.TextBox txtSampleFrom 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2670
         TabIndex        =   6
         Top             =   1080
         Width           =   1695
      End
      Begin VB.TextBox txtMudSolidsPC 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   25
         Top             =   2340
         Width           =   1215
      End
      Begin VB.TextBox txtMudYP 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   23
         Top             =   1920
         Width           =   1215
      End
      Begin VB.TextBox txtMudPV 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   21
         Top             =   1500
         Width           =   1215
      End
      Begin VB.TextBox txtMudpH 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   19
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtMudFluidLoss 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   17
         Top             =   660
         Width           =   1215
      End
      Begin VB.TextBox txtMudWeight 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2670
         TabIndex        =   13
         Top             =   2340
         Width           =   1695
      End
      Begin VB.TextBox txtMudViscosity 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8220
         TabIndex        =   15
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtMudName 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2670
         TabIndex        =   4
         Top             =   660
         Width           =   1695
      End
      Begin VB.Label lblMudBaritepc 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Barite (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   6240
         TabIndex        =   73
         Top             =   2820
         Width           =   1905
      End
      Begin VB.Label lblCirculationTime 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Circulation Time (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   270
         TabIndex        =   10
         Top             =   1980
         Width           =   2295
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Date/Time Circ Stopped"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   270
         TabIndex        =   8
         Top             =   1560
         Width           =   2265
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Taken From"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   5
         Top             =   1140
         Width           =   2505
      End
      Begin VB.Label lblMudSolidsPC 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Solids (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   24
         Top             =   2400
         Width           =   2505
      End
      Begin VB.Label lblMudYP 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud YP (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   22
         Top             =   1980
         Width           =   2505
      End
      Begin VB.Label lblMudPV 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud PV (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   20
         Top             =   1560
         Width           =   2505
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud pH"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   18
         Top             =   1140
         Width           =   2505
      End
      Begin VB.Label lblMudFluidLoss 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Fluid Loss (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   16
         Top             =   720
         Width           =   2505
      End
      Begin VB.Label lblMudWeight 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Weight (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   12
         Top             =   2400
         Width           =   2505
      End
      Begin VB.Label lblMudViscosity 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Viscosity (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   14
         Top             =   300
         Width           =   2505
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Name"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   3
         Top             =   720
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date Mud Check"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   1
         Top             =   300
         Width           =   2505
      End
   End
End
Attribute VB_Name = "frmWLMudData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Retval As Integer


Public Sub InitialiseAdd()

    On Error GoTo err_handler
    
    Caption = "Add Mud Data"
    cmdOK.Caption = "Add"
    cmdCancel.Visible = True
    optMudType(0).Value = True
    sstMudData.TabEnabled(0) = True
    sstMudData.TabEnabled(1) = False
    dtpDateMudCheck.Value = Date
    txtMudName.Text = ""
    txtMudType.Text = "W"
    txtMudViscosity.Text = ""
    txtMudWeight.Text = ""
    txtMudFluidLoss.Text = ""
    txtMudpH.Text = ""
    txtMudPV.Text = ""
    txtMudYP.Text = ""
    txtMudSolidsPC.Text = ""
    txtMudKCLpc.Text = ""
    txtMudSalinity.Text = ""
    txtMudChlorides.Text = ""
    txtMudNaCLEquiv.Text = ""
    txtMudBaritepc.Text = ""
    txtEstimatedRmf.Text = ""
    txtElectricalStability.Text = ""
    txtEsterWaterRatio.Text = ""
    txtWaterPhaseSalinity.Text = ""
    txtHotMudWeight.Text = ""
    txtSampleFrom.Text = ""
    dtpDateTimeCircStopped.Value = Now
    txtCirculationTime.Text = ""
 '   mtxtRm.Text = "__.____ @ __.__° _"
 '   mtxtRmf.Text = "__.____ @ __.__° _"
 '   mtxtRmc.Text = "__.____ @ __.__° _"
    txtComments.Text = ""
    
    ControlsChanged Me, True
    
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseAdd"
    Resume exit_sub
         
End Sub


Private Sub cmdCancel_Click()
    Retval = Cancel
    Hide
End Sub


Private Sub cmdOK_Click()
Dim sError As String
    
    ' Validate this information
    sError = ValidateMudData()
    If Len(sError) = 0 Then
        ' No validation errors
        ' Tell the calling function everything is hunky dory
        Retval = ok
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If
   
End Sub


Private Sub dtpDateMudCheck_Change()
  dtpDateMudCheck.DataChanged = True
End Sub

Private Sub dtpDateTimeCircStopped_Change()
  dtpDateTimeCircStopped.DataChanged = True
End Sub

Private Sub Form_Activate()
    If Len(txtMudType.Text) > 0 And txtMudType.Text = "W" Then
        optMudType(0).Value = True
        optMudType_Click (0)
    ElseIf Len(txtMudType.Text) > 0 And txtMudType.Text = "O" Then
        optMudType(1).Value = True
        optMudType_Click (1)
    End If
    
    'sstMudData.Tab = 0
    On Error Resume Next
    dtpDateMudCheck.SetFocus
End Sub


Private Function ValidateMudData()
Dim sShotBM As String
Dim sSQL As String
'x Dim rsDunny As DAO.Recordset
    
    ValidateMudData = ""
    ' Mandatory fields
    'If Not (Len(mtxtDateMudCheck.Text) > 0) Then
    '    ValidateMudData = "Mud Check Data" & VMANDATORY
    '    Call MoveToTextBox(mtxtDateMudCheck)
    If Not (Len(txtMudName.Text) > 0) Then
        ValidateMudData = "Mud_Name" & VMANDATORY
        Call MoveToTextBox(txtMudName)
   ' ElseIf Not (Len(mtxtDateTimeCircStopped.Text) > 0) Then
   '     ValidateMudData = "Date_Time_Circ_Stopped" & VMANDATORY
   '     Call MoveToTextBox(mtxtDateTimeCircStopped)
     ElseIf Not (Len(txtCirculationTime) > 0) Then
         ValidateMudData = "Circulation Time" & VMANDATORY
         Call MoveToTextBox(txtCirculationTime)
     End If
    
    'Check Date and Time Fields
    'If Not (IsValidDate(mtxtDateMudCheck)) Then
    '    ValidateMudData = "Date_Mud_Check" & VNOTDATE
    '    Call MoveToTextBox(mtxtDateMudCheck)
    'ElseIf Not (IsValidDate(mtxtDateTimeCircStopped)) Then
    '    ValidateMudData = "Date Time Circulation Stopped" & VNOTDATE
    '    Call MoveToTextBox(mtxtDateTimeCircStopped)
    'End If
    
    
    'Check Double Fields
    If Not (IsValidDouble(txtCirculationTime.Text)) Then
        ValidateMudData = "Circulation Time " & VNOTDOUBLE
        Call MoveToTextBox(txtCirculationTime)
    ElseIf Not (IsValidDouble(txtMudViscosity.Text)) Then
        ValidateMudData = "Mud_Viscosity " & VNOTDOUBLE
        Call MoveToTextBox(txtMudViscosity)
    ElseIf Not (IsValidDouble(txtMudWeight.Text)) Then
        ValidateMudData = "Mud_Weight" & VNOTDOUBLE
        Call MoveToTextBox(txtMudWeight)
    ElseIf Not (IsValidDouble(txtMudFluidLoss.Text)) Then
        ValidateMudData = "Mud FluidLoss " & VNOTDOUBLE
        Call MoveToTextBox(txtMudFluidLoss)
    ElseIf Not (IsValidDouble(txtMudpH.Text)) Then
        ValidateMudData = "Mud_pH " & VNOTDOUBLE
        Call MoveToTextBox(txtMudpH)
    ElseIf Not (IsValidDouble(txtMudPV.Text)) Then
        ValidateMudData = "Mud_PV" & VNOTDOUBLE
        Call MoveToTextBox(txtMudPV)
    ElseIf Not (IsValidDouble(txtMudYP.Text)) Then
        ValidateMudData = "Mud_YP " & VNOTDOUBLE
        Call MoveToTextBox(txtMudYP)
    ElseIf Not (IsValidDouble(txtMudSolidsPC.Text)) Then
        ValidateMudData = "Mud Solids %" & VNOTDOUBLE
        Call MoveToTextBox(txtMudSolidsPC)
    ElseIf Not (IsValidDouble(txtMudKCLpc.Text)) Then
        ValidateMudData = "Mud KCL % " & VNOTDOUBLE
        Call MoveToTextBox(txtMudKCLpc)
    ElseIf Not (IsValidDouble(txtMudSalinity.Text)) Then
        ValidateMudData = "Mud_Salinity  " & VNOTDOUBLE
        Call MoveToTextBox(txtMudSalinity)
    ElseIf Not (IsValidDouble(txtMudChlorides.Text)) Then
        ValidateMudData = "Mud_Chlorides  " & VNOTDOUBLE
        Call MoveToTextBox(txtMudChlorides)
    ElseIf Not (IsValidDouble(txtMudNaCLEquiv.Text)) Then
        ValidateMudData = "Mud NaCl Equiv. " & VNOTDOUBLE
        Call MoveToTextBox(txtMudNaCLEquiv)
    ElseIf Not (IsValidDouble(txtMudBaritepc.Text)) Then
        ValidateMudData = "Mud_Barite_pc" & VNOTDOUBLE
        Call MoveToTextBox(txtMudBaritepc)
    ElseIf Not (IsValidDouble(txtHotMudWeight.Text)) Then
        ValidateMudData = "Hot_Mud_Weight  " & VNOTDOUBLE
        Call MoveToTextBox(txtHotMudWeight)
    ElseIf Not (IsValidDouble(txtWaterPhaseSalinity.Text)) Then
        ValidateMudData = "Water_Phase_Salinity  " & VNOTDOUBLE
        Call MoveToTextBox(txtWaterPhaseSalinity)
    ElseIf Not (IsValidDouble(txtWaterPhaseCaCL2.Text)) Then
        ValidateMudData = "Water Phase CaCl2  " & VNOTDOUBLE
        Call MoveToTextBox(txtWaterPhaseCaCL2)
    ElseIf Not (IsValidDouble(txtElectricalStability.Text)) Then
        ValidateMudData = "Electrical_Stability " & VNOTDOUBLE
        Call MoveToTextBox(txtElectricalStability)
    ElseIf Not (IsValidDouble(txtMudSalinity.Text)) Then
        ValidateMudData = "Mud_Salinity  " & VNOTDOUBLE
        Call MoveToTextBox(txtMudSalinity)
    ElseIf Not (IsValidDouble(txtTracerValue.Text)) Then
        ValidateMudData = "Tracer Value  " & VNOTDOUBLE
        Call MoveToTextBox(txtTracerValue)
    ElseIf Not (IsValidDouble(txtRmf.Text)) Then
        ValidateMudData = "rmf Value  " & VNOTDOUBLE
        Call MoveToTextBox(txtRmf)
    ElseIf Not (IsValidDouble(txtRm.Text)) Then
        ValidateMudData = "rm Value  " & VNOTDOUBLE
        Call MoveToTextBox(txtRm)
    ElseIf Not (IsValidDouble(txtRmc.Text)) Then
        ValidateMudData = "rmc Value  " & VNOTDOUBLE
        Call MoveToTextBox(txtRmc)
    ElseIf Not (IsValidDouble(txtRmfTemp.Text)) Then
        ValidateMudData = "rmf temperature " & VNOTDOUBLE
        Call MoveToTextBox(txtRmfTemp)
    ElseIf Not (IsValidDouble(txtRmTemp.Text)) Then
        ValidateMudData = "rm Temperature " & VNOTDOUBLE
        Call MoveToTextBox(txtRmTemp)
    ElseIf Not (IsValidDouble(txtRmcTemp.Text)) Then
        ValidateMudData = "rmc Temperature  " & VNOTDOUBLE
        Call MoveToTextBox(txtRmcTemp)
    End If
    
    'Check for zero length memo field.
   ' If Not (Len(txtComments.Text) > 0) Then
   '     txtComments.Text = "<none>"
   ' End If

End Function


Public Sub InitialiseEdit()
    ' Set up the edit screen
    
   If bWriteOK And modMain.blnWriteLogging Then
      Me.Caption = "Edit Mud Data"
   Else
      Me.Caption = "View Mud Data"
   End If
    
    cmdOK.Caption = "OK"
    cmdCancel.Visible = True
    
    ControlsChanged Me, False
    
    
    'If frmWLMudHeader.rs_MudData!Mud_Type = "W" Then
    '    optMudType(1).Value = True
    'ElseIf frmWLMudHeader.rs_MudData!Mud_Type = "O" Then
    '    optMudType(0).Value = True
    'End If
    
    'xCentre Me
End Sub


Private Sub Form_Load()
   FontFormControls Me
   
    dtpDateMudCheck.CustomFormat = "dd-MMM-yyyy"
    dtpDateMudCheck.Format = dtpCustom
    dtpDateTimeCircStopped.CustomFormat = "dd-MMM-yyyy HH:mm "
    dtpDateTimeCircStopped.Format = dtpCustom
    
    'Security
    LockFormControls Me, "LOGGING"
    cmdCancel.Enabled = True
    
End Sub


Private Sub mtxtRm_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
        '
    End Select
End Sub


Private Sub mtxtRmc_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub mtxtRmf_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub optMudType_Click(Index As Integer)
    If Index = 0 Then
        sstMudData.TabEnabled(1) = False
        sstMudData.TabEnabled(0) = True
        txtMudType.Text = "W"
        sstMudData.Tab = 0
    Else
        sstMudData.TabEnabled(0) = False
        sstMudData.TabEnabled(1) = True
        txtMudType.Text = "O"
        sstMudData.Tab = 1
    End If
End Sub


Private Sub SSTab1_DblClick()

End Sub

Private Sub txtCirculationTime_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtElectricalStability_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtEsterWaterRatio_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtEstimatedRmf_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtHotMudWeight_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub



Private Sub txtMudBaritepc_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudChlorides_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudFluidLoss_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudKCLpc_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudNaCLEquiv_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudName_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudpH_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudPV_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudSalinity_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudSolidsPC_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudViscosity_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudWeight_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtMudYP_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtRm_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtRmc_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtRmcTemp_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtRmf_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtRmfTemp_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtRmTemp_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtSampleFrom_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtTracerName_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtTracerValue_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub

Private Sub txtWaterPhaseCaCL2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub


Private Sub txtWaterPhaseSalinity_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 13
            SendKeys "{TAB}"
        Case Else
    '
    End Select
End Sub
