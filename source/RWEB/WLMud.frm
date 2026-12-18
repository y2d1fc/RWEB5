VERSION 4.00
Begin VB.Form frmWLMudData 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Mud Data"
   ClientHeight    =   8370
   ClientLeft      =   825
   ClientTop       =   450
   ClientWidth     =   10545
   BeginProperty Font 
      name            =   "MS Sans Serif"
      charset         =   0
      weight          =   700
      size            =   8.25
      underline       =   0   'False
      italic          =   0   'False
      strikethrough   =   0   'False
   EndProperty
   Height          =   8775
   Left            =   765
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8370
   ScaleWidth      =   10545
   ShowInTaskbar   =   0   'False
   Top             =   105
   Width           =   10665
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5280
      TabIndex        =   58
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3480
      TabIndex        =   57
      Top             =   7800
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Comments"
      Height          =   855
      Left            =   120
      TabIndex        =   55
      Top             =   6840
      Width           =   10215
      Begin VB.TextBox txtComments 
         Height          =   495
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   56
         Top             =   240
         Width           =   9735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Water / Oil Base Mud Data"
      Height          =   3495
      Left            =   120
      TabIndex        =   1
      Top             =   3240
      Width           =   10215
      Begin TabDlg.SSTab sstMudData 
         Height          =   3135
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   9735
         _version        =   65536
         _extentx        =   17171
         _extenty        =   5530
         _stockprops     =   15
         caption         =   "Water Base Mud"
         BeginProperty font {FB8F0823-0164-101B-84ED-08002B2EC713} 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         tabsperrow      =   2
         tab             =   0
         taborientation  =   0
         tabs            =   2
         style           =   0
         tabmaxwidth     =   0
         tabheight       =   520
         tabcaption(0)   =   "Water Base Mud"
         tab(0).controlcount=   18
         tab(0).controlenabled=   -1  'True
         tab(0).control(0)=   "Label13"
         tab(0).control(1)=   "Label14"
         tab(0).control(2)=   "Label15"
         tab(0).control(3)=   "Label16"
         tab(0).control(4)=   "Label17"
         tab(0).control(5)=   "Label18"
         tab(0).control(6)=   "Label19"
         tab(0).control(7)=   "Label20"
         tab(0).control(8)=   "Label21"
         tab(0).control(9)=   "txtMudKCLpc"
         tab(0).control(10)=   "txtMudSalinity"
         tab(0).control(11)=   "txtMudChlorides"
         tab(0).control(12)=   "txtMudNaCLEquiv"
         tab(0).control(13)=   "txtMudBaritepc"
         tab(0).control(14)=   "txtEstimatedRmf"
         tab(0).control(15)=   "txtRmf"
         tab(0).control(16)=   "txtRm"
         tab(0).control(17)=   "txtRmc"
         tabcaption(1)   =   "Oil Base Mud"
         tab(1).controlcount=   10
         tab(1).controlenabled=   0   'False
         tab(1).control(0)=   "Label22"
         tab(1).control(1)=   "Label23"
         tab(1).control(2)=   "Label24"
         tab(1).control(3)=   "Label25"
         tab(1).control(4)=   "Label26"
         tab(1).control(5)=   "txtElectricalStability"
         tab(1).control(6)=   "txtHotMudWeight"
         tab(1).control(7)=   "txtEsterWaterRatio"
         tab(1).control(8)=   "txtWaterPhaseSalinity"
         tab(1).control(9)=   "txtWaterPhaseCaCL2"
         Begin VB.TextBox txtWaterPhaseCaCL2 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -68160
            TabIndex        =   53
            Top             =   1320
            Width           =   2535
         End
         Begin VB.TextBox txtWaterPhaseSalinity 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -68160
            TabIndex        =   51
            Top             =   720
            Width           =   2535
         End
         Begin VB.TextBox txtEsterWaterRatio 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -73200
            TabIndex        =   49
            Top             =   1920
            Width           =   2535
         End
         Begin VB.TextBox txtHotMudWeight 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -73200
            TabIndex        =   48
            Top             =   720
            Width           =   2535
         End
         Begin VB.TextBox txtElectricalStability 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   -73200
            TabIndex        =   45
            Top             =   1320
            Width           =   2535
         End
         Begin VB.TextBox txtRmc 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   6840
            TabIndex        =   43
            Top             =   2040
            Width           =   2535
         End
         Begin VB.TextBox txtRm 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   6840
            TabIndex        =   41
            Top             =   1560
            Width           =   2535
         End
         Begin VB.TextBox txtRmf 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   6840
            TabIndex        =   39
            Top             =   1080
            Width           =   2535
         End
         Begin VB.TextBox txtEstimatedRmf 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1800
            TabIndex        =   37
            Top             =   2520
            Width           =   2535
         End
         Begin VB.TextBox txtMudBaritepc 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   6840
            TabIndex        =   35
            Top             =   600
            Width           =   2535
         End
         Begin VB.TextBox txtMudNaCLEquiv 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1800
            TabIndex        =   33
            Top             =   2040
            Width           =   2535
         End
         Begin VB.TextBox txtMudChlorides 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1800
            TabIndex        =   31
            Top             =   1560
            Width           =   2535
         End
         Begin VB.TextBox txtMudSalinity 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1800
            TabIndex        =   29
            Top             =   1080
            Width           =   2535
         End
         Begin VB.TextBox txtMudKCLpc 
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1800
            TabIndex        =   27
            Top             =   600
            Width           =   2535
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Phase CaCl2"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -69960
            TabIndex        =   54
            Top             =   1440
            Width           =   1695
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Phase Salinity"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -69960
            TabIndex        =   52
            Top             =   840
            Width           =   1695
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            Caption         =   "Ester Water Ratio"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -74640
            TabIndex        =   50
            Top             =   2040
            Width           =   1335
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            Caption         =   "Electrical Stability"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -74640
            TabIndex        =   47
            Top             =   1440
            Width           =   1335
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            Caption         =   "Hot Mud Weight"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   -74640
            TabIndex        =   46
            Top             =   720
            Width           =   1335
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            Caption         =   "Filtrate Rmc"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   5400
            TabIndex        =   44
            Top             =   2160
            Width           =   1335
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            Caption         =   "Filtrate Rm"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   5400
            TabIndex        =   42
            Top             =   1680
            Width           =   1335
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "Filtrate Rmf"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   5400
            TabIndex        =   40
            Top             =   1200
            Width           =   1335
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            Caption         =   "Estimated Rmf"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   38
            Top             =   2640
            Width           =   1335
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Barite %"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   5400
            TabIndex        =   36
            Top             =   720
            Width           =   1335
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud NaCl Equiv."
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   34
            Top             =   2160
            Width           =   1335
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Chlorides"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   32
            Top             =   1680
            Width           =   1335
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud Salinity"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   30
            Top             =   1200
            Width           =   1335
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Caption         =   "Mud KCL %"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   1
               weight          =   400
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   28
            Top             =   720
            Width           =   1335
         End
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "General Mud Data"
      Height          =   3135
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   10215
      Begin VB.TextBox txtCirculationTime 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   25
         Top             =   2160
         Width           =   2535
      End
      Begin VB.TextBox txtDateTimeCircStopped 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   23
         Top             =   1680
         Width           =   2535
      End
      Begin VB.TextBox txtMudFrom 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   21
         Top             =   1200
         Width           =   2535
      End
      Begin VB.TextBox MudSolidsPC 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   19
         Top             =   2640
         Width           =   2535
      End
      Begin VB.TextBox txtMudYP 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   17
         Top             =   2160
         Width           =   2535
      End
      Begin VB.TextBox txtMudPV 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   15
         Top             =   1680
         Width           =   2535
      End
      Begin VB.TextBox txtMudpH 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   13
         Top             =   1200
         Width           =   2535
      End
      Begin VB.TextBox txtMudFluidLoss 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   11
         Top             =   720
         Width           =   2535
      End
      Begin VB.TextBox txtMudWeight 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   9
         Top             =   2640
         Width           =   2535
      End
      Begin VB.TextBox txtMudViscosity 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   7
         Top             =   240
         Width           =   2535
      End
      Begin VB.TextBox txtMudName 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   5
         Top             =   720
         Width           =   2535
      End
      Begin VB.TextBox txtDateMudCheck 
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   3
         Top             =   240
         Width           =   2535
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Circulation Time"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   2280
         Width           =   1815
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Date / Time Circ Stopped"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   1800
         Width           =   1815
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Taken From"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   22
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Solids %"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   20
         Top             =   2760
         Width           =   1335
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud YP"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   18
         Top             =   2280
         Width           =   1335
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud PV"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   16
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud pH"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   14
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Fluid Loss"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   12
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Weight"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   10
         Top             =   2760
         Width           =   1335
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Viscosity"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5640
         TabIndex        =   8
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Mud Type"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   6
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Date Mud Check"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   4
         Top             =   360
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmWLMudData"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Private Sub Label26_Click()

End Sub


