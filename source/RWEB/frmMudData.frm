VERSION 5.00
Begin VB.Form frmMudData 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Mud Data"
   ClientHeight    =   7005
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11145
   Icon            =   "frmMudData.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtYieldPoint 
      Height          =   315
      Left            =   5610
      TabIndex        =   50
      Top             =   540
      Width           =   1000
   End
   Begin VB.Frame fraMudType 
      Height          =   435
      Left            =   6510
      TabIndex        =   47
      Top             =   60
      Width           =   2355
      Begin VB.OptionButton optMudType 
         Caption         =   "Water Base"
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   49
         Top             =   150
         Width           =   1185
      End
      Begin VB.OptionButton optMudType 
         Caption         =   "Oil Base"
         Height          =   225
         Index           =   0
         Left            =   1320
         TabIndex        =   48
         Top             =   150
         Width           =   945
      End
   End
   Begin VB.TextBox txtFL_HPHT 
      Height          =   315
      Left            =   5610
      TabIndex        =   46
      Top             =   1200
      Width           =   1000
   End
   Begin VB.TextBox txtFL_API 
      Height          =   315
      Left            =   5610
      TabIndex        =   45
      Top             =   870
      Width           =   1000
   End
   Begin VB.TextBox txtLCM 
      Height          =   315
      Left            =   1980
      TabIndex        =   44
      Top             =   1530
      Width           =   1000
   End
   Begin VB.TextBox txtMudWeight 
      Height          =   315
      Left            =   1980
      TabIndex        =   43
      Top             =   540
      Width           =   1000
   End
   Begin VB.TextBox txtCorr_Solids_pc 
      Height          =   315
      Left            =   5610
      TabIndex        =   42
      Top             =   1530
      Width           =   1000
   End
   Begin VB.TextBox txtFViscosity 
      Height          =   315
      Left            =   1980
      TabIndex        =   41
      Top             =   870
      Width           =   1000
   End
   Begin VB.TextBox txtMudName 
      Height          =   315
      Left            =   1980
      ScrollBars      =   2  'Vertical
      TabIndex        =   40
      Top             =   150
      Width           =   3360
   End
   Begin VB.TextBox txtPViscosity 
      Height          =   315
      Left            =   1980
      TabIndex        =   39
      Top             =   1200
      Width           =   1000
   End
   Begin VB.PictureBox picMudWater 
      Height          =   1005
      Left            =   120
      ScaleHeight     =   945
      ScaleWidth      =   8745
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   1950
      Width           =   8805
      Begin VB.TextBox txtWater_pc 
         Height          =   315
         Left            =   4650
         TabIndex        =   29
         Top             =   660
         Width           =   1000
      End
      Begin VB.TextBox txtOil_pc 
         Height          =   315
         Left            =   4650
         TabIndex        =   28
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtPH 
         Height          =   315
         Left            =   1860
         TabIndex        =   27
         Top             =   0
         Width           =   1000
      End
      Begin VB.TextBox txtRmf_Temp 
         Height          =   315
         Left            =   7710
         TabIndex        =   26
         Top             =   0
         Width           =   1000
      End
      Begin VB.TextBox txtRmf 
         Height          =   315
         Left            =   6630
         TabIndex        =   25
         Top             =   0
         Width           =   1000
      End
      Begin VB.TextBox txtChlorides 
         Height          =   315
         Left            =   1860
         TabIndex        =   24
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtKCL_pc 
         Height          =   315
         Left            =   1860
         TabIndex        =   23
         Top             =   660
         Width           =   1000
      End
      Begin VB.TextBox txtHGS_pc 
         Height          =   315
         Left            =   4650
         TabIndex        =   22
         Top             =   0
         Width           =   1000
      End
      Begin VB.TextBox txtRm 
         Height          =   315
         Left            =   6630
         TabIndex        =   21
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtRm_Temp 
         Height          =   315
         Left            =   7710
         TabIndex        =   20
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtRmc_Temp 
         Height          =   315
         Left            =   7710
         TabIndex        =   19
         Top             =   660
         Width           =   1000
      End
      Begin VB.TextBox txtRmc 
         Height          =   315
         Left            =   6630
         TabIndex        =   18
         Top             =   660
         Width           =   1000
      End
      Begin VB.Label lblWater_pc 
         Alignment       =   1  'Right Justify
         Caption         =   "Water (x)"
         Height          =   255
         Left            =   2790
         TabIndex        =   38
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label lblOil_pc 
         Alignment       =   1  'Right Justify
         Caption         =   "Oil (x)"
         Height          =   255
         Left            =   2790
         TabIndex        =   37
         Top             =   390
         Width           =   1815
      End
      Begin VB.Label lblPH 
         Alignment       =   1  'Right Justify
         Caption         =   "pH"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         Top             =   60
         Width           =   1575
      End
      Begin VB.Label lblRmf 
         Alignment       =   1  'Right Justify
         Caption         =   "Rmf (x)"
         Height          =   255
         Left            =   5190
         TabIndex        =   35
         Top             =   60
         Width           =   1395
      End
      Begin VB.Label lblChlorides 
         Alignment       =   1  'Right Justify
         Caption         =   "Chlorides (x)"
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   390
         Width           =   1575
      End
      Begin VB.Label lblKCL_pc 
         Alignment       =   1  'Right Justify
         Caption         =   "KCL (x)"
         Height          =   255
         Left            =   390
         TabIndex        =   33
         Top             =   720
         Width           =   1425
      End
      Begin VB.Label lblHGS_pc 
         Alignment       =   1  'Right Justify
         Caption         =   "High Gravity Solids (x)"
         Height          =   255
         Left            =   2790
         TabIndex        =   32
         Top             =   60
         Width           =   1815
      End
      Begin VB.Label lblRm 
         Alignment       =   1  'Right Justify
         Caption         =   "Rm (x)"
         Height          =   255
         Left            =   5190
         TabIndex        =   31
         Top             =   390
         Width           =   1395
      End
      Begin VB.Label lblRmc 
         Alignment       =   1  'Right Justify
         Caption         =   "Rmc (x)"
         Height          =   255
         Left            =   5190
         TabIndex        =   30
         Top             =   720
         Width           =   1395
      End
   End
   Begin VB.PictureBox picMudOil 
      Height          =   1005
      Left            =   120
      ScaleHeight     =   945
      ScaleWidth      =   8745
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   2550
      Width           =   8805
      Begin VB.TextBox txtCaCl2 
         Height          =   315
         Left            =   4650
         TabIndex        =   8
         Top             =   0
         Width           =   1000
      End
      Begin VB.TextBox txtEsterWaterRatio 
         Height          =   315
         Left            =   1860
         TabIndex        =   7
         Top             =   660
         Width           =   1000
      End
      Begin VB.TextBox txtWaterPhaseSal 
         Height          =   315
         Left            =   1860
         TabIndex        =   6
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtElectricalStability 
         Height          =   315
         Left            =   1860
         TabIndex        =   5
         Top             =   0
         Width           =   1000
      End
      Begin VB.TextBox txtHotMudWeight 
         Height          =   315
         Left            =   4650
         TabIndex        =   4
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtNaCl 
         Height          =   315
         Left            =   7710
         TabIndex        =   3
         Top             =   660
         Width           =   1000
      End
      Begin VB.TextBox txtLime 
         Height          =   315
         Left            =   7710
         TabIndex        =   2
         Top             =   330
         Width           =   1000
      End
      Begin VB.TextBox txtAlkalinity 
         Height          =   315
         Left            =   7710
         TabIndex        =   1
         Top             =   0
         Width           =   1000
      End
      Begin VB.Label lblCaCl2 
         Alignment       =   1  'Right Justify
         Caption         =   "CaCl2 (x)"
         Height          =   255
         Left            =   2790
         TabIndex        =   16
         Top             =   60
         Width           =   1815
      End
      Begin VB.Label lblEsterWaterRatio 
         Alignment       =   1  'Right Justify
         Caption         =   "Ester Water Ratio"
         Height          =   255
         Left            =   390
         TabIndex        =   15
         Top             =   720
         Width           =   1425
      End
      Begin VB.Label lblWaterPhaseSal 
         Alignment       =   1  'Right Justify
         Caption         =   "Water Phase Sal (x)"
         Height          =   255
         Left            =   -30
         TabIndex        =   14
         Top             =   390
         Width           =   1845
      End
      Begin VB.Label lblElectricalStability 
         Alignment       =   1  'Right Justify
         Caption         =   "Electrical Stability (x)"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   60
         Width           =   1575
      End
      Begin VB.Label lblHotMudWeight 
         Alignment       =   1  'Right Justify
         Caption         =   "Hot Mud Weight (x)"
         Height          =   255
         Left            =   2790
         TabIndex        =   12
         Top             =   390
         Width           =   1815
      End
      Begin VB.Label lblNaCl 
         Alignment       =   1  'Right Justify
         Caption         =   "NaCl (x)"
         Height          =   255
         Left            =   5850
         TabIndex        =   11
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label lblLime 
         Alignment       =   1  'Right Justify
         Caption         =   "Lime (x)"
         Height          =   255
         Left            =   5850
         TabIndex        =   10
         Top             =   390
         Width           =   1815
      End
      Begin VB.Label lblAlkalinity 
         Alignment       =   1  'Right Justify
         Caption         =   "Alkalinity (x)"
         Height          =   255
         Left            =   5850
         TabIndex        =   9
         Top             =   60
         Width           =   1815
      End
   End
   Begin VB.Label lblRm_Temp 
      Alignment       =   2  'Center
      Caption         =   "Temp (x)"
      Height          =   225
      Left            =   7830
      TabIndex        =   61
      Top             =   1710
      Width           =   975
   End
   Begin VB.Label lblFL_HPHT 
      Alignment       =   1  'Right Justify
      Caption         =   "Fluid Loss HPHT (x)"
      Height          =   255
      Left            =   3420
      TabIndex        =   60
      Top             =   1260
      Width           =   2145
   End
   Begin VB.Label lblFL_API 
      Alignment       =   1  'Right Justify
      Caption         =   "Fluid Loss API (x)"
      Height          =   255
      Left            =   3420
      TabIndex        =   59
      Top             =   930
      Width           =   2145
   End
   Begin VB.Label lblLCM 
      Alignment       =   1  'Right Justify
      Caption         =   "LCM (x)"
      Height          =   255
      Left            =   300
      TabIndex        =   58
      Top             =   1590
      Width           =   1635
   End
   Begin VB.Label lblMudWeight 
      Alignment       =   1  'Right Justify
      Caption         =   "Mud Weight (x)"
      Height          =   255
      Left            =   180
      TabIndex        =   57
      Top             =   600
      Width           =   1755
   End
   Begin VB.Label lblCorr_Solids_pc 
      Alignment       =   1  'Right Justify
      Caption         =   "Corrected Solids (x)"
      Height          =   255
      Left            =   3720
      TabIndex        =   56
      Top             =   1590
      Width           =   1845
   End
   Begin VB.Label lblFViscosity 
      Alignment       =   1  'Right Justify
      Caption         =   "Funnel Viscosity (x)"
      Height          =   255
      Left            =   60
      TabIndex        =   55
      Top             =   930
      Width           =   1875
   End
   Begin VB.Label Label16 
      Alignment       =   1  'Right Justify
      Caption         =   "Mud Type"
      Height          =   255
      Left            =   5580
      TabIndex        =   54
      Top             =   210
      Width           =   855
   End
   Begin VB.Label Label17 
      Alignment       =   1  'Right Justify
      Caption         =   "Mud Name"
      Height          =   255
      Left            =   990
      TabIndex        =   53
      Top             =   210
      Width           =   945
   End
   Begin VB.Label lblPViscosity 
      Alignment       =   1  'Right Justify
      Caption         =   "Plastic Viscosity (x)"
      Height          =   255
      Left            =   60
      TabIndex        =   52
      Top             =   1260
      Width           =   1875
   End
   Begin VB.Label lblYieldPoint 
      Alignment       =   1  'Right Justify
      Caption         =   "Yield Point (x)"
      Height          =   255
      Left            =   3420
      TabIndex        =   51
      Top             =   600
      Width           =   2145
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      Index           =   0
      X1              =   120
      X2              =   6600
      Y1              =   1890
      Y2              =   1890
   End
End
Attribute VB_Name = "frmMudData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
   FontFormControls Me
   
End Sub
