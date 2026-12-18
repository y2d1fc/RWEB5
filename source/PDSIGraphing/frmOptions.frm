VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmOptions 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Options"
   ClientHeight    =   6465
   ClientLeft      =   2565
   ClientTop       =   1500
   ClientWidth     =   9735
   Icon            =   "frmOptions.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6465
   ScaleWidth      =   9735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picOptions 
      Height          =   5160
      Index           =   3
      Left            =   120
      ScaleHeight     =   5100
      ScaleWidth      =   9405
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   450
      Width           =   9465
      Begin VB.Frame fraSample4 
         Height          =   5085
         Left            =   60
         TabIndex        =   2
         Top             =   -15
         Width           =   9345
         Begin MSComctlLib.ListView lvwSeries 
            Height          =   1515
            Left            =   90
            TabIndex        =   3
            Top             =   3450
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   2672
            LabelEdit       =   1
            LabelWrap       =   0   'False
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            Appearance      =   1
            NumItems        =   0
         End
         Begin VB.TextBox txtShiftPressure 
            Height          =   315
            Left            =   7440
            TabIndex        =   43
            Text            =   "0"
            Top             =   4470
            Width           =   810
         End
         Begin VB.TextBox txtShiftDepth 
            Height          =   315
            Left            =   5100
            TabIndex        =   41
            Text            =   "0"
            Top             =   4470
            Width           =   810
         End
         Begin VB.TextBox txtSeriesLabel 
            Height          =   315
            Left            =   4590
            MaxLength       =   50
            TabIndex        =   6
            Top             =   210
            Width           =   4740
         End
         Begin VB.CheckBox chkSeriesVisible 
            Caption         =   "Visible"
            Height          =   345
            Left            =   4050
            TabIndex        =   7
            Top             =   540
            Width           =   1065
         End
         Begin VB.ListBox lstSeries 
            Enabled         =   0   'False
            Height          =   3900
            IntegralHeight  =   0   'False
            Left            =   90
            TabIndex        =   4
            Top             =   210
            Visible         =   0   'False
            Width           =   1965
         End
         Begin VB.Frame fraSeriesMultiScale 
            Caption         =   "Multi X Scale"
            Height          =   705
            Left            =   4050
            TabIndex        =   35
            Top             =   3600
            Width           =   5295
            Begin VB.CheckBox chkXScaleReverse 
               Caption         =   "Reverse Values"
               Height          =   285
               Left            =   3180
               TabIndex        =   39
               Top             =   270
               Width           =   1485
            End
            Begin VB.TextBox txtXScaleMin 
               Height          =   315
               Left            =   630
               TabIndex        =   36
               Text            =   "1"
               Top             =   240
               Width           =   810
            End
            Begin VB.TextBox txtXScaleMax 
               Height          =   315
               Left            =   2070
               TabIndex        =   38
               Text            =   "1"
               Top             =   240
               Width           =   810
            End
            Begin VB.Label lblXScaleMin 
               AutoSize        =   -1  'True
               Caption         =   "Min"
               Height          =   195
               Left            =   120
               TabIndex        =   111
               Top             =   300
               Width           =   255
            End
            Begin VB.Label lblXScaleMax 
               AutoSize        =   -1  'True
               Caption         =   "Max"
               Height          =   195
               Left            =   1560
               TabIndex        =   37
               Top             =   300
               Width           =   300
            End
         End
         Begin VB.Frame fraSeriesMarker 
            Caption         =   "Marker"
            Height          =   2685
            Left            =   4050
            TabIndex        =   8
            Top             =   900
            Width           =   2715
            Begin VB.CheckBox chkMarkerBackground 
               Caption         =   "Show Background"
               Height          =   285
               Left            =   390
               TabIndex        =   22
               Top             =   2310
               Width           =   1875
            End
            Begin VB.CommandButton btnMarkerBackColor 
               Caption         =   "..."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   2280
               TabIndex        =   21
               Top             =   1950
               Width           =   285
            End
            Begin VB.TextBox txtMarkerSize 
               Height          =   315
               Left            =   1320
               Locked          =   -1  'True
               TabIndex        =   15
               Text            =   "1"
               Top             =   1200
               Width           =   390
            End
            Begin VB.CommandButton btnMarkerColor 
               Caption         =   "..."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   2280
               TabIndex        =   13
               Top             =   870
               Width           =   285
            End
            Begin VB.OptionButton optSeriesMarker 
               Caption         =   "None"
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   9
               Top             =   210
               Width           =   1125
            End
            Begin VB.OptionButton optSeriesMarker 
               Caption         =   "Custom"
               Height          =   315
               Index           =   1
               Left            =   120
               TabIndex        =   10
               Top             =   510
               Width           =   1125
            End
            Begin MSComCtl2.UpDown updMarkerSize 
               Height          =   315
               Left            =   1710
               TabIndex        =   16
               Top             =   1200
               Width           =   255
               _ExtentX        =   450
               _ExtentY        =   556
               _Version        =   393216
               Value           =   1
               BuddyControl    =   "txtMarkerSize"
               BuddyDispid     =   196626
               OrigLeft        =   1320
               OrigTop         =   780
               OrigRight       =   1575
               OrigBottom      =   1095
               Min             =   1
               SyncBuddy       =   -1  'True
               BuddyProperty   =   65547
               Enabled         =   -1  'True
            End
            Begin MSComctlLib.ImageCombo cboMarkerStyle 
               Height          =   330
               Left            =   1320
               TabIndex        =   18
               Top             =   1560
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   582
               _Version        =   393216
               ForeColor       =   -2147483640
               BackColor       =   -2147483643
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               Caption         =   "Style"
               Height          =   195
               Left            =   390
               TabIndex        =   17
               Top             =   1620
               Width           =   345
            End
            Begin VB.Label lblMarkerBackColor 
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               Height          =   315
               Left            =   1320
               TabIndex        =   20
               Top             =   1920
               Width           =   1275
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "Background"
               Height          =   195
               Left            =   390
               TabIndex        =   19
               Top             =   1980
               Width           =   870
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               Caption         =   "Foreground"
               Height          =   195
               Left            =   390
               TabIndex        =   11
               Top             =   900
               Width           =   810
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "Size"
               Height          =   195
               Left            =   390
               TabIndex        =   14
               Top             =   1260
               Width           =   300
            End
            Begin VB.Label lblMarkerColor 
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               Height          =   315
               Left            =   1320
               TabIndex        =   12
               Top             =   840
               Width           =   1275
            End
         End
         Begin VB.Frame fraSeriesLine 
            Caption         =   "Line"
            Height          =   1995
            Left            =   6870
            TabIndex        =   23
            Top             =   900
            Width           =   2475
            Begin VB.OptionButton optSeriesLine 
               Caption         =   "Custom"
               Height          =   315
               Index           =   1
               Left            =   120
               TabIndex        =   25
               Top             =   510
               Width           =   1125
            End
            Begin VB.OptionButton optSeriesLine 
               Caption         =   "None"
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   24
               Top             =   210
               Width           =   1125
            End
            Begin VB.CommandButton btnLineColor 
               Caption         =   "..."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   2040
               TabIndex        =   28
               Top             =   870
               Width           =   285
            End
            Begin VB.TextBox txtSize 
               Height          =   315
               Left            =   1080
               Locked          =   -1  'True
               TabIndex        =   30
               Text            =   "1"
               Top             =   1200
               Width           =   390
            End
            Begin MSComCtl2.UpDown updLineSize 
               Height          =   315
               Left            =   1455
               TabIndex        =   31
               Top             =   1200
               Width           =   255
               _ExtentX        =   450
               _ExtentY        =   556
               _Version        =   393216
               Value           =   1
               BuddyControl    =   "txtSize"
               BuddyDispid     =   196640
               OrigLeft        =   1320
               OrigTop         =   780
               OrigRight       =   1575
               OrigBottom      =   1095
               Max             =   5
               Min             =   1
               SyncBuddy       =   -1  'True
               BuddyProperty   =   65547
               Enabled         =   -1  'True
            End
            Begin MSComctlLib.ImageCombo cboLineStyle 
               Height          =   330
               Left            =   1080
               TabIndex        =   33
               Top             =   1560
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   582
               _Version        =   393216
               ForeColor       =   -2147483640
               BackColor       =   -2147483643
            End
            Begin VB.Label lblLineColor 
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               Height          =   315
               Left            =   1080
               TabIndex        =   27
               Top             =   840
               Width           =   1275
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "Size"
               Height          =   195
               Left            =   390
               TabIndex        =   29
               Top             =   1260
               Width           =   300
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "Colour"
               Height          =   195
               Left            =   390
               TabIndex        =   26
               Top             =   900
               Width           =   450
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "Style"
               Height          =   195
               Left            =   390
               TabIndex        =   32
               Top             =   1620
               Width           =   345
            End
         End
         Begin VB.CheckBox chkMoveable 
            Caption         =   "Moveable"
            Enabled         =   0   'False
            Height          =   345
            Left            =   6870
            TabIndex        =   34
            Top             =   3210
            Visible         =   0   'False
            Width           =   1065
         End
         Begin MSComctlLib.ImageList imgLineStyle 
            Left            =   5910
            Top             =   3930
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin MSComctlLib.ImageList imgMarkerStyle 
            Left            =   6540
            Top             =   3930
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin VB.Label lblShiftPressure 
            AutoSize        =   -1  'True
            Caption         =   "Shift Pressure"
            Height          =   195
            Left            =   6300
            TabIndex        =   42
            Top             =   4530
            Width           =   975
         End
         Begin VB.Label lblShiftDepth 
            AutoSize        =   -1  'True
            Caption         =   "Shift Depth"
            Height          =   195
            Left            =   4200
            TabIndex        =   40
            Top             =   4530
            Width           =   795
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Name"
            Height          =   195
            Left            =   4020
            TabIndex        =   5
            Top             =   270
            Width           =   420
         End
      End
   End
   Begin VB.PictureBox picOptions 
      Height          =   5430
      Index           =   5
      Left            =   120
      ScaleHeight     =   5370
      ScaleWidth      =   7485
      TabIndex        =   44
      TabStop         =   0   'False
      Top             =   450
      Width           =   7545
      Begin VB.Frame fraSample6 
         Height          =   5355
         Left            =   90
         TabIndex        =   45
         Top             =   -45
         Width           =   7425
         Begin VB.Frame fraGraphLabelAlignVt 
            Caption         =   "Vertical Alignment"
            Height          =   555
            Left            =   3990
            TabIndex        =   57
            Top             =   720
            Width           =   3375
            Begin VB.OptionButton optGraphLabelAlignVert 
               Caption         =   "Top"
               Height          =   285
               Index           =   0
               Left            =   150
               TabIndex        =   58
               Top             =   210
               Width           =   615
            End
            Begin VB.OptionButton optGraphLabelAlignVert 
               Caption         =   "Centre"
               Height          =   285
               Index           =   1
               Left            =   990
               TabIndex        =   59
               Top             =   210
               Width           =   825
            End
            Begin VB.OptionButton optGraphLabelAlignVert 
               Caption         =   "Bottom"
               Height          =   285
               Index           =   2
               Left            =   1950
               TabIndex        =   60
               Top             =   210
               Width           =   825
            End
         End
         Begin VB.Frame fraGraphLabelAlignHz 
            Caption         =   "Horizontal Alignment"
            Height          =   555
            Left            =   3990
            TabIndex        =   53
            Top             =   150
            Width           =   3375
            Begin VB.OptionButton optGraphLabelAlignHoriz 
               Caption         =   "Left"
               Height          =   285
               Index           =   0
               Left            =   150
               TabIndex        =   54
               Top             =   210
               Width           =   615
            End
            Begin VB.OptionButton optGraphLabelAlignHoriz 
               Caption         =   "Centre"
               Height          =   285
               Index           =   1
               Left            =   990
               TabIndex        =   55
               Top             =   210
               Width           =   825
            End
            Begin VB.OptionButton optGraphLabelAlignHoriz 
               Caption         =   "Right"
               Height          =   285
               Index           =   2
               Left            =   1950
               TabIndex        =   56
               Top             =   210
               Width           =   735
            End
         End
         Begin VB.Frame fraLabelText 
            Caption         =   "Label Text Options"
            Height          =   1305
            Left            =   150
            TabIndex        =   82
            Top             =   3960
            Width           =   7245
            Begin VB.CheckBox chkLabelText 
               Alignment       =   1  'Right Justify
               Caption         =   "View"
               Height          =   375
               Index           =   2
               Left            =   3090
               TabIndex        =   89
               Top             =   900
               Width           =   735
            End
            Begin VB.CheckBox chkLabelText 
               Alignment       =   1  'Right Justify
               Caption         =   "Author"
               Height          =   375
               Index           =   3
               Left            =   3990
               TabIndex        =   90
               Top             =   900
               Width           =   825
            End
            Begin VB.CheckBox chkLabelText 
               Alignment       =   1  'Right Justify
               Caption         =   "Created"
               Height          =   375
               Index           =   4
               Left            =   4980
               TabIndex        =   91
               Top             =   900
               Width           =   915
            End
            Begin VB.CheckBox chkLabelText 
               Alignment       =   1  'Right Justify
               Caption         =   "Modified"
               Height          =   375
               Index           =   5
               Left            =   6120
               TabIndex        =   92
               Top             =   900
               Width           =   945
            End
            Begin VB.CheckBox chkLabelText 
               Alignment       =   1  'Right Justify
               Caption         =   "Suite"
               Height          =   375
               Index           =   1
               Left            =   2190
               TabIndex        =   88
               Top             =   900
               Width           =   735
            End
            Begin VB.CheckBox chkLabelText 
               Alignment       =   1  'Right Justify
               Caption         =   "Well"
               Height          =   375
               Index           =   0
               Left            =   1320
               TabIndex        =   87
               Top             =   900
               Width           =   705
            End
            Begin VB.CommandButton btnGrapLabel_TextFont 
               Caption         =   "Font ..."
               Height          =   315
               Left            =   4290
               TabIndex        =   85
               Top             =   210
               Width           =   1095
            End
            Begin VB.TextBox txtGrapLabel_Text 
               Height          =   315
               Left            =   1380
               TabIndex        =   84
               Top             =   210
               Width           =   2805
            End
            Begin VB.CheckBox chkLabelText_UseAttributes 
               Alignment       =   1  'Right Justify
               Caption         =   "Build From Attributes"
               Height          =   375
               Left            =   120
               TabIndex        =   86
               Top             =   570
               Width           =   1785
            End
            Begin VB.Label Label35 
               Caption         =   "Label Text"
               Height          =   255
               Left            =   120
               TabIndex        =   83
               Top             =   270
               Width           =   1125
            End
         End
         Begin VB.Frame fraLabelSubTitle 
            Caption         =   "Subtitle Options"
            Height          =   1305
            Left            =   150
            TabIndex        =   71
            Top             =   2640
            Width           =   7245
            Begin VB.CheckBox chkLabelSubTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Modified"
               Height          =   375
               Index           =   5
               Left            =   6120
               TabIndex        =   81
               Top             =   900
               Width           =   945
            End
            Begin VB.CheckBox chkLabelSubTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Created"
               Height          =   375
               Index           =   4
               Left            =   4980
               TabIndex        =   80
               Top             =   900
               Width           =   915
            End
            Begin VB.CheckBox chkLabelSubTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Author"
               Height          =   375
               Index           =   3
               Left            =   3990
               TabIndex        =   79
               Top             =   900
               Width           =   825
            End
            Begin VB.CheckBox chkLabelSubTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "View"
               Height          =   375
               Index           =   2
               Left            =   3090
               TabIndex        =   78
               Top             =   900
               Width           =   735
            End
            Begin VB.CheckBox chkLabelSubTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Suite"
               Height          =   375
               Index           =   1
               Left            =   2190
               TabIndex        =   77
               Top             =   900
               Width           =   735
            End
            Begin VB.CheckBox chkLabelSubTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Well"
               Height          =   375
               Index           =   0
               Left            =   1320
               TabIndex        =   76
               Top             =   900
               Width           =   705
            End
            Begin VB.CommandButton btnGrapLabel_SubtitleFont 
               Caption         =   "Font ..."
               Height          =   315
               Left            =   4290
               TabIndex        =   74
               Top             =   210
               Width           =   1095
            End
            Begin VB.TextBox txtGrapLabel_SubTitle 
               Height          =   315
               Left            =   1380
               TabIndex        =   73
               Top             =   210
               Width           =   2805
            End
            Begin VB.CheckBox chkLabelSubTitle_UseAttributes 
               Alignment       =   1  'Right Justify
               Caption         =   "Build From Attributes"
               Height          =   375
               Left            =   120
               TabIndex        =   75
               Top             =   570
               Width           =   1785
            End
            Begin VB.Label Label34 
               Caption         =   "Subtitle Text"
               Height          =   255
               Left            =   120
               TabIndex        =   72
               Top             =   270
               Width           =   1125
            End
         End
         Begin VB.Frame fraLabelTitle 
            Caption         =   "Title Options"
            Height          =   1335
            Left            =   150
            TabIndex        =   61
            Top             =   1290
            Width           =   7245
            Begin VB.CheckBox chkLabelTitle_UseAttributes 
               Alignment       =   1  'Right Justify
               Caption         =   "Build From Attributes"
               Height          =   375
               Left            =   120
               TabIndex        =   202
               Top             =   600
               Width           =   1785
            End
            Begin VB.TextBox txtGrapLabel_Title 
               Height          =   315
               Left            =   1380
               TabIndex        =   63
               Top             =   240
               Width           =   2805
            End
            Begin VB.CommandButton btnGrapLabel_TitleFont 
               Caption         =   "Font ..."
               Height          =   315
               Left            =   4290
               TabIndex        =   64
               Top             =   240
               Width           =   1095
            End
            Begin VB.CheckBox chkLabelTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Modified"
               Height          =   375
               Index           =   5
               Left            =   6120
               TabIndex        =   70
               Top             =   930
               Width           =   945
            End
            Begin VB.CheckBox chkLabelTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Created"
               Height          =   375
               Index           =   4
               Left            =   4980
               TabIndex        =   69
               Top             =   930
               Width           =   915
            End
            Begin VB.CheckBox chkLabelTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Author"
               Height          =   375
               Index           =   3
               Left            =   3990
               TabIndex        =   68
               Top             =   930
               Width           =   825
            End
            Begin VB.CheckBox chkLabelTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "View"
               Height          =   375
               Index           =   2
               Left            =   3090
               TabIndex        =   67
               Top             =   930
               Width           =   735
            End
            Begin VB.CheckBox chkLabelTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Suite"
               Height          =   375
               Index           =   1
               Left            =   2190
               TabIndex        =   66
               Top             =   930
               Width           =   735
            End
            Begin VB.CheckBox chkLabelTitle 
               Alignment       =   1  'Right Justify
               Caption         =   "Well"
               Height          =   375
               Index           =   0
               Left            =   1320
               TabIndex        =   65
               Top             =   930
               Width           =   705
            End
            Begin VB.Label Label32 
               Caption         =   "Title Text"
               Height          =   255
               Left            =   120
               TabIndex        =   62
               Top             =   300
               Width           =   1125
            End
         End
         Begin VB.CommandButton btnGraphLabelBackColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3120
            TabIndex        =   49
            Top             =   570
            Width           =   285
         End
         Begin VB.CheckBox chkShowGraphLabel 
            Alignment       =   1  'Right Justify
            Caption         =   "Show Graph Label"
            Height          =   375
            Left            =   120
            TabIndex        =   46
            Top             =   150
            Width           =   1665
         End
         Begin VB.CommandButton btnGraphLabelBorderColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3120
            TabIndex        =   52
            Top             =   930
            Width           =   285
         End
         Begin VB.Label lblGraphLabelBackColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1590
            TabIndex        =   48
            Top             =   540
            Width           =   1845
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            Caption         =   "Background"
            Height          =   195
            Left            =   150
            TabIndex        =   47
            Top             =   600
            Width           =   870
         End
         Begin VB.Label lblGraphLabelBorderColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1590
            TabIndex        =   51
            Top             =   900
            Width           =   1845
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "Border"
            Height          =   195
            Left            =   150
            TabIndex        =   50
            Top             =   960
            Width           =   465
         End
      End
   End
   Begin VB.PictureBox picOptions 
      Height          =   4620
      Index           =   2
      Left            =   120
      ScaleHeight     =   4560
      ScaleWidth      =   6525
      TabIndex        =   112
      TabStop         =   0   'False
      Top             =   480
      Width           =   6585
      Begin VB.Frame fraSample3 
         Height          =   4395
         Left            =   180
         TabIndex        =   113
         Top             =   105
         Width           =   6195
         Begin VB.TextBox txtYAxisTitle 
            Height          =   315
            Left            =   1260
            TabIndex        =   115
            Top             =   210
            Width           =   2805
         End
         Begin VB.CommandButton btnYAxisTitleFont 
            Caption         =   "Font ..."
            Height          =   375
            Left            =   4230
            TabIndex        =   116
            Top             =   180
            Width           =   1095
         End
         Begin VB.CommandButton btnYAxisFont 
            Caption         =   "Scale Font ..."
            Height          =   255
            Left            =   1650
            TabIndex        =   136
            Top             =   2280
            Width           =   1485
         End
         Begin VB.CommandButton btnYAxisMinorGridlinesColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2610
            TabIndex        =   147
            Top             =   4020
            Width           =   285
         End
         Begin VB.CommandButton btnYAxisMajorGridlinesColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2610
            TabIndex        =   141
            Top             =   3240
            Width           =   285
         End
         Begin MSComctlLib.ImageList imgYAxisMinorGridlinesStyle 
            Left            =   5640
            Top             =   2100
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin MSComctlLib.ImageList imgYAxisMajorGridlinesStyle 
            Left            =   5160
            Top             =   1950
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin VB.CheckBox chkYAxisShowScale 
            Caption         =   "Show scale"
            Height          =   315
            Left            =   180
            TabIndex        =   135
            Top             =   2250
            Width           =   1215
         End
         Begin VB.CheckBox chkYAxisMinorGridlines 
            Caption         =   "Minor gridlines"
            Height          =   315
            Left            =   180
            TabIndex        =   144
            Top             =   3660
            Width           =   2115
         End
         Begin VB.CheckBox chkYAxisMajorGridlines 
            Caption         =   "Major gridlines"
            Height          =   315
            Left            =   180
            TabIndex        =   138
            Top             =   2880
            Width           =   2115
         End
         Begin VB.CheckBox chkYAxisReverse 
            Caption         =   "Values in reverse order"
            Height          =   315
            Left            =   180
            TabIndex        =   137
            Top             =   2520
            Width           =   2115
         End
         Begin VB.Frame fraYAxisMajorTick 
            Caption         =   "Major tick mark type"
            Height          =   795
            Left            =   2490
            TabIndex        =   125
            Top             =   570
            Width           =   2445
            Begin VB.OptionButton optYAxisMajorTick 
               Caption         =   "Cross"
               Height          =   195
               Index           =   3
               Left            =   1200
               TabIndex        =   129
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optYAxisMajorTick 
               Caption         =   "Outside"
               Height          =   195
               Index           =   2
               Left            =   1200
               TabIndex        =   128
               Top             =   240
               Width           =   855
            End
            Begin VB.OptionButton optYAxisMajorTick 
               Caption         =   "Inside"
               Height          =   195
               Index           =   1
               Left            =   120
               TabIndex        =   127
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optYAxisMajorTick 
               Caption         =   "None"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   126
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.Frame fraYAxisMinorTick 
            Caption         =   "Minor tick mark type"
            Height          =   795
            Left            =   2490
            TabIndex        =   130
            Top             =   1410
            Width           =   2445
            Begin VB.OptionButton optYAxisMinorTick 
               Caption         =   "Cross"
               Height          =   195
               Index           =   3
               Left            =   1200
               TabIndex        =   134
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optYAxisMinorTick 
               Caption         =   "Outside"
               Height          =   195
               Index           =   2
               Left            =   1200
               TabIndex        =   133
               Top             =   240
               Width           =   885
            End
            Begin VB.OptionButton optYAxisMinorTick 
               Caption         =   "Inside"
               Height          =   195
               Index           =   1
               Left            =   120
               TabIndex        =   132
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optYAxisMinorTick 
               Caption         =   "None"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   131
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.TextBox txtYMin 
            Height          =   315
            Left            =   1260
            TabIndex        =   118
            Top             =   570
            Width           =   855
         End
         Begin VB.TextBox txtYMax 
            Height          =   315
            Left            =   1260
            TabIndex        =   120
            Top             =   900
            Width           =   855
         End
         Begin VB.TextBox txtYUnit 
            Height          =   315
            Left            =   1260
            TabIndex        =   122
            Top             =   1230
            Width           =   855
         End
         Begin VB.TextBox txtYMinorUnit 
            Height          =   315
            Left            =   1260
            TabIndex        =   124
            Top             =   1560
            Width           =   855
         End
         Begin MSComctlLib.ImageCombo cboYAxisMajorGridlinesStyle 
            Height          =   330
            Left            =   3570
            TabIndex        =   143
            Top             =   3210
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   582
            _Version        =   393216
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
         End
         Begin MSComctlLib.ImageCombo cboYAxisMinorGridlinesStyle 
            Height          =   330
            Left            =   3570
            TabIndex        =   149
            Top             =   3990
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   582
            _Version        =   393216
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
         End
         Begin VB.Label Label10 
            Caption         =   "Y-Axis Title"
            Height          =   255
            Left            =   180
            TabIndex        =   114
            Top             =   270
            Width           =   975
         End
         Begin VB.Label lblYAxisMinorGridlinesColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1080
            TabIndex        =   146
            Top             =   3990
            Width           =   1845
         End
         Begin VB.Label lblYAxisMajorGridlinesColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1080
            TabIndex        =   140
            Top             =   3210
            Width           =   1845
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Style"
            Height          =   195
            Left            =   3120
            TabIndex        =   148
            Top             =   4050
            Width           =   345
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Colour"
            Height          =   195
            Left            =   450
            TabIndex        =   145
            Top             =   4050
            Width           =   450
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Style"
            Height          =   195
            Left            =   3120
            TabIndex        =   142
            Top             =   3270
            Width           =   345
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Colour"
            Height          =   195
            Left            =   450
            TabIndex        =   139
            Top             =   3270
            Width           =   450
         End
         Begin VB.Label Label5 
            Caption         =   "Min"
            Height          =   225
            Left            =   450
            TabIndex        =   117
            Top             =   630
            Width           =   1245
         End
         Begin VB.Label Label6 
            Caption         =   "Max"
            Height          =   225
            Left            =   450
            TabIndex        =   119
            Top             =   960
            Width           =   1245
         End
         Begin VB.Label Label7 
            Caption         =   "Unit"
            Height          =   225
            Left            =   450
            TabIndex        =   121
            Top             =   1290
            Width           =   1245
         End
         Begin VB.Label Label8 
            Caption         =   "Minor Unit"
            Height          =   225
            Left            =   450
            TabIndex        =   123
            Top             =   1620
            Width           =   1245
         End
      End
   End
   Begin VB.PictureBox picOptions 
      Height          =   3780
      Index           =   0
      Left            =   240
      ScaleHeight     =   3720
      ScaleWidth      =   5625
      TabIndex        =   150
      TabStop         =   0   'False
      Top             =   450
      Width           =   5685
      Begin VB.Frame fraSample1 
         Height          =   3285
         Left            =   240
         TabIndex        =   151
         Top             =   240
         Width           =   5325
         Begin VB.CheckBox chkInterceptDepth 
            Alignment       =   1  'Right Justify
            Caption         =   "Show Intercept Depth"
            Height          =   375
            Left            =   2100
            TabIndex        =   160
            Top             =   2010
            Width           =   1965
         End
         Begin VB.CheckBox chkIntercept 
            Alignment       =   1  'Right Justify
            Caption         =   "Show Intercepts"
            Height          =   375
            Left            =   120
            TabIndex        =   159
            Top             =   2010
            Width           =   1665
         End
         Begin VB.TextBox txtChartTitle 
            Height          =   315
            Left            =   1590
            TabIndex        =   153
            Top             =   300
            Width           =   2805
         End
         Begin VB.CommandButton btnChartTitle 
            Caption         =   "Font ..."
            Height          =   345
            Left            =   4560
            TabIndex        =   154
            Top             =   300
            Width           =   1095
         End
         Begin VB.CommandButton btnChartBackColr 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3120
            TabIndex        =   158
            Top             =   1350
            Width           =   285
         End
         Begin VB.CheckBox chkShowChartTitle 
            Alignment       =   1  'Right Justify
            Caption         =   "Show Chart Title"
            Height          =   375
            Left            =   120
            TabIndex        =   155
            Top             =   660
            Width           =   1665
         End
         Begin VB.Label Label11 
            Caption         =   "Chart Title"
            Height          =   315
            Left            =   150
            TabIndex        =   152
            Top             =   390
            Width           =   1125
         End
         Begin VB.Label lblChartBackColr 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1590
            TabIndex        =   157
            Top             =   1320
            Width           =   1845
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Chart Background"
            Height          =   195
            Left            =   150
            TabIndex        =   156
            Top             =   1380
            Width           =   1290
         End
      End
   End
   Begin VB.PictureBox picOptions 
      Height          =   4920
      Index           =   1
      Left            =   1080
      ScaleHeight     =   4860
      ScaleWidth      =   6315
      TabIndex        =   161
      TabStop         =   0   'False
      Top             =   480
      Width           =   6375
      Begin VB.Frame fraSample2 
         Height          =   4515
         Left            =   180
         TabIndex        =   162
         Top             =   120
         Width           =   5985
         Begin VB.TextBox txtXAxisTitle 
            Height          =   315
            Left            =   1260
            TabIndex        =   164
            Top             =   210
            Width           =   2805
         End
         Begin VB.CommandButton btnXAxisTitleFont 
            Caption         =   "Font ..."
            Height          =   375
            Left            =   4230
            TabIndex        =   165
            Top             =   180
            Width           =   1095
         End
         Begin VB.CommandButton btnXAxisFont 
            Caption         =   "Scale Font ..."
            Height          =   255
            Left            =   1650
            TabIndex        =   185
            Top             =   2280
            Width           =   1485
         End
         Begin VB.CommandButton btnXAxisMajorGridlinesColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2610
            TabIndex        =   189
            Top             =   3240
            Width           =   285
         End
         Begin VB.CommandButton btnXAxisMinorGridlinesColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2610
            TabIndex        =   194
            Top             =   4020
            Width           =   285
         End
         Begin MSComctlLib.ImageList imgXAxisMinorGridlinesStyle 
            Left            =   4470
            Top             =   3750
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin MSComctlLib.ImageList imgXAxisMajorGridlinesStyle 
            Left            =   3990
            Top             =   3750
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin VB.CheckBox chkXAxisMajorGridlines 
            Caption         =   "Major gridlines"
            Height          =   315
            Left            =   180
            TabIndex        =   186
            Top             =   2880
            Width           =   2115
         End
         Begin VB.CheckBox chkXAxisMinorGridlines 
            Caption         =   "Minor gridlines"
            Height          =   315
            Left            =   180
            TabIndex        =   191
            Top             =   3660
            Width           =   2115
         End
         Begin VB.CheckBox chkXAxisShowScale 
            Caption         =   "Show scale"
            Height          =   315
            Left            =   180
            TabIndex        =   184
            Top             =   2250
            Width           =   1125
         End
         Begin VB.Frame fraXAxisMinorTick 
            Caption         =   "Minor tick mark type"
            Height          =   795
            Left            =   2490
            TabIndex        =   179
            Top             =   1410
            Width           =   2445
            Begin VB.OptionButton optXAxisMinorTick 
               Caption         =   "Cross"
               Height          =   195
               Index           =   3
               Left            =   1200
               TabIndex        =   183
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optXAxisMinorTick 
               Caption         =   "Outside"
               Height          =   195
               Index           =   2
               Left            =   1200
               TabIndex        =   182
               Top             =   240
               Width           =   885
            End
            Begin VB.OptionButton optXAxisMinorTick 
               Caption         =   "Inside"
               Height          =   195
               Index           =   1
               Left            =   120
               TabIndex        =   181
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optXAxisMinorTick 
               Caption         =   "None"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   180
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.Frame fraXAxisMajorTick 
            Caption         =   "Major tick mark type"
            Height          =   795
            Left            =   2490
            TabIndex        =   174
            Top             =   570
            Width           =   2445
            Begin VB.OptionButton optXAxisMajorTick 
               Caption         =   "Cross"
               Height          =   195
               Index           =   3
               Left            =   1200
               TabIndex        =   178
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optXAxisMajorTick 
               Caption         =   "Outside"
               Height          =   195
               Index           =   2
               Left            =   1200
               TabIndex        =   177
               Top             =   240
               Width           =   855
            End
            Begin VB.OptionButton optXAxisMajorTick 
               Caption         =   "Inside"
               Height          =   195
               Index           =   1
               Left            =   120
               TabIndex        =   176
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optXAxisMajorTick 
               Caption         =   "None"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   175
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.TextBox txtXMinorUnit 
            Height          =   315
            Left            =   1260
            TabIndex        =   173
            Top             =   1560
            Width           =   855
         End
         Begin VB.TextBox txtXUnit 
            Height          =   315
            Left            =   1260
            TabIndex        =   171
            Top             =   1230
            Width           =   855
         End
         Begin VB.TextBox txtXMax 
            Height          =   315
            Left            =   1260
            TabIndex        =   169
            Top             =   900
            Width           =   855
         End
         Begin VB.TextBox txtXMin 
            Height          =   315
            Left            =   1260
            TabIndex        =   167
            Top             =   570
            Width           =   855
         End
         Begin MSComctlLib.ImageCombo cboXAxisMajorGridlinesStyle 
            Height          =   330
            Left            =   3570
            TabIndex        =   190
            Top             =   3210
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   582
            _Version        =   393216
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
         End
         Begin MSComctlLib.ImageCombo cboXAxisMinorGridlinesStyle 
            Height          =   330
            Left            =   3570
            TabIndex        =   196
            Top             =   3990
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   582
            _Version        =   393216
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
         End
         Begin VB.Label lblXAxisMajorGridlinesColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1080
            TabIndex        =   188
            Top             =   3210
            Width           =   1845
         End
         Begin VB.Label lblXAxisMinorGridlinesColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1080
            TabIndex        =   193
            Top             =   3990
            Width           =   1845
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Colour"
            Height          =   195
            Left            =   450
            TabIndex        =   187
            Top             =   3270
            Width           =   450
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Style"
            Height          =   195
            Left            =   3120
            TabIndex        =   200
            Top             =   3270
            Width           =   345
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Colour"
            Height          =   195
            Left            =   450
            TabIndex        =   192
            Top             =   4050
            Width           =   450
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Style"
            Height          =   195
            Left            =   3120
            TabIndex        =   195
            Top             =   4050
            Width           =   345
         End
         Begin VB.Label lblXAxisTitle 
            Caption         =   "X-Axis Title"
            Height          =   255
            Left            =   180
            TabIndex        =   163
            Top             =   270
            Width           =   975
         End
         Begin VB.Label lblXMinorUnit 
            Caption         =   "Minor Unit"
            Height          =   315
            Left            =   450
            TabIndex        =   172
            Top             =   1620
            Width           =   1245
         End
         Begin VB.Label lblXUnit 
            Caption         =   "Unit"
            Height          =   315
            Left            =   450
            TabIndex        =   170
            Top             =   1290
            Width           =   1245
         End
         Begin VB.Label lblXMax 
            Caption         =   "Max"
            Height          =   315
            Left            =   450
            TabIndex        =   168
            Top             =   960
            Width           =   1245
         End
         Begin VB.Label lblXMin 
            Caption         =   "Min"
            Height          =   315
            Left            =   450
            TabIndex        =   166
            Top             =   630
            Width           =   1245
         End
      End
   End
   Begin VB.PictureBox picOptions 
      Height          =   3780
      Index           =   4
      Left            =   360
      ScaleHeight     =   3720
      ScaleWidth      =   5625
      TabIndex        =   93
      TabStop         =   0   'False
      Top             =   630
      Width           =   5685
      Begin VB.Frame fraSample5 
         Height          =   3465
         Left            =   180
         TabIndex        =   94
         Top             =   165
         Width           =   5325
         Begin VB.Frame fraLegendAlignHz 
            Caption         =   "Horizontal Alignment"
            Height          =   555
            Left            =   150
            TabIndex        =   103
            Top             =   2100
            Width           =   4545
            Begin VB.OptionButton optLegendAlignHoriz 
               Caption         =   "Right"
               Height          =   285
               Index           =   2
               Left            =   1950
               TabIndex        =   106
               Top             =   210
               Width           =   735
            End
            Begin VB.OptionButton optLegendAlignHoriz 
               Caption         =   "Centre"
               Height          =   285
               Index           =   1
               Left            =   990
               TabIndex        =   105
               Top             =   210
               Width           =   825
            End
            Begin VB.OptionButton optLegendAlignHoriz 
               Caption         =   "Left"
               Height          =   285
               Index           =   0
               Left            =   150
               TabIndex        =   104
               Top             =   210
               Width           =   615
            End
         End
         Begin VB.Frame fraLegendAlignVt 
            Caption         =   "Vertical Alignment"
            Height          =   555
            Left            =   150
            TabIndex        =   107
            Top             =   2670
            Width           =   4545
            Begin VB.OptionButton optLegendAlignVert 
               Caption         =   "Bottom"
               Height          =   285
               Index           =   2
               Left            =   1950
               TabIndex        =   110
               Top             =   210
               Width           =   825
            End
            Begin VB.OptionButton optLegendAlignVert 
               Caption         =   "Centre"
               Height          =   285
               Index           =   1
               Left            =   990
               TabIndex        =   109
               Top             =   210
               Width           =   825
            End
            Begin VB.OptionButton optLegendAlignVert 
               Caption         =   "Top"
               Height          =   285
               Index           =   0
               Left            =   150
               TabIndex        =   108
               Top             =   210
               Width           =   615
            End
         End
         Begin VB.CommandButton btnLegendBorderColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3120
            TabIndex        =   102
            Top             =   1710
            Width           =   285
         End
         Begin VB.CheckBox chkShowLegend 
            Alignment       =   1  'Right Justify
            Caption         =   "Show Legend"
            Height          =   375
            Left            =   120
            TabIndex        =   95
            Top             =   210
            Width           =   1665
         End
         Begin VB.CommandButton btnLegendBackColor 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3120
            TabIndex        =   99
            Top             =   1350
            Width           =   285
         End
         Begin VB.CommandButton btnLegendFont 
            Caption         =   "Font ..."
            Height          =   375
            Left            =   150
            TabIndex        =   96
            Top             =   660
            Width           =   1095
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "Border"
            Height          =   195
            Left            =   150
            TabIndex        =   100
            Top             =   1740
            Width           =   465
         End
         Begin VB.Label lblLegendBorderColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1590
            TabIndex        =   101
            Top             =   1680
            Width           =   1845
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "Background"
            Height          =   195
            Left            =   150
            TabIndex        =   97
            Top             =   1380
            Width           =   870
         End
         Begin VB.Label lblLegendBackColor 
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   1590
            TabIndex        =   98
            Top             =   1320
            Width           =   1845
         End
      End
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   2970
      TabIndex        =   199
      Top             =   5985
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1770
      TabIndex        =   198
      Top             =   5985
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   540
      TabIndex        =   197
      Top             =   5985
      Width           =   1095
   End
   Begin MSComctlLib.TabStrip tbsOptions 
      Height          =   5775
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   9555
      _ExtentX        =   16854
      _ExtentY        =   10186
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   6
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "General"
            Key             =   "tabGeneral"
            Object.ToolTipText     =   "Set General Options"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "X Axis"
            Key             =   "tabXAxis"
            Object.ToolTipText     =   "Set Options for X Axis"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Y Axis"
            Key             =   "tabYAxis"
            Object.ToolTipText     =   "Set Options for Y Axis"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Series"
            Key             =   "tabSeries"
            Object.ToolTipText     =   "Set Options for Series"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Legend"
            Key             =   "tabLegend"
            Object.ToolTipText     =   "Set Options for Legend"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Graph Label"
            Key             =   "tabGraphLabel"
            Object.ToolTipText     =   "Set Options for Graph Label"
            ImageVarType    =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   600
      Top             =   5250
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      Enabled         =   0   'False
      Height          =   525
      Left            =   900
      ScaleHeight     =   465
      ScaleWidth      =   1485
      TabIndex        =   201
      Top             =   5190
      Visible         =   0   'False
      Width           =   1545
   End
End
Attribute VB_Name = "frmOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Modification
'
'ER-20140923 . Control updMarkerSize , property Max , dari 5 dirubah jadi 10
'              agar Form Slot Layout dapat menggunakan menu Chart Property
Public oCtrl As PDSIGraph
Attribute oCtrl.VB_VarHelpID = -1

Dim oXAxisFont As CFont
Dim oYAxisFont As CFont
Dim oChartLabel As CFont
Dim oXAxisLabelFont As CFont
Dim oYAxisLabelFont As CFont
Dim oLegendFont As CFont

Dim oGraphLabel_TitleFont As CFont
Dim oGraphLabel_SubTitleFont As CFont
Dim oGraphLabel_TextFont As CFont

Dim oCtrlSeries As CSeriesCol
Dim m_curSeries As Long
Dim m_curSeriesIdx As Long


Public Sub ShowSeriesOptions(ByVal szSeriesID As String)
   tbsOptions.Tabs(4).Selected = True
   
   'InitalSeries
   If szSeriesID <> "" Then
      lvwSeries.ListItems(szSeriesID).Selected = True
      lvwSeries.ListItems(szSeriesID).EnsureVisible '= True
      Call lvwSeries_ItemClick(lvwSeries.ListItems(szSeriesID))
   End If
   Show vbModal
End Sub

Public Sub ShowChartLabelOptions()
   tbsOptions.Tabs(6).Selected = True
   Show vbModal
End Sub

Public Sub ShowLegendOptions()
   tbsOptions.Tabs(5).Selected = True
   Show vbModal
End Sub

Public Sub ShowOptions()
   Show vbModal
End Sub


Private Sub ApplyChanges()
Dim oSeries As CSeries
Dim oTmpSeries As CSeries
Dim lSeries As Long
Dim oPoint As CSeriesPoint
Dim bFound As Boolean
Dim oFoundPoint As CSeriesPoint

   oCtrl.ChartBackColor = lblChartBackColr.BackColor
   
   With oCtrl.ChartLabel
      .Caption = txtChartTitle.Text
      .Visible = (chkShowChartTitle.Value = vbChecked)
      
      With .Font
         .FontName = oChartLabel.FontName
         .Bold = oChartLabel.Bold
         .Italic = oChartLabel.Italic
         .Size = oChartLabel.Size
         .Strikethru = oChartLabel.Strikethru
         .Underline = oChartLabel.Underline
         .Color = oChartLabel.Color
      End With
   End With
   
   'Legend
   '-------
   With oCtrl.GraphLegend
      .Visible = (chkShowLegend.Value = vbChecked)
      .BackColor = lblLegendBackColor.BackColor
      .BorderColor = lblLegendBorderColor.BackColor
   
      With .Font
         .FontName = oLegendFont.FontName
         .Bold = oLegendFont.Bold
         .Italic = oLegendFont.Italic
         .Size = oLegendFont.Size
         .Strikethru = oLegendFont.Strikethru
         .Underline = oLegendFont.Underline
         .Color = oLegendFont.Color
      End With
   
      If optLegendAlignHoriz(0).Value Then
         .HAlign = hAlignLeft
         .OffsetX = 0
      ElseIf optLegendAlignHoriz(1).Value Then
         .HAlign = hAlignCenter
         .OffsetX = 0
      ElseIf optLegendAlignHoriz(2).Value Then
         .HAlign = hAlignRight
         .OffsetX = 0
      End If
      
      If optLegendAlignVert(0).Value Then
         .VAlign = vAlignTop
         .OffsetY = 0
      ElseIf optLegendAlignVert(1).Value Then
         .VAlign = vAlignCenter
         .OffsetY = 0
      ElseIf optLegendAlignVert(2).Value Then
         .VAlign = vAlignBottom
         .OffsetY = 0
      End If
   End With
   
   'Graph Label
   '------------
   With oCtrl.GraphText
      .Visible = (chkShowGraphLabel.Value = vbChecked)
      .BackColor = lblGraphLabelBackColor.BackColor
      .BorderColor = lblGraphLabelBorderColor.BackColor
      
      If optGraphLabelAlignHoriz(0).Value Then
         .HAlign = hAlignLeft
         .OffsetX = 0
      ElseIf optGraphLabelAlignHoriz(1).Value Then
         .HAlign = hAlignCenter
         .OffsetX = 0
      ElseIf optGraphLabelAlignHoriz(2).Value Then
         .HAlign = hAlignRight
         .OffsetX = 0
      End If
      
      If optGraphLabelAlignVert(0).Value Then
         .VAlign = vAlignTop
         .OffsetY = 0
      ElseIf optGraphLabelAlignVert(1).Value Then
         .VAlign = vAlignCenter
         .OffsetY = 0
      ElseIf optGraphLabelAlignVert(2).Value Then
         .VAlign = vAlignBottom
         .OffsetY = 0
      End If
   
      With .TitleFont
         .FontName = oGraphLabel_TitleFont.FontName
         .Bold = oGraphLabel_TitleFont.Bold
         .Italic = oGraphLabel_TitleFont.Italic
         .Size = oGraphLabel_TitleFont.Size
         .Strikethru = oGraphLabel_TitleFont.Strikethru
         .Underline = oGraphLabel_TitleFont.Underline
         .Color = oGraphLabel_TitleFont.Color
      End With
   
      .Title = txtGrapLabel_Title.Text
   
      .TitleMask = tmNothing
      If chkLabelTitle_UseAttributes.Value = vbUnchecked Then
         .TitleMask = .TitleMask Or tmUser
      End If
      
      If chkLabelTitle(0).Value = vbChecked Then .TitleMask = .TitleMask Or tmWellName
      If chkLabelTitle(1).Value = vbChecked Then .TitleMask = .TitleMask Or tmSuite
      If chkLabelTitle(2).Value = vbChecked Then .TitleMask = .TitleMask Or tmView
      If chkLabelTitle(3).Value = vbChecked Then .TitleMask = .TitleMask Or tmAuthor
      If chkLabelTitle(4).Value = vbChecked Then .TitleMask = .TitleMask Or tmCreated
      If chkLabelTitle(5).Value = vbChecked Then .TitleMask = .TitleMask Or tmModified
      
      With .SubTitleFont
         .FontName = oGraphLabel_SubTitleFont.FontName
         .Bold = oGraphLabel_SubTitleFont.Bold
         .Italic = oGraphLabel_SubTitleFont.Italic
         .Size = oGraphLabel_SubTitleFont.Size
         .Strikethru = oGraphLabel_SubTitleFont.Strikethru
         .Underline = oGraphLabel_SubTitleFont.Underline
         .Color = oGraphLabel_SubTitleFont.Color
      End With
   
      .SubTitle = txtGrapLabel_SubTitle.Text
   
      .SubTitleMask = tmNothing
      If chkLabelSubTitle_UseAttributes.Value = vbUnchecked Then
         .SubTitleMask = .SubTitleMask Or tmUser
      End If
      
      If chkLabelSubTitle(0).Value = vbChecked Then .SubTitleMask = .SubTitleMask Or tmWellName
      If chkLabelSubTitle(1).Value = vbChecked Then .SubTitleMask = .SubTitleMask Or tmSuite
      If chkLabelSubTitle(2).Value = vbChecked Then .SubTitleMask = .SubTitleMask Or tmView
      If chkLabelSubTitle(3).Value = vbChecked Then .SubTitleMask = .SubTitleMask Or tmAuthor
      If chkLabelSubTitle(4).Value = vbChecked Then .SubTitleMask = .SubTitleMask Or tmCreated
      If chkLabelSubTitle(5).Value = vbChecked Then .SubTitleMask = .SubTitleMask Or tmModified
   
      With .TextFont
         .FontName = oGraphLabel_TextFont.FontName
         .Bold = oGraphLabel_TextFont.Bold
         .Italic = oGraphLabel_TextFont.Italic
         .Size = oGraphLabel_TextFont.Size
         .Strikethru = oGraphLabel_TextFont.Strikethru
         .Underline = oGraphLabel_TextFont.Underline
         .Color = oGraphLabel_TextFont.Color
      End With
      
      .Text = txtGrapLabel_Text.Text
   
      .TextMask = tmNothing
      If chkLabelText_UseAttributes.Value = vbUnchecked Then
         .TextMask = .TextMask Or tmUser
      End If
      
      If chkLabelText(0).Value = vbChecked Then .TextMask = .TextMask Or tmWellName
      If chkLabelText(1).Value = vbChecked Then .TextMask = .TextMask Or tmSuite
      If chkLabelText(2).Value = vbChecked Then .TextMask = .TextMask Or tmView
      If chkLabelText(3).Value = vbChecked Then .TextMask = .TextMask Or tmAuthor
      If chkLabelText(4).Value = vbChecked Then .TextMask = .TextMask Or tmCreated
      If chkLabelText(5).Value = vbChecked Then .TextMask = .TextMask Or tmModified
   
'      .Text = ""
'      If chkLabelText(0).Value = vbChecked Then
'         .Text = .Text & vbCr & oCtrl.Text_WellPath
'      End If
'      If chkLabelText(1).Value = vbChecked Then
'         .Text = .Text & vbCr & oCtrl.Text_Suite
'      End If
'      If chkLabelText(2).Value = vbChecked Then
'         .Text = .Text & vbCr & oCtrl.Text_ViewTitle
'      End If
'      If chkLabelText(3).Value = vbChecked Then
'         .Text = .Text & vbCr & oCtrl.Text_Author
'      End If
'      If chkLabelText(4).Value = vbChecked Then
'         .Text = .Text & vbCr & oCtrl.Text_Created
'      End If
'      If chkLabelText(5).Value = vbChecked Then
'         .Text = .Text & vbCr & oCtrl.Text_Modified
'      End If
'      .Text = Mid$(.Text, 2)
   
'      .Title = ""
'      If chkLabelTitle(0).Value = vbChecked Then
'         .Title = .Title & vbCr & oCtrl.Text_WellPath
'      End If
'      If chkLabelTitle(1).Value = vbChecked Then
'         .Title = .Title & vbCr & oCtrl.Text_Suite
'      End If
'      If chkLabelTitle(2).Value = vbChecked Then
'         .Title = .Title & vbCr & oCtrl.Text_ViewTitle
'      End If
'      If chkLabelTitle(3).Value = vbChecked Then
'         .Title = .Title & vbCr & oCtrl.Text_Author
'      End If
'      If chkLabelTitle(4).Value = vbChecked Then
'         .Title = .Title & vbCr & oCtrl.Text_Created
'      End If
'      If chkLabelTitle(5).Value = vbChecked Then
'         .Title = .Title & vbCr & oCtrl.Text_Modified
'      End If
'      .Title = Mid$(.Title, 2)
'
'      .SubTitle = ""
'      If chkLabelSubTitle(0).Value = vbChecked Then
'         .SubTitle = .SubTitle & vbCr & oCtrl.Text_WellPath
'      End If
'      If chkLabelSubTitle(1).Value = vbChecked Then
'         .SubTitle = .SubTitle & vbCr & oCtrl.Text_Suite
'      End If
'      If chkLabelSubTitle(2).Value = vbChecked Then
'         .SubTitle = .SubTitle & vbCr & oCtrl.Text_ViewTitle
'      End If
'      If chkLabelSubTitle(3).Value = vbChecked Then
'         .SubTitle = .SubTitle & vbCr & oCtrl.Text_Author
'      End If
'      If chkLabelSubTitle(4).Value = vbChecked Then
'         .SubTitle = .SubTitle & vbCr & oCtrl.Text_Created
'      End If
'      If chkLabelSubTitle(5).Value = vbChecked Then
'         .SubTitle = .SubTitle & vbCr & oCtrl.Text_Modified
'      End If
'      .SubTitle = Mid$(.SubTitle, 2)
   
   End With
   
   
   'Intercepts
   oCtrl.ShowInterceptPoint = (chkIntercept.Value = vbChecked)
   oCtrl.ShowInterceptDepth = (chkInterceptDepth.Value = vbChecked)
   
   
   oCtrl.XAxisLabel.Caption = txtXAxisTitle.Text
   
   oCtrl.XAxisLabel.Font.FontName = oXAxisLabelFont.FontName
   oCtrl.XAxisLabel.Font.Bold = oXAxisLabelFont.Bold
   oCtrl.XAxisLabel.Font.Italic = oXAxisLabelFont.Italic
   oCtrl.XAxisLabel.Font.Size = oXAxisLabelFont.Size
   oCtrl.XAxisLabel.Font.Strikethru = oXAxisLabelFont.Strikethru
   oCtrl.XAxisLabel.Font.Underline = oXAxisLabelFont.Underline
   oCtrl.XAxisLabel.Font.Color = oXAxisLabelFont.Color
   
   oCtrl.YAxisLabel.Caption = txtYAxisTitle.Text
   
   oCtrl.YAxisLabel.Font.FontName = oYAxisLabelFont.FontName
   oCtrl.YAxisLabel.Font.Bold = oYAxisLabelFont.Bold
   oCtrl.YAxisLabel.Font.Italic = oYAxisLabelFont.Italic
   oCtrl.YAxisLabel.Font.Size = oYAxisLabelFont.Size
   oCtrl.YAxisLabel.Font.Strikethru = oYAxisLabelFont.Strikethru
   oCtrl.YAxisLabel.Font.Underline = oYAxisLabelFont.Underline
   oCtrl.YAxisLabel.Font.Color = oYAxisLabelFont.Color
   
   'X Axis
   '-------
   oCtrl.XAxis.Min = txtXMin.Text
   oCtrl.XAxis.Max = txtXMax.Text
   oCtrl.XAxis.Unit = txtXUnit.Text
   oCtrl.XAxis.MinorUnit = txtXMinorUnit.Text
   
   oCtrl.XAxis.ShowScale = (chkXAxisShowScale.Value = vbChecked)
   
   If optXAxisMajorTick(0).Value = True Then
      oCtrl.XAxis.AxisTickMark = tmNone
   ElseIf optXAxisMajorTick(1).Value = True Then
      oCtrl.XAxis.AxisTickMark = tmInside
   ElseIf optXAxisMajorTick(2).Value = True Then
      oCtrl.XAxis.AxisTickMark = tmOutside
   ElseIf optXAxisMajorTick(3).Value = True Then
      oCtrl.XAxis.AxisTickMark = tmCross
   End If
   
   If optXAxisMinorTick(0).Value = True Then
      oCtrl.XAxis.MinorAxisTickMark = tmNone
   ElseIf optXAxisMinorTick(1).Value = True Then
      oCtrl.XAxis.MinorAxisTickMark = tmInside
   ElseIf optXAxisMinorTick(2).Value = True Then
      oCtrl.XAxis.MinorAxisTickMark = tmOutside
   ElseIf optXAxisMinorTick(3).Value = True Then
      oCtrl.XAxis.MinorAxisTickMark = tmCross
   End If
   
   oCtrl.XAxis.ShowGridlines = (chkXAxisMajorGridlines = vbChecked)
   oCtrl.XAxis.ShowMinorGridlines = (chkXAxisMinorGridlines = vbChecked)
   
   oCtrl.XAxis.AxisColor = lblXAxisMajorGridlinesColor.BackColor 'Val(Mid$(cboXAxisMajorGridlinesColor.SelectedItem.Key, 2))
   oCtrl.XAxis.MinorAxisColor = lblXAxisMinorGridlinesColor.BackColor 'Val(Mid$(cboXAxisMinorGridlinesColor.SelectedItem.Key, 2))

   oCtrl.XAxis.AxisLineStyle = Val(Mid$(cboXAxisMajorGridlinesStyle.SelectedItem.Key, 2)) 'vbDash
   oCtrl.XAxis.MinorAxisLineStyle = Val(Mid$(cboXAxisMinorGridlinesStyle.SelectedItem.Key, 2)) 'vbDot
   
   oCtrl.XAxis.Font.FontName = oXAxisFont.FontName
   oCtrl.XAxis.Font.Bold = oXAxisFont.Bold
   oCtrl.XAxis.Font.Italic = oXAxisFont.Italic
   oCtrl.XAxis.Font.Size = oXAxisFont.Size
   oCtrl.XAxis.Font.Strikethru = oXAxisFont.Strikethru
   oCtrl.XAxis.Font.Underline = oXAxisFont.Underline
   oCtrl.XAxis.Font.Color = oXAxisFont.Color
   
   
   'Y Axis
   '-------
   oCtrl.YAxis.Min = txtYMin.Text
   oCtrl.YAxis.Max = txtYMax.Text
   oCtrl.YAxis.Unit = txtYUnit.Text
   oCtrl.YAxis.MinorUnit = txtYMinorUnit.Text

   oCtrl.YAxis.Reverse = (chkYAxisReverse.Value = vbChecked)
   oCtrl.YAxis.ShowScale = (chkYAxisShowScale.Value = vbChecked)
   
   If optYAxisMajorTick(0).Value = True Then
      oCtrl.YAxis.AxisTickMark = tmNone
   ElseIf optYAxisMajorTick(1).Value = True Then
      oCtrl.YAxis.AxisTickMark = tmInside
   ElseIf optYAxisMajorTick(2).Value = True Then
      oCtrl.YAxis.AxisTickMark = tmOutside
   ElseIf optYAxisMajorTick(3).Value = True Then
      oCtrl.YAxis.AxisTickMark = tmCross
   End If
   
   If optYAxisMinorTick(0).Value = True Then
      oCtrl.YAxis.MinorAxisTickMark = tmNone
   ElseIf optYAxisMinorTick(1).Value = True Then
      oCtrl.YAxis.MinorAxisTickMark = tmInside
   ElseIf optYAxisMinorTick(2).Value = True Then
      oCtrl.YAxis.MinorAxisTickMark = tmOutside
   ElseIf optYAxisMinorTick(3).Value = True Then
      oCtrl.YAxis.MinorAxisTickMark = tmCross
   End If

   oCtrl.YAxis.ShowGridlines = (chkYAxisMajorGridlines = vbChecked)
   oCtrl.YAxis.ShowMinorGridlines = (chkYAxisMinorGridlines = vbChecked)
   
   oCtrl.YAxis.AxisColor = lblYAxisMajorGridlinesColor.BackColor ''Val(Mid$(cboYAxisMajorGridlinesColor.SelectedItem.Key, 2))
   oCtrl.YAxis.MinorAxisColor = lblYAxisMinorGridlinesColor.BackColor

   oCtrl.YAxis.AxisLineStyle = Val(Mid$(cboYAxisMajorGridlinesStyle.SelectedItem.Key, 2)) 'vbDash
   oCtrl.YAxis.MinorAxisLineStyle = Val(Mid$(cboYAxisMinorGridlinesStyle.SelectedItem.Key, 2)) 'vbDot
   
   oCtrl.YAxis.Font.FontName = oYAxisFont.FontName
   oCtrl.YAxis.Font.Bold = oYAxisFont.Bold
   oCtrl.YAxis.Font.Italic = oYAxisFont.Italic
   oCtrl.YAxis.Font.Size = oYAxisFont.Size
   oCtrl.YAxis.Font.Strikethru = oYAxisFont.Strikethru
   oCtrl.YAxis.Font.Underline = oYAxisFont.Underline
   oCtrl.YAxis.Font.Color = oYAxisFont.Color
   
   'Series
   '-------
   If m_curSeries > 0 Then
      StoreSeries m_curSeries
   End If
   
   
   For lSeries = 1 To oCtrlSeries.Count
      Set oTmpSeries = oCtrlSeries(lSeries)
      Set oSeries = oCtrl.Series(lSeries)
      
      With oTmpSeries
         oSeries.DataLabelContents = .DataLabelContents
         oSeries.DataLabelFont.Bold = .DataLabelFont.Bold
         oSeries.DataLabelFont.Color = .DataLabelFont.Color
         oSeries.DataLabelFont.FontName = .DataLabelFont.FontName
         oSeries.DataLabelFont.Italic = .DataLabelFont.Italic
         oSeries.DataLabelFont.Size = .DataLabelFont.Size
         oSeries.DataLabelFont.Strikethru = .DataLabelFont.Strikethru
         oSeries.DataLabelFont.Underline = .DataLabelFont.Underline
         oSeries.DataLabelHorizontalPos = .DataLabelHorizontalPos
         oSeries.DataLabelVerticalPos = .DataLabelVerticalPos
         oSeries.LineColor = .LineColor
         oSeries.LineSize = .LineSize
         oSeries.LineStyle = .LineStyle
         oSeries.Locked = .Locked
         oSeries.MarkerBorder = .MarkerBorder
         oSeries.MarkerBorderColor = .MarkerBorderColor
         oSeries.ScaleMaxX = .ScaleMaxX
         oSeries.ScaleMinX = .ScaleMinX
         oSeries.ScaleXReverse = .ScaleXReverse
         oSeries.SeriesLabel = .SeriesLabel
         oSeries.SeriesShape = .SeriesShape
         oSeries.SeriesShapeColor = .SeriesShapeColor
         oSeries.SeriesShapeSize = .SeriesShapeSize
         oSeries.ShowDataLabel = .ShowDataLabel
         oSeries.ShowInLegend = .ShowInLegend
         oSeries.ShowLine = .ShowLine
         oSeries.ShowMarkers = .ShowMarkers
         oSeries.ShowTrendline = .ShowTrendline
         oSeries.TrendlineColor = .TrendlineColor
         oSeries.TrendlineLabel = .TrendlineLabel
         oSeries.TrendlineSize = .TrendlineSize
         oSeries.TrendLineStyle = .TrendLineStyle
         oSeries.Visible = .Visible
         
         If oSeries.CanShift Then
            oSeries.ShiftDepth = .ShiftDepth
            oSeries.ShiftPressure = .ShiftPressure
         End If
      End With
   Next

'Loop through Selected Series
For Each oPoint In oCtrl.SelectedPointsSeries.SeriesPoints
   bFound = False
   Set oFoundPoint = Nothing
   
   For Each oSeries In oCtrl.Series
   
      On Error Resume Next
      Set oFoundPoint = oSeries.SeriesPoints(oPoint.Key)
      If Not (oFoundPoint Is Nothing) Then
         oPoint.X = oFoundPoint.X + oSeries.ShiftPressure
         oPoint.Y = oFoundPoint.Y + oSeries.ShiftDepth
         Exit For
      End If
   Next
Next

   If oCtrl.AllowSync Then
      If Not (oCtrl.SyncGraph Is Nothing) Then
         If TypeName(oCtrl.SyncGraph) = TypeName(oCtrl) Then
            
            With oCtrl.SyncGraph
               .ChartLabel.Visible = oCtrl.ChartLabel.Visible
               .ChartLabel.Font.FontName = oCtrl.ChartLabel.Font.FontName
               .ChartLabel.Font.Size = oCtrl.ChartLabel.Font.Size
               .ChartLabel.Font.Bold = oCtrl.ChartLabel.Font.Bold
               .ChartLabel.Font.Italic = oCtrl.ChartLabel.Font.Italic
               .ChartLabel.Font.Underline = oCtrl.ChartLabel.Font.Underline
               .ChartLabel.Font.Strikethru = oCtrl.ChartLabel.Font.Strikethru
               '.ChartLabel.Font.FontName = oCtrl.ChartLabel.Font.FontName
               'X Axis
'               .XAxis.ShowGridlines = oCtrl.XAxis.ShowGridlines
'               .XAxis.ShowMinorGridlines = oCtrl.XAxis.ShowMinorGridlines
'               .XAxis.MinorAxisColor = oCtrl.XAxis.MinorAxisColor
'               .XAxis.MinorAxisLineStyle = oCtrl.XAxis.MinorAxisLineStyle
'               .XAxis.MinorAxisTickMark = oCtrl.XAxis.MinorAxisTickMark
'
'               .XAxis.AxisColor = oCtrl.XAxis.AxisColor
'               .XAxis.AxisLineStyle = oCtrl.XAxis.AxisLineStyle
'               .XAxis.AxisTickMark = oCtrl.XAxis.AxisTickMark
'
'               .XAxis.Font.Bold = oCtrl.XAxis.Font.Bold
'               .XAxis.Font.Color = oCtrl.XAxis.Font.Color
'               .XAxis.Font.FontName = oCtrl.XAxis.Font.FontName
'               .XAxis.Font.Italic = oCtrl.XAxis.Font.Italic
'               .XAxis.Font.Size = oCtrl.XAxis.Font.Size
'               .XAxis.Font.Strikethru = oCtrl.XAxis.Font.Strikethru
'               .XAxis.Font.Underline = oCtrl.XAxis.Font.Underline
               
               'Y Axis
               .YAxis.Min = oCtrl.YAxis.Min
               .YAxis.Max = oCtrl.YAxis.Max
               .YAxis.Unit = oCtrl.YAxis.Unit
               .YAxis.MinorUnit = oCtrl.YAxis.MinorUnit
               
'               .YAxis.ShowGridlines = oCtrl.YAxis.ShowGridlines
'               .YAxis.ShowMinorGridlines = oCtrl.YAxis.ShowMinorGridlines
'               .YAxis.AxisColor = oCtrl.YAxis.AxisColor
'               .YAxis.AxisLineStyle = oCtrl.YAxis.AxisLineStyle
'               .YAxis.AxisTickMark = oCtrl.YAxis.AxisTickMark
'               .YAxis.MinorAxisColor = oCtrl.YAxis.MinorAxisColor
'               .YAxis.MinorAxisLineStyle = oCtrl.YAxis.MinorAxisLineStyle
'               .YAxis.MinorAxisTickMark = oCtrl.YAxis.MinorAxisTickMark
               .YAxis.Reverse = oCtrl.YAxis.Reverse
               
'               .YAxis.Font.Bold = oCtrl.YAxis.Font.Bold
'               .YAxis.Font.Color = oCtrl.YAxis.Font.Color
'               .YAxis.Font.FontName = oCtrl.YAxis.Font.FontName
'               .YAxis.Font.Italic = oCtrl.YAxis.Font.Italic
'               .YAxis.Font.Size = oCtrl.YAxis.Font.Size
'               .YAxis.Font.Strikethru = oCtrl.YAxis.Font.Strikethru
'               .YAxis.Font.Underline = oCtrl.YAxis.Font.Underline
               
               With .YAxisLabel
'                  .Caption = oCtrl.YAxisLabel.Caption
'                  '.Visible = oCtrl.YAxisLabel.Visible
'                  With .Font
'                     .Bold = oCtrl.YAxisLabel.Font.Bold
'                     .Color = oCtrl.YAxisLabel.Font.Color
'                     .FontName = oCtrl.YAxisLabel.Font.FontName
'                     .Italic = oCtrl.YAxisLabel.Font.Italic
'                     .Size = oCtrl.YAxisLabel.Font.Size
'                     .Strikethru = oCtrl.YAxisLabel.Font.Strikethru
'                     .Underline = oCtrl.YAxisLabel.Font.Underline
'                  End With
               End With
               
               With .XAxisLabel
'                  .Caption = oCtrl.XAxisLabel.Caption ' sPlotItemName(0) ' "CGR"
                  .Visible = oCtrl.XAxisLabel.Visible 'True
                  With .Font
                     .Bold = oCtrl.XAxisLabel.Font.Bold
                     .Color = oCtrl.XAxisLabel.Font.Color
                     .FontName = oCtrl.XAxisLabel.Font.FontName
                     .Italic = oCtrl.XAxisLabel.Font.Italic
                     .Size = oCtrl.XAxisLabel.Font.Size
                     .Strikethru = oCtrl.XAxisLabel.Font.Strikethru
                     .Underline = oCtrl.XAxisLabel.Font.Underline
                  End With
               End With
               
'               .ChartBackColor = oCtrl.ChartBackColor
               
               '.Refresh
            End With
         
         End If
      End If
   End If
End Sub



Private Sub btnChartBackColr_Click()
   CommonDialog1.Color = lblChartBackColr.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblChartBackColr.BackColor = CommonDialog1.Color
End Sub

Private Sub btnChartTitle_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oChartLabel.FontName
      .FontBold = oChartLabel.Bold
      .FontItalic = oChartLabel.Italic
      .FontSize = oChartLabel.Size
      .FontStrikethru = oChartLabel.Strikethru
      .FontUnderline = oChartLabel.Underline
      .Color = oChartLabel.Color
      
      .ShowFont
      
      oChartLabel.FontName = .FontName
      oChartLabel.Bold = .FontBold
      oChartLabel.Italic = .FontItalic
      oChartLabel.Size = .FontSize
      oChartLabel.Strikethru = .FontStrikethru
      oChartLabel.Underline = .FontUnderline
      oChartLabel.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnGraphLabelBackColor_Click()
   CommonDialog1.Color = lblGraphLabelBackColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblGraphLabelBackColor.BackColor = CommonDialog1.Color
End Sub

Private Sub btnGraphLabelBorderColor_Click()
   CommonDialog1.Color = lblGraphLabelBorderColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblGraphLabelBorderColor.BackColor = CommonDialog1.Color
End Sub

Private Sub btnGrapLabel_SubtitleFont_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oGraphLabel_SubTitleFont.FontName
      .FontBold = oGraphLabel_SubTitleFont.Bold
      .FontItalic = oGraphLabel_SubTitleFont.Italic
      .FontSize = oGraphLabel_SubTitleFont.Size
      .FontStrikethru = oGraphLabel_SubTitleFont.Strikethru
      .FontUnderline = oGraphLabel_SubTitleFont.Underline
      .Color = oGraphLabel_SubTitleFont.Color
      
      .ShowFont
      
      oGraphLabel_SubTitleFont.FontName = .FontName
      oGraphLabel_SubTitleFont.Bold = .FontBold
      oGraphLabel_SubTitleFont.Italic = .FontItalic
      oGraphLabel_SubTitleFont.Size = .FontSize
      oGraphLabel_SubTitleFont.Strikethru = .FontStrikethru
      oGraphLabel_SubTitleFont.Underline = .FontUnderline
      oGraphLabel_SubTitleFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnGrapLabel_TextFont_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oGraphLabel_TextFont.FontName
      .FontBold = oGraphLabel_TextFont.Bold
      .FontItalic = oGraphLabel_TextFont.Italic
      .FontSize = oGraphLabel_TextFont.Size
      .FontStrikethru = oGraphLabel_TextFont.Strikethru
      .FontUnderline = oGraphLabel_TextFont.Underline
      .Color = oGraphLabel_TextFont.Color
      
      .ShowFont
      
      oGraphLabel_TextFont.FontName = .FontName
      oGraphLabel_TextFont.Bold = .FontBold
      oGraphLabel_TextFont.Italic = .FontItalic
      oGraphLabel_TextFont.Size = .FontSize
      oGraphLabel_TextFont.Strikethru = .FontStrikethru
      oGraphLabel_TextFont.Underline = .FontUnderline
      oGraphLabel_TextFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnGrapLabel_TitleFont_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oGraphLabel_TitleFont.FontName
      .FontBold = oGraphLabel_TitleFont.Bold
      .FontItalic = oGraphLabel_TitleFont.Italic
      .FontSize = oGraphLabel_TitleFont.Size
      .FontStrikethru = oGraphLabel_TitleFont.Strikethru
      .FontUnderline = oGraphLabel_TitleFont.Underline
      .Color = oGraphLabel_TitleFont.Color
      
      .ShowFont
      
      oGraphLabel_TitleFont.FontName = .FontName
      oGraphLabel_TitleFont.Bold = .FontBold
      oGraphLabel_TitleFont.Italic = .FontItalic
      oGraphLabel_TitleFont.Size = .FontSize
      oGraphLabel_TitleFont.Strikethru = .FontStrikethru
      oGraphLabel_TitleFont.Underline = .FontUnderline
      oGraphLabel_TitleFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnLegendBackColor_Click()
   CommonDialog1.Color = lblLegendBackColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblLegendBackColor.BackColor = CommonDialog1.Color
End Sub

Private Sub btnLegendBorderColor_Click()
   CommonDialog1.Color = lblLegendBorderColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblLegendBorderColor.BackColor = CommonDialog1.Color
End Sub

Private Sub btnLegendFont_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oLegendFont.FontName
      .FontBold = oLegendFont.Bold
      .FontItalic = oLegendFont.Italic
      .FontSize = oLegendFont.Size
      .FontStrikethru = oLegendFont.Strikethru
      .FontUnderline = oLegendFont.Underline
      .Color = oLegendFont.Color
      
      .ShowFont
      
      oLegendFont.FontName = .FontName
      oLegendFont.Bold = .FontBold
      oLegendFont.Italic = .FontItalic
      oLegendFont.Size = .FontSize
      oLegendFont.Strikethru = .FontStrikethru
      oLegendFont.Underline = .FontUnderline
      oLegendFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnLineColor_Click()
   CommonDialog1.Color = lblLineColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblLineColor.BackColor = CommonDialog1.Color

   SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
End Sub

Private Sub btnMarkerBackColor_Click()
   CommonDialog1.Color = lblMarkerBackColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblMarkerBackColor.BackColor = CommonDialog1.Color

   'SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
End Sub

Private Sub btnMarkerColor_Click()
   CommonDialog1.Color = lblMarkerColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblMarkerColor.BackColor = CommonDialog1.Color

   SetupMarkerStyleCombo imgMarkerStyle, cboMarkerStyle, Picture1, lblMarkerColor.BackColor, updMarkerSize.Value
End Sub

Private Sub btnXAxisFont_Click()
   
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oXAxisFont.FontName
      .FontBold = oXAxisFont.Bold
      .FontItalic = oXAxisFont.Italic
      .FontSize = oXAxisFont.Size
      .FontStrikethru = oXAxisFont.Strikethru
      .FontUnderline = oXAxisFont.Underline
      .Color = oXAxisFont.Color
      
      .ShowFont
      
      oXAxisFont.FontName = .FontName
      oXAxisFont.Bold = .FontBold
      oXAxisFont.Italic = .FontItalic
      oXAxisFont.Size = .FontSize
      oXAxisFont.Strikethru = .FontStrikethru
      oXAxisFont.Underline = .FontUnderline
      oXAxisFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnXAxisMajorGridlinesColor_Click()
   CommonDialog1.Color = lblXAxisMajorGridlinesColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit 'Or cdlCCFullOpen
   CommonDialog1.ShowColor
   lblXAxisMajorGridlinesColor.BackColor = CommonDialog1.Color

   SetupLineStyleCombo imgXAxisMajorGridlinesStyle, cboXAxisMajorGridlinesStyle, Picture1, lblXAxisMajorGridlinesColor.BackColor
End Sub

Private Sub btnXAxisMinorGridlinesColor_Click()
   CommonDialog1.Color = lblXAxisMinorGridlinesColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit 'Or cdlCCFullOpen
   CommonDialog1.ShowColor
   lblXAxisMinorGridlinesColor.BackColor = CommonDialog1.Color

   SetupLineStyleCombo imgXAxisMinorGridlinesStyle, cboXAxisMinorGridlinesStyle, Picture1, lblXAxisMinorGridlinesColor.BackColor
End Sub

Private Sub btnXAxisTitleFont_Click()
   
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oXAxisLabelFont.FontName
      .FontBold = oXAxisLabelFont.Bold
      .FontItalic = oXAxisLabelFont.Italic
      .FontSize = oXAxisLabelFont.Size
      .FontStrikethru = oXAxisLabelFont.Strikethru
      .FontUnderline = oXAxisLabelFont.Underline
      .Color = oXAxisLabelFont.Color
      
      .ShowFont
      
      oXAxisLabelFont.FontName = .FontName
      oXAxisLabelFont.Bold = .FontBold
      oXAxisLabelFont.Italic = .FontItalic
      oXAxisLabelFont.Size = .FontSize
      oXAxisLabelFont.Strikethru = .FontStrikethru
      oXAxisLabelFont.Underline = .FontUnderline
      oXAxisLabelFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub

Private Sub btnYAxisFont_Click()
   
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oYAxisFont.FontName
      .FontBold = oYAxisFont.Bold
      .FontItalic = oYAxisFont.Italic
      .FontSize = oYAxisFont.Size
      .FontStrikethru = oYAxisFont.Strikethru
      .FontUnderline = oYAxisFont.Underline
      .Color = oYAxisFont.Color
      
      .ShowFont
      
      oYAxisFont.FontName = .FontName
      oYAxisFont.Bold = .FontBold
      oYAxisFont.Italic = .FontItalic
      oYAxisFont.Size = .FontSize
      oYAxisFont.Strikethru = .FontStrikethru
      oYAxisFont.Underline = .FontUnderline
      oYAxisFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnYAxisMajorGridlinesColor_Click()
   CommonDialog1.Color = lblYAxisMajorGridlinesColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit 'Or cdlCCFullOpen
   CommonDialog1.ShowColor
   lblYAxisMajorGridlinesColor.BackColor = CommonDialog1.Color

   SetupLineStyleCombo imgYAxisMajorGridlinesStyle, cboYAxisMajorGridlinesStyle, Picture1, lblYAxisMajorGridlinesColor.BackColor
End Sub

Private Sub btnYAxisMinorGridlinesColor_Click()
   CommonDialog1.Color = lblYAxisMinorGridlinesColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblYAxisMinorGridlinesColor.BackColor = CommonDialog1.Color

   SetupLineStyleCombo imgYAxisMinorGridlinesStyle, cboYAxisMinorGridlinesStyle, Picture1, lblYAxisMinorGridlinesColor.BackColor
End Sub

Private Sub btnYAxisTitleFont_Click()
   
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oYAxisLabelFont.FontName
      .FontBold = oYAxisLabelFont.Bold
      .FontItalic = oYAxisLabelFont.Italic
      .FontSize = oYAxisLabelFont.Size
      .FontStrikethru = oYAxisLabelFont.Strikethru
      .FontUnderline = oYAxisLabelFont.Underline
      .Color = oYAxisLabelFont.Color
      
      .ShowFont
      
      oYAxisLabelFont.FontName = .FontName
      oYAxisLabelFont.Bold = .FontBold
      oYAxisLabelFont.Italic = .FontItalic
      oYAxisLabelFont.Size = .FontSize
      oYAxisLabelFont.Strikethru = .FontStrikethru
      oYAxisLabelFont.Underline = .FontUnderline
      oYAxisLabelFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub


Private Sub chkIntercept_Click()
   chkInterceptDepth.Enabled = IIf(chkIntercept.Value = vbChecked, True, False)
End Sub

Private Sub chkLabelSubTitle_UseAttributes_Click()
   chkLabelSubTitle(0).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
   chkLabelSubTitle(1).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
   chkLabelSubTitle(2).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
   chkLabelSubTitle(3).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
   chkLabelSubTitle(4).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
   chkLabelSubTitle(5).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
End Sub

Private Sub chkLabelText_UseAttributes_Click()
   chkLabelText(0).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
   chkLabelText(1).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
   chkLabelText(2).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
   chkLabelText(3).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
   chkLabelText(4).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
   chkLabelText(5).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
End Sub

Private Sub chkLabelTitle_UseAttributes_Click()
   chkLabelTitle(0).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
   chkLabelTitle(1).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
   chkLabelTitle(2).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
   chkLabelTitle(3).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
   chkLabelTitle(4).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
   chkLabelTitle(5).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
End Sub

Private Sub cmdApply_Click()
   ApplyChanges
   'oCtrl.ConfigChanged = True
   oCtrl.RaiseConfigChangeEvent
   oCtrl.Refresh
   
'MsgBox "AllowSync=" & oCtrl.AllowSync
   If oCtrl.AllowSync Then
'MsgBox "oCtrl.SyncGraph Is Nothing=" & (oCtrl.SyncGraph Is Nothing)
      If Not (oCtrl.SyncGraph Is Nothing) Then
'MsgBox "TypeName(oCtrl.SyncGraph)=" & TypeName(oCtrl.SyncGraph) & vbCrLf & "TypeName(oCtrl)=" & TypeName(oCtrl)
         If TypeName(oCtrl.SyncGraph) = TypeName(oCtrl) Then
'MsgBox "oCtrl.SyncGraph.Refresh"
            oCtrl.SyncGraph.Refresh
         End If
      End If
   End If

End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
   ApplyChanges
   oCtrl.Refresh
   If oCtrl.AllowSync Then
      If Not (oCtrl.SyncGraph Is Nothing) Then
         If TypeName(oCtrl.SyncGraph) = TypeName(oCtrl) Then
            oCtrl.SyncGraph.Refresh
         End If
      End If
   End If
   Unload Me
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim i As Integer
    'handle ctrl+tab to move to the next tab
    If Shift = vbCtrlMask And KeyCode = vbKeyTab Then
        i = tbsOptions.SelectedItem.Index
        If i = tbsOptions.Tabs.Count Then
            'last tab so we need to wrap to tab 1
            Set tbsOptions.SelectedItem = tbsOptions.Tabs(1)
        Else
            'increment the tab
            Set tbsOptions.SelectedItem = tbsOptions.Tabs(i + 1)
        End If
    End If
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim oSeries As CSeries
Dim oNewSeries As CSeries
Dim lSeries As Long
Dim oListItem As ListItem

   'center the form
   'Me.Move (Screen.Width - Me.Width) / 2, (Screen.Height - Me.Height) / 2
   
   With tbsOptions
      .ZOrder 1   'Position at rear
      For i = 0 To .Tabs.Count - 1
         picOptions(i).BorderStyle = vbBSNone
         
         picOptions(i).Move .ClientLeft, .ClientTop, .ClientWidth, .ClientHeight
         
         If i <> 0 Then
            picOptions(i).Visible = False
         End If
      Next
   End With
   
   With picOptions(0)
      fraSample1.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight - (Screen.TwipsPerPixelY * 1)
      fraSample2.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight - (Screen.TwipsPerPixelY * 1)
      fraSample3.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight - (Screen.TwipsPerPixelY * 1)
      fraSample4.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight - (Screen.TwipsPerPixelY * 1)
      fraSample5.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight - (Screen.TwipsPerPixelY * 1)
      fraSample6.Move .ScaleLeft, .ScaleTop, .ScaleWidth, .ScaleHeight - (Screen.TwipsPerPixelY * 1)
   End With
   
'   lstSeries.Height = fraSample4.Height - lstSeries.Top - (Screen.TwipsPerPixelY * 6)
'   'lstSeries.Height = fraSample4.Height - lstSeries.Top - (Screen.TwipsPerPixelY * 6)
'   lstSeries.Height = lvwSeries.Top - lstSeries.Top '- (Screen.TwipsPerPixelY * 6)
   lvwSeries.Top = Screen.TwipsPerPixelY * 14
   lvwSeries.Height = fraSample4.Height - lvwSeries.Top - (Screen.TwipsPerPixelY * 6)
   
   
   cmdCancel.Left = ((Me.ScaleWidth - Me.ScaleLeft) / 2) - (cmdCancel.Width / 2)
   cmdOK.Left = cmdCancel.Left - cmdOK.Width - (Screen.TwipsPerPixelX * 8)
   cmdApply.Left = cmdCancel.Left + cmdCancel.Width + (Screen.TwipsPerPixelX * 8)
'   SetupColourImageList imgColour, Picture1
   
   Set oXAxisFont = New CFont
   Set oYAxisFont = New CFont
   Set oChartLabel = New CFont
   Set oXAxisLabelFont = New CFont
   Set oYAxisLabelFont = New CFont
   Set oLegendFont = New CFont
   Set oGraphLabel_TitleFont = New CFont
   Set oGraphLabel_SubTitleFont = New CFont
   Set oGraphLabel_TextFont = New CFont
   
   lblChartBackColr.BackColor = oCtrl.ChartBackColor
   
   txtChartTitle.Text = oCtrl.ChartLabel.Caption
   
   chkShowChartTitle.Value = IIf(oCtrl.ChartLabel.Visible, vbChecked, vbUnchecked)
   
   With oCtrl.ChartLabel.Font
      oChartLabel.FontName = .FontName
      oChartLabel.Bold = .Bold
      oChartLabel.Italic = .Italic
      oChartLabel.Size = .Size
      oChartLabel.Strikethru = .Strikethru
      oChartLabel.Underline = .Underline
      oChartLabel.Color = .Color
   End With
   
   'Legend
   '-------
   With oCtrl.GraphLegend
      chkShowLegend.Value = IIf(.Visible, vbChecked, vbUnchecked)
      lblLegendBackColor.BackColor = .BackColor
      lblLegendBorderColor.BackColor = .BorderColor
      
      With .Font
         oLegendFont.FontName = .FontName
         oLegendFont.Bold = .Bold
         oLegendFont.Italic = .Italic
         oLegendFont.Size = .Size
         oLegendFont.Strikethru = .Strikethru
         oLegendFont.Underline = .Underline
         oLegendFont.Color = .Color
      End With
      
      'Horizontal Alignment
      If .OffsetX = 0 Then
         If .HAlign = hAlignLeft Then
            optLegendAlignHoriz(0).Value = True
         ElseIf .HAlign = hAlignRight Then
            optLegendAlignHoriz(2).Value = True
         Else
            optLegendAlignHoriz(1).Value = True
         End If
      End If
      
      'Vertical Alignment
      If .OffsetY = 0 Then
         If .VAlign = vAlignTop Then
            optLegendAlignVert(0).Value = True
         ElseIf .VAlign = vAlignBottom Then
            optLegendAlignVert(2).Value = True
         Else
            optLegendAlignVert(1).Value = True
         End If
      End If
   End With
   
   
   'Graph Label
   '------------
   With oCtrl.GraphText
      chkShowGraphLabel.Value = IIf(.Visible, vbChecked, vbUnchecked)
      lblGraphLabelBackColor.BackColor = .BackColor
      lblGraphLabelBorderColor.BackColor = .BorderColor
      
      'Horizontal Alignment
      If .OffsetX = 0 Then
         If .HAlign = hAlignLeft Then
            optGraphLabelAlignHoriz(0).Value = True
         ElseIf .HAlign = hAlignRight Then
            optGraphLabelAlignHoriz(2).Value = True
         Else
            optGraphLabelAlignHoriz(1).Value = True
         End If
      End If
      
      'Vertical Alignment
      If .OffsetY = 0 Then
         If .VAlign = vAlignTop Then
            optGraphLabelAlignVert(0).Value = True
         ElseIf .VAlign = vAlignBottom Then
            optGraphLabelAlignVert(2).Value = True
         Else
            optGraphLabelAlignVert(1).Value = True
         End If
      End If
      
      With .TitleFont
         oGraphLabel_TitleFont.FontName = .FontName
         oGraphLabel_TitleFont.Bold = .Bold
         oGraphLabel_TitleFont.Italic = .Italic
         oGraphLabel_TitleFont.Size = .Size
         oGraphLabel_TitleFont.Strikethru = .Strikethru
         oGraphLabel_TitleFont.Underline = .Underline
         oGraphLabel_TitleFont.Color = .Color
      End With
      
      txtGrapLabel_Title.Text = .Title
      
      If (.TitleMask And tmUser) = tmUser Then
         chkLabelTitle_UseAttributes.Value = vbUnchecked
      Else
         chkLabelTitle_UseAttributes.Value = vbChecked
      End If
      
      chkLabelTitle(0).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
      chkLabelTitle(1).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
      chkLabelTitle(2).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
      chkLabelTitle(3).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
      chkLabelTitle(4).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
      chkLabelTitle(5).Enabled = (chkLabelTitle_UseAttributes.Value = vbChecked)
      
      If (.TitleMask And tmWellName) = tmWellName Then
         chkLabelTitle(0).Value = vbChecked
      End If
      If (.TitleMask And tmSuite) = tmSuite Then
         chkLabelTitle(1).Value = vbChecked
      End If
      If (.TitleMask And tmView) = tmView Then
         chkLabelTitle(2).Value = vbChecked
      End If
      If (.TitleMask And tmAuthor) = tmAuthor Then
         chkLabelTitle(3).Value = vbChecked
      End If
      If (.TitleMask And tmCreated) = tmCreated Then
         chkLabelTitle(4).Value = vbChecked
      End If
      If (.TitleMask And tmModified) = tmModified Then
         chkLabelTitle(5).Value = vbChecked
      End If
      
      With .SubTitleFont
         oGraphLabel_SubTitleFont.FontName = .FontName
         oGraphLabel_SubTitleFont.Bold = .Bold
         oGraphLabel_SubTitleFont.Italic = .Italic
         oGraphLabel_SubTitleFont.Size = .Size
         oGraphLabel_SubTitleFont.Strikethru = .Strikethru
         oGraphLabel_SubTitleFont.Underline = .Underline
         oGraphLabel_SubTitleFont.Color = .Color
      End With
      
      txtGrapLabel_SubTitle.Text = .SubTitle
      
      If (.SubTitleMask And tmUser) = tmUser Then
         chkLabelSubTitle_UseAttributes.Value = vbUnchecked
      Else
         chkLabelSubTitle_UseAttributes.Value = vbChecked
      End If
      
      chkLabelSubTitle(0).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
      chkLabelSubTitle(1).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
      chkLabelSubTitle(2).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
      chkLabelSubTitle(3).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
      chkLabelSubTitle(4).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
      chkLabelSubTitle(5).Enabled = (chkLabelSubTitle_UseAttributes.Value = vbChecked)
      
      If (.SubTitleMask And tmWellName) = tmWellName Then
         chkLabelSubTitle(0).Value = vbChecked
      End If
      If (.SubTitleMask And tmSuite) = tmSuite Then
         chkLabelSubTitle(1).Value = vbChecked
      End If
      If (.SubTitleMask And tmView) = tmView Then
         chkLabelSubTitle(2).Value = vbChecked
      End If
      If (.SubTitleMask And tmAuthor) = tmAuthor Then
         chkLabelSubTitle(3).Value = vbChecked
      End If
      If (.SubTitleMask And tmCreated) = tmCreated Then
         chkLabelSubTitle(4).Value = vbChecked
      End If
      If (.SubTitleMask And tmModified) = tmModified Then
         chkLabelSubTitle(5).Value = vbChecked
      End If
      
      With .TextFont
         oGraphLabel_TextFont.FontName = .FontName
         oGraphLabel_TextFont.Bold = .Bold
         oGraphLabel_TextFont.Italic = .Italic
         oGraphLabel_TextFont.Size = .Size
         oGraphLabel_TextFont.Strikethru = .Strikethru
         oGraphLabel_TextFont.Underline = .Underline
         oGraphLabel_TextFont.Color = .Color
      End With
   
      txtGrapLabel_Text.Text = .Text
      
      If (.TextMask And tmUser) = tmUser Then
         chkLabelText_UseAttributes.Value = vbUnchecked
      Else
         chkLabelText_UseAttributes.Value = vbChecked
      End If
      
      chkLabelText(0).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
      chkLabelText(1).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
      chkLabelText(2).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
      chkLabelText(3).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
      chkLabelText(4).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
      chkLabelText(5).Enabled = (chkLabelText_UseAttributes.Value = vbChecked)
      
      If (.TextMask And tmWellName) = tmWellName Then
         chkLabelText(0).Value = vbChecked
      End If
      If (.TextMask And tmSuite) = tmSuite Then
         chkLabelText(1).Value = vbChecked
      End If
      If (.TextMask And tmView) = tmView Then
         chkLabelText(2).Value = vbChecked
      End If
      If (.TextMask And tmAuthor) = tmAuthor Then
         chkLabelText(3).Value = vbChecked
      End If
      If (.TextMask And tmCreated) = tmCreated Then
         chkLabelText(4).Value = vbChecked
      End If
      If (.TextMask And tmModified) = tmModified Then
         chkLabelText(5).Value = vbChecked
      End If
      
   End With
   
   
   'Intercepts
   chkIntercept.Value = IIf(oCtrl.ShowInterceptPoint, vbChecked, vbUnchecked)
   chkInterceptDepth.Value = IIf(oCtrl.ShowInterceptDepth, vbChecked, vbUnchecked)
   chkInterceptDepth.Enabled = IIf(chkIntercept.Value = vbChecked, True, False)
   
   txtXAxisTitle.Text = oCtrl.XAxisLabel.Caption

   With oCtrl.XAxisLabel.Font
      oXAxisLabelFont.FontName = .FontName
      oXAxisLabelFont.Bold = .Bold
      oXAxisLabelFont.Italic = .Italic
      oXAxisLabelFont.Size = .Size
      oXAxisLabelFont.Strikethru = .Strikethru
      oXAxisLabelFont.Underline = .Underline
      oXAxisLabelFont.Color = .Color
   End With
      
   txtYAxisTitle.Text = oCtrl.YAxisLabel.Caption
   
   With oCtrl.YAxisLabel.Font
      oYAxisLabelFont.FontName = .FontName
      oYAxisLabelFont.Bold = .Bold
      oYAxisLabelFont.Italic = .Italic
      oYAxisLabelFont.Size = .Size
      oYAxisLabelFont.Strikethru = .Strikethru
      oYAxisLabelFont.Underline = .Underline
      oYAxisLabelFont.Color = .Color
   End With
      
   'X-Axis
   txtXMin.Text = Format$(oCtrl.XAxis.Min, "0.0")
   txtXMax.Text = Format$(oCtrl.XAxis.Max, "0.0")
   txtXUnit.Text = Format$(oCtrl.XAxis.Unit, "0.0")
   txtXMinorUnit.Text = Format$(oCtrl.XAxis.MinorUnit, "0.0")
   
   If oCtrl.XAxis.ShowScale Then
      chkXAxisShowScale.Value = vbChecked
   Else
      chkXAxisShowScale.Value = vbUnchecked
   End If

   optXAxisMajorTick(oCtrl.XAxis.AxisTickMark).Value = True
   optXAxisMinorTick(oCtrl.XAxis.MinorAxisTickMark).Value = True

   If oCtrl.XAxis.ShowGridlines Then
      chkXAxisMajorGridlines = vbChecked
   Else
      chkXAxisMajorGridlines = vbUnchecked
   End If

   If oCtrl.XAxis.ShowMinorGridlines Then
      chkXAxisMinorGridlines = vbChecked
   Else
      chkXAxisMinorGridlines = vbUnchecked
   End If

   lblXAxisMajorGridlinesColor.BackColor = oCtrl.XAxis.AxisColor
   
   SetupLineStyleCombo imgXAxisMajorGridlinesStyle, cboXAxisMajorGridlinesStyle, Picture1, oCtrl.XAxis.AxisColor 'm_XAxisMajorGridLinesColor
   cboXAxisMajorGridlinesStyle.ComboItems(CStr("Z" & oCtrl.XAxis.AxisLineStyle)).Selected = True
   
   lblXAxisMinorGridlinesColor.BackColor = oCtrl.XAxis.MinorAxisColor

   SetupLineStyleCombo imgXAxisMinorGridlinesStyle, cboXAxisMinorGridlinesStyle, Picture1, oCtrl.XAxis.MinorAxisColor
   cboXAxisMinorGridlinesStyle.ComboItems(CStr("Z" & oCtrl.XAxis.MinorAxisLineStyle)).Selected = True
   
   oXAxisFont.FontName = oCtrl.XAxis.Font.FontName
   oXAxisFont.Bold = oCtrl.XAxis.Font.Bold
   oXAxisFont.Italic = oCtrl.XAxis.Font.Italic
   oXAxisFont.Size = oCtrl.XAxis.Font.Size
   oXAxisFont.Strikethru = oCtrl.XAxis.Font.Strikethru
   oXAxisFont.Underline = oCtrl.XAxis.Font.Underline
   oXAxisFont.Color = oCtrl.XAxis.Font.Color
   
   'Y-Axis
   txtYMin.Text = Format$(oCtrl.YAxis.Min, "0.0")
   txtYMax.Text = Format$(oCtrl.YAxis.Max, "0.0")
   txtYUnit.Text = Format$(oCtrl.YAxis.Unit, "0.0")
   txtYMinorUnit.Text = Format$(oCtrl.YAxis.MinorUnit, "0.0")
   
   If oCtrl.YAxis.ShowScale Then
      chkYAxisShowScale.Value = vbChecked
   Else
      chkYAxisShowScale.Value = vbUnchecked
   End If

   If oCtrl.YAxis.Reverse Then
      chkYAxisReverse.Value = vbChecked
   Else
      chkYAxisReverse.Value = vbUnchecked
   End If

   optYAxisMajorTick(oCtrl.YAxis.AxisTickMark).Value = True
   optYAxisMinorTick(oCtrl.YAxis.MinorAxisTickMark).Value = True

   If oCtrl.YAxis.ShowGridlines Then
      chkYAxisMajorGridlines = vbChecked
   Else
      chkYAxisMajorGridlines = vbUnchecked
   End If

   If oCtrl.YAxis.ShowMinorGridlines Then
      chkYAxisMinorGridlines = vbChecked
   Else
      chkYAxisMinorGridlines = vbUnchecked
   End If

   
   'SetupColourCombo imgColour, cboYAxisMajorGridlinesColor
   'cboYAxisMajorGridlinesColor.ComboItems(CStr("Z" & oCtrl.YAxis.AxisColor)).Selected = True
   lblYAxisMajorGridlinesColor.BackColor = oCtrl.YAxis.AxisColor
   
   SetupLineStyleCombo imgYAxisMajorGridlinesStyle, cboYAxisMajorGridlinesStyle, Picture1, oCtrl.YAxis.AxisColor
   cboYAxisMajorGridlinesStyle.ComboItems(CStr("Z" & oCtrl.YAxis.AxisLineStyle)).Selected = True
   

   'SetupColourCombo imgColour, cboYAxisMinorGridlinesColor
   'cboYAxisMinorGridlinesColor.ComboItems(CStr("Z" & oCtrl.YAxis.MinorAxisColor)).Selected = True
   lblYAxisMinorGridlinesColor.BackColor = oCtrl.YAxis.MinorAxisColor
   
   SetupLineStyleCombo imgYAxisMinorGridlinesStyle, cboYAxisMinorGridlinesStyle, Picture1, oCtrl.YAxis.MinorAxisColor
   cboYAxisMinorGridlinesStyle.ComboItems(CStr("Z" & oCtrl.YAxis.MinorAxisLineStyle)).Selected = True

   oYAxisFont.FontName = oCtrl.YAxis.Font.FontName
   oYAxisFont.Bold = oCtrl.YAxis.Font.Bold
   oYAxisFont.Italic = oCtrl.YAxis.Font.Italic
   oYAxisFont.Size = oCtrl.YAxis.Font.Size
   oYAxisFont.Strikethru = oCtrl.YAxis.Font.Strikethru
   oYAxisFont.Underline = oCtrl.YAxis.Font.Underline
   oYAxisFont.Color = oCtrl.YAxis.Font.Color


   'Series
   '=======
   
   Set oCtrlSeries = New CSeriesCol
   lstSeries.Clear
   
   lvwSeries.View = lvwReport
   lvwSeries.HideColumnHeaders = True
   
   lvwSeries.ListItems.Clear
   
   lvwSeries.ColumnHeaders.Add , , "", lvwSeries.Width - 250
   
   lSeries = 0
   For Each oSeries In oCtrl.Series
      Set oNewSeries = oCtrlSeries.Add(oSeries.SeriesLabel, oSeries.TrendlineLabel, oSeries.Key)
      lSeries = lSeries + 1
      
      If oSeries.SpecialSeries = False And oSeries.Deleted = False Then
         lstSeries.AddItem oSeries.SeriesLabel
         lstSeries.ItemData(lstSeries.NewIndex) = lSeries
         
         'lvwSeries.ListItems.Add , "Z" & lSeries, oSeries.SeriesLabel
         If IsEmpty(oSeries.Key) Then
            'lvwSeries.ListItems.Add lSeries, "Z" & lSeries, oSeries.SeriesLabel
            Set oListItem = lvwSeries.ListItems.Add(, "Z" & lSeries, oSeries.SeriesLabel)
         Else
            'lvwSeries.ListItems.Add lSeries, oSeries.Key, oSeries.SeriesLabel
            Set oListItem = lvwSeries.ListItems.Add(, oSeries.Key, oSeries.SeriesLabel)
         End If
         'Set oListItem = lvwSeries.ListItems(2)
         oListItem.Tag = lSeries
          oListItem.ForeColor = IIf(oSeries.Visible, vbWindowText, vbGrayText)
         'If Not oSeries.Visible Then
         '   'lvwSeries.ListItems("Z" & lSeries).ForeColor = vbGrayText
         '   'lvwSeries.ListItems(lSeries).ForeColor = vbGrayText
         '   oListItem.ForeColor = vbGrayText
         'Else
         '   'lvwSeries.ListItems("Z" & lSeries).ForeColor = vbWindowText
         '   'lvwSeries.ListItems(lSeries).ForeColor = vbWindowText
         '   oListItem.ForeColor = vbWindowText
         'End If
      End If
      
      With oSeries
         oNewSeries.DataLabelContents = .DataLabelContents
         oNewSeries.DataLabelFont.Bold = .DataLabelFont.Bold
         oNewSeries.DataLabelFont.Color = .DataLabelFont.Color
         oNewSeries.DataLabelFont.FontName = .DataLabelFont.FontName
         oNewSeries.DataLabelFont.Italic = .DataLabelFont.Italic
         oNewSeries.DataLabelFont.Size = .DataLabelFont.Size
         oNewSeries.DataLabelFont.Strikethru = .DataLabelFont.Strikethru
         oNewSeries.DataLabelFont.Underline = .DataLabelFont.Underline
         oNewSeries.DataLabelHorizontalPos = .DataLabelHorizontalPos
         oNewSeries.DataLabelVerticalPos = .DataLabelVerticalPos
         oNewSeries.LineColor = .LineColor
         oNewSeries.LineSize = .LineSize
         oNewSeries.LineStyle = .LineStyle
         oNewSeries.Locked = .Locked
         oNewSeries.MarkerBorder = .MarkerBorder
         oNewSeries.MarkerBorderColor = .MarkerBorderColor
         oNewSeries.ScaleMaxX = .ScaleMaxX
         oNewSeries.ScaleMinX = .ScaleMinX
         oNewSeries.ScaleXReverse = .ScaleXReverse
         oNewSeries.SeriesLabel = .SeriesLabel
         oNewSeries.SeriesShape = .SeriesShape
         oNewSeries.SeriesShapeColor = .SeriesShapeColor
         oNewSeries.SeriesShapeSize = .SeriesShapeSize
         oNewSeries.ShowDataLabel = .ShowDataLabel
         oNewSeries.ShowInLegend = .ShowInLegend
         oNewSeries.ShowLine = .ShowLine
         oNewSeries.ShowMarkers = .ShowMarkers
         oNewSeries.ShowTrendline = .ShowTrendline
         oNewSeries.TrendlineColor = .TrendlineColor
         oNewSeries.TrendlineLabel = .TrendlineLabel
         oNewSeries.TrendlineSize = .TrendlineSize
         oNewSeries.TrendLineStyle = .TrendLineStyle
         oNewSeries.Visible = .Visible
         
         oNewSeries.CanShift = .CanShift
         oNewSeries.ShiftDepth = .ShiftDepth
         oNewSeries.ShiftPressure = .ShiftPressure
         oNewSeries.AllowLineStyle = .AllowLineStyle
      End With
   Next
   
   If oCtrl.IsSyncPartner Then
      chkShowChartTitle.Enabled = False
      btnChartTitle.Enabled = False
      
      btnXAxisFont.Enabled = False
      
      
   End If
   
   m_curSeries = -1
   m_curSeriesIdx = -1
   
   'If oCtrl.Series.Count <> 0 Then
'   If lstSeries.ListCount <> 0 Then
'      'ShowSeries lstSeries.ItemData(0)
'      lstSeries.ListIndex = 0
'   Else
'   End If

   If lvwSeries.ListItems.Count <> 0 Then
      m_curSeries = Val(lvwSeries.ListItems(1).Tag)
      m_curSeriesIdx = Val(lvwSeries.ListItems(1).Index)
   
      'Make sure something selected
      lvwSeries.ListItems(1).Selected = True
      lvwSeries.ListItems(1).EnsureVisible '= True
      Call lvwSeries_ItemClick(lvwSeries.ListItems(1))
   End If
   
   If oCtrl.AllowConfigurationSeries Then
      chkShowChartTitle.Enabled = False
      btnChartTitle.Enabled = False
      
      chkIntercept.Enabled = False
      chkIntercept.Visible = False
      chkInterceptDepth.Enabled = False
      chkInterceptDepth.Visible = False
      
      txtXAxisTitle.Enabled = False
      lblXAxisTitle.Enabled = False
      
      txtXMin.Enabled = False
      lblXMin.Enabled = False
      txtXMax.Enabled = False
      lblXMax.Enabled = False
      txtXUnit.Enabled = False
      lblXUnit.Enabled = False
      txtXMinorUnit.Enabled = False
      lblXMinorUnit.Enabled = False
      
      fraXAxisMajorTick.Enabled = False
      optXAxisMajorTick(0).Enabled = False
      optXAxisMajorTick(1).Enabled = False
      optXAxisMajorTick(2).Enabled = False
      optXAxisMajorTick(3).Enabled = False
      
      fraXAxisMinorTick.Enabled = False
      optXAxisMinorTick(0).Enabled = False
      optXAxisMinorTick(1).Enabled = False
      optXAxisMinorTick(2).Enabled = False
      optXAxisMinorTick(3).Enabled = False
      
      btnXAxisFont.Enabled = False
      btnXAxisTitleFont.Enabled = False
      
'      txtShiftDepth.Enabled = False
'      txtShiftPressure.Enabled = False
      
      chkLabelSubTitle_UseAttributes.Value = vbUnchecked
      chkLabelSubTitle_UseAttributes.Enabled = False
      chkLabelSubTitle_UseAttributes.Visible = False
      For i = 0 To 5 'LBound(chkLabelSubTitle) To UBound(chkLabelSubTitle)
         chkLabelSubTitle(i).Value = vbUnchecked
         chkLabelSubTitle(i).Enabled = vbUnchecked
         chkLabelSubTitle(i).Visible = vbUnchecked
      Next
      
      
      chkLabelTitle_UseAttributes.Value = vbUnchecked
      chkLabelTitle_UseAttributes.Enabled = False
      chkLabelTitle_UseAttributes.Visible = False
      For i = 0 To 5 ''For i = LBound(chkLabelTitle) To UBound(chkLabelTitle)
         chkLabelTitle(i).Value = vbUnchecked
         chkLabelTitle(i).Enabled = vbUnchecked
         chkLabelTitle(i).Visible = vbUnchecked
      Next
      
      chkLabelText_UseAttributes.Value = vbUnchecked
      chkLabelText_UseAttributes.Enabled = False
      chkLabelText_UseAttributes.Visible = False
      For i = 0 To 5 ''For i = LBound(chkLabelText) To UBound(chkLabelText)
         chkLabelText(i).Value = vbUnchecked
         chkLabelText(i).Enabled = vbUnchecked
         chkLabelText(i).Visible = vbUnchecked
      Next
      
   End If

End Sub


Private Sub StoreSeries(ByVal lSeries As Long)
   
   On Error GoTo err_handler
   
   oCtrlSeries(lSeries).ShowLine = optSeriesLine(1).Value
   oCtrlSeries(lSeries).LineColor = lblLineColor.BackColor
   oCtrlSeries(lSeries).LineSize = updLineSize.Value

   oCtrlSeries(lSeries).LineStyle = Val(Mid$(cboLineStyle.SelectedItem.Key, 2))

   oCtrlSeries(lSeries).ShowMarkers = optSeriesMarker(1).Value
   oCtrlSeries(lSeries).SeriesShapeColor = lblMarkerColor.BackColor
   oCtrlSeries(lSeries).SeriesShapeSize = updMarkerSize.Value

   oCtrlSeries(lSeries).MarkerBorder = (chkMarkerBackground.Value = vbChecked)
   oCtrlSeries(lSeries).MarkerBorderColor = lblMarkerBackColor.BackColor

   oCtrlSeries(lSeries).SeriesShape = Val(Mid(cboMarkerStyle.SelectedItem.Key, 2))

   If oCtrl.MultiScale Then
      oCtrlSeries(lSeries).ScaleMinX = txtXScaleMin.Text
      oCtrlSeries(lSeries).ScaleMaxX = txtXScaleMax.Text
      oCtrlSeries(lSeries).ScaleXReverse = (chkXScaleReverse.Value = vbChecked)
   End If

   'oCtrlSeries(lSeries).Locked = (chkMoveable.Value = vbUnchecked)
   oCtrlSeries(lSeries).Visible = (chkSeriesVisible.Value = vbChecked)
   oCtrlSeries(lSeries).SeriesLabel = txtSeriesLabel.Text

   If oCtrlSeries(lSeries).CanShift Then
      oCtrlSeries(lSeries).ShiftDepth = txtShiftDepth.Text
      oCtrlSeries(lSeries).ShiftPressure = txtShiftPressure.Text
   End If

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
Resume
End Sub


Private Sub ShowSeries(ByVal lSeries As Long)
   'Series - Line
   If Not oCtrlSeries(lSeries).AllowLineStyle Then
      fraSeriesLine.Visible = False
      fraSeriesLine.Enabled = False
   Else
      fraSeriesLine.Enabled = True
      fraSeriesLine.Visible = True
   End If
   
   If Not oCtrlSeries(lSeries).ShowLine Then
      optSeriesLine(0).Value = True    'None
   Else
      optSeriesLine(1).Value = True    'Custom
   End If
   lblLineColor.BackColor = oCtrlSeries(lSeries).LineColor
   updLineSize.Value = oCtrlSeries(lSeries).LineSize

   SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
   On Error Resume Next
   cboLineStyle.ComboItems(CStr("Z" & oCtrlSeries(lSeries).LineStyle)).Selected = True
   On Error GoTo 0
   
   'Series - Marker
   If Not oCtrlSeries(lSeries).ShowMarkers Then
      optSeriesMarker(0).Value = True     'None
   Else
      optSeriesMarker(1).Value = True     'Custom
   End If
   lblMarkerColor.BackColor = oCtrlSeries(lSeries).SeriesShapeColor
   updMarkerSize.Value = oCtrlSeries(lSeries).SeriesShapeSize

'   If oCtrlSeries(lSeries).MarkerBorder Then
'      chkMarkerBackground.Value = vbChecked
'   Else
'      chkMarkerBackground.Value = vbUnchecked
'   End If
   chkMarkerBackground.Value = IIf(oCtrlSeries(lSeries).MarkerBorder, vbChecked, vbUnchecked)
   lblMarkerBackColor.BackColor = oCtrlSeries(lSeries).MarkerBorderColor

   SetupMarkerStyleCombo imgMarkerStyle, cboMarkerStyle, Picture1, lblMarkerColor.BackColor, updMarkerSize.Value
   On Error Resume Next
   cboMarkerStyle.ComboItems(CStr("Z" & oCtrlSeries(lSeries).SeriesShape)).Selected = True
   On Error GoTo 0
   
   If Not oCtrl.MultiScale Then
      fraSeriesMultiScale.Enabled = False
      txtXScaleMin.Enabled = False
      txtXScaleMax.Enabled = False
      chkXScaleReverse.Enabled = False
      lblXScaleMin.Enabled = False
      lblXScaleMax.Enabled = False
   Else
      fraSeriesMultiScale.Enabled = True
      txtXScaleMin.Text = oCtrlSeries(lSeries).ScaleMinX
      txtXScaleMax.Text = oCtrlSeries(lSeries).ScaleMaxX
'      If oCtrlSeries(lSeries).ScaleXReverse Then
'         chkXScaleReverse.Value = vbChecked
'      Else
'         chkXScaleReverse.Value = vbUnchecked
'      End If
      chkXScaleReverse.Value = IIf(oCtrlSeries(lSeries).ScaleXReverse, vbChecked, vbUnchecked)
   End If

'   If oCtrlSeries(lSeries).Locked Then
'      chkMoveable.Value = vbUnchecked
'   Else
'      chkMoveable.Value = vbChecked
'   End If
   chkMoveable.Value = IIf(oCtrlSeries(lSeries).Locked, vbChecked, vbUnchecked)

   chkSeriesVisible.Value = IIf(oCtrlSeries(lSeries).Visible, vbChecked, vbUnchecked)
   txtSeriesLabel.Text = oCtrlSeries(lSeries).SeriesLabel

   If Not oCtrlSeries(lSeries).CanShift Then
      lblShiftDepth.Enabled = False
      lblShiftPressure.Enabled = False
      txtShiftDepth.Enabled = False
      txtShiftPressure.Enabled = False
      txtShiftDepth.Text = ""
      txtShiftPressure.Text = ""
   Else
      lblShiftDepth.Enabled = True
      lblShiftPressure.Enabled = True
      txtShiftDepth.Enabled = True
      txtShiftPressure.Enabled = True
      txtShiftDepth.Text = oCtrlSeries(lSeries).ShiftDepth
      txtShiftPressure.Text = oCtrlSeries(lSeries).ShiftPressure
   End If
   
End Sub


Private Sub lstSeries_Click()
Dim l_thisSeries As Long

   l_thisSeries = lstSeries.ItemData(lstSeries.ListIndex)
   
   If l_thisSeries <> m_curSeries Then
      If m_curSeries > 0 Then
         StoreSeries m_curSeries
         lstSeries.List(m_curSeriesIdx) = oCtrlSeries(m_curSeries).SeriesLabel
      End If
      
      ShowSeries l_thisSeries
      m_curSeries = l_thisSeries
      m_curSeriesIdx = lstSeries.ListIndex
   End If
End Sub



Private Sub lvwSeries_ItemClick(ByVal Item As MSComctlLib.ListItem)
Dim l_thisSeries As Long

   'l_thisSeries = lstSeries.ItemData(lstSeries.ListIndex)
   'l_thisSeries = Val(Mid$(Item.Key, 2))
   l_thisSeries = Val(Item.Tag) 'Item.Index
   
   If l_thisSeries <> m_curSeries Then
      If m_curSeries > 0 Then
         StoreSeries m_curSeries
         'lstSeries.List(m_curSeriesIdx) = oCtrlSeries(m_curSeries).SeriesLabel
         'lvwSeries.ListItems("Z" & Format$(m_curSeries, "0")).Text = oCtrlSeries(m_curSeries).SeriesLabel
         lvwSeries.ListItems(m_curSeriesIdx).Text = oCtrlSeries(m_curSeries).SeriesLabel
         lvwSeries.ListItems(m_curSeriesIdx).ForeColor = IIf(oCtrlSeries(m_curSeries).Visible, vbWindowText, vbGrayText)
'         If oCtrlSeries(m_curSeries).Visible Then
'            'lvwSeries.ListItems("Z" & Format$(m_curSeries, "0")).ForeColor = vbWindowText
'            lvwSeries.ListItems(m_curSeriesIdx).ForeColor = vbWindowText
'         Else
'            'lvwSeries.ListItems("Z" & Format$(m_curSeries, "0")).ForeColor = vbGrayText
'            lvwSeries.ListItems(m_curSeriesIdx).ForeColor = vbGrayText
'         End If
      End If
   End If
      ShowSeries l_thisSeries
      m_curSeries = l_thisSeries
      m_curSeriesIdx = Item.Index 'l_thisSeries 'lstSeries.ListIndex
   'End If
End Sub

Private Sub tbsOptions_Click()
    
    Dim i As Integer
    'show and enable the selected tab's controls
    'and hide and disable all others
    For i = 0 To tbsOptions.Tabs.Count - 1
        If i = tbsOptions.SelectedItem.Index - 1 Then
            'picOptions(i).Left = 210
            picOptions(i).Enabled = True
            picOptions(i).Visible = True
        Else
            'picOptions(i).Left = -20000
            picOptions(i).Visible = False
            picOptions(i).Enabled = False
        End If
    Next
    
End Sub


Private Sub SetupColourImageList(oImgCtrl As ImageList, oPicDraw As PictureBox)

   On Error GoTo err_handler
   
   
   'Picture1.BackColor = vbMagenta
   oPicDraw.DrawWidth = 1
   'oPicDraw.ForeColor = oTrendLine.Color 'vbBlack
   oPicDraw.AutoRedraw = True
   
   'oImgCtrl.MaskColor = oImgComboCtrl.BackColor
   'oPicDraw.BackColor = oImgCtrl.MaskColor 'vbMagenta

   oPicDraw.ScaleMode = vbPixels
   oPicDraw.Height = 14 * Screen.TwipsPerPixelY
   oPicDraw.BorderStyle = vbBSNone
   'ImageList1.MaskColor = vbMagenta
   
   oImgCtrl.ListImages.Clear
   
   'Colours
   oPicDraw.BackColor = vbBlack
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Black", oPicDraw.Image

   oPicDraw.BackColor = vbBlue
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Blue", oPicDraw.Image
   
   oPicDraw.BackColor = vbCyan
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Cyan", oPicDraw.Image
   
   oPicDraw.BackColor = vbGreen
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Green", oPicDraw.Image
   
   oPicDraw.BackColor = vbMagenta
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Magenta", oPicDraw.Image
   
   oPicDraw.BackColor = vbRed
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Red", oPicDraw.Image
   
   oPicDraw.BackColor = vbYellow
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Yellow", oPicDraw.Image

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupColourImageList()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
End Sub


Private Sub SetupColourCombo(oImgCtrl As ImageList, oImgComboCtrl As ImageCombo)

   On Error GoTo err_handler
   
   Set oImgComboCtrl.ImageList = Nothing
   
   Set oImgComboCtrl.ImageList = oImgCtrl
   oImgComboCtrl.Text = ""
   oImgComboCtrl.ComboItems.Clear
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbBlack), "", "Black", "Black"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbBlue), "", "Blue", "Blue"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbCyan), "", "Cyan", "Cyan"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbGreen), "", "Green", "Green"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbMagenta), "", "Magenta", "Magenta"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbRed), "", "Red", "Red"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbYellow), "", "Yellow", "Yellow"
   
   
exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupColourCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
End Sub


Private Sub SetupLineStyleCombo(oImgCtrl As ImageList, oImgComboCtrl As ImageCombo, oPicDraw As PictureBox, ByVal LineColor As Long, Optional ByVal LineSize As Long = 1)
'Dim hPen As Long, hPenOld As Long 'HPEN hpen, hpenOld;
''HBRUSH hbrush, hbrushOld;
'Dim hdc As Long
'Dim lVar As Long
'Dim ptOldPoint As POINTAPI
'Dim lError As Long
'Dim lbLogBrush As LOGBRUSH
Dim X1 As Long, Y1 As Long
Dim X2 As Long, Y2 As Long

   On Error GoTo err_handler
   
   Set oImgComboCtrl.ImageList = Nothing
   
   'Picture1.BackColor = vbMagenta
   oPicDraw.DrawWidth = LineSize  'updLineSize.Value '1
   'If cboLineColor.ComboItems.Count = 0 Then
      oPicDraw.ForeColor = LineColor 'oTrendLine.Color
   'Else
   '   oPicDraw.ForeColor = Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
   'End If
   oPicDraw.AutoRedraw = True
   
   oImgCtrl.MaskColor = oImgComboCtrl.BackColor
   oPicDraw.BackColor = oImgCtrl.MaskColor 'vbMagenta

   oPicDraw.ScaleMode = vbPixels
   oPicDraw.Height = 14 * Screen.TwipsPerPixelY
   oPicDraw.BorderStyle = vbBSNone
   'ImageList1.MaskColor = vbMagenta
   
   oImgCtrl.ListImages.Clear
   

   X1 = oPicDraw.ScaleLeft
   Y1 = (oPicDraw.ScaleTop + oPicDraw.ScaleHeight) / 2
   X2 = oPicDraw.ScaleWidth
   Y2 = Y1
   
    
   
   'Line Styles
   With oPicDraw
      .Cls
      '.DrawStyle = vbDash
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DASH
      'oPicDraw.Refresh
      oImgCtrl.ListImages.Add , "Dash", Picture1.Image
   
      .Cls
      '.DrawStyle = vbDot
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DOT
      'oPicDraw.Refresh
      oImgCtrl.ListImages.Add , "Dot", Picture1.Image
   
      .Cls
      '.DrawStyle = vbDashDot
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DASHDOT
      oImgCtrl.ListImages.Add , "DashDot", .Image
   
      .Cls
      '.DrawStyle = vbDashDotDot
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DASHDOTDOT
      oImgCtrl.ListImages.Add , "DashDotDot", .Image
   
      .Cls
      '.DrawStyle = vbSolid
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_SOLID
      oImgCtrl.ListImages.Add , "Solid", .Image
   End With
   
   Set oImgComboCtrl.ImageList = oImgCtrl
   
   oImgComboCtrl.Text = ""
'   cboLineStyle.ComboItems.Clear
   If oImgComboCtrl.ComboItems.Count = 0 Then
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDash), "", "Dash"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDot), "", "Dot"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDashDot), "", "DashDot"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDashDotDot), "", "DashDotDot"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbSolid), "", "Solid"
   Else
      oImgComboCtrl.ComboItems(CStr("Z" & vbDash)).Image = "Dash"
      oImgComboCtrl.ComboItems(CStr("Z" & vbDot)).Image = "Dot"
      oImgComboCtrl.ComboItems(CStr("Z" & vbDashDot)).Image = "DashDot"
      oImgComboCtrl.ComboItems(CStr("Z" & vbDashDotDot)).Image = "DashDotDot"
      oImgComboCtrl.ComboItems(CStr("Z" & vbSolid)).Image = "Solid"
   End If

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupLineStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub SetupMarkerStyleCombo(oImgCtrl As ImageList, oImgComboCtrl As ImageCombo, oPicDraw As PictureBox, ByVal ShapeColor As Long, Optional ByVal ShapeSize As Long = 1)
Dim x1Cor As Double, y1Cor As Double, x2Cor As Double, y2Cor As Double, x3Cor As Double, y3Cor As Double
Dim iVar As Long
Dim X As Double, Y As Double
   
   On Error GoTo err_handler
   
   Set oImgComboCtrl.ImageList = Nothing
   
   'Picture1.BackColor = vbMagenta
   'oPicDraw.DrawWidth = LineSize  'updLineSize.Value '1
   'If cboLineColor.ComboItems.Count = 0 Then
   '   oPicDraw.ForeColor = LineColor 'oTrendLine.Color
   'Else
   '   oPicDraw.ForeColor = Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
   'End If
   oPicDraw.AutoRedraw = True
   
   oImgCtrl.MaskColor = oImgComboCtrl.BackColor
   oPicDraw.BackColor = oImgCtrl.MaskColor 'vbMagenta

   oPicDraw.ScaleMode = vbPixels
   oPicDraw.Height = 14 * Screen.TwipsPerPixelY
   oPicDraw.BorderStyle = vbBSNone
   oPicDraw.DrawWidth = 1
   
   'ImageList1.MaskColor = vbMagenta
   
   oImgCtrl.ListImages.Clear
   
   X = ((oImgComboCtrl.Width - 240) / Screen.TwipsPerPixelY) \ 2
   'X = oPicDraw.ScaleWidth \ 2
   Y = oPicDraw.ScaleHeight \ 2
   
   'Marker Styles
   With oPicDraw
   
      'stCircle
      .Cls
      .FillColor = ShapeColor 'lColr
      .FillStyle = vbFSSolid
      oPicDraw.Circle (X, Y), ShapeSize, ShapeColor ' (sTwipsPerPixelX * ShapeSize), ShapeColor
      oImgCtrl.ListImages.Add , "Circle", Picture1.Image
   
      'stTube
      .Cls
      .FillColor = ShapeColor
      .FillStyle = vbFSTransparent
      oPicDraw.Circle (X, Y), ShapeSize, ShapeColor  '(sTwipsPerPixelX * ShapeSize), ShapeColor
      oImgCtrl.ListImages.Add , "Tube", Picture1.Image
      
      'stBox
      .Cls
      .FillStyle = vbFSSolid
      x1Cor = X - ShapeSize
      y1Cor = Y - ShapeSize
      x2Cor = X + ShapeSize
      y2Cor = Y + ShapeSize
'
      oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor, BF
      oImgCtrl.ListImages.Add , "Box", Picture1.Image
'
      'stDiamond
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X - iVar
         y1Cor = Y - iVar
         x2Cor = X + iVar
         y2Cor = Y + iVar

         oPicDraw.Line (X, y1Cor)-(x1Cor, Y), ShapeColor
         oPicDraw.Line (x1Cor, Y)-(X, y2Cor), ShapeColor
         oPicDraw.Line (X, y2Cor)-(x2Cor, Y), ShapeColor
         oPicDraw.Line (x2Cor, Y)-(X, y1Cor), ShapeColor
      Next
      oPicDraw.Circle (X, Y), 1, ShapeColor
      oImgCtrl.ListImages.Add , "Diamond", Picture1.Image

      'stCross
      .Cls
      x1Cor = X - ShapeSize
      y1Cor = Y - ShapeSize
      x2Cor = X + ShapeSize '+ 1
      y2Cor = Y + ShapeSize '+ 1

      'oDrawWidth = Picture1.DrawWidth
      'Picture1.DrawWidth = 2
      oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
      oPicDraw.Line (x2Cor, y2Cor)-(x1Cor, y1Cor), ShapeColor
      oPicDraw.Line (x2Cor, y1Cor)-(x1Cor, y2Cor), ShapeColor
      oPicDraw.Line (x1Cor, y2Cor)-(x2Cor, y1Cor), ShapeColor
      oPicDraw.Line (X, y1Cor)-(X, y2Cor), ShapeColor
      oPicDraw.Line (X, y2Cor)-(X, y1Cor), ShapeColor
      oPicDraw.Line (x1Cor, Y)-(x2Cor, Y), ShapeColor
      oPicDraw.Line (x2Cor, Y)-(x1Cor, Y), ShapeColor
      'Picture1.DrawWidth = oDrawWidth
      oImgCtrl.ListImages.Add , "Cross", Picture1.Image

      'stTriangle (filled)
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X
         y1Cor = Y - iVar

         x2Cor = X + iVar
         y2Cor = Y + iVar

         x3Cor = X - iVar
         y3Cor = Y + iVar

         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      Next
      oImgCtrl.ListImages.Add , "Triangle", Picture1.Image
   
      'stTriangleDn (filled)
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X
         y1Cor = Y + iVar
         
         x2Cor = X + iVar
         y2Cor = Y - iVar
         
         x3Cor = X - iVar
         y3Cor = y2Cor
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      Next
      oImgCtrl.ListImages.Add , "TriangleDn", Picture1.Image
      
      'stTriangleLeft (filled)
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X - iVar   'LeftPoint
         y1Cor = Y
         
         x2Cor = X + iVar   'RightTop
         y2Cor = Y - iVar
         
         x3Cor = x2Cor 'X + (sTwipsPerPixelX * iVar)   'RightBot
         y3Cor = Y + iVar
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor 'RightFlat
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      Next
      oImgCtrl.ListImages.Add , "TriangleLeft", Picture1.Image
      
      'stTriangleRight (filled)
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X + iVar   'RightPoint
         y1Cor = Y
         
         x2Cor = X - iVar   'LeftTop
         y2Cor = Y - iVar
         
         x3Cor = x2Cor 'X - iVar   'LeftBot
         y3Cor = Y + iVar
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      Next
      oImgCtrl.ListImages.Add , "TriangleRight", Picture1.Image
      
      'stBoxOpen
      .Cls
      .FillStyle = vbFSTransparent
      x1Cor = X - ShapeSize
      y1Cor = Y - ShapeSize
      x2Cor = X + ShapeSize
      y2Cor = Y + ShapeSize
      
      oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor, B 'F
      oImgCtrl.ListImages.Add , "BoxOpen", Picture1.Image
      
      'stDiamondOpen
      .Cls
      x1Cor = X - ShapeSize
      y1Cor = Y - ShapeSize
      x2Cor = X + ShapeSize
      y2Cor = Y + ShapeSize
      
      oPicDraw.Line (X, y1Cor)-(x1Cor, Y), ShapeColor
      oPicDraw.Line (x1Cor, Y)-(X, y2Cor), ShapeColor
      oPicDraw.Line (X, y2Cor)-(x2Cor, Y), ShapeColor
      oPicDraw.Line (x2Cor, Y)-(X, y1Cor), ShapeColor
      oImgCtrl.ListImages.Add , "DiamondOpen", Picture1.Image
      
      'stTriangleOpen
      .Cls
      x1Cor = X
      y1Cor = Y - ShapeSize
      
      x2Cor = X + ShapeSize
      y2Cor = Y + ShapeSize
      
      x3Cor = X - ShapeSize
      y3Cor = y2Cor
      
      oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
      oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
      oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      oImgCtrl.ListImages.Add , "TriangleOpen", Picture1.Image
      
      'stTriangleDnOpen
      .Cls
         x1Cor = X
         y1Cor = Y + ShapeSize
         
         x2Cor = X + ShapeSize
         y2Cor = Y - ShapeSize
         
         x3Cor = X - ShapeSize
         y3Cor = y2Cor
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      oImgCtrl.ListImages.Add , "TriangleDnOpen", Picture1.Image
      
      'stTriangleLeftOpen
      .Cls
         x1Cor = X - ShapeSize 'LeftPoint
         y1Cor = Y
         
         x2Cor = X + ShapeSize 'RightTop
         y2Cor = Y - ShapeSize
         
         x3Cor = x2Cor         'RightBot
         y3Cor = Y + ShapeSize
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor 'RightFlat
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      oImgCtrl.ListImages.Add , "TriangleLeftOpen", Picture1.Image
      
      'stTriangleRightOpen
      .Cls
         x1Cor = X + ShapeSize 'RightPoint
         y1Cor = Y
         
         x2Cor = X - ShapeSize 'LeftTop
         y2Cor = Y - ShapeSize
         
         x3Cor = x2Cor    'LeftBot
         y3Cor = Y + ShapeSize
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      oImgCtrl.ListImages.Add , "TriangleRightOpen", Picture1.Image
      
      'stPlus
      .Cls
         x1Cor = X - ShapeSize
         y1Cor = Y - ShapeSize
         x2Cor = X + ShapeSize
         y2Cor = Y + ShapeSize
         
         oPicDraw.Line (X, y1Cor)-(X, y2Cor), ShapeColor   'Horiz
         oPicDraw.Line (X, y2Cor)-(X, y1Cor), ShapeColor   'Draw again (reverse)
         oPicDraw.Line (x1Cor, Y)-(x2Cor, Y), ShapeColor   'Vert
         oPicDraw.Line (x2Cor, Y)-(x1Cor, Y), ShapeColor   'Draw again (reverse)
      oImgCtrl.ListImages.Add , "Plus", Picture1.Image
      
      'stCrossX
      .Cls
         x1Cor = X - ShapeSize
         y1Cor = Y - ShapeSize
         x2Cor = X + ShapeSize
         y2Cor = Y + ShapeSize
         
         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor '\
         oPicDraw.Line (x2Cor, y2Cor)-(x1Cor, y1Cor), ShapeColor 'Draw again (reverse)
         oPicDraw.Line (x2Cor, y1Cor)-(x1Cor, y2Cor), ShapeColor '/
         oPicDraw.Line (x1Cor, y2Cor)-(x2Cor, y1Cor), ShapeColor 'Draw again (reverse)
      oImgCtrl.ListImages.Add , "CrossX", Picture1.Image
   
   End With
   
   Set oImgComboCtrl.ImageList = oImgCtrl
   
   oImgComboCtrl.Text = ""
   If oImgComboCtrl.ComboItems.Count = 0 Then
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stCircle), "", "Circle"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTube), "", "Tube"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stBox), "", "Box"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stDiamond), "", "Diamond"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stCross), "", "Cross"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangle), "", "Triangle"
   
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleDn), "", "TriangleDn"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleLeft), "", "TriangleLeft"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleRight), "", "TriangleRight"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stBoxOpen), "", "BoxOpen"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stDiamondOpen), "", "DiamondOpen"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleOpen), "", "TriangleOpen"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleDnOpen), "", "TriangleDnOpen"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleLeftOpen), "", "TriangleLeftOpen"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangleRightOpen), "", "TriangleRightOpen"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stPlus), "", "Plus"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stCrossX), "", "CrossX"
   Else
      oImgComboCtrl.ComboItems(CStr("Z" & stCircle)).Image = "Circle"
      oImgComboCtrl.ComboItems(CStr("Z" & stTube)).Image = "Tube"
      oImgComboCtrl.ComboItems(CStr("Z" & stBox)).Image = "Box"
      oImgComboCtrl.ComboItems(CStr("Z" & stDiamond)).Image = "Diamond"
      oImgComboCtrl.ComboItems(CStr("Z" & stCross)).Image = "Cross"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangle)).Image = "Triangle"
   
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleDn)).Image = "TriangleDn"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleLeft)).Image = "TriangleLeft"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleRight)).Image = "TriangleRight"
      oImgComboCtrl.ComboItems(CStr("Z" & stBoxOpen)).Image = "BoxOpen"
      oImgComboCtrl.ComboItems(CStr("Z" & stDiamondOpen)).Image = "DiamondOpen"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleOpen)).Image = "TriangleOpen"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleDnOpen)).Image = "TriangleDnOpen"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleLeftOpen)).Image = "TriangleLeftOpen"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangleRightOpen)).Image = "TriangleRightOpen"
      oImgComboCtrl.ComboItems(CStr("Z" & stPlus)).Image = "Plus"
      oImgComboCtrl.ComboItems(CStr("Z" & stCrossX)).Image = "CrossX"
   End If

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupMarkerStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub txtShiftDepth_Validate(Cancel As Boolean)
   If Not IsNumeric(txtShiftDepth.Text) Then
      txtShiftDepth.Text = "0"
   End If
End Sub


Private Sub txtShiftPressure_Validate(Cancel As Boolean)
   If Not IsNumeric(txtShiftPressure.Text) Then
      txtShiftPressure.Text = "0"
   End If
End Sub


Private Sub txtXScaleMax_Validate(Cancel As Boolean)
   If Not IsNumeric(txtXScaleMax.Text) Then
      txtXScaleMax.Text = "0"
   End If
End Sub


Private Sub txtXScaleMin_Validate(Cancel As Boolean)
   If Not IsNumeric(txtXScaleMin.Text) Then
      txtXScaleMin.Text = "0"
   End If
End Sub

Private Sub updLineSize_Change()
   SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
End Sub


Private Sub updMarkerSize_Change()
   SetupMarkerStyleCombo imgMarkerStyle, cboMarkerStyle, Picture1, lblMarkerColor.BackColor, updMarkerSize.Value
End Sub
