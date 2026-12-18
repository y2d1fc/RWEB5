VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmMain 
   AutoRedraw      =   -1  'True
   Caption         =   "R-Web Query/Export "
   ClientHeight    =   7965
   ClientLeft      =   1680
   ClientTop       =   2295
   ClientWidth     =   14475
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   3
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7965
   ScaleWidth      =   14475
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picAdvance 
      BorderStyle     =   0  'None
      Height          =   5655
      HelpContextID   =   9
      Left            =   270
      ScaleHeight     =   5655
      ScaleWidth      =   10005
      TabIndex        =   42
      Top             =   900
      Width           =   10005
      Begin TrueOleDBGrid60.TDBGrid tdgAdvanced 
         Height          =   3885
         Left            =   3450
         OleObjectBlob   =   "frmMain.frx":0442
         TabIndex        =   116
         Top             =   210
         Width           =   5925
      End
      Begin VB.CommandButton cmdDuplicate 
         Caption         =   "&Duplicate Column(s)"
         Height          =   345
         Left            =   4920
         TabIndex        =   113
         Top             =   4560
         Width           =   1665
      End
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   5835
         Index           =   4
         Left            =   0
         Picture         =   "frmMain.frx":5002
         ScaleHeight     =   5775
         ScaleWidth      =   3315
         TabIndex        =   103
         Top             =   200
         Width           =   3375
         Begin VB.PictureBox Picture6 
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   120
            Picture         =   "frmMain.frx":5671
            ScaleHeight     =   495
            ScaleWidth      =   495
            TabIndex        =   104
            Top             =   120
            Width           =   495
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   "To override the default units for a column, set a specific unit on the unit line."
            ForeColor       =   &H00000000&
            Height          =   615
            Index           =   3
            Left            =   240
            TabIndex        =   144
            Top             =   1440
            Width           =   2835
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   $"frmMain.frx":5994
            ForeColor       =   &H00000000&
            Height          =   825
            Index           =   4
            Left            =   240
            TabIndex        =   143
            Top             =   2745
            Width           =   2835
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   $"frmMain.frx":5A29
            ForeColor       =   &H00000000&
            Height          =   825
            Index           =   2
            Left            =   240
            TabIndex        =   142
            Top             =   3585
            Width           =   3075
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   "To rename a column set the name."
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   1
            Left            =   240
            TabIndex        =   141
            Top             =   2055
            Width           =   2835
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   "Export records can be split over multiple lines by setting the New Line flag (Export only)."
            ForeColor       =   &H00000000&
            Height          =   945
            Index           =   5
            Left            =   240
            TabIndex        =   140
            Top             =   4425
            Width           =   2925
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   "The suppress duplicate flag will output nothing for a value that repeats the line above (Export only)."
            ForeColor       =   &H00000000&
            Height          =   945
            Index           =   0
            Left            =   240
            TabIndex        =   139
            Top             =   5055
            Width           =   2925
         End
         Begin VB.Label lblTipAdvanced 
            BackStyle       =   0  'Transparent
            Caption         =   "Show Unit will add unit in the next column (Export only)."
            ForeColor       =   &H00000000&
            Height          =   420
            Index           =   6
            Left            =   240
            TabIndex        =   138
            Top             =   2295
            Width           =   2835
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   26
            Left            =   120
            Picture         =   "frmMain.frx":5AB3
            Top             =   2355
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   3
            Left            =   120
            Picture         =   "frmMain.frx":5B25
            Top             =   5145
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   4
            Left            =   120
            Picture         =   "frmMain.frx":5B97
            Top             =   4515
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   10
            Left            =   120
            Picture         =   "frmMain.frx":5C09
            Top             =   2805
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   12
            Left            =   120
            Picture         =   "frmMain.frx":5C7B
            Top             =   2130
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   13
            Left            =   120
            Picture         =   "frmMain.frx":5CED
            Top             =   3645
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   11
            Left            =   120
            Picture         =   "frmMain.frx":5D5F
            Top             =   1530
            Width           =   60
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   345
            Index           =   4
            Left            =   180
            TabIndex        =   107
            Top             =   1125
            Width           =   915
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "This tab allows you to customise the style and behaviour of the output."
            ForeColor       =   &H00800000&
            Height          =   375
            Index           =   13
            Left            =   180
            TabIndex        =   106
            Top             =   705
            Width           =   3015
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Advanced"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   525
            Index           =   15
            Left            =   720
            TabIndex        =   105
            Top             =   120
            Width           =   2475
         End
      End
      Begin VB.CommandButton cmdDown 
         Height          =   285
         Left            =   9660
         MaskColor       =   &H0000FF00&
         Picture         =   "frmMain.frx":5DD1
         Style           =   1  'Graphical
         TabIndex        =   102
         ToolTipText     =   "Move column down"
         Top             =   2490
         UseMaskColor    =   -1  'True
         Visible         =   0   'False
         Width           =   285
      End
      Begin VB.CommandButton cmdUp 
         Height          =   285
         Left            =   9660
         MaskColor       =   &H0000FF00&
         Picture         =   "frmMain.frx":6113
         Style           =   1  'Graphical
         TabIndex        =   101
         ToolTipText     =   "Move column up"
         Top             =   1890
         UseMaskColor    =   -1  'True
         Visible         =   0   'False
         Width           =   285
      End
      Begin VB.CommandButton cmdSQL 
         Caption         =   "&Show SQL..."
         Height          =   345
         Left            =   3450
         TabIndex        =   100
         Top             =   4560
         Width           =   1305
      End
   End
   Begin VB.PictureBox picFilters 
      BorderStyle     =   0  'None
      Height          =   5175
      HelpContextID   =   6
      Left            =   270
      ScaleHeight     =   5175
      ScaleWidth      =   10005
      TabIndex        =   5
      Top             =   900
      Width           =   10005
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   4700
         Index           =   2
         Left            =   0
         Picture         =   "frmMain.frx":6455
         ScaleHeight     =   4635
         ScaleWidth      =   3540
         TabIndex        =   65
         Top             =   200
         Width           =   3600
         Begin VB.PictureBox Picture9 
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   120
            Picture         =   "frmMain.frx":6AC4
            ScaleHeight     =   495
            ScaleWidth      =   495
            TabIndex        =   66
            Top             =   240
            Width           =   495
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   2
            Left            =   120
            Picture         =   "frmMain.frx":6DF9
            Top             =   3690
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   1
            Left            =   120
            Picture         =   "frmMain.frx":6E6B
            Top             =   2790
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   0
            Left            =   120
            Picture         =   "frmMain.frx":6EDD
            Top             =   2100
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "In the case of multiple filters, they can be AND (all must be true) or OR (any true) for a result line to be included."
            ForeColor       =   &H00000000&
            Height          =   705
            Index           =   15
            Left            =   270
            TabIndex        =   91
            Top             =   3600
            Width           =   3195
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   $"frmMain.frx":6F4F
            ForeColor       =   &H00000000&
            Height          =   795
            Index           =   14
            Left            =   270
            TabIndex        =   90
            Top             =   2700
            Width           =   3195
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Filter"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Index           =   10
            Left            =   720
            TabIndex        =   70
            Top             =   120
            Width           =   2415
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "To perform a simple filter on your data enter a single column to filter on, the condition to test and the value to test against."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   5
            Left            =   270
            TabIndex        =   69
            Top             =   2010
            Width           =   3195
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   68
            Top             =   1620
            Width           =   2415
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "You can restrict the rows returned by the query by setting up simple or multiple filters."
            ForeColor       =   &H00800000&
            Height          =   735
            Index           =   12
            Left            =   210
            TabIndex        =   67
            Top             =   750
            Width           =   3015
         End
      End
      Begin VB.PictureBox picMultipleFilters 
         BorderStyle     =   0  'None
         Height          =   2595
         HelpContextID   =   6
         Left            =   3720
         ScaleHeight     =   2595
         ScaleWidth      =   6255
         TabIndex        =   29
         Top             =   2310
         Visible         =   0   'False
         Width           =   6255
         Begin VB.OptionButton optOR 
            Caption         =   "OR Conditions"
            Height          =   255
            Left            =   4710
            TabIndex        =   15
            Top             =   150
            Width           =   1635
         End
         Begin VB.OptionButton optAND 
            Caption         =   "AND Conditions"
            Height          =   255
            Left            =   3090
            TabIndex        =   14
            Top             =   150
            Value           =   -1  'True
            Width           =   1635
         End
         Begin MSComctlLib.ListView lvwFilter 
            Height          =   1845
            Left            =   0
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   570
            Width           =   4725
            _ExtentX        =   8334
            _ExtentY        =   3254
            View            =   3
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin VB.CommandButton cmdRemove 
            Caption         =   "&Remove"
            Enabled         =   0   'False
            Height          =   345
            Left            =   1440
            TabIndex        =   13
            Top             =   90
            Width           =   1275
         End
         Begin VB.CommandButton cmdAddToList 
            Caption         =   "A&dd to List"
            Height          =   345
            Left            =   90
            TabIndex        =   12
            Top             =   90
            Width           =   1275
         End
      End
      Begin VB.TextBox txtDataType 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Left            =   5100
         Locked          =   -1  'True
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   840
         Width           =   3255
      End
      Begin VB.CheckBox chkMultipleFilters 
         Caption         =   "Multiple Filters"
         Height          =   195
         Left            =   3810
         TabIndex        =   11
         Top             =   2100
         Width           =   1455
      End
      Begin VB.TextBox txtFilterValue 
         Height          =   315
         Left            =   5070
         TabIndex        =   10
         Top             =   1500
         Width           =   2115
      End
      Begin VB.ComboBox cboFilterCondition 
         Height          =   315
         ItemData        =   "frmMain.frx":6FF6
         Left            =   5070
         List            =   "frmMain.frx":7009
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1140
         Width           =   3255
      End
      Begin VB.ComboBox cboFilterColumn 
         Height          =   315
         Left            =   5070
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   420
         Width           =   3255
      End
      Begin VB.Label Label1 
         Caption         =   "Type:"
         Height          =   255
         Index           =   2
         Left            =   3810
         TabIndex        =   98
         Top             =   840
         Width           =   855
      End
      Begin VB.Label lblUnit 
         Height          =   255
         Left            =   7320
         TabIndex        =   88
         Top             =   1530
         Width           =   2475
      End
      Begin VB.Label lblFilterValue 
         Caption         =   "Value:"
         Height          =   255
         Left            =   3810
         TabIndex        =   18
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Condition:"
         Height          =   255
         Index           =   1
         Left            =   3810
         TabIndex        =   17
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Column:"
         Height          =   255
         Index           =   0
         Left            =   3810
         TabIndex        =   6
         Top             =   480
         Width           =   855
      End
   End
   Begin VB.PictureBox picGraph 
      BorderStyle     =   0  'None
      Height          =   5565
      HelpContextID   =   7
      Left            =   270
      ScaleHeight     =   5565
      ScaleWidth      =   12585
      TabIndex        =   120
      Top             =   900
      Visible         =   0   'False
      Width           =   12585
      Begin VB.ComboBox cboGroupBy 
         Height          =   315
         Left            =   5310
         TabIndex        =   132
         Top             =   1230
         Width           =   4215
      End
      Begin VB.ListBox lstAxesX 
         Height          =   1635
         Left            =   5310
         Style           =   1  'Checkbox
         TabIndex        =   131
         Top             =   2190
         Visible         =   0   'False
         Width           =   4215
      End
      Begin VB.ComboBox cboAxesY 
         Height          =   315
         Left            =   5310
         TabIndex        =   130
         Top             =   870
         Width           =   4215
      End
      Begin VB.CommandButton cmdShowGraph 
         Caption         =   "Show &Graph..."
         Height          =   345
         Left            =   5310
         TabIndex        =   134
         Top             =   1800
         Width           =   1335
      End
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   5145
         Index           =   6
         Left            =   0
         Picture         =   "frmMain.frx":7045
         ScaleHeight     =   5085
         ScaleWidth      =   3540
         TabIndex        =   121
         Top             =   200
         Width           =   3600
         Begin VB.PictureBox Picture7 
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   120
            Picture         =   "frmMain.frx":76B4
            ScaleHeight     =   495
            ScaleWidth      =   495
            TabIndex        =   122
            Top             =   120
            Width           =   495
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "If you save your work as a template, graph attributes will be saved as well."
            ForeColor       =   &H00000000&
            Height          =   525
            Index           =   19
            Left            =   240
            TabIndex        =   137
            Top             =   4350
            Width           =   3135
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   25
            Left            =   90
            Picture         =   "frmMain.frx":796F
            Top             =   4440
            Width           =   60
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "From this tab your can plot your numerical data against depth (similar to Wireline Pressures)"
            ForeColor       =   &H00800000&
            Height          =   645
            Index           =   14
            Left            =   180
            TabIndex        =   128
            Top             =   720
            Width           =   3015
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   6
            Left            =   180
            TabIndex        =   127
            Top             =   2430
            Width           =   1575
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "If you would like to compare data from different wells be sure to include Well Name as a column for grouping purposes."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   18
            Left            =   240
            TabIndex        =   126
            Top             =   2880
            Width           =   3135
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Graph"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   645
            Index           =   11
            Left            =   720
            TabIndex        =   125
            Top             =   0
            Width           =   2115
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "You should choose a depth value for the Y axis."
            ForeColor       =   &H00000000&
            Height          =   465
            Index           =   12
            Left            =   240
            TabIndex        =   124
            Top             =   3540
            Width           =   3135
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   24
            Left            =   90
            Picture         =   "frmMain.frx":79E1
            Top             =   2970
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   23
            Left            =   90
            Picture         =   "frmMain.frx":7A53
            Top             =   3600
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   22
            Left            =   90
            Picture         =   "frmMain.frx":7AC5
            Top             =   4110
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Group By selection is optional. "
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   11
            Left            =   240
            TabIndex        =   123
            Top             =   4020
            Width           =   3135
         End
      End
      Begin VB.ComboBox cboAxesX 
         Height          =   315
         Left            =   5310
         TabIndex        =   129
         Top             =   510
         Width           =   4215
      End
      Begin VB.Label Label1 
         Caption         =   "Group By:"
         Height          =   285
         Index           =   18
         Left            =   4110
         TabIndex        =   136
         Top             =   1290
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Axes (Y):"
         Height          =   285
         Index           =   21
         Left            =   4110
         TabIndex        =   133
         Top             =   930
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Axes (X):"
         Height          =   285
         Index           =   20
         Left            =   4110
         TabIndex        =   135
         Top             =   570
         Width           =   1485
      End
   End
   Begin VB.PictureBox picExport 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5685
      HelpContextID   =   4
      Left            =   270
      ScaleHeight     =   5685
      ScaleWidth      =   10005
      TabIndex        =   27
      Top             =   900
      Width           =   10005
      Begin VB.CommandButton cmdCancel 
         Caption         =   "&Cancel"
         Enabled         =   0   'False
         Height          =   345
         Left            =   5400
         TabIndex        =   58
         Top             =   4440
         Width           =   1335
      End
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   5145
         Index           =   5
         Left            =   0
         Picture         =   "frmMain.frx":7B37
         ScaleHeight     =   5085
         ScaleWidth      =   3540
         TabIndex        =   77
         Top             =   200
         Width           =   3600
         Begin VB.PictureBox Picture5 
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   120
            Picture         =   "frmMain.frx":81A6
            ScaleHeight     =   495
            ScaleWidth      =   495
            TabIndex        =   78
            Top             =   120
            Width           =   495
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Fixed Width format will only work if widths have been defined for each field on the Advanced Tab."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   10
            Left            =   240
            TabIndex        =   119
            Top             =   4080
            Width           =   3135
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   21
            Left            =   90
            Picture         =   "frmMain.frx":8477
            Top             =   4170
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   15
            Left            =   90
            Picture         =   "frmMain.frx":84E9
            Top             =   3600
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   14
            Left            =   90
            Picture         =   "frmMain.frx":855B
            Top             =   2970
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Alternatively to export to Excel via a Text File CSV (Comma Delimited) is preferred."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   17
            Left            =   240
            TabIndex        =   86
            Top             =   3510
            Width           =   3135
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Export"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   645
            Index           =   17
            Left            =   720
            TabIndex        =   82
            Top             =   0
            Width           =   2115
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "To Export directly into Excel use format Tab delimited."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   16
            Left            =   240
            TabIndex        =   81
            Top             =   2880
            Width           =   3135
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   5
            Left            =   180
            TabIndex        =   80
            Top             =   2430
            Width           =   1575
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Write a disk file of your query results from this tab."
            ForeColor       =   &H00800000&
            Height          =   435
            Index           =   16
            Left            =   180
            TabIndex        =   79
            Top             =   720
            Width           =   3015
         End
      End
      Begin MSComDlg.CommonDialog cdgFileName 
         Left            =   7680
         Top             =   3780
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Frame fraFileName 
         Caption         =   "File Name"
         Height          =   975
         Left            =   3960
         TabIndex        =   40
         Top             =   3120
         Width           =   5565
         Begin VB.TextBox txtFileName 
            Height          =   315
            Left            =   180
            Locked          =   -1  'True
            TabIndex        =   53
            Top             =   360
            Width           =   4845
         End
         Begin VB.CommandButton cmdFileName 
            Caption         =   "..."
            Height          =   315
            Left            =   5070
            TabIndex        =   55
            Top             =   360
            Width           =   345
         End
      End
      Begin VB.Frame fraOptions 
         Caption         =   "Options"
         Height          =   1605
         Left            =   3960
         TabIndex        =   39
         Top             =   1380
         Width           =   5565
         Begin VB.CheckBox chkShowHeader 
            Caption         =   "Include Header Line"
            Height          =   255
            Left            =   510
            TabIndex        =   47
            Top             =   360
            Value           =   1  'Checked
            Width           =   1815
         End
         Begin VB.CheckBox chkShowUnit 
            Caption         =   "Include Units Line"
            Height          =   255
            Left            =   510
            TabIndex        =   49
            Top             =   720
            Value           =   1  'Checked
            Width           =   1815
         End
         Begin VB.CheckBox chkOpenFile 
            Caption         =   "&Open the File on Completion"
            Height          =   255
            Left            =   510
            TabIndex        =   51
            Top             =   1080
            Value           =   1  'Checked
            Width           =   2805
         End
      End
      Begin VB.CommandButton cmdExport 
         Caption         =   "&Export"
         Height          =   345
         Left            =   3960
         TabIndex        =   57
         Top             =   4440
         Width           =   1335
      End
      Begin VB.ComboBox cboFormat 
         Height          =   315
         ItemData        =   "frmMain.frx":85CD
         Left            =   5190
         List            =   "frmMain.frx":85CF
         Style           =   2  'Dropdown List
         TabIndex        =   45
         Top             =   870
         Width           =   3465
      End
      Begin VB.ComboBox cboDestination 
         Height          =   315
         Left            =   5190
         Style           =   2  'Dropdown List
         TabIndex        =   43
         Top             =   510
         Width           =   3465
      End
      Begin VB.Label Label1 
         Caption         =   "Format:"
         Height          =   255
         Index           =   6
         Left            =   4110
         TabIndex        =   28
         Top             =   930
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Destination:"
         Height          =   255
         Index           =   8
         Left            =   4110
         TabIndex        =   117
         Top             =   570
         Width           =   945
      End
   End
   Begin VB.PictureBox picSorts 
      BorderStyle     =   0  'None
      Height          =   5175
      HelpContextID   =   5
      Left            =   270
      ScaleHeight     =   5175
      ScaleWidth      =   10005
      TabIndex        =   19
      Top             =   900
      Width           =   10005
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   4700
         Index           =   3
         Left            =   0
         Picture         =   "frmMain.frx":85D1
         ScaleHeight     =   4635
         ScaleWidth      =   3540
         TabIndex        =   71
         Top             =   200
         Width           =   3600
         Begin VB.PictureBox Picture8 
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   120
            Picture         =   "frmMain.frx":8C40
            ScaleHeight     =   495
            ScaleWidth      =   495
            TabIndex        =   72
            Top             =   240
            Width           =   495
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "You can also quickly specify sort order using the A-Z buttons on the results tab."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   9
            Left            =   210
            TabIndex        =   118
            Top             =   3930
            Width           =   3135
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   20
            Left            =   60
            Picture         =   "frmMain.frx":8F6C
            Top             =   4020
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   17
            Left            =   90
            Picture         =   "frmMain.frx":8FDE
            Top             =   3390
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   16
            Left            =   90
            Picture         =   "frmMain.frx":9050
            Top             =   2730
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Up to three different columns can be specified for more complex sorting of the results. "
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   13
            Left            =   240
            TabIndex        =   89
            Top             =   3300
            Width           =   3135
         End
         Begin VB.Label Label34 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "You can control the order in which records are returned using the options on this tab."
            ForeColor       =   &H00800000&
            Height          =   615
            Left            =   150
            TabIndex        =   76
            Top             =   780
            Width           =   3015
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   3
            Left            =   150
            TabIndex        =   75
            Top             =   2250
            Width           =   1575
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "If no sort options are specified then the results will be returned in their default order."
            ForeColor       =   &H00000000&
            Height          =   645
            Index           =   6
            Left            =   240
            TabIndex        =   74
            Top             =   2640
            Width           =   3135
         End
         Begin VB.Label Label37 
            BackStyle       =   0  'Transparent
            Caption         =   "Sort"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   720
            TabIndex        =   73
            Top             =   120
            Width           =   3135
         End
      End
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   5100
         ScaleHeight     =   345
         ScaleWidth      =   2565
         TabIndex        =   30
         Top             =   840
         Width           =   2565
         Begin VB.OptionButton optAsc1 
            Caption         =   "Ascending"
            Height          =   255
            Left            =   0
            TabIndex        =   32
            Top             =   0
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optDesc1 
            Caption         =   "Descending"
            Height          =   255
            Left            =   1320
            TabIndex        =   31
            Top             =   0
            Width           =   1335
         End
      End
      Begin VB.PictureBox Picture3 
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   5160
         ScaleHeight     =   345
         ScaleWidth      =   2565
         TabIndex        =   36
         Top             =   2490
         Width           =   2565
         Begin VB.OptionButton optDesc3 
            Caption         =   "Descending"
            Height          =   255
            Left            =   1320
            TabIndex        =   38
            Top             =   0
            Width           =   1335
         End
         Begin VB.OptionButton optAsc3 
            Caption         =   "Ascending"
            Height          =   255
            Left            =   0
            TabIndex        =   37
            Top             =   0
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.PictureBox Picture2 
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   5130
         ScaleHeight     =   345
         ScaleWidth      =   2565
         TabIndex        =   33
         Top             =   1650
         Width           =   2565
         Begin VB.OptionButton optDesc2 
            Caption         =   "Descending"
            Height          =   255
            Left            =   1320
            TabIndex        =   35
            Top             =   0
            Width           =   1335
         End
         Begin VB.OptionButton optAsc2 
            Caption         =   "Ascending"
            Height          =   255
            Left            =   0
            TabIndex        =   34
            Top             =   0
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.ComboBox cboSort3 
         Height          =   315
         Left            =   5070
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   2070
         Width           =   3255
      End
      Begin VB.ComboBox cboSort2 
         Height          =   315
         Left            =   5070
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   1230
         Width           =   3255
      End
      Begin VB.ComboBox cboSort1 
         Height          =   315
         ItemData        =   "frmMain.frx":90C2
         Left            =   5070
         List            =   "frmMain.frx":90C4
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   420
         Width           =   3255
      End
      Begin VB.Label Label1 
         Caption         =   "Then by:"
         Height          =   255
         Index           =   5
         Left            =   3810
         TabIndex        =   25
         Top             =   2100
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Then by:"
         Height          =   255
         Index           =   4
         Left            =   3810
         TabIndex        =   23
         Top             =   1260
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Sort by:"
         Height          =   255
         Index           =   3
         Left            =   3810
         TabIndex        =   21
         Top             =   480
         Width           =   855
      End
   End
   Begin VB.PictureBox picWells 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      HelpContextID   =   3
      Left            =   270
      ScaleHeight     =   5175
      ScaleWidth      =   10005
      TabIndex        =   1
      Top             =   900
      Width           =   10005
      Begin VB.PictureBox picSplitterWell 
         Height          =   1185
         Left            =   0
         MousePointer    =   9  'Size W E
         ScaleHeight     =   1125
         ScaleWidth      =   1245
         TabIndex        =   115
         Tag             =   "0"
         Top             =   0
         Width           =   1305
      End
      Begin MSComctlLib.ListView lvwSelectedWell 
         Height          =   1635
         Left            =   7320
         TabIndex        =   96
         Top             =   200
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   2884
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin MSComctlLib.TreeView tvwDataSelector 
         Height          =   4695
         Left            =   3660
         TabIndex        =   2
         Top             =   200
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   8281
         _Version        =   393217
         Indentation     =   706
         LineStyle       =   1
         Style           =   6
         Checkboxes      =   -1  'True
         Appearance      =   1
      End
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   4700
         Index           =   0
         Left            =   0
         Picture         =   "frmMain.frx":90C6
         ScaleHeight     =   4635
         ScaleWidth      =   3540
         TabIndex        =   59
         Top             =   200
         Width           =   3600
         Begin VB.PictureBox Picture11 
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   1455
            Left            =   120
            Picture         =   "frmMain.frx":9735
            ScaleHeight     =   1455
            ScaleWidth      =   1335
            TabIndex        =   60
            Top             =   120
            Width           =   1335
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   9
            Left            =   180
            Picture         =   "frmMain.frx":A7AA
            Top             =   4020
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   8
            Left            =   180
            Picture         =   "frmMain.frx":A81C
            Top             =   3450
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   7
            Left            =   180
            Picture         =   "frmMain.frx":A88E
            Top             =   2730
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Wells selected on this tab are not persisted to any template you save"
            ForeColor       =   &H00000000&
            Height          =   465
            Index           =   2
            Left            =   360
            TabIndex        =   84
            Top             =   3930
            Width           =   3105
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "At least one box must be checked or no data will be returned"
            ForeColor       =   &H00000000&
            Height          =   465
            Index           =   1
            Left            =   360
            TabIndex        =   83
            Top             =   3390
            Width           =   3135
         End
         Begin VB.Label Label38 
            BackStyle       =   0  'Transparent
            Caption         =   "Wells"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1710
            TabIndex        =   64
            Top             =   210
            Width           =   1365
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Select or deselect a well, project or the projects node (at the top) to quickly select or deselect all the data in that group."
            ForeColor       =   &H00000000&
            Height          =   675
            Index           =   0
            Left            =   360
            TabIndex        =   63
            Top             =   2670
            Width           =   3105
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   0
            Left            =   150
            TabIndex        =   62
            Top             =   2280
            Width           =   1575
         End
         Begin VB.Label Label41 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Select the well(s) and associated data that you would like to query here. Your current well should already be selected."
            ForeColor       =   &H00800000&
            Height          =   645
            Left            =   120
            TabIndex        =   61
            Top             =   1530
            Width           =   3375
         End
      End
   End
   Begin VB.PictureBox picResult 
      BorderStyle     =   0  'None
      Height          =   5565
      HelpContextID   =   7
      Left            =   270
      ScaleHeight     =   5565
      ScaleWidth      =   12585
      TabIndex        =   41
      Top             =   900
      Width           =   12585
      Begin VB.CommandButton cmdRefreshMenu 
         Height          =   375
         Left            =   11100
         MaskColor       =   &H0000FF00&
         Picture         =   "frmMain.frx":A900
         Style           =   1  'Graphical
         TabIndex        =   111
         Top             =   4590
         UseMaskColor    =   -1  'True
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         Height          =   375
         Left            =   10020
         TabIndex        =   110
         Top             =   4590
         Width           =   1095
      End
      Begin VB.CommandButton cmdCopy 
         Caption         =   "Copy to &Clipboard"
         Height          =   375
         Left            =   30
         TabIndex        =   108
         Top             =   4620
         Width           =   1485
      End
      Begin TrueOleDBGrid60.TDBGrid tdgResult 
         Height          =   4215
         Left            =   0
         OleObjectBlob   =   "frmMain.frx":A972
         TabIndex        =   99
         Top             =   240
         Width           =   9945
      End
      Begin VB.ComboBox cboMaxRow 
         Height          =   315
         ItemData        =   "frmMain.frx":D19C
         Left            =   8940
         List            =   "frmMain.frx":D1AC
         TabIndex        =   44
         Text            =   "200"
         Top             =   4620
         Width           =   1035
      End
      Begin VB.Label lblRowCountMessage 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   1650
         TabIndex        =   93
         Top             =   4680
         Width           =   1065
      End
      Begin VB.Label lblMaxRow 
         Caption         =   "Maximum Rows:"
         Height          =   255
         Left            =   7530
         TabIndex        =   46
         Top             =   4680
         Width           =   1305
      End
   End
   Begin VB.PictureBox picColumns 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      HelpContextID   =   8
      Left            =   270
      ScaleHeight     =   5175
      ScaleWidth      =   11685
      TabIndex        =   3
      Top             =   900
      Width           =   11685
      Begin VB.PictureBox picSplitterColumn 
         Height          =   1185
         Left            =   7260
         MousePointer    =   9  'Size W E
         ScaleHeight     =   1125
         ScaleWidth      =   1245
         TabIndex        =   114
         Tag             =   "0"
         Top             =   200
         Width           =   1305
      End
      Begin VB.CommandButton cmdColumnSelect 
         Height          =   285
         Left            =   6960
         MaskColor       =   &H0000FF00&
         Picture         =   "frmMain.frx":D1C4
         Style           =   1  'Graphical
         TabIndex        =   109
         ToolTipText     =   "Move column up"
         Top             =   1680
         UseMaskColor    =   -1  'True
         Visible         =   0   'False
         Width           =   285
      End
      Begin VB.PictureBox picWizard 
         BackColor       =   &H00EAC4A6&
         Height          =   4700
         Index           =   1
         Left            =   0
         Picture         =   "frmMain.frx":D506
         ScaleHeight     =   4635
         ScaleWidth      =   3540
         TabIndex        =   48
         Top             =   200
         Width           =   3600
         Begin VB.PictureBox Picture10 
            AutoSize        =   -1  'True
            BackColor       =   &H8000000E&
            BorderStyle     =   0  'None
            Height          =   750
            Left            =   180
            Picture         =   "frmMain.frx":DB75
            ScaleHeight     =   750
            ScaleWidth      =   750
            TabIndex        =   92
            Top             =   30
            Width           =   750
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   19
            Left            =   150
            Picture         =   "frmMain.frx":E212
            Top             =   3990
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Columns can be deleted by deselecting the checkbox, or using the delete button (above) here or in the results view."
            ForeColor       =   &H00000000&
            Height          =   855
            Index           =   8
            Left            =   330
            TabIndex        =   112
            Top             =   3900
            Width           =   3015
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Columns can be reordered by using the left and right buttons (above) here or in the results view."
            ForeColor       =   &H00000000&
            Height          =   855
            Index           =   7
            Left            =   330
            TabIndex        =   95
            Top             =   3240
            Width           =   3015
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   18
            Left            =   150
            Picture         =   "frmMain.frx":E284
            Top             =   3330
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   6
            Left            =   150
            Picture         =   "frmMain.frx":E2F6
            Top             =   2820
            Width           =   60
         End
         Begin VB.Image imgBullet 
            Height          =   60
            Index           =   5
            Left            =   150
            Picture         =   "frmMain.frx":E368
            Top             =   2460
            Width           =   60
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "By default results will be listed in the order you select the columns."
            ForeColor       =   &H00000000&
            Height          =   525
            Index           =   4
            Left            =   330
            TabIndex        =   85
            Top             =   2730
            Width           =   2925
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "On this tab you can choose what data to include in the query."
            ForeColor       =   &H00800000&
            Height          =   435
            Index           =   7
            Left            =   240
            TabIndex        =   56
            Top             =   810
            Width           =   2895
         End
         Begin VB.Label lblTipHeader 
            BackStyle       =   0  'Transparent
            Caption         =   "Tips"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   120
            TabIndex        =   54
            Top             =   1890
            Width           =   1575
         End
         Begin VB.Label lblTip 
            BackStyle       =   0  'Transparent
            Caption         =   "Data is grouped by type and subtype."
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   3
            Left            =   330
            TabIndex        =   52
            Top             =   2370
            Width           =   2775
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Columns"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   20.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Index           =   9
            Left            =   960
            TabIndex        =   50
            Top             =   90
            Width           =   3135
         End
      End
      Begin MSComctlLib.TreeView tvwColumns 
         Height          =   4275
         Left            =   3660
         TabIndex        =   4
         Top             =   200
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   7541
         _Version        =   393217
         Indentation     =   706
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         BorderStyle     =   1
         Appearance      =   1
      End
      Begin MSComctlLib.ListView lvwSelectedColumn 
         Height          =   4275
         Left            =   7320
         TabIndex        =   97
         Top             =   200
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   7541
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin MSComctlLib.ProgressBar pgbMain 
      Height          =   255
      Left            =   120
      TabIndex        =   94
      Top             =   7620
      Visible         =   0   'False
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
   End
   Begin MSComctlLib.ImageList imlToolbar 
      Left            =   4350
      Top             =   390
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   65280
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   24
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":E3DA
            Key             =   "New"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":E72C
            Key             =   "Open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":EA7E
            Key             =   "Save"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":EDD0
            Key             =   "Delete2"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":F122
            Key             =   "MoveFirst2"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":F474
            Key             =   "MovePrev2"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":F7C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":FB18
            Key             =   "MoveLast2"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":FE6A
            Key             =   "MoveNext2"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":101BC
            Key             =   "MoveFirst3"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":1050E
            Key             =   "MovePrev3"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":10860
            Key             =   "MoveNext3"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":10BB2
            Key             =   "MoveLast3"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":10F04
            Key             =   "MoveFirst"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":11256
            Key             =   "MovePrev"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":115A8
            Key             =   "MoveNext"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":118FA
            Key             =   "MoveLast"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":11C4C
            Key             =   "SaveAs"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":11F9E
            Key             =   "Property"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":122F0
            Key             =   "Refresh"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":12642
            Key             =   "Copy"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":12994
            Key             =   "Delete"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":12CE6
            Key             =   "SortAscending"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":13038
            Key             =   "SortDescending"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar stbMain 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   87
      Top             =   7590
      Width           =   14475
      _ExtentX        =   25532
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
      EndProperty
   End
   Begin MSComctlLib.Toolbar tlbMain 
      Align           =   1  'Align Top
      Height          =   330
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   14475
      _ExtentX        =   25532
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Style           =   1
      ImageList       =   "imlToolbar"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   20
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "New"
            Object.ToolTipText     =   "Start a New Template"
            ImageKey        =   "New"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Open"
            Object.ToolTipText     =   "Open a Saved Template"
            ImageKey        =   "Open"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Save"
            Object.ToolTipText     =   "Save Settings to Template"
            ImageKey        =   "Save"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "SaveAs"
            Object.ToolTipText     =   "Save Settings to New Template"
            ImageKey        =   "SaveAs"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Copy"
            Object.ToolTipText     =   "Copy to Clipboard"
            ImageKey        =   "Copy"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Refresh"
            Object.ToolTipText     =   "Refresh"
            ImageKey        =   "Refresh"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "MoveFirst"
            Object.ToolTipText     =   "Move selected column(s) to first place"
            ImageKey        =   "MoveFirst"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "MovePrevious"
            Object.ToolTipText     =   "Move selected column(s) left"
            ImageKey        =   "MovePrev"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "MoveNext"
            Object.ToolTipText     =   "Move selected column(s) right"
            ImageKey        =   "MoveNext"
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "MoveLast"
            Object.ToolTipText     =   "Move selected column(s) to last place"
            ImageKey        =   "MoveLast"
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Delete"
            Object.ToolTipText     =   "Remove selected column(s)"
            ImageKey        =   "Delete"
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Properties"
            ImageKey        =   "Property"
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "SortAscending"
            Object.ToolTipText     =   "Sort selected column(s) ascending"
            ImageKey        =   "SortAscending"
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "SortDescending"
            Object.ToolTipText     =   "Sort selected column(s) descending"
            ImageKey        =   "SortDescending"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TabStrip tabMain 
      Height          =   7035
      Left            =   90
      TabIndex        =   0
      Top             =   480
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   12409
      TabWidthStyle   =   2
      HotTracking     =   -1  'True
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   8
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Wells"
            Key             =   "Wells"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Columns"
            Key             =   "Columns"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Filter"
            Key             =   "Filters"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Sort"
            Key             =   "Sorts"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Advanced"
            Key             =   "Advanced"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Result"
            Key             =   "Result"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Graph"
            Key             =   "Graph"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Export"
            Key             =   "Export"
            ImageVarType    =   2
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
   Begin VB.Menu mnuRefresh 
      Caption         =   "&Refresh"
      Visible         =   0   'False
      Begin VB.Menu mnuRefreshSQLFromClause 
         Caption         =   "Refresh using SQLFromClause"
      End
      Begin VB.Menu mnuRefreshAllTables 
         Caption         =   "Refresh using All Tables"
      End
      Begin VB.Menu mnuRefreshMinJoin 
         Caption         =   "Refresh using Minimum Join"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Form           : frmMain
'Abstract       : Main user interface for R-Web Query/Export module
'Author         : Dany Irawan
'Created        : June 20, 2005
'Dependency     : View, DataLoader, ExportFormatInterface, ExportWriterInterface, ExportFormatFactory
'                 Template, and Unit
'Modifications  :
'Nov 18, 2005   : Add graphing feature


'EAN, 12 Jan 2016
'Check if calculated column using '-'

'EAN, 11 Jan 2016
'Check if calculated column

'EAN, 13 Jan 2016
'declare variable for calculation

'EAN, 15 Jan 2016

'EAN 15 Jan 2016
'Add Column Show Unit, disisipkan antara Unit dan Name

'EAN 15 Jan 2016
'Remark original code

'EAN, 15 Jan 2016
'sisipkan code untuk tambah kolom ShowUnit

'EAN, 15 Jan 2016
'remark original code

'EAN, 15 Jan 2016
'add Property ShowUnit

#If False Then
   Dim Count
   Dim Value
   Dim k
#End If

Option Explicit

Private Const FORM_CAPTION As String = "R-Web Query/Export"

Private Const TAB_KEY_WELLS As String = "Wells"
Private Const TAB_KEY_COLUMNS As String = "Columns"
Private Const TAB_KEY_FILTERS As String = "Filters"
Private Const TAB_KEY_SORTS As String = "Sorts"
Private Const TAB_KEY_ADVANCED As String = "Advanced"
Private Const TAB_KEY_RESULT As String = "Result"
Private Const TAB_KEY_GRAPH As String = "Graph"
Private Const TAB_KEY_EXPORT As String = "Export"

Private Const TOOLBAR_KEY_NEW As String = "New"
Private Const TOOLBAR_KEY_OPEN As String = "Open"
Private Const TOOLBAR_KEY_SAVE As String = "Save"
Private Const TOOLBAR_KEY_SAVE_AS As String = "SaveAs"
Private Const TOOLBAR_KEY_COPY As String = "Copy"
Private Const TOOLBAR_KEY_REFRESH As String = "Refresh"
Private Const TOOLBAR_KEY_MOVE_FIRST As String = "MoveFirst"
Private Const TOOLBAR_KEY_MOVE_PREVIOUS As String = "MovePrevious"
Private Const TOOLBAR_KEY_MOVE_NEXT As String = "MoveNext"
Private Const TOOLBAR_KEY_MOVE_LAST As String = "MoveLast"
Private Const TOOLBAR_KEY_DELETE As String = "Delete"
Private Const TOOLBAR_KEY_PROPERTIES As String = "Properties"
Private Const TOOLBAR_KEY_SORT_ASCENDING As String = "SortAscending"
Private Const TOOLBAR_KEY_SORT_DESCENDING As String = "SortDescending"

Private Const FORM_SIZE_MIN_WIDTH As Long = 13780
Private Const FORM_SIZE_MIN_HEIGHT As Long = 8370

Private Const TABLE_NAME_WELL_TABLE As String = "WELL_TABLE"
Private Const STRING_NO_SELECTION As String = "<None>"

Private Const SPLT_WDTH As Long = 50&
Private Const CTRL_OFFSET As Long = 5&
Private Const MIN_VERT_BUFFER As Integer = 20
Private Const MIN_HORZ_BUFFER As Integer = 13
Private Const CURSOR_DEDUCT As Integer = 10

Private Const COLOR_MINOR_AXIS As Long = &HD2BDB6
Private Const SERIES_COLOR_MAX As Integer = 5

Private AvailableColor(SERIES_COLOR_MAX) As Long
Private SeriesColor() As Long
    
Private mstrTemplateID As String
Private objTemplate As Template
Private objView As View
Private objFactory As ExportFormatFactory
Private objFactoryWriter As ExportWriterFactory
Private objTemplateManager As TemplateManagerInterface
Private objDataLoader As DataLoader
Private objViewFields As Collection
Private WithEvents objExport As Export
Attribute objExport.VB_VarHelpID = -1
Private objUnit As Unit

Private strWellFilters() As String

Private lngResultCount As Long
Private strClipBoard As String

'flag
Private blnIsViewFieldsDirty As Boolean
Private blnIsComboBoxModifiedFromCode As Boolean
Private blnIsChangeTabUsingCode As Boolean

Private frmDialog As frmDlgOpenSave
Private mvarFormMode As FormMode
Private mvarGroupID As String

Private blnIsCancel As Boolean
Private counter As Long

Private objCheckedNode As Node
Private objSelectedWellIndex As Collection
Private objResultColumns As Collection

Private VerticalRect As RECT
Private blnInitiateDrag As Boolean
Private blnGraphAttributeChanges As Boolean

Public Property Let Template(ByVal Value As Template)
    Set objTemplate = Value
End Property

Public Property Let FormMode(ByVal Value As FormMode)
    mvarFormMode = Value
End Property

Private Sub cboAxesX_Click()
    
    If cboAxesX.ListIndex = -1 Then
        Exit Sub
    End If
    
    If cboAxesY.ListIndex <> -1 Then
        If cboAxesY.ItemData(cboAxesY.ListIndex) = cboAxesX.ItemData(cboAxesX.ListIndex) Then
            MsgBox "You have been assigned this column to Axes (Y).", vbExclamation, MESSAGE_BOX_CAPTION
            cboAxesX.ListIndex = -1
            Exit Sub
        End If
    End If
    
End Sub

Private Sub cboDestination_Click()
    
    fraFileName.Enabled = (cboDestination.ListIndex = 0)
    chkOpenFile.Enabled = (cboDestination.ListIndex = 0)
    
End Sub

Private Sub cboFilterColumn_Click()
    
    Dim intSelectedIndex As Integer
    intSelectedIndex = cboFilterColumn.ListIndex
    
    If intSelectedIndex > 0 Then
        
        Dim objViewField As ViewField
        Set objViewField = objView.GetViewFields(intSelectedIndex)
        txtDataType.Text = GetDataTypeName(objViewField.ViewTableField.DataType)
        
        If objViewField.ViewTableField.UnitGroup > 0 Then
            lblUnit.Visible = True
            If objViewField.UnitName <> "" Then
                lblUnit.Caption = objViewField.UnitName
            Else
                lblUnit.Caption = objViewField.ViewTableField.DefaultUnit
            End If
            
        Else
            lblUnit.Visible = False
        End If
        
        UpdateComboBoxCondition objViewField.ViewTableField.DataType
        If objViewField.ViewTableField.DataType = DataTypeBoolean Then
            txtFilterValue.Visible = False
            lblFilterValue.Visible = False
            txtFilterValue.Text = ""
        Else
            txtFilterValue.Visible = True
            lblFilterValue.Visible = True
        End If
        
    Else
        
        lblUnit.Visible = False
        txtDataType.Text = ""
        
    End If
        
End Sub

Private Sub cboFilterCondition_Click()
        
    If txtDataType.Text <> "Boolean" Then
        If cboFilterCondition.ListIndex = 7 Or cboFilterCondition.ListIndex = 8 Then
            txtFilterValue.Text = ""
            txtFilterValue.Visible = False
            lblFilterValue.Visible = False
        Else
            txtFilterValue.Visible = True
            lblFilterValue.Visible = True
        End If
    End If
    
End Sub

Private Sub cboFormat_Click()
    
    If objView.HasProducedData Then
        objView.IsDirty = True
        objView.HasProducedData = True
    Else
        objView.IsDirty = True
    End If
    
End Sub

Private Sub cboMaxRow_Click()
    
    If tabMain.SelectedItem.key <> TAB_KEY_RESULT Then
        Exit Sub
    End If
    
    If Not IsNumeric(cboMaxRow.Text) And Trim$(UCase$(cboMaxRow.Text)) <> "ALL" Then
        Exit Sub
    End If
    
    RefreshResultTab
    
End Sub

Private Sub cboMaxRow_GotFocus()

    cboMaxRow.Tag = cboMaxRow.Text
    
End Sub

Private Sub cboMaxRow_LostFocus()
    
    If Not IsNumeric(cboMaxRow.Text) _
        And Trim$(UCase$(cboMaxRow.Text)) <> "ALL" Then
        
        cboMaxRow.Text = cboMaxRow.Tag
    End If
    
End Sub

'Abstract   : Update ViewSort collection
Private Sub UpdateViewFromSortTab()
    
    Dim objSorts As Collection
    Set objSorts = New Collection
    
    Dim objSort As ViewSort
    
    Set objSort = GetViewSort(cboSort1, (optAsc1.Value))
    If Not objSort Is Nothing Then
        objSorts.Add objSort
    End If
    
    Set objSort = GetViewSort(cboSort2, (optAsc2.Value))
    If Not objSort Is Nothing Then
        objSorts.Add objSort
    End If
    
    Set objSort = GetViewSort(cboSort3, (optAsc3.Value))
    If Not objSort Is Nothing Then
        objSorts.Add objSort
    End If
    
    objView.SetSortFields objSorts
        
End Sub

'Abstract   : Return ViewSort object from UI
Private Function GetViewSort(ByRef ComboBox As ComboBox, ByVal IsAscending As Boolean) As ViewSort
    
    Dim objSort As ViewSort, intIndex As Integer
    
    If Trim$(ComboBox.Text) <> STRING_NO_SELECTION Then
    
        Set objSort = New ViewSort
        
        With objSort
            
            .IsAscending = IsAscending
            
            intIndex = ComboBox.ListIndex
            Dim objField As ViewField
            
            If intIndex > 0 Then
            
                Set objField = objView.GetViewFields(intIndex)
                .SortField = objField.ViewTableField
                
            End If
            
        End With
    End If
    
    Set GetViewSort = objSort
    
End Function

Private Sub chkMultipleFilters_Click()
                            
    picMultipleFilters.Visible = (chkMultipleFilters.Value = vbChecked)
    If chkMultipleFilters.Value = vbChecked Then
        objView.SetFieldFilters Nothing
    End If
    
End Sub

Private Sub cmdAddToList_Click()
    
    On Error GoTo ErrorHandler
    
    If Not IsValidFieldFilter Then
        Exit Sub
    End If
    
    Dim objViewFilter As ViewFilter
    Set objViewFilter = GetViewFilterFromUI
    
    Dim objViewField As ViewField
    Set objViewField = objView.GetViewFields(cboFilterColumn.ListIndex)
    
    AddViewFilterToView objViewFilter
    AddViewFilterToListView objViewFilter, objViewField
    
    cmdRemove.Enabled = True
    If lvwFilter.ListItems.Count > 0 Then
        chkMultipleFilters.Enabled = False
    End If
    cboFilterColumn.ListIndex = 0
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

'Abstract   : Add ViewFilter to current View object
Private Sub AddViewFilterToView(ByRef ViewFilter As ViewFilter)
            
    Dim objFilters As Collection
    Set objFilters = objView.GetFieldFilters
    If objFilters Is Nothing Then
        Set objFilters = New Collection
    End If
    objFilters.Add ViewFilter
    objView.SetFieldFilters objFilters
    
End Sub

Private Sub AddViewFilterToListView(ByRef ViewFilter As ViewFilter, Optional ByVal ViewField As ViewField = Nothing)
    
    Dim Item  As ListItem
    Set Item = lvwFilter.ListItems.Add(lvwFilter.ListItems.Count + 1, , ViewFilter.Filter.FieldAlias)
            
    With Item
        
        .ListSubItems.Add , , GetDataTypeName(ViewFilter.Filter.DataType)
        .ListSubItems.Add , , GetOperatorName(ViewFilter.Operator, ViewFilter.Filter.DataType)
        If Not ViewField Is Nothing Then
            If ViewFilter.Filter.UnitGroup > 0 Then
                Dim strUnit As String
                If Trim$(ViewField.UnitName) = "" Then
                    strUnit = Trim(ViewField.ViewTableField.DefaultUnit)
                Else
                    strUnit = Trim(ViewField.UnitName)
                End If
                .ListSubItems.Add , , objUnit.ConvertFromSI(ViewFilter.Filter.Table.SQLTableName, ViewFilter.Filter.SQLFieldName, ViewFilter.Value, strUnit)
                .ListSubItems.Add , , strUnit
            Else
                .ListSubItems.Add , , ViewFilter.Value
            End If
        Else
            If ViewFilter.Filter.UnitGroup > 0 Then
                .ListSubItems.Add , , objUnit.ConvertFromSI(ViewFilter.Filter.Table.SQLTableName, ViewFilter.Filter.SQLFieldName, ViewFilter.Value, ViewFilter.Filter.DefaultUnit)
            Else
                .ListSubItems.Add , , ViewFilter.Value
            End If
            If ViewFilter.Filter.UnitGroup > 0 Then
                .ListSubItems.Add , , Trim(ViewFilter.Filter.DefaultUnit)
            End If
        End If
                    
'        If ViewFilter.Filter.UnitGroup > 0 Then
'
'            Dim objViewFields As Collection, objViewField As ViewField
'            Set objViewFields = objView.GetViewFields
'            Set objViewField = objViewFields(ViewFilter.Filter.Table.SQLTableName & "-" & ViewFilter.Filter.SQLFieldName)
'            If Trim$(objViewField.UnitName) <> "" Then
'                .ListSubItems.Add , , Trim$(objViewField.UnitName)
'            Else
'                .ListSubItems.Add , , Trim$(objViewField.ViewTableField.DefaultUnit)
'            End If
'
'        End If
        
    End With
            
End Sub

Private Function IsValidFieldFilter() As Boolean
    
    IsValidFieldFilter = False
    
    If Trim$(cboFilterColumn.Text) = "" Then
        MsgBox "Invalid column value.", vbExclamation, MESSAGE_BOX_CAPTION
        cboFilterColumn.SetFocus
        Exit Function
    End If
    
    If Trim$(cboFilterCondition.Text) = "" Then
        MsgBox "Invalid filter condition.", vbExclamation, MESSAGE_BOX_CAPTION
        cboFilterCondition.SetFocus
        Exit Function
    End If
    
    Dim lngColumnIndex As Long
    lngColumnIndex = GetComboBoxListIndexByValue(cboFilterColumn, cboFilterColumn.Text)
                
    If lngColumnIndex < 1 Then
        MsgBox "Please select column from list.", vbExclamation, MESSAGE_BOX_CAPTION
        cboFilterColumn.SetFocus
        Exit Function
    End If
    
    Dim lngOperatorIndex As Long
            
    lngOperatorIndex = GetComboBoxListIndexByValue(cboFilterCondition, cboFilterCondition.Text)
    
    If lngOperatorIndex = -1 Then
        MsgBox "Please select operator from list.", vbExclamation, MESSAGE_BOX_CAPTION
        cboFilterCondition.SetFocus
        Exit Function
    End If
    
    Dim objViewField As ViewField
    Set objViewField = objView.GetViewFields(lngColumnIndex)
    
    If objViewField.ViewTableField.DataType = DataTypeDecimal _
        Or objViewField.ViewTableField.DataType = DataTypeFloatingPoint _
        Or objViewField.ViewTableField.DataType = DataTypeInteger Then
        
        If Not IsNumeric(txtFilterValue.Text) Then
            MsgBox "Please enter a numeric value.", vbExclamation, MESSAGE_BOX_CAPTION
            txtFilterValue.SetFocus
            Exit Function
        End If
    
    ElseIf objViewField.ViewTableField.DataType = DataTypeDate Then
        
        If Not IsDate(txtFilterValue.Text) Then
            MsgBox "Please enter a date.", vbExclamation, MESSAGE_BOX_CAPTION
            txtFilterValue.SetFocus
            Exit Function
        End If
        
    End If
        
    IsValidFieldFilter = True
    
End Function

Private Function GetViewFilterFromUI() As ViewFilter
    
    Dim lngOperatorIndex As Long
    lngOperatorIndex = GetComboBoxListIndexByValue(cboFilterCondition, cboFilterCondition.Text)
                
    Dim lngColumnIndex As Long
    lngColumnIndex = GetComboBoxListIndexByValue(cboFilterColumn, cboFilterColumn.Text)
    Dim objViewField As ViewField
    Set objViewField = objView.GetViewFields(lngColumnIndex)
    
    Dim objViewFilter As ViewFilter
    Set objViewFilter = New ViewFilter
    With objViewFilter
        .Filter = objViewField.ViewTableField
        .Operator = lngOperatorIndex
        If .Filter.UnitGroup > 0 Then
            Dim varValue As Variant
            varValue = Trim(txtFilterValue.Text)
            Dim strUnitName As String
            strUnitName = lblUnit.Caption ' IIf(objViewField.UnitName = "", .Filter.DefaultUnit, objViewField.UnitName)
            varValue = objUnit.ConvertToSI(.Filter.Table.SQLTableName, .Filter.SQLFieldName, varValue, strUnitName)
            .Value = varValue
        Else
            .Value = Trim(txtFilterValue.Text)
        End If
    End With
    
    Set GetViewFilterFromUI = objViewFilter
    
End Function

Private Sub SetViewFilterToUI(ByRef ViewFilter As ViewFilter)
    
    With ViewFilter
        txtDataType.Text = GetDataTypeName(ViewFilter.Filter.DataType)
        cboFilterColumn.ListIndex = GetComboBoxListIndexByValue(cboFilterColumn, .Filter.FieldAlias)
        cboFilterCondition.ListIndex = .Operator
        
            
        If .Filter.UnitGroup > 0 Then
            txtFilterValue.Text = objUnit.ConvertFromSI(.Filter.Table.SQLTableName, .Filter.SQLFieldName, .Value, .Filter.DefaultUnit)
'            Dim objViewFields As Collection, objViewField As ViewField
'            Set objViewFields = objView.GetViewFields
'            Set objViewField = objViewFields(ViewFilter.Filter.Table.SQLTableName & "-" & ViewFilter.Filter.SQLFieldName)
            lblUnit.Visible = True
            lblUnit.Caption = ViewFilter.Filter.DefaultUnit
            
        Else
            txtFilterValue.Text = .Value
            lblUnit.Visible = False
            
        End If
        
    End With
    
End Sub

Private Sub cmdCancel_Click()
    blnIsCancel = True
End Sub

'Abstract   : Copy content of data grid to clipboard
Private Sub CopyToClipboard()
    
    On Error GoTo ErrorHandler
    
    MousePointer = vbHourglass
    
    Dim objReader As ExportReader
    Set objReader = New ExportReader
    objReader.Init Nothing, objView
    
    Dim varHeader() As Variant
    varHeader = objReader.GetHeaderLine
    
    Dim varUnit() As Variant
    varUnit = objReader.GetUnitLine
    
    ConstructClipboardHeader varHeader, varUnit
         
    Dim i As Integer, j As Long
        
    For j = 0 To lngResultCount - 1
        
        For i = 0 To tdgResult.Columns.Count - 1
            If i > 0 Then strClipBoard = strClipBoard & vbTab
            strClipBoard = strClipBoard & tdgResult.Columns(i).CellText(j)
        Next i
        
        strClipBoard = strClipBoard & vbCrLf
        
    Next j
    
    Clipboard.Clear
    Clipboard.SetText strClipBoard
    
    MousePointer = vbDefault
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub cmdCopy_Click()
    
    CopyToClipboard
    
End Sub

Private Sub cmdDuplicate_Click()
    
    On Error GoTo ErrorHandler
    
    Dim intCount As Integer
    intCount = tdgAdvanced.SelBookmarks.Count
    
    If intCount = 0 Then
        MsgBox "Please select one or more row(s) to duplicate.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim i As Integer, objViewField As ViewField
    For i = 0 To intCount - 1
                
        Set objViewField = objViewFields.Item(tdgAdvanced.SelBookmarks(i) + 1)
        objView.CreateDuplicateField objViewField
                
    Next i
    
    RefreshAdvancedTab
            
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub



'Abstract   : Export the query into a selected format
Private Sub cmdExport_Click()
    
    On Error GoTo ErrorHandler
    
    If Not ValidateExport Then
        Exit Sub
    End If
    
    MousePointer = vbHourglass
    
    Dim blnIsResult As Boolean
    blnIsResult = objView.HasProducedData
            
    'get data
    Dim adr As ADODB.Recordset, lngRecCount As Long
    Set adr = objDataLoader.GetDataSet(objView, , lngRecCount)
    
    objView.HasProducedData = blnIsResult
    
    If lngRecCount = 0 Then
        MousePointer = vbDefault
        MsgBox "There is no data to export.", vbInformation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    With pgbMain
        .Visible = True
        .Min = 0
        .Max = lngRecCount + IIf(chkShowHeader.Value = vbChecked, 1, 0) + IIf(chkShowUnit.Value = vbChecked, 1, 0)
        .Value = 0
    End With
    
    tlbMain.Enabled = False
    tabMain.Enabled = False
    cmdCancel.Enabled = True
    blnIsCancel = False
                               
    'define export object
    Set objExport = New Export
    
    With objExport
        
        .Init adr, objView, (chkShowHeader.Value = vbChecked), (chkShowUnit.Value = vbChecked)
        
        'define formatter
        Dim objExporter As ExportFormatInterface
        Set objExporter = objFactory.GetFormatterObject(cboFormat.Text)
        .SetExportFormat objExporter
        
        'define writer
        Dim objWriter As ExportWriterInterface
        Set objWriter = objFactoryWriter.GetWriterObject(cboDestination.Text)
        objWriter.FileName = txtFileName.Text
        .SetExportWriter objWriter
        
        If objView.IsPivot = True Then
            .ExportPrivot txtFileName.Text
            ShellExecute 0&, vbNullString, Trim$(txtFileName.Text), vbNullString, "", SW_SHOWNORMAL
            
            'clean up
            Set objExport = Nothing
            Set objWriter = Nothing
            Set objExporter = Nothing
                    
            pgbMain.Visible = False
            cmdCancel.Enabled = False
            tlbMain.Enabled = True
            tabMain.Enabled = True
            MousePointer = vbDefault
    
            Exit Sub
        Else
            'do export
            .Export
        End If
'        'do export
'        .Export
        
    End With
    
    pgbMain.Visible = False
            
    'clean up
    Set objExport = Nothing
    Set objWriter = Nothing
    Set objExporter = Nothing
            
    cmdCancel.Enabled = False
    tlbMain.Enabled = True
    tabMain.Enabled = True
    MousePointer = vbDefault
    
    If blnIsCancel Then
        MsgBox "Process was cancelled.", vbInformation, MESSAGE_BOX_CAPTION
    Else
        If cboDestination.ListIndex = 2 Then    'excel
            Excel.ClipboardToExcel
        End If
        If chkOpenFile.Enabled Then
            If chkOpenFile.Value = vbChecked Then
                On Error Resume Next
                ShellExecute 0&, vbNullString, Trim$(txtFileName.Text), vbNullString, "", SW_SHOWNORMAL
                On Error GoTo 0
            Else
                MsgBox "Process completed.", vbInformation, MESSAGE_BOX_CAPTION
            End If
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    tlbMain.Enabled = True
    tabMain.Enabled = True
    pgbMain.Visible = False
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Function ValidateExport() As Boolean

    ValidateExport = False
    
    If fraFileName.Enabled Then
        If Trim$(txtFileName.Text) = "" Then
            MsgBox "Please enter a file name.", vbExclamation, MESSAGE_BOX_CAPTION
            txtFileName.SetFocus
            Exit Function
        End If
        
        If Dir$(txtFileName.Text) <> "" Then
            If vbYes <> MsgBox("File '" & Trim$(txtFileName.Text) & "' already exists. Do you want to replace it?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
                txtFileName.SetFocus
                Exit Function
            End If
        End If
    End If
    
    ValidateExport = True
    
End Function

Private Sub cmdFileName_Click()
    
    On Error GoTo ErrorHandler
    
    'define formatter
    Dim objExporter As ExportFormatInterface
    Set objExporter = objFactory.GetFormatterObject(cboFormat.Text)
    
    'define dialog filter
    cdgFileName.FileName = Trim$(txtFileName.Text)
    cdgFileName.Filter = "Recommended extension (" & objExporter.RecommendedExtension & ")|" & objExporter.RecommendedExtension
    If objExporter.RecommendedExtension <> "*.txt" Then
        cdgFileName.Filter = cdgFileName.Filter & "|Text Files (*.txt)|*.txt"
    End If
    cdgFileName.Filter = cdgFileName.Filter & "|All Files (*.*)|*.*"
    cdgFileName.ShowSave
                
    If Trim$(cdgFileName.FileName) <> "" Then
        txtFileName.Text = cdgFileName.FileName
    End If
    txtFileName.SetFocus
    
    Set objExporter = Nothing
    
    Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Function IsGridColumnSelected(ByRef Grid As Object) As Boolean
    
    IsGridColumnSelected = True
    
    If Grid.SelStartCol = -1 Then
        
        MsgBox "Please select one or more column(s).", vbExclamation, MESSAGE_BOX_CAPTION
        IsGridColumnSelected = False
        
    End If
    
End Function

Private Sub DoRefresh()
    
    On Error GoTo ErrorHandler
    
    'input validation
    If Trim$(cboMaxRow.Text) = "" Then
        MsgBox "Please enter maximum row.", vbExclamation, MESSAGE_BOX_CAPTION
        cboMaxRow.SetFocus
        Exit Sub
    End If
            
    RefreshResultTab
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub cmdRefresh_Click()
    
    objDataLoader.RefreshMethod = 2
    DoRefresh
    
End Sub

Private Sub cmdRefreshMenu_Click()
    
    PopupMenu mnuRefresh
    
End Sub

Private Sub cmdShowGraph_Click()
    
    On Error GoTo ErrorHandler
    
    If Not IsEntryValid Then
        Exit Sub
    End If
            
    MousePointer = vbHourglass
    
    'get field index for axes-y and grouping (which are fixed)
    Dim i As Integer, j As Integer, k As Integer
    Dim intYFieldIndex As Integer, intXFieldIndex As Integer
    intYFieldIndex = cboAxesY.ItemData(cboAxesY.ListIndex)
    intXFieldIndex = cboAxesX.ItemData(cboAxesX.ListIndex)
    Dim blnHaveGrouping As Boolean
    blnHaveGrouping = (cboGroupBy.ListIndex > -1)
    Dim intGroupIndex As Integer
    If blnHaveGrouping Then
        intGroupIndex = cboGroupBy.ItemData(cboGroupBy.ListIndex)
    End If
    
    'retrieve data
    Dim objFields As Collection
    Set objFields = objView.GetViewFields()
    Dim blnIsResult As Boolean, blnIsDirty As Boolean
    blnIsDirty = objView.IsDirty
    blnIsResult = objView.HasProducedData
    If blnHaveGrouping Then
        Dim objSort As ViewSort
        Set objSort = New ViewSort
        With objSort
            .SortField = objFields(intGroupIndex + 1).ViewTableField
        End With
        Dim objSorts As Collection
        Set objSorts = New Collection
        objSorts.Add objSort
        Dim objOldSorts As Collection
        Set objOldSorts = objView.GetSortFields
        Dim obj As ViewSort
        For Each obj In objOldSorts
            If obj.SortField.Table.SQLTableName <> objSort.SortField.Table.SQLTableName _
                Or obj.SortField.SQLFieldName <> objSort.SortField.SQLFieldName Then
                objSorts.Add obj
            End If
        Next obj
        objView.SetSortFields objSorts
    End If
    Dim objData As ADODB.Recordset
    Set objData = objDataLoader.GetDataSet(objView)
    objView.HasProducedData = blnIsResult
    objView.IsDirty = blnIsDirty
    If blnHaveGrouping Then
        objView.SetSortFields objOldSorts
    End If
    Dim objReader As ExportReader
    Set objReader = New ExportReader
    objReader.Init objData, objView
    
    'define unit for axes
    Dim objViewField As ViewField, strUnitY As String, strUnitX As String
    Set objViewField = objViewFields(intYFieldIndex + 1)
    strUnitY = IIf(Trim$(objViewField.UnitName) = "", objViewField.ViewTableField.DefaultUnit, objViewField.UnitName)
    Set objViewField = objViewFields(intXFieldIndex + 1)
    strUnitX = IIf(Trim$(objViewField.UnitName) = "", objViewField.ViewTableField.DefaultUnit, objViewField.UnitName)
    
    'build series from data
    Dim dblMaxX As Double, dblMinX As Double, dblMaxY As Double, dblMinY As Double, blnHasData As Boolean, varLine() As Variant
    Dim blnMaxX As Boolean, blnMinX As Boolean, blnMaxY As Boolean, blnMinY As Boolean, objPoint As CSeriesPoint, strCurrentGroup
    Dim objSeries As CSeries, intSeriesIndex As Integer, strKey As String, intColorIndex As Integer
        
    frmGraph.Init objTemplateManager, objTemplate, objView, frmDialog, Me
    'frmGraph.ClearSeriesPoints
    Dim objTemp As TemplateManager
    Set objTemp = objTemplateManager
    objTemp.SetGraphAttribute objTemplate, frmGraph.grpMain, blnGraphAttributeChanges
    
    Do While Not objReader.EOF
    
        'if grouping changes, create one set of series with new shape (max 16)
        varLine = objReader.GetLine()
        If blnHaveGrouping Then
            If UCase$(Trim$(strCurrentGroup)) <> UCase$(Trim$(CStr(varLine(intGroupIndex) & ""))) Then
                Set objSeries = Nothing
                
                'change index for series' shape
                k = k + 1
                If k > 16 Then
                    k = 1
                End If
                
                'change index for color
                If strCurrentGroup <> "" Then
                    intColorIndex = intColorIndex + 1
                    If intColorIndex > SERIES_COLOR_MAX Then
                        intColorIndex = 0
                    End If
                End If
                
                strCurrentGroup = CStr(varLine(intGroupIndex) & "")
                intSeriesIndex = intSeriesIndex + 1
            End If
        Else
            k = 1
            intSeriesIndex = 1
        End If
        
        'iterate through columns for x axes and plot series for each of it
        If Not ((Trim$(varLine(intYFieldIndex)) = "") Or (Trim$(varLine(intXFieldIndex) & "") = "")) Then
                        
            blnHasData = True
            
            'create series if necessary
            If objSeries Is Nothing Then
                If intSeriesIndex <= frmGraph.grpMain.Series.Count Then
                    Set objSeries = frmGraph.grpMain.Series(intSeriesIndex)
                Else
                    Set objSeries = frmGraph.grpMain.Series.Add("", "")
                    objSeries.SeriesShape = k
                    objSeries.SeriesShapeColor = AvailableColor(intColorIndex) ' GRAPH_COLOR
                End If
                objSeries.SeriesLabel = ""
                If blnHaveGrouping Then
                    objSeries.SeriesLabel = Trim$(varLine(intGroupIndex))
                Else
                    objSeries.SeriesLabel = "All"
                End If
            End If
            
            'create one series point
            strKey = Trim$(varLine(intYFieldIndex)) & Trim$(varLine(intXFieldIndex))
            Set objPoint = objSeries.SeriesPoints.Add(CDbl(varLine(intXFieldIndex)), CDbl(varLine(intYFieldIndex)), strKey)
            objSeries.XLabel = cboAxesX.List(cboAxesX.ListIndex)
            objSeries.YLabel = cboAxesY.List(cboAxesY.ListIndex)
            objSeries.XUOM = Trim$(strUnitX)
            objSeries.YUOM = Trim$(strUnitY)
            
            'get maximum and minimum for x and y axes
            If CDbl("0" & varLine(intYFieldIndex)) < dblMinY Or Not blnMinY Then
                dblMinY = CDbl(varLine(intYFieldIndex))
                blnMinY = True
            ElseIf CDbl("0" & varLine(intYFieldIndex)) > dblMaxY Or Not blnMaxY Then
                dblMaxY = CDbl(varLine(intYFieldIndex))
                blnMaxY = True
            End If
            If CDbl("0" & varLine(intXFieldIndex)) < dblMinX Or Not blnMinX Then
                dblMinX = CDbl(varLine(intXFieldIndex))
                blnMinX = True
            ElseIf CDbl("0" & varLine(intXFieldIndex)) > dblMaxX Or Not blnMaxX Then
                dblMaxX = CDbl(varLine(intXFieldIndex))
                blnMaxX = True
            End If
        End If
    Loop
    
    'remove series without points
    For i = frmGraph.grpMain.Series.Count To 1 Step -1
        If frmGraph.grpMain.Series(i).SeriesPoints.Count = 0 Then
            frmGraph.grpMain.Series.Remove i
        End If
    Next i
        
    objData.Close
    Set objData = Nothing
    Set objReader = Nothing
    
    If Not blnHasData Then
        MousePointer = vbDefault
        MsgBox "There is no data.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
            
    'set axes ranges if it has not been persisted or new data plotted outside persisted view
    If (Not blnGraphAttributeChanges) _
        Or (dblMaxX >= frmGraph.grpMain.XAxis.Max) _
        Or (dblMaxY >= frmGraph.grpMain.YAxis.Max) _
        Or (dblMinX <= frmGraph.grpMain.XAxis.Min) _
        Or (dblMinY <= frmGraph.grpMain.YAxis.Min) Then     'if graph attribute is not persisted, set to default
        frmGraph.SetUnitAxis dblMaxX, dblMinX, dblMaxY, dblMinY
    End If
    
    'set axes caption
    With frmGraph.grpMain
        .YAxisLabel.Caption = cboAxesY.List(cboAxesY.ListIndex) & " (" & Trim$(strUnitY) & ")"
        .XAxisLabel.Caption = cboAxesX.List(cboAxesX.ListIndex) & " (" & Trim$(strUnitX) & ")"
        .TrendLabelContents = tlGradient
        .TrendLabelUnits = Trim$(strUnitX) & "/" & Trim$(strUnitY)
    End With
    
    'show graph
    objView.GraphControl = frmGraph.grpMain
    frmGraph.Caption = Caption & " Graph"
    frmGraph.grpMain.AllowDynamicSelection = True
    frmGraph.grpMain.Refresh
    frmGraph.Show ', Me
    
    MousePointer = vbDefault
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Function IsEntryValid() As Boolean
    
    IsEntryValid = False
    If cboAxesX.ListIndex = -1 Then
        MsgBox "Please select a column for Axes (X).", vbExclamation, MESSAGE_BOX_CAPTION
        cboAxesX.SetFocus
        Exit Function
    End If
    If cboAxesY.ListIndex = -1 Then
        MsgBox "Please select a column for Axes (Y).", vbExclamation, MESSAGE_BOX_CAPTION
        cboAxesY.SetFocus
        Exit Function
    End If
'    If lstAxesX.SelCount = 0 Then
'        MsgBox "Please select column(s) for Axes (X).", vbExclamation, MESSAGE_BOX_CAPTION
'        lstAxesX.SetFocus
'        Exit Function
'    End If
    IsEntryValid = True
    
End Function

Private Sub cmdSQL_Click()
    
    On Error GoTo ErrorHandler
    
    Dim frm As frmDlgSQL
    Set frm = New frmDlgSQL
    
    frm.txtSQL.Text = objDataLoader.MakeSQL(objView, 0)
    frm.Show vbModal, Me
                  
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub cmdRemove_Click()
    
    On Error GoTo ErrorHandler
    
    If lvwFilter.SelectedItem Is Nothing Then
        Exit Sub
    End If
    
    Dim lngDeletedIndex As Long
    lngDeletedIndex = lvwFilter.SelectedItem.Index
    
    lvwFilter.ListItems.Remove lngDeletedIndex
        
    Dim objViewFilters As Collection
    Set objViewFilters = objView.GetFieldFilters
    
    objViewFilters.Remove lngDeletedIndex
    objView.SetFieldFilters objViewFilters
    
    If objViewFilters.Count = 0 Then
        cmdRemove.Enabled = False
        chkMultipleFilters.Enabled = True
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub MoveAdvanceGridRow(ByVal Direction As MoveDirection)
    
    On Error GoTo ErrorHandler
    
    Dim intCount As Integer
    intCount = tdgAdvanced.SelBookmarks.Count
    
    If intCount = 0 Then
        MsgBox "Please select one or more columns(s) to move.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    Dim objArr As XArrayDB
    Set objArr = tdgAdvanced.Array
    
    'calculate offset
    Dim Offset As Integer
    If Direction = MovePreviousColumn Then
        Offset = -1
    ElseIf Direction = MoveNextColumn Then
        Offset = 1
    ElseIf Direction = MoveFirstColumn Then
        Offset = -tdgAdvanced.SelBookmarks(0)
    ElseIf Direction = MoveLastColumn Then
        Offset = objArr.UpperBound(1) - tdgAdvanced.SelBookmarks(intCount - 1)
    Else
        Exit Sub
    End If
                                
    If tdgAdvanced.SelBookmarks(0) + Offset < 0 Or tdgAdvanced.SelBookmarks(intCount - 1) + Offset > objArr.UpperBound(1) Then
        Exit Sub
    End If
                
    Dim objBookmarks As Collection
    Set objBookmarks = New Collection
    
    Dim objViewFields As Collection, objViewField As ViewField
    Set objViewFields = objView.GetViewFields
    
    Dim i As Integer, j As Integer
    Dim intTo As Integer, intFrom As Integer, varTemp As Variant
    For i = 0 To intCount - 1
                                                                                    
        If Offset < 0 Then
            intFrom = CInt(tdgAdvanced.SelBookmarks(i))
            intTo = intFrom + Offset
            objArr.InsertRows intTo
        Else
            intFrom = CInt(tdgAdvanced.SelBookmarks(intCount - 1 - i))
            intTo = intFrom + Offset
            objArr.InsertRows intTo + 1
        End If
                        
        For j = 0 To tdgAdvanced.Columns.Count - 1
            If Offset < 0 Then
                objArr.Value(intTo, j) = objArr.Value(intFrom + 1, j)
            Else
                objArr.Value(intTo + 1, j) = objArr.Value(intFrom, j)
            End If
        Next j
        
        If Offset < 0 Then
            objArr.DeleteRows intFrom + 1
        Else
            objArr.DeleteRows intFrom
        End If
        
        objBookmarks.Add intTo
                                        
        Set objViewField = objViewFields(intFrom + 1)
        objView.SetFieldSequence objViewField, intTo + 1
                
    Next i
            
    tdgAdvanced.Array = objArr
    tdgAdvanced.ReBind
        
    tdgAdvanced.Scroll 0, Offset
    
    For i = 1 To intCount
        If Offset < 0 Then
            tdgAdvanced.SelBookmarks.Add objBookmarks(i)
        Else
            tdgAdvanced.SelBookmarks.Add objBookmarks(intCount + 1 - i)
        End If
    Next i
    
    blnIsViewFieldsDirty = True
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub Form_Load()
    
    On Error GoTo ErrorHandler
    
    MousePointer = vbHourglass
    
    ReDim strWellFilters(0)
    blnIsViewFieldsDirty = True
    Set objSelectedWellIndex = New Collection
    SetSeriesColor
    
    SetTreeViewStyle tvwDataSelector
    SetTreeViewStyle tvwColumns
    
    MakeListViewColumn
    MakeTDBGridColumn
    
    picSplitterColumn.Move tvwColumns.Left + tvwColumns.Width, tvwColumns.Top, SPLT_WDTH
    picSplitterWell.Move tvwDataSelector.Left + tvwDataSelector.Width, tvwDataSelector.Top, SPLT_WDTH
    
    'create objects
    Set objFactory = New ExportFormatFactory
    Set objFactoryWriter = New ExportWriterFactory
    Set objTemplateManager = New TemplateManager
    Set objDataLoader = New DataLoader
    Set objUnit = New Unit
    Set frmDialog = New frmDlgOpenSave
    frmDialog.RecordType = RECORD_TYPE
    Load frmGraph
    LoadView
    
    SetFormCaption
    
    If gblnIsReadOnly Then
        DisableSaveButtons
    End If
            
    MousePointer = vbDefault
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description & vbCrLf & "Source: " & Err.Source, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub SetTreeViewStyle(ByRef TreeView As TreeView)
    
    Dim lngStyle As Long, lngResult As Long
    lngStyle = GetWindowLong(TreeView.Hwnd, GWL_STYLE)
    lngResult = SetWindowLong(TreeView.Hwnd, GWL_STYLE, lngStyle Or TVS_CHECKBOXES)
    
End Sub

Private Sub SetSeriesColor()
    
    AvailableColor(0) = &H80
    AvailableColor(1) = vbRed
    AvailableColor(2) = vbBlue
    AvailableColor(3) = vbGreen
    AvailableColor(4) = vbGrayed
    AvailableColor(5) = vbCyan
    
End Sub

Private Sub LoadView()
    
    Set objSelectedWellIndex = New Collection
    
    'get current template and load it to view
    If Not objView Is Nothing Then
        objView.Terminate
        Set objView = Nothing
    End If
    
    Set objView = objTemplateManager.LoadView(objTemplate)
    Set objViewFields = objView.GetViewFields
    'start in wells tab
    MakeInvisibleAll
    
    'update tabs
    If objView.IsByWell Then
        If tabMain.Tabs.Count = 7 Then
            tabMain.Tabs.Add 1, TAB_KEY_WELLS, "Wells"
        End If
        picWells.Visible = True
        SetToolbarButtonStatus tlbMain, "1111|0|0|0000|0|0"
        RefreshWellsTab
    Else
        If tabMain.Tabs.Count > 6 Then
            tabMain.Tabs.Remove 1
        End If
        picColumns.Visible = True
        SetToolbarButtonStatus tlbMain, "1111|1|0|0000|0|0"
    End If
    
    If gblnIsReadOnly Then
        DisableSaveButtons
    End If
    
    blnIsChangeTabUsingCode = True
    tabMain.Tabs(1).Selected = True
    blnIsChangeTabUsingCode = False
                                    
    RefreshColumnsTab
    RefreshFilterTab
    RefreshGraphTab
    RefreshExportTab
                            
    PopulateComboBoxWithViewFields cboFilterColumn
    
    'default rows
    cboMaxRow.ListIndex = 1
    SetOLEDataGridColumns tdgResult, 0
    
    objView.IsDirty = False
    objView.HasProducedData = False
    blnIsViewFieldsDirty = True
                
    Dim objTemp As TemplateManager
    Set objTemp = objTemplateManager
            
    Unload frmGraph
    Load frmGraph
    'frmGraph.Init objTemplateManager, objTemplate, objView, frmDialog, Me
    'objTemp.SetGraphAttribute objTemplate, frmGraph.grpMain, blnGraphAttributeChanges
    
    
End Sub

Public Sub SetFormCaption()
    
    Caption = FORM_CAPTION & " - " & objTemplate.CustomName
    
End Sub

Private Sub RefreshWellsTab()

    PopulateDataSelector
    ConstructDataSelectorGrid
    
    'SetWellFilters
    CheckDefaultWell
                
End Sub

Private Sub ConstructDataSelectorGrid()
                        
    lvwSelectedWell.ListItems.Clear
    
End Sub

Private Sub RefreshColumnsTab()
    
    PopulateColumns
    SetViewFields
    
End Sub

Private Sub RefreshGraphTab()
    
    Dim objFields As Collection
    Set objFields = objView.GetViewFields()
    lstAxesX.Clear
    cboAxesX.Clear
    cboAxesY.Clear
    cboGroupBy.Clear
    Dim objField As ViewField, i As Integer
    For Each objField In objFields
        If objField.ViewTableField.DataType = DataTypeString _
            Or objField.ViewTableField.DataType = DataTypeLongString Then
            cboGroupBy.AddItem objField.ViewTableField.FieldAlias
            cboGroupBy.ItemData(cboGroupBy.NewIndex) = i
        End If
        If objField.ViewTableField.DataType = DataTypeDecimal _
            Or objField.ViewTableField.DataType = DataTypeFloatingPoint _
            Or objField.ViewTableField.DataType = DataTypeInteger Then
            
            lstAxesX.AddItem objField.ViewTableField.FieldAlias
            lstAxesX.ItemData(lstAxesX.NewIndex) = i
            
            cboAxesX.AddItem objField.ViewTableField.FieldAlias
            cboAxesX.ItemData(cboAxesX.NewIndex) = i
        End If
        If objField.ViewTableField.UnitGroup = 105 Then
            cboAxesY.AddItem objField.ViewTableField.FieldAlias
            cboAxesY.ItemData(cboAxesY.NewIndex) = i
        End If
        i = i + 1
    Next objField
    Set objFields = Nothing
    
    If Not objView.AxesY Is Nothing Then
        For i = 0 To cboAxesY.ListCount - 1
            If objViewFields(cboAxesY.ItemData(i) + 1).Sequence = objView.AxesY.Sequence Then
                cboAxesY.ListIndex = i
            End If
        Next i
    End If
    
    Dim objAxesX As Collection
    Set objAxesX = objView.GetAxesX()
    If Not objAxesX Is Nothing Then
        For Each objField In objAxesX
            For i = 0 To lstAxesX.ListCount - 1
                If lstAxesX.ItemData(i) + 1 = objField.Sequence Then
                    lstAxesX.Selected(i) = True
                End If
                If cboAxesX.ItemData(i) + 1 = objField.Sequence Then
                    cboAxesX.ListIndex = i
                End If
            Next i
        Next objField
    End If
    If Not objView.GraphGrouping Is Nothing Then
        For i = 0 To cboGroupBy.ListCount - 1
            If objViewFields(cboGroupBy.ItemData(i) + 1).Sequence = objView.GraphGrouping.Sequence Then
                cboGroupBy.ListIndex = i
            End If
        Next i
    End If
    
End Sub

Private Sub RefreshExportTab()
    
    ArrayOfStringToComboBox objFactory.GetAllFormats, cboFormat
    ArrayOfStringToComboBox objFactoryWriter.GetAllWriters, cboDestination
    
    txtFileName.Text = objView.ExportFileName
    cboFormat.ListIndex = GetComboBoxListIndexByValue(cboFormat, objTemplate.ExportFormat)
    If cboFormat.ListIndex = -1 Then
        cboFormat.ListIndex = 0
    End If
    cboDestination.ListIndex = GetComboBoxListIndexByValue(cboDestination, objView.Destination)
    If cboDestination.ListIndex = -1 Then
        cboDestination.ListIndex = 0
    End If
    chkShowUnit.Value = IIf(objView.IsUnit, vbChecked, vbUnchecked)
    chkShowHeader.Value = IIf(objView.IsHeader, vbChecked, vbUnchecked)

End Sub

Private Sub RefreshAdvancedTab()
    
    Const COLUMN_COUNT As Integer = 7
    
    Dim objTemp As Collection
    'ResetColumnsPosition tdgAdvanced, objTemp  ' Nothing
    
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim objArrDB As XArrayDB
    Set objArrDB = New XArrayDB
    
    'objArrDB.ReDim 0, objViewFields.Count - 1, 0, 6
        
    objArrDB.ReDim 0, objViewFields.Count - 1, 0, 7
        
    Dim i As Long, objViewField As ViewField
    
    i = 0
    For Each objViewField In objViewFields
'EAN, 15 Jan 2016
'sisipkan code untuk tambah kolom ShowUnit
        With objViewField
            objArrDB.Value(i, 0) = .ViewTableField.FieldAlias
            If .ViewTableField.UnitGroup > 0 Then
                If .UnitName = "" Then
                    objArrDB.Value(i, 1) = "<default>"
                Else
                    objArrDB.Value(i, 1) = .UnitName
                End If
            End If
'EAN, 15 Jan 2016
'sisipkan code untuk tambah kolom ShowUnit
            If .ViewTableField.UnitGroup > 1 Then
                objArrDB.Value(i, 2) = .ShowUnit
            End If
            objArrDB.Value(i, 3) = IIf(Trim$(.FieldAlias) <> "", .FieldAlias, .ViewTableField.FieldAlias)
            If Trim$(.FormatString) = STRING_DEFAULT Then
                If Trim$(.ViewTableField.FormatString) <> "" Then
                    objArrDB.Value(i, 4) = .ViewTableField.FormatString
                Else
                    objArrDB.Value(i, 4) = ""
                End If
            Else
                objArrDB.Value(i, 4) = .FormatString
            End If
            objArrDB.Value(i, 5) = IIf(.MaxLength > 0, .MaxLength, "")
            objArrDB.Value(i, 6) = .StartInNewLine
            objArrDB.Value(i, 7) = .SuppressDuplicate
        End With
'EAN, 15 Jan 2016
'remark original code
'        With objViewField
'            objArrDB.Value(i, 0) = .ViewTableField.FieldAlias
'            If .ViewTableField.UnitGroup > 0 Then
'                If .UnitName = "" Then
'                    objArrDB.Value(i, 1) = "<default>"
'                Else
'                    objArrDB.Value(i, 1) = .UnitName
'                End If
'            End If
'            objArrDB.Value(i, 2) = IIf(Trim$(.FieldAlias) <> "", .FieldAlias, .ViewTableField.FieldAlias)
'            'objArrDB.Value(i, 3) = IIf(Trim$(.FormatString) <> "", .FormatString, .ViewTableField.FormatString)
'            If Trim$(.FormatString) = STRING_DEFAULT Then
'                If Trim$(.ViewTableField.FormatString) <> "" Then
'                    objArrDB.Value(i, 3) = .ViewTableField.FormatString
'                Else
'                    objArrDB.Value(i, 3) = ""
'                End If
'            Else
'                objArrDB.Value(i, 3) = .FormatString
'            End If
'            objArrDB.Value(i, 4) = IIf(.MaxLength > 0, .MaxLength, "")
'            objArrDB.Value(i, 5) = .StartInNewLine
'            objArrDB.Value(i, 6) = .SuppressDuplicate
'        End With
        
        i = i + 1
        
    Next objViewField
    
    With tdgAdvanced
        .Array = objArrDB
        .ReBind
    End With
                        
    Set objArrDB = Nothing
    
End Sub

'Abstract   : Populate filter tab with ViewFilter collection
Private Sub RefreshFilterTab()
                        
    'SetCheckBoxMultipleFilterState
    blnIsComboBoxModifiedFromCode = True
    PopulateComboBoxWithViewFields cboFilterColumn
    blnIsComboBoxModifiedFromCode = False
    
    SetFieldFilters
    
End Sub

Private Sub MakeListViewColumn()
    
    With lvwFilter
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Column", 1500
        .ColumnHeaders.Add , , "Type", 1500
        .ColumnHeaders.Add , , "Condition", 1500
        .ColumnHeaders.Add , , "Value", 1500
        .ColumnHeaders.Add , , "Unit", 1500
    End With
    
    With lvwSelectedWell
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Project", 2800
        .ColumnHeaders.Add , , "Well", 2800
    End With
    
    With lvwSelectedColumn
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Field Group", 2500
        .ColumnHeaders.Add , , "Column", 2000
        .ColumnHeaders.Add , , "Type", 800
    End With

End Sub

Private Sub MakeTDBGridColumn()
    
    With tdgAdvanced
        
        .HeadLines = 2
        
        'EAN 15 Jan 2016
        'Add Column Show Unit, disisipkan antara Unit dan Name
        
        .Columns(0).Caption = "Column"
        .Columns(0).Locked = True
        .Columns(0).Width = 2075
        
        .Columns(1).Caption = "Unit"
        .Columns(1).Width = 1170
        
        .Columns(2).Caption = "Show" & vbCr & "Unit"
        .Columns(2).ValueItems.Presentation = dbgCheckBox
        .Columns(2).Alignment = dbgCenter
        .Columns(2).Width = 600
        
        .Columns(3).Caption = "Name"
        .Columns(3).Width = 2270
        
        .Columns(4).Caption = "Format"
        .Columns(4).Width = 1150
        
        .Columns(5).Caption = "Max" & vbCr & "Length"
        .Columns(5).Alignment = dbgCenter
        .Columns(5).Width = 800
        
        .Columns(6).Caption = "New" & vbCr & "Line"
        .Columns(6).Button = True
        .Columns(6).ValueItems.Presentation = dbgCheckBox
        .Columns(6).Alignment = dbgCenter
        .Columns(6).Width = 600
        
        .Columns(7).Caption = "Suppress" & vbCr & "Duplicates"
        .Columns(7).ValueItems.Presentation = dbgCheckBox
        .Columns(7).Alignment = dbgCenter
        .Columns(7).Width = 950
        
        'EAN 15 Jan 2016
        'Remark original code

'        .Columns(2).Caption = "Name"
'        .Columns(2).Width = 2270
'
'        .Columns(3).Caption = "Format"
'        .Columns(3).Width = 1150
'
'        .Columns(4).Caption = "Max" & vbCr & "Length"
'        .Columns(4).Alignment = dbgCenter
'        .Columns(4).Width = 800
'
'        .Columns(5).Caption = "New" & vbCr & "Line"
'        .Columns(5).Button = True
'        .Columns(5).ValueItems.Presentation = dbgCheckBox
'        .Columns(5).Alignment = dbgCenter
'        .Columns(5).Width = 600
'
'        .Columns(6).Caption = "Suppress" & vbCr & "Duplicates"
'        .Columns(6).ValueItems.Presentation = dbgCheckBox
'        .Columns(6).Alignment = dbgCenter
'        .Columns(6).Width = 950
    End With
    
End Sub

Private Sub SetFieldFilters()
    
    optAND.Value = (objView.LogicalFilterOperator = LogicalAnd)
    optOR.Value = (objView.LogicalFilterOperator = LogicalOR)
    
    Dim objViewFilters As Collection, objViewFilter As ViewFilter
    Set objViewFilters = objView.GetFieldFilters
                    
    lvwFilter.ListItems.Clear
    
    If Not objViewFilters Is Nothing Then
        
        If objViewFilters.Count > 0 Then
            
            If objViewFilters.Count = 1 Then
                
                Set objViewFilter = objViewFilters(1)
                
                If chkMultipleFilters.Value = vbChecked Then
                    AddViewFilterToListView objViewFilter
                Else
                    SetViewFilterToUI objViewFilter
                End If
                                
            Else
                                                
                If chkMultipleFilters.Value <> vbChecked Then
                
                    chkMultipleFilters.Value = vbChecked
                    
                End If
                                                                
                For Each objViewFilter In objViewFilters
                
                    AddViewFilterToListView objViewFilter
                    
                Next objViewFilter
                
                cmdRemove.Enabled = True
                                                                
            End If
        
        End If
  
    End If
    
End Sub

'Abstract   : Populate control with sort collection from view object
Private Sub RefreshSortTab()
    
    Dim objSorts As Collection
    Set objSorts = objView.GetSortFields
    
    Dim objSort As ViewSort
    
    blnIsComboBoxModifiedFromCode = True
    
    PopulateComboBoxWithViewFields cboSort1
    PopulateComboBoxWithViewFields cboSort2
    PopulateComboBoxWithViewFields cboSort3
                
    If objSorts.Count > 0 Then
        SetSortOption objSorts(1), cboSort1, optAsc1, optDesc1
    End If
    
    If objSorts.Count > 1 Then
        SetSortOption objSorts(2), cboSort2, optAsc2, optDesc2
    End If
    
    If objSorts.Count > 2 Then
        SetSortOption objSorts(3), cboSort3, optAsc3, optDesc3
    End If
    
    blnIsComboBoxModifiedFromCode = False
    
End Sub

Private Sub SetSortOption(ByRef Sort As ViewSort, ByRef ComboBox As ComboBox, ByRef OptionAsc As OptionButton, ByRef OptionDesc As OptionButton)
        
    ComboBox.ListIndex = GetComboBoxListIndexByValue(ComboBox, Sort.SortField.FieldAlias)
    OptionAsc.Value = Sort.IsAscending
    OptionDesc.Value = Not (Sort.IsAscending)
    
End Sub

Private Sub PopulateComboBoxWithViewFields(ByRef ComboBox As ComboBox)
    
    Dim objField As ViewField, objFields As Collection
    Set objFields = objView.GetViewFields
    
    ComboBox.Clear
    
    ComboBox.AddItem STRING_NO_SELECTION
    For Each objField In objFields
        ComboBox.AddItem objField.ViewTableField.FieldAlias
    Next objField
    
    ComboBox.ListIndex = 0
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    On Error GoTo ErrorHandler
    
    If Not objView Is Nothing Then
        If objView.IsDirty Then
            If Not gblnIsReadOnly Then
                Dim intMsgResponse As VbMsgBoxResult
                intMsgResponse = MsgBox(GetStringConfirmMessage, vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION)
                If intMsgResponse = vbYes Then
                    Save
                ElseIf intMsgResponse = vbCancel Then
                    Cancel = 1
                End If
            End If
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    'Cancel = 1
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Function GetStringConfirmMessage() As String
    
    If mvarFormMode = FormModeNew Then
        GetStringConfirmMessage = "Do you want to save the changes you made to new template?"
    Else
        GetStringConfirmMessage = "Do you want to save the changes you made to '" & objTemplate.CustomName & "'?"
    End If
    
End Function

Private Sub Form_Resize()
                   
    On Error Resume Next
    
    If WindowState = vbMinimized Then
        Exit Sub
    End If
    
    If Width < FORM_SIZE_MIN_WIDTH Then
        Width = FORM_SIZE_MIN_WIDTH
    End If
    
    If Height < FORM_SIZE_MIN_HEIGHT Then
        Height = FORM_SIZE_MIN_HEIGHT
    End If
        
    'resize tab
    With tabMain
        .Width = ScaleWidth - 2 * .Left
        .Height = ScaleHeight - 2 * .Top
    End With
    
    pgbMain.Move pgbMain.Left, ScaleHeight - pgbMain.Height - 100, ScaleWidth - 2 * pgbMain.Left
        
    'resize picture boxes
    ScaleTabContainer picWells
    ScaleTabContainer picColumns
    ScaleTabContainer picFilters
    ScaleTabContainer picSorts
    ScaleTabContainer picAdvance
    ScaleTabContainer picResult
    ScaleTabContainer picGraph
    ScaleTabContainer picExport
            
End Sub

Private Sub ScaleTabContainer(ByRef Container As PictureBox)
    
    Const MARGIN_BOTTOM As Long = 800
    
    'resize picture boxes
    With Container
        .Width = ScaleWidth - 2 * .Left
        .Height = ScaleHeight - .Top - MARGIN_BOTTOM
    End With
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
            
    Set objSelectedWellIndex = Nothing
    Set objViewFields = Nothing
    Set objFactory = Nothing
    Set objFactoryWriter = Nothing
    If Not objView Is Nothing Then
        objView.Terminate
        Set objView = Nothing
    End If
    Set objUnit = Nothing
    Set frmDialog = Nothing
    Unload frmGraph
    
    CloseSQLConnection
    CloseSQLConnectionQuery
    
End Sub

Private Sub cboAxesY_Click()

    If cboAxesY.ListIndex = -1 Then
        Exit Sub
    End If
    
    If cboAxesX.ListIndex <> -1 Then
        If cboAxesY.ItemData(cboAxesY.ListIndex) = cboAxesX.ItemData(cboAxesX.ListIndex) Then
            MsgBox "You have been assigned this column to Axes (X).", vbExclamation, MESSAGE_BOX_CAPTION
            cboAxesY.ListIndex = -1
            Exit Sub
        End If
    End If
    
End Sub

Private Sub lstAxesX_ItemCheck(Item As Integer)
    
    If lstAxesX.Selected(Item) Then
        If cboAxesY.ListIndex > -1 Then
            If lstAxesX.ItemData(Item) = cboAxesY.ItemData(cboAxesY.ListIndex) Then
                MsgBox "You have assigned this column to Axes (Y).", vbExclamation, MESSAGE_BOX_CAPTION
                lstAxesX.Selected(Item) = False
                Exit Sub
            End If
        End If
    End If
    
End Sub

Private Sub lvwFilter_BeforeLabelEdit(Cancel As Integer)
    Cancel = 1
End Sub

Private Sub lvwSelectedColumn_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        DeleteForColumnsTab
    End If
    
End Sub

Private Sub mnuRefreshAllTables_Click()
    objDataLoader.RefreshMethod = 3
    UncheckAllRefreshMenu
    mnuRefreshAllTables.Checked = True
    DoRefresh
End Sub

Private Sub mnuRefreshMinJoin_Click()
    objDataLoader.RefreshMethod = 2
    UncheckAllRefreshMenu
    mnuRefreshMinJoin.Checked = True
    DoRefresh
End Sub

Private Sub mnuRefreshSQLFromClause_Click()
    objDataLoader.RefreshMethod = 1
    UncheckAllRefreshMenu
    mnuRefreshSQLFromClause.Checked = True
    DoRefresh
End Sub

Private Sub UncheckAllRefreshMenu()
    mnuRefreshAllTables.Checked = False
    mnuRefreshMinJoin.Checked = False
    mnuRefreshSQLFromClause.Checked = False
End Sub

Private Sub objExport_RowExported(Cancel As Boolean)
    
    If pgbMain.Max > pgbMain.Value Then
        pgbMain.Value = pgbMain.Value + 1
    End If
    
    Cancel = blnIsCancel
    
End Sub

Private Sub optAND_Click()
    objView.LogicalFilterOperator = LogicalAnd
End Sub

Private Sub optOR_Click()
    objView.LogicalFilterOperator = LogicalOR
End Sub

Private Sub picAdvance_Resize()
    
    With tdgAdvanced
        .Width = picAdvance.ScaleWidth - .Left - picWizard(4).Left '- 400
        .Height = picAdvance.ScaleHeight - .Top - 600
        cmdSQL.Top = .Top + .Height + 50
        cmdDuplicate.Move cmdSQL.Left + cmdSQL.Width + 50, .Top + .Height + 50
        
        cmdUp.Left = .Left + .Width + 200
        cmdUp.Top = .Top + (.Height - 3 * cmdUp.Height) \ 2
        cmdDown.Left = .Left + .Width + 200
        cmdDown.Top = cmdUp.Top + 2 * cmdUp.Height
    End With
    
    With picWizard(4)
        .Height = picAdvance.ScaleHeight - .Top - 200
    End With
    
End Sub

Private Sub picColumns_Resize()
    
    On Error Resume Next
    
    Dim lngWidth As Long
    With tvwColumns
        lngWidth = picSplitterColumn.Left - picSplitterColumn.Width - picWizard(1).Left - picWizard(1).Width
        If lngWidth <= 100 Then
            lngWidth = 100
        End If
        .Move .Left, .Top, lngWidth, picColumns.ScaleHeight - .Top - 200
    End With
                  
    With lvwSelectedColumn
        
        lngWidth = ((picColumns.ScaleWidth - (picSplitterColumn.Left + picSplitterColumn.Width)) - CTRL_OFFSET) + 2
        If lngWidth <= 100 Then
            lngWidth = 100
        End If
        
        .Move (picSplitterColumn.Left + picSplitterColumn.Width), .Top, lngWidth, picColumns.ScaleHeight - .Top - 200
    End With
    
    picSplitterColumn.Height = tvwColumns.Height - 4
    
    With picWizard(1)
        .Height = picWells.ScaleHeight - .Top - 200
    End With
    
    With VerticalRect
        .Left = GetScreenPoint(Me.Hwnd, tvwColumns.Left + MIN_VERT_BUFFER, tvwColumns.Top, True)
        .Top = GetScreenPoint(Me.Hwnd, tvwColumns.Left, tvwColumns.Top + CURSOR_DEDUCT, False)
        .Right = GetScreenPoint(Me.Hwnd, (lvwSelectedColumn.Left + lvwSelectedColumn.Width) - MIN_VERT_BUFFER, lvwSelectedColumn.Top, True)
        .Bottom = GetScreenPoint(Me.Hwnd, tvwColumns.Left, (tvwColumns.Top + tvwColumns.Height) - CURSOR_DEDUCT, False)
    End With
    
End Sub

Private Sub picExport_Resize()
    
    With picWizard(5)
        .Height = picExport.ScaleHeight - .Top - 200
    End With
    
End Sub

Private Sub picFilters_Resize()
        
    With picMultipleFilters
        .Width = picFilters.ScaleWidth - .Left - picWizard(2).Left
        .Height = picFilters.ScaleHeight - .Top - 200
    End With
    
    With picWizard(2)
        .Height = picFilters.ScaleHeight - .Top - 200
    End With
    
End Sub

Private Sub picGraph_Resize()
    
    With picWizard(6)
        .Height = picGraph.ScaleHeight - .Top - 200
    End With
    
End Sub

Private Sub picMultipleFilters_Resize()

    lvwFilter.Move lvwFilter.Left, lvwFilter.Top, picMultipleFilters.ScaleWidth, picMultipleFilters.ScaleHeight - lvwFilter.Top
    
End Sub

Private Sub picResult_Resize()
    
    With tdgResult
    
        .Width = picResult.ScaleWidth - .Left
        .Height = picResult.ScaleHeight - .Top - 500
        cboMaxRow.Move .Left + .Width - cboMaxRow.Width - cmdRefresh.Width - cmdRefreshMenu.Width - 50, .Top + .Height + 125
        lblMaxRow.Move .Left + .Width - cboMaxRow.Width - lblMaxRow.Width - cmdRefresh.Width - cmdRefreshMenu.Width - 50, .Top + .Height + 175
        cmdRefreshMenu.Move .Left + .Width - cmdRefreshMenu.Width, .Top + .Height + 100
        cmdRefresh.Move .Left + .Width - cmdRefresh.Width - cmdRefreshMenu.Width, .Top + .Height + 100
        cmdCopy.Top = .Top + .Height + 100
        lblRowCountMessage.Top = .Top + .Height + 150
        
    End With
        
End Sub

Private Sub picSorts_Resize()

    With picWizard(3)
        .Height = picSorts.ScaleHeight - .Top - 200
    End With
    
End Sub

Private Sub picSplitterColumn_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Button = vbLeftButton Then
        blnInitiateDrag = True
    End If
    
End Sub

Private Sub picSplitterColumn_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Not blnInitiateDrag Then
        Exit Sub
    End If
    
    With picSplitterColumn
      ' if the left button is down then we want to move the splitter
        If Button = vbLeftButton Then ' if the Tag is false then we need to set the splitter
            If .Tag = False Then ' in the correct location and clip the cursor.
                .BackColor = vbButtonShadow '<- set the "dragging" color here
                ClipCursor VerticalRect
                .ZOrder
                .Tag = True
            End If
            Dim lngLeft As Long
            lngLeft = (.Left + x) - (SPLT_WDTH \ 3)
            If lngLeft < picWizard(1).ScaleLeft + picWizard(1).ScaleWidth + 1000 Then
                lngLeft = picWizard(1).ScaleLeft + picWizard(1).ScaleWidth + 1000
            ElseIf lngLeft > lvwSelectedColumn.Left + lvwSelectedColumn.Width - 1000 Then
                lngLeft = lvwSelectedColumn.Left + lvwSelectedColumn.Width - 1000
            End If
            .Left = lngLeft ' (.Left + x) - (SPLT_WDTH \ 3)
        End If
    End With
  
End Sub

Private Sub picSplitterColumn_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Button = vbLeftButton Then
        
        With picSplitterColumn
            .Tag = False
            blnInitiateDrag = False
            Call ClipCursor(ByVal 0&)
            .BackColor = vbButtonFace
        End With
        
        picColumns_Resize
        
    End If
    
End Sub

Private Sub picSplitterWell_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Button = vbLeftButton Then
        blnInitiateDrag = True
    End If
    
End Sub

Private Sub picSplitterWell_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Not blnInitiateDrag Then
        Exit Sub
    End If
    
    With picSplitterWell
      ' if the left button is down then we want to move the splitter
        If Button = vbLeftButton Then ' if the Tag is false then we need to set the splitter
            If .Tag = False Then ' in the correct location and clip the cursor.
                .BackColor = vbButtonShadow '<- set the "dragging" color here
                ClipCursor VerticalRect
                .ZOrder
                .Tag = True
            End If
            Dim lngLeft As Long
            lngLeft = (.Left + x) - (SPLT_WDTH \ 3)
            If lngLeft < picWizard(0).ScaleLeft + picWizard(0).ScaleWidth + 1000 Then
                lngLeft = picWizard(0).ScaleLeft + picWizard(0).ScaleWidth + 1000
            ElseIf lngLeft > lvwSelectedWell.Left + lvwSelectedWell.Width - 1000 Then
                lngLeft = lvwSelectedWell.Left + lvwSelectedWell.Width - 1000
            End If
            .Left = lngLeft ' (.Left + x) - (SPLT_WDTH \ 3)
        End If
    End With
    
End Sub

Private Sub picSplitterWell_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Button = vbLeftButton Then
        
        With picSplitterWell
            .Tag = False
            blnInitiateDrag = False
            Call ClipCursor(ByVal 0&)
            .BackColor = vbButtonFace
        End With
        
        picWells_Resize
        
    End If
    
End Sub

Private Sub picWells_Resize()
    
    On Error Resume Next
    
    Dim lngWidth As Long
    With tvwDataSelector
        lngWidth = picSplitterWell.Left - picSplitterWell.Width - picWizard(0).Left - picWizard(0).Width
        If lngWidth <= 100 Then
            lngWidth = 100
        End If
        .Move .Left, .Top, lngWidth, picWells.ScaleHeight - .Top - 200
    End With
    
    With lvwSelectedWell
        lngWidth = ((picWells.ScaleWidth - (picSplitterWell.Left + picSplitterWell.Width)) - CTRL_OFFSET) + 2
        If lngWidth <= 100 Then
            lngWidth = 100
        End If
        
        .Move (picSplitterWell.Left + picSplitterWell.Width), .Top, lngWidth, picWells.ScaleHeight - .Top - 200
        
    End With
    
    picSplitterWell.Height = tvwDataSelector.Height - 4
    
    With picWizard(0)
        .Height = picWells.ScaleHeight - .Top - 200
    End With
    
    With VerticalRect
        .Left = GetScreenPoint(Me.Hwnd, tvwDataSelector.Left + MIN_VERT_BUFFER, tvwDataSelector.Top, True)
        .Top = GetScreenPoint(Me.Hwnd, tvwDataSelector.Left, tvwDataSelector.Top + CURSOR_DEDUCT, False)
        .Right = GetScreenPoint(Me.Hwnd, (lvwSelectedWell.Left + lvwSelectedWell.Width) - MIN_VERT_BUFFER, lvwSelectedWell.Top, True)
        .Bottom = GetScreenPoint(Me.Hwnd, tvwDataSelector.Left, (tvwDataSelector.Top + tvwDataSelector.Height) - CURSOR_DEDUCT, False)
    End With
    
End Sub

'Abstract   : Validate user selection before switch to other tab and update view (Wells and Columns tab update view in real time)
Private Sub tabMain_BeforeClick(Cancel As Integer)
                 
    On Error GoTo ErrorHandler
        
    If blnIsChangeTabUsingCode Then
        
        Exit Sub
    
    End If
    
    Select Case tabMain.SelectedItem.key
        
        Case TAB_KEY_WELLS
        
'            Dim strWellFilters() As String
'            strWellFilters = objView.GetWellFilters
'
'            If IsStringArrayContentEmpty(strWellFilters) Then
'                MsgBox "You must select at least one selection.", vbExclamation, MESSAGE_BOX_CAPTION
'                Cancel = 1
'            End If
        
        Case TAB_KEY_COLUMNS
            
            If objView.GetViewFields.Count = 0 Then
                MsgBox "You must select at least one column.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
            End If
            
        Case TAB_KEY_FILTERS
            
            If Not UpdateViewFromFilterTab Then
                Cancel = 1
            End If
                
        Case TAB_KEY_SORTS
        
            UpdateViewFromSortTab
                        
        Case TAB_KEY_ADVANCED
            
            UpdateViewFromAdvancedTab
        
        Case TAB_KEY_GRAPH
            
            UpdateViewFromGraphTab
            
        Case TAB_KEY_EXPORT
            
            UpdateViewFromExportTab
                                                                                           
    End Select
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    Cancel = 1
        
End Sub

Private Sub tabMain_Click()
    
    On Error GoTo ErrorHandler
    
    MakeInvisibleAll
    
    Select Case tabMain.SelectedItem.key
        
        Case TAB_KEY_WELLS
            SetToolbarButtonStatus tlbMain, "1111|0|0|0000|0|0|00"
            picWells.Visible = True
            tabMain.HelpContextID = picWells.HelpContextID
            
        Case TAB_KEY_COLUMNS
            SetToolbarButtonStatus tlbMain, "1111|0|0|1111|1|0|00"
            picColumns.Visible = True
            RefreshSelectedColumnList
            tabMain.HelpContextID = picColumns.HelpContextID
            
        Case TAB_KEY_FILTERS
            SetToolbarButtonStatus tlbMain, "1111|0|0|0000|0|0|00"
            RefreshFilterTab
            picFilters.Visible = True
            tabMain.HelpContextID = picFilters.HelpContextID
            
        Case TAB_KEY_SORTS
            SetToolbarButtonStatus tlbMain, "1111|0|0|0000|0|0|00"
            RefreshSortTab
            picSorts.Visible = True
            tabMain.HelpContextID = picSorts.HelpContextID
            
        Case TAB_KEY_ADVANCED
            SetToolbarButtonStatus tlbMain, "1111|0|0|1111|1|0|00"
            If blnIsViewFieldsDirty Then
                RefreshAdvancedTab
                blnIsViewFieldsDirty = False
            End If
            picAdvance.Visible = True
            tabMain.HelpContextID = picAdvance.HelpContextID
            
        Case TAB_KEY_RESULT
            SetToolbarButtonStatus tlbMain, "1111|1|1|1111|1|1|11"
            picResult.Visible = True
            If Not objView.HasProducedData Then
                RefreshResultTab
            End If
            tabMain.HelpContextID = picResult.HelpContextID
        
        Case TAB_KEY_GRAPH
            SetToolbarButtonStatus tlbMain, "1111|0|0|0000|0|0|00"
            picGraph.Visible = True
            RefreshGraphTab
            tabMain.HelpContextID = picResult.HelpContextID
            
        Case TAB_KEY_EXPORT
            SetToolbarButtonStatus tlbMain, "1111|0|0|0000|0|0|00"
            picExport.Visible = True
            tabMain.HelpContextID = picExport.HelpContextID
            
    End Select
    
    If gblnIsReadOnly Then
        DisableSaveButtons
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

'Abstract   : Make all containers for each tab invisible
Private Sub MakeInvisibleAll()

    picWells.Visible = False
    picColumns.Visible = False
    picExport.Visible = False
    picFilters.Visible = False
    picSorts.Visible = False
    picAdvance.Visible = False
    picGraph.Visible = False
    picResult.Visible = False
    
End Sub

'Abstract   : Get data and display it in a data grid
Private Sub RefreshResultTab()
    
    On Error GoTo ErrorHandler
    
    tdgResult.Visible = True
    
    'get max rows
    Dim lngMaxRow As Long
    If Trim$(UCase$(cboMaxRow.Text)) <> "ALL" Then
        lngMaxRow = CLng(cboMaxRow.Text)
    End If
    
    MousePointer = vbHourglass
    
    'retrieve query result
    Dim adr As ADODB.Recordset, lngRecCount As Long
    Set adr = objDataLoader.GetDataSet(objView, lngMaxRow, lngRecCount)
    
    If lngMaxRow = 0 Then
        lngMaxRow = lngRecCount
    Else
        If lngMaxRow > lngRecCount Then
            lngMaxRow = lngRecCount
        End If
    End If
    
    lblRowCountMessage.Caption = " Available rows: " & CStr(lngRecCount) & " (First " & CStr(lngMaxRow) & " displayed). "
            
    With pgbMain
        .Visible = True
        .Min = 0
        If lngMaxRow > 0 Then
            .Max = lngMaxRow
        End If
        .Value = 0
    End With

    'define array db
    Dim objArrDB As XArrayDB
    Set objArrDB = New XArrayDB
    
    'objArrDB.ReDim 0, adr.RecordCount - 1, 0, adr.Fields.Count - 1
    objArrDB.ReDim 0, lngMaxRow - 1, 0, adr.Fields.Count - 1
    
    'define reader
    Dim objReader As ExportReader
    Set objReader = New ExportReader
    objReader.Init adr, objView, True
                
    'while not EOF, get data from reader and assigned it to array db
    Dim i As Integer, j As Integer
    Dim MaxColumns As Integer, varLine() As Variant
    
    MaxColumns = adr.Fields.Count
    If IsNumeric(cboMaxRow.Text) Then
        If CLng(cboMaxRow.Text) < lngRecCount Then
            lngResultCount = CLng(cboMaxRow.Text)
        Else
            lngResultCount = lngRecCount
        End If
    Else
        lngResultCount = lngRecCount
    End If
    Do While Not objReader.EOF
        
        varLine = objReader.GetLine
        
        For j = 0 To MaxColumns - 1
            If j <= UBound(varLine) Then
                objArrDB.Value(i, j) = varLine(j)
            End If
        Next j
        
        i = i + 1
        pgbMain.Value = pgbMain.Value + 1
        
    Loop
                
    Dim varHeader() As Variant
    varHeader = objReader.GetHeaderLine
    
    Dim varUnit() As Variant
    varUnit = objReader.GetUnitLine
                
    'show data to datagrid
    ConstructResultGrid varHeader, varUnit
    tdgResult.Array = objArrDB
    tdgResult.ReBind
    
    ResetArrayOfColumns MaxColumns
    
    'clean up
    adr.Close
    Set adr = Nothing
    
    Set objReader = Nothing
    Set objArrDB = Nothing
    
    MousePointer = vbDefault
    pgbMain.Visible = False
    cmdCopy.Enabled = True
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    pgbMain.Visible = False
    If Err.Number = -2147121104 Then
        tdgResult.Visible = False
        cmdCopy.Enabled = False
    End If
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

'Abstract   : Construct apex grid for result and set the header's captions
Private Sub ConstructResultGrid(ByRef Header() As Variant, Unit() As Variant)
    
    Dim ColumnCount As Integer
    ColumnCount = UBound(Header) + 1
    
    SetOLEDataGridColumns tdgResult, ColumnCount
    
    'assign caption
    Dim strCaption As String, i As Integer
    
    tdgResult.HeadLines = 2
    For i = 0 To ColumnCount - 1
        
        strCaption = CStr(Header(i))
        
        If Trim$(CStr(Unit(i))) <> "" Then
            strCaption = strCaption & vbCr & "(" & Trim$(Unit(i) & "") & ")"
        End If
        
         tdgResult.Columns(i).Caption = strCaption
    Next i
    
End Sub

Private Sub ResetArrayOfColumns(ColumnCount As Integer)
    
    Set objResultColumns = New Collection
    Dim i As Integer
    For i = 0 To ColumnCount - 1
        objResultColumns.Add i
    Next i
    
End Sub

'Abstract   : Define header data for clipboard object
Private Sub ConstructClipboardHeader(ByRef Header() As Variant, Unit() As Variant)
    
    Dim UpperBound As Integer
    UpperBound = UBound(Header)
    
    strClipBoard = ""
    
    Dim i As Integer
    For i = 0 To UpperBound
        
        If i > 0 Then
            strClipBoard = strClipBoard & vbTab
        End If
        
        strClipBoard = strClipBoard & CStr(Header(i))
        
    Next i
    
    strClipBoard = strClipBoard & vbCrLf
    
    For i = 0 To UpperBound
        
        If i > 0 Then
            strClipBoard = strClipBoard & vbTab
        End If
        
        strClipBoard = strClipBoard & CStr(Unit(i))
        
    Next i
    
    strClipBoard = strClipBoard & vbCrLf
    
End Sub

'Abstract   : Build tree view for data selector from a recordset
Private Sub PopulateDataSelector()
    
    Dim adr As ADODB.Recordset
    Set adr = objDataLoader.GetWellSelection(objView)
    
    Dim strPreviousRow() As String
    ReDim strPreviousRow((adr.Fields.Count - 1) / 2)
        
    Dim strRootName As String
    strRootName = objView.GetViewTables(1).TableAlias
    strRootName = "Projects"
    
    tvwDataSelector.Nodes.Clear
    tvwDataSelector.Nodes.Add , , "Root", strRootName
    
    Dim blnParentChanged As Boolean, objNode As Node
    Dim lngSelectorSequence As Long, strKey As String, strText As String
    
    Dim i As Integer, j As Integer
    Do While Not adr.EOF
        
        blnParentChanged = False
        
        For i = 0 To 2 Step 2
            
            'if current key different with previous row's key
            If (strPreviousRow(i / 2) <> adr(i)) Or blnParentChanged Or i = 2 Then
                
                blnParentChanged = True
                
                'add tree view node here
                If i > 0 Then
                    strKey = adr(4)
                    strText = Trim$(adr(i + 1) & "")
                    If UCase$(Trim$(adr(5) & "")) <> "MAIN" Then
                        strText = strText & " " & Trim$(adr(5) & "")
                    End If
                    
                    Set objNode = tvwDataSelector.Nodes.Add("Key:" & CStr(adr(0)), tvwChild, "Key:" & strKey, strText)
                    objNode.Tag = lngSelectorSequence
                    lngSelectorSequence = lngSelectorSequence + 1
                Else
                    Set objNode = tvwDataSelector.Nodes.Add("Root", tvwChild, "Key:" & CStr(adr(i)), CStr(adr(i + 1)))
                End If
                                
            End If
            
            strPreviousRow(i / 2) = Trim$(adr(i) & "")
            
        Next i
        
        adr.MoveNext
        
    Loop
    
    adr.Close
    Set adr = Nothing
                        
End Sub

'Abstract   : Populate tree view for column selector
Private Sub PopulateColumns()
    
    Dim objTables As Collection
    Set objTables = objView.GetViewTables
    
    Dim objTable As ViewTable, objNode As Node
    Dim objFields As Collection, objField As ViewTableField
    
    Dim strNodeKey As String, blnShowNode As Boolean
    tvwColumns.Nodes.Clear
    
    Dim objTableSelectors As Collection, objTableSelector As ViewTable
    Set objTableSelectors = New Collection
    
    Dim strArrayGroup() As String
    
    Dim objAllFields As Collection
    Set objAllFields = New Collection
    
    For Each objTable In objTables
                       
        Dim i As Integer, intMax As Integer, strParentKey As String, j As Integer
        Set objFields = objTable.GetViewTableFields
        
        For Each objField In objFields
            intMax = objAllFields.Count
            If objAllFields.Count > 0 Then
                
                For i = 1 To intMax
                    
                    'If objAllFields(i).Table.TableAlias > objField.Table.TableAlias Then
                        If objAllFields(i).FieldGroup > objField.FieldGroup Then
                            objAllFields.Add objField, , i
                            Exit For
                        End If
                    'End If
                    
                Next i
            
                If i > intMax Then
                    objAllFields.Add objField
                End If
            Else
                objAllFields.Add objField
            End If
            
        Next objField
        
    Next objTable
    
    For Each objField In objAllFields
                
        With objField
            
            If Trim$(.FieldGroup) <> "" Then
                strArrayGroup = Split(.FieldGroup, "/")
                intMax = UBound(strArrayGroup)
                
                For i = 0 To intMax
                    
                    strParentKey = ""
                    For j = 0 To i - 1
                        strParentKey = strParentKey & strArrayGroup(j)
                    Next j
                    
                    If GetTreeViewNodeByKey(tvwColumns, strParentKey & strArrayGroup(i)) Is Nothing Then
                        If i = 0 Then
                            Set objNode = tvwColumns.Nodes.Add(, , strParentKey & strArrayGroup(i), strArrayGroup(i))
                        Else
                            Set objNode = tvwColumns.Nodes.Add(strParentKey, tvwChild, strParentKey & strArrayGroup(i), strArrayGroup(i))
                        End If
                    End If
                    
                Next i
                
                '20040923
                'strNodeKey = .Table.SQLTableName + "-" + .SQLFieldName
                strNodeKey = .Table.TableAlias + "-" + .SQLFieldName
                Set objNode = tvwColumns.Nodes.Add(strParentKey & strArrayGroup(intMax), tvwChild, strNodeKey, .FieldAlias)
            End If
        End With
        
    Next objField
    
    Set objAllFields = Nothing
    Set objTables = Nothing
    Set objFields = Nothing
        
End Sub

Private Sub tdgAdvanced_AfterColUpdate(ByVal ColIndex As Integer)

    objView.IsDirty = True
    
End Sub

Private Sub tdgAdvanced_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    
    Select Case tdgAdvanced.col
    
        Case 2
        
            If Trim$(tdgAdvanced.Text) = "" Then
                MsgBox "Column name could not be blank.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
            End If
            
        Case 4  'max length
        
            If Trim$(tdgAdvanced.Text) = "" Then
                'MsgBox "Max length could not be blank.", vbExclamation, MESSAGE_BOX_CAPTION
                'Cancel = 1
                Exit Sub
            End If
            
            If Not IsNumeric(tdgAdvanced.Text) Then
                MsgBox "Please enter a numeric value.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
            End If
            
            If Val(tdgAdvanced.Text) < 0 Then
                MsgBox "Maximum length should not be negative.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
            End If
            
    End Select
    
End Sub

Private Sub tdgAdvanced_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    
    On Error GoTo ErrorHandler
    
    If IsNull(tdgAdvanced.Bookmark) Then
        Exit Sub
    End If
    
    Dim lngCol As Long, lngRow As Long
    lngCol = tdgAdvanced.col
    lngRow = tdgAdvanced.Bookmark
    
    Dim col As TrueOleDBGrid60.Column, Item As TrueOleDBGrid60.ValueItem
    Set col = tdgAdvanced.Columns(lngCol)
    
    Select Case lngCol
        
        Case 1  'unit
                
            Dim objViewField As ViewField
            Set objViewField = objView.GetViewFields(lngRow + 1)
            
            If objViewField.ViewTableField.UnitGroup > 0 Then
                
                Dim strUnit() As String
                strUnit = objViewField.ViewTableField.GetViewUnits
                                                
                SetCellWithButton col
                
                Set Item = GetValueItem("<default>", "")
                col.ValueItems.Add Item
                                    
                Dim varUnit As Variant
                For Each varUnit In strUnit
                                        
                    Set Item = GetValueItem(varUnit, varUnit)
                    col.ValueItems.Add Item
    
                Next varUnit
                
            Else
            
                col.Button = False
                col.Locked = True
                
            End If
            
    End Select
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub SetCellWithButton(ByRef Column As TrueOleDBGrid60.Column)
    
    If Column Is Nothing Then
        Exit Sub
    End If
    
    With Column
        .Button = True
        .ValueItems.Clear
        .ValueItems.Presentation = 2
        .ValueItems.Validate = True
        .Locked = False
    End With
    
End Sub

Private Sub tdgResult_ColMove(ByVal Position As Integer, Cancel As Integer)
    
    On Error GoTo ErrorHandler
            
    'get selected columns in an array
    Dim intSelectedColumn() As Integer, blnIsRightMost As Boolean
    intSelectedColumn() = GetSelectedColumns(tdgResult)
    
    'find out column move is from left to right
    Dim blnIsLeft2Right As Boolean
    blnIsLeft2Right = (intSelectedColumn(0) < Position)
                            
    Dim intMin As Integer, intMax As Integer
    intMin = LBound(intSelectedColumn)
    intMax = UBound(intSelectedColumn)
    
    Dim objViewField As ViewField, i As Integer, j As Integer
    If blnIsLeft2Right Then
        For i = intMax To intMin Step -1
            MoveColumn intSelectedColumn(i), Position - j
            j = j + 1
        Next i
    Else
        For i = intMin To intMax
            MoveColumn intSelectedColumn(i), Position + j
            j = j + 1
        Next i
    End If
    
    objView.HasProducedData = True  'no need to refresh
    blnIsViewFieldsDirty = True
    
    Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub MoveColumn(ByVal intFromColIndex As Integer, ByVal intToColIndex As Integer)
    
    Dim objViewField As ViewField
    Set objViewField = objView.GetViewFields(intFromColIndex + 1)
    
    objView.SetFieldSequence objViewField, intToColIndex + 1
    MoveGridData tdgResult, intFromColIndex, intToColIndex
    MoveElementOfCollection objResultColumns, intFromColIndex + 1, intToColIndex + 1
            
End Sub

'Abstract   : Move an element of collection from one position to another
Private Sub MoveElementOfCollection(ByRef Collection As Collection, ByVal intFrom As Integer, intTo As Integer)
    
    Dim obj As Variant
    obj = Collection.Item(intFrom)
    
    Collection.Remove intFrom
    If intFrom < intTo Then
        Collection.Add obj, , , intTo - 1
    ElseIf intFrom > intTo Then
        Collection.Add obj, , intTo
    End If
    
End Sub

Private Function GetColumnPositionIndex(ByVal Position As Integer) As Integer
    
    Dim i As Integer, intMaxIndex As Integer
    intMaxIndex = objResultColumns.Count
    
    For i = 1 To intMaxIndex
        If objResultColumns(i) = Position Then
            Exit For
        End If
    Next i
    
    GetColumnPositionIndex = i - 1
    
End Function

Private Sub tlbMain_ButtonClick(ByVal Button As MSComctlLib.Button)
                
    On Error GoTo ErrorHandler
    
    Select Case Button.key
        
        Case TOOLBAR_KEY_NEW
            NewTemplate
            
        Case TOOLBAR_KEY_OPEN
            OpenTemplate
            
        Case TOOLBAR_KEY_SAVE
            Save
            
        Case TOOLBAR_KEY_SAVE_AS
            SaveAs
        
        Case TOOLBAR_KEY_COPY
            CopyToClipboard
            
        Case TOOLBAR_KEY_REFRESH
            DoRefresh
        
        Case TOOLBAR_KEY_MOVE_FIRST
            MoveFirst
            
        Case TOOLBAR_KEY_MOVE_PREVIOUS
            MovePrevious
            
        Case TOOLBAR_KEY_MOVE_NEXT
            MoveNext
            
        Case TOOLBAR_KEY_MOVE_LAST
            MoveLast
            
        Case TOOLBAR_KEY_DELETE
            Delete
            
        Case TOOLBAR_KEY_PROPERTIES
            ShowPropertyWindow
            
        Case TOOLBAR_KEY_SORT_ASCENDING
            SortAscending
            
        Case TOOLBAR_KEY_SORT_DESCENDING
            SortDescending
                        
    End Select

    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub NewTemplate()
    
    UpdateCurrentView
    
    If ConfirmSave = vbCancel Then
        Exit Sub
    End If
    ShowTemplateDialog DialogNew
    
End Sub

Private Sub OpenTemplate()
    
    If ConfirmSave = vbCancel Then
        Exit Sub
    End If
    ShowTemplateDialog DialogOpen
    
End Sub

Private Sub ShowTemplateDialog(ByVal DialogMode As DialogMode)
    
    frmDialog.DialogMode = DialogMode
    frmDialog.Show vbModal
    
    If Not frmDialog.IsCancel Then
        MousePointer = vbHourglass
        Set objTemplate = frmDialog.Template
        LoadView
        If frmDialog.SelectedFolderType = NewFolder Then
            mvarFormMode = FormModeNew
        Else
            mvarFormMode = FormModeOpen
        End If
        SetFormCaption
        MousePointer = vbDefault
    End If
    
End Sub

Private Function ConfirmSave() As VbMsgBoxResult
    
    ConfirmSave = vbYes
    If Not objView Is Nothing Then
        If objView.IsDirty Then
            If Not gblnIsReadOnly Then
                Dim intResponse As VbMsgBoxResult
                intResponse = MsgBox(GetStringConfirmMessage, vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION)
                
                If intResponse = vbYes Then
                    Save
                End If
            End If
        End If
    End If
    ConfirmSave = intResponse
    
End Function

Private Sub Save()
    
    'update View object
    If Not UpdateCurrentView Then
        Exit Sub
    End If
                                
    If mvarFormMode = FormModeNew Or objTemplate.IsInternal Then
        
        Dim objSelectedTemplate As Template, blnIsOverWrite As Boolean, blnIsCancel As Boolean
        GetInfoFromDialog blnIsCancel, blnIsOverWrite, objSelectedTemplate
        
        If blnIsCancel Then
            Exit Sub
        End If
        
        With objTemplate
            
            .TemplateID = objSelectedTemplate.TemplateID
            .CreatedDate = Now
            .CreatedBy = gstrUserID
            .CustomName = objSelectedTemplate.CustomName
            .GroupID = objSelectedTemplate.GroupID
            .IsInternal = False
            .IsPrivate = objSelectedTemplate.IsPrivate
            
        End With
        
    End If
    
    With objTemplate
        .ExportFormat = Trim$(cboFormat.Text)
        .ModifiedBy = gstrUserID
        .ModifiedDate = Now
    End With
    
    MousePointer = vbHourglass
    objTemplateManager.SaveView objView, objTemplate
    
    mvarFormMode = FormModeOpen
    SetFormCaption
    
    MousePointer = vbDefault
            
End Sub

Private Sub SaveAs()
    
    On Error GoTo ErrorHandler
    
    'update View object
    If Not UpdateCurrentView Then
        Exit Sub
    End If
    
    Dim objSelectedTemplate As Template, blnIsOverWrite As Boolean, blnIsCancel As Boolean
    GetInfoFromDialog blnIsCancel, blnIsOverWrite, objSelectedTemplate
    
    If blnIsCancel Then
        Exit Sub
    End If
            
    Dim strCurrentName As String, strCurrentGroup As String
    Dim strCurrentID As String
    
    With objTemplate
        strCurrentID = .TemplateID
        strCurrentName = .CustomName
        strCurrentGroup = .GroupID
                
        .TemplateID = objSelectedTemplate.TemplateID
        .CustomName = objSelectedTemplate.CustomName
        .GroupID = objSelectedTemplate.GroupID
        .IsInternal = False
        .ModifiedBy = gstrUserID
        .ModifiedDate = Now
        .ExportFormat = Trim$(cboFormat.Text)
        .IsPrivate = objSelectedTemplate.IsPrivate
    End With
        
    objView.ExportFileName = Trim$(txtFileName.Text)
    
    MousePointer = vbHourglass
    objTemplateManager.SaveView objView, objTemplate
    
    mvarFormMode = FormModeOpen
    SetFormCaption
    
    MousePointer = vbDefault
        
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    With objTemplate
        .TemplateID = strCurrentID
        .CustomName = strCurrentName
        .GroupID = strCurrentGroup
    End With
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Function UpdateCurrentView() As Boolean
    
    UpdateCurrentView = True
           
    'update View object
    Select Case tabMain.SelectedItem.key
        Case TAB_KEY_FILTERS
            UpdateCurrentView = UpdateViewFromFilterTab
        Case TAB_KEY_SORTS
            UpdateViewFromSortTab
        Case TAB_KEY_ADVANCED
            UpdateViewFromAdvancedTab
        Case TAB_KEY_GRAPH
            UpdateViewFromGraphTab
        Case TAB_KEY_EXPORT
            UpdateViewFromExportTab
    End Select
        
    Dim typSQL As SQL
    With typSQL
        If objView.GetViewFields.Count > 0 Then
            .Select = objDataLoader.MakeSQLSelect(objView, 0)
            .From = objDataLoader.MakeSQLFrom(objView)
        Else
            .Select = ""
            .From = ""
        End If
        .Where = objDataLoader.MakeSQLWhere(objView)
        .Order = objDataLoader.MakeSQLOrder(objView)
    End With
    objView.SQL = typSQL
    
End Function

Private Sub GetInfoFromDialog(ByRef IsCancel As Boolean, ByRef IsOverWrite As Boolean, ByRef Template As Template)
    
    With frmDialog
        
        .DialogMode = DialogSave
        If objTemplate.IsInternal Then
            .SelectedGroupID = ""
        Else
            If mvarFormMode = FormModeOpen Then
                .SelectedGroupID = objTemplate.GroupID
            Else
                .SelectedGroupID = ""
            End If
        End If
        .Show vbModal, Me
        
        IsCancel = .IsCancel
        IsOverWrite = .IsOverWrite
        Set Template = .Template
                
    End With
            
End Sub

Private Sub MoveFirst()
    
    Select Case tabMain.SelectedItem.key
    
        Case TAB_KEY_COLUMNS
        
            MoveFirstForColumnsTab
        
        Case TAB_KEY_ADVANCED
            
            MoveFirstForAdvancedTab
        
        Case TAB_KEY_RESULT
        
            MoveFirstForResultTab
            
    End Select
    
End Sub

Private Sub MovePrevious()
        
    Select Case tabMain.SelectedItem.key
        
        Case TAB_KEY_COLUMNS
        
            MovePreviousForColumnsTab
            
        Case TAB_KEY_ADVANCED
            
            MovePreviousForAdvancedTab
                        
        Case TAB_KEY_RESULT
        
            MovePreviousForResultTab
            
    End Select
    
End Sub

Private Sub MoveNext()
    
    Select Case tabMain.SelectedItem.key
        
        Case TAB_KEY_COLUMNS
        
            MoveNextForColumnsTab
            
        Case TAB_KEY_ADVANCED
            
            MoveNextForAdvancedTab
                        
        Case TAB_KEY_RESULT
        
            MoveNextForResultTab
            
    End Select
    
End Sub

Private Sub MoveLast()
    
    Select Case tabMain.SelectedItem.key
    
        Case TAB_KEY_COLUMNS
            
            MoveLastForColumnsTab
        
        Case TAB_KEY_ADVANCED
            
            MoveLastForAdvancedTab
        
        Case TAB_KEY_RESULT
            
            MoveLastForResultTab
            
    End Select
    
End Sub

Private Sub Delete()
    
    Select Case tabMain.SelectedItem.key
        
        Case TAB_KEY_COLUMNS
            
            DeleteForColumnsTab
            
        Case TAB_KEY_ADVANCED
            
            DeleteForAdvancedTab
            
        Case TAB_KEY_RESULT
        
            DeleteForResultTab
            
    End Select
        
    blnIsViewFieldsDirty = True
    
End Sub

Private Sub DeleteForColumnsTab()
            
    Dim objListItem As ListItem
    Set objListItem = lvwSelectedColumn.SelectedItem
    
    If objListItem Is Nothing Then
        Exit Sub
    End If
    
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim objViewField As ViewField
    Set objViewField = objViewFields(objListItem.Index)
             
    If Not objView.IsViewFieldDuplicated(objViewField) Then
        Dim objNode As Node, strKey As String
        strKey = GetColumnTreeViewKey(objViewField)
        Set objNode = GetTreeViewNodeByKey(tvwColumns, strKey)
                
        If Not objNode Is Nothing Then
            objNode.Checked = False
            'CheckNode objNode, False, tvwColumns.Name
        End If
    End If
    
    objViewFields.Remove objListItem.Index
    lvwSelectedColumn.ListItems.Remove objListItem.Index
    objView.SetViewFields objViewFields
    objView.IsDirty = True
    
    If Not lvwSelectedColumn.SelectedItem Is Nothing Then
        Set lvwSelectedColumn.SelectedItem = Nothing
    End If
    
End Sub

Private Sub DeleteForAdvancedTab()

    Dim intCount As Integer
    intCount = tdgAdvanced.SelBookmarks.Count
    
    If intCount = 0 Then
        MsgBox "Please select one or more column(s) to delete.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    Dim objArr As XArrayDB
    Set objArr = tdgAdvanced.Array
    
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim i As Integer, objViewField As ViewField
    Dim intRow As Integer, strKey As String, objNode As Node
    For i = intCount - 1 To 0 Step -1
                                                                            
        intRow = CInt(tdgAdvanced.SelBookmarks(i))
        objArr.DeleteRows intRow
        
        Set objViewField = objViewFields(intRow + 1)
        If Not objView.IsViewFieldDuplicated(objViewField) Then
            strKey = GetColumnTreeViewKey(objViewField)
            Set objNode = GetTreeViewNodeByKey(tvwColumns, strKey)
            If Not objNode Is Nothing Then
                'CheckNode objNode, False, tvwColumns.Name
                objNode.Checked = False
            End If
            lvwSelectedColumn.ListItems.Remove intRow + 1
        End If
        objViewFields.Remove intRow + 1
        
        
    Next i
            
    tdgAdvanced.Array = objArr
    tdgAdvanced.ReBind
    
    objView.SetViewFields objViewFields
    blnIsViewFieldsDirty = True
    objView.IsDirty = True
    
End Sub

Private Sub DeleteForResultTab()
        
    If Not IsGridColumnSelected(tdgResult) Then
        Exit Sub
    End If
    
    Dim intColumn() As Integer
    intColumn = GetSelectedColumns(tdgResult)
                                
    Dim strKey As String, objNode As MSComctlLib.Node, i As Integer
    Dim intColumnPos As Integer, j As Integer, intNewColPos As Integer
    
    Dim objNewResultColumns As Collection
        
    Dim objArray As XArrayDB
    Set objArray = tdgResult.Array
            
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim objViewField As ViewField
    For i = UBound(intColumn) To LBound(intColumn) Step -1
                                                        
        Set objViewField = objViewFields(intColumn(i) + 1)
        'strKey = GetViewFieldKey(intColumn(i) + 1)
        strKey = GetColumnTreeViewKey(objViewField)
        
        If Not objView.IsViewFieldDuplicated(objViewField) Then
            Set objNode = GetTreeViewNodeByKey(tvwColumns, strKey)
        
            If Not objNode Is Nothing Then
                objNode.Checked = False
            End If
            lvwSelectedColumn.ListItems.Remove intColumn(i) + 1
        End If
        objViewFields.Remove intColumn(i) + 1
                
        'remove from datagrid
        intColumnPos = CInt(objResultColumns(intColumn(i) + 1))
        tdgResult.Columns.Remove intColumnPos
        objArray.DeleteColumns intColumn(i)
                
        objResultColumns.Remove intColumn(i) + 1
        Set objNewResultColumns = New Collection
        For j = 1 To objResultColumns.Count
            If CInt(objResultColumns(j)) > intColumnPos Then
                intNewColPos = CInt(objResultColumns(j)) - 1
                objNewResultColumns.Add intNewColPos
            Else
                objNewResultColumns.Add objResultColumns(j)
            End If
        Next j
        
        Set objResultColumns = objNewResultColumns
        
    Next i
    
    objView.SetViewFields objViewFields
    tdgResult.Array = objArray
    'tdgResult.ReBind
    blnIsViewFieldsDirty = True
    
End Sub

Private Sub ShowPropertyWindow()
    
    '
            
End Sub

Private Sub SortAscending()
    
    Sort True
    
End Sub

Private Sub SortDescending()
    
    Sort False
    
End Sub

'Abstract   : Sort result grid by up to 3 selected columns ascending/descending
Private Sub Sort(ByVal IsAscending As Boolean)
    
    If Not IsGridColumnSelected(tdgResult) Then
        Exit Sub
    End If
    
    Dim objSorts As Collection
    Set objSorts = New Collection
    
    Dim intSelectedColumn() As Integer, intLeftCol As Integer
    intSelectedColumn = GetSelectedColumns(tdgResult)
    intLeftCol = tdgResult.LeftCol
    
    Dim objSort As ViewSort, i As Integer
    For i = LBound(intSelectedColumn) To UBound(intSelectedColumn)
        
        Set objSort = New ViewSort
        With objSort
            .IsAscending = IsAscending
            Set .SortField = objView.GetViewFields(intSelectedColumn(i) + 1).ViewTableField
        End With
        
        objSorts.Add objSort
        
    Next i
            
    objView.SetSortFields objSorts
    
    If Not objView.HasProducedData Then
        
        DoRefresh
                
        'restore selection
        With tdgResult
            .SelStartCol = intSelectedColumn(LBound(intSelectedColumn))
            .SelEndCol = intSelectedColumn(UBound(intSelectedColumn))
            .LeftCol = intLeftCol
        End With
    
    End If
    
End Sub

Private Sub MoveFirstForColumnsTab()
        
    Dim intSelectedIndex As Integer
    intSelectedIndex = GetIndexOfListViewSelectedItem(lvwSelectedColumn)
    If intSelectedIndex > 1 Then
        MoveListViewRow lvwSelectedColumn, MoveFirstColumn
        Dim objViewField As ViewField
        Set objViewField = objView.GetViewFields(intSelectedIndex)
        objView.SetFieldSequence objViewField, 1
        blnIsViewFieldsDirty = True
    End If
    
End Sub

Private Sub MoveFirstForAdvancedTab()
        
    MoveAdvanceGridRow MoveFirstColumn
    
End Sub

Private Sub MoveFirstForResultTab()
    
    If tdgResult.Splits.Count > 1 Then
        Exit Sub
    End If
    
    If Not IsGridColumnSelected(tdgResult) Then
        Exit Sub
    End If
    
    Dim intSelectedColumn() As Integer
    intSelectedColumn = GetSelectedColumns(tdgResult)
                    
    If intSelectedColumn(LBound(intSelectedColumn)) > 0 Then
        
        Dim i As Integer, objViewField As ViewField
        For i = LBound(intSelectedColumn) To UBound(intSelectedColumn)
            
            MoveGridColumn tdgResult, intSelectedColumn(i), 0 + intSelectedColumn(i) - intSelectedColumn(LBound(intSelectedColumn)), objResultColumns
            
            Set objViewField = objView.GetViewFields(intSelectedColumn(i) + 1)
            objView.SetFieldSequence objViewField, 1 + intSelectedColumn(i) - intSelectedColumn(LBound(intSelectedColumn))
            
        Next i
        
        With tdgResult
            .LeftCol = 0
            .SelStartCol = 0
            .SelEndCol = 0 + intSelectedColumn(UBound(intSelectedColumn)) - intSelectedColumn(LBound(intSelectedColumn))
        End With
        
        blnIsViewFieldsDirty = True
    
    End If
        
End Sub

Private Sub MovePreviousForColumnsTab()
    
    Dim intSelectedIndex As Integer
    intSelectedIndex = GetIndexOfListViewSelectedItem(lvwSelectedColumn)
    If intSelectedIndex > 1 Then
        MoveListViewRow lvwSelectedColumn, MovePreviousColumn
        Dim objViewField As ViewField
        Set objViewField = objView.GetViewFields(intSelectedIndex)
        objView.SetFieldSequence objViewField, intSelectedIndex - 1
        blnIsViewFieldsDirty = True
    End If
    
End Sub

Private Sub MovePreviousForAdvancedTab()
    
    MoveAdvanceGridRow MovePreviousColumn
    
End Sub

Private Sub MovePreviousForResultTab()
                
    If tdgResult.Splits.Count > 1 Then
        Exit Sub
    End If
    
    If Not IsGridColumnSelected(tdgResult) Then
        Exit Sub
    End If
    
    Dim intSelectedColumn() As Integer
    intSelectedColumn() = GetSelectedColumns(tdgResult)
    
    If intSelectedColumn(LBound(intSelectedColumn)) > 0 Then
                
        Dim i As Integer, objViewField As ViewField
        For i = LBound(intSelectedColumn) To UBound(intSelectedColumn)
                
            MoveGridColumn tdgResult, intSelectedColumn(i), intSelectedColumn(i) - 1, objResultColumns
            ScrollGridByColumnMovement tdgResult, intSelectedColumn(i), intSelectedColumn(i) - 1
            Set objViewField = objView.GetViewFields(intSelectedColumn(i) + 1)
            objView.SetFieldSequence objViewField, intSelectedColumn(i)
            
        Next i
        
        With tdgResult
            .SelStartCol = intSelectedColumn(LBound(intSelectedColumn)) - 1
            .SelEndCol = intSelectedColumn(UBound(intSelectedColumn)) - 1
        End With
                
    End If
    
End Sub

Private Sub MoveNextForColumnsTab()
    
    Dim intSelectedIndex As Integer
    intSelectedIndex = GetIndexOfListViewSelectedItem(lvwSelectedColumn)
    If intSelectedIndex > 0 And intSelectedIndex < lvwSelectedColumn.ListItems.Count Then
        MoveListViewRow lvwSelectedColumn, MoveNextColumn
        Dim objViewField As ViewField
        Set objViewField = objView.GetViewFields(intSelectedIndex)
        objView.SetFieldSequence objViewField, intSelectedIndex + 1
        blnIsViewFieldsDirty = True
    End If
    
End Sub

Private Sub MoveNextForAdvancedTab()
    
    MoveAdvanceGridRow MoveNextColumn
                
End Sub

Private Sub MoveLastForColumnsTab()

    Dim intSelectedIndex As Integer
    intSelectedIndex = GetIndexOfListViewSelectedItem(lvwSelectedColumn)
    If intSelectedIndex > 0 And intSelectedIndex < lvwSelectedColumn.ListItems.Count Then
        MoveListViewRow lvwSelectedColumn, MoveLastColumn
        Dim objViewField As ViewField
        Set objViewField = objView.GetViewFields(intSelectedIndex)
        objView.SetFieldSequence objViewField, lvwSelectedColumn.ListItems.Count
        blnIsViewFieldsDirty = True
    End If
    
End Sub

Private Sub MoveLastForAdvancedTab()
    
    MoveAdvanceGridRow MoveLastColumn
    
End Sub

Private Sub MoveLastForResultTab()
        
    If tdgResult.Splits.Count > 1 Then
        Exit Sub
    End If
    
    If Not IsGridColumnSelected(tdgResult) Then
        Exit Sub
    End If
    
    Dim intSelectedColumn() As Integer
    intSelectedColumn = GetSelectedColumns(tdgResult)
    
    Dim intMaxIndex As Integer
    intMaxIndex = tdgResult.Columns.Count - 1
                    
    If intSelectedColumn(UBound(intSelectedColumn)) < intMaxIndex Then
        
        Dim i As Integer, objViewField As ViewField
        For i = UBound(intSelectedColumn) To LBound(intSelectedColumn) Step -1
            
            MoveGridColumn tdgResult, intSelectedColumn(i), intMaxIndex - (intSelectedColumn(UBound(intSelectedColumn)) - intSelectedColumn(i)), objResultColumns
            If i = UBound(intSelectedColumn) Then
                ScrollGridByColumnMovement tdgResult, intSelectedColumn(i), intMaxIndex
            End If
            
            Set objViewField = objView.GetViewFields(intSelectedColumn(i) + 1)
            objView.SetFieldSequence objViewField, intMaxIndex - (intSelectedColumn(UBound(intSelectedColumn)) - intSelectedColumn(i)) + 1
            
        Next i
        
        With tdgResult
            .SelStartCol = intMaxIndex - (intSelectedColumn(UBound(intSelectedColumn)) - intSelectedColumn(LBound(intSelectedColumn)))
            .SelEndCol = intMaxIndex
        End With
        
        blnIsViewFieldsDirty = True
    
    End If

End Sub

Private Sub MoveNextForResultTab()
        
    If tdgResult.Splits.Count > 1 Then
        Exit Sub
    End If
    
    If Not IsGridColumnSelected(tdgResult) Then
        Exit Sub
    End If
    
    Dim intSelectedColumn() As Integer
    intSelectedColumn = GetSelectedColumns(tdgResult)
    
    If intSelectedColumn(UBound(intSelectedColumn)) < tdgResult.Columns.Count - 1 Then
    
        Dim i As Integer, objViewField As ViewField
        For i = UBound(intSelectedColumn) To LBound(intSelectedColumn) Step -1
                
            MoveGridColumn tdgResult, intSelectedColumn(i), intSelectedColumn(i) + 1, objResultColumns
            ScrollGridByColumnMovement tdgResult, intSelectedColumn(i), intSelectedColumn(i) + 1
        
            Set objViewField = objView.GetViewFields(intSelectedColumn(i) + 1)
            objView.SetFieldSequence objViewField, intSelectedColumn(i) + 2
            
        Next i
        
        With tdgResult
            .SelEndCol = intSelectedColumn(UBound(intSelectedColumn)) + 1
            .SelStartCol = intSelectedColumn(LBound(intSelectedColumn)) + 1
        End With
                
    End If
    
End Sub

Private Sub tvwColumns_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    Dim tvhti As TVHITTESTINFO

    If (Button = vbLeftButton) Then
        ' determine if the mouse pointer is being depressed over the Node's
        ' checkbox (assumes that the Form's ScaleMode is set to vbTwips).
        tvhti.pt.x = x / Screen.TwipsPerPixelX
        tvhti.pt.y = y / Screen.TwipsPerPixelY
        If (SendMessage(tvwColumns.Hwnd, TVM_HITTEST, 0, tvhti)) Then
        
            If (tvhti.flags And TVHT_ONITEMSTATEICON) Then
                ' the value of the Node's Checked property will be toggled
                ' *after* this procedure finishes execution.
                Set objCheckedNode = tvwColumns.HitTest(x, y)
            End If
        
        End If   ' TVM_HITTEST
    End If   ' (Button = vbLeftButton)

End Sub

Private Sub tvwColumns_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    On Error GoTo ErrorHandler
    
    If (objCheckedNode Is Nothing) = False Then

      ' You didn't get a NodeCheck event (the variable is still set),
      ' the mouse pointer is *not* over the Node whose checkbox
      ' state has been toggled. Explicitly call the event procedure.
        CheckNode objCheckedNode, objCheckedNode.Checked, tvwColumns.Name
        blnIsViewFieldsDirty = True
        
        Set objCheckedNode = Nothing
        
    End If

Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
End Sub

'this is event is no more used because of bug in treeview control
Private Sub tvwColumns_NodeCheck(ByVal Node As MSComctlLib.Node)

'    CheckNode Node, Node.Checked, tvwColumns.Name
'    blnIsViewFieldsDirty = True
        
End Sub

Private Sub tvwDataSelector_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim tvhti As TVHITTESTINFO

    If (Button = vbLeftButton) Then
        ' determine if the mouse pointer is being depressed over the Node's
        ' checkbox (assumes that the Form's ScaleMode is set to vbTwips).
        tvhti.pt.x = x / Screen.TwipsPerPixelX
        tvhti.pt.y = y / Screen.TwipsPerPixelY
        If (SendMessage(tvwDataSelector.Hwnd, TVM_HITTEST, 0, tvhti)) Then
        
            If (tvhti.flags And TVHT_ONITEMSTATEICON) Then
                ' the value of the Node's Checked property will be toggled
                ' *after* this procedure finishes execution.
                Set objCheckedNode = tvwDataSelector.HitTest(x, y)
            End If
        
        End If   ' TVM_HITTEST
    End If   ' (Button = v
End Sub

Private Sub tvwDataSelector_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    On Error GoTo ErrorHandler
    
    If (objCheckedNode Is Nothing) = False Then

      ' You didn't get a NodeCheck event (the variable is still set),
      ' the mouse pointer is *not* over the Node whose checkbox
      ' state has been toggled. Explicitly call the event procedure.
        'tvwDataSelector_NodeCheck objCheckedNode
        CheckNode objCheckedNode, objCheckedNode.Checked, tvwDataSelector.Name
        Set objCheckedNode = Nothing
    End If
    
    Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

'this is event is no more used because of bug in treeview control
Private Sub tvwDataSelector_NodeCheck(ByVal Node As MSComctlLib.Node)
    
'    CheckNode Node, Node.Checked, tvwDataSelector.Name
    
End Sub

'Abstract   : Check/uncheck one node and all of it's child node
Private Sub CheckNode(ByVal Node As MSComctlLib.Node, ByVal Checked As Boolean, ByVal TreeViewName As String)
    
    'check the selected node
    Node.Checked = Checked
    
    'if node contains child nodes, check them also
    If Node.children > 0 Then
        
        Set Node = Node.Child
        CheckNode Node, Checked, TreeViewName
                
        While Not Node Is Nothing
        
            Set Node = Node.Next
            If Not Node Is Nothing Then
                CheckNode Node, Checked, TreeViewName
            End If
            
        Wend
    
    Else
                                        
        Select Case TreeViewName
           
            Case tvwColumns.Name
                
                UpdateViewFields Node
                objView.IsDirty = True
                
            Case tvwDataSelector.Name
                
                UpdateWellFilters Node, Checked
                UpdateWellNodeList Node
                
        End Select
        
    End If
            
End Sub

Private Sub UpdateViewFields(ByRef Node As MSComctlLib.Node)
                
    'get reference to view table field
    Dim objField As ViewTableField
    Set objField = GetViewTableFieldFromTreeViewNode(Node)
    
    'get key of the node
    Dim strKey() As String
    strKey = Split(Node.key, "-")
    
    'EAN, 13 Jan 2016
    'declare variable for calculation
    Dim strCalculation() As String
    
    Dim objViewField As ViewField, i As Integer, intMaxCount As Integer, intInsertPos As Integer
    Dim blnIsExist As Boolean
    
    intMaxCount = objViewFields.Count
    
    'if checked and has not been in collection, add node
    If Node.Checked Then   'add to collection
                                                                                                
        For i = 1 To intMaxCount
            '20050923
            'If objViewFields(i).ViewTable.SQLTableName = strKey(0) Then
            If objViewFields(i).ViewTable.TableAlias = strKey(0) Then
                'EAN, 12 Jan 2016
                'Check if calculated column using '-'
                If UBound(strKey) > 1 Then
                    strKey(1) = strKey(1) + "-" + strKey(2)
                End If
                'Check if calculated column using '+'
                'NO need
                If objViewFields(i).ViewTableField.SQLFieldName = strKey(1) Then
                    blnIsExist = True
                    Exit For
                End If
            End If
        Next i
        
        If Not blnIsExist Then
        
            Dim objTable As ViewTable
            Set objTable = objView.GetViewTables(strKey(0))
                    
            Set objViewField = New ViewField
            With objViewField
                .Sequence = objViewFields.Count + 1
                .FieldAlias = objField.FieldAlias
                .ViewTableField = objField
                .ViewTable = objTable
            End With
            
            objViewFields.Add objViewField ',  CStr(objViewField.Sequence)  ' Node.Key
            
            'add to list
            AddViewFieldToList objViewField
            
        End If
        
    'if exist in collection, remove it
    Else    'remove from collection
        
        For i = intMaxCount To 1 Step -1
        
            Set objViewField = objViewFields(i)
            '20050923
            'If objViewField.ViewTable.SQLTableName = strKey(0) Then
            If objViewField.ViewTable.TableAlias = strKey(0) Then
                If UBound(strKey) > 1 Then
                    strKey(1) = strKey(1) + "-" + strKey(2)
                End If
                If objViewField.ViewTableField.SQLFieldName = strKey(1) Then
                    objViewFields.Remove i
                    lvwSelectedColumn.ListItems.Remove i
                End If
            End If
                                                    
        Next i
        
'
'        If blnIsExist Then
'
'            'also remove from field filters and sort
'            RemoveViewSort strKey(0), strKey(1)
'            RemoveViewFilter strKey(0), strKey(1)
'
'        End If
        
    End If
        
    objView.SetViewFields objViewFields
    
End Sub

Private Sub AddViewFieldToList(ByRef ViewField As ViewField)
            
    'Dim strListItemKey As String
    'strListItemKey = ViewField.Table.SQLTableName & "-" & ViewField.SQLFieldName
    
    'If GetListViewItemByKey(lvwSelectedColumn, strListItemKey) Is Nothing Then
                                                                
        Dim Item As ListItem
        Set Item = lvwSelectedColumn.ListItems.Add(, , ViewField.ViewTableField.FieldGroup)
        With Item
            .ListSubItems.Add , , ViewField.FieldAlias
            .ListSubItems.Add , , GetDataTypeName(ViewField.ViewTableField.DataType)
            .Tag = ViewField.ViewTableField.Sequence
            .EnsureVisible
            .Selected = True
        End With
                
    'End If

End Sub

Private Sub RemoveColumnNodeFromList(ByRef Node As MSComctlLib.Node)
    
    If Not GetListViewItemByKey(lvwSelectedColumn, Node.key) Is Nothing Then
        lvwSelectedColumn.ListItems.Remove Node.key
    End If
                
End Sub

Private Sub UpdateWellFilters(ByRef Node As MSComctlLib.Node, ByVal Checked As Boolean)
    
    Dim strWellFilters() As String
    strWellFilters = objView.GetWellFilters
    
    If Checked Then
        AddStringToArray strWellFilters, Mid$(Node.key, 5, Len(Node.key) - 4)
    Else
        RemoveStringFromArray strWellFilters, Mid$(Node.key, 5, Len(Node.key) - 4)
    End If
    
    objView.SetWellFilters strWellFilters
     
End Sub

Private Sub UpdateWellNodeList(ByRef Node As MSComctlLib.Node)
    
    If Node.Checked Then
        AddWellNodeToList Node
    Else
        RemoveWellNodeFromList Node
    End If
    
End Sub

Private Sub AddWellNodeToList(ByRef Node As MSComctlLib.Node)
    
    Dim objSelection As Collection
    Set objSelection = New Collection
    
    Dim objNode As Node
    Set objNode = Node
    
    While Not objNode.Parent Is Nothing
        
        If objSelection.Count > 0 Then
            objSelection.Add objNode, , 1
        Else
            objSelection.Add objNode
        End If
        
        Set objNode = objNode.Parent
        
    Wend
                        
    If GetListViewItemByKey(lvwSelectedWell, Node.key) Is Nothing Then
    
        Dim objItem As ListItem, i As Integer
        For i = 1 To lvwSelectedWell.ListItems.Count
            If CLng(Node.Tag) < lvwSelectedWell.ListItems(i).Tag Then
                Exit For
            End If
        Next i
                
        Set objItem = lvwSelectedWell.ListItems.Add(i, Node.key, CStr(objSelection(1)))
        objItem.Tag = Node.Tag
        
        Dim intMax As Integer
        intMax = objSelection.Count
        
        If intMax > 1 Then
            objItem.ListSubItems.Add 1, , CStr(objSelection(2))
        End If
                        
    End If
    
    Set objSelection = Nothing
    
End Sub

Public Sub RemoveWellNodeFromList(ByRef Node As MSComctlLib.Node)
        
    If Not GetListViewItemByKey(lvwSelectedWell, Node.key) Is Nothing Then
        lvwSelectedWell.ListItems.Remove Node.key
    End If
    
End Sub

'Abstract   : Update ViewFilter collection
Private Function UpdateViewFromFilterTab() As Boolean
                
    UpdateViewFromFilterTab = True
    
    If Trim$(cboFilterColumn.Text) <> STRING_NO_SELECTION Then
        
        If IsValidFieldFilter Then
        
            Dim objViewFilter As ViewFilter
            Set objViewFilter = GetViewFilterFromUI
            
            If chkMultipleFilters.Value = vbChecked Then
                Dim objFieldFilters As Collection
                Set objFieldFilters = objView.GetFieldFilters
                
                If Not objFieldFilters Is Nothing Then
                    If objView.GetFieldFilters.Count = 1 And lvwFilter.ListItems.Count = 0 Then
                        objView.SetFieldFilters Nothing
                    End If
                End If
                
                AddViewFilterToView objViewFilter
                'AddViewFilterToListView objViewFilter
                cmdRemove.Enabled = True
                
            Else
                Dim objFilters As Collection
                Set objFilters = New Collection
                objFilters.Add objViewFilter
                
                objView.SetFieldFilters objFilters
                'AddViewFilterToView objViewFilter
            End If
                        
        Else
        
            UpdateViewFromFilterTab = False
            
        End If
    
    Else
        
        If chkMultipleFilters.Value <> vbChecked Then
            
            objView.SetFieldFilters Nothing
            
        End If
    
    End If
        
End Function

Private Sub UpdateViewFromAdvancedTab()

    'tdgAdvanced.EditActive = False
    Dim objArray As XArrayDB
    Set objArray = tdgAdvanced.Array
    
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim lngMaxColumn As Integer
    lngMaxColumn = objViewFields.Count ' objArray.UpperBound(2)
    
    Dim i As Integer, objViewField As ViewField, objViewFieldDummy As ViewField, intUnit As Integer
    intUnit = 0
    For i = 1 To lngMaxColumn
        Set objViewField = objViewFields(i)
'EAN, 15 Jan 2016
'add Property ShowUnit
        With objViewField
            .UnitName = IIf(CStr(objArray.Value(i - 1, 1)) = "<default>", "", CStr(objArray.Value(i - 1, 1)))
            .ShowUnit = CBool(objArray.Value(i - 1, 2))
            .FieldAlias = CStr(objArray.Value(i - 1, 3))
            .FormatString = CStr(objArray.Value(i - 1, 4))
            If Trim$(objArray.Value(i - 1, 5) & "") <> "" Then
                .MaxLength = CInt(objArray.Value(i - 1, 5))
            Else
                .MaxLength = 0
            End If
            .StartInNewLine = CBool(objArray.Value(i - 1, 6))
            .SuppressDuplicate = CBool(objArray.Value(i - 1, 7))
        End With
        

'EAN, 15 Jan 2016
'        With objViewField
'            .UnitName = IIf(CStr(objArray.Value(i - 1, 1)) = "<default>", "", CStr(objArray.Value(i - 1, 1)))
'            .FieldAlias = CStr(objArray.Value(i - 1, 2))
'            .FormatString = CStr(objArray.Value(i - 1, 3))
'            If Trim$(objArray.Value(i - 1, 4) & "") <> "" Then
'                .MaxLength = CInt(objArray.Value(i - 1, 4))
'            Else
'                .MaxLength = 0
'            End If
'            .StartInNewLine = CBool(objArray.Value(i - 1, 5))
'            .SuppressDuplicate = CBool(objArray.Value(i - 1, 6))
'        End With
    
    Next i
    
    objView.SetViewFields objViewFields
    
End Sub

Private Sub UpdateViewFromGraphTab()
    
    With objView
        If cboAxesY.ListIndex > -1 Then
            .AxesY = objViewFields(cboAxesY.ItemData(cboAxesY.ListIndex) + 1)
        Else
            .AxesY = Nothing
        End If
        If cboAxesX.ListIndex > -1 Then
            Dim objAxesX As Collection
            Set objAxesX = New Collection
            objAxesX.Add objViewFields(cboAxesX.ItemData(cboAxesX.ListIndex) + 1)
            .SetAxesX objAxesX
        Else
            .SetAxesX Nothing
        End If
'        If lstAxesX.SelCount > 0 Then
'            Dim i As Integer, objAxesX As Collection
'            Set objAxesX = New Collection
'            For i = 0 To lstAxesX.ListCount - 1
'                If lstAxesX.Selected(i) Then
'                    objAxesX.Add objViewFields(lstAxesX.ItemData(i) + 1)
'                End If
'            Next i
'            .SetAxesX objAxesX
'        Else
'            .SetAxesX Nothing
'        End If
        If cboGroupBy.ListIndex > -1 Then
            .GraphGrouping = objViewFields(cboGroupBy.ItemData(cboGroupBy.ListIndex) + 1)
        Else
            .GraphGrouping = Nothing
        End If
    End With
    
End Sub

Private Sub UpdateViewFromExportTab()
    
    With objView
        .IsHeader = (chkShowHeader.Value = vbChecked)
        .IsUnit = (chkShowUnit.Value = vbChecked)
        .ExportFileName = Trim$(txtFileName.Text)
        .Destination = Trim$(cboDestination.Text)
    End With
    
End Sub

'Abstract   : Check selected well filters in tree view
Private Sub SetWellFilters()
    
    Dim objNode As MSComctlLib.Node, strKey As String
    Dim varWellFilter As Variant, strWellFilters() As String
    
    strWellFilters = objView.GetWellFilters
    
    For Each varWellFilter In strWellFilters
        
        If Trim$(CStr(varWellFilter)) <> "" Then
            
            strKey = Trim$(CStr(varWellFilter))
            
            Set objNode = GetTreeViewNodeByKey(tvwDataSelector, strKey)
            
            If Not objNode Is Nothing Then
                
                objNode.Checked = True
                
                If Not objNode.Parent.Expanded Then
                
                    ExpandNodeUntilRoot objNode
                    
                End If
                
            End If
            
        End If
        
    Next varWellFilter
    
End Sub

'Abstract   : Check selected ViewTableField in tree view
Private Sub SetViewFields()
    
    Dim objNode As MSComctlLib.Node
    Dim objViewField As ViewField, strKey As String
    
    For Each objViewField In objViewFields
        
        strKey = GetColumnTreeViewKey(objViewField)
        Set objNode = GetTreeViewNodeByKey(tvwColumns, strKey)
        
        If Not objNode Is Nothing Then
            objNode.Checked = True
            If Not objNode.Parent.Expanded Then
                objNode.Parent.Expanded = True
            End If
        End If
        
        AddViewFieldToList objViewField
                    
    Next objViewField
                    
End Sub

Private Sub RefreshSelectedColumnList()
    
    Dim intSelectedIndex As Integer
    intSelectedIndex = GetIndexOfListViewSelectedItem(lvwSelectedColumn)
    
    lvwSelectedColumn.ListItems.Clear
    
    Dim objViewFields As Collection
    Set objViewFields = objView.GetViewFields
    
    Dim objViewField As ViewField
    For Each objViewField In objViewFields
                
        AddViewFieldToList objViewField
                    
    Next objViewField
    
    If intSelectedIndex > 0 And intSelectedIndex <= lvwSelectedColumn.ListItems.Count Then
        lvwSelectedColumn.ListItems(intSelectedIndex).Selected = True
        lvwSelectedColumn.ListItems(intSelectedIndex).EnsureVisible
    End If
    
End Sub

Private Sub txtFileName_Change()

    txtFileName.ToolTipText = Trim$(txtFileName.Text)
    
End Sub

Private Sub UpdateComboBoxCondition(ByVal DataType As DataTypeEnum)
            
    With cboFilterCondition
        
        Dim intPrevIndex As Integer
        intPrevIndex = .ListIndex
        
        .Clear
        
        If DataType = DataTypeDate Then
            .AddItem "on"
            .AddItem "after"
            .AddItem "on or after"
            .AddItem "before"
            .AddItem "on or before"
        ElseIf DataType = DataTypeBoolean Then
            .AddItem "is true"
            .AddItem "is false"
        Else
            .AddItem "equals"
            .AddItem "greater than"
            .AddItem "greater than or equal to"
            .AddItem "smaller than"
            .AddItem "smaller than or equal to"
        End If
                        
        If DataType = DataTypeString Or DataType = DataTypeLongString Then
            .AddItem "contains"
            .AddItem "begins with"
            .AddItem "is empty"
            .AddItem "is not empty"
        End If
        
        If intPrevIndex < .ListCount Then
            .ListIndex = intPrevIndex
        End If
        
    End With
    
End Sub

Private Sub CheckDefaultWell()
      
    If gstrCurrentWell <> "" Then
        
        If GetWellTableIndex > 0 Then
        
            Dim objNode As MSComctlLib.Node
            Set objNode = GetTreeViewNodeByKey(tvwDataSelector, "Key:" & gstrCurrentWell)
            
            If Not objNode Is Nothing Then
                CheckNode objNode, True, tvwDataSelector.Name
                ExpandNodeUntilRoot objNode
            End If
            
        End If
        
    End If
    
End Sub

Private Function GetWellTableIndex() As Integer
    
    Dim objTables As Collection
    Set objTables = objView.GetViewTables
    
    Dim i As Integer, objTable As ViewTable
    For i = 1 To objTables.Count
        
        Set objTable = objTables(i)
        If UCase$(Trim$(objTable.SQLTableName)) = TABLE_NAME_WELL_TABLE Then
            Exit For
        End If
        
    Next i
    
    If i <= objTables.Count Then    'found
        GetWellTableIndex = i
    End If
    
End Function

Private Function GetViewTableFieldFromTreeViewNode(ByRef Node As MSComctlLib.Node) As ViewTableField
    
    'get key of the node
    Dim strKey() As String
    strKey = Split(Node.key, "-")
    'EAN, 11 Jan 2016
    'Check if calculated column
    If (UBound(strKey) > 1) Then
        strKey(1) = strKey(1) + "-" + strKey(2)
    End If
        
    Set GetViewTableFieldFromTreeViewNode = objView.GetViewTables(strKey(0)).GetViewTableFields(strKey(1))
    
End Function

Private Function GetColumnTreeViewKey(ByRef ViewField As ViewField) As String
    
    GetColumnTreeViewKey = ViewField.ViewTable.TableAlias & "-" & ViewField.ViewTableField.SQLFieldName
    
End Function

Private Sub DisableSaveButtons()
    
    tlbMain.Buttons(TOOLBAR_KEY_SAVE).Enabled = False
    tlbMain.Buttons(TOOLBAR_KEY_SAVE_AS).Enabled = False
    
End Sub


