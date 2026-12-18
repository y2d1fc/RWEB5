VERSION 4.00
Begin VB.Form frmCuttingsHeader 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cuttings Description Header"
   ClientHeight    =   9720
   ClientLeft      =   60
   ClientTop       =   300
   ClientWidth     =   9270
   ControlBox      =   0   'False
   Height          =   10125
   Left            =   0
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   0
   ScaleWidth      =   0
   Top             =   -45
   Width           =   9390
   Begin VB.Frame Frame1 
      Caption         =   "Lithology Tabs for interval 1000 to 1010"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   0
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   5055
      Left            =   120
      TabIndex        =   7
      Top             =   4080
      Width           =   9015
      Begin VB.CommandButton Command2 
         Caption         =   "Delete Tab"
         Height          =   375
         Left            =   7680
         TabIndex        =   23
         Top             =   1080
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Add Tab"
         Height          =   375
         Left            =   7680
         TabIndex        =   22
         Top             =   600
         Width           =   1095
      End
      Begin TabDlg.SSTab tabLithology 
         Height          =   4455
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Visible         =   0   'False
         Width           =   7335
         _Version        =   65536
         _ExtentX        =   12938
         _ExtentY        =   7858
         _StockProps     =   15
         Caption         =   "Sandstone 20%"
         Enabled         =   0   'False
         TabsPerRow      =   3
         Tab             =   0
         TabOrientation  =   0
         Tabs            =   4
         Style           =   0
         TabMaxWidth     =   0
         TabHeight       =   529
         TabCaption(0)   =   "Sandstone 20%"
         Tab(0).ControlCount=   11
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label8(0)"
         Tab(0).Control(1)=   "Label7(0)"
         Tab(0).Control(2)=   "txtFluorescence(0)"
         Tab(0).Control(3)=   "txtDescription(0)"
         Tab(0).Control(4)=   "Combo2(0)"
         Tab(0).Control(5)=   "Combo1(0)"
         Tab(0).Control(6)=   "Command3"
         Tab(0).Control(7)=   "Command4"
         Tab(0).Control(8)=   "Combo2(2)"
         Tab(0).Control(9)=   "Check1"
         Tab(0).Control(10)=   "Command7"
         TabCaption(1)   =   "Limestone 20%"
         Tab(1).ControlCount=   7
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label8(1)"
         Tab(1).Control(1)=   "Label7(1)"
         Tab(1).Control(2)=   "Combo1(1)"
         Tab(1).Control(3)=   "Combo2(1)"
         Tab(1).Control(4)=   "Text1(1)"
         Tab(1).Control(5)=   "txtDescription(1)"
         Tab(1).Control(6)=   "txtFluorescence(1)"
         TabCaption(2)   =   "Basalt 30%"
         Tab(2).ControlCount=   0
         Tab(2).ControlEnabled=   0   'False
         TabCaption(3)   =   "Claystone 30%"
         Tab(3).ControlCount=   0
         Tab(3).ControlEnabled=   0   'False
         Begin VB.CommandButton Command7 
            Caption         =   "Add To Report"
            Height          =   495
            Left            =   6000
            TabIndex        =   44
            Top             =   2040
            Width           =   975
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Autotext"
            Height          =   375
            Left            =   6120
            TabIndex        =   41
            Top             =   2800
            Width           =   975
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            Index           =   2
            ItemData        =   "Cuthdtab.frx":0000
            Left            =   4800
            List            =   "Cuthdtab.frx":0007
            TabIndex        =   40
            Text            =   "20%"
            Top             =   1080
            Width           =   735
         End
         Begin VB.CommandButton Command4 
            Caption         =   "Cancel"
            Height          =   375
            Left            =   6000
            TabIndex        =   37
            Top             =   1320
            Width           =   975
         End
         Begin VB.CommandButton Command3 
            Caption         =   "OK"
            Height          =   375
            Left            =   6000
            TabIndex        =   36
            Top             =   840
            Width           =   975
         End
         Begin VB.ComboBox Combo1 
            Height          =   315
            Index           =   0
            Left            =   240
            TabIndex        =   17
            Text            =   "Silty"
            Top             =   1080
            Width           =   1815
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            Index           =   0
            Left            =   2280
            TabIndex        =   16
            Text            =   "Sandstone"
            Top             =   1080
            Width           =   2295
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   15
            Top             =   1800
            Width           =   5535
         End
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   0
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   14
            Top             =   3240
            Width           =   6735
         End
         Begin VB.TextBox txtFluorescence 
            DataField       =   "Fluorescence"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   13
            Top             =   3240
            Width           =   7095
         End
         Begin VB.TextBox txtDescription 
            DataField       =   "Description"
            DataSource      =   "dsLithology"
            Height          =   975
            Index           =   1
            Left            =   -74760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   12
            Top             =   1800
            Width           =   7095
         End
         Begin VB.TextBox Text1 
            Height          =   315
            Index           =   1
            Left            =   -70080
            TabIndex        =   11
            Text            =   "20%"
            Top             =   1080
            Width           =   735
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            Index           =   1
            Left            =   -72720
            TabIndex        =   10
            Text            =   "Sandstone"
            Top             =   1080
            Width           =   2295
         End
         Begin VB.ComboBox Combo1 
            Height          =   315
            Index           =   1
            Left            =   -74760
            TabIndex        =   9
            Text            =   "Silty"
            Top             =   1080
            Width           =   1815
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   21
            Top             =   1560
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   20
            Top             =   3000
            Width           =   2055
         End
         Begin VB.Label Label7 
            Caption         =   "Description"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   -74760
            TabIndex        =   19
            Top             =   1560
            Width           =   1935
         End
         Begin VB.Label Label8 
            Caption         =   "Fluorescence"
            BeginProperty Font 
               name            =   "MS Sans Serif"
               charset         =   0
               weight          =   700
               size            =   8.25
               underline       =   0   'False
               italic          =   0   'False
               strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   -74760
            TabIndex        =   18
            Top             =   3000
            Width           =   2055
         End
      End
      Begin VB.Label Label9 
         Caption         =   "(Total = 88%)"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   0
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   7680
         TabIndex        =   43
         Top             =   1920
         Width           =   1250
      End
      Begin VB.Label Label6 
         Caption         =   "(Total = 100%)"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   0
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   7680
         TabIndex        =   42
         Top             =   1680
         Width           =   1250
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Cuttings Intervals"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   0
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   3735
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   9015
      Begin VB.Frame Frame2 
         Caption         =   "Filter criteria"
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   0
            weight          =   700
            size            =   8.25
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   120
         TabIndex        =   24
         Top             =   2280
         Width           =   8775
         Begin VB.CommandButton Command6 
            Caption         =   "Reset"
            Height          =   375
            Left            =   7560
            TabIndex        =   39
            Top             =   720
            Width           =   1095
         End
         Begin VB.CommandButton Command5 
            Caption         =   "Query"
            Height          =   375
            Left            =   7560
            TabIndex        =   38
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox Combo5 
            Height          =   315
            ItemData        =   "Cuthdtab.frx":0010
            Left            =   1320
            List            =   "Cuthdtab.frx":001D
            TabIndex        =   34
            Text            =   "greater than"
            Top             =   720
            Width           =   1695
         End
         Begin VB.TextBox Text4 
            Height          =   315
            Left            =   3120
            TabIndex        =   33
            Text            =   "15"
            Top             =   720
            Width           =   495
         End
         Begin VB.ComboBox Combo4 
            Height          =   315
            Left            =   5880
            TabIndex        =   31
            Text            =   "Limestone"
            Top             =   330
            Width           =   1455
         End
         Begin VB.ComboBox Combo3 
            Height          =   315
            Left            =   4440
            TabIndex        =   30
            Text            =   "<any qualifier>"
            Top             =   330
            Width           =   1455
         End
         Begin VB.TextBox Text3 
            Height          =   285
            Left            =   2880
            TabIndex        =   28
            Text            =   "140"
            Top             =   330
            Width           =   615
         End
         Begin VB.TextBox Text2 
            Height          =   285
            Left            =   1920
            TabIndex        =   26
            Text            =   "120"
            Top             =   330
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "%"
            Height          =   255
            Left            =   3720
            TabIndex        =   35
            Top             =   720
            Width           =   255
         End
         Begin VB.Label Label4 
            Caption         =   "with percentage"
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   765
            Width           =   1215
         End
         Begin VB.Label Label3 
            Caption         =   "containing"
            Height          =   270
            Left            =   3600
            TabIndex        =   29
            Top             =   370
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "to"
            Height          =   375
            Left            =   2640
            TabIndex        =   27
            Top             =   330
            Width           =   255
         End
         Begin VB.Label Label1 
            Caption         =   "Show only intervals from"
            Height          =   255
            Left            =   120
            TabIndex        =   25
            Top             =   330
            Width           =   1815
         End
      End
      Begin VB.Data dsCuttingsDescription 
         Connect         =   "Access"
         DatabaseName    =   ""
         Exclusive       =   0   'False
         Height          =   300
         Left            =   6360
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "Cuttings Description Header Table"
         Top             =   3120
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.CommandButton btnCopyCuttings 
         Caption         =   "Copy Last..."
         Height          =   375
         Left            =   7680
         TabIndex        =   5
         Top             =   1800
         Width           =   1095
      End
      Begin VB.CommandButton btnAddCuttings 
         Caption         =   "Add New..."
         Height          =   375
         Left            =   7680
         TabIndex        =   4
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton btnEditCuttings 
         Caption         =   "Edit..."
         Height          =   375
         Left            =   7680
         TabIndex        =   3
         Top             =   840
         Width           =   1095
      End
      Begin VB.CommandButton btnDeleteCuttings 
         Caption         =   "Delete"
         Height          =   375
         Left            =   7680
         TabIndex        =   2
         Top             =   1320
         Width           =   1095
      End
      Begin MSDBGrid.DBGrid dbgCuttingsDescription 
         Bindings        =   "Cuthdtab.frx":0044
         Height          =   1815
         Left            =   240
         OleObjectBlob   =   "Cuthdtab.frx":0062
         TabIndex        =   6
         Top             =   360
         Width           =   7350
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   9240
      Width           =   1215
   End
End
Attribute VB_Name = "frmCuttingsHeader"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Private Sub btnOK_Click()
    Hide
    frmCuttingsHeader2.Show
End Sub

Private Sub Command1_Click()
   Combo2(1).Click
End Sub
