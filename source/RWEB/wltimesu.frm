VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLTimeSummary 
   Caption         =   "Wireline Time Summary"
   ClientHeight    =   4515
   ClientLeft      =   1380
   ClientTop       =   1470
   ClientWidth     =   7935
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4515
   ScaleWidth      =   7935
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   3240
      TabIndex        =   7
      Top             =   4080
      UseMaskColor    =   -1  'True
      Width           =   1215
   End
   Begin TabDlg.SSTab tabTimeSummary 
      Height          =   3735
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7485
      _ExtentX        =   13203
      _ExtentY        =   6588
      _Version        =   327680
      Tab             =   2
      TabHeight       =   520
      TabCaption(0)   =   "Lost Time"
      TabPicture(0)   =   "wltimesu.frx":0000
      Tab(0).ControlCount=   1
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      TabCaption(1)   =   "Down Time"
      TabPicture(1)   =   "wltimesu.frx":001C
      Tab(1).ControlCount=   1
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame2"
      Tab(1).Control(0).Enabled=   0   'False
      TabCaption(2)   =   "Bookmarks"
      TabPicture(2)   =   "wltimesu.frx":0038
      Tab(2).ControlCount=   1
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "Frame3"
      Tab(2).Control(0).Enabled=   0   'False
      Begin VB.Frame Frame3 
         Caption         =   "Bookmarks"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   240
         TabIndex        =   3
         Top             =   480
         Width           =   6855
         Begin TrueDBGrid80.TDBGrid DBGrid3 
            Bindings        =   "wltimesu.frx":0054
            Height          =   2295
            Left            =   120
            OleObjectBlob   =   "wltimesu.frx":006A
            TabIndex        =   6
            Top             =   240
            Width           =   6615
         End
         Begin VB.Data dsBookmarks 
            Caption         =   "Data1"
            Connect         =   "Access"
            DatabaseName    =   ""
            DefaultCursorType=   0  'DefaultCursor
            DefaultType     =   2  'UseODBC
            Exclusive       =   0   'False
            Height          =   345
            Left            =   5640
            Options         =   0
            ReadOnly        =   0   'False
            RecordsetType   =   1  'Dynaset
            RecordSource    =   "Wireline Ops Table"
            Top             =   2640
            Visible         =   0   'False
            Width           =   1140
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Down Time"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   -74760
         TabIndex        =   2
         Top             =   480
         Width           =   6945
         Begin TrueDBGrid80.TDBGrid DBGrid2 
            Bindings        =   "wltimesu.frx":255C
            Height          =   2295
            Left            =   120
            OleObjectBlob   =   "wltimesu.frx":2571
            TabIndex        =   5
            Top             =   240
            Width           =   6645
         End
         Begin VB.Data dsDownTime 
            Caption         =   "Data1"
            Connect         =   "Access"
            DatabaseName    =   ""
            DefaultCursorType=   0  'DefaultCursor
            DefaultType     =   2  'UseODBC
            Exclusive       =   0   'False
            Height          =   345
            Left            =   3885
            Options         =   0
            ReadOnly        =   0   'False
            RecordsetType   =   1  'Dynaset
            RecordSource    =   "Wireline Ops Table"
            Top             =   1485
            Visible         =   0   'False
            Width           =   1140
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Lost Time"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   -74760
         TabIndex        =   1
         Top             =   480
         Width           =   6975
         Begin TrueDBGrid80.TDBGrid DBGrid1 
            Bindings        =   "wltimesu.frx":4A63
            Height          =   2415
            Left            =   120
            OleObjectBlob   =   "wltimesu.frx":4A78
            TabIndex        =   4
            Top             =   240
            Width           =   6615
         End
         Begin VB.Data dsLostTime 
            Caption         =   "Data1"
            Connect         =   "Access"
            DatabaseName    =   ""
            DefaultCursorType=   0  'DefaultCursor
            DefaultType     =   2  'UseODBC
            Exclusive       =   0   'False
            Height          =   345
            Left            =   5160
            Options         =   0
            ReadOnly        =   0   'False
            RecordsetType   =   1  'Dynaset
            RecordSource    =   "Wireline Ops Table"
            Top             =   2640
            Visible         =   0   'False
            Width           =   1140
         End
      End
   End
End
Attribute VB_Name = "frmWLTimeSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public lRunSequence As Long

Public Sub Initialise()
On Error Resume Next
    Dim i As Integer
        
    ' Ensure we're using the right database!
    dsLostTime.DatabaseName = sDBPathName
    dsDownTime.DatabaseName = sDBPathName
    dsBookmarks.DatabaseName = sDBPathName
    UpdateLostTime
    UpDateDownTime
    UpdateBookMarks
    Centre Me

End Sub

Private Sub UpdateLostTime()
    On Error Resume Next
    dsLostTime.DatabaseName = sDBPathName
    dsLostTime.RecordSource = "SELECT [Wireline Ops Table].*" _
            & " FROM ([Wireline Header Table] INNER JOIN [Wireline Run Table]" _
            & " ON [Wireline Header Table].WHAuto = [Wireline Run Table].WHAuto)" _
            & " INNER JOIN [Wireline Ops Table] ON [Wireline Run Table].WRAuto = " _
            & " [Wireline Ops Table].WRAuto" _
            & " WHERE ((([Wireline Header Table].[Well Sequence])= " & WellID & ")" _
            & " AND (([Wireline Run Table].WHAuto)= " & lCurrentLoggingSuite & ")" _
            & " AND (([Wireline Ops Table].[Lost Time])=1))" _
            & " ORDER BY [Event Date TIME From],[Event Time From]"
    dsLostTime.Refresh

End Sub

Private Sub UpDateDownTime()
On Error Resume Next
    dsDownTime.DatabaseName = sDBPathName
    dsDownTime.RecordSource = "SELECT [Wireline Ops Table].* " _
            & " FROM ([Wireline Header Table] INNER JOIN [Wireline Run Table]" _
            & " ON [Wireline Header Table].WHAuto = [Wireline Run Table].WHAuto)" _
            & " INNER JOIN [Wireline Ops Table] ON [Wireline Run Table].WRAuto = " _
            & " [Wireline Ops Table].WRAuto" _
            & " WHERE ((([Wireline Header Table].[Well Sequence])= " & WellID & ")" _
            & " AND (([Wireline Run Table].WHAuto)= " & lCurrentLoggingSuite & ")" _
            & " AND (([Wireline Ops Table].[Down Time])=1))" _
            & " ORDER BY [Event Date TIME From],[Event Time From]"
    dsDownTime.Refresh

End Sub

Private Sub UpdateBookMarks()
    On Error Resume Next
    dsBookmarks.DatabaseName = sDBPathName
    dsBookmarks.RecordSource = "SELECT [Wireline Ops Table].* " _
            & " FROM ([Wireline Header Table] INNER JOIN [Wireline Run Table]" _
            & " ON [Wireline Header Table].WHAuto = [Wireline Run Table].WHAuto)" _
            & " INNER JOIN [Wireline Ops Table] ON [Wireline Run Table].WRAuto = " _
            & " [Wireline Ops Table].WRAuto" _
            & " WHERE ((([Wireline Header Table].[Well Sequence])= " & WellID & ")" _
            & " AND (([Wireline Run Table].WHAuto)= " & lCurrentLoggingSuite & ")" _
            & " AND (([Wireline Ops Table].Bookmark)=1))" _
            & " ORDER BY [Event Date TIME From],[Event Time From]"
    dsBookmarks.Refresh

End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub

