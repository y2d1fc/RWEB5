VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLoggingSuite 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Logging Suite"
   ClientHeight    =   5835
   ClientLeft      =   1410
   ClientTop       =   2205
   ClientWidth     =   13905
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   41
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5835
   ScaleWidth      =   13905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   10830
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLSUITE.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   11940
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLSUITE.frx":02B5
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   11580
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLSUITE.frx":03B7
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   11220
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLSUITE.frx":08A9
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5340
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.Frame Frame3 
      Caption         =   "Printing"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   12330
      TabIndex        =   11
      Top             =   2040
      Width           =   1455
      Begin VB.CommandButton btnPreview 
         Caption         =   "Re&ports..."
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   12420
      TabIndex        =   10
      Top             =   5340
      Width           =   1215
   End
   Begin VB.CommandButton btnDeleteSuite 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   3000
      TabIndex        =   6
      Top             =   5340
      Width           =   1215
   End
   Begin VB.CommandButton btnEditSuite 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   5340
      Width           =   1215
   End
   Begin VB.CommandButton btnAddSuite 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   5340
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Suite Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   12330
      TabIndex        =   1
      Top             =   120
      Width           =   1455
      Begin VB.CommandButton cmdHornerPlot 
         Caption         =   "&Horner Plot..."
         Height          =   375
         Left            =   120
         TabIndex        =   13
         Top             =   1200
         Width           =   1215
      End
      Begin VB.CommandButton btnMuddata 
         Caption         =   "&Mud Data..."
         Height          =   375
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton btnLoggingRuns 
         Caption         =   "&Runs..."
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
   End
   Begin VB.Frame frame1 
      Caption         =   "Wireline Logging Suite Summary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5085
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12075
      Begin TrueDBGrid80.TDBGrid dbgLoggingSuite 
         Height          =   4695
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   11805
         _ExtentX        =   20823
         _ExtentY        =   8281
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Date"
         Columns(0).DataField=   "Date"
         Columns(0).DataWidth=   19
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Suite"
         Columns(1).DataField=   "Suite"
         Columns(1).DataWidth=   255
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Depth Ref"
         Columns(2).DataField=   "Depth Ref"
         Columns(2).DataWidth=   255
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Date Start"
         Columns(3).DataField=   "Date Start"
         Columns(3).DataWidth=   19
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Date End"
         Columns(4).DataField=   "Date End"
         Columns(4).DataWidth=   19
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Service Company"
         Columns(5).DataField=   "Service Company"
         Columns(5).DataWidth=   255
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Engineers"
         Columns(6).DataField=   "Engineers"
         Columns(6).DataWidth=   255
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Witnesses"
         Columns(7).DataField=   "Witnesses"
         Columns(7).DataWidth=   255
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Bit Size (x)"
         Columns(8).DataField=   "Bit Size"
         Columns(8).DataWidth=   23
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Drillers Depth (x MDRT)"
         Columns(9).DataField=   "Drillers Depth"
         Columns(9).DataWidth=   23
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Loggers Depth (x MDRT)"
         Columns(10).DataField=   "Loggers Depth"
         Columns(10).DataWidth=   23
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Loggers Depth (x TVDRT)"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Drillers Shoe Depth (x MDRT)"
         Columns(12).DataField=   "Drillers Shoe Depth"
         Columns(12).DataWidth=   23
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Loggers Shoe Depth (x MDRT)"
         Columns(13).DataField=   "Loggers Shoe Depth"
         Columns(13).DataWidth=   11
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Survey Type"
         Columns(14).DataField=   "Survey Type"
         Columns(14).DataWidth=   255
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Surface Temp (x)"
         Columns(15).DataField=   "Surface Temp"
         Columns(15).DataWidth=   23
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Sea Bed Temp (x)"
         Columns(16).DataField=   "Sea Bed Temp"
         Columns(16).DataWidth=   23
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "Max BHT Temp (x)"
         Columns(17).DataField=   "Max BHT Temp"
         Columns(17).DataWidth=   23
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Max BHT Depth (x TVDRT)"
         Columns(18).DataField=   "Max BHT depth"
         Columns(18).DataWidth=   23
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "Max Deviation (x)"
         Columns(19).DataField=   "Max Deviation"
         Columns(19).DataWidth=   23
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(20)._VlistStyle=   0
         Columns(20)._MaxComboItems=   5
         Columns(20).Caption=   "Deviation Depth (x MDRT)"
         Columns(20).DataField=   "Deviation Depth"
         Columns(20).DataWidth=   23
         Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(21)._VlistStyle=   0
         Columns(21)._MaxComboItems=   5
         Columns(21).Caption=   "Unit Number"
         Columns(21).DataField=   "Unit Number"
         Columns(21).DataWidth=   255
         Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(22)._VlistStyle=   0
         Columns(22)._MaxComboItems=   5
         Columns(22).Caption=   "Unit Type"
         Columns(22).DataField=   "Unit Type"
         Columns(22).DataWidth=   255
         Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(23)._VlistStyle=   0
         Columns(23)._MaxComboItems=   5
         Columns(23).Caption=   "Hole Problems"
         Columns(23).DataField=   "Hole Problems"
         Columns(23).DataWidth=   65535
         Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(24)._VlistStyle=   0
         Columns(24)._MaxComboItems=   5
         Columns(24).Caption=   "Comments"
         Columns(24).DataField=   "Comments"
         Columns(24).DataWidth=   65535
         Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(25)._VlistStyle=   0
         Columns(25)._MaxComboItems=   5
         Columns(25).DataField=   ""
         Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(26)._VlistStyle=   0
         Columns(26)._MaxComboItems=   5
         Columns(26).DataField=   ""
         Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   27
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=27"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2593"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2514"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=3"
         Splits(0)._ColumnProps(7)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=4"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(19)=   "Column(2).Order=5"
         Splits(0)._ColumnProps(20)=   "Column(3).Width=2593"
         Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=2514"
         Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(25)=   "Column(3).Order=6"
         Splits(0)._ColumnProps(26)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(27)=   "Column(4).Width=2593"
         Splits(0)._ColumnProps(28)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._WidthInPix=2514"
         Splits(0)._ColumnProps(30)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(31)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(32)=   "Column(4).Order=7"
         Splits(0)._ColumnProps(33)=   "Column(4)._AlignLeft=0"
         Splits(0)._ColumnProps(34)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(35)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(36)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(37)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(38)=   "Column(5)._ColStyle=131584"
         Splits(0)._ColumnProps(39)=   "Column(5).Order=8"
         Splits(0)._ColumnProps(40)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(41)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(42)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(43)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(44)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(45)=   "Column(6).Order=9"
         Splits(0)._ColumnProps(46)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(47)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(48)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(49)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(50)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(51)=   "Column(7).Order=10"
         Splits(0)._ColumnProps(52)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(53)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(54)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(55)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(56)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(57)=   "Column(8).Order=11"
         Splits(0)._ColumnProps(58)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(59)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(60)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(61)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(62)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(63)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(64)=   "Column(9).Order=12"
         Splits(0)._ColumnProps(65)=   "Column(9)._AlignLeft=0"
         Splits(0)._ColumnProps(66)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(67)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(69)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(70)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(71)=   "Column(10).Order=13"
         Splits(0)._ColumnProps(72)=   "Column(10)._AlignLeft=0"
         Splits(0)._ColumnProps(73)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(74)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(75)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(76)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(77)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(78)=   "Column(11).Order=14"
         Splits(0)._ColumnProps(79)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(80)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(81)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(82)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(83)=   "Column(12)._ColStyle=131585"
         Splits(0)._ColumnProps(84)=   "Column(12).Order=15"
         Splits(0)._ColumnProps(85)=   "Column(12)._AlignLeft=0"
         Splits(0)._ColumnProps(86)=   "Column(13).Width=2805"
         Splits(0)._ColumnProps(87)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(88)=   "Column(13)._WidthInPix=2725"
         Splits(0)._ColumnProps(89)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(90)=   "Column(13)._ColStyle=131585"
         Splits(0)._ColumnProps(91)=   "Column(13).Order=16"
         Splits(0)._ColumnProps(92)=   "Column(13)._AlignLeft=0"
         Splits(0)._ColumnProps(93)=   "Column(14).Width=2725"
         Splits(0)._ColumnProps(94)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(95)=   "Column(14)._WidthInPix=2646"
         Splits(0)._ColumnProps(96)=   "Column(14)._EditAlways=0"
         Splits(0)._ColumnProps(97)=   "Column(14)._ColStyle=131585"
         Splits(0)._ColumnProps(98)=   "Column(14).Order=17"
         Splits(0)._ColumnProps(99)=   "Column(15).Width=2725"
         Splits(0)._ColumnProps(100)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(101)=   "Column(15)._WidthInPix=2646"
         Splits(0)._ColumnProps(102)=   "Column(15)._EditAlways=0"
         Splits(0)._ColumnProps(103)=   "Column(15)._ColStyle=131585"
         Splits(0)._ColumnProps(104)=   "Column(15).Order=18"
         Splits(0)._ColumnProps(105)=   "Column(15)._AlignLeft=0"
         Splits(0)._ColumnProps(106)=   "Column(16).Width=2725"
         Splits(0)._ColumnProps(107)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(108)=   "Column(16)._WidthInPix=2646"
         Splits(0)._ColumnProps(109)=   "Column(16)._EditAlways=0"
         Splits(0)._ColumnProps(110)=   "Column(16)._ColStyle=131585"
         Splits(0)._ColumnProps(111)=   "Column(16).Order=19"
         Splits(0)._ColumnProps(112)=   "Column(16)._AlignLeft=0"
         Splits(0)._ColumnProps(113)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(114)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(115)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(116)=   "Column(17)._EditAlways=0"
         Splits(0)._ColumnProps(117)=   "Column(17)._ColStyle=131585"
         Splits(0)._ColumnProps(118)=   "Column(17).Order=20"
         Splits(0)._ColumnProps(119)=   "Column(17)._AlignLeft=0"
         Splits(0)._ColumnProps(120)=   "Column(18).Width=2725"
         Splits(0)._ColumnProps(121)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(122)=   "Column(18)._WidthInPix=2646"
         Splits(0)._ColumnProps(123)=   "Column(18)._EditAlways=0"
         Splits(0)._ColumnProps(124)=   "Column(18)._ColStyle=131585"
         Splits(0)._ColumnProps(125)=   "Column(18).Order=21"
         Splits(0)._ColumnProps(126)=   "Column(18)._AlignLeft=0"
         Splits(0)._ColumnProps(127)=   "Column(19).Width=2725"
         Splits(0)._ColumnProps(128)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(129)=   "Column(19)._WidthInPix=2646"
         Splits(0)._ColumnProps(130)=   "Column(19)._EditAlways=0"
         Splits(0)._ColumnProps(131)=   "Column(19)._ColStyle=131585"
         Splits(0)._ColumnProps(132)=   "Column(19).Order=22"
         Splits(0)._ColumnProps(133)=   "Column(19)._AlignLeft=0"
         Splits(0)._ColumnProps(134)=   "Column(20).Width=2725"
         Splits(0)._ColumnProps(135)=   "Column(20).DividerColor=0"
         Splits(0)._ColumnProps(136)=   "Column(20)._WidthInPix=2646"
         Splits(0)._ColumnProps(137)=   "Column(20)._EditAlways=0"
         Splits(0)._ColumnProps(138)=   "Column(20)._ColStyle=131585"
         Splits(0)._ColumnProps(139)=   "Column(20).Order=23"
         Splits(0)._ColumnProps(140)=   "Column(20)._AlignLeft=0"
         Splits(0)._ColumnProps(141)=   "Column(21).Width=2725"
         Splits(0)._ColumnProps(142)=   "Column(21).DividerColor=0"
         Splits(0)._ColumnProps(143)=   "Column(21)._WidthInPix=2646"
         Splits(0)._ColumnProps(144)=   "Column(21)._EditAlways=0"
         Splits(0)._ColumnProps(145)=   "Column(21)._ColStyle=131585"
         Splits(0)._ColumnProps(146)=   "Column(21).Order=24"
         Splits(0)._ColumnProps(147)=   "Column(22).Width=2725"
         Splits(0)._ColumnProps(148)=   "Column(22).DividerColor=0"
         Splits(0)._ColumnProps(149)=   "Column(22)._WidthInPix=2646"
         Splits(0)._ColumnProps(150)=   "Column(22)._EditAlways=0"
         Splits(0)._ColumnProps(151)=   "Column(22)._ColStyle=131585"
         Splits(0)._ColumnProps(152)=   "Column(22).Order=25"
         Splits(0)._ColumnProps(153)=   "Column(23).Width=2725"
         Splits(0)._ColumnProps(154)=   "Column(23).DividerColor=0"
         Splits(0)._ColumnProps(155)=   "Column(23)._WidthInPix=2646"
         Splits(0)._ColumnProps(156)=   "Column(23)._EditAlways=0"
         Splits(0)._ColumnProps(157)=   "Column(23)._ColStyle=131584"
         Splits(0)._ColumnProps(158)=   "Column(23).Order=26"
         Splits(0)._ColumnProps(159)=   "Column(24).Width=2725"
         Splits(0)._ColumnProps(160)=   "Column(24).DividerColor=0"
         Splits(0)._ColumnProps(161)=   "Column(24)._WidthInPix=2646"
         Splits(0)._ColumnProps(162)=   "Column(24)._EditAlways=0"
         Splits(0)._ColumnProps(163)=   "Column(24)._ColStyle=131584"
         Splits(0)._ColumnProps(164)=   "Column(24).Order=27"
         Splits(0)._ColumnProps(165)=   "Column(25).Width=2725"
         Splits(0)._ColumnProps(166)=   "Column(25).DividerColor=0"
         Splits(0)._ColumnProps(167)=   "Column(25)._WidthInPix=2646"
         Splits(0)._ColumnProps(168)=   "Column(25)._EditAlways=0"
         Splits(0)._ColumnProps(169)=   "Column(25).AllowSizing=0"
         Splits(0)._ColumnProps(170)=   "Column(25)._ColStyle=139777"
         Splits(0)._ColumnProps(171)=   "Column(25).FetchStyle=1"
         Splits(0)._ColumnProps(172)=   "Column(25).Order=1"
         Splits(0)._ColumnProps(173)=   "Column(26).Width=2725"
         Splits(0)._ColumnProps(174)=   "Column(26).DividerColor=0"
         Splits(0)._ColumnProps(175)=   "Column(26)._WidthInPix=2646"
         Splits(0)._ColumnProps(176)=   "Column(26)._EditAlways=0"
         Splits(0)._ColumnProps(177)=   "Column(26).AllowSizing=0"
         Splits(0)._ColumnProps(178)=   "Column(26)._ColStyle=139777"
         Splits(0)._ColumnProps(179)=   "Column(26).FetchStyle=1"
         Splits(0)._ColumnProps(180)=   "Column(26).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   3
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=163,.parent=2,.namedParent=165"
         _StyleDefs(19)  =   "FilterBarStyle:id=166,.parent=1,.namedParent=168"
         _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=164,.parent=163"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=167,.parent=166"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=60,.parent=11"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=57,.parent=12"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=58,.parent=13"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=59,.parent=15"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=64,.parent=11"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=61,.parent=12"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=62,.parent=13"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=63,.parent=15"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=68,.parent=11"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=65,.parent=12"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=66,.parent=13"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=67,.parent=15"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=72,.parent=11"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=69,.parent=12"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=70,.parent=13"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=71,.parent=15"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=76,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=73,.parent=12,.alignment=2"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=74,.parent=13,.alignment=2"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=75,.parent=15"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=80,.parent=11"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=77,.parent=12"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=78,.parent=13"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=79,.parent=15"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=84,.parent=11"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=81,.parent=12"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=82,.parent=13"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=83,.parent=15"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=88,.parent=11"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=85,.parent=12"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=86,.parent=13"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=87,.parent=15"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=92,.parent=11"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=89,.parent=12"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=90,.parent=13"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=91,.parent=15"
         _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=96,.parent=11"
         _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=93,.parent=12"
         _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=94,.parent=13"
         _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=95,.parent=15"
         _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=162,.parent=11"
         _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=159,.parent=12"
         _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=160,.parent=13"
         _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=161,.parent=15"
         _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=100,.parent=11"
         _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=97,.parent=12"
         _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=98,.parent=13"
         _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=99,.parent=15"
         _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=104,.parent=11"
         _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=101,.parent=12"
         _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=102,.parent=13"
         _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=103,.parent=15"
         _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=108,.parent=11"
         _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=105,.parent=12"
         _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=106,.parent=13"
         _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=107,.parent=15"
         _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=112,.parent=11"
         _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=109,.parent=12"
         _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=110,.parent=13"
         _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=111,.parent=15"
         _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=116,.parent=11"
         _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=113,.parent=12"
         _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=114,.parent=13"
         _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=115,.parent=15"
         _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=120,.parent=11"
         _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=117,.parent=12"
         _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=118,.parent=13"
         _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=119,.parent=15"
         _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=124,.parent=11"
         _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=121,.parent=12"
         _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=122,.parent=13"
         _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=123,.parent=15"
         _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=128,.parent=11"
         _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=125,.parent=12"
         _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=126,.parent=13"
         _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=127,.parent=15"
         _StyleDefs(112) =   "Splits(0).Columns(20).Style:id=132,.parent=11"
         _StyleDefs(113) =   "Splits(0).Columns(20).HeadingStyle:id=129,.parent=12"
         _StyleDefs(114) =   "Splits(0).Columns(20).FooterStyle:id=130,.parent=13"
         _StyleDefs(115) =   "Splits(0).Columns(20).EditorStyle:id=131,.parent=15"
         _StyleDefs(116) =   "Splits(0).Columns(21).Style:id=136,.parent=11"
         _StyleDefs(117) =   "Splits(0).Columns(21).HeadingStyle:id=133,.parent=12"
         _StyleDefs(118) =   "Splits(0).Columns(21).FooterStyle:id=134,.parent=13"
         _StyleDefs(119) =   "Splits(0).Columns(21).EditorStyle:id=135,.parent=15"
         _StyleDefs(120) =   "Splits(0).Columns(22).Style:id=140,.parent=11"
         _StyleDefs(121) =   "Splits(0).Columns(22).HeadingStyle:id=137,.parent=12"
         _StyleDefs(122) =   "Splits(0).Columns(22).FooterStyle:id=138,.parent=13"
         _StyleDefs(123) =   "Splits(0).Columns(22).EditorStyle:id=139,.parent=15"
         _StyleDefs(124) =   "Splits(0).Columns(23).Style:id=144,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(125) =   "Splits(0).Columns(23).HeadingStyle:id=141,.parent=12,.alignment=2"
         _StyleDefs(126) =   "Splits(0).Columns(23).FooterStyle:id=142,.parent=13,.alignment=2"
         _StyleDefs(127) =   "Splits(0).Columns(23).EditorStyle:id=143,.parent=15"
         _StyleDefs(128) =   "Splits(0).Columns(24).Style:id=148,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(129) =   "Splits(0).Columns(24).HeadingStyle:id=145,.parent=12,.alignment=2"
         _StyleDefs(130) =   "Splits(0).Columns(24).FooterStyle:id=146,.parent=13,.alignment=2"
         _StyleDefs(131) =   "Splits(0).Columns(24).EditorStyle:id=147,.parent=15"
         _StyleDefs(132) =   "Splits(0).Columns(25).Style:id=152,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(133) =   "Splits(0).Columns(25).HeadingStyle:id=149,.parent=12,.alignment=2"
         _StyleDefs(134) =   "Splits(0).Columns(25).FooterStyle:id=150,.parent=13,.alignment=2"
         _StyleDefs(135) =   "Splits(0).Columns(25).EditorStyle:id=151,.parent=15"
         _StyleDefs(136) =   "Splits(0).Columns(26).Style:id=157,.parent=11,.alignment=2,.locked=-1"
         _StyleDefs(137) =   "Splits(0).Columns(26).HeadingStyle:id=154,.parent=12,.alignment=2"
         _StyleDefs(138) =   "Splits(0).Columns(26).FooterStyle:id=155,.parent=13,.alignment=2"
         _StyleDefs(139) =   "Splits(0).Columns(26).EditorStyle:id=156,.parent=15"
         _StyleDefs(140) =   "Named:id=29:Normal"
         _StyleDefs(141) =   ":id=29,.parent=0"
         _StyleDefs(142) =   "Named:id=30:Heading"
         _StyleDefs(143) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(144) =   ":id=30,.wraptext=-1,.bold=-1,.fontsize=825,.italic=0,.underline=0"
         _StyleDefs(145) =   ":id=30,.strikethrough=0,.charset=0"
         _StyleDefs(146) =   ":id=30,.fontname=MS Sans Serif"
         _StyleDefs(147) =   "Named:id=31:Footing"
         _StyleDefs(148) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(149) =   "Named:id=32:Selected"
         _StyleDefs(150) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(151) =   "Named:id=33:Caption"
         _StyleDefs(152) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(153) =   "Named:id=34:HighlightRow"
         _StyleDefs(154) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(155) =   "Named:id=35:EvenRow"
         _StyleDefs(156) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(157) =   "Named:id=36:OddRow"
         _StyleDefs(158) =   ":id=36,.parent=29"
         _StyleDefs(159) =   "Named:id=153:Lesson"
         _StyleDefs(160) =   ":id=153,.parent=36,.locked=-1,.fgpicPosition=6,.fgbmp=1"
         _StyleDefs(161) =   "Named:id=158:Document"
         _StyleDefs(162) =   ":id=158,.parent=29,.locked=-1,.fgpicPosition=6,.fgbmp=2"
         _StyleDefs(163) =   "Named:id=165:RecordSelector"
         _StyleDefs(164) =   ":id=165,.parent=30"
         _StyleDefs(165) =   "Named:id=168:FilterBar"
         _StyleDefs(166) =   ":id=168,.parent=29"
         _StyleDefs(167) =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAGPG/2PG/2PG/2PG/2PG/2PG"
         _StyleDefs(168) =   "bmp(1):id=1,/zl7/xgx/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2PG/2vO/2vO/2vO/2vO/2vO/2vO/0J7/xgx/2vO"
         _StyleDefs(169) =   "bmp(2):id=1,/2vO/2vO/2vO/2vO/2vO/2vO/2vO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO/3PO"
         _StyleDefs(170) =   "bmp(3):id=1,/3PO/3PO/3PO/3PO/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW/3vW"
         _StyleDefs(171) =   "bmp(4):id=1,/3vW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/0qE/4zW/4zW/4zW/4zW/4zW/4zW/4zW/4zW/5Te/5Te"
         _StyleDefs(172) =   "bmp(5):id=1,/5Te/5Te/5Te/5Te/5Te/1KE/5Te/5Te/5Te/5Te/5Te/5Te/5Te/6Xe/5ze/5ze/5ze/5ze/5ze"
         _StyleDefs(173) =   "bmp(6):id=1,/5ze/5ze/xgp/5ze/5ze/5ze/5ze/5ze/5ze/5ze/5ze/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/xgp"
         _StyleDefs(174) =   "bmp(7):id=1,/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/6Xe/63n/63n/63n/63n/63n/63n/63n/xgp/2OE/63n/63n"
         _StyleDefs(175) =   "bmp(8):id=1,/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/63n/xgp/0Ja/63n/63n/63n/63n/63n"
         _StyleDefs(176) =   "bmp(9):id=1,/63n/63n/73n/73n/73n/73n/73n/73n/73n/xgp/xgp/7Xn/73n/73n/73n/73n/73n/73n/8bv"
         _StyleDefs(177) =   "bmp(10):id=1,/8bv/8bv/8bv/8bv/8bv/8bv/xgp/xgp/5S9/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv/8bv"
         _StyleDefs(178) =   "bmp(11):id=1,/8bv/8bv/8bv/xgp/xgp/3OM/8bv/8bv/8bv/8bv/8bv/8bv/9bv/9bv/9bv/9bv/9bv/9bv/9bv"
         _StyleDefs(179) =   "bmp(12):id=1,/xgp/xgp/3uU/9bv/9bv/9bv/9bv/9bv/9bv/973/973/973/973/973/973/973/1Jj/xgp/4SU"
         _StyleDefs(180) =   "bmp(13):id=1,/973/973/973/973/973/973/+f3/+f3/+f3/+f3/+f3/+f3/+f3/4SU/xgp/+f3/+f3/+f3/+f3"
         _StyleDefs(181) =   "bmp(14):id=1,/+f3/+f3/+f3/w=="
         _StyleDefs(182) =   "bmp(0):id=2,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(183) =   "bmp(1):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(184) =   "bmp(2):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(185) =   "bmp(3):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/wAAAAAAAAAAAP8A//8A//8A//8A//8A"
         _StyleDefs(186) =   "bmp(4):id=2,//8A//8A//8A//8A//8A//8A//8A/wAAAAAA/wAAAISEhAAAAAAAAP8A//8A//8A//8A//8A//8A"
         _StyleDefs(187) =   "bmp(5):id=2,//8A//8A//8A/wAAAAAA/8bGxgAAAISEhMbGxsbGxgAAAAAAAP8A//8A//8A//8A//8A//8A/wAA"
         _StyleDefs(188) =   "bmp(6):id=2,AAAA/8bGxgAAAAAAAAAAAISEhISEhMbGxv8A//8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA"
         _StyleDefs(189) =   "bmp(7):id=2,/wAA/wAA/wAAAAAAAISEhP8A//8A//8A//8A//8A/wAAAAAA/8bGxgAAAAAA/wAA/wAA/wAA/wAA"
         _StyleDefs(190) =   "bmp(8):id=2,/wAA/wAAAAAAAP8A//8A//8A//8A/wAAAMbGxgAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A"
         _StyleDefs(191) =   "bmp(9):id=2,//8A//8A//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A"
         _StyleDefs(192) =   "bmp(10):id=2,//8A//8A/wAAAAAAAAAA/wAA/wAA/wAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(193) =   "bmp(11):id=2,//8A/wAAAAAAAAAA/wAA/wAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(194) =   "bmp(12):id=2,/wAAAAAAAP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(195) =   "bmp(13):id=2,//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A"
         _StyleDefs(196) =   "bmp(14):id=2,//8A//8A//8A/w=="
      End
   End
End
Attribute VB_Name = "frmLoggingSuite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 41
Option Explicit

#If False Then
   Dim value
   Dim ID
#End If

Public Retval As Integer
Public Proceed As Boolean
Public lSuite As String
Public Dr_Shoe_Depth As Variant

Public InitialRecID As String

'lCurrentLoggingSuite = frmLoggingSuite.rs_Logging![Suite]
'lCurrentLoggingSuiteID = frmLoggingSuite.rs_Logging![WHAuto]
'dLoggingDate = frmLoggingSuite.rs_Logging![Date]
'lSeaBedTemp = frmLoggingSuite.rs_Logging!Sea_Bed_Temp
'lLoggersDepth = frmLoggingSuite.rs_Logging!Loggers_Depth

Public lCurrentLoggingSuite As String 'Long
Public lCurrentLoggingSuiteId As String
Public dLoggingDate As Date
Public lSeaBedTemp As Double
Public lSurfaceTemp As Double
Public lLoggersDepth As Double

Dim rs_Link As ADODB.Recordset
Private DataChanged As Boolean
Private rs_Logging As ADODB.Recordset

Private bNeedRefreshAll As Boolean

'UOM conversion
Public cu As UOM
Private stbl As String
Private fld As ADODB.Field
Dim fNames() As Variant
Dim fCols() As Variant
Dim fEdit() As Variant
Dim fmt() As Variant


Private Sub refreshWellSketch()

   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetLoggingData
         
         oldMaxDepth = .MaxY
         .DetermineDepthScale
         newMaxDepth = .MaxY
         
         If Not bNeedRefreshAll And oldMaxDepth = newMaxDepth Then
            .DrawLoggingSuites .picSketch
         Else
            .DrawSketch .picSketch
         End If
         
         
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
      
   bNeedRefreshAll = False
      
End Sub

Private Function Getfld(icol As Integer) As String
  
  Dim i As Integer
   
  Getfld = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfld = fNames(i)
      Exit Function
    End If
  Next
  
   
End Function

Private Function Getfmt(icol As Integer) As String
  Dim i As Integer
   
  Getfmt = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfmt = fmt(i)
      Exit Function
    End If
  Next
  
End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long, savebm As Variant
Dim i As Integer
Dim X As Variant

    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        'Cell position is invalid, so just return null to
        'indicate failure
        GetUserData = Null
    Else
        
        On Error Resume Next
        savebm = rs_Logging.Bookmark
        On Error GoTo err_handler
         
        rs_Logging.AbsolutePosition = index
        
        Select Case Col
            Case 0: GetUserData = Format(rs_Logging!Dates, "dd-Mmm-yyyy")
            Case 1: GetUserData = rs_Logging!Suite
            Case 2: GetUserData = rs_Logging!Depth_Ref
            Case 3: GetUserData = Format(rs_Logging!Date_Start, "dd-Mmm-yyyy")
            Case 4: GetUserData = Format(rs_Logging!Date_End, "dd-Mmm-yyyy")
            Case 5
                If Not IsNull(rs_Logging!ContractorTypeLinkID) Then
                    rs_Link.Filter = "ContractorTypeLinkID= " & SqlChar(rs_Logging!ContractorTypeLinkID)
                    If rs_Link.RecordCount > 0 Then
                        GetUserData = rs_Link!ContractorID
                    Else
                        GetUserData = Null
                    End If
                Else
                    GetUserData = Null
                End If
            
            Case 6: GetUserData = rs_Logging!Engineers
            Case 7: GetUserData = rs_Logging!Witnesses
            
            
         '  UOM conversion
            Case 8 To 13, 15 To 20
              Set fld = rs_Logging.Fields(Getfld(Col))
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = Format(X, Getfmt(Col))
          
            Case 14: GetUserData = rs_Logging!Survey_Type
            Case 21: GetUserData = rs_Logging!Unit_Number
            Case 22: GetUserData = rs_Logging!Unit_Type
            Case 23: GetUserData = rs_Logging!Hole_Problems
            Case 24: GetUserData = rs_Logging!Comments
            
            Case Else
                'this should not have happened!
       End Select
        
       On Error Resume Next
       rs_Logging.Bookmark = savebm
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
   End If
   Resume exit_function
  
End Function

Private Sub SendCaptionInfo()
  Dim sCap As String
  Dim i As Integer
    
  On Error GoTo err_handler
    
  
    
' Send the current caption information to the Add/Edit screen
  With frmLoggingSuiteAE
    For i = LBound(fEdit) To UBound(fEdit)
      Set fld = rs_Logging.Fields(fNames(i))
      sCap = .Label1(fEdit(i)).Caption
      .Label1(fEdit(i)).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    Next
  
'    .sWirelineClassId = ""
'    .sWirelineSubClassId = ""
  
  End With
    
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendCaptionInfo"
  Resume Next 'exit_sub
  
End Sub

Private Sub HandleEmptyGrid()
    '
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
    
    
    On Error GoTo err_handler
    
    ' Handles the "empty grid = show add/edit form"
    '     design philosophy
    ' Force an addnew if no records present
      
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rs_Logging.RecordCount = 0) And (frmLoggingSuite.Visible) Then
        If bWriteOK And modMain.blnWriteLogging Then
        
            ' We'll prompt the user
            If (MsgBox("There is no Logging Suite. Add Logging Suite?", vbYesNo, "No Logging Suite") = vbYes) Then
                btnAddSuite.SetFocus
                SendKeys "~"
            Else
              ' Unload Me
                btnOK.SetFocus
                SendKeys "~"
            End If
        Else
            MsgBox "There are no logging suites.", vbOKOnly
            btnOK_Click
        End If
      
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
    Resume exit_sub
  
End Sub


Private Sub btnAddSuite_Click()
Dim savemaxrow As Long
Dim savemaxcol As Long
Dim iNewSequence As Long
'Dim dummy As DAO.Recordset
Dim sSql As String
Dim NewWHAuto
    
    On Error GoTo err_handler
    
   'preserve grid
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    
    Screen.MousePointer = vbHourglass
    Load frmLoggingSuiteAE
    
    frmLoggingSuiteAE.txtLoggingAE(fEdit(4)).Tag = fmt(4)   'Driller Shoe Depth
    
    frmLoggingSuiteAE.InitialiseAdd
    SendCaptionInfo
    
    'frmLoggingSuiteAE.loadComboDefault
    
    Screen.MousePointer = vbDefault
    frmLoggingSuiteAE.Show vbModal
    
    'restore grid
    MaxRow = savemaxrow
    MaxCol = savemaxcol
    
    If frmLoggingSuiteAE.Retval = ok Then
    
        'Get the new sequence number
        'The new sequence number is one larger
        'than the lowest sequence number for all
        'of the wells, not just the current one  <= !!! ????? !!!!!
        '
        'sSQL = "SELECT max(Wireline_Header_Table.Sequence) as MaxOfSequence FROM Well_Table INNER JOIN" _
        '    & " Wireline_Header_Table ON Well_Table.Sequence = " _
        '    & " Wireline_Header_Table.[Well Sequence]" _
        '    & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & "))"
        '
        'Set dummy = db.OpenRecordset(sSQL, dbOpenForwardOnly)
        'If dummy.EOF Or IsNull(dummy!MaxOfSequence) Then
        '    iNewSequence = 1
        'Else
        '    iNewSequence = dummy.Fields("MaxOfSequence").Value + 1
        'End If
        '
        'dummy.Close
        'Set dummy = Nothing
                
        'The return values have been validated, add the wellid and
        'logging sequence and update the database
          
        If rs_Logging.RecordCount > 0 Then
            rs_Logging.Sort = "Seq ASC"
            rs_Logging.MoveLast
            iNewSequence = rs_Logging!Seq + 1
            rs_Logging.Sort = "Dates, Suite ASC"
        Else
            iNewSequence = 1
        End If
        
        rs_Logging.AddNew
      

TryAgain:     ' create new primary key
        NewWHAuto = CreateGUID
        On Error Resume Next
        rs_Logging!WHAuto = NewWHAuto
        If Err.Number = -2147217887 Then
            Err.Clear
            GoTo TryAgain
        End If
      
        ReceiveLoggingSuiteInfo
      
        rs_Logging!HoleID = Current.Well.HoleID
        rs_Logging!Seq = iNewSequence
        rs_Logging.Update
        DataChanged = True
        DoBatchUpdate
        
        MaxRow = rs_Logging.RecordCount
        dbgLoggingSuite.ReBind
        If MaxRow > 0 Then
          rs_Logging.MoveLast
          dbgLoggingSuite.Bookmark = MakeBookmark(rs_Logging.AbsolutePosition)
        End If
    
        bNeedRefreshAll = True
        refreshWellSketch
      
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetLoggingData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
       
    End If
    
    Unload frmLoggingSuiteAE
    
    SetupGridRecordSet InitialRecID
    SetGridColumns
    dbgLoggingSuite.Refresh
       
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAddSuite_Click"
    Resume exit_sub
  
End Sub


Private Sub btnDeleteSuite_Click()
Dim bm_next As Variant
Dim rpos As Long
Dim bInTrans As Boolean
Dim lErr As Long
Dim sErr As String

    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgLoggingSuite.GetBookmark(0), 0)
        
    If rpos >= abs_Start Then
        If (MsgBox("Delete Logging Suite?", vbYesNo + vbQuestion, "Confirm Logging Suite Delete?") = vbYes) Then
            If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, _
                 "Confirm Delete Logging Suite?") = vbYes) Then
                
                 rs_Logging.AbsolutePosition = rpos
                 Screen.MousePointer = vbHourglass
                 ShowStatus ("Deleting Logging Suite records...")
        
                
                 RWEB_Open
                 Set rs_Logging.ActiveConnection = cnRweb
                 cnRweb.BeginTrans
                 bInTrans = True
                 
                  If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
                     NavDeleteForeignKey "Wireline_Header_Table", rs_Logging.Fields("WHAuto").value, 0, False, False
                  End If
                 
                 rs_Logging.Delete
                 
                 cnRweb.CommitTrans
                 bInTrans = False
                 
                 Set rs_Logging.ActiveConnection = Nothing
                 RWEB_Close
                 
                 DataChanged = True
                 DoBatchUpdate
                 
                 MaxRow = rs_Logging.RecordCount
                 dbgLoggingSuite.ReBind
                 Screen.MousePointer = vbDefault
                 ShowStatus ("")
                 If rs_Logging.RecordCount > 0 Then
                    If MaxRow < rpos Then
                       rs_Logging.MoveLast
                       dbgLoggingSuite.Bookmark = MakeBookmark(rs_Logging.AbsolutePosition)
                     Else
                       dbgLoggingSuite.ApproxCount = MaxRow
                     End If
                 Else
                     HandleEmptyGrid
                 End If
             
                 bNeedRefreshAll = True
                 refreshWellSketch
               
'               'Update Well Sketch
'               Screen.MousePointer = vbHourglass
'               ShowStatus ("Updating Well Sketch...")
'               If IsFormLoaded("frmWellSketch") Then
'                  With frmWellSketch
'                     .GetLoggingData
'
'                     .DetermineDepthScale
'
'                     .DrawSketch .picSketch
'                  End With
'               End If
'               Screen.MousePointer = vbDefault
'               ShowStatus ("Ready")
             
             End If
         End If
    End If

exit_sub:
    Set rs_Logging.ActiveConnection = Nothing
    RWEB_Close
    Screen.MousePointer = vbDefault
    ShowStatus ("")
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnDeleteSuite_Click"
    Resume exit_sub
  
End Sub


Private Sub btnEditSuite_Click()
Dim savemaxrow As Long
Dim savemaxcol As Integer
Dim bm As Variant
Dim rpos As Long
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgLoggingSuite.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then
        rs_Logging.AbsolutePosition = rpos
    
        'save tdbgrid
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        
        Screen.MousePointer = vbHourglass
        Load frmLoggingSuiteAE
        SendLoggingSuiteInfo  'Passes the field values for the current
                              'record to Edit form
                              
        'frmLoggingSuiteAE.loadComboDefault
        
        frmLoggingSuiteAE.InitialiseEdit
        SendCaptionInfo
        Screen.MousePointer = vbDefault
        frmLoggingSuiteAE.Show vbModal
        
        
        
        'restore tdbgrid
        MaxRow = savemaxrow
        MaxCol = savemaxcol
      
        If frmLoggingSuiteAE.Retval = ok Then
            ' The return values have been validated, update the database
            ' rs_Logging.Edit
            ReceiveLoggingSuiteInfo
            If DataChanged Then
              rs_Logging.Update
              DoBatchUpdate
              bm = rs_Logging.Bookmark
              dbgLoggingSuite.ReBind
              'rs_Logging.Bookmark = rs_Logging.LastModified
              rs_Logging.Bookmark = bm
              dbgLoggingSuite.Bookmark = MakeBookmark(rs_Logging.AbsolutePosition)
            
              bNeedRefreshAll = False
              refreshWellSketch
            
'            'Update Well Sketch
'            Screen.MousePointer = vbHourglass
'            ShowStatus ("Updating Well Sketch...")
'            If IsFormLoaded("frmWellSketch") Then
'               With frmWellSketch
'                  .GetLoggingData
'
'                  .DetermineDepthScale
'
'                  .DrawSketch .picSketch
'               End With
'            End If
'            Screen.MousePointer = vbDefault
'            ShowStatus ("Ready")

            End If
        End If
      
        Unload frmLoggingSuiteAE
      
      
       SetupGridRecordSet InitialRecID
       SetGridColumns
       dbgLoggingSuite.Refresh
        
    End If

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnEditSuite_Click"
    Resume exit_sub
  
End Sub


Private Sub btnLoggingRuns_Click()
Dim savemaxrow As Long, savemaxcol As Integer
Dim bm As Variant
    
    On Error GoTo err_handler

    Screen.MousePointer = vbHourglass
    
    If DataChanged Then
        bm = rs_Logging.Bookmark
        DoBatchUpdate
        rs_Logging.Bookmark = bm
    End If
    
    If CheckMudData() Then
        If Not rs_Logging.EOF Then lSuite = rs_Logging![WHAuto]
        ShowStatus ("Loading Wireline Logging runs form...")
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        Load frmLoggingRuns
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        frmLoggingRuns.Show vbModal
        MaxRow = savemaxrow
        MaxCol = savemaxcol
        ShowStatus ("")
        Screen.MousePointer = vbDefault
    Else
        MsgBox "No Mud Data entered for this Run. Enter mud data first.", vbOKOnly + vbInformation, "Error"
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        Exit Sub
    End If

  
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnLoggingRuns_Click"
    Resume exit_sub
    
End Sub


Private Sub btnMuddata_Click()
Dim savemaxrow As Long, savemaxcol As Integer

    On Error GoTo err_handler

    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Logging Mud Data form...")
    savemaxrow = MaxRow
    savemaxcol = MaxCol
    If Not rs_Logging.RecordCount = 0 Then
        lSuite = rs_Logging!WHAuto
        Dr_Shoe_Depth = rs_Logging!Drillers_Shoe_Depth
        If DataChanged Then DoBatchUpdate
    End If
    Load frmWLMudHeader
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmWLMudHeader.Show vbModal
    MaxRow = savemaxrow
    MaxCol = savemaxcol
    ShowStatus ("")

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnMuddata_Click"
    Resume exit_sub
    
End Sub


Private Sub btnOK_Click()
   
    DoBatchUpdate
    
    Unload Me
   
End Sub


Private Sub DoBatchUpdate()

    On Error GoTo err_handler
  
    If DataChanged Then
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating database...")
      RWEB_Open
      Set rs_Logging.ActiveConnection = cnRweb
      rs_Logging.UpdateBatch
      Set rs_Logging.ActiveConnection = Nothing
      RWEB_Close
      ShowStatus ("")
      Screen.MousePointer = vbDefault
      DataChanged = False
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
    Resume exit_sub
    
End Sub


Private Sub btnPreview_Click()
Dim i As Integer
     
   'Define the currently selected logging suite.
    If Not rs_Logging.EOF And Not rs_Logging.BOF Then
        If DataChanged Then DoBatchUpdate
            
        lSuite = rs_Logging![WHAuto]
        Dr_Shoe_Depth = rs_Logging!Drillers_Shoe_Depth
    Else
        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Logging select form...")
    Load frmLQCSelect
    'frmLQCSelect.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmLQCSelect.Show vbModal
    'Unload frmLQCSelect
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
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
'   frm.LinkModule = Logging
   Discussions Logging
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
    Dim rpos As Long
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents...")

    Set frm = New frmDocLinks

    rpos = IndexFromBookmark(dbgLoggingSuite.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Logging.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_Logging.Fields("WHAuto").value
        frm.SourceTableName = "Wireline_Header_Table"

        frm.SourceTitle = "Logging Suite"
        frm.SourceItem = rs_Logging.Fields("Dates").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Logging.Fields("WHAuto").value
    
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdDocs_Click"
    Resume exit_sub


End Sub


Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Logging_Suite_Summary"
   Call ConvertGridToExcel(Me, dbgLoggingSuite, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdHornerPlot_Click()
Dim savemaxrow As Long
Dim savemaxcol As Integer
  
    On Error GoTo err_handler

    If DataChanged Then DoBatchUpdate
  
    If CheckMudData() Then
        savemaxrow = MaxRow
        savemaxcol = MaxCol
        Screen.MousePointer = vbHourglass
        ShowStatus ("Loading Wireline Horner Plot Chart...")
        
        SetHornerLocalVariables
        Load frmHornerPlot
        
        ShowStatus ("")
        Screen.MousePointer = vbDefault
        If Retval = ok Then
          frmHornerPlot.Show vbModal
        Else
          Unload frmHornerPlot
        End If
        MaxCol = savemaxcol
        MaxRow = savemaxrow
        ShowStatus ("")
    Else
        MsgBox "No Valid Data to Plot", vbOKOnly + vbInformation, "No Data"
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdHornerPlot_Click"
    Resume exit_sub
End Sub
Private Sub SetHornerLocalVariables()
        lCurrentLoggingSuite = rs_Logging.Fields("Suite").value
        lCurrentLoggingSuiteId = rs_Logging.Fields("WHAuto").value
        dLoggingDate = rs_Logging.Fields("Dates").value
        
        lSeaBedTemp = IIf(IsNull(rs_Logging.Fields("Sea_Bed_Temp").value), Empty, _
          cu.getX(stbl, "Sea_Bed_Temp", rs_Logging.Fields("Sea_Bed_Temp").value))
          
        lSurfaceTemp = IIf(IsNull(rs_Logging.Fields("Surface_Temp").value), Empty, _
          cu.getX(stbl, "Sea_Bed_Temp", rs_Logging.Fields("Surface_Temp").value))
          
        'lLoggersDepth = IIf(IsNull(rs_Logging.Fields("Loggers_Depth").Value), Empty, _
          cu.getX(stbl, "Loggers_Depth", rs_Logging.Fields("Loggers_Depth").Value))
          
        lLoggersDepth = IIf(IsNull(rs_Logging.Fields("Loggers_DepthTVD").value), Empty, cu.getX(stbl, "Loggers_DepthTVD", rs_Logging.Fields("Loggers_DepthTVD").value))
End Sub
Private Sub IterateHornerCharts()
    Dim lctr As Integer
    lctr = 0
    If rs_Logging.RecordCount > 0 Then
        rs_Logging.MoveFirst
    While Not rs_Logging.EOF
        If CheckMudData() Then
        lctr = lctr + 1
            SetHornerLocalVariables
            Load frmHornerPlot
            If Retval = ok Then
                frmHornerPlot.graHorner.Refresh
                frmHornerPlot.ResizeForm
                Clipboard.Clear
                Clipboard.SetData frmHornerPlot.graHorner.GraphPicture
                objBag.WriteProperty "HornerSuite" & rs_Logging.Fields("WHAuto").value, Clipboard.GetData
            End If
            Unload frmHornerPlot
        End If
        rs_Logging.MoveNext
    Wend
    objBag.WriteProperty "HornerCount", lctr, 0
    End If
End Sub

Public Sub AddHornerChartsToPropertyBag()
    IterateHornerCharts
End Sub


Private Sub cmdLessons_Click()
    'Lessons Learnt Code
    Dim rpos As Long
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned

    rpos = IndexFromBookmark(dbgLoggingSuite.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Logging.AbsolutePosition = rpos
        
        frm.Well = Current.Well.ID
        frm.Hole = Current.Well.HoleID
        
        frm.SourceKeyId = rs_Logging.Fields("WHAuto").value
        frm.SourceTableName = "Wireline_Header_Table"

        frm.SourceTitle = "Logging Suite"
        frm.SourceItem = rs_Logging.Fields("Dates").value

        frm.Show vbModal, Me
        
    Screen.MousePointer = vbHourglass
    DoEvents
        
        SetupGridRecordSet rs_Logging.Fields("WHAuto").value
    
    End If
  

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
    Resume exit_sub


End Sub

Private Sub dbgLoggingSuite_DblClick()
    If dbgLoggingSuite.Bookmark = 0 Then Exit Sub
    Select Case dbgLoggingSuite.Col
        Case 25
            cmdLessons_Click
        Case 26
            cmdDocs_Click
        Case Else
            Exit Sub
    End Select
End Sub
Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    On Error GoTo err_handler
    
  sSql = "SELECT WHAuto, HoleID, [Dates], Seq, Suite, Depth_Ref, Date_Start, " _
      & "     Date_End, ContractorTypeLinkID, Engineers, Witnesses, Bit_Size, " _
      & "     Drillers_Depth, Loggers_Depth, Drillers_Shoe_Depth, Loggers_Shoe_Depth, " _
      & "     Survey_Type, Surface_Temp, Sea_Bed_Temp, Max_BHT_Temp, Max_BHT_depth, " _
      & "     ExBHT , ExBHTMethod, GeoGradient, Max_Deviation, Deviation_Depth, " _
      & "     Unit_Number, Unit_Type, Hole_Problems, Comments, L.LLSourceId, D.SourceId, Loggers_DepthTVD  " _
      & " FROM ( Wireline_Header_Table " _
      & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId) " _
      & " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId " _
      & " Left Join LU_WirelineClass X on Wireline_Header_Table.WirelineClassId = X.WirelineClassId " _
      & " Left Join LU_WirelineSubClass Y on Wireline_Header_Table.WirelineSubClassId = Y.WirelineSubClassId and Wireline_Header_Table.WirelineClassId = Y.WirelineClassId " _
      & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) _
      & " ORDER BY Dates, Suite"

    Set rs_Logging = Nothing
    Set rs_Logging = New ADODB.Recordset
    rs_Logging.CursorLocation = adUseClient
    RWEB_Open
    rs_Logging.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Logging.Properties.Item("Unique Table") = "Wireline_Header_Table"
    rs_Logging.Properties.Item("Update Criteria") = adCriteriaKey
    Set rs_Logging.ActiveConnection = Nothing
    rs_Logging("Seq").Properties("Optimize") = True
    
     'setup recordset to link contractors and service types
    Set rs_Link = New ADODB.Recordset
    rs_Link.CursorLocation = adUseClient
    sSql = "SELECT ContractorTypeLinkID, ContractorTypeID, ContractorID FROM LU_ContractorTypeLink "
    rs_Link.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_Link.ActiveConnection = Nothing
    RWEB_Close
    rs_Link.Properties("Update Criteria") = adCriteriaKey

    
    
    MaxRow = rs_Logging.RecordCount
    MaxCol = 26
    dbgLoggingSuite.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rs_Logging.MoveFirst
            rs_Logging.Find "WHAuto = " & SqlChar(RecordId)
            If rs_Logging.EOF Then rs_Logging.MoveLast
        Else
            rs_Logging.MoveLast
        End If
        dbgLoggingSuite.Bookmark = MakeBookmark(rs_Logging.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
    Resume exit_sub
      
End Sub

Private Sub dbgLoggingSuite_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    Dim rpos As Long
    Dim tmpstyle As TrueDBGrid80.StyleDisp
    rpos = IndexFromBookmark(Bookmark, 0)
    If rpos >= abs_Start Then
        rs_Logging.AbsolutePosition = rpos
        
        If Col = 25 Then
            If Not IsNull(rs_Logging.Fields("LLSourceID").value) Then
                CellStyle.ForegroundPicture = dbgLoggingSuite.Styles("Lesson").ForegroundPicture
                CellStyle.ForegroundPicturePosition = dbgLoggingSuite.Styles("Lesson").ForegroundPicturePosition
                CellStyle.TransparentForegroundPicture = True
            End If
        End If

        If Col = 26 Then
            If Not IsNull(rs_Logging.Fields("SourceID").value) Then
                 CellStyle.ForegroundPicture = dbgLoggingSuite.Styles("Document").ForegroundPicture
                 CellStyle.ForegroundPicturePosition = dbgLoggingSuite.Styles("Document").ForegroundPicturePosition
                 CellStyle.TransparentForegroundPicture = True
             End If
        End If
    End If
        
    Set tmpstyle = Nothing
End Sub

Private Sub dbgLoggingSuite_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
  
    On Error GoTo err_handler
    rpos = IndexFromBookmark(dbgLoggingSuite.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Logging.AbsolutePosition = rpos
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuite_RowColChange"
    Resume exit_sub
  
End Sub


Private Sub dbgLoggingSuite_SelChange(Cancel As Integer)
Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgLoggingSuite.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_Logging.AbsolutePosition = rpos
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuite_SelChange"
    Resume exit_sub
    
End Sub


Private Sub dbgLoggingSuite_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        'Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        'If the next row is BOF or EOF, then stop fetching
        'and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        'Place the record data into the row buffer

        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
        Next j
    
        'Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        'Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
    'Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    'Set the approximate scroll bar position. Only
    'nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then
        ApproximatePosition = NewPosition
    End If
    
    dbgLoggingSuite.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuite_UnboundReadDataEx"
    Resume exit_sub
  
End Sub


Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub Form_Load()
Dim sSql As String
Dim i As Integer
Dim sCap As String

    On Error GoTo err_handler

   FontFormControls Me
   
    ' UOM Conversion arrays:-
    fNames = Array("Bit_Size", "Drillers_Depth", "Loggers_Depth", "Loggers_DepthTVD", "Drillers_Shoe_Depth", _
    "Loggers_Shoe_Depth", "Surface_Temp", "Sea_Bed_Temp", "Max_BHT_Temp", "Max_BHT_depth", _
    "Max_Deviation", "Deviation_Depth")

  
    fCols = Array(8, 9, 10, 11, 12, 13, 15, 16, 17, 18, 19, 20)  '..grid column fields
    fEdit = Array(8, 9, 10, 22, 18, 19, 20, 12, 13, 21, 14, 15)  '..edit form fields
                                                            
    'fCols = Array(10, 11, 12, 13, 14, 15, 17, 18, 19, 20, 21, 22)  '..grid column fields
    'fEdit = Array(10, 11, 12, 24, 20, 21, 22, 14, 15, 23, 16, 17)  '..edit form fields
                                                            
                                                            
    fmt = Array("0", "0.0", "0.0", "0.0", "0.0", "0.0", _
        "0.0", "0.0", "0.0", "0.0", "0.00", "0.00")                     '..format decimals
  
    ' set units conversion object
    Set cu = New UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    stbl = "Wireline_Header_Table"

    lSuite = ""     '0  'initialise current logging suite
    DataChanged = False

    SetupGridRecordSet InitialRecID
    
    'setup translation column for service company in grid
    SetGridColumns
  
'
' set units labels on grid-column headings
'
Dim sCapTxt As String

  If Cur_DisplayUnit <> "MetricUnits_Id" Then fmt(0) = "0.000"
  For i = LBound(fCols) To UBound(fCols)
    Set fld = rs_Logging.Fields(fNames(i))
    sCap = dbgLoggingSuite.Columns(fCols(i)).Caption
    
    sCapTxt = Mid(sCap, 1, InStr(sCap, "(x") - 1)
    If Asc(Right$(sCapTxt, 1)) = 32 Then
      sCapTxt = Mid$(sCapTxt, 1, (Len(sCapTxt) - 1)) & vbCr & "("
    End If
    'dbgLoggingSuite.Columns(fCols(i)).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    dbgLoggingSuite.Columns(fCols(i)).Caption = sCapTxt & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
     
'  dbgLoggingSuite.Columns(2).Alignment = dbgLeft
'  dbgLoggingSuite.Columns(3).Alignment = dbgLeft
    
  btnAddSuite.Enabled = bWriteOK And modMain.blnWriteLogging
  btnDeleteSuite.Enabled = bWriteOK And modMain.blnWriteLogging
  
  If (Not bWriteOK) Or (Not modMain.blnWriteLogging) Then
      btnEditSuite.Caption = "&View..."
  End If
  btnEditSuite.Enabled = True 'bWriteOK      'Allow for View access
  
  
  
  'xCentre Me
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub

Private Sub ReceiveLoggingSuiteInfo()
Dim X As Variant
Dim i As Long

 'Receive the current contractor information from the Add/Edit screen
  On Error GoTo err_handler
  
  DataChanged = False
  
  If frmLoggingSuiteAE.txtService.DataChanged Then
    If Not (frmLoggingSuiteAE.sServiceCompany = "") Then
      rs_Link.Filter = "[ContractorTypeLinkID]=" & SqlChar(frmLoggingSuiteAE.sServiceCompany)
      If rs_Link.RecordCount > 0 Then
        rs_Logging.Fields("ContractorTypeLinkId").value = rs_Link![ContractorTypeLinkID]
      Else
        rs_Logging.Fields("ContractorTypeLinkId").value = Null
      End If
    Else
      rs_Logging.Fields("ContractorTypeLinkId").value = Null
    End If
    DataChanged = True
  End If
  
' Receive the current casing information from the Add/Edit screen
  If frmLoggingSuiteAE.dtpLoggingAE(0).DataChanged Then
    rs_Logging![Dates] = frmLoggingSuiteAE.dDate
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(4).DataChanged Then
    rs_Logging![Suite] = frmLoggingSuiteAE.sSuite
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(1).DataChanged Then
    rs_Logging!Depth_Ref = IIf(Len(frmLoggingSuiteAE.sDepthRef) = 0, Null, frmLoggingSuiteAE.sDepthRef)
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.dtpLoggingAE(1).DataChanged Then
    rs_Logging!Date_Start = frmLoggingSuiteAE.dDateStart
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.dtpLoggingAE(2).DataChanged Then
    rs_Logging!Date_End = frmLoggingSuiteAE.dDateEnd
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(3).DataChanged Then
    rs_Logging![Engineers] = frmLoggingSuiteAE.sEngineers
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(7).DataChanged Then
    rs_Logging![Witnesses] = frmLoggingSuiteAE.sWitnesses
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(11).DataChanged Then
    rs_Logging!Survey_Type = frmLoggingSuiteAE.sSurveyType
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(16).DataChanged Then
    rs_Logging!Unit_Number = frmLoggingSuiteAE.sUnitNumber
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtLoggingAE(17).DataChanged Then
    rs_Logging!Unit_Type = frmLoggingSuiteAE.sUnitType
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtHoleProblems.DataChanged Then
    rs_Logging!Hole_Problems = frmLoggingSuiteAE.txtHoleProblems.Text
    DataChanged = True
  End If
  
  If frmLoggingSuiteAE.txtComments.DataChanged Then
    rs_Logging![Comments] = frmLoggingSuiteAE.txtComments.Text
    DataChanged = True
  End If
  
'  If frmLoggingSuiteAE.dbWirelineClass.Columns(0).DataChanged Then
'    rs_Logging!WirelineClassId = frmLoggingSuiteAE.dbWirelineClass.Columns(0).value
'    DataChanged = True
'  End If
'
'  If frmLoggingSuiteAE.dbWirelineSubClass.Columns(0).DataChanged Then
'    rs_Logging!WirelineSubClassId = frmLoggingSuiteAE.dbWirelineSubClass.Columns(0).value
'    DataChanged = True
'  End If

  With frmLoggingSuiteAE
    For i = LBound(fEdit) To UBound(fEdit)
      Set fld = rs_Logging.Fields(fNames(i))
      If .txtLoggingAE(fEdit(i)).DataChanged Then
        X = .txtLoggingAE(fEdit(i))
        rs_Logging.Fields(fNames(i)).value = cu.storeY(stbl, fld.Name, X)
        DataChanged = True
      End If
    Next
  End With
  
  'SetupGridRecordSet InitialRecID
  'SetGridColumns
  dbgLoggingSuite.Refresh

' rs_Logging!Bit_Size = IIf(Len(frmLoggingSuiteAE.fBitsize) = 0, Null, frmLoggingSuiteAE.fBitsize)
' rs_Logging!Drillers_Depth = IIf(Len(frmLoggingSuiteAE.fDrillersDepth) = 0, Null, frmLoggingSuiteAE.fDrillersDepth)
' rs_Logging!Loggers_Depth = IIf(Len(frmLoggingSuiteAE.fLoggersDepth) = 0, Null, frmLoggingSuiteAE.fLoggersDepth)
' rs_Logging!Drillers_Shoe_Depth = IIf(Len(frmLoggingSuiteAE.fDrillersShoeDepth) = 0, Null, frmLoggingSuiteAE.fDrillersShoeDepth)
' rs_Logging!Loggers_Shoe_Depth = IIf(Len(frmLoggingSuiteAE.fLoggersShoeDepth) = 0, Null, frmLoggingSuiteAE.fLoggersShoeDepth)
' rs_Logging!Sea_Bed_Temp = IIf(Len(frmLoggingSuiteAE.fSeaBedTemp) = 0, Null, frmLoggingSuiteAE.fSeaBedTemp)
' rs_Logging!Surface_Temp = IIf(Len(frmLoggingSuiteAE.fSurfaceTemp) = 0, Null, frmLoggingSuiteAE.fSurfaceTemp)
' rs_Logging!Max_BHT_Temp = IIf(Len(frmLoggingSuiteAE.fMaxBHTTemp) = 0, Null, frmLoggingSuiteAE.fMaxBHTTemp)
' rs_Logging!Max_BHT_depth = IIf(Len(frmLoggingSuiteAE.fMaxBHTDepth) = 0, Null, frmLoggingSuiteAE.fMaxBHTDepth)
' rs_Logging!Max_Deviation = IIf(Len(frmLoggingSuiteAE.fMaxDeviation) = 0, Null, frmLoggingSuiteAE.fMaxDeviation)
' rs_Logging!Deviation_Depth = IIf(Len(frmLoggingSuiteAE.fDeviationDepth) = 0, Null, frmLoggingSuiteAE.fDeviationDepth)
  
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ReceiveLoggingSuiteInfo"
  Resume exit_sub
            
End Sub


Private Sub SetGridColumns()
Dim rs As ADODB.Recordset
Dim rsClass As ADODB.Recordset
Dim rsSubClass As ADODB.Recordset
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem


  
  On Error GoTo err_handler
    
    'Lessons Learnt Code
    dbgLoggingSuite.Columns(25).Width = 21 * Screen.TwipsPerPixelX
    dbgLoggingSuite.Columns(25).HeadingStyle.ForegroundPicture = dbgLoggingSuite.Styles("Lesson").ForegroundPicture
    dbgLoggingSuite.Columns(25).HeadingStyle.ForegroundPicturePosition = dbgLoggingSuite.Styles("Lesson").ForegroundPicturePosition
    dbgLoggingSuite.Columns(25).HeadingStyle.TransparentForegroundPicture = True

    dbgLoggingSuite.Columns(26).Width = 21 * Screen.TwipsPerPixelX
    dbgLoggingSuite.Columns(26).HeadingStyle.ForegroundPicture = dbgLoggingSuite.Styles("Document").ForegroundPicture
    dbgLoggingSuite.Columns(26).HeadingStyle.ForegroundPicturePosition = dbgLoggingSuite.Styles("Document").ForegroundPicturePosition
    dbgLoggingSuite.Columns(26).HeadingStyle.TransparentForegroundPicture = True
 
   
'   'Lessons Learnt Code
'    dbgLoggingSuite.Columns(27).Width = 21 * Screen.TwipsPerPixelX
'    dbgLoggingSuite.Columns(27).HeadingStyle.ForegroundPicture = dbgLoggingSuite.Styles("Lesson").ForegroundPicture
'    dbgLoggingSuite.Columns(27).HeadingStyle.ForegroundPicturePosition = dbgLoggingSuite.Styles("Lesson").ForegroundPicturePosition
'    dbgLoggingSuite.Columns(27).HeadingStyle.TransparentForegroundPicture = True
'
'    dbgLoggingSuite.Columns(28).Width = 21 * Screen.TwipsPerPixelX
'    dbgLoggingSuite.Columns(28).HeadingStyle.ForegroundPicture = dbgLoggingSuite.Styles("Document").ForegroundPicture
'    dbgLoggingSuite.Columns(28).HeadingStyle.ForegroundPicturePosition = dbgLoggingSuite.Styles("Document").ForegroundPicturePosition
'    dbgLoggingSuite.Columns(28).HeadingStyle.TransparentForegroundPicture = True
 
 
'   sSql = "SELECT WirelineClassId, WirelineClassDescription " _
'      & " FROM LU_WirelineClass ORDER BY WirelineClassDescription "
'
'  Set rsClass = New ADODB.Recordset
'  rsClass.CursorLocation = adUseClient
'  RWEB_Open
'  rsClass.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'  Set rsClass.ActiveConnection = Nothing
'  RWEB_Close
'
'  dbgLoggingSuite.Columns(2).ValueItems.Clear
'  dbgLoggingSuite.Columns(2).ValueItems.Translate = True
'
'  Set cItem = New TrueDBGrid80.ValueItem
'
'  Do While Not rs.EOF
'    cItem.DisplayValue = rsClass!WirelineClassDescription
'    cItem.value = rsClass!WirelineClassId
'    dbgLoggingSuite.Columns(2).ValueItems.Add cItem
'    rsClass.MoveNext
'  Loop
'
'  rsClass.Close
'  Set rsClass = Nothing
  
  
   
' set contractors name and address columns
  sSql = "SELECT ContractorID, ContractorName " _
      & " FROM LU_MasterContractors ORDER BY ContractorName "
  
  
  
  
  Set rs = New ADODB.Recordset
  rs.CursorLocation = adUseClient
  RWEB_Open
  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  RWEB_Close
  
  dbgLoggingSuite.Columns(5).ValueItems.Clear
  dbgLoggingSuite.Columns(5).ValueItems.Translate = True
  
  Set cItem = New TrueDBGrid80.ValueItem
  
  Do While Not rs.EOF
    cItem.DisplayValue = rs!contractorName
    cItem.value = rs!ContractorID
    dbgLoggingSuite.Columns(5).ValueItems.Add cItem
    rs.MoveNext
  Loop

  rs.Close
  Set rs = Nothing
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".setgridcolumns"
  Resume Next 'exit_sub
            
End Sub


Private Sub SendLoggingSuiteInfo()
Dim X As Variant
Dim i As Integer

  
    On Error GoTo err_handler
  
    'Send the current casing information to the Add/Edit screen
  
    With frmLoggingSuiteAE
'        .rsWirelineLogging = New ADODB.Recordset
'        .rsWirelineLogging = rs_Logging

'        .sWirelineClassId = ""
'        .sWirelineSubClassId = ""
'
'        If Not IsNull(rs_Logging!WirelineClassId) Then
'            .sWirelineClassId = rs_Logging!WirelineClassId
'        End If
'
'        If Not IsNull(rs_Logging!WirelineSubClassId) Then
'            .sWirelineSubClassId = rs_Logging!WirelineSubClassId
'        End If
        
        .dDate = rs_Logging![Dates]
        .sSuiteID = rs_Logging.Fields("WHAuto").value
        .sSuite = IIf(IsNull(rs_Logging![Suite]), "", rs_Logging![Suite])
        .sDepthRef = IIf(IsNull(rs_Logging!Depth_Ref), "", rs_Logging!Depth_Ref)
        .dDateStart = rs_Logging!Date_Start
        .dDateEnd = rs_Logging!Date_End
        .sUnitNumber = IIf(IsNull(rs_Logging!Unit_Number), "", rs_Logging!Unit_Number)
        .sUnitType = IIf(IsNull(rs_Logging!Unit_Type), "", rs_Logging!Unit_Type)
        .txtHoleProblems.Text = IIf(IsNull(rs_Logging!Hole_Problems), "", rs_Logging!Hole_Problems)
        .txtComments.Text = IIf(IsNull(rs_Logging![Comments]), "", rs_Logging![Comments])
        .sEngineers = IIf(IsNull(rs_Logging![Engineers]), "", rs_Logging![Engineers])
        .sWitnesses = IIf(IsNull(rs_Logging![Witnesses]), "", rs_Logging![Witnesses])
        .sSurveyType = IIf(IsNull(rs_Logging!Survey_Type), "", rs_Logging!Survey_Type)
        
        If Not IsNull(rs_Logging!ContractorTypeLinkID) Then
            .sServiceCompany = rs_Logging!ContractorTypeLinkID
        Else
            .sServiceCompany = Null
        End If
        
       
      ' convert depths into output display units
        For i = LBound(fEdit) To UBound(fEdit)
          Set fld = rs_Logging.Fields(fNames(i))
          X = cu.getX(stbl, fld.Name, fld.value)
          .txtLoggingAE(fEdit(i)) = Format(X, fmt(i))
        Next
        
       '.fBitsize = IIf(IsNull(rs_Logging!Bit_Size), "", rs_Logging!Bit_Size)
       '.fDrillersDepth = IIf(IsNull(rs_Logging!Drillers_Depth), "", rs_Logging!Drillers_Depth)
       '.fLoggersDepth = IIf(IsNull(rs_Logging!Loggers_Depth), "", rs_Logging!Loggers_Depth)
       '.fDrillersShoeDepth = IIf(IsNull(rs_Logging!Drillers_Shoe_Depth), "", rs_Logging!Drillers_Shoe_Depth)
       '.fLoggersShoeDepth = IIf(IsNull(rs_Logging!Loggers_Shoe_Depth), "", rs_Logging!Loggers_Shoe_Depth)
       '.fSeaBedTemp = IIf(IsNull(rs_Logging!Sea_Bed_Temp), "", rs_Logging!Sea_Bed_Temp)
       '.fSurfaceTemp = IIf(IsNull(rs_Logging!Surface_Temp), "", rs_Logging!Surface_Temp)
       '.fMaxBHTTemp = IIf(IsNull(rs_Logging!Max_BHT_Temp), "", rs_Logging!Max_BHT_Temp)
       '.fMaxBHTDepth = IIf(IsNull(rs_Logging!Max_BHT_depth), "", rs_Logging!Max_BHT_depth)
       '.fMaxDeviation = IIf(IsNull(rs_Logging!Max_Deviation), "", rs_Logging!Max_Deviation)
       '.fDeviationDepth = IIf(IsNull(rs_Logging!Deviation_Depth), "", rs_Logging!Deviation_Depth)
        
    End With
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SendLoggingSuiteInfo"
    Resume exit_sub
      
End Sub


Private Function CheckData() As Boolean

'On Error GoTo err_handler

'Dim dbTemp As DAO.Database
'Dim rsTempData As DAO.Recordset
'Dim lCurrentLoggingSuiteId As String
'Dim sSQL As String

'lCurrentLoggingSuiteId = rs_Logging![WHAuto]
'Set dbTemp = Workspaces(0).OpenDatabase(sdbpathname)
'sSQL = "SELECT Wireline_Mud_Table.WHAuto, Wireline_Mud_Table.[WMAuto]" _
'        & " From Wireline_Mud_Table" _
'        & " WHERE (((Wireline_Mud_Table.WHAuto)= " & lCurrentLoggingSuiteId & "))"
'Set rsTempData = dbTemp.OpenRecordset(sSQL, dbOpenForwardOnly)
'If rsTempData.EOF Then
'    CheckData = False
'Else
'    CheckData = True
'End If

'rsTempData.Close
'Set rsTempData = Nothing
'dbTemp.Close
'Set dbTemp = Nothing
'
'exit_function:
'    Exit Function
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".CheckData"
'  Resume exit_function
'
End Function


Private Function CheckMudData() As Boolean
Dim rs As ADODB.Recordset
'Dim db   As DAO.Database
Dim lCurrentLoggingSuiteId As String
Dim sSql As String

    On Error GoTo err_handler
    
    lCurrentLoggingSuiteId = rs_Logging![WHAuto]
    
    'Set db = Workspaces(0).OpenDatabase(sdbpathname)
    sSql = "SELECT WHAuto " _
        & " FROM Wireline_Mud_Table" _
        & " WHERE WHAuto= " & SqlChar(lCurrentLoggingSuiteId)
    
    'Set rs = db.OpenRecordset(sSQL, dbOpenForwardOnly)
    
    Set rs = New ADODB.Recordset
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    'If rs.EOF Then
    '    CheckMudData = False
    'Else
    '    CheckMudData = True
    'End If
    
    CheckMudData = rs.RecordCount > 0
    
    rs.Close
    Set rs = Nothing
    
    'db.Close
    'Set db = Nothing
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".CheckMudData"
    Resume exit_function

End Function


Private Sub Form_Resize()
   Frame2.Left = Me.ScaleWidth - Frame2.Width - (Screen.TwipsPerPixelX * 6)
   Frame3.Left = Frame2.Left
   Frame1.Width = Frame2.Left - Frame1.Left - (Screen.TwipsPerPixelX * 8)
   dbgLoggingSuite.Width = Frame1.Width - dbgLoggingSuite.Left - (Screen.TwipsPerPixelX * 8)
   
   btnAddSuite.Left = Frame1.Left
   btnEditSuite.Left = btnAddSuite.Left + btnAddSuite.Width + (Screen.TwipsPerPixelX * 8)
   btnDeleteSuite.Left = btnEditSuite.Left + btnEditSuite.Width + (Screen.TwipsPerPixelX * 8)
   
   btnOK.Left = Frame2.Left + btnMuddata.Left
   
   cmdDiscuss.Left = Frame1.Left + Frame1.Width - cmdDiscuss.Width
   cmdDocs.Left = cmdDiscuss.Left - cmdDocs.Width - (Screen.TwipsPerPixelX * 8)
   cmdLessons.Left = cmdDocs.Left - cmdLessons.Width - (Screen.TwipsPerPixelX * 8)
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - (Screen.TwipsPerPixelX * 8)
   
End Sub


Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    
    If Not (rs_Logging Is Nothing) Then
        If rs_Logging.State <> adStateClosed Then
            rs_Logging.Close
        End If
        Set rs_Logging = Nothing
    End If

'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetLoggingData
'
'         .DetermineDepthScale
'
'         .DrawSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

End Sub


