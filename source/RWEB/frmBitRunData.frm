VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmBitRunData 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Bit Run Data"
   ClientHeight    =   4815
   ClientLeft      =   1215
   ClientTop       =   1185
   ClientWidth     =   11295
   HelpContextID   =   5
   Icon            =   "frmBitRunData.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4815
   ScaleWidth      =   11295
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   5010
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmBitRunData.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4320
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   4560
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmBitRunData.frx":02C1
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4320
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnImport 
      Caption         =   "&Import"
      Height          =   375
      Left            =   3480
      TabIndex        =   5
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10200
      TabIndex        =   7
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2400
      TabIndex        =   4
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit"
      Height          =   375
      Left            =   1320
      TabIndex        =   3
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   4320
      Width           =   1095
   End
   Begin VB.Frame fraBitData 
      Caption         =   "Bit Run Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11055
      Begin TrueDBGrid80.TDBGrid tdbgBitData 
         Height          =   3615
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   6376
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Bit Run #"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Bit Manufacturer"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Bit Type"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Bit Size (x)"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Bit Name"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "IADC Bit Code"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Depth In (x)"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Depth Out (x)"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Date In"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Date Out"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "No Jets"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Min ROP (x)"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Max ROP (x)"
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Avg ROP (x)"
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Min WOB (x)"
         Columns(14).DataField=   ""
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Max WOB (x)"
         Columns(15).DataField=   ""
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Avg WOB (x)"
         Columns(16).DataField=   ""
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "Min Torq (x)"
         Columns(17).DataField=   ""
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Max Torq (x)"
         Columns(18).DataField=   ""
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "Avg Torq (x)"
         Columns(19).DataField=   ""
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(20)._VlistStyle=   0
         Columns(20)._MaxComboItems=   5
         Columns(20).Caption=   "Min Flow Rate (x)"
         Columns(20).DataField=   ""
         Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(21)._VlistStyle=   0
         Columns(21)._MaxComboItems=   5
         Columns(21).Caption=   "Max Flow Rate (x)"
         Columns(21).DataField=   ""
         Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(22)._VlistStyle=   0
         Columns(22)._MaxComboItems=   5
         Columns(22).Caption=   "Avg Flow Rate (x)"
         Columns(22).DataField=   ""
         Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(23)._VlistStyle=   0
         Columns(23)._MaxComboItems=   5
         Columns(23).Caption=   "Min SPP (x)"
         Columns(23).DataField=   ""
         Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(24)._VlistStyle=   0
         Columns(24)._MaxComboItems=   5
         Columns(24).Caption=   "Max SPP (x)"
         Columns(24).DataField=   ""
         Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(25)._VlistStyle=   0
         Columns(25)._MaxComboItems=   5
         Columns(25).Caption=   "Avg SPP (x)"
         Columns(25).DataField=   ""
         Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(26)._VlistStyle=   0
         Columns(26)._MaxComboItems=   5
         Columns(26).Caption=   "Bit Grading IADC"
         Columns(26).DataField=   ""
         Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(27)._VlistStyle=   0
         Columns(27)._MaxComboItems=   5
         Columns(27).Caption=   "Comments"
         Columns(27).DataField=   ""
         Columns(27)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   28
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=28"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=516"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=516"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=516"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=516"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=516"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=516"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=516"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=516"
         Splits(0)._ColumnProps(48)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(49)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(50)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(52)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(8)._ColStyle=516"
         Splits(0)._ColumnProps(54)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(55)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(56)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(58)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(9)._ColStyle=516"
         Splits(0)._ColumnProps(60)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(61)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(62)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(64)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(65)=   "Column(10)._ColStyle=516"
         Splits(0)._ColumnProps(66)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(67)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(68)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(69)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(70)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(71)=   "Column(11)._ColStyle=516"
         Splits(0)._ColumnProps(72)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(73)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(74)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(75)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(76)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(77)=   "Column(12)._ColStyle=516"
         Splits(0)._ColumnProps(78)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(79)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(80)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(81)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(82)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(83)=   "Column(13)._ColStyle=516"
         Splits(0)._ColumnProps(84)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(85)=   "Column(14).Width=2725"
         Splits(0)._ColumnProps(86)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(87)=   "Column(14)._WidthInPix=2646"
         Splits(0)._ColumnProps(88)=   "Column(14)._EditAlways=0"
         Splits(0)._ColumnProps(89)=   "Column(14)._ColStyle=516"
         Splits(0)._ColumnProps(90)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(91)=   "Column(15).Width=2725"
         Splits(0)._ColumnProps(92)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(93)=   "Column(15)._WidthInPix=2646"
         Splits(0)._ColumnProps(94)=   "Column(15)._EditAlways=0"
         Splits(0)._ColumnProps(95)=   "Column(15)._ColStyle=516"
         Splits(0)._ColumnProps(96)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(97)=   "Column(16).Width=2725"
         Splits(0)._ColumnProps(98)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(99)=   "Column(16)._WidthInPix=2646"
         Splits(0)._ColumnProps(100)=   "Column(16)._EditAlways=0"
         Splits(0)._ColumnProps(101)=   "Column(16)._ColStyle=516"
         Splits(0)._ColumnProps(102)=   "Column(16).Order=17"
         Splits(0)._ColumnProps(103)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(104)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(105)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(106)=   "Column(17)._EditAlways=0"
         Splits(0)._ColumnProps(107)=   "Column(17)._ColStyle=516"
         Splits(0)._ColumnProps(108)=   "Column(17).Order=18"
         Splits(0)._ColumnProps(109)=   "Column(18).Width=2725"
         Splits(0)._ColumnProps(110)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(111)=   "Column(18)._WidthInPix=2646"
         Splits(0)._ColumnProps(112)=   "Column(18)._EditAlways=0"
         Splits(0)._ColumnProps(113)=   "Column(18)._ColStyle=516"
         Splits(0)._ColumnProps(114)=   "Column(18).Order=19"
         Splits(0)._ColumnProps(115)=   "Column(19).Width=2725"
         Splits(0)._ColumnProps(116)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(117)=   "Column(19)._WidthInPix=2646"
         Splits(0)._ColumnProps(118)=   "Column(19)._EditAlways=0"
         Splits(0)._ColumnProps(119)=   "Column(19)._ColStyle=516"
         Splits(0)._ColumnProps(120)=   "Column(19).Order=20"
         Splits(0)._ColumnProps(121)=   "Column(20).Width=2725"
         Splits(0)._ColumnProps(122)=   "Column(20).DividerColor=0"
         Splits(0)._ColumnProps(123)=   "Column(20)._WidthInPix=2646"
         Splits(0)._ColumnProps(124)=   "Column(20)._EditAlways=0"
         Splits(0)._ColumnProps(125)=   "Column(20)._ColStyle=516"
         Splits(0)._ColumnProps(126)=   "Column(20).Order=21"
         Splits(0)._ColumnProps(127)=   "Column(21).Width=2725"
         Splits(0)._ColumnProps(128)=   "Column(21).DividerColor=0"
         Splits(0)._ColumnProps(129)=   "Column(21)._WidthInPix=2646"
         Splits(0)._ColumnProps(130)=   "Column(21)._EditAlways=0"
         Splits(0)._ColumnProps(131)=   "Column(21)._ColStyle=516"
         Splits(0)._ColumnProps(132)=   "Column(21).Order=22"
         Splits(0)._ColumnProps(133)=   "Column(22).Width=2725"
         Splits(0)._ColumnProps(134)=   "Column(22).DividerColor=0"
         Splits(0)._ColumnProps(135)=   "Column(22)._WidthInPix=2646"
         Splits(0)._ColumnProps(136)=   "Column(22)._EditAlways=0"
         Splits(0)._ColumnProps(137)=   "Column(22)._ColStyle=516"
         Splits(0)._ColumnProps(138)=   "Column(22).Order=23"
         Splits(0)._ColumnProps(139)=   "Column(23).Width=2725"
         Splits(0)._ColumnProps(140)=   "Column(23).DividerColor=0"
         Splits(0)._ColumnProps(141)=   "Column(23)._WidthInPix=2646"
         Splits(0)._ColumnProps(142)=   "Column(23)._EditAlways=0"
         Splits(0)._ColumnProps(143)=   "Column(23)._ColStyle=516"
         Splits(0)._ColumnProps(144)=   "Column(23).Order=24"
         Splits(0)._ColumnProps(145)=   "Column(24).Width=2725"
         Splits(0)._ColumnProps(146)=   "Column(24).DividerColor=0"
         Splits(0)._ColumnProps(147)=   "Column(24)._WidthInPix=2646"
         Splits(0)._ColumnProps(148)=   "Column(24)._EditAlways=0"
         Splits(0)._ColumnProps(149)=   "Column(24)._ColStyle=516"
         Splits(0)._ColumnProps(150)=   "Column(24).Order=25"
         Splits(0)._ColumnProps(151)=   "Column(25).Width=2725"
         Splits(0)._ColumnProps(152)=   "Column(25).DividerColor=0"
         Splits(0)._ColumnProps(153)=   "Column(25)._WidthInPix=2646"
         Splits(0)._ColumnProps(154)=   "Column(25)._EditAlways=0"
         Splits(0)._ColumnProps(155)=   "Column(25)._ColStyle=516"
         Splits(0)._ColumnProps(156)=   "Column(25).Order=26"
         Splits(0)._ColumnProps(157)=   "Column(26).Width=2725"
         Splits(0)._ColumnProps(158)=   "Column(26).DividerColor=0"
         Splits(0)._ColumnProps(159)=   "Column(26)._WidthInPix=2646"
         Splits(0)._ColumnProps(160)=   "Column(26)._EditAlways=0"
         Splits(0)._ColumnProps(161)=   "Column(26)._ColStyle=516"
         Splits(0)._ColumnProps(162)=   "Column(26).Order=27"
         Splits(0)._ColumnProps(163)=   "Column(27).Width=2725"
         Splits(0)._ColumnProps(164)=   "Column(27).DividerColor=0"
         Splits(0)._ColumnProps(165)=   "Column(27)._WidthInPix=2646"
         Splits(0)._ColumnProps(166)=   "Column(27)._EditAlways=0"
         Splits(0)._ColumnProps(167)=   "Column(27)._ColStyle=516"
         Splits(0)._ColumnProps(168)=   "Column(27).Order=28"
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
         HeadLines       =   2
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.alignment=2,.bold=-1,.fontsize=825"
         _StyleDefs(9)   =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=141,.parent=2,.namedParent=143"
         _StyleDefs(19)  =   "FilterBarStyle:id=144,.parent=1,.namedParent=146"
         _StyleDefs(20)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7,.locked=-1"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=142,.parent=141"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=145,.parent=144"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=44,.parent=11"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=41,.parent=12"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=42,.parent=13"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=43,.parent=15"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=28,.parent=11"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=12"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=13"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=15"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=140,.parent=11"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=137,.parent=12"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=138,.parent=13"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=139,.parent=15"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=40,.parent=11"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=37,.parent=12"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=38,.parent=13"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=39,.parent=15"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=48,.parent=11"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=45,.parent=12"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=46,.parent=13"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=47,.parent=15"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=52,.parent=11"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=49,.parent=12"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=50,.parent=13"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=51,.parent=15"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=56,.parent=11"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=53,.parent=12"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=54,.parent=13"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=55,.parent=15"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=60,.parent=11"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=57,.parent=12"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=58,.parent=13"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=59,.parent=15"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=64,.parent=11"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=61,.parent=12"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=62,.parent=13"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=63,.parent=15"
         _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=68,.parent=11"
         _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=65,.parent=12"
         _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=66,.parent=13"
         _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=67,.parent=15"
         _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=72,.parent=11"
         _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=69,.parent=12"
         _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=70,.parent=13"
         _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=71,.parent=15"
         _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=76,.parent=11"
         _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=73,.parent=12"
         _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=74,.parent=13"
         _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=75,.parent=15"
         _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=80,.parent=11"
         _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=77,.parent=12"
         _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=78,.parent=13"
         _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=79,.parent=15"
         _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=84,.parent=11"
         _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=81,.parent=12"
         _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=82,.parent=13"
         _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=83,.parent=15"
         _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=88,.parent=11"
         _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=85,.parent=12"
         _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=86,.parent=13"
         _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=87,.parent=15"
         _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=92,.parent=11"
         _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=89,.parent=12"
         _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=90,.parent=13"
         _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=91,.parent=15"
         _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=96,.parent=11"
         _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=93,.parent=12"
         _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=94,.parent=13"
         _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=95,.parent=15"
         _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=100,.parent=11"
         _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=97,.parent=12"
         _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=98,.parent=13"
         _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=99,.parent=15"
         _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=104,.parent=11"
         _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=101,.parent=12"
         _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=102,.parent=13"
         _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=103,.parent=15"
         _StyleDefs(112) =   "Splits(0).Columns(20).Style:id=108,.parent=11"
         _StyleDefs(113) =   "Splits(0).Columns(20).HeadingStyle:id=105,.parent=12"
         _StyleDefs(114) =   "Splits(0).Columns(20).FooterStyle:id=106,.parent=13"
         _StyleDefs(115) =   "Splits(0).Columns(20).EditorStyle:id=107,.parent=15"
         _StyleDefs(116) =   "Splits(0).Columns(21).Style:id=112,.parent=11"
         _StyleDefs(117) =   "Splits(0).Columns(21).HeadingStyle:id=109,.parent=12"
         _StyleDefs(118) =   "Splits(0).Columns(21).FooterStyle:id=110,.parent=13"
         _StyleDefs(119) =   "Splits(0).Columns(21).EditorStyle:id=111,.parent=15"
         _StyleDefs(120) =   "Splits(0).Columns(22).Style:id=116,.parent=11"
         _StyleDefs(121) =   "Splits(0).Columns(22).HeadingStyle:id=113,.parent=12"
         _StyleDefs(122) =   "Splits(0).Columns(22).FooterStyle:id=114,.parent=13"
         _StyleDefs(123) =   "Splits(0).Columns(22).EditorStyle:id=115,.parent=15"
         _StyleDefs(124) =   "Splits(0).Columns(23).Style:id=120,.parent=11"
         _StyleDefs(125) =   "Splits(0).Columns(23).HeadingStyle:id=117,.parent=12"
         _StyleDefs(126) =   "Splits(0).Columns(23).FooterStyle:id=118,.parent=13"
         _StyleDefs(127) =   "Splits(0).Columns(23).EditorStyle:id=119,.parent=15"
         _StyleDefs(128) =   "Splits(0).Columns(24).Style:id=124,.parent=11"
         _StyleDefs(129) =   "Splits(0).Columns(24).HeadingStyle:id=121,.parent=12"
         _StyleDefs(130) =   "Splits(0).Columns(24).FooterStyle:id=122,.parent=13"
         _StyleDefs(131) =   "Splits(0).Columns(24).EditorStyle:id=123,.parent=15"
         _StyleDefs(132) =   "Splits(0).Columns(25).Style:id=128,.parent=11"
         _StyleDefs(133) =   "Splits(0).Columns(25).HeadingStyle:id=125,.parent=12"
         _StyleDefs(134) =   "Splits(0).Columns(25).FooterStyle:id=126,.parent=13"
         _StyleDefs(135) =   "Splits(0).Columns(25).EditorStyle:id=127,.parent=15"
         _StyleDefs(136) =   "Splits(0).Columns(26).Style:id=132,.parent=11"
         _StyleDefs(137) =   "Splits(0).Columns(26).HeadingStyle:id=129,.parent=12"
         _StyleDefs(138) =   "Splits(0).Columns(26).FooterStyle:id=130,.parent=13"
         _StyleDefs(139) =   "Splits(0).Columns(26).EditorStyle:id=131,.parent=15"
         _StyleDefs(140) =   "Splits(0).Columns(27).Style:id=136,.parent=11"
         _StyleDefs(141) =   "Splits(0).Columns(27).HeadingStyle:id=133,.parent=12"
         _StyleDefs(142) =   "Splits(0).Columns(27).FooterStyle:id=134,.parent=13"
         _StyleDefs(143) =   "Splits(0).Columns(27).EditorStyle:id=135,.parent=15"
         _StyleDefs(144) =   "Named:id=29:Normal"
         _StyleDefs(145) =   ":id=29,.parent=0"
         _StyleDefs(146) =   "Named:id=30:Heading"
         _StyleDefs(147) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(148) =   ":id=30,.wraptext=-1"
         _StyleDefs(149) =   "Named:id=31:Footing"
         _StyleDefs(150) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(151) =   "Named:id=32:Selected"
         _StyleDefs(152) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(153) =   "Named:id=33:Caption"
         _StyleDefs(154) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(155) =   "Named:id=34:HighlightRow"
         _StyleDefs(156) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(157) =   "Named:id=35:EvenRow"
         _StyleDefs(158) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(159) =   "Named:id=36:OddRow"
         _StyleDefs(160) =   ":id=36,.parent=29"
         _StyleDefs(161) =   "Named:id=143:RecordSelector"
         _StyleDefs(162) =   ":id=143,.parent=30"
         _StyleDefs(163) =   "Named:id=146:FilterBar"
         _StyleDefs(164) =   ":id=146,.parent=29"
      End
   End
End
Attribute VB_Name = "frmBitRunData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 5
Option Explicit

Private rsData As ADODB.Recordset
Private DataChanged As Boolean
Private mvarHoleID As String
Private mvarWellID As String
Private cu As PDSIUOM.UOM
Private mvarMode As Integer
Private aFieldDataNames() As Variant
Private aFieldTextNames() As Variant

Public InitialRecID As String

Dim oldBitColumnCount As Integer

'20151008 Erwin
'Add by Erwin, 8 Oktober 2015, show BitSize in fraction

Private Sub refreshWellSketch()
   Dim newBitColumnCount As Integer
   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
   newBitColumnCount = getBitColumnCount()
   
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         
         .GetBitRunData
         
         oldMaxDepth = .MaxY
         .DetermineDepthScale
         newMaxDepth = .MaxY
         
         If newBitColumnCount = oldBitColumnCount And oldMaxDepth = newMaxDepth Then
            .DrawBitRuns .picSketch
         Else
            .DrawSketch .picSketch
         End If
         
         oldBitColumnCount = newBitColumnCount
         
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Function getBitColumnCount() As Integer
Dim iRow As Integer
Dim sDepthOut As Double
Dim nColumn As Integer
Dim rsClone As ADODB.Recordset

   nColumn = 1
   sDepthOut = 0
   
   If rsData.RecordCount > 0 Then
      Set rsClone = rsData.Clone
      
      rsClone.MoveFirst
      Do While Not rsClone.EOF
         If rsClone.AbsolutePosition > 1 Then
            If rsClone("DepthIn") < sDepthOut Then
               nColumn = nColumn + 1
            End If
         End If
         If Not IsNull(rsClone("DepthOut")) Then
            sDepthOut = rsClone("DepthOut")
         End If
         rsClone.MoveNext
      Loop
   End If
   getBitColumnCount = nColumn
   
End Function

Private Sub btnAdd_Click()
On Error GoTo err_handler

    Dim frm As frmBitRunDataAE
    Dim CurBitId As String
    
    Set frm = New frmBitRunDataAE
    frm.mvarBitID = ""
'    frm.Hole = mvarHoleID
'    frm.SourceKeyId = IIf(mvarSourceKeyId = "", mvarWellID, mvarSourceKeyId)
'    frm.SourceTableName = IIf(mvarSourceTableName = "", "Well_Table", mvarSourceTableName)
    'Default mode for form is Edit so don't need to set mode
    frm.Show vbModal, Me
    Screen.MousePointer = vbHourglass
    SetupGridRecordSet CurBitId
    Screen.MousePointer = vbDefault

    refreshWellSketch
    
''   'Update Well Sketch
''   Screen.MousePointer = vbHourglass
''   ShowStatus ("Updating Well Sketch...")
''   If IsFormLoaded("frmWellSketch") Then
''      With frmWellSketch
''
''         .GetBitRunData
''
''         .DetermineDepthScale
''
''         If newBitColumnCount = oldBitColumnCount Then
''            .DrawBitRuns .picSketch
''         Else
''            .DrawSketch .picSketch
''         End If
''
''      End With
''   End If
''   Screen.MousePointer = vbDefault
''   ShowStatus ("Ready")
    
    btnEdit.Enabled = (bWriteOK And modMain.blnWriteBitData) And (rsData.RecordCount > 0)
    btnDelete.Enabled = (bWriteOK And modMain.blnWriteBitData) And (rsData.RecordCount > 0)

exit_sub:
    'Set frm = Nothing
    ReleaseObject frm
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
    Resume exit_sub
End Sub

Private Sub btnClose_Click()
    On Error GoTo err_handler
'    doBatchUpdate
    Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
  Resume exit_sub

    
End Sub

Private Sub btnDelete_Click()
    Dim bm_next As Variant
    Dim rpos As Long
    Dim nextpos As Long
    Dim sSql As String
    Dim CurBitId As String
    Dim NextBitId As String
    
    
    On Error GoTo err_handler
    
    
    rpos = IndexFromBookmark(tdbgBitData.GetBookmark(0), 0)
    nextpos = IndexFromBookmark(tdbgBitData.GetBookmark(-1), 0)
    If nextpos < abs_Start Then nextpos = abs_Start
    If rpos >= abs_Start Then
        If (MsgBox("Delete Bit Run?", vbYesNo + vbExclamation, "Delete Bit Run") = vbYes) Then
            If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, "Delete Bit Run") = vbYes) Then
                
                Screen.MousePointer = vbHourglass
                ShowStatus ("Deleting Bit Run record...")
                
                rsData.AbsolutePosition = rpos
                CurBitId = rsData.Fields("BitRun_ID").value
                
                If nextpos > abs_Start Then
                    rsData.AbsolutePosition = nextpos
                    NextBitId = rsData.Fields("BitRun_ID").value
                End If
                sSql = "DELETE FROM BitRunData WHERE BitRun_ID = " & SqlChar(CurBitId)
                
                RWEB_Open
                cnRweb.Execute sSql

                If nextpos <= abs_Start Then
                    SetupGridRecordSet
                Else
                    SetupGridRecordSet NextBitId
                End If
            
                Screen.MousePointer = vbDefault
                ShowStatus ("Ready")
            
                
                refreshWellSketch
            
'               'Update Well Sketch
'               Screen.MousePointer = vbHourglass
'               ShowStatus ("Updating Well Sketch...")
'               If IsFormLoaded("frmWellSketch") Then
'                  With frmWellSketch
'
'                     .GetBitRunData
'
'                     .DetermineDepthScale
'
'                     If newBitColumnCount = oldBitColumnCount Then
'                        .DrawBitRuns .picSketch
'                     Else
'                        .DrawSketch .picSketch
'                     End If
'
'                  End With
'               End If
'               Screen.MousePointer = vbDefault
'               ShowStatus ("Ready")
            
            End If
        End If
    End If
    btnEdit.Enabled = (bWriteOK And modMain.blnWriteBitData) And (rsData.RecordCount > 0)
    btnDelete.Enabled = (bWriteOK And modMain.blnWriteBitData) And (rsData.RecordCount > 0)
    HandleEmptyGrid

exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub

End Sub

Private Sub btnEdit_Click()
    Dim rpos As Long
    Dim CurBitId As String
    Dim frm As frmBitRunDataAE
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(tdbgBitData.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rsData.AbsolutePosition = rpos
        CurBitId = rsData.Fields("BitRun_ID").value
        
        Set frm = New frmBitRunDataAE
        frm.mvarBitID = CurBitId
        frm.Show vbModal, Me
        
'        If frm.Lesson <> "" Then
'            Screen.MousePointer = vbHourglass
            SetupGridRecordSet CurBitId
'            Screen.MousePointer = vbDefault
'        End If
    
    
      refreshWellSketch
      
'      'Update Well Sketch
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'
'            .GetBitRunData
'
'            .DetermineDepthScale
'
'            If newBitColumnCount = oldBitColumnCount Then
'               .DrawBitRuns .picSketch
'            Else
'               .DrawSketch .picSketch
'            End If
'
'         End With
'      End If
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
    
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
  Resume exit_sub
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
'   frm.LinkModule = BitRunData
   Discussions BitRunData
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

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Bit_Data"
   Call ConvertGridToExcel(Me, tdbgBitData, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub Form_Activate()
   HandleEmptyGrid
End Sub


Private Sub Form_Load()
Dim sSql As String
Dim sCap As String
Dim rs As ADODB.Recordset
Dim i As Integer
       
   On Error GoTo err_handler
        
   FontFormControls Me
        
    DataChanged = False
    Screen.MousePointer = vbHourglass
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    'Setup array of field names for the numerica data types
    aFieldDataNames = Array("BitSize", "DepthIn", "DepthOut", "No_Jets", "Min_ROP", "Max_ROP", "Max_ROP", _
                            "Avg_ROP", "Min_WOB", "Max_WOB", "Avg_WOB", "Min_Torq", "Max_Torq", "Avg_Torq", _
                            "Min_FlowRate", "Max_FlowRate", "Avg_FlowRate", "Min_SPP", "Max_SPP", "Avg_SPP")
    
    'Setup array of field names for the string data types
    aFieldTextNames = Array("BitRunNo", "BitMaker", "BitType", "BitName", "BitCode", "IADC_BitGrade", "Comments")
    'Conversion of Grid Depth to user units
    sCap = tdbgBitData.Columns(3).Caption
    tdbgBitData.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("BitRunData", "BitSize") & Mid(sCap, InStr(sCap, "(x") + 2)
    For i = 6 To 7
        sCap = tdbgBitData.Columns(i).Caption
        tdbgBitData.Columns(i).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("BitRunData", CStr(aFieldDataNames(i - 5))) & Mid(sCap, InStr(sCap, "(x") + 2)
    Next i
    For i = 11 To 25
        sCap = tdbgBitData.Columns(i).Caption
        tdbgBitData.Columns(i).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("BitRunData", CStr(aFieldDataNames(i - 7))) & Mid(sCap, InStr(sCap, "(x") + 2)
    Next i
    
    SetupGridRecordSet InitialRecID
    
    oldBitColumnCount = getBitColumnCount()
    
    'setup read-write options
    btnAdd.Enabled = bWriteOK And modMain.blnWriteBitData
    btnDelete.Enabled = (bWriteOK And modMain.blnWriteBitData) And (rsData.RecordCount > 0)
    If (Not bWriteOK) Or (Not modMain.blnWriteBitData) Then
      btnEdit.Caption = "&View"
    End If
    'btnEdit.Enabled = bWriteOK And rsData.RecordCount > 0
    btnEdit.Enabled = rsData.RecordCount > 0
    
    btnImport.Visible = False
    btnImport.Enabled = False
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    ' ## Check module security
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next 'exit_sub
End Sub


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    Dim strBitSize As String
    Dim dblBitSize As Double
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
    
    sSql = "SELECT BitRun_ID, BitRunNo, CAST(BitSize as char(15)) as BitSize, " & _
            "DateIn, DateOut, BitName, BitMaker, " & _
            "BitCode, BitType, DepthIn, DepthOut, " & _
            "No_Jets, Min_ROP, Max_ROP, Avg_ROP, " & _
            "Min_WOB, Max_WOB, Avg_WOB, Min_Torq, " & _
            "Max_Torq, Avg_Torq,  Min_FlowRate, Max_FlowRate, " & _
            "Avg_FlowRate, Min_SPP, Max_SPP , Avg_SPP, " & _
            "IADC_BitGrade, Comments " & _
            "FROM (BitRunData INNER JOIN tblSideTrack ON BitRunData.Hole_ID = tblSideTrack.HoleID) " & _
            "WHERE (BitRunData.Hole_ID = " & SqlChar(Current.Well.HoleID) & ") " & _
            "ORDER BY BitRunData.DateIn,BitRunData.BitRunNo"
    
    
    tdbgBitData.HoldFields
    'tdbgBitData.ClearFields
    
    Set rsData = New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    'rsData.open sSql, cnRweb, adOpenKeyset, adLockBatchOptimistic, adCmdTable
    
    Set rsData.ActiveConnection = Nothing
    RWEB_Close

    MaxRow = rsData.RecordCount
    MaxCol = 28
    tdbgBitData.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rsData.MoveFirst
            rsData.Find "BitRun_ID = " & SqlChar(RecordId)
            If rsData.EOF Then rsData.MoveLast

        Else
            rsData.MoveLast
        End If
        tdbgBitData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If
End Sub


Private Sub Form_Terminate()
    Set cu = Nothing
End Sub


Private Sub Form_Unload(Cancel As Integer)
'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'
'         .GetBitRunData
'
'         .DetermineDepthScale
'
'         .DrawSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

End Sub

Private Sub tdbgBitData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(tdbgBitData.GetBookmark(0), 0)
    
'    If rpos >= abs_Start Then
'        rsData.AbsolutePosition = rpos
'
'        If mvarSourceKeyId <> "" Then
'            If rsData.Fields("LLSourceID") <> mvarSourceKeyId Then
'                SetupButtons C_MODE_VIEW
'            Else
'                SetupButtons C_MODE_EDIT
'            End If
'        Else
'            If rsData.Fields("LLHoleID") <> mvarHoleID Then
'                SetupButtons C_MODE_VIEW
'            Else
'                SetupButtons C_MODE_EDIT
'            End If
'        End If
'    End If
    
exit_sub:
      Exit Sub
      
err_handler:
      LogError Err.Number, Err.Description, Me.Name & ".tdbgBitData_RowColChange"
      Resume exit_sub

End Sub

Private Sub tdbgBitData_SelChange(Cancel As Integer)
      Dim rpos As Long
    
      On Error GoTo err_handler
      
      rpos = IndexFromBookmark(tdbgBitData.GetBookmark(0), 0)
      
      If rpos >= abs_Start Then rsData.AbsolutePosition = rpos
        
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgBitData_SelChange"
    Resume exit_sub
End Sub

Private Sub tdbgBitData_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer
    Dim j As Integer
    Dim RowsFetched As Integer
    Dim i As Long
    Dim NewPosition As Long
    Dim Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer

        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, _
                                 ColIndex)
            '20151008 Erwin
            'Add by Erwin, 8 Oktober 2015, show BitSize in fraction
            If (j = 3) Then
               RowBuf.value(i, j) = DoubleToFraction(RowBuf.value(i, j))
            End If
        Next j
    
        ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
' Set the approximate scroll bar position. Only
' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
      tdbgBitData.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".tdbgBitData_UnboundReadDataEx"
  Resume exit_sub
End Sub
Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    
    Dim index As Long
    Dim savebm As Variant
    Dim X As Variant
    Dim fld As ADODB.Field
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        
        On Error Resume Next
        savebm = rsData.Bookmark
        On Error GoTo err_handler
        
        rsData.AbsolutePosition = index
        
        Select Case Col
        
            Case 0: GetUserData = rsData.Fields("BitRunNo").value
            Case 1: GetUserData = rsData.Fields("BitMaker").value
            Case 2: GetUserData = rsData.Fields("BitType").value
            Case 3:
                    Set fld = rsData.Fields("BitSize")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0.00"))
            Case 4: GetUserData = rsData.Fields("BitName").value
            Case 5: GetUserData = rsData.Fields("BitCode").value
            Case 6:
                    Set fld = rsData.Fields("DepthIn")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0.0"))
            Case 7:
                    Set fld = rsData.Fields("DepthOut")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0.0"))
            Case 8: GetUserData = FormatEx(rsData.Fields("DateIn").value, "dd-mmm-yyyy HH:mm")
            Case 9: GetUserData = FormatEx(rsData.Fields("DateOut").value, "dd-mmm-yyyy HH:mm")
            Case 10: GetUserData = rsData.Fields("No_Jets").value
            Case 11:
                    Set fld = rsData.Fields("Min_ROP")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0.0"))
            Case 12:
                    Set fld = rsData.Fields("Max_ROP")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0.0"))
            Case 13:
                    Set fld = rsData.Fields("Avg_ROP")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0.0"))
            Case 14:
                    Set fld = rsData.Fields("Min_WOB")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 15:
                    Set fld = rsData.Fields("Max_WOB")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 16:
                    Set fld = rsData.Fields("Avg_WOB")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 17:
                    Set fld = rsData.Fields("Min_Torq")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 18:
                    Set fld = rsData.Fields("Max_Torq")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 19:
                    Set fld = rsData.Fields("Avg_Torq")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 20:
                    Set fld = rsData.Fields("Min_FlowRate")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 21:
                    Set fld = rsData.Fields("Max_FlowRate")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 22:
                    Set fld = rsData.Fields("Avg_FlowRate")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 23:
                    Set fld = rsData.Fields("Min_SPP")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 24:
                    Set fld = rsData.Fields("Max_SPP")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 25:
                    Set fld = rsData.Fields("Avg_SPP")
                    X = cu.getX("BitRunData", fld.Name, fld.value)
                    GetUserData = IIf(IsNull(X), Null, FormatEx(X, "0"))
            Case 26: GetUserData = rsData.Fields("IADC_BitGrade").value
            Case 27: GetUserData = rsData.Fields("Comments").value
            Case Else
                'This should not happen!
                Debug.Assert True
        End Select

        On Error Resume Next
        rsData.Bookmark = savebm
        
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



Private Sub HandleEmptyGrid()
On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
    ' Force an addnew if no records present
     
    Dim i As Integer
    
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rsData.RecordCount = 0) Then
        If bWriteOK And modMain.blnWriteBitData Then
            If (MsgBox("There are no Bit Runs. Add one?", vbYesNo, "No Bit Runs") = vbYes) Then
                btnAdd.SetFocus
                SendKeys "~"
            Else
                'Unload Me
                btnClose.SetFocus
                SendKeys "~"
            End If
        Else
            MsgBox "There are no Bit Runs.", vbOKOnly
            btnClose.SetFocus
            SendKeys "~"
        End If
    End If
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub

End Sub
