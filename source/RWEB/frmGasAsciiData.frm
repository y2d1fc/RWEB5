VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmGasAsciiData 
   Caption         =   "Gas Data"
   ClientHeight    =   6570
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11400
   HelpContextID   =   15
   Icon            =   "frmGasAsciiData.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6570
   ScaleWidth      =   11400
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDeleteAll 
      Caption         =   "Delete All Data"
      Height          =   405
      Left            =   90
      TabIndex        =   2
      Top             =   5970
      Width           =   1365
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export to Excel"
      Enabled         =   0   'False
      Height          =   405
      Left            =   5460
      TabIndex        =   3
      Top             =   5970
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   405
      Left            =   7770
      TabIndex        =   4
      Top             =   5970
      Width           =   1365
   End
   Begin VB.Frame Frame1 
      Caption         =   "Gas Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5715
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   14145
      Begin TrueDBGrid80.TDBGrid tdbgGasAsciiData 
         Height          =   5265
         Left            =   150
         TabIndex        =   1
         Top             =   270
         Width           =   13875
         _ExtentX        =   24474
         _ExtentY        =   9287
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Lag Depth (x MDRT)"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Total Gas In (x)"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "C1 In (x)"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "C2 In (x)"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "C3 In (x)"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "iC4 In (x)"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "nC4 In (x)"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "iC5 In (x)"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "nC5 In (x)"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "C1 Out (x)"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "C2 Out (x)"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "C3 Out (x)"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "iC4 Out (x)"
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "nC4 Out (x)"
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "iC5 Out (x)"
         Columns(14).DataField=   ""
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "nC5 Out (x)"
         Columns(15).DataField=   ""
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Total Gas Out (x)"
         Columns(16).DataField=   ""
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "C1 Net (x)"
         Columns(17).DataField=   ""
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "C2 Net (x)"
         Columns(18).DataField=   ""
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "C3 Net (x)"
         Columns(19).DataField=   ""
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(20)._VlistStyle=   0
         Columns(20)._MaxComboItems=   5
         Columns(20).Caption=   "iC4 Net (x)"
         Columns(20).DataField=   ""
         Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(21)._VlistStyle=   0
         Columns(21)._MaxComboItems=   5
         Columns(21).Caption=   "nC4 Net (x)"
         Columns(21).DataField=   ""
         Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(22)._VlistStyle=   0
         Columns(22)._MaxComboItems=   5
         Columns(22).Caption=   "iC5 Net (x)"
         Columns(22).DataField=   ""
         Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(23)._VlistStyle=   0
         Columns(23)._MaxComboItems=   5
         Columns(23).Caption=   "iC5 Net (x)"
         Columns(23).DataField=   ""
         Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(24)._VlistStyle=   0
         Columns(24)._MaxComboItems=   5
         Columns(24).Caption=   "Total Gas Net (x)"
         Columns(24).DataField=   ""
         Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(25)._VlistStyle=   0
         Columns(25)._MaxComboItems=   5
         Columns(25).Caption=   "C1/Ctot (%)"
         Columns(25).DataField=   ""
         Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(26)._VlistStyle=   0
         Columns(26)._MaxComboItems=   5
         Columns(26).Caption=   "C2/Ctot (%)"
         Columns(26).DataField=   ""
         Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(27)._VlistStyle=   0
         Columns(27)._MaxComboItems=   5
         Columns(27).Caption=   "C3/Ctot (%)"
         Columns(27).DataField=   ""
         Columns(27)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(28)._VlistStyle=   0
         Columns(28)._MaxComboItems=   5
         Columns(28).Caption=   "(iC4+nC4)/Ctot (%)"
         Columns(28).DataField=   ""
         Columns(28)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(29)._VlistStyle=   0
         Columns(29)._MaxComboItems=   5
         Columns(29).Caption=   "iC5+nC5/Ctot (%)"
         Columns(29).DataField=   ""
         Columns(29)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(30)._VlistStyle=   0
         Columns(30)._MaxComboItems=   5
         Columns(30).Caption=   "Wetness (Wh)"
         Columns(30).DataField=   ""
         Columns(30)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(31)._VlistStyle=   0
         Columns(31)._MaxComboItems=   5
         Columns(31).Caption=   "Balance (Bh)"
         Columns(31).DataField=   ""
         Columns(31)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(32)._VlistStyle=   0
         Columns(32)._MaxComboItems=   5
         Columns(32).Caption=   "Character (Ch)"
         Columns(32).DataField=   ""
         Columns(32)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(33)._VlistStyle=   0
         Columns(33)._MaxComboItems=   5
         Columns(33).Caption=   "CO2 (x)"
         Columns(33).DataField=   "CO2"
         Columns(33)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(34)._VlistStyle=   0
         Columns(34)._MaxComboItems=   5
         Columns(34).Caption=   "H2S (x)"
         Columns(34).DataField=   "H2S"
         Columns(34)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(35)._VlistStyle=   0
         Columns(35)._MaxComboItems=   5
         Columns(35).Caption=   "Helium (x)"
         Columns(35).DataField=   "He"
         Columns(35)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(36)._VlistStyle=   0
         Columns(36)._MaxComboItems=   5
         Columns(36).Caption=   "H2 (x)"
         Columns(36).DataField=   "H2"
         Columns(36)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(37)._VlistStyle=   0
         Columns(37)._MaxComboItems=   5
         Columns(37).Caption=   "Argon (x)"
         Columns(37).DataField=   "Argon"
         Columns(37)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(38)._VlistStyle=   0
         Columns(38)._MaxComboItems=   5
         Columns(38).Caption=   "N2 (x)"
         Columns(38).DataField=   "N2"
         Columns(38)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(39)._VlistStyle=   0
         Columns(39)._MaxComboItems=   5
         Columns(39).Caption=   "O2 (x)"
         Columns(39).DataField=   "O2 "
         Columns(39)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(40)._VlistStyle=   0
         Columns(40)._MaxComboItems=   5
         Columns(40).Caption=   "O2/N2 (x)"
         Columns(40).DataField=   ""
         Columns(40)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   41
         Splits(0)._UserFlags=   0
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=41"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1852"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1773"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131585"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=1508"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=1429"
         Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=131585"
         Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(11)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=131585"
         Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(16)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(17)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(19)=   "Column(3)._ColStyle=131585"
         Splits(0)._ColumnProps(20)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(21)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(22)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(4)._ColStyle=131585"
         Splits(0)._ColumnProps(25)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(26)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(27)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(29)=   "Column(5)._ColStyle=131585"
         Splits(0)._ColumnProps(30)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(31)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(32)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(34)=   "Column(6)._ColStyle=131585"
         Splits(0)._ColumnProps(35)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(36)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(37)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(39)=   "Column(7)._ColStyle=131585"
         Splits(0)._ColumnProps(40)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(41)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(42)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(43)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(44)=   "Column(8)._ColStyle=131585"
         Splits(0)._ColumnProps(45)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(46)=   "Column(9).Width=1588"
         Splits(0)._ColumnProps(47)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(48)=   "Column(9)._WidthInPix=1508"
         Splits(0)._ColumnProps(49)=   "Column(9)._ColStyle=131585"
         Splits(0)._ColumnProps(50)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(51)=   "Column(10).Width=1535"
         Splits(0)._ColumnProps(52)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(10)._WidthInPix=1455"
         Splits(0)._ColumnProps(54)=   "Column(10)._ColStyle=131585"
         Splits(0)._ColumnProps(55)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(56)=   "Column(11).Width=1508"
         Splits(0)._ColumnProps(57)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(11)._WidthInPix=1429"
         Splits(0)._ColumnProps(59)=   "Column(11)._ColStyle=131585"
         Splits(0)._ColumnProps(60)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(61)=   "Column(12).Width=1402"
         Splits(0)._ColumnProps(62)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(63)=   "Column(12)._WidthInPix=1323"
         Splits(0)._ColumnProps(64)=   "Column(12)._ColStyle=131585"
         Splits(0)._ColumnProps(65)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(66)=   "Column(13).Width=1535"
         Splits(0)._ColumnProps(67)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(13)._WidthInPix=1455"
         Splits(0)._ColumnProps(69)=   "Column(13)._ColStyle=131585"
         Splits(0)._ColumnProps(70)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(71)=   "Column(14).Width=1402"
         Splits(0)._ColumnProps(72)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(73)=   "Column(14)._WidthInPix=1323"
         Splits(0)._ColumnProps(74)=   "Column(14)._ColStyle=131585"
         Splits(0)._ColumnProps(75)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(76)=   "Column(15).Width=1323"
         Splits(0)._ColumnProps(77)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(78)=   "Column(15)._WidthInPix=1244"
         Splits(0)._ColumnProps(79)=   "Column(15)._ColStyle=131585"
         Splits(0)._ColumnProps(80)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(81)=   "Column(16).Width=2725"
         Splits(0)._ColumnProps(82)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(83)=   "Column(16)._WidthInPix=2646"
         Splits(0)._ColumnProps(84)=   "Column(16)._ColStyle=131585"
         Splits(0)._ColumnProps(85)=   "Column(16).Order=17"
         Splits(0)._ColumnProps(86)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(87)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(88)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(89)=   "Column(17)._ColStyle=131585"
         Splits(0)._ColumnProps(90)=   "Column(17).Order=18"
         Splits(0)._ColumnProps(91)=   "Column(18).Width=2725"
         Splits(0)._ColumnProps(92)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(93)=   "Column(18)._WidthInPix=2646"
         Splits(0)._ColumnProps(94)=   "Column(18)._ColStyle=131585"
         Splits(0)._ColumnProps(95)=   "Column(18).Order=19"
         Splits(0)._ColumnProps(96)=   "Column(19).Width=2725"
         Splits(0)._ColumnProps(97)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(98)=   "Column(19)._WidthInPix=2646"
         Splits(0)._ColumnProps(99)=   "Column(19)._ColStyle=131585"
         Splits(0)._ColumnProps(100)=   "Column(19).Order=20"
         Splits(0)._ColumnProps(101)=   "Column(20).Width=2725"
         Splits(0)._ColumnProps(102)=   "Column(20).DividerColor=0"
         Splits(0)._ColumnProps(103)=   "Column(20)._WidthInPix=2646"
         Splits(0)._ColumnProps(104)=   "Column(20)._ColStyle=131585"
         Splits(0)._ColumnProps(105)=   "Column(20).Order=21"
         Splits(0)._ColumnProps(106)=   "Column(21).Width=2725"
         Splits(0)._ColumnProps(107)=   "Column(21).DividerColor=0"
         Splits(0)._ColumnProps(108)=   "Column(21)._WidthInPix=2646"
         Splits(0)._ColumnProps(109)=   "Column(21)._ColStyle=131585"
         Splits(0)._ColumnProps(110)=   "Column(21).Order=22"
         Splits(0)._ColumnProps(111)=   "Column(22).Width=2725"
         Splits(0)._ColumnProps(112)=   "Column(22).DividerColor=0"
         Splits(0)._ColumnProps(113)=   "Column(22)._WidthInPix=2646"
         Splits(0)._ColumnProps(114)=   "Column(22)._ColStyle=131585"
         Splits(0)._ColumnProps(115)=   "Column(22).Order=23"
         Splits(0)._ColumnProps(116)=   "Column(23).Width=2725"
         Splits(0)._ColumnProps(117)=   "Column(23).DividerColor=0"
         Splits(0)._ColumnProps(118)=   "Column(23)._WidthInPix=2646"
         Splits(0)._ColumnProps(119)=   "Column(23)._ColStyle=131585"
         Splits(0)._ColumnProps(120)=   "Column(23).Order=24"
         Splits(0)._ColumnProps(121)=   "Column(24).Width=2725"
         Splits(0)._ColumnProps(122)=   "Column(24).DividerColor=0"
         Splits(0)._ColumnProps(123)=   "Column(24)._WidthInPix=2646"
         Splits(0)._ColumnProps(124)=   "Column(24)._ColStyle=131585"
         Splits(0)._ColumnProps(125)=   "Column(24).Order=25"
         Splits(0)._ColumnProps(126)=   "Column(25).Width=1455"
         Splits(0)._ColumnProps(127)=   "Column(25).DividerColor=0"
         Splits(0)._ColumnProps(128)=   "Column(25)._WidthInPix=1376"
         Splits(0)._ColumnProps(129)=   "Column(25)._ColStyle=131585"
         Splits(0)._ColumnProps(130)=   "Column(25).Order=26"
         Splits(0)._ColumnProps(131)=   "Column(26).Width=1164"
         Splits(0)._ColumnProps(132)=   "Column(26).DividerColor=0"
         Splits(0)._ColumnProps(133)=   "Column(26)._WidthInPix=1085"
         Splits(0)._ColumnProps(134)=   "Column(26)._ColStyle=131585"
         Splits(0)._ColumnProps(135)=   "Column(26).Order=27"
         Splits(0)._ColumnProps(136)=   "Column(27).Width=1244"
         Splits(0)._ColumnProps(137)=   "Column(27).DividerColor=0"
         Splits(0)._ColumnProps(138)=   "Column(27)._WidthInPix=1164"
         Splits(0)._ColumnProps(139)=   "Column(27)._ColStyle=131585"
         Splits(0)._ColumnProps(140)=   "Column(27).Order=28"
         Splits(0)._ColumnProps(141)=   "Column(28).Width=2196"
         Splits(0)._ColumnProps(142)=   "Column(28).DividerColor=0"
         Splits(0)._ColumnProps(143)=   "Column(28)._WidthInPix=2117"
         Splits(0)._ColumnProps(144)=   "Column(28)._ColStyle=131585"
         Splits(0)._ColumnProps(145)=   "Column(28).Order=29"
         Splits(0)._ColumnProps(146)=   "Column(29).Width=2011"
         Splits(0)._ColumnProps(147)=   "Column(29).DividerColor=0"
         Splits(0)._ColumnProps(148)=   "Column(29)._WidthInPix=1931"
         Splits(0)._ColumnProps(149)=   "Column(29)._ColStyle=131585"
         Splits(0)._ColumnProps(150)=   "Column(29).Order=30"
         Splits(0)._ColumnProps(151)=   "Column(30).Width=1561"
         Splits(0)._ColumnProps(152)=   "Column(30).DividerColor=0"
         Splits(0)._ColumnProps(153)=   "Column(30)._WidthInPix=1482"
         Splits(0)._ColumnProps(154)=   "Column(30)._ColStyle=131585"
         Splits(0)._ColumnProps(155)=   "Column(30).Order=31"
         Splits(0)._ColumnProps(156)=   "Column(31).Width=1693"
         Splits(0)._ColumnProps(157)=   "Column(31).DividerColor=0"
         Splits(0)._ColumnProps(158)=   "Column(31)._WidthInPix=1614"
         Splits(0)._ColumnProps(159)=   "Column(31)._ColStyle=131585"
         Splits(0)._ColumnProps(160)=   "Column(31).Order=32"
         Splits(0)._ColumnProps(161)=   "Column(32).Width=1614"
         Splits(0)._ColumnProps(162)=   "Column(32).DividerColor=0"
         Splits(0)._ColumnProps(163)=   "Column(32)._WidthInPix=1535"
         Splits(0)._ColumnProps(164)=   "Column(32)._ColStyle=131585"
         Splits(0)._ColumnProps(165)=   "Column(32).Order=33"
         Splits(0)._ColumnProps(166)=   "Column(33).Width=1799"
         Splits(0)._ColumnProps(167)=   "Column(33).DividerColor=0"
         Splits(0)._ColumnProps(168)=   "Column(33)._WidthInPix=1720"
         Splits(0)._ColumnProps(169)=   "Column(33)._ColStyle=131585"
         Splits(0)._ColumnProps(170)=   "Column(33).Order=34"
         Splits(0)._ColumnProps(171)=   "Column(34).Width=1799"
         Splits(0)._ColumnProps(172)=   "Column(34).DividerColor=0"
         Splits(0)._ColumnProps(173)=   "Column(34)._WidthInPix=1720"
         Splits(0)._ColumnProps(174)=   "Column(34)._ColStyle=131585"
         Splits(0)._ColumnProps(175)=   "Column(34).Order=35"
         Splits(0)._ColumnProps(176)=   "Column(35).Width=1799"
         Splits(0)._ColumnProps(177)=   "Column(35).DividerColor=0"
         Splits(0)._ColumnProps(178)=   "Column(35)._WidthInPix=1720"
         Splits(0)._ColumnProps(179)=   "Column(35)._ColStyle=131585"
         Splits(0)._ColumnProps(180)=   "Column(35).Order=36"
         Splits(0)._ColumnProps(181)=   "Column(36).Width=1799"
         Splits(0)._ColumnProps(182)=   "Column(36).DividerColor=0"
         Splits(0)._ColumnProps(183)=   "Column(36)._WidthInPix=1720"
         Splits(0)._ColumnProps(184)=   "Column(36)._ColStyle=131585"
         Splits(0)._ColumnProps(185)=   "Column(36).Order=37"
         Splits(0)._ColumnProps(186)=   "Column(37).Width=1799"
         Splits(0)._ColumnProps(187)=   "Column(37).DividerColor=0"
         Splits(0)._ColumnProps(188)=   "Column(37)._WidthInPix=1720"
         Splits(0)._ColumnProps(189)=   "Column(37)._ColStyle=131585"
         Splits(0)._ColumnProps(190)=   "Column(37).Order=38"
         Splits(0)._ColumnProps(191)=   "Column(38).Width=1799"
         Splits(0)._ColumnProps(192)=   "Column(38).DividerColor=0"
         Splits(0)._ColumnProps(193)=   "Column(38)._WidthInPix=1720"
         Splits(0)._ColumnProps(194)=   "Column(38)._ColStyle=131585"
         Splits(0)._ColumnProps(195)=   "Column(38).Order=39"
         Splits(0)._ColumnProps(196)=   "Column(39).Width=1799"
         Splits(0)._ColumnProps(197)=   "Column(39).DividerColor=0"
         Splits(0)._ColumnProps(198)=   "Column(39)._WidthInPix=1720"
         Splits(0)._ColumnProps(199)=   "Column(39)._ColStyle=131585"
         Splits(0)._ColumnProps(200)=   "Column(39).Order=40"
         Splits(0)._ColumnProps(201)=   "Column(40).Width=1799"
         Splits(0)._ColumnProps(202)=   "Column(40).DividerColor=0"
         Splits(0)._ColumnProps(203)=   "Column(40)._WidthInPix=1720"
         Splits(0)._ColumnProps(204)=   "Column(40)._ColStyle=131585"
         Splits(0)._ColumnProps(205)=   "Column(40).Order=41"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   2
         OLEDragMode     =   1
         OLEDropMode     =   2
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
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
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=142,.parent=141"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=145,.parent=144"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=11"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=12"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=15"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=80,.parent=11"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=77,.parent=12"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=78,.parent=13"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=79,.parent=15"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=48,.parent=11"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=45,.parent=12"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=46,.parent=13"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=47,.parent=15"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=52,.parent=11"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=49,.parent=12"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=50,.parent=13"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=51,.parent=15"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=56,.parent=11"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=53,.parent=12"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=54,.parent=13"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=55,.parent=15"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=84,.parent=11"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=81,.parent=12"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=82,.parent=13"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=83,.parent=15"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=88,.parent=11"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=85,.parent=12"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=86,.parent=13"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=87,.parent=15"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=24,.parent=11"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=21,.parent=12"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=22,.parent=13"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=23,.parent=15"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=92,.parent=11"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=89,.parent=12"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=90,.parent=13"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=91,.parent=15"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=44,.parent=11"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=41,.parent=12"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=42,.parent=13"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=43,.parent=15"
         _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=76,.parent=11"
         _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=73,.parent=12"
         _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=74,.parent=13"
         _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=75,.parent=15"
         _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=60,.parent=11"
         _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=57,.parent=12"
         _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=58,.parent=13"
         _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=59,.parent=15"
         _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=64,.parent=11"
         _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=61,.parent=12"
         _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=62,.parent=13"
         _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=63,.parent=15"
         _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=68,.parent=11"
         _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=65,.parent=12"
         _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=66,.parent=13"
         _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=67,.parent=15"
         _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=72,.parent=11"
         _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=69,.parent=12"
         _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=70,.parent=13"
         _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=71,.parent=15"
         _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=40,.parent=11"
         _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=37,.parent=12"
         _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=38,.parent=13"
         _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=39,.parent=15"
         _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=96,.parent=11"
         _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=93,.parent=12"
         _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=94,.parent=13"
         _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=95,.parent=15"
         _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=136,.parent=11"
         _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=133,.parent=12"
         _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=134,.parent=13"
         _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=135,.parent=15"
         _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=140,.parent=11"
         _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=137,.parent=12"
         _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=138,.parent=13"
         _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=139,.parent=15"
         _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=158,.parent=11"
         _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=155,.parent=12"
         _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=156,.parent=13"
         _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=157,.parent=15"
         _StyleDefs(112) =   "Splits(0).Columns(20).Style:id=100,.parent=11"
         _StyleDefs(113) =   "Splits(0).Columns(20).HeadingStyle:id=97,.parent=12"
         _StyleDefs(114) =   "Splits(0).Columns(20).FooterStyle:id=98,.parent=13"
         _StyleDefs(115) =   "Splits(0).Columns(20).EditorStyle:id=99,.parent=15"
         _StyleDefs(116) =   "Splits(0).Columns(21).Style:id=166,.parent=11"
         _StyleDefs(117) =   "Splits(0).Columns(21).HeadingStyle:id=163,.parent=12"
         _StyleDefs(118) =   "Splits(0).Columns(21).FooterStyle:id=164,.parent=13"
         _StyleDefs(119) =   "Splits(0).Columns(21).EditorStyle:id=165,.parent=15"
         _StyleDefs(120) =   "Splits(0).Columns(22).Style:id=170,.parent=11"
         _StyleDefs(121) =   "Splits(0).Columns(22).HeadingStyle:id=167,.parent=12"
         _StyleDefs(122) =   "Splits(0).Columns(22).FooterStyle:id=168,.parent=13"
         _StyleDefs(123) =   "Splits(0).Columns(22).EditorStyle:id=169,.parent=15"
         _StyleDefs(124) =   "Splits(0).Columns(23).Style:id=162,.parent=11"
         _StyleDefs(125) =   "Splits(0).Columns(23).HeadingStyle:id=159,.parent=12"
         _StyleDefs(126) =   "Splits(0).Columns(23).FooterStyle:id=160,.parent=13"
         _StyleDefs(127) =   "Splits(0).Columns(23).EditorStyle:id=161,.parent=15"
         _StyleDefs(128) =   "Splits(0).Columns(24).Style:id=174,.parent=11"
         _StyleDefs(129) =   "Splits(0).Columns(24).HeadingStyle:id=171,.parent=12"
         _StyleDefs(130) =   "Splits(0).Columns(24).FooterStyle:id=172,.parent=13"
         _StyleDefs(131) =   "Splits(0).Columns(24).EditorStyle:id=173,.parent=15"
         _StyleDefs(132) =   "Splits(0).Columns(25).Style:id=116,.parent=11"
         _StyleDefs(133) =   "Splits(0).Columns(25).HeadingStyle:id=113,.parent=12"
         _StyleDefs(134) =   "Splits(0).Columns(25).FooterStyle:id=114,.parent=13"
         _StyleDefs(135) =   "Splits(0).Columns(25).EditorStyle:id=115,.parent=15"
         _StyleDefs(136) =   "Splits(0).Columns(26).Style:id=108,.parent=11"
         _StyleDefs(137) =   "Splits(0).Columns(26).HeadingStyle:id=105,.parent=12"
         _StyleDefs(138) =   "Splits(0).Columns(26).FooterStyle:id=106,.parent=13"
         _StyleDefs(139) =   "Splits(0).Columns(26).EditorStyle:id=107,.parent=15"
         _StyleDefs(140) =   "Splits(0).Columns(27).Style:id=112,.parent=11"
         _StyleDefs(141) =   "Splits(0).Columns(27).HeadingStyle:id=109,.parent=12"
         _StyleDefs(142) =   "Splits(0).Columns(27).FooterStyle:id=110,.parent=13"
         _StyleDefs(143) =   "Splits(0).Columns(27).EditorStyle:id=111,.parent=15"
         _StyleDefs(144) =   "Splits(0).Columns(28).Style:id=120,.parent=11"
         _StyleDefs(145) =   "Splits(0).Columns(28).HeadingStyle:id=117,.parent=12"
         _StyleDefs(146) =   "Splits(0).Columns(28).FooterStyle:id=118,.parent=13"
         _StyleDefs(147) =   "Splits(0).Columns(28).EditorStyle:id=119,.parent=15"
         _StyleDefs(148) =   "Splits(0).Columns(29).Style:id=104,.parent=11"
         _StyleDefs(149) =   "Splits(0).Columns(29).HeadingStyle:id=101,.parent=12"
         _StyleDefs(150) =   "Splits(0).Columns(29).FooterStyle:id=102,.parent=13"
         _StyleDefs(151) =   "Splits(0).Columns(29).EditorStyle:id=103,.parent=15"
         _StyleDefs(152) =   "Splits(0).Columns(30).Style:id=124,.parent=11"
         _StyleDefs(153) =   "Splits(0).Columns(30).HeadingStyle:id=121,.parent=12"
         _StyleDefs(154) =   "Splits(0).Columns(30).FooterStyle:id=122,.parent=13"
         _StyleDefs(155) =   "Splits(0).Columns(30).EditorStyle:id=123,.parent=15"
         _StyleDefs(156) =   "Splits(0).Columns(31).Style:id=128,.parent=11"
         _StyleDefs(157) =   "Splits(0).Columns(31).HeadingStyle:id=125,.parent=12"
         _StyleDefs(158) =   "Splits(0).Columns(31).FooterStyle:id=126,.parent=13"
         _StyleDefs(159) =   "Splits(0).Columns(31).EditorStyle:id=127,.parent=15"
         _StyleDefs(160) =   "Splits(0).Columns(32).Style:id=132,.parent=11"
         _StyleDefs(161) =   "Splits(0).Columns(32).HeadingStyle:id=129,.parent=12"
         _StyleDefs(162) =   "Splits(0).Columns(32).FooterStyle:id=130,.parent=13"
         _StyleDefs(163) =   "Splits(0).Columns(32).EditorStyle:id=131,.parent=15"
         _StyleDefs(164) =   "Splits(0).Columns(33).Style:id=150,.parent=11"
         _StyleDefs(165) =   "Splits(0).Columns(33).HeadingStyle:id=147,.parent=12"
         _StyleDefs(166) =   "Splits(0).Columns(33).FooterStyle:id=148,.parent=13"
         _StyleDefs(167) =   "Splits(0).Columns(33).EditorStyle:id=149,.parent=15"
         _StyleDefs(168) =   "Splits(0).Columns(34).Style:id=154,.parent=11"
         _StyleDefs(169) =   "Splits(0).Columns(34).HeadingStyle:id=151,.parent=12"
         _StyleDefs(170) =   "Splits(0).Columns(34).FooterStyle:id=152,.parent=13"
         _StyleDefs(171) =   "Splits(0).Columns(34).EditorStyle:id=153,.parent=15"
         _StyleDefs(172) =   "Splits(0).Columns(35).Style:id=178,.parent=11"
         _StyleDefs(173) =   "Splits(0).Columns(35).HeadingStyle:id=175,.parent=12"
         _StyleDefs(174) =   "Splits(0).Columns(35).FooterStyle:id=176,.parent=13"
         _StyleDefs(175) =   "Splits(0).Columns(35).EditorStyle:id=177,.parent=15"
         _StyleDefs(176) =   "Splits(0).Columns(36).Style:id=182,.parent=11"
         _StyleDefs(177) =   "Splits(0).Columns(36).HeadingStyle:id=179,.parent=12"
         _StyleDefs(178) =   "Splits(0).Columns(36).FooterStyle:id=180,.parent=13"
         _StyleDefs(179) =   "Splits(0).Columns(36).EditorStyle:id=181,.parent=15"
         _StyleDefs(180) =   "Splits(0).Columns(37).Style:id=186,.parent=11"
         _StyleDefs(181) =   "Splits(0).Columns(37).HeadingStyle:id=183,.parent=12"
         _StyleDefs(182) =   "Splits(0).Columns(37).FooterStyle:id=184,.parent=13"
         _StyleDefs(183) =   "Splits(0).Columns(37).EditorStyle:id=185,.parent=15"
         _StyleDefs(184) =   "Splits(0).Columns(38).Style:id=190,.parent=11"
         _StyleDefs(185) =   "Splits(0).Columns(38).HeadingStyle:id=187,.parent=12"
         _StyleDefs(186) =   "Splits(0).Columns(38).FooterStyle:id=188,.parent=13"
         _StyleDefs(187) =   "Splits(0).Columns(38).EditorStyle:id=189,.parent=15"
         _StyleDefs(188) =   "Splits(0).Columns(39).Style:id=194,.parent=11"
         _StyleDefs(189) =   "Splits(0).Columns(39).HeadingStyle:id=191,.parent=12"
         _StyleDefs(190) =   "Splits(0).Columns(39).FooterStyle:id=192,.parent=13"
         _StyleDefs(191) =   "Splits(0).Columns(39).EditorStyle:id=193,.parent=15"
         _StyleDefs(192) =   "Splits(0).Columns(40).Style:id=198,.parent=11"
         _StyleDefs(193) =   "Splits(0).Columns(40).HeadingStyle:id=195,.parent=12"
         _StyleDefs(194) =   "Splits(0).Columns(40).FooterStyle:id=196,.parent=13"
         _StyleDefs(195) =   "Splits(0).Columns(40).EditorStyle:id=197,.parent=15"
         _StyleDefs(196) =   "Named:id=29:Normal"
         _StyleDefs(197) =   ":id=29,.parent=0"
         _StyleDefs(198) =   "Named:id=30:Heading"
         _StyleDefs(199) =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(200) =   ":id=30,.wraptext=-1"
         _StyleDefs(201) =   "Named:id=31:Footing"
         _StyleDefs(202) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(203) =   "Named:id=32:Selected"
         _StyleDefs(204) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(205) =   "Named:id=33:Caption"
         _StyleDefs(206) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(207) =   "Named:id=34:HighlightRow"
         _StyleDefs(208) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(209) =   "Named:id=35:EvenRow"
         _StyleDefs(210) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(211) =   "Named:id=36:OddRow"
         _StyleDefs(212) =   ":id=36,.parent=29"
         _StyleDefs(213) =   "Named:id=143:RecordSelector"
         _StyleDefs(214) =   ":id=143,.parent=30"
         _StyleDefs(215) =   "Named:id=146:FilterBar"
         _StyleDefs(216) =   ":id=146,.parent=29"
      End
   End
End
Attribute VB_Name = "frmGasAsciiData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 15
Option Explicit
Private Const FORM_MIN_WIDTH = 9420 '10995
Private Const FORM_MIN_HEIGHT = 8205
Private rsData As ADODB.Recordset
Private DataChanged As Boolean
Private mvarHoleID As String
Private mvarWellID As String
Private cu As PDSIUOM.UOM
Private mvarMode As Integer
Private aFieldDataNames() As Variant
Private aFieldTextNames() As Variant

Private dblGapX As Double
Private dblGapY As Double

Public InitialRecID As String
Private xGasData As XArrayDBObject.XArrayDB

Private Sub cmdClose_Click()
    On Error GoTo err_handler
'    doBatchUpdate
    Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click"
  Resume exit_sub

    
End Sub

Private Sub cmdDeleteAll_Click()
Dim sSql As String

   On Error GoTo err_handler
   
   If MsgBox("Are you Absolutely certain you want to " & vbCrLf _
      & "DELETE ALL Gas Data?", vbYesNo + vbQuestion, "Delete Gas Data") = vbYes Then
      If MsgBox("Do you REALLY want to do this?", vbYesNo + vbQuestion, "Delete Gas Data!!!!") = vbYes Then
        
         Screen.MousePointer = vbHourglass

         RWEB_Open
         sSql = "DELETE FROM tblMLGasData WHERE HoleID=" & SqlChar(Current.Well.HoleID)
         cnRweb.Execute sSql
         RWEB_Close

         'Reload
         GetGasData
      
         refreshWellSketch
         
      End If
   End If
exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub

Private Sub refreshWellSketch()
   Dim oldMaxDepth As Single
   Dim newMaxDepth As Single
   
   'Update Well Sketch
      Screen.MousePointer = vbHourglass
      ShowStatus ("Updating Well Sketch...")
      If IsFormLoaded("frmWellSketch") Then
         With frmWellSketch
            .GetGasData
            
            .DetermineDepthScale
            
            oldMaxDepth = .MaxY
            .DetermineDepthScale
            newMaxDepth = .MaxY
            
            If oldMaxDepth = newMaxDepth Then
               .DrawGas .picSketch
            Else
               .DrawSketch .picSketch
            End If
         End With
      End If
      Screen.MousePointer = vbDefault
      ShowStatus ("Ready")
End Sub

Private Sub cmdExport_Click()
'tdbgGasAsciiData.ExportToDelimitedFile App.Path & "\GasData.txt", 1, vbTab
'tdbgGasAsciiData.ExportToFile App.Path & "\GasData.txt", 1, vbTab
'tdbgGasAsciiData.ExportRows
'Dim rsGasData As Recordset

'Set rsGasData = xGasData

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
   
   Me.Icon = mdiGeois.Icon
   
   dblGapX = (Screen.TwipsPerPixelX * 8)
   dblGapY = (Screen.TwipsPerPixelY * 8)
   
   Me.Width = mdiGeois.Width * 0.9
   Me.Height = mdiGeois.Height * 0.9
   
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
   
   DataChanged = False
   Screen.MousePointer = vbHourglass
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   'Setup array of field names for the numerica data types
   aFieldDataNames = Array("LagDepthMD", "TotalGasIn", "C1In", "C2In", "C3In", "iC4In", "nC4In", _
                           "iC5In", "nC5In", "TotalGas", "C1", "C2", "C3", "iC4", "nC4", _
                           "iC5", "nC5", "TotalGasNet", "C1Net", "C2Net", "C3Net", "iC4Net", "nC4Net", _
                           "iC5Net", "nC5Net", "He", "H2", "Argon", "N2", "O2")
   
   'Setup array of field names for the string data types
   'Conversion of Grid Depth to user units
   
   tdbgGasAsciiData.Columns(0).Width = 1200
   tdbgGasAsciiData.Columns(1).Width = 1200
   tdbgGasAsciiData.Columns(2).Width = 1200
   tdbgGasAsciiData.Columns(3).Width = 1200
   tdbgGasAsciiData.Columns(4).Width = 1200
   tdbgGasAsciiData.Columns(5).Width = 1200
   tdbgGasAsciiData.Columns(6).Width = 1200
   tdbgGasAsciiData.Columns(7).Width = 1200
   tdbgGasAsciiData.Columns(8).Width = 1200
   
   tdbgGasAsciiData.Columns(9).Width = 1200
   tdbgGasAsciiData.Columns(10).Width = 1200
   tdbgGasAsciiData.Columns(11).Width = 1200
   tdbgGasAsciiData.Columns(12).Width = 1200
   tdbgGasAsciiData.Columns(13).Width = 1200
   tdbgGasAsciiData.Columns(14).Width = 1200
   tdbgGasAsciiData.Columns(15).Width = 1200
   tdbgGasAsciiData.Columns(16).Width = 1200
   
   tdbgGasAsciiData.Columns(17).Width = 1200
   tdbgGasAsciiData.Columns(18).Width = 1200
   tdbgGasAsciiData.Columns(19).Width = 1200
   tdbgGasAsciiData.Columns(20).Width = 1200
   tdbgGasAsciiData.Columns(21).Width = 1200
   tdbgGasAsciiData.Columns(22).Width = 1200
   tdbgGasAsciiData.Columns(23).Width = 1200
   tdbgGasAsciiData.Columns(24).Width = 1200
   
   
   
   tdbgGasAsciiData.Columns(0).Caption = "Depth MDRT" & vbCr & "(" & cu.Label("tblMLGasData", "LagDepthMD") & ")"
   tdbgGasAsciiData.Columns(1).Caption = "Total Gas In" & vbCr & "(" & cu.Label("tblMLGasData", "TotalGasIn") & ")"
   tdbgGasAsciiData.Columns(2).Caption = "C1 In" & vbCr & "(" & cu.Label("tblMLGasData", "C1In") & ")"
   tdbgGasAsciiData.Columns(3).Caption = "C2 In" & vbCr & "(" & cu.Label("tblMLGasData", "C2In") & ")"
   tdbgGasAsciiData.Columns(4).Caption = "C3 In" & vbCr & "(" & cu.Label("tblMLGasData", "C3In") & ")"
   tdbgGasAsciiData.Columns(5).Caption = "iC4 In" & vbCr & "(" & cu.Label("tblMLGasData", "iC4In") & ")"
   tdbgGasAsciiData.Columns(6).Caption = "nC4 In" & vbCr & "(" & cu.Label("tblMLGasData", "nC4In") & ")"
   tdbgGasAsciiData.Columns(7).Caption = "iC5 In" & vbCr & "(" & cu.Label("tblMLGasData", "iC5In") & ")"
   tdbgGasAsciiData.Columns(8).Caption = "nC5 In" & vbCr & "(" & cu.Label("tblMLGasData", "nC5In") & ")"
   
   tdbgGasAsciiData.Columns(9).Caption = "Total Gas Out" & vbCr & "(" & cu.Label("tblMLGasData", "TotalGas") & ")"
   tdbgGasAsciiData.Columns(10).Caption = "C1 Out" & vbCr & "(" & cu.Label("tblMLGasData", "C1") & ")"
   tdbgGasAsciiData.Columns(11).Caption = "C2 Out" & vbCr & "(" & cu.Label("tblMLGasData", "C2") & ")"
   tdbgGasAsciiData.Columns(12).Caption = "C3 Out" & vbCr & "(" & cu.Label("tblMLGasData", "C3") & ")"
   tdbgGasAsciiData.Columns(13).Caption = "iC4 Out" & vbCr & "(" & cu.Label("tblMLGasData", "iC4") & ")"
   tdbgGasAsciiData.Columns(14).Caption = "nC4 Out" & vbCr & "(" & cu.Label("tblMLGasData", "nC4") & ")"
   tdbgGasAsciiData.Columns(15).Caption = "iC5 Out" & vbCr & "(" & cu.Label("tblMLGasData", "iC5") & ")"
   tdbgGasAsciiData.Columns(16).Caption = "nC5 Out" & vbCr & "(" & cu.Label("tblMLGasData", "nC5") & ")"
   
   tdbgGasAsciiData.Columns(17).Caption = "Total Gas Net" & vbCr & "(" & cu.Label("tblMLGasData", "TotalGasNet") & ")"
   tdbgGasAsciiData.Columns(18).Caption = "C1 Net" & vbCr & "(" & cu.Label("tblMLGasData", "C1Net") & ")"
   tdbgGasAsciiData.Columns(19).Caption = "C2 Net" & vbCr & "(" & cu.Label("tblMLGasData", "C2Net") & ")"
   tdbgGasAsciiData.Columns(20).Caption = "C3 Net" & vbCr & "(" & cu.Label("tblMLGasData", "C3Net") & ")"
   tdbgGasAsciiData.Columns(21).Caption = "iC4 Net" & vbCr & "(" & cu.Label("tblMLGasData", "iC4Net") & ")"
   tdbgGasAsciiData.Columns(22).Caption = "nC4 Net" & vbCr & "(" & cu.Label("tblMLGasData", "nC4Net") & ")"
   tdbgGasAsciiData.Columns(23).Caption = "iC5 Net" & vbCr & "(" & cu.Label("tblMLGasData", "iC5Net") & ")"
   tdbgGasAsciiData.Columns(24).Caption = "nC5 Net" & vbCr & "(" & cu.Label("tblMLGasData", "nC5Net") & ")"
   
   tdbgGasAsciiData.Columns(25).Caption = "C1/Ctot" & vbCr & "(%)"
   tdbgGasAsciiData.Columns(26).Caption = "C2/Ctot" & vbCr & "(%)"
   tdbgGasAsciiData.Columns(27).Caption = "C3/Ctot" & vbCr & "(%)"
   tdbgGasAsciiData.Columns(28).Caption = "iC4+nC4/Ctot" & vbCr & "(%)"
   tdbgGasAsciiData.Columns(29).Caption = "iC5+nC5/Ctot" & vbCr & "(%)"
   tdbgGasAsciiData.Columns(30).Caption = "Wetness" & vbCr & "(Wh)"
   tdbgGasAsciiData.Columns(31).Caption = "Balance" & vbCr & "(Bh)"
   tdbgGasAsciiData.Columns(32).Caption = "Character" & vbCr & "(Ch)"
   
   
   
   'ARS-20120627 ex ARS-20120625 CO2 & H2S
   tdbgGasAsciiData.Columns(33).Caption = "CO2" & vbCr & "(" & cu.Label("tblMLGasData", "CO2") & ")"
   tdbgGasAsciiData.Columns(34).Caption = "H2S" & vbCr & "(" & cu.Label("tblMLGasData", "H2S") & ")"
   
   'tdbgGasAsciiData.Columns(9).Caption = "C6" & vbCr & "(" & cu.Label("tblMLGasData", "C6") & ")"
   
   tdbgGasAsciiData.Columns(35).Caption = "Helium" & vbCr & "(" & cu.Label("tblMLGasData", "He") & ")"
   tdbgGasAsciiData.Columns(36).Caption = "H2" & vbCr & "(" & cu.Label("tblMLGasData", "H2") & ")"
   tdbgGasAsciiData.Columns(37).Caption = "Argon" & vbCr & "(" & cu.Label("tblMLGasData", "Argon") & ")"
   tdbgGasAsciiData.Columns(38).Caption = "N2" & vbCr & "(" & cu.Label("tblMLGasData", "N2") & ")"
   tdbgGasAsciiData.Columns(39).Caption = "O2" & vbCr & "(" & cu.Label("tblMLGasData", "O2") & ")"
   tdbgGasAsciiData.Columns(40).Caption = "O2/N2" & vbCr & "(" & cu.Label("tblMLGasData", "O2") & ")"
   
   GetGasData
    
   cmdDeleteAll.Enabled = bWriteOK
    
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
    
    
exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
End Sub


Private Sub SetupGridRecordSet(Optional RecordId As String = "")
    Dim sSql As String
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
    
            
    sSql = "SELECT tblMLGasData.LagDepthMD, tblMLGasData.TotalGas, tblMLGasData.C1, " & _
            "tblMLGasData.C2, tblMLGasData.C3, tblMLGasData.iC4, tblMLGasData.nC4, " & _
            "tblMLGasData.iC5 , tblMLGasData.nC5 " & _
            "FROM (tblSideTrack INNER JOIN tblMLGasData ON tblSideTrack.HoleID = tblMLGasData.HoleID) " & _
            "WHERE (tblMLGasData.HoleID = " & SqlChar(Current.Well.HoleID) & ") " & _
            "ORDER BY tblMLGasData.LagDepthMD"
            
            
    
    tdbgGasAsciiData.HoldFields
    tdbgGasAsciiData.ClearFields
    
    Set rsData = New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsData.ActiveConnection = Nothing
    RWEB_Close

    MaxRow = rsData.RecordCount
    MaxCol = 17
    tdbgGasAsciiData.ReBind
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rsData.MoveFirst
            rsData.Find "MLDAuto = " & SqlChar(RecordId)
            If rsData.EOF Then rsData.MoveLast

        Else
            rsData.MoveLast
        End If
        tdbgGasAsciiData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If

End Sub


Private Sub Form_Resize()

   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If
   
   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then '7455 Then
         Me.Height = FORM_MIN_HEIGHT '7455
      End If
   End If
   
   cmdClose.Left = Me.ScaleWidth - cmdClose.Width - dblGapX
   cmdClose.Top = Me.ScaleHeight - cmdClose.Height - dblGapY
   
   'cmdExport.Left = Me.ScaleWidth - (cmdExport.Width + cmdClose.Width) - (Screen.TwipsPerPixelX * 20)
   'cmdExport.Top = Me.ScaleHeight - cmdExport.Height - (Screen.TwipsPerPixelY * 8)
   
   cmdDeleteAll.Left = dblGapX
   cmdDeleteAll.Top = cmdClose.Top
   
   Frame1.Top = dblGapY
   Frame1.Left = dblGapX
   Frame1.Width = Me.ScaleWidth - (dblGapX * 2)
   Frame1.Height = cmdClose.Top - (dblGapY * 2)
   'Frame1.Left = (Screen.TwipsPerPixelX * 8)
   
   tdbgGasAsciiData.Left = dblGapX
   tdbgGasAsciiData.Top = (dblGapY * 2)
   tdbgGasAsciiData.Width = Frame1.Width - (dblGapX * 2)
   tdbgGasAsciiData.Height = Frame1.Height - (dblGapY * 3)

End Sub

Private Sub Form_Terminate()
    Set cu = Nothing
    Set xGasData = Nothing
    Set rsData = Nothing
End Sub


Private Sub Form_Unload(Cancel As Integer)
    Unhook
End Sub

Private Sub tdbgGasAsciiData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(tdbgGasAsciiData.GetBookmark(0), 0)
    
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
      LogError Err.Number, Err.Description, Me.Name & ".tdbgGasAsciiData_RowColChange"
      Resume exit_sub

End Sub

Private Sub tdbgGasAsciiData_SelChange(Cancel As Integer)
      Dim rpos As Long
    
      On Error GoTo err_handler
      
      rpos = IndexFromBookmark(tdbgGasAsciiData.GetBookmark(0), 0)
      
      If rpos >= abs_Start Then rsData.AbsolutePosition = rpos
        
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgGasAsciiData_SelChange"
    Resume exit_sub
End Sub

Private Sub HandleEmptyGrid()
On Error GoTo err_handler

    ' Handles the "empty grid = show add/edit form"
    ' Force an addnew if no records present
     
    Dim i As Integer
    
    ' Only called if the form is on the screen
    ' (ie. not if called in initialisation)
    If (rsData.RecordCount = 0) Then
'        If bWriteOK Then
'            If (MsgBox("There is no Drilling data to display.", vbOKOnly, "No Drilling Data") = vbOK) Then
'                cmdClose.SetFocus
'                SendKeys "~"
'            Else
'                'Unload Me
'                cmdClose.SetFocus
'                SendKeys "~"
'            End If
'        Else
        MsgBox "There is no gas data loaded.", vbOKOnly
        cmdClose.SetFocus
        SendKeys "~"
'        End If
    End If
   
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
  Resume exit_sub

End Sub



Private Sub GetGasData()
    Dim sSql As String
    Dim iLoop As Long
    Dim X As Variant
    Dim fld As ADODB.Field
    Dim lCol As Long
    Dim sFld As String
    Dim sFmt As String
    Dim dCtot As Double
    
    Dim dC1gab As Double
    Dim dC2gab As Double
    Dim dC3gab As Double
    Dim dC4gab As Double
    Dim dC5gab As Double
    Dim dO2N2gab As Double
    
'    Dim dC4tot As Double
'    Dim dC5tot As Double
    
    Dim dC1In As Double
    Dim dC2In As Double
    Dim dC3In As Double
    Dim diC4In As Double
    Dim dnC4In As Double
    Dim diC5In As Double
    Dim dnC5In As Double
    
    Dim dC1Out As Double
    Dim dC2Out As Double
    Dim dC3Out As Double
    Dim diC4Out As Double
    Dim dnC4Out As Double
    Dim diC5Out As Double
    Dim dnC5Out As Double
    
    Dim dC1Net As Double
    Dim dC2Net As Double
    Dim dC3Net As Double
    Dim diC4Net As Double
    Dim dnC4Net As Double
    Dim diC5Net As Double
    Dim dnC5Net As Double
    
    Dim sLabel As String
    
    Dim dCO2 As Double
    Dim dH2S As Double
    
    Dim dHe As Double
    Dim dH2 As Double
    Dim dArgon As Double
    Dim dO2 As Double
    Dim dN2 As Double
    
    On Error GoTo err_handler
    
    'Make sure connection is ok
    RWEB_Open
    
    'Clear Recordset if it is already set
    Set rsData = Nothing
            
    sSql = "SELECT tblMLGasData.LagDepthMD, tblMLGasData.TotalGasIn, tblMLGasData.C1In, " & _
            "tblMLGasData.C2In, tblMLGasData.C3In, tblMLGasData.iC4In, tblMLGasData.nC4In, " & _
            "tblMLGasData.iC5In , tblMLGasData.nC5In, tblMLGasData.TotalGas, tblMLGasData.C1, " & _
            "tblMLGasData.C2, tblMLGasData.C3, tblMLGasData.iC4, tblMLGasData.nC4, " & _
            "tblMLGasData.iC5 , tblMLGasData.nC5, tblMLGasData.TotalGasNet, tblMLGasData.C1Net, " & _
            "tblMLGasData.C2Net, tblMLGasData.C3Net, tblMLGasData.iC4Net, tblMLGasData.nC4Net, " & _
            "tblMLGasData.iC5Net , tblMLGasData.nC5Net, tblMLGasData.CO2, tblMLGasData.H2S, " & _
            "tblMLGasData.He, tblMLGasData.H2, tblMLGasData.Argon, tblMLGasData.O2, tblMLGasData.N2 " & _
            "FROM (tblSideTrack INNER JOIN tblMLGasData ON tblSideTrack.HoleID = tblMLGasData.HoleID) " & _
            "WHERE (tblMLGasData.HoleID = " & SqlChar(Current.Well.HoleID) & ") " & _
            "ORDER BY tblMLGasData.LagDepthMD"
            
    Set rsData = New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsData.ActiveConnection = Nothing
    RWEB_Close
    
    'First Read in the Data from the Recordset into the XArrayDB
    MaxRow = rsData.RecordCount
    'MaxCol = 17
    MaxCol = 40
    dCtot = 0
    
    dC1gab = 0
    dC2gab = 0
    dC3gab = 0
    dC4gab = 0
    dC5gab = 0
    dO2N2gab = 0
    
'    dC4tot = 0
'    dC5tot = 0
   
   Set xGasData = New XArrayDB
    
    If MaxRow > 0 Then
        rsData.MoveFirst
        xGasData.ReDim 0, MaxRow - 1, 0, MaxCol
        For iLoop = 1 To MaxRow
            dC1In = IIf(IsNull(rsData.fields("C1In").value), 0, rsData.fields("C1In").value)
            dC2In = IIf(IsNull(rsData.fields("C2In").value), 0, rsData.fields("C2In").value)
            dC3In = IIf(IsNull(rsData.fields("C3In").value), 0, rsData.fields("C3In").value)
            diC4In = IIf(IsNull(rsData.fields("iC4In").value), 0, rsData.fields("iC4In").value)
            dnC4In = IIf(IsNull(rsData.fields("nC4In").value), 0, rsData.fields("nC4In").value)
            diC5In = IIf(IsNull(rsData.fields("iC5In").value), 0, rsData.fields("iC5In").value)
            dnC5In = IIf(IsNull(rsData.fields("nC5In").value), 0, rsData.fields("nC5In").value)
            
            dC1Out = IIf(IsNull(rsData.fields("C1").value), 0, rsData.fields("C1").value)
            dC2Out = IIf(IsNull(rsData.fields("C2").value), 0, rsData.fields("C2").value)
            dC3Out = IIf(IsNull(rsData.fields("C3").value), 0, rsData.fields("C3").value)
            diC4Out = IIf(IsNull(rsData.fields("iC4").value), 0, rsData.fields("iC4").value)
            dnC4Out = IIf(IsNull(rsData.fields("nC4").value), 0, rsData.fields("nC4").value)
            diC5Out = IIf(IsNull(rsData.fields("iC5").value), 0, rsData.fields("iC5").value)
            dnC5Out = IIf(IsNull(rsData.fields("nC5").value), 0, rsData.fields("nC5").value)
            
            dC1Net = IIf(IsNull(rsData.fields("C1Net").value), 0, rsData.fields("C1Net").value)
            dC2Net = IIf(IsNull(rsData.fields("C2Net").value), 0, rsData.fields("C2Net").value)
            dC3Net = IIf(IsNull(rsData.fields("C3Net").value), 0, rsData.fields("C3Net").value)
            diC4Net = IIf(IsNull(rsData.fields("iC4Net").value), 0, rsData.fields("iC4Net").value)
            dnC4Net = IIf(IsNull(rsData.fields("nC4Net").value), 0, rsData.fields("nC4Net").value)
            diC5Net = IIf(IsNull(rsData.fields("iC5Net").value), 0, rsData.fields("iC5Net").value)
            dnC5Net = IIf(IsNull(rsData.fields("nC5Net").value), 0, rsData.fields("nC5Net").value)
        
            dCO2 = IIf(IsNull(rsData.fields("CO2").value), 0, rsData.fields("CO2").value)
            dH2S = IIf(IsNull(rsData.fields("H2S").value), 0, rsData.fields("H2S").value)
            
            dHe = IIf(IsNull(rsData.fields("He").value), 0, rsData.fields("He").value)
            dH2 = IIf(IsNull(rsData.fields("H2").value), 0, rsData.fields("H2").value)
            dArgon = IIf(IsNull(rsData.fields("Argon").value), 0, rsData.fields("Argon").value)
            dO2 = IIf(IsNull(rsData.fields("O2").value), 0, rsData.fields("O2").value)
            dN2 = IIf(IsNull(rsData.fields("N2").value), 0, rsData.fields("N2").value)
            
        
            dCtot = dC1Out + dC2Out + dC3Out + diC4Out + dnC4Out + diC5Out + dnC5Out
            dC1gab = dC1Out
            dC2gab = dC2Out
            dC3gab = dC3Out
            dC4gab = diC4Out + dnC4Out
            dC5gab = diC5Out + dnC5Out
            If dN2 > 0 And Not IsNull(dN2) Then
               dO2N2gab = dO2 / dN2
            Else
               dO2N2gab = 0
            End If
            
            
'            dC4tot = diC4In + dnC4In + diC4Out + dnC4Out + diC4Net + dnC4Net
'            dC5tot = diC5In + dnC5In + diC5Out + dnC5Out + diC5Net + dnC5Net
            
'            If rsData.Fields("LagDepthMD").Value = 6500 Then
'                Stop
'            End If
            xGasData.value(iLoop - 1, 0) = rsData.fields("LagDepthMD").value
            xGasData.value(iLoop - 1, 1) = rsData.fields("TotalGasIn").value
            xGasData.value(iLoop - 1, 2) = dC1In
            xGasData.value(iLoop - 1, 3) = dC2In
            xGasData.value(iLoop - 1, 4) = dC3In
            xGasData.value(iLoop - 1, 5) = diC4In
            xGasData.value(iLoop - 1, 6) = dnC4In
            xGasData.value(iLoop - 1, 7) = diC5In
            xGasData.value(iLoop - 1, 8) = dnC5In
            
            xGasData.value(iLoop - 1, 9) = rsData.fields("TotalGas").value
            xGasData.value(iLoop - 1, 10) = dC1Out
            xGasData.value(iLoop - 1, 11) = dC2Out
            xGasData.value(iLoop - 1, 12) = dC3Out
            xGasData.value(iLoop - 1, 13) = diC4Out
            xGasData.value(iLoop - 1, 14) = dnC4Out
            xGasData.value(iLoop - 1, 15) = diC5Out
            xGasData.value(iLoop - 1, 16) = dnC5Out
            
            xGasData.value(iLoop - 1, 17) = rsData.fields("TotalGasNet").value
            xGasData.value(iLoop - 1, 18) = dC1Net
            xGasData.value(iLoop - 1, 19) = dC2Net
            xGasData.value(iLoop - 1, 20) = dC3Net
            xGasData.value(iLoop - 1, 21) = diC4Net
            xGasData.value(iLoop - 1, 22) = dnC4Net
            xGasData.value(iLoop - 1, 23) = diC5Net
            xGasData.value(iLoop - 1, 24) = dnC5Net
            
            If Not dCtot = 0 Then
                xGasData.value(iLoop - 1, 25) = Format(100 * dC1gab / dCtot, "0.00")
                xGasData.value(iLoop - 1, 26) = Format(100 * dC2gab / dCtot, "0.00")
                xGasData.value(iLoop - 1, 27) = Format(100 * dC3gab / dCtot, "0.00")
                xGasData.value(iLoop - 1, 28) = Format(100 * dC4gab / dCtot, "0.00")
                xGasData.value(iLoop - 1, 29) = Format(100 * dC5gab / dCtot, "0.00")
                'Wetness Calculation
                xGasData.value(iLoop - 1, 30) = Format(100 * (dC2gab + dC3gab + dC4gab + dC5gab) / dCtot, "0.00")
                'Balance Calculation
                If (dC3gab + dC4gab + dC5gab) > 0 Then
                    xGasData.value(iLoop - 1, 31) = Format(((dC1gab + dC2gab) / (dC3gab + dC4gab + dC5gab)), "0.00")
                Else
                    xGasData.value(iLoop - 1, 31) = Null
                End If
                'Character Calculation
                If dC3gab > 0 Then
                    xGasData.value(iLoop - 1, 32) = Format((dC4gab + dC5gab) / dC3gab, "0.00")
                Else
                    xGasData.value(iLoop - 1, 32) = Null
                End If
                
                
                'xGasData.Value(iLoop - 1, 9) = rsData.Fields("C6").Value
           Else
'                xGasData.value(iLoop - 1, 9) = Null
'                xGasData.value(iLoop - 1, 10) = Null
'                xGasData.value(iLoop - 1, 11) = Null
'                xGasData.value(iLoop - 1, 12) = Null
'                xGasData.value(iLoop - 1, 13) = Null
'                xGasData.value(iLoop - 1, 14) = Null
'                xGasData.value(iLoop - 1, 15) = Null
'                xGasData.value(iLoop - 1, 16) = Null
'
'                xGasData.value(iLoop - 1, 17) = Null
'                xGasData.value(iLoop - 1, 18) = Null
'                xGasData.value(iLoop - 1, 19) = Null
'                xGasData.value(iLoop - 1, 20) = Null
'                xGasData.value(iLoop - 1, 21) = Null
'                xGasData.value(iLoop - 1, 22) = Null
'                xGasData.value(iLoop - 1, 23) = Null
'                xGasData.value(iLoop - 1, 24) = Null
'
'                xGasData.value(iLoop - 1, 25) = Null
'                xGasData.value(iLoop - 1, 26) = Null
'                xGasData.value(iLoop - 1, 27) = Null
'                xGasData.value(iLoop - 1, 28) = Null
'                xGasData.value(iLoop - 1, 29) = Null
'                xGasData.value(iLoop - 1, 30) = Null
'                xGasData.value(iLoop - 1, 31) = Null
'                xGasData.value(iLoop - 1, 32) = Null
           End If
           
           xGasData.value(iLoop - 1, 33) = dCO2
           xGasData.value(iLoop - 1, 34) = dH2S
           
           xGasData.value(iLoop - 1, 35) = dHe
           xGasData.value(iLoop - 1, 36) = dH2
           xGasData.value(iLoop - 1, 37) = dArgon
           xGasData.value(iLoop - 1, 38) = dN2
           xGasData.value(iLoop - 1, 39) = dO2
           xGasData.value(iLoop - 1, 40) = Format(dO2N2gab, "0.00")
           
            
           rsData.MoveNext
           dCtot = 0
           dC1gab = 0
           dC2gab = 0
           dC3gab = 0
           dC4gab = 0
           dC5gab = 0
           
           dO2N2gab = 0
'           dC4tot = 0
'           dC5tot = 0
        Next
        
        'Now Convert the XArrayDB Data to the required output Unit.
         For lCol = 0 To MaxCol - 1
            sFmt = "0"
            sFld = ""
            
            Select Case lCol
               Case 0
                  sFld = "LagDepthMD"
                  sFmt = "0.0"
               Case 1
                  sFld = "TotalGasIn"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.000"
                  Else
                     sFmt = "0.0"
                  End If
               Case 2
                  sFld = "C1In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 3
                  sFld = "C2In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 4
                  sFld = "C3In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 5
                  sFld = "iC4In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 6
                  sFld = "nC4In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 7
                  sFld = "iC5In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 8
                  sFld = "nC5In"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
                  
               Case 9
                  sFld = "TotalGas"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.000"
                  Else
                     sFmt = "0.0"
                  End If
               Case 10
                  sFld = "C1"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 11
                  sFld = "C2"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 12
                  sFld = "C3"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 13
                  sFld = "iC4"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 14
                  sFld = "nC4"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 15
                  sFld = "iC5"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 16
                  sFld = "nC5"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
               Case 17
                  sFld = "TotalGasNet"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.000"
                  Else
                     sFmt = "0.0"
                  End If
               Case 18
                  sFld = "C1Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 19
                  sFld = "C2Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 20
                  sFld = "C3Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 21
                  sFld = "iC4Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 22
                  sFld = "nC4Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 23
                  sFld = "iC5Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
               Case 24
                  sFld = "nC5Net"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                     
                  
               Case 33, 34
                  If lCol = 33 Then sFld = "CO2" Else sFld = "H2S"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
               Case 35
                  sFld = "He"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
               Case 36
                  sFld = "H2"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
               Case 37
                  sFld = "Argon"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
               Case 38, 40
                  sFld = "O2"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
               Case 39
                  sFld = "N2"
                  sLabel = cu.Label("tblMLGasData", sFld)
                  If sLabel = "%" Or (sLabel = "volpercent") Then
                     sFmt = "0.0000"
                  Else
                     sFmt = "0"
                  End If
                  
'                Case 9
'                    sFld = "C6"
'                    sFmt = "0"
            End Select
            
            If sFld <> "" Then
                For iLoop = 0 To MaxRow - 1
                    xGasData.value(iLoop, lCol) = Format(cu.getX("tblMLGasData", sFld, xGasData.value(iLoop, lCol)), sFmt)
                Next
            End If
        Next
    End If
    
   tdbgGasAsciiData.Array = xGasData
   tdbgGasAsciiData.ReBind
   
    
    
'    If MaxRow > 0 Then
'        If RecordId <> "" Then
'            rsData.MoveFirst
'            rsData.Find "MLDAuto = " & SqlChar(RecordId)
'            If rsData.EOF Then rsData.MoveLast
'
'        Else
'            rsData.MoveLast
'        End If
'        tdbgDrillingData.Bookmark = MakeBookmark(rsData.AbsolutePosition)
'    End If
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".GetGasData"
  Resume Next 'exit_sub
End Sub

