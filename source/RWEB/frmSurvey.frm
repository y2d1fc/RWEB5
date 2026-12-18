VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSurvey 
   Caption         =   "Survey"
   ClientHeight    =   9810
   ClientLeft      =   4170
   ClientTop       =   1650
   ClientWidth     =   11175
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   2
   Icon            =   "frmSurvey.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9810
   ScaleWidth      =   11175
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.Toolbar tbrSurvey 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   61
      Top             =   0
      Width           =   11175
      _ExtentX        =   19711
      _ExtentY        =   741
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Appearance      =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   32
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnNewSurvey"
            Object.ToolTipText     =   "New Survey"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnCopySurvey"
            Object.ToolTipText     =   "Copy Survey"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDeleteSurvey"
            Object.ToolTipText     =   "Delete Survey"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnImportSurvey"
            Object.ToolTipText     =   "Import Survey Data"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnExportToExcel"
            Object.ToolTipText     =   "Export Survey Data"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnInsertPoint"
            Object.ToolTipText     =   "Insert Point"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDeletePoint"
            Object.ToolTipText     =   "Delete Point"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Object.Visible         =   0   'False
            Key             =   "btnCalcPoint"
            Object.ToolTipText     =   "Calculate Survey Point"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnCalcAllPoints"
            Object.ToolTipText     =   "Calculate All Points"
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnInterpolatePoint"
            Object.ToolTipText     =   "Interpolate Point"
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPlot"
            Object.ToolTipText     =   "Survey Plot"
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnProperties"
            Object.ToolTipText     =   "Properties"
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnExtrapolate"
            Object.ToolTipText     =   "Extrapolate Point"
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnEdit"
            Object.ToolTipText     =   "Enable changes in the Survey Data"
            Style           =   2
            Value           =   1
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnBrowse"
            Object.ToolTipText     =   "View the Survey Data allowing multiple row selection"
            Style           =   2
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button21 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPrint"
            Object.ToolTipText     =   "Report Printing"
         EndProperty
         BeginProperty Button22 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button23 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnGlobalUpdate"
            Object.ToolTipText     =   "Global Updates"
         EndProperty
         BeginProperty Button24 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button25 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnLessons"
            Object.ToolTipText     =   "Lessons Learnt"
         EndProperty
         BeginProperty Button26 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDocLinking"
            Object.ToolTipText     =   "Document Linking"
         EndProperty
         BeginProperty Button27 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnDiscuss"
            Object.ToolTipText     =   "Discussions"
         EndProperty
         BeginProperty Button28 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button29 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnCopy"
            Object.ToolTipText     =   "Copy to clipboard"
         EndProperty
         BeginProperty Button30 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPaste"
            Object.ToolTipText     =   "Paste from clipboard"
         EndProperty
         BeginProperty Button31 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPlaceSpacer"
            Style           =   4
            Object.Width           =   100
         EndProperty
         BeginProperty Button32 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnPlaceProgress"
            Style           =   4
         EndProperty
      EndProperty
      BorderStyle     =   1
      Begin MSComctlLib.ProgressBar pgrSurveyProgress 
         Height          =   315
         Left            =   10500
         TabIndex        =   62
         Top             =   30
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   1
         Enabled         =   0   'False
         Scrolling       =   1
      End
   End
   Begin VB.CommandButton cmdInterpolate 
      Caption         =   "Interpolate"
      Height          =   375
      Left            =   7260
      TabIndex        =   60
      Top             =   7920
      Width           =   1275
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export"
      Height          =   375
      Left            =   9495
      TabIndex        =   59
      Top             =   7905
      Width           =   1275
   End
   Begin VB.CommandButton cmdCalculateAll 
      Caption         =   "Re-Calculate Survey"
      Height          =   375
      Left            =   5460
      TabIndex        =   58
      Top             =   7890
      Width           =   1635
   End
   Begin VB.CommandButton cmdInsertPoint 
      Caption         =   "Insert Point"
      Height          =   375
      Left            =   3690
      TabIndex        =   57
      Top             =   7890
      Width           =   1635
   End
   Begin VB.CommandButton cmdCalcPoint 
      Caption         =   "Calculate Point"
      Height          =   375
      Left            =   1920
      TabIndex        =   56
      Top             =   7890
      Width           =   1635
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   11550
      TabIndex        =   40
      Top             =   7890
      Width           =   1275
   End
   Begin VB.CommandButton cmdImportSurvey 
      Caption         =   "Import Survey Data"
      Height          =   375
      Left            =   90
      TabIndex        =   39
      Top             =   7890
      Width           =   1635
   End
   Begin VB.Frame fraSurveyData 
      Caption         =   "Survey Data"
      Height          =   4395
      Left            =   90
      TabIndex        =   38
      Top             =   3390
      Width           =   12735
      Begin TrueDBGrid80.TDBGrid dbgSurveyData 
         Height          =   4035
         Left            =   120
         TabIndex        =   55
         Top             =   240
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   7117
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Measured Depth (x)"
         Columns(0).DataField=   ""
         Columns(0).ConvertEmptyCell=   1
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Inclination (x)"
         Columns(1).DataField=   ""
         Columns(1).ConvertEmptyCell=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Azimuth (x)"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "TVDRT (x)"
         Columns(3).DataField=   ""
         Columns(3).DataWidth=   23
         Columns(3).ConvertEmptyCell=   1
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "TVDSS (x)"
         Columns(4).DataField=   ""
         Columns(4).DataWidth=   23
         Columns(4).ConvertEmptyCell=   1
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "NS (x)"
         Columns(5).DataField=   ""
         Columns(5).DataWidth=   23
         Columns(5).ConvertEmptyCell=   1
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "EW (x)"
         Columns(6).DataField=   ""
         Columns(6).DataWidth=   23
         Columns(6).ConvertEmptyCell=   1
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Build Rate (x)"
         Columns(7).DataField=   ""
         Columns(7).DataWidth=   255
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Walk Rate (x)"
         Columns(8).DataField=   ""
         Columns(8).DataWidth=   19
         Columns(8).ConvertEmptyCell=   1
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Northing (x)"
         Columns(9).DataField=   ""
         Columns(9).DataWidth=   23
         Columns(9).ConvertEmptyCell=   1
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Easting (x)"
         Columns(10).DataField=   ""
         Columns(10).DataWidth=   23
         Columns(10).ConvertEmptyCell=   1
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "DLS (x)"
         Columns(11).DataField=   ""
         Columns(11).DataWidth=   19
         Columns(11).ConvertEmptyCell=   1
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Vertical Section (x)"
         Columns(12).DataField=   ""
         Columns(12).DataWidth=   255
         Columns(12).ConvertEmptyCell=   1
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Station No."
         Columns(13).DataField=   ""
         Columns(13).DataWidth=   10
         Columns(13).ConvertEmptyCell=   1
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Comments"
         Columns(14).DataField=   ""
         Columns(14).DataWidth=   100
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Point Type"
         Columns(15).DataField=   ""
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Entry Type"
         Columns(16).DataField=   ""
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "Latitude"
         Columns(17).DataField=   ""
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Longitude"
         Columns(18).DataField=   ""
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   17
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "Survey Type"
         Columns(19).DataField=   ""
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(20)._VlistStyle=   4
         Columns(20)._MaxComboItems=   5
         Columns(20).Caption=   "Calculated"
         Columns(20).DataField=   ""
         Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   21
         Splits(0)._UserFlags=   0
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).ScrollBars=   3
         Splits(0).AllowColSelect=   0   'False
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=21"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1773"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1693"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=131586"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=2"
         Splits(0)._ColumnProps(6)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1535"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1455"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=131586"
         Splits(0)._ColumnProps(11)=   "Column(1).Order=3"
         Splits(0)._ColumnProps(12)=   "Column(1)._AlignLeft=0"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1402"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1323"
         Splits(0)._ColumnProps(16)=   "Column(2)._ColStyle=131586"
         Splits(0)._ColumnProps(17)=   "Column(2).Order=4"
         Splits(0)._ColumnProps(18)=   "Column(3).Width=1640"
         Splits(0)._ColumnProps(19)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(3)._WidthInPix=1561"
         Splits(0)._ColumnProps(21)=   "Column(3)._ColStyle=131586"
         Splits(0)._ColumnProps(22)=   "Column(3).Order=5"
         Splits(0)._ColumnProps(23)=   "Column(3)._AlignLeft=0"
         Splits(0)._ColumnProps(24)=   "Column(4).Width=1561"
         Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=1482"
         Splits(0)._ColumnProps(27)=   "Column(4)._ColStyle=131586"
         Splits(0)._ColumnProps(28)=   "Column(4).Order=6"
         Splits(0)._ColumnProps(29)=   "Column(4)._AlignLeft=0"
         Splits(0)._ColumnProps(30)=   "Column(5).Width=1376"
         Splits(0)._ColumnProps(31)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(32)=   "Column(5)._WidthInPix=1296"
         Splits(0)._ColumnProps(33)=   "Column(5)._ColStyle=131586"
         Splits(0)._ColumnProps(34)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(35)=   "Column(5).Order=7"
         Splits(0)._ColumnProps(36)=   "Column(5)._AlignLeft=0"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=1349"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=1270"
         Splits(0)._ColumnProps(40)=   "Column(6)._ColStyle=131586"
         Splits(0)._ColumnProps(41)=   "Column(6).Order=8"
         Splits(0)._ColumnProps(42)=   "Column(6)._AlignLeft=0"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=1535"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=1455"
         Splits(0)._ColumnProps(46)=   "Column(7)._ColStyle=131586"
         Splits(0)._ColumnProps(47)=   "Column(7).Order=10"
         Splits(0)._ColumnProps(48)=   "Column(8).Width=1693"
         Splits(0)._ColumnProps(49)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(8)._WidthInPix=1614"
         Splits(0)._ColumnProps(51)=   "Column(8)._ColStyle=131586"
         Splits(0)._ColumnProps(52)=   "Column(8).Order=11"
         Splits(0)._ColumnProps(53)=   "Column(8)._AlignLeft=0"
         Splits(0)._ColumnProps(54)=   "Column(9).Width=1879"
         Splits(0)._ColumnProps(55)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(56)=   "Column(9)._WidthInPix=1799"
         Splits(0)._ColumnProps(57)=   "Column(9)._ColStyle=131586"
         Splits(0)._ColumnProps(58)=   "Column(9).Order=13"
         Splits(0)._ColumnProps(59)=   "Column(9)._AlignLeft=0"
         Splits(0)._ColumnProps(60)=   "Column(10).Width=1905"
         Splits(0)._ColumnProps(61)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(62)=   "Column(10)._WidthInPix=1826"
         Splits(0)._ColumnProps(63)=   "Column(10)._ColStyle=131586"
         Splits(0)._ColumnProps(64)=   "Column(10).Order=14"
         Splits(0)._ColumnProps(65)=   "Column(10)._AlignLeft=0"
         Splits(0)._ColumnProps(66)=   "Column(11).Width=1640"
         Splits(0)._ColumnProps(67)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(68)=   "Column(11)._WidthInPix=1561"
         Splits(0)._ColumnProps(69)=   "Column(11)._ColStyle=131586"
         Splits(0)._ColumnProps(70)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(71)=   "Column(11)._AlignLeft=0"
         Splits(0)._ColumnProps(72)=   "Column(12).Width=1588"
         Splits(0)._ColumnProps(73)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(74)=   "Column(12)._WidthInPix=1508"
         Splits(0)._ColumnProps(75)=   "Column(12)._ColStyle=131586"
         Splits(0)._ColumnProps(76)=   "Column(12).Order=9"
         Splits(0)._ColumnProps(77)=   "Column(13).Width=1032"
         Splits(0)._ColumnProps(78)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(79)=   "Column(13)._WidthInPix=953"
         Splits(0)._ColumnProps(80)=   "Column(13)._ColStyle=131585"
         Splits(0)._ColumnProps(81)=   "Column(13).Order=1"
         Splits(0)._ColumnProps(82)=   "Column(13)._AlignLeft=0"
         Splits(0)._ColumnProps(83)=   "Column(14).Width=2725"
         Splits(0)._ColumnProps(84)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(85)=   "Column(14)._WidthInPix=2646"
         Splits(0)._ColumnProps(86)=   "Column(14)._ColStyle=131584"
         Splits(0)._ColumnProps(87)=   "Column(14).Order=17"
         Splits(0)._ColumnProps(88)=   "Column(15).Width=1879"
         Splits(0)._ColumnProps(89)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(90)=   "Column(15)._WidthInPix=1799"
         Splits(0)._ColumnProps(91)=   "Column(15)._ColStyle=131585"
         Splits(0)._ColumnProps(92)=   "Column(15).Order=18"
         Splits(0)._ColumnProps(93)=   "Column(16).Width=1693"
         Splits(0)._ColumnProps(94)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(95)=   "Column(16)._WidthInPix=1614"
         Splits(0)._ColumnProps(96)=   "Column(16)._ColStyle=131585"
         Splits(0)._ColumnProps(97)=   "Column(16).Order=19"
         Splits(0)._ColumnProps(98)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(99)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(100)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(101)=   "Column(17)._ColStyle=131585"
         Splits(0)._ColumnProps(102)=   "Column(17).Order=15"
         Splits(0)._ColumnProps(103)=   "Column(18).Width=2725"
         Splits(0)._ColumnProps(104)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(105)=   "Column(18)._WidthInPix=2646"
         Splits(0)._ColumnProps(106)=   "Column(18)._ColStyle=131585"
         Splits(0)._ColumnProps(107)=   "Column(18).Order=16"
         Splits(0)._ColumnProps(108)=   "Column(19).Width=2725"
         Splits(0)._ColumnProps(109)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(110)=   "Column(19)._WidthInPix=2646"
         Splits(0)._ColumnProps(111)=   "Column(19)._ColStyle=131585"
         Splits(0)._ColumnProps(112)=   "Column(19).Button=1"
         Splits(0)._ColumnProps(113)=   "Column(19).Order=20"
         Splits(0)._ColumnProps(114)=   "Column(20).Width=1455"
         Splits(0)._ColumnProps(115)=   "Column(20).DividerColor=0"
         Splits(0)._ColumnProps(116)=   "Column(20)._WidthInPix=1376"
         Splits(0)._ColumnProps(117)=   "Column(20)._ColStyle=131585"
         Splits(0)._ColumnProps(118)=   "Column(20).Order=21"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
         TabAcrossSplits =   -1  'True
         TabAction       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   0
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1,.namedParent=29"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=281,.parent=2,.namedParent=283"
         _StyleDefs(21)  =   "FilterBarStyle:id=284,.parent=1,.namedParent=286"
         _StyleDefs(22)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=12,.parent=2,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(25)  =   ":id=12,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(26)  =   ":id=12,.fontname=Tahoma"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=282,.parent=281"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=285,.parent=284"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=52,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13,.alignment=2"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=56,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=53,.parent=12,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=54,.parent=13,.alignment=2"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=55,.parent=15"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=60,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=57,.parent=12,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=58,.parent=13,.alignment=2"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=59,.parent=15"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=64,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=61,.parent=12,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=62,.parent=13,.alignment=2"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=63,.parent=15"
         _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=68,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=65,.parent=12,.alignment=2"
         _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=66,.parent=13,.alignment=2"
         _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=67,.parent=15"
         _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=72,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=69,.parent=12,.alignment=2"
         _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=70,.parent=13,.alignment=2"
         _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=71,.parent=15"
         _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=76,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=73,.parent=12,.alignment=2"
         _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=74,.parent=13,.alignment=2"
         _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=75,.parent=15"
         _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=80,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=77,.parent=12,.alignment=2"
         _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=78,.parent=13,.alignment=2"
         _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=79,.parent=15"
         _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=84,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=81,.parent=12,.alignment=2"
         _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=82,.parent=13,.alignment=2"
         _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=83,.parent=15"
         _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=88,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=85,.parent=12,.alignment=2"
         _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=86,.parent=13,.alignment=2"
         _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=87,.parent=15"
         _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=92,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=89,.parent=12,.alignment=2"
         _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=90,.parent=13,.alignment=2"
         _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=91,.parent=15"
         _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=96,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=93,.parent=12,.alignment=2"
         _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=94,.parent=13,.alignment=2"
         _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=95,.parent=15"
         _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=100,.parent=11,.alignment=1,.locked=0"
         _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=97,.parent=12,.alignment=2"
         _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=98,.parent=13,.alignment=2"
         _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=99,.parent=15"
         _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=104,.parent=11,.alignment=2,.locked=0"
         _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=101,.parent=12,.alignment=2"
         _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=102,.parent=13,.alignment=2"
         _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=103,.parent=15"
         _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=256,.parent=11,.alignment=0,.locked=0"
         _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=253,.parent=12,.alignment=2"
         _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=254,.parent=13,.alignment=2"
         _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=255,.parent=15"
         _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=260,.parent=11"
         _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=257,.parent=12"
         _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=258,.parent=13"
         _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=259,.parent=15"
         _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=264,.parent=11"
         _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=261,.parent=12"
         _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=262,.parent=13"
         _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=263,.parent=15"
         _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=268,.parent=11"
         _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=265,.parent=12"
         _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=266,.parent=13"
         _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=267,.parent=15"
         _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=272,.parent=11"
         _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=269,.parent=12"
         _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=270,.parent=13"
         _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=271,.parent=15"
         _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=276,.parent=11"
         _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=273,.parent=12"
         _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=274,.parent=13"
         _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=275,.parent=15"
         _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=280,.parent=11"
         _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=277,.parent=12"
         _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=278,.parent=13"
         _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=279,.parent=15"
         _StyleDefs(120) =   "Named:id=29:Normal"
         _StyleDefs(121) =   ":id=29,.parent=0,.alignment=2,.bold=0,.fontsize=825,.italic=0,.underline=0"
         _StyleDefs(122) =   ":id=29,.strikethrough=0,.charset=0"
         _StyleDefs(123) =   ":id=29,.fontname=Tahoma"
         _StyleDefs(124) =   "Named:id=30:Heading"
         _StyleDefs(125) =   ":id=30,.parent=29,.alignment=2,.valignment=2,.bgcolor=&H8000000F&"
         _StyleDefs(126) =   ":id=30,.fgcolor=&H80000012&,.wraptext=-1"
         _StyleDefs(127) =   "Named:id=31:Footing"
         _StyleDefs(128) =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(129) =   "Named:id=32:Selected"
         _StyleDefs(130) =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(131) =   "Named:id=33:Caption"
         _StyleDefs(132) =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(133) =   "Named:id=34:HighlightRow"
         _StyleDefs(134) =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(135) =   "Named:id=35:EvenRow"
         _StyleDefs(136) =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(137) =   "Named:id=36:OddRow"
         _StyleDefs(138) =   ":id=36,.parent=29"
         _StyleDefs(139) =   "Named:id=283:RecordSelector"
         _StyleDefs(140) =   ":id=283,.parent=30"
         _StyleDefs(141) =   "Named:id=286:FilterBar"
         _StyleDefs(142) =   ":id=286,.parent=29"
      End
   End
   Begin VB.Frame fraSurveyHeader 
      Caption         =   "Survey"
      Height          =   2565
      Left            =   3300
      TabIndex        =   4
      Top             =   330
      Width           =   9675
      Begin VB.TextBox txtSurvey 
         Height          =   825
         Index           =   2
         Left            =   1380
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   37
         Top             =   1710
         Width           =   8205
      End
      Begin TrueDBGrid80.TDBGrid dbSurveyType 
         Height          =   315
         Left            =   1380
         TabIndex        =   15
         Top             =   1410
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   17
         Columns(0)._MaxComboItems=   10
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).AllowSizing=   -1  'True
         Splits(0).Size  =   463
         Splits(0).RecordSelectorWidth=   953
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
         Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
         Splits(0)._ColumnProps(7)=   "Column(0).DropDownList=1"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         TabAcrossSplits =   -1  'True
         TabAction       =   1
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
         _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=315,.parent=2,.namedParent=317"
         _StyleDefs(21)  =   "FilterBarStyle:id=318,.parent=1,.namedParent=324"
         _StyleDefs(22)  =   "Splits(0).Style:id=21,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=23,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=25,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=316,.parent=315"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=323,.parent=318"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0"
         _StyleDefs(40)  =   "Named:id=30:Heading"
         _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=30,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=31:Footing"
         _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=32:Selected"
         _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=33:Caption"
         _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(49)  =   "Named:id=34:HighlightRow"
         _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(51)  =   "Named:id=35:EvenRow"
         _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=36:OddRow"
         _StyleDefs(54)  =   ":id=36,.parent=29"
         _StyleDefs(55)  =   "Named:id=317:RecordSelector"
         _StyleDefs(56)  =   ":id=317,.parent=30"
         _StyleDefs(57)  =   "Named:id=324:FilterBar"
         _StyleDefs(58)  =   ":id=324,.parent=29"
      End
      Begin VB.TextBox txtSurvey 
         BackColor       =   &H00C0FFC0&
         Height          =   315
         Index           =   12
         Left            =   5160
         TabIndex        =   25
         Top             =   1410
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Index           =   5
         Left            =   8340
         TabIndex        =   35
         Top             =   1410
         Width           =   1245
      End
      Begin TrueDBGrid80.TDBGrid dbContractorName 
         Height          =   315
         Left            =   1380
         TabIndex        =   13
         Top             =   1110
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   17
         Columns(0)._MaxComboItems=   10
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).AllowSizing=   -1  'True
         Splits(0).Size  =   463
         Splits(0).RecordSelectorWidth=   953
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
         Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
         Splits(0)._ColumnProps(7)=   "Column(0).DropDownList=1"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         TabAcrossSplits =   -1  'True
         TabAction       =   1
         MultipleLines   =   0
         CellTips        =   1
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
         _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=315,.parent=2,.namedParent=317"
         _StyleDefs(21)  =   "FilterBarStyle:id=318,.parent=1,.namedParent=324"
         _StyleDefs(22)  =   "Splits(0).Style:id=21,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=23,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=25,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=316,.parent=315"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=323,.parent=318"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0"
         _StyleDefs(40)  =   "Named:id=30:Heading"
         _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=30,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=31:Footing"
         _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=32:Selected"
         _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=33:Caption"
         _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(49)  =   "Named:id=34:HighlightRow"
         _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(51)  =   "Named:id=35:EvenRow"
         _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=36:OddRow"
         _StyleDefs(54)  =   ":id=36,.parent=29"
         _StyleDefs(55)  =   "Named:id=317:RecordSelector"
         _StyleDefs(56)  =   ":id=317,.parent=30"
         _StyleDefs(57)  =   "Named:id=324:FilterBar"
         _StyleDefs(58)  =   ":id=324,.parent=29"
      End
      Begin VB.ComboBox cboNorthRef 
         Height          =   315
         Left            =   5160
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1110
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   11
         Left            =   5160
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   810
         Width           =   1245
      End
      Begin MSComCtl2.DTPicker dtpSurveyDate 
         Height          =   315
         Left            =   1380
         TabIndex        =   11
         Top             =   810
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd-MMM-yyyy"
         Format          =   67895299
         CurrentDate     =   37952
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   1
         Left            =   1380
         TabIndex        =   9
         Top             =   510
         Width           =   1785
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   15
         Left            =   5160
         TabIndex        =   19
         Top             =   510
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   14
         Left            =   5160
         TabIndex        =   17
         Top             =   210
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Enabled         =   0   'False
         Height          =   315
         Index           =   13
         Left            =   5130
         TabIndex        =   42
         Top             =   2220
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   10
         Left            =   8340
         TabIndex        =   33
         Top             =   1110
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   9
         Left            =   8340
         TabIndex        =   31
         Top             =   810
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   8
         Left            =   8340
         TabIndex        =   29
         Top             =   510
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   7
         Left            =   8340
         TabIndex        =   27
         Top             =   210
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   0
         Left            =   1380
         TabIndex        =   7
         Top             =   210
         Width           =   1785
      End
      Begin VB.CheckBox chkDefinitive 
         Alignment       =   1  'Right Justify
         Caption         =   "Definitive Survey"
         Height          =   315
         Left            =   1350
         TabIndex        =   5
         Top             =   -45
         Width           =   1545
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   16
         Left            =   8340
         TabIndex        =   44
         Top             =   1470
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   17
         Left            =   8340
         TabIndex        =   46
         Top             =   1650
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   18
         Left            =   8340
         TabIndex        =   48
         Top             =   1830
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   19
         Left            =   8340
         TabIndex        =   50
         Top             =   2010
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   20
         Left            =   8340
         TabIndex        =   52
         Top             =   2190
         Width           =   1245
      End
      Begin VB.TextBox txtSurvey 
         Height          =   315
         Index           =   21
         Left            =   8340
         TabIndex        =   54
         Top             =   2340
         Width           =   1245
      End
      Begin VB.Label Label7 
         Caption         =   "Survey Type"
         Height          =   255
         Left            =   60
         TabIndex        =   14
         Top             =   1470
         Width           =   1305
      End
      Begin VB.Label Label23 
         Caption         =   "Comments"
         Height          =   255
         Left            =   60
         TabIndex        =   36
         Top             =   1740
         Width           =   1305
      End
      Begin VB.Label Label3 
         Caption         =   "Job Number"
         Height          =   255
         Left            =   60
         TabIndex        =   8
         Top             =   570
         Width           =   1305
      End
      Begin VB.Label Label14 
         Caption         =   "Survey Conf Factor"
         Enabled         =   0   'False
         Height          =   255
         Left            =   3300
         TabIndex        =   41
         Top             =   2280
         Visible         =   0   'False
         Width           =   1965
      End
      Begin VB.Label Label13 
         Caption         =   "Survey Calc Method"
         Height          =   255
         Left            =   3300
         TabIndex        =   24
         Top             =   1470
         Width           =   1965
      End
      Begin VB.Label Label11 
         Caption         =   "Btm Depth TVDRT (x)"
         Height          =   255
         Left            =   6510
         TabIndex        =   32
         Top             =   1170
         Width           =   1965
      End
      Begin VB.Label Label10 
         Caption         =   "Top Depth TVDRT (x)"
         Height          =   255
         Left            =   6510
         TabIndex        =   30
         Top             =   870
         Width           =   1965
      End
      Begin VB.Label Label9 
         Caption         =   "Btm Depth MDRT (x)"
         Height          =   255
         Left            =   6510
         TabIndex        =   28
         Top             =   570
         Width           =   1965
      End
      Begin VB.Label Label8 
         Caption         =   "Top Depth MDRT (x)"
         Height          =   255
         Left            =   6510
         TabIndex        =   26
         Top             =   270
         Width           =   1965
      End
      Begin VB.Label Label6 
         Caption         =   "Dogleg Method"
         Height          =   255
         Left            =   6510
         TabIndex        =   34
         Top             =   1470
         Width           =   1305
      End
      Begin VB.Label Label5 
         Caption         =   "North Reference"
         Height          =   255
         Left            =   3300
         TabIndex        =   22
         Top             =   1170
         Width           =   1305
      End
      Begin VB.Label Label4 
         Caption         =   "Service Company"
         Height          =   255
         Left            =   60
         TabIndex        =   12
         Top             =   1170
         Width           =   1305
      End
      Begin VB.Label Label2 
         Caption         =   "Survey Date"
         Height          =   255
         Left            =   60
         TabIndex        =   10
         Top             =   870
         Width           =   1305
      End
      Begin VB.Label Label1 
         Caption         =   "Survey Name"
         Height          =   255
         Left            =   60
         TabIndex        =   6
         Top             =   270
         Width           =   1305
      End
      Begin VB.Label Label12 
         Caption         =   "CL for Dogleg (x)"
         Height          =   255
         Left            =   3300
         TabIndex        =   20
         Top             =   870
         Width           =   1965
      End
      Begin VB.Label Label16 
         Caption         =   "Vertical Section Az (x)"
         Height          =   255
         Left            =   3300
         TabIndex        =   18
         Top             =   570
         Width           =   1965
      End
      Begin VB.Label Label15 
         Caption         =   "Magnetic Declination (x)"
         Height          =   255
         Left            =   3300
         TabIndex        =   16
         Top             =   270
         Width           =   1965
      End
      Begin VB.Label Label22 
         Caption         =   "Tie In X Offset"
         Height          =   255
         Left            =   6480
         TabIndex        =   53
         Top             =   2400
         Width           =   1965
      End
      Begin VB.Label Label21 
         Caption         =   "Tie In Y Offset"
         Height          =   255
         Left            =   6480
         TabIndex        =   51
         Top             =   2250
         Width           =   1965
      End
      Begin VB.Label Label20 
         Caption         =   "Tie In TVDRT (x)"
         Height          =   255
         Left            =   6480
         TabIndex        =   49
         Top             =   2070
         Width           =   1965
      End
      Begin VB.Label Label19 
         Caption         =   "Tie In Az (x)"
         Height          =   165
         Left            =   6480
         TabIndex        =   47
         Top             =   1890
         Width           =   1965
      End
      Begin VB.Label Label18 
         Caption         =   "Tie In Incl (x)"
         Height          =   255
         Left            =   6480
         TabIndex        =   45
         Top             =   1710
         Width           =   1965
      End
      Begin VB.Label Label17 
         Caption         =   "Tie In MD (x)"
         Height          =   255
         Left            =   6480
         TabIndex        =   43
         Top             =   1530
         Width           =   1965
      End
   End
   Begin VB.Frame fraSurveys 
      Caption         =   "Available Surveys"
      Height          =   2565
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   3315
      Begin VB.CommandButton cmdDeleteSurvey 
         Caption         =   "Delete File"
         Height          =   375
         Left            =   1590
         TabIndex        =   3
         Top             =   1290
         Width           =   1185
      End
      Begin VB.CommandButton cmdAddSurvey 
         Caption         =   "Add File"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   1290
         Width           =   1185
      End
      Begin MSComctlLib.ListView lvwSurvey 
         Height          =   1545
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   2725
         View            =   1
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
   End
   Begin MSComctlLib.ImageList imlToolbarIcons 
      Left            =   120
      Top             =   8490
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   23
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":000C
            Key             =   "imgNew"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":011E
            Key             =   "imgPrint"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0230
            Key             =   "imgDelete"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0342
            Key             =   "imgCopy"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":044C
            Key             =   "imgAdd"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":055E
            Key             =   "imgImport"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0670
            Key             =   "imgInterpolate"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0782
            Key             =   "imgExtrapolate"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0894
            Key             =   "imgCalculator"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":09A6
            Key             =   "imgPlot"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0AB8
            Key             =   "imgEditx"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0BCA
            Key             =   "imgEdit"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0CDC
            Key             =   "imgBrowsex"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0DEE
            Key             =   "imgBrowse"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":0F00
            Key             =   "imgProperties"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":1012
            Key             =   "imgGlobalUpdate"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":1124
            Key             =   "imgLessons"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":1476
            Key             =   "imgDocLinking"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":1588
            Key             =   "imgDiscuss"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":169A
            Key             =   "imgDeletePoint"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":17AC
            Key             =   "imgPaste"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":18BE
            Key             =   "imgCopySurvey"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSurvey.frx":19D0
            Key             =   "imgExporttoExcel"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmSurvey"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim XCont
#End If

'Modification List
'AS-20140505
'1. remove autocalculation when add, edit and delete row.
'2. uncheck Calculated column for added and edited row AND also for every row below it.
'3. uncheck Calculated column below every row below the deleted one.
'4. add question when "Recalculate All":
'     a. Calculate all fields
'     b. Calculate fields, except Lat Long North East
'Question:
'1. Jika add new, maka hanya 4 field yang terisi yaitu MD, Inclination, Azimuth dan TVDSS.
'   Lalu bagaimana mengisi field2 lain jika tidak autocalculation karena tidak
'   ada fasilitas calculate per point dan column2 selain keempat diatas dilocked.
Const MOD_AS_20140505 As Boolean = True

'AS-20140509
'Enable GlobalUpdate toolbar button when definitive survey checkbox is checked.
'Refresh wellsketch when this form unloaded

'ER-20140923-1.  When user click toolbar icon Formation , check if there is no Definitive Survey decided, then warning to User
'                     Need internal variable
'ER-20140923-2.  When user click checkbox Definitive
'                     Update internal variable to be accessed in frmSurveyGraph
'ER-20140923-3.  When field Definitive_Survey is found as True / 1
'                     Update internal variable to be accessed in frmSurveyGraph
'ER-20140923-4.  Initialize value for internal variable
'ER-20140923-5.  Update variable global at frmSurveyGraph

Private Const FORM_MIN_WIDTH = 12990
Private Const FORM_MIN_HEIGHT = 7950

Private lBackColor As Long

Private ms_SurveyName As String

Dim cu As PDSIUOM.UOM
Dim sSurveyID As String
Dim sSurveyHoleID As String

Dim m_dblNorthing As Double
Dim m_dblEasting As Double
Dim m_dblNorthingFactor As Double

Dim dblNorthing As Double
Dim dblEasting As Double
Dim dblRigRT As Double

Dim mvarServiceCoID As String
Dim mvarSurveyTypeID As String

Dim bInAddMode As Boolean
Dim bSavingData As Boolean
Dim bHasError As Boolean
Dim rsSurveyData As ADODB.Recordset
Dim rsSurveyDataUOM As ADODB.Recordset

Private XCont As XArrayDB
Private xSurveyType As XArrayDB
Private dbContractorName_DataChanged As Boolean
Private dbSurveyType_DataChanged As Boolean
Dim DataChanged As Boolean

Dim bOkToDrag As Boolean
'Dim nRoundDec As Integer

Dim nDecMD As Integer
Dim nDecInc As Integer
Dim nDecAz As Integer
Dim nDecTVD As Integer
Dim nDecTVDSS As Integer
Dim nDecNS As Integer
Dim nDecEW As Integer
Dim nDecBuild As Integer
Dim nDecTurn As Integer
Dim nDecNorth As Integer
Dim nDecEast As Integer
Dim nDecDL As Integer
Dim nDecVS As Integer

Dim sFmtMD As String
Dim sFmtInc As String
Dim sFmtAz As String
Dim sFmtTVD As String
Dim sFmtTVDSS As String
Dim sFmtNS As String
Dim sFmtEW As String
Dim sFmtBuild As String
Dim sFmtTurn As String
Dim sFmtNorth As String
Dim sFmtEast As String
Dim sFmtDL As String
Dim sFmtVS As String

Dim sCurrStationID As String
Dim lUTMZone As Integer
Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim bLoadingData As Boolean
Dim bNeedToRecalc As Boolean
Dim bInUnboundAddData As Boolean

Dim bAddRow As Boolean  'AS-20160113

'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-1.  When user click toolbar icon Formation , check if there is no Definitive Survey decided, then warning to User
'                     Need internal variable
'-------------------------------------------------------------------------------
'Dim bExistDefinitive As Boolean


Public Sub Initialize(bEdit As Boolean, Optional RecordId As String = "")
    
    On Error GoTo err_handler
    
    sCurrStationID = RecordId
    Me.InitForm
    
    If rsSurveyData Is Nothing Then
        Exit Sub
    End If
    
    If rsSurveyData.State <> adStateOpen Then
        Exit Sub
    End If
    
    'these lines is already set in SetupGridRecordset
'    MaxRow = rsSurveyData.RecordCount
'    MaxCol = dbgSurveyData.Columns.Count ' - 1
    
    If MaxRow > 0 Then
        If sCurrStationID <> "" Then
            rsSurveyData.MoveFirst
            rsSurveyData.Find "Station_ID = " & SqlChar(sCurrStationID)
            DoEvents
            If rsSurveyData.EOF Then
               rsSurveyData.MoveLast
            End If
        Else
            rsSurveyData.MoveFirst
            dbgSurveyData.Bookmark = MakeBookmark(rsSurveyData.AbsolutePosition)
        End If
    
        dbgSurveyData.Bookmark = MakeBookmark(rsSurveyData.AbsolutePosition)
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Initialize"
    Resume exit_sub
    
End Sub

Public Function InitForm() As Boolean
Dim rs As ADODB.Recordset
Dim sSql As String
Dim oItem As MSComctlLib.ListItem
Dim bHasDefinitive As Boolean
Dim sCap As String

   On Error GoTo err_handler
   MaxRow = 0
   
   nDecMD = 2
   nDecInc = 2
   nDecAz = 2
   nDecTVD = 2
   nDecTVDSS = 2
   nDecNS = 2
   nDecEW = 2
   nDecBuild = 2
   nDecTurn = 2
   nDecNorth = 2
   nDecEast = 2
   nDecDL = 2
   nDecVS = 2
   SetSurveyFormatting
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   lvwSurvey.View = lvwReport
   lvwSurvey.Appearance = cc3D
   lvwSurvey.BorderStyle = ccNone
   
   'ColumnHeaders
   lvwSurvey.ColumnHeaders.Clear
   lvwSurvey.ColumnHeaders.Add , , "Survey", lvwSurvey.Width - 240
   lvwSurvey.FullRowSelect = True
   lvwSurvey.HideColumnHeaders = True
   
   
   
   Label8.Caption = Replace(Label8.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Top_Depth_MD") & ")")
   Label9.Caption = Replace(Label9.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Base_Depth_MD") & ")")
   Label10.Caption = Replace(Label10.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Top_Depth_TVDRT") & ")")
   Label11.Caption = Replace(Label11.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Base_Depth_TVDRT") & ")")
   Label12.Caption = Replace(Label12.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "CL_For_DogLeg") & ")")
   
   Label15.Caption = Replace(Label15.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Magnetic_Decl") & ")")
   Label16.Caption = Replace(Label16.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Vert_Sect_Plane") & ")")
   
   Label17.Caption = Replace(Label17.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Tie_Point_MD") & ")")
   Label18.Caption = Replace(Label18.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Tie_Point_Incl") & ")")
   Label19.Caption = Replace(Label19.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Tie_Point_Azim") & ")")
   Label20.Caption = Replace(Label20.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Tie_Point_TVD") & ")")
   Label21.Caption = Replace(Label21.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Tie_Point_Y_Offset") & ")")
   Label22.Caption = Replace(Label22.Caption, "(x)", "(" & cu.Label("Dir_Survey_Hdr", "Tie_Point_X_Offset") & ")")
   
   
   sCap = dbgSurveyData.Columns(0).Caption
   dbgSurveyData.Columns(0).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Survey_Depth") & ")")
   
   sCap = dbgSurveyData.Columns(1).Caption
   dbgSurveyData.Columns(1).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Inclination") & ")")
   
   sCap = dbgSurveyData.Columns(2).Caption
   dbgSurveyData.Columns(2).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Azimuth") & ")")
   
   sCap = dbgSurveyData.Columns(3).Caption
   dbgSurveyData.Columns(3).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "TVDRT") & ")")
   
   sCap = dbgSurveyData.Columns(4).Caption
   sCap = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "TVDSS") & ")")
   sCap = Replace(sCap, "TVDSS", "TVD" & Current.Well.ElevationCode)
   dbgSurveyData.Columns(4).Caption = sCap
   
   sCap = dbgSurveyData.Columns(5).Caption
   'dbgSurveyData.Columns(5).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Local_Y") & ")")
   dbgSurveyData.Columns(5).Caption = "+N/S- (" & cu.Label("Dir_Survey_Station", "Local_Y") & ")"
   
   sCap = dbgSurveyData.Columns(6).Caption
   'dbgSurveyData.Columns(6).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Local_X") & ")")
   dbgSurveyData.Columns(6).Caption = "+E/W- (" & cu.Label("Dir_Survey_Station", "Local_X") & ")"
   
   sCap = dbgSurveyData.Columns(7).Caption
   dbgSurveyData.Columns(7).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Build_Rate") & ")")
   
   sCap = dbgSurveyData.Columns(8).Caption
   dbgSurveyData.Columns(8).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Walk_Rate") & ")")
   
'   'YFC 20241123 Update Label untuk Easting dan Northing
'   dbgSurveyData.Columns(9).Caption = Replace(dbgSurveyData.Columns(9).Caption, "(x)", "(" & cu.Label("Dir_Survey_Station", "UTM_Y") & ")") 'Easting
'   dbgSurveyData.Columns(10).Caption = Replace(dbgSurveyData.Columns(10).Caption, "(x)", "(" & cu.Label("Dir_Survey_Station", "UTM_X") & ")") 'Northing
   
   'YFC20250117 Update Label Hardcode
   sCap = dbgSurveyData.Columns(9).Caption
   dbgSurveyData.Columns(9).Caption = Replace(sCap, "(x)", "(m)")
   sCap = dbgSurveyData.Columns(10).Caption
   dbgSurveyData.Columns(10).Caption = Replace(sCap, "(x)", "(m)")
   
   sCap = dbgSurveyData.Columns(11).Caption
   dbgSurveyData.Columns(11).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "DLS") & ")")
   
   sCap = dbgSurveyData.Columns(12).Caption
   dbgSurveyData.Columns(12).Caption = Replace(sCap, "(x)", "(" & cu.Label("Dir_Survey_Station", "Vert_Section") & ")")
   
   InitForm = True
   
   ShowAvailableSurveys
   
   If sSurveyID <> "" Then
      ShowSurvey
   Else
      ClearSurvey
      EnableControls False
      
'  On Error GoTo err_handler
  
' Handles the "empty grid = show add/edit form"
' design philosophy
   
  'If (rs_Plug.RecordCount = 0) Then
      If bWriteOK And modMain.blnWriteSurveys Then
         If (MsgBox("There are no Surveys. Add one?", vbQuestion + vbYesNo, "No Surveys") = vbYes) Then
            'btnAddPlug.SetFocus
            'SendKeys "~"
            cmdAddSurvey_Click
         Else
            InitForm = False
            'btnOK.SetFocus
            'SendKeys "~"
         End If
      Else
         MsgBox "There are no Surveys.", vbInformation + vbOKOnly, "No Surveys"
         InitForm = False
      End If
  'End If
    
   End If
   
exit_function:
   'ReleaseObject frm_Survey
   'ShowStatus ("")
   'Screen.MousePointer = vbDefault
   ReleaseObject rs
   RWEB_Close
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitForm"
   Resume exit_function
Resume
End Function


Private Sub ClearSurvey()
Dim lVar As Long
   On Error Resume Next
   
   ms_SurveyName = ""
   
   sSurveyHoleID = ""
   For lVar = txtSurvey.LBound To txtSurvey.UBound
      txtSurvey(lVar).Text = ""
      txtSurvey(lVar).DataChanged = False
   Next
   
   If cu.Label = "m" Then
      txtSurvey(11).Text = Format$(30, "0.00")
   Else
      txtSurvey(11).Text = Format$(100, "0.00")
   End If
   
   On Error GoTo 0
   
   chkDefinitive.value = vbUnchecked
   dbContractorName.Columns(0).value = ""
   dbSurveyType.Columns(0).value = ""
   cboNorthRef.ListIndex = -1
   dtpSurveyDate.value = Date
   cboNorthRef.ListIndex = -1
   
    Set XCont = New XArrayDB
    XCont.ReDim 0, 0, 0, 0
    XCont(0, 0) = ""
    Set dbContractorName.Array = XCont
    dbContractorName.ReBind
   
    Set xSurveyType = New XArrayDB
    xSurveyType.ReDim 0, 0, 0, 0
    xSurveyType(0, 0) = ""
    Set dbSurveyType.Array = xSurveyType
    dbSurveyType.ReBind
   
   On Error Resume Next
   For lVar = txtSurvey.LBound To txtSurvey.UBound
      txtSurvey(lVar).DataChanged = False
   Next lVar
   
   dbContractorName_DataChanged = False
   dbSurveyType_DataChanged = False
   cboNorthRef.DataChanged = False
   chkDefinitive.DataChanged = False
   dtpSurveyDate.DataChanged = False
   dbContractorName_DataChanged = False
   dbSurveyType_DataChanged = False
   
MaxRow = 0
dbgSurveyData.ReBind
Set rsSurveyData = Nothing

DoEvents
   
End Sub


Private Sub chkDefinitive_Click()
Dim sSql As String

   If bLoadingData Or bInAddMode Then
      Exit Sub
   End If

   If chkDefinitive.DataChanged Then
      UpdateSurvey
      chkDefinitive.DataChanged = False
      
      If chkDefinitive.value = vbChecked Then
         chkDefinitive.Enabled = False
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-2.  When user click checkbox Definitive
'                     Update variable global to be accessed in frmSurveyGraph
'-------------------------------------------------------------------------------
         'bExistDefinitive = True
         RWEB_Open
         sSql = "UPDATE Dir_Survey_Hdr SET Definitive_Survey=0"
         sSql = sSql & " WHERE Dir_Survey_ID<>" & SqlChar(sSurveyID)
         sSql = sSql & " AND Well_ID = " & SqlChar(Current.Well.ID)
         sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
         cnRweb.Execute sSql
         RWEB_Close
      End If
      
      
      ShowAvailableSurveys
      'cmdCalculateAll_Click
      
      'AS-20140509
      If chkDefinitive.value = vbChecked Then
         tbrSurvey.Buttons("btnGlobalUpdate").Enabled = True
      Else
         tbrSurvey.Buttons("btnGlobalUpdate").Enabled = False
      End If
   
   End If

exit_sub:
   RWEB_Close

End Sub


Private Sub cmdAddSurvey_Click()

   bInAddMode = True
   
   Call ClearSurvey
   EnableControls True

   
   txtSurvey(5).Text = "Lubinski"
   txtSurvey(12).Text = "Minimum Curvature"
   
   cmdAddSurvey.Enabled = False
   cmdDeleteSurvey.Enabled = False
   
   On Error Resume Next
   txtSurvey(0).SetFocus
   
End Sub


Private Sub cmdCalcPoint_Click()
Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim ors As ADODB.Recordset
Dim bUseTieInPoint As Boolean
'Dim sFmt As String

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   If Me.ActiveControl.Name = "dbgSurveyData" Then
      dbgSurveyData.Update
   End If
   
'   If nRoundDec > 0 Then
'      sFmt = "0." & String$(nRoundDec, "0")
'   Else
'      sFmt = "0"
'   End If
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      If IsNumeric(txtSurvey(15).Text) Then
         .VerticalSectionAzimuth = CDbl(txtSurvey(15).Text)
      End If
      .DogLegDistance = 0 '30
      If IsNumeric(txtSurvey(11).Text) Then
         .DogLegDistance = CDbl(txtSurvey(11).Text)
      End If
      
      .DogLegUnit = 0   'm
      If cu.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
      End If
   End With
   
   'Set oRS = rsSurveyData.Clone
   rsSurveyData.Bookmark = val(dbgSurveyData.Bookmark)   'oRS
   On Error Resume Next
   rsSurveyData.MovePrevious  'oRS
   
'   If oRS.Fields(24).Name = "" Then
'   End If
'   If oRS.Fields("Survey_Point_Type_ID").Value = "Int" Then
'      oRS.MovePrevious
'   End If
   Do While rsSurveyData.Fields("Survey_Point_Type_ID").value = "Int"   'oRS
      rsSurveyData.MovePrevious  'ors
      If rsSurveyData.BOF Then   'ors
         Exit Do
      End If
   Loop
   
   If rsSurveyData.BOF Then   'ors
      'bUseTieInPoint = True
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
   rsSurveyDataUOM.Bookmark = rsSurveyData.Bookmark
   
   If Not bUseTieInPoint Then
      'oPointAbove.MeasuredDepth = cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
      'oPointAbove.Inclination = cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
      'oPointAbove.Azimuth = cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
      oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
      oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").value
      oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value
      'If Not IsNull(oRS.Fields("TVDRT").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
         'oPointAbove.TrueVerticalDepth = cu.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
         oPointAbove.TrueVerticalDepth = rsSurveyData.Fields("TVDRT").value
      End If
      'If Not IsNull(oRS.Fields("Vert_Section").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
         'oPointAbove.VerticalSection = cu.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
         oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value
      End If
      
      'If Not IsNull(oRS.Fields("Local_Y").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
         'oPointAbove.NorthSouth = cu.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
         oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value
      End If
      'If Not IsNull(oRS.Fields("Local_X").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
         'oPointAbove.EastWest = cu.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
         oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").value
      End If
      'If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
         'oPointAbove.TurnRate = cu.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
         oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value
      End If
      'If Not IsNull(oRS.Fields("Build_Rate").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
         'oPointAbove.BuildRate = cu.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
         oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value
      End If
      'If Not IsNull(oRS.Fields("DLS").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
         'oPointAbove.DogLegSeverity = cu.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
         oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value
      End If
      'If Not IsNull(oRS.Fields("UTM_Y").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
         'oPointAbove.Northing = oRS.Fields("UTM_Y").Value
         oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
      End If
      'If Not IsNull(oRS.Fields("UTM_X").Value) Then
      If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
         'oPointAbove.Easting = oRS.Fields("UTM_X").Value
         oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").value
      End If
   Else
      If IsNumeric(txtSurvey(16).Text) Then
         oPointAbove.MeasuredDepth = txtSurvey(16).Text
      End If
      If IsNumeric(txtSurvey(17).Text) Then
         oPointAbove.Inclination = txtSurvey(17).Text
      End If
      If IsNumeric(txtSurvey(18).Text) Then
         oPointAbove.Azimuth = txtSurvey(18).Text
      End If
      If IsNumeric(txtSurvey(19).Text) Then
         oPointAbove.TrueVerticalDepth = txtSurvey(19).Text
      End If
      'If Not IsNull(oRS.Fields("Vert_Section").Value) Then
      '   oPointAbove.VerticalSection = oRS.Fields("Vert_Section").Value
      'End If
      
      'If Not IsNull(oRS.Fields("Local_Y").Value) Then
      '   oPointAbove.NorthSouth = oRS.Fields("Local_Y").Value
      'End If
      'If Not IsNull(oRS.Fields("Local_X").Value) Then
      '   oPointAbove.EastWest = oRS.Fields("Local_X").Value
      'End If
      'If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
      '   oPointAbove.TurnRate = oRS.Fields("Walk_Rate").Value
      'End If
      'If Not IsNull(oRS.Fields("Build_Rate").Value) Then
      '   oPointAbove.BuildRate = oRS.Fields("Build_Rate").Value
      'End If
      'If Not IsNull(oRS.Fields("DLS").Value) Then
      '   oPointAbove.DogLegSeverity = oRS.Fields("DLS").Value
      'End If
      If IsNumeric(txtSurvey(20).Text) Then
         oPointAbove.Northing = dblNorthing + CDbl(txtSurvey(20).Text)
      End If
      If IsNumeric(txtSurvey(21).Text) Then
         oPointAbove.Easting = dblEasting + CDbl(txtSurvey(21).Text)
      End If
   End If
   
   If SurveyCalculation(dbgSurveyData.Columns(0).value, dbgSurveyData.Columns(1).value, dbgSurveyData.Columns(2).value, oPointAbove, oNewPoint) = 0 Then
      oNewPoint.TrueVerticalDepth = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
      dbgSurveyData.Columns(3).value = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
      dbgSurveyData.Columns(4).value = Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
      dbgSurveyData.Columns(5).value = Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
      dbgSurveyData.Columns(6).value = Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
      dbgSurveyData.Columns(7).value = Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
      dbgSurveyData.Columns(8).value = Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
      dbgSurveyData.Columns(9).value = Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
      dbgSurveyData.Columns(10).value = Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
      dbgSurveyData.Columns(11).value = Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
      dbgSurveyData.Columns(12).value = Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
      
      dbgSurveyData.Columns(16).value = "Calculated"
      
      dbgSurveyData.RefetchRow dbgSurveyData.Bookmark
      
      dbgSurveyData.Update
   
   Else
      'SurveyCalculation
   End If
   
   
exit_sub:
   ReleaseObject ors
   ReleaseObject oPointAbove
   ReleaseObject oNewPoint
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdCalcPoint()"
   Resume exit_sub
Resume
End Sub


Private Sub CalculateMinMaxDepths()
Dim dblMinMD As Double, dblMaxMD As Double
Dim dblMinTVD As Double, dblMaxTVD As Double

Dim sSql As String
Dim orsHeader As ADODB.Recordset

   On Error GoTo err_handler
   
   RWEB_Open
   
   dblMinMD = 0
   dblMaxMD = 0
   dblMinTVD = 0
   dblMaxTVD = 0
   
   'sSQL = "SELECT MIN(Survey_Depth) MinMD,MAX(Survey_Depth) MaxMD,MIN(TVDRT) MinTVD,MAX(TVDRT) MaxTVD "
   sSql = "SELECT MIN(Survey_Depth) MinMD,MAX(Survey_Depth) MaxMD "
   sSql = sSql & " FROM Dir_Survey_Station "
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   sSql = sSql & " AND TVDRT IS NOT NULL "
   Set orsHeader = New ADODB.Recordset
   RWEB_Open
   orsHeader.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If orsHeader.State = adStateOpen Then
      If Not IsNull(orsHeader.Fields("MinMD").value) Then
         'dblMinMD = cu.getX("Dir_Survey_Station", "Survey_Depth", orsHeader.Fields("Survey_Depth").Value)
         dblMinMD = orsHeader.Fields("MinMD").value
      End If
      If Not IsNull(orsHeader.Fields("MaxMD").value) Then
         dblMaxMD = orsHeader.Fields("MaxMD").value
      End If
      'If Not IsNull(orsHeader.Fields("MinTVD").Value) Then
      '   dblMinTVD = orsHeader.Fields("MinTVD").Value
      'End If
      'If Not IsNull(orsHeader.Fields("MaxTVD").Value) Then
      '   dblMaxTVD = orsHeader.Fields("MaxTVD").Value
      'End If
   End If
   
   ReleaseObject orsHeader
   
         sSql = "SELECT TVDRT "
         sSql = sSql & " FROM Dir_Survey_Station "
         sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
         sSql = sSql & " AND ROUND(Survey_Depth,5)=" & Round(dblMinMD, 5)
         sSql = sSql & " ORDER BY Survey_Depth "
      
         Set orsHeader = New ADODB.Recordset
         RWEB_Open
         orsHeader.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsHeader.ActiveConnection = Nothing
         RWEB_Close
      
         If orsHeader.State = adStateOpen Then
            If Not orsHeader.EOF Then
               
               If (Not IsNull(orsHeader.Fields("TVDRT").value)) Then
                  dblMinTVD = orsHeader.Fields("TVDRT").value
               Else
                  'MsgBox "Top TVDRT depth not found.", vbExclamation, "Survey"
               End If
            Else
               'MsgBox "Top TVDRT depth not found.", vbExclamation, "Survey"
            End If
         End If
   
         sSql = "SELECT TVDRT "
         sSql = sSql & " FROM Dir_Survey_Station "
         sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
         sSql = sSql & " AND ROUND(Survey_Depth,5)=" & Round(dblMaxMD, 5)
         sSql = sSql & " ORDER BY Survey_Depth "
      
         Set orsHeader = New ADODB.Recordset
         RWEB_Open
         orsHeader.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set orsHeader.ActiveConnection = Nothing
         RWEB_Close
      
         If orsHeader.State = adStateOpen Then
            If Not orsHeader.EOF Then
               
               If (Not IsNull(orsHeader.Fields("TVDRT").value)) Then
                  dblMaxTVD = orsHeader.Fields("TVDRT").value
               Else
                  'MsgBox "Top TVDRT depth not found.", vbExclamation, ""
               End If
            Else
               'MsgBox "Top TVDRT depth not found.", vbExclamation, ""
            End If
         End If
   
   RWEB_Open
   sSql = "UPDATE Dir_Survey_Hdr"
   sSql = sSql & " SET Top_Depth_MD= " & dblMinMD
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   sSql = sSql & " AND (Top_Depth_MD <> " & dblMinMD
   sSql = sSql & " OR (Top_Depth_MD IS NULL))"
   cnRweb.Execute sSql
   
   sSql = "UPDATE Dir_Survey_Hdr"
   sSql = sSql & " SET Base_Depth_MD= " & dblMaxMD
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   sSql = sSql & " AND (Base_Depth_MD <> " & dblMaxMD
   sSql = sSql & " OR (Base_Depth_MD IS NULL))"
   cnRweb.Execute sSql
   
   sSql = "UPDATE Dir_Survey_Hdr"
   sSql = sSql & " SET Top_Depth_TVDRT= " & dblMinTVD
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   sSql = sSql & " AND (Top_Depth_TVDRT <> " & dblMinTVD
   sSql = sSql & " OR (Top_Depth_TVDRT IS NULL))"
   cnRweb.Execute sSql
   
   sSql = "UPDATE Dir_Survey_Hdr"
   sSql = sSql & " SET Base_Depth_TVDRT= " & dblMaxTVD
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   sSql = sSql & " AND (Base_Depth_TVDRT <> " & dblMaxTVD
   sSql = sSql & " OR (Base_Depth_TVDRT IS NULL))"
   cnRweb.Execute sSql
   
   
   sSql = "SELECT Top_Depth_MD,Top_Depth_TVDRT,Base_Depth_MD,Base_Depth_TVDRT"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Dir_Survey_ID = " & SqlChar(sSurveyID)
   Set orsHeader = New ADODB.Recordset
   RWEB_Open
   orsHeader.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   dblMinMD = 0
   dblMaxMD = 0
   dblMinTVD = 0
   dblMaxTVD = 0
   
   If orsHeader.State = adStateOpen Then
      If Not IsNull(orsHeader.Fields("Top_Depth_MD").value) Then
         dblMinMD = cu.getX("Dir_Survey_Hdr", "Top_Depth_MD", orsHeader.Fields("Top_Depth_MD").value)
      End If
      txtSurvey(7).Text = Format$(dblMinMD, "0.00")
      
      If Not IsNull(orsHeader.Fields("Base_Depth_MD").value) Then
         dblMaxMD = cu.getX("Dir_Survey_Hdr", "Base_Depth_MD", orsHeader.Fields("Base_Depth_MD").value)
      End If
      txtSurvey(8).Text = Format$(dblMaxMD, "0.00")
      
      If Not IsNull(orsHeader.Fields("Top_Depth_TVDRT").value) Then
         dblMinTVD = cu.getX("Dir_Survey_Hdr", "Top_Depth_TVDRT", orsHeader.Fields("Top_Depth_TVDRT").value)
      End If
      txtSurvey(9).Text = Format$(dblMinTVD, "0.00")
      
      If Not IsNull(orsHeader.Fields("Base_Depth_TVDRT").value) Then
         dblMaxTVD = cu.getX("Dir_Survey_Hdr", "Base_Depth_TVDRT", orsHeader.Fields("Base_Depth_TVDRT").value)
      End If
      txtSurvey(10).Text = Format$(dblMaxTVD, "0.00")
      
      txtSurvey(7).Tag = txtSurvey(7).Text
      txtSurvey(8).Tag = txtSurvey(8).Text
      txtSurvey(9).Tag = txtSurvey(9).Text
      txtSurvey(10).Tag = txtSurvey(10).Text
   
      txtSurvey(7).DataChanged = False
      txtSurvey(8).DataChanged = False
      txtSurvey(9).DataChanged = False
      txtSurvey(10).DataChanged = False
   End If

exit_sub:
   
   RWEB_Close
   ReleaseObject orsHeader
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CalculateMinMaxDepths()"
   Resume exit_sub
Resume

End Sub


Private Sub cmdCalculateAll_Click()
'Dim oSurvey As PDSISCALC.cSurveyGlobals
Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim ors As ADODB.Recordset
Dim bUseTieInPoint As Boolean
Dim dMeasuredDepth As Double
Dim dInclination As Double
Dim dAzimuth As Double

Dim sBookAbove As String
Dim sBookBelow As String
Dim sBookCurrent As String
Dim nRecs As Long
Dim lRecPos As Long
Dim LatDeg As Integer
Dim LatMin As Integer
Dim LatSec As Double
Dim LongDeg As Integer
Dim LongMin As Integer
Dim LongSec As Double
Dim bUpdate As Boolean

Dim dblMinMD As Double, dblMaxMD As Double
Dim dblMinTVD As Double, dblMaxTVD As Double

Dim sSql As String
Dim orsHeader As ADODB.Recordset

Dim sngNorthingFactor As Double

Dim calculationOptions As Variant     'AS-20140505
Dim bCalculateNSEW As Boolean
Dim bCalculateLatLong As Boolean
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   If Me.ActiveControl.Name = "dbgSurveyData" Then
      dbgSurveyData.Update
      If bNeedToRecalc Then
         CalculateFromPoint , calculationOptions
      End If
   End If
   
   If rsSurveyData Is Nothing Then
      GoTo exit_sub
   End If
   
   'AS-20140505
   'Show question to exclude Lat, Long, Northing and Easting in calculation
      Dim result As VbMsgBoxResult
      
      
      If MOD_AS_20140505 Then
      
         'AS-20151820
'         •  Local Grid selected: When Calculate All Points process running (button or or change in vertical section), it will calculate only the TVDRT, TVDMSL until DLS. The Northing, Easting, Latitude and Longitude can be imported into surveys. Hence, the calculate options dialog box must be removed.
'         •  It will follow the No button code path.
'         •  UTM Zone selected: No change in survey module.
         If (Current.Project.UTMZone) Then
            'when calculationOptions is empty, it means that no confirmation message showed
            If IsEmpty(calculationOptions) Then
               calculationOptions = CalculationConfirmation()
               
               If calculationOptions = vbCancel Then
                  GoTo exit_sub
               End If
            End If
            
            If calculationOptions = vbYes Then
               bCalculateNSEW = True
               bCalculateLatLong = True
            Else
               bCalculateNSEW = False
               bCalculateLatLong = False
            End If
               
         Else
            bCalculateNSEW = True
            bCalculateLatLong = False
         End If
         
      End If
   'end of AS-20140505
   
   pgrSurveyProgress.min = 0
   pgrSurveyProgress.value = 0
   pgrSurveyProgress.Max = 100
   pgrSurveyProgress.Enabled = True
   pgrSurveyProgress.Visible = True
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      .VerticalSectionAzimuth = 0
      
      If IsNumeric(txtSurvey(15).Text) Then
         .VerticalSectionAzimuth = CDbl(txtSurvey(15).Text)
      End If
      .DogLegDistance = 0 '30
      If IsNumeric(txtSurvey(11).Text) Then
         .DogLegDistance = CDbl(txtSurvey(11).Text)
      End If
      
      .DogLegUnit = 0   'm
      If cu.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
      End If
   End With
   
   Set ors = rsSurveyData.Clone
   If ors.BOF And ors.EOF Then
      GoTo exit_sub
   End If
   
   nRecs = rsSurveyData.RecordCount
   
   pgrSurveyProgress.Max = nRecs 'rsSurveyData.RecordCount
   
   ors.MoveFirst
   
   
   'Pass #1 - Calculate Survey Points
   '==================================
   rsSurveyDataUOM.MoveFirst
   sBookCurrent = rsSurveyDataUOM.Bookmark
   sBookAbove = sBookCurrent
   
      rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
      
      
      If bCalculateNSEW Then    'AS-20140505
      
         If IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
            rsSurveyData.Fields("UTM_X").value = dblEasting
            rsSurveyDataUOM.Fields("UTM_X").value = dblEasting
            bUpdate = True
         End If
         
         If IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
            rsSurveyData.Fields("UTM_Y").value = dblNorthing
            rsSurveyDataUOM.Fields("UTM_Y").value = dblNorthing
            bUpdate = True
         End If
         
         If rsSurveyDataUOM.Fields("Survey_Depth").value <= dblRigRT Then
            rsSurveyData.Fields("UTM_X").value = dblEasting
            rsSurveyDataUOM.Fields("UTM_X").value = dblEasting
            rsSurveyData.Fields("UTM_Y").value = dblNorthing
            rsSurveyDataUOM.Fields("UTM_Y").value = dblNorthing
            bUpdate = True
         End If
         
         'rsSurveyData.Fields("UTM_Y").Value = Abs(rsSurveyData.Fields("UTM_Y").Value)
         'rsSurveyData.Fields("UTM_Y").Value = rsSurveyData.Fields("UTM_Y").Value * m_dblNorthingFactor
         'rsSurveyDataUOM.Fields("UTM_Y").Value = rsSurveyData.Fields("UTM_Y").Value
         
         rsSurveyDataUOM.Fields("UTM_Y").value = Abs(rsSurveyData.Fields("UTM_Y").value)
         rsSurveyDataUOM.Fields("UTM_Y").value = rsSurveyDataUOM.Fields("UTM_Y").value * m_dblNorthingFactor
         
         If rsSurveyData.Fields("UTM_Y").value <> rsSurveyDataUOM.Fields("UTM_Y").value Then
            rsSurveyData.Fields("UTM_Y").value = rsSurveyDataUOM.Fields("UTM_Y").value
            bUpdate = True
         End If
             
      End If
      
      If bCalculateLatLong Then
      
         UTM2Geo rsSurveyData.Fields("UTM_X").value, rsSurveyData.Fields("UTM_Y").value, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
            
         If Format(rsSurveyData.Fields("Lat_Deg").value) <> Format(LatDeg) Then
            rsSurveyData.Fields("Lat_Deg").value = LatDeg
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Lat_Min").value) <> Format(LatMin) Then
            rsSurveyData.Fields("Lat_Min").value = LatMin
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Lat_Sec").value) <> Format(LatSec) Then
            rsSurveyData.Fields("Lat_Sec").value = LatSec
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Long_Deg").value) <> Format(LongDeg) Then
            rsSurveyData.Fields("Long_Deg").value = LongDeg
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Long_Min").value) <> Format(LongMin) Then
            rsSurveyData.Fields("Long_Min").value = LongMin
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Long_Sec").value) <> Format(LongSec) Then
            rsSurveyData.Fields("Long_Sec").value = LongSec
            bUpdate = True
         End If
         
      End If   'AS-20140505
      
      If bUpdate Then
         'Only update if data changed
         rsSurveyData.Update
      End If
   
'   rsSurveyDataUOM.MoveNext
   
   'Do While Not oRS.EOF
   Do While Not rsSurveyDataUOM.EOF
      
'      On Error Resume Next
'      'oRS.MovePrevious
'      rsSurveyDataUOM.MovePrevious
'      'If oRS.BOF Then
'      If rsSurveyDataUOM.BOF Then
'         bUseTieInPoint = True
'      End If
'      On Error GoTo err_handler
'
'      If Not bUseTieInPoint Then
'         oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").Value   'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'         oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").Value      'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
'         oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").Value              'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'
'         If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").Value) Then
'            oPointAbove.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").Value   'cu.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
'         End If
'         If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").Value) Then
'            oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").Value 'cu.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
'         End If
'         If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").Value) Then
'            oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").Value        'cu.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("Local_X").Value) Then
'            oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").Value          'cu.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").Value) Then
'            oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").Value        'cu.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").Value) Then
'            oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").Value      'cu.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("DLS").Value) Then
'            oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").Value        'cu.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").Value) Then
'            oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").Value
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").Value) Then
'            oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").Value
'         End If
'      Else
'         If IsNumeric(txtSurvey(16).Text) Then
'            oPointAbove.MeasuredDepth = txtSurvey(16).Text
'         End If
'         If IsNumeric(txtSurvey(17).Text) Then
'            oPointAbove.Inclination = txtSurvey(17).Text
'         End If
'         If IsNumeric(txtSurvey(18).Text) Then
'            oPointAbove.Azimuth = txtSurvey(18).Text
'         End If
'         If IsNumeric(txtSurvey(19).Text) Then
'            oPointAbove.TrueVerticalDepth = txtSurvey(19).Text
'         End If
'         'If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'         '   oPointAbove.VerticalSection = oRS.Fields("Vert_Section").Value
'         'End If
'
'         'If Not IsNull(oRS.Fields("Local_Y").Value) Then
'         '   oPointAbove.NorthSouth = oRS.Fields("Local_Y").Value
'         'End If
'         'If Not IsNull(oRS.Fields("Local_X").Value) Then
'         '   oPointAbove.EastWest = oRS.Fields("Local_X").Value
'         'End If
'         'If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'         '   oPointAbove.TurnRate = oRS.Fields("Walk_Rate").Value
'         'End If
'         'If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'         '   oPointAbove.BuildRate = oRS.Fields("Build_Rate").Value
'         'End If
'         'If Not IsNull(oRS.Fields("DLS").Value) Then
'         '   oPointAbove.DogLegSeverity = oRS.Fields("DLS").Value
'         'End If
'      If IsNumeric(txtSurvey(20).Text) Then
'         oPointAbove.Northing = dblNorthing + CDbl(txtSurvey(20).Text)
'      End If
'      If IsNumeric(txtSurvey(21).Text) Then
'         oPointAbove.Easting = dblEasting + CDbl(txtSurvey(21).Text)
'      End If
'      End If
      
      
'      If Not bUseTieInPoint Then
'         rsSurveyDataUOM.MoveNext
'      Else
'         rsSurveyDataUOM.MoveFirst
'      End If
      
      'Should be at point above
      Set oPointAbove = New cSurveyPoint
      oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value   'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
      oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").value      'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
      oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value              'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)

      If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").value   'cu.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
      End If
      If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value 'cu.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
      End If
      If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value        'cu.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
         oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").value          'cu.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value        'cu.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value      'cu.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value        'cu.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
         oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
         If oPointAbove.Northing < 0 Or (m_dblNorthingFactor < 0) Then
            oPointAbove.Northing = Abs(oPointAbove.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
         oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").value
      End If
      
      
      'Look for next point
      sBookCurrent = ""
      rsSurveyDataUOM.MoveNext
 
      If Not rsSurveyDataUOM.EOF Then
         Do While Not rsSurveyDataUOM.EOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
            rsSurveyDataUOM.MoveNext
         Loop
         If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
            sBookCurrent = rsSurveyDataUOM.Bookmark
         End If
      End If
      
      If sBookCurrent <> "" Then
         dMeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value  'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
         dInclination = rsSurveyDataUOM.Fields("Inclination").value     'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
         dAzimuth = rsSurveyDataUOM.Fields("Azimuth").value             'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
      
         If SurveyCalculation(dMeasuredDepth, dInclination, dAzimuth, oPointAbove, oNewPoint) = 0 Then
            
            oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
            UTM2Geo oNewPoint.Easting, oNewPoint.Northing, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
            
            rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
            
            bUpdate = False
            
            'oNewPoint.TrueVerticalDepth = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
            If Format(rsSurveyDataUOM.Fields("TVDRT").value) <> Format(oNewPoint.TrueVerticalDepth) Then
               rsSurveyData.Fields("TVDRT").value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
               rsSurveyDataUOM.Fields("TVDRT").value = oNewPoint.TrueVerticalDepth
               bUpdate = True
            End If
            If Format(rsSurveyDataUOM.Fields("TVDSS").value) <> Format((oNewPoint.TrueVerticalDepth - dblRigRT)) Then
               rsSurveyData.Fields("TVDSS").value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS))
               rsSurveyDataUOM.Fields("TVDSS").value = oNewPoint.TrueVerticalDepth - dblRigRT   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
               bUpdate = True
            End If
            
            If bCalculateNSEW Then   'AS-20140505
            
               If Format(rsSurveyDataUOM.Fields("Local_Y").value) <> Format(oNewPoint.NorthSouth) Then
                  rsSurveyData.Fields("Local_Y").value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)        'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS))
                  rsSurveyDataUOM.Fields("Local_Y").value = oNewPoint.NorthSouth    'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
                  bUpdate = True
               End If
               If Format(rsSurveyDataUOM.Fields("Local_X").value) <> Format(oNewPoint.EastWest) Then
                  rsSurveyData.Fields("Local_X").value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)          'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW))
                  rsSurveyDataUOM.Fields("Local_X").value = oNewPoint.EastWest      'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
                  bUpdate = True
               End If
            
            End If   'AS-20140505
            
            If Format(rsSurveyDataUOM.Fields("Build_Rate").value) <> Format(oNewPoint.BuildRate) Then
               rsSurveyData.Fields("Build_Rate").value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)   'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild))
               rsSurveyDataUOM.Fields("Build_Rate").value = oNewPoint.BuildRate  'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
               bUpdate = True
            End If
            If Format(rsSurveyDataUOM.Fields("Walk_Rate").value) <> Format(oNewPoint.TurnRate) Then
               rsSurveyData.Fields("Walk_Rate").value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)   'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn))
               rsSurveyDataUOM.Fields("Walk_Rate").value = oNewPoint.TurnRate    'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
               bUpdate = True
            End If
            
            If bCalculateNSEW Then   'AS-20140505
            
               If Format(rsSurveyData.Fields("UTM_Y").value) <> Format(oNewPoint.Northing) Then
                  rsSurveyData.Fields("UTM_Y").value = oNewPoint.Northing    'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
                  rsSurveyDataUOM.Fields("UTM_Y").value = oNewPoint.Northing       'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("UTM_X").value) <> Format(oNewPoint.Easting) Then
                  rsSurveyData.Fields("UTM_X").value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
                  rsSurveyDataUOM.Fields("UTM_X").value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
                  bUpdate = True
               End If
'            Else
'               If (Not Current.Project.UTMZone) Then
'                  If Format(rsSurveyData.fields("UTM_Y").Value) <> Format(oNewPoint.Northing) Then
'                     rsSurveyData.fields("UTM_Y").Value = oNewPoint.Northing    'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
'                     rsSurveyDataUOM.fields("UTM_Y").Value = oNewPoint.Northing       'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
'                     bUpdate = True
'                  End If
'                  If Format(rsSurveyData.fields("UTM_X").Value) <> Format(oNewPoint.Easting) Then
'                     rsSurveyData.fields("UTM_X").Value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
'                     rsSurveyDataUOM.fields("UTM_X").Value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
'                     bUpdate = True
'                  End If
'               End If
            End If   'AS-20140505
            
            If Format(rsSurveyDataUOM.Fields("DLS").value) <> Format(oNewPoint.DogLegSeverity) Then
               rsSurveyData.Fields("DLS").value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)      'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL))
               rsSurveyDataUOM.Fields("DLS").value = oNewPoint.DogLegSeverity    'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
               bUpdate = True
            End If
            If Format(rsSurveyDataUOM.Fields("Vert_Section").value) <> Format(oNewPoint.VerticalSection) Then
               rsSurveyData.Fields("Vert_Section").value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)  'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS))
               rsSurveyDataUOM.Fields("Vert_Section").value = oNewPoint.VerticalSection   'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
               bUpdate = True
            End If
'            If rsSurveyData.Fields("Survey_Entry_Type").Value <> "Cal" Then
'               rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal"
'               rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
'               bUpdate = True
'            End If

            If IsNull(rsSurveyData.Fields("Calculated").value) Then
               rsSurveyData.Fields("Calculated").value = 1
               rsSurveyDataUOM.Fields("Calculated").value = 1
               bUpdate = True
            Else
               If rsSurveyData.Fields("Calculated").value <> 1 Then
                  rsSurveyData.Fields("Calculated").value = 1
                  rsSurveyDataUOM.Fields("Calculated").value = 1
                  bUpdate = True
               End If
            End If
            
            If bCalculateLatLong Then    'AS-20140505
            
               If Format(rsSurveyData.Fields("Lat_Deg").value) <> Format(LatDeg) Then
                  rsSurveyData.Fields("Lat_Deg").value = LatDeg
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Lat_Min").value) <> Format(LatMin) Then
                  rsSurveyData.Fields("Lat_Min").value = LatMin
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Lat_Sec").value) <> Format(LatSec) Then
                  rsSurveyData.Fields("Lat_Sec").value = LatSec
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Long_Deg").value) <> Format(LongDeg) Then
                  rsSurveyData.Fields("Long_Deg").value = LongDeg
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Long_Min").value) <> Format(LongMin) Then
                  rsSurveyData.Fields("Long_Min").value = LongMin
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Long_Sec").value) <> Format(LongSec) Then
                  rsSurveyData.Fields("Long_Sec").value = LongSec
                  bUpdate = True
               End If
            
            End If   'AS-20140505
            
            
            If bUpdate Then
               'Only update if data changed
               rsSurveyData.Update
            End If
            
            
            lRecPos = rsSurveyData.AbsolutePosition

            If (lRecPos Mod 5) = 0 Then
               pgrSurveyProgress.value = lRecPos
            End If

         Else
            'SurveyCalculation
         End If
         
         sBookAbove = sBookCurrent
      End If
      
      bUseTieInPoint = False
      'rsSurveyDataUOM.MoveNext
   Loop
   
   pgrSurveyProgress.value = nRecs 'pgrSurveyProgress.Max
   
   
   'Pass #2 - Calculate Interpolated Points
   '========================================
   rsSurveyDataUOM.MoveFirst
   sBookCurrent = rsSurveyDataUOM.Bookmark
   sBookAbove = sBookCurrent
   
   pgrSurveyProgress.value = 0
   
   Do While Not rsSurveyDataUOM.EOF
      
      sBookCurrent = ""
      
      Do While ((rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value <> "Int") Or IsNull(rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value))
         rsSurveyDataUOM.MoveNext
         If rsSurveyDataUOM.EOF Then Exit Do
         pgrSurveyProgress.value = rsSurveyDataUOM.AbsolutePosition
      Loop
      
      If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
         sBookCurrent = rsSurveyDataUOM.Bookmark
         'Grab MD
         dMeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
      End If
      
      sBookAbove = ""
      If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
         Do While Not rsSurveyDataUOM.BOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
            rsSurveyDataUOM.MovePrevious
         Loop
         If Not rsSurveyDataUOM.BOF Then
            sBookAbove = rsSurveyDataUOM.Bookmark
         
            'Should be at point above
            Set oPointAbove = New cSurveyPoint
            
            oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
            oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").value
            oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value
      
            If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
               oPointAbove.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
               oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
               oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
               oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
               oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
               oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
               oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
               oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
               If oPointAbove.Northing < 0 Or (m_dblNorthingFactor < 0) Then
                  oPointAbove.Northing = Abs(oPointAbove.Northing)
                  sngNorthingFactor = -1
               Else
                  sngNorthingFactor = 1
               End If
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
               oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").value
            End If
         End If
      End If
      
      sBookBelow = ""
      If sBookCurrent <> "" Then
         rsSurveyDataUOM.Bookmark = val(sBookCurrent)
         Do While rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
            rsSurveyDataUOM.MoveNext
            If rsSurveyDataUOM.EOF Then Exit Do
         Loop
         
         If Not rsSurveyDataUOM.EOF Then
            sBookBelow = rsSurveyDataUOM.Bookmark
         
            'Should be at point below
            Set oPointBelow = New cSurveyPoint
            
            oPointBelow.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
            oPointBelow.Inclination = rsSurveyDataUOM.Fields("Inclination").value
            oPointBelow.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value
      
            If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
               oPointBelow.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
               oPointBelow.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
               oPointBelow.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
               oPointBelow.EastWest = rsSurveyDataUOM.Fields("Local_X").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
               oPointBelow.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
               oPointBelow.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
               oPointBelow.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
               oPointBelow.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
               If oPointBelow.Northing < 0 Or (m_dblNorthingFactor < 0) Then
                  oPointBelow.Northing = Abs(oPointBelow.Northing)
                  sngNorthingFactor = -1
               Else
                  sngNorthingFactor = 1
               End If
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
               oPointBelow.Easting = rsSurveyDataUOM.Fields("UTM_X").value
            End If
         End If
         
      End If
      
      If sBookBelow <> "" Then
         rsSurveyData.Bookmark = val(sBookCurrent)
         rsSurveyDataUOM.Bookmark = val(sBookCurrent)
         
         If Interpolate(dMeasuredDepth, 0, oPointAbove, oPointBelow, oNewPoint) = 0 Then
            oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
            UTM2Geo oNewPoint.Easting, oNewPoint.Northing, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
            
            rsSurveyData.Fields("Azimuth").value = cu.storeY("Dir_Survey_Station", "Azimuth", oNewPoint.Azimuth)
            rsSurveyData.Fields("Inclination").value = cu.storeY("Dir_Survey_Station", "Inclination", oNewPoint.Inclination)
            rsSurveyData.Fields("TVDRT").value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
            rsSurveyData.Fields("TVDSS").value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS))
            rsSurveyData.Fields("Local_Y").value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)        'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS))
            rsSurveyData.Fields("Local_X").value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)          'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW))
            rsSurveyData.Fields("Build_Rate").value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)   'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild))
            rsSurveyData.Fields("Walk_Rate").value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)   'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn))
            rsSurveyData.Fields("UTM_Y").value = oNewPoint.Northing    'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
            rsSurveyData.Fields("UTM_X").value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
            rsSurveyData.Fields("DLS").value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)      'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL))
            rsSurveyData.Fields("Vert_Section").value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)  'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS))
            'rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal"
            rsSurveyData.Fields("Calculated").value = 1
            
            rsSurveyData.Fields("Lat_Deg").value = LatDeg
            rsSurveyData.Fields("Lat_Min").value = LatMin
            rsSurveyData.Fields("Lat_Sec").value = LatSec
            rsSurveyData.Fields("Long_Deg").value = LongDeg
            rsSurveyData.Fields("Long_Min").value = LongMin
            rsSurveyData.Fields("Long_Sec").value = LongSec
            
            
            rsSurveyData.Update
            
            rsSurveyDataUOM.Fields("Azimuth").value = oNewPoint.Azimuth
            rsSurveyDataUOM.Fields("Inclination").value = oNewPoint.Inclination
            rsSurveyDataUOM.Fields("TVDRT").value = oNewPoint.TrueVerticalDepth
            rsSurveyDataUOM.Fields("TVDSS").value = oNewPoint.TrueVerticalDepth - dblRigRT   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
            rsSurveyDataUOM.Fields("Local_Y").value = oNewPoint.NorthSouth    'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
            rsSurveyDataUOM.Fields("Local_X").value = oNewPoint.EastWest      'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
            rsSurveyDataUOM.Fields("Build_Rate").value = oNewPoint.BuildRate  'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
            rsSurveyDataUOM.Fields("Walk_Rate").value = oNewPoint.TurnRate    'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
            rsSurveyDataUOM.Fields("UTM_Y").value = oNewPoint.Northing        'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
            rsSurveyDataUOM.Fields("UTM_X").value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
            rsSurveyDataUOM.Fields("DLS").value = oNewPoint.DogLegSeverity    'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
            rsSurveyDataUOM.Fields("Vert_Section").value = oNewPoint.VerticalSection   'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
            'rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
            rsSurveyDataUOM.Fields("Calculated").value = 1
            
            pgrSurveyProgress.value = rsSurveyDataUOM.AbsolutePosition
            
         End If
      
         rsSurveyDataUOM.MoveNext
      End If
      
      
'      'Look for next point
'      sBookCurrent = ""
'      rsSurveyDataUOM.MoveNext
'
'      If Not rsSurveyDataUOM.EOF Then
'         Do While Not rsSurveyDataUOM.EOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value = "Int"
'            rsSurveyDataUOM.MoveNext
'         Loop
'         If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
'            sBookCurrent = rsSurveyDataUOM.Bookmark
'         End If
'      End If
'
'
'      If sBookCurrent <> "" Then
'         dMeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").Value  'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'         dInclination = rsSurveyDataUOM.Fields("Inclination").Value     'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
'         dAzimuth = rsSurveyDataUOM.Fields("Azimuth").Value             'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'
'         If SurveyCalculation(dMeasuredDepth, dInclination, dAzimuth, oPointAbove, oNewPoint) = 0 Then
'
'            rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
'
'            'oNewPoint.TrueVerticalDepth = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
'            rsSurveyData.Fields("TVDRT").Value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
'            rsSurveyData.Fields("TVDSS").Value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS))
'            rsSurveyData.Fields("Local_Y").Value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)        'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS))
'            rsSurveyData.Fields("Local_X").Value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)          'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW))
'            rsSurveyData.Fields("Build_Rate").Value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)   'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild))
'            rsSurveyData.Fields("Walk_Rate").Value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)   'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn))
'            rsSurveyData.Fields("UTM_Y").Value = oNewPoint.Northing     'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
'            rsSurveyData.Fields("UTM_X").Value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
'            rsSurveyData.Fields("DLS").Value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)      'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL))
'            rsSurveyData.Fields("Vert_Section").Value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)  'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS))
'            rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal"
'
'            rsSurveyData.Update
'
'
'            rsSurveyDataUOM.Fields("TVDRT").Value = oNewPoint.TrueVerticalDepth
'            rsSurveyDataUOM.Fields("TVDSS").Value = oNewPoint.TrueVerticalDepth - dblRigRT   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
'            rsSurveyDataUOM.Fields("Local_Y").Value = oNewPoint.NorthSouth    'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
'            rsSurveyDataUOM.Fields("Local_X").Value = oNewPoint.EastWest      'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
'            rsSurveyDataUOM.Fields("Build_Rate").Value = oNewPoint.BuildRate  'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
'            rsSurveyDataUOM.Fields("Walk_Rate").Value = oNewPoint.TurnRate    'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
'            rsSurveyDataUOM.Fields("UTM_Y").Value = oNewPoint.Northing        'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
'            rsSurveyDataUOM.Fields("UTM_X").Value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
'            rsSurveyDataUOM.Fields("DLS").Value = oNewPoint.DogLegSeverity    'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
'            rsSurveyDataUOM.Fields("Vert_Section").Value = oNewPoint.VerticalSection   'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
'            rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
'
'         Else
'            'SurveyCalculation
'         End If
'
'         sBookAbove = sBookCurrent
'      End If
   Loop
   
   pgrSurveyProgress.value = pgrSurveyProgress.Max
   
   
   RWEB_Open
   'Set oRS.ActiveConnection = cnRweb
   'oRS.UpdateBatch
   'Set oRS.ActiveConnection = Nothing
   Set rsSurveyData.ActiveConnection = cnRweb
   rsSurveyData.UpdateBatch
   Set rsSurveyData.ActiveConnection = Nothing
   RWEB_Close
   
   CalculateMinMaxDepths
   
   SetupGridRecordSet
   
exit_sub:
   
   RWEB_Close
   ReleaseObject ors
   ReleaseObject oPointAbove
   ReleaseObject oNewPoint
   
   pgrSurveyProgress.Enabled = False
   pgrSurveyProgress.Visible = False
   
   Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdCalculateAll()"
   Resume exit_sub
Resume
End Sub


Private Sub cmdClose_Click()
   Unload Me
End Sub


Private Sub cmdDeleteSurvey_Click()
Dim li_Return As Integer
Dim sSql As String
Dim ls_Msg As String
Dim bContinueDelete As Boolean
    
On Error GoTo err_handler
    
   
   ls_Msg = "Delete this Survey file '" & ms_SurveyName & "'?"
   bContinueDelete = False
    
   bContinueDelete = (MsgBox(ls_Msg, vbYesNo + vbQuestion, "Delete Survey File") = vbYes)
   
   If bContinueDelete And (chkDefinitive.value = vbChecked) Then
      ls_Msg = "The Survey file '" & ms_SurveyName & "' is the Definitive Survey." & vbCrLf & vbCrLf
      ls_Msg = ls_Msg & "Are you ABSOLUTELY sure you want to continue the deletion?"
      bContinueDelete = (MsgBox(ls_Msg, vbYesNo + vbQuestion, "Delete Survey File") = vbYes)
   End If
    
   If bContinueDelete Then
      Screen.MousePointer = vbHourglass
      ShowStatus ("Deleting Survey...")
       
      bSavingData = True

      'Delete Survey Lines
      sSql = "DELETE FROM Dir_Survey_Station WHERE Dir_Survey_ID = " & SqlChar(sSurveyID)
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
      
      'Delete Survey Header
      sSql = "DELETE FROM Dir_Survey_Hdr WHERE Dir_Survey_ID = " & SqlChar(sSurveyID)
      RWEB_Open
      cnRweb.Execute sSql
      RWEB_Close
       
      'refresh treeview
      'db_Load_Main
      sSurveyID = ""
      InitForm 'SetupTreeView
      
      'If Not (mrs_Main.EOF And mrs_Main.BOF) Then
      If (lvwSurvey.ListItems.Count > 0) Then
         'lstSurvey.ListItems(1).Selected = True
         lvwSurvey_ItemClick lvwSurvey.ListItems(1)
      Else
         ls_Msg = "There are no Survey Files for this well, would you like to create one?"
         li_Return = MsgBox(ls_Msg, vbInformation + vbYesNo, "Create Survey File?")
         If (li_Return = vbYes) Then
         '   ms_Tag = "root"
            cmdAddSurvey_Click
         Else
             Unload Me
         End If
      End If
   End If
   
exit_sub:
   bSavingData = False
   RWEB_Close
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdDeleteSurvey_Click"
   Resume exit_sub
   Resume
End Sub


Private Sub cmdExport_Click()
   dbgSurveyData.ExportToDelimitedFile App.Path & "\ZSurveySample.csv", dbgAllRows, ","
End Sub



Private Sub cmdImportSurvey_Click()
'Dim bUpdate As Boolean
'Dim oImport As frmImportSurvey
Dim oImport As PDSIImport.StdFunctions

'   Screen.MousePointer = vbHourglass
'
'   Set oImport = New frmImportSurvey
'   oImport.sSurveyID = sSurveyID
'   oImport.sSurveyTypeID = dbSurveyType.Columns(0).Value
'
'   'oImport.InitForm
'
'   oImport.Show vbModal, Me
'   bUpdate = oImport.bDataProcessed
'
'   'frmImportSurvey.Show vbModal, Me
'   'bUpdate = frmImportSurvey.bDataProcessed
'
'   'ReleaseObject frmImportSurvey
'   ReleaseObject oImport
   
   
   Set oImport = New PDSIImport.StdFunctions
   oImport.ImportGeoPosition = True    'AS-20140430
   
   With oImport
      .connectionString = cnRweb.connectionString
      .WellID = Current.Well.ID
      .WellName = Current.Well.Name
      .HoleID = Current.Well.HoleID
      .UserSet = Cur_UserSet
      .UnitStr = Cur_DisplayUnit
      .RWEB_Path = sLocalPath 'App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = bWriteOK And modMain.blnWriteSurveys
      .Sec_Level = Sec_Level '2 'ops_user
      .userId = gUserID
      .UserName = gUserName
      .SetHelp App.HelpFile '"D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      .surveyId = sSurveyID
      .SurveyTypeID = dbSurveyType.Columns(0).value
      
      .Import wzSurveyData
   End With
   ReleaseObject oImport
   
   DoEvents
   
   CalculateMinMaxDepths
   
   Screen.MousePointer = vbHourglass

   SetupGridRecordSet
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub


Private Sub cmdInsertPoint_Click()
Dim sSql As String
Dim lNextSeq As Long
Dim sNewStationID As String
Dim ors As ADODB.Recordset
Dim dblBaseMD As Double

'Dim lVar As Long
'Dim sngRowTop As Single
'Dim lnFirstRow As Long
'
'   On Error GoTo err_handler
'   lnFirstRow = CLng(dbgSurveyData.FirstRow)
'
'   lNextSeq = dbgSurveyData.Columns(13).Value
'
'   sSQL = "UPDATE Dir_Survey_Station "
'   sSQL = sSQL & " SET Station_Seq=Station_Seq+1 "
'   sSQL = sSQL & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
'   sSQL = sSQL & " AND Station_Seq >= " & lNextSeq
'   RWEB_Open
'   cnRweb.Execute sSQL, lVar
'
'   lNextSeq = lNextSeq '+ 1
'
'
'   DoEvents
''   dbgSurveyData.FirstRow = CStr(lnFirstRow)
'   dbgSurveyData.Bookmark = MakeBookmark(rsSurveyData.AbsolutePosition)
''   Debug.Print "->dbgSurveyData.Bookmark=" & dbgSurveyData.Bookmark
   
Dim oAddPoint As frmSurveyAddPoint

         Set oAddPoint = New frmSurveyAddPoint
         
         With oAddPoint
            .dblMeasuredDepth = 0
            .dblAzimuth = 0
            .dblInclination = 0
            
            .nDecMD = nDecMD
            .nDecAz = nDecAz
            .nDecInc = nDecInc
            
            .Init_AddSurveyPointMode
            .Show vbModal, Me
            
            
            If .bOK Then
               dblBaseMD = cu.storeY("Dir_Survey_Station", "Survey_Depth", oAddPoint.dblMeasuredDepth)
               sSql = "SELECT MIN(Station_Seq) FROM Dir_Survey_Station "
               sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
               sSql = sSql & " AND Survey_Depth > " & dblBaseMD
               'sSQL = sSQL & ""
               RWEB_Open
               Set ors = New ADODB.Recordset
               ors.open sSql, cnRweb
               lNextSeq = 1
               If ors.State = adStateOpen Then
                  If Not IsNull(ors.Fields(0).value) Then
                     lNextSeq = ors.Fields(0).value
                  Else
                     sSql = "SELECT MAX(Station_Seq) FROM Dir_Survey_Station "
                     sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
                     Set ors = New ADODB.Recordset
                     ors.open sSql, cnRweb
                     If Not IsNull(ors.Fields(0).value) Then
                        lNextSeq = ors.Fields(0).value
                     End If
                  End If
               End If
               
               sSql = "UPDATE Dir_Survey_Station SET Station_Seq=Station_Seq+1"
               sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
               sSql = sSql & " AND Station_Seq >= " & lNextSeq
               RWEB_Open
               cnRweb.Execute sSql
               
               sNewStationID = CreateGUID
               sSql = "INSERT INTO Dir_Survey_Station (Station_ID,Dir_Survey_ID,Station_Seq,Survey_Depth,Inclination,Azimuth)"
               sSql = sSql & " VALUES ("
               sSql = sSql & " " & SqlChar(sNewStationID)
               sSql = sSql & "," & SqlChar(sSurveyID)
               sSql = sSql & "," & lNextSeq
               sSql = sSql & "," & cu.storeY("Dir_Survey_Station", "Survey_Depth", oAddPoint.dblMeasuredDepth)
               sSql = sSql & "," & cu.storeY("Dir_Survey_Station", "Inclination", oAddPoint.dblInclination)
               sSql = sSql & "," & cu.storeY("Dir_Survey_Station", "Azimuth", oAddPoint.dblAzimuth)
               sSql = sSql & " )"
               RWEB_Open
               cnRweb.Execute sSql
               DoEvents
            '
               SetupGridRecordSet sNewStationID
               
               'AS-20140505
               If MOD_AS_20140505 Then
                  UnsetCalculatedStateFromPoint
               Else
                  CalculateFromPoint
               End If
               
            End If
         End With
         
exit_sub:
   ReleaseObject ors
   RWEB_Close
   ReleaseObject oAddPoint
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdInsertPoint()"
   Resume exit_sub
Resume
End Sub


Private Sub cmdInterpolate_Click()
Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim ors As ADODB.Recordset
Dim bUseTieInPoint As Boolean
'Dim sFmt As String

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   If Me.ActiveControl.Name = "dbgSurveyData" Then
      dbgSurveyData.Update
      If bNeedToRecalc Then
         CalculateFromPoint
      End If
   End If
   
   'If nRoundDec > 0 Then
   '   sFmt = "0." & String$(nRoundDec, "0")
   'Else
   '   sFmt = "0"
   'End If
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oPointBelow = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      If IsNumeric(txtSurvey(15).Text) Then
         .VerticalSectionAzimuth = CDbl(txtSurvey(15).Text)
      End If
      .DogLegDistance = 0 '30
      If IsNumeric(txtSurvey(11).Text) Then
         .DogLegDistance = CDbl(txtSurvey(11).Text)
      End If
      
      .DogLegUnit = 0   'm
      If cu.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
      End If
   End With
   
   Set ors = rsSurveyData.Clone
   ors.Bookmark = val(dbgSurveyData.Bookmark)
   ors.Filter = ""
   ors.Find "Station_ID=" & SqlChar(sCurrStationID)
   
   On Error Resume Next
   ors.MovePrevious
   bUseTieInPoint = False
   If ors.BOF Then
      bUseTieInPoint = True
   End If
   On Error GoTo err_handler
   
   If Not bUseTieInPoint Then
      oPointAbove.MeasuredDepth = cu.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value)
      oPointAbove.Inclination = cu.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointAbove.Azimuth = cu.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = cu.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = cu.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = cu.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointAbove.EastWest = cu.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = cu.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = cu.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = cu.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointAbove.Northing = ors.Fields("UTM_Y").value
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointAbove.Easting = ors.Fields("UTM_X").value
      End If
   Else
      If IsNumeric(txtSurvey(16).Text) Then
         oPointAbove.MeasuredDepth = txtSurvey(16).Text
      End If
      If IsNumeric(txtSurvey(17).Text) Then
         oPointAbove.Inclination = txtSurvey(17).Text
      End If
      If IsNumeric(txtSurvey(18).Text) Then
         oPointAbove.Azimuth = txtSurvey(18).Text
      End If
      If IsNumeric(txtSurvey(19).Text) Then
         oPointAbove.TrueVerticalDepth = txtSurvey(19).Text
      End If
      'If Not IsNull(oRS.Fields("Vert_Section").Value) Then
      '   oPointAbove.VerticalSection = oRS.Fields("Vert_Section").Value
      'End If
      
      'If Not IsNull(oRS.Fields("Local_Y").Value) Then
      '   oPointAbove.NorthSouth = oRS.Fields("Local_Y").Value
      'End If
      'If Not IsNull(oRS.Fields("Local_X").Value) Then
      '   oPointAbove.EastWest = oRS.Fields("Local_X").Value
      'End If
      'If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
      '   oPointAbove.TurnRate = oRS.Fields("Walk_Rate").Value
      'End If
      'If Not IsNull(oRS.Fields("Build_Rate").Value) Then
      '   oPointAbove.BuildRate = oRS.Fields("Build_Rate").Value
      'End If
      'If Not IsNull(oRS.Fields("DLS").Value) Then
      '   oPointAbove.DogLegSeverity = oRS.Fields("DLS").Value
      'End If
      If IsNumeric(txtSurvey(20).Text) Then
         oPointAbove.Northing = dblNorthing + CDbl(txtSurvey(20).Text)
      End If
      If IsNumeric(txtSurvey(21).Text) Then
         oPointAbove.Easting = dblEasting + CDbl(txtSurvey(21).Text)
      End If
   End If
   
   'Position Cursor as current record
   If bUseTieInPoint Then
      ors.MoveFirst
   Else
      ors.MoveNext
   End If
   
   'Position Cursor as point below record
   ors.MoveNext
   
      oPointBelow.MeasuredDepth = cu.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value)
      oPointBelow.Inclination = cu.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointBelow.Azimuth = cu.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointBelow.TrueVerticalDepth = cu.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointBelow.VerticalSection = cu.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointBelow.NorthSouth = cu.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointBelow.EastWest = cu.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointBelow.TurnRate = cu.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointBelow.BuildRate = cu.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointBelow.DogLegSeverity = cu.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointBelow.Northing = ors.Fields("UTM_Y").value
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointBelow.Easting = ors.Fields("UTM_X").value
      End If
   
Dim dblDepth As Double
Dim lDepthType As Long
Dim iDepthType As Integer

'   If dbgSurveyData.Col = 3 Then
'      iDepthType = 1 'Use TVD as source
'      dblDepth = dbgSurveyData.Columns(3).Value
'   Else
      iDepthType = 0 'Use MD as source
      dblDepth = dbgSurveyData.Columns(0).value
'   End If
   
   If Interpolate(dblDepth, iDepthType, oPointAbove, oPointBelow, oNewPoint) = 0 Then
'      oNewPoint.MeasuredDepth = Format$(TruncateValue(oNewPoint.MeasuredDepth, nRoundDec), sFmt)
'      oNewPoint.Inclination = Format$(TruncateValue(oNewPoint.Inclination, nRoundDec), sFmt)
'      oNewPoint.Inclination = Format$(TruncateValue(oNewPoint.Inclination, nRoundDec), sFmt)
      
      'oNewPoint.TrueVerticalDepth = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
      oNewPoint.TrueVerticalDepth = oNewPoint.TrueVerticalDepth
      'dbgSurveyData.Columns(0).Value = Format$(TruncateValue(oNewPoint.MeasuredDepth, nDecMD), sFmtMD)
      dbgSurveyData.Columns(0).value = oNewPoint.MeasuredDepth
      'dbgSurveyData.Columns(1).Value = Format$(TruncateValue(oNewPoint.Inclination, nDecInc), sFmtInc)
      dbgSurveyData.Columns(1).value = oNewPoint.Inclination
      'dbgSurveyData.Columns(2).Value = Format$(TruncateValue(oNewPoint.Azimuth, nDecAz), sFmtAz)
      dbgSurveyData.Columns(2).value = oNewPoint.Azimuth
      'dbgSurveyData.Columns(3).Value = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
      dbgSurveyData.Columns(3).value = oNewPoint.TrueVerticalDepth
      'dbgSurveyData.Columns(4).Value = Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
      dbgSurveyData.Columns(4).value = oNewPoint.TrueVerticalDepth - dblRigRT
      'dbgSurveyData.Columns(5).Value = Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
      dbgSurveyData.Columns(5).value = oNewPoint.NorthSouth
      'dbgSurveyData.Columns(6).Value = Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
      dbgSurveyData.Columns(6).value = oNewPoint.EastWest
      'dbgSurveyData.Columns(7).Value = Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
      dbgSurveyData.Columns(7).value = oNewPoint.BuildRate
      'dbgSurveyData.Columns(8).Value = Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
      dbgSurveyData.Columns(8).value = oNewPoint.TurnRate
      'dbgSurveyData.Columns(9).Value = Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
      dbgSurveyData.Columns(9).value = oNewPoint.Northing
      'dbgSurveyData.Columns(10).Value = Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
      dbgSurveyData.Columns(10).value = oNewPoint.Easting
      'dbgSurveyData.Columns(11).Value = Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
      dbgSurveyData.Columns(11).value = oNewPoint.DogLegSeverity
      'dbgSurveyData.Columns(12).Value = Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
      dbgSurveyData.Columns(12).value = oNewPoint.VerticalSection
   
      dbgSurveyData.Columns(15).value = "Interpolated"
      dbgSurveyData.Columns(16).value = "Calculated"
   
      dbgSurveyData.Update
   Else
      'SurveyCalculation
   End If
   
   
exit_sub:
   ReleaseObject ors
   ReleaseObject oPointAbove
   ReleaseObject oPointBelow
   ReleaseObject oNewPoint
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdInterpolate()"
   Resume exit_sub
Resume
End Sub




'Private Sub Command1_Click()
'End Sub
'
'
'Private Sub CRViewer1_CloseButtonClicked(UseDefault As Boolean)
'
'End Sub

Private Sub dbContractorName_AfterColUpdate(ByVal ColIndex As Integer)
   dbContractorName_DataChanged = True
    mvarServiceCoID = dbContractorName.Columns(0).value

End Sub

'Private Sub dbContractorName_AfterUpdate()
''    dbContractorName_DataChanged = True
'
'End Sub

Private Sub dbContractorName_Change()
'    cmdSaveHeader.Enabled = True
'    dbContractorName_DataChanged = True
End Sub

Private Sub dbContractorName_ComboSelect(ByVal ColIndex As Integer)
    mvarServiceCoID = dbContractorName.Columns(0).value
    dbContractorName_DataChanged = True
'    cmdSaveHeader.Enabled = True

    'Change the Tool Specifications available by rebuilding the grid column
    'GridFields("LU_Tool_ID").WhereVariable = sqlchar(mvarServiceCoId)
    'BuildGridColumn GridFields("LU_Tool_ID")
    
End Sub


Private Sub dbContractorName_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyDelete Then
      KeyCode = 0
   End If
'MsgBox "KeyCode: " & KeyCode

End Sub

'Private Sub dbContractorName_KeyPress(KeyAscii As Integer)
''MsgBox "Key: " & KeyAscii
'
'End Sub
'
'Private Sub dbContractorName_LostFocus()
''   dbContractorName_DataChanged = True
'   If mvarServiceCoID <> dbContractorName.Columns(0).Value Then
'      dbContractorName_DataChanged = True
'      mvarServiceCoID = dbContractorName.Columns(0).Value
'   End If
'End Sub

Private Sub dbgSurveyData_AfterColUpdate(ByVal ColIndex As Integer)

   On Error GoTo exit_sub
   
   'AS-20160113 because adding a new row process still in datagrid,
   'meanwhile rsSurveyData current focused is in last selected row
   If bAddRow Then Exit Sub
   
   If ColIndex = 0 Or ColIndex = 1 Or ColIndex = 2 Then
      'MsgBox "AfterColUpdate - Measure Depth"
      
'      If dbgSurveyData.Columns(0).CellValue(dbgSurveyData.RowBookmark(dbgSurveyData.row)) = 1 Then
'      End If
'x      If dbgSurveyData.Columns(0).Text <> "" And dbgSurveyData.Columns(1).Text <> "" And dbgSurveyData.Columns(2).Text <> "" Then
      
         'dbgSurveyData.Update
         bNeedToRecalc = True
         If rsSurveyData.Fields("Survey_Entry_Type").value <> "Man" Then
            rsSurveyData.Fields("Survey_Entry_Type").value = "Man"
         End If
         If rsSurveyDataUOM.Fields("Survey_Entry_Type").value <> "Man" Then
            rsSurveyDataUOM.Fields("Survey_Entry_Type").value = "Man"
         End If
         
         'CalculateFromPoint
         
         'If dbgSurveyData.Columns(15).Value = "Normal" Then
         '   lBackColor = vbYellow
         '   cmdCalcPoint_Click
         'ElseIf dbgSurveyData.Columns(15).Value = "Interpolated" Then
         '   cmdInterpolate_Click
         'End If
'x      End If
   End If

exit_sub:
   Exit Sub
End Sub

Private Sub dbgSurveyData_AfterDelete()
   If MOD_AS_20140505 Then
      'AS-20140505
      UnsetCalculatedStateFromPoint
   Else
      CalculateFromPoint
   End If
End Sub

Private Sub dbgSurveyData_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
Dim oClone As ADODB.Recordset
Dim oBK As String

On Error GoTo exit_sub
'MsgBox "BeforeColUpdate"
'Print OldValue
   If dbgSurveyData.AddNewMode = dbgAddNewPending Then
      'New Row
      'Existing Row
      If ColIndex = 13 Then   'Station #
         GoTo exit_sub
      End If
      
'      If ColIndex <> 0 Then   'Must be MeasuredDepth
'         GoTo exit_sub
'      End If
      
      Set oClone = rsSurveyDataUOM.Clone
      If oClone.EOF And oClone.BOF Then
         GoTo exit_sub
      End If
      
      oClone.MoveLast '= CLng(dbgSurveyData.Bookmark)
      'oClone.MovePrevious
      If oClone.Fields("Survey_Depth").value >= CDbl(dbgSurveyData.Columns(0).value) Then
         MsgBox "Measured Depth value must be greater than " & oClone.Fields("Survey_Depth").value
         Cancel = True
      End If
   Else
      'Existing Row
'      If ColIndex <> 0 Then   'Must be MeasuredDepth
'         GoTo exit_sub
'      End If
      
      If ColIndex <> 0 Then   'Must be MeasuredDepth
      
         If IsEmpty(dbgSurveyData.Columns(0).value) Then
            GoTo exit_sub
         End If
         
         If dbgSurveyData.Columns(0).value = "" Then
            GoTo exit_sub
         End If
      End If
      
      Set oClone = rsSurveyDataUOM.Clone
      oClone.AbsolutePosition = CLng(dbgSurveyData.Bookmark)
      oClone.MovePrevious
      If oClone.Fields("Survey_Depth").value >= CDbl(dbgSurveyData.Columns(0).value) Then
         MsgBox "Measured Depth value must be greater than " & oClone.Fields("Survey_Depth").value
         Cancel = True
      End If
   End If

exit_sub:
   ReleaseObject oClone
   

End Sub

Private Sub dbgSurveyData_BeforeInsert(Cancel As Integer)
'MsgBox "Before Insert"
   bAddRow = True
End Sub

Private Sub dbgSurveyData_BeforeRowColChange(Cancel As Integer)
'   If LastRow <> dbgSurveyData.row Then
'      If dbgSurveyData.DataChanged Then
'         dbgSurveyData.Update
'         If dbgSurveyData.Columns(15).Value = "Normal" Then
'            cmdCalcPoint_Click
'         ElseIf dbgSurveyData.Columns(15).Value = "Interpolated" Then
'            cmdInterpolate_Click
'         End If
'      End If
'   End If

End Sub


Private Sub dbgSurveyData_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
Dim bDontApplyColor As Boolean
Dim lVar As Long

'   If sSurveyHoleID <> HoleId Then
'      Exit Sub
'   End If
   If rsSurveyData Is Nothing Then
      Exit Sub
   End If
  
   bDontApplyColor = False
   
   lVar = 0
   If dbgSurveyData.SelBookmarks.Count > 0 Then
      For lVar = 0 To dbgSurveyData.SelBookmarks.Count - 1
         If dbgSurveyData.SelBookmarks(lVar) = Bookmark Then
            bDontApplyColor = True
         End If
      Next
   End If
   
   rsSurveyData.AbsolutePosition = CLng(Bookmark)

'      CellStyle.ForeColor = vbBlack '&H800000    'Dark Blue
   
   
   'Imported
   If rsSurveyData.Fields("Survey_Entry_Type").value = "Imp" Then
      If Not bDontApplyColor Then
         CellStyle.BackColor = &HC0E0FF   'Orange
         'CellStyle.ForeColor = &H800000    'Dark Blue
      End If
      CellStyle.Locked = True
   End If

   'TieIn
   If rsSurveyData.AbsolutePosition = 1 Then
      If Not bDontApplyColor Then
         CellStyle.BackColor = &HC0FFC0 'vbGreen '&HC0E0FF
         'CellStyle.ForeColor = &H8000& 'Green
      End If
      'RowStyle.BackColor = &HC0FFC0 'vbGreen '&HC0E0FF
      If Not (Col = 15 Or Col = 16) Then
            'Col=15 - Point Type /Normal/Interpolated/Extrapolated
            'Col=16 - 'Entry Type /Manula/Import/Calculated
         CellStyle.Locked = False
      Else
         CellStyle.Locked = True
      End If
'      dbgSurveyData.Columns(Col).Locked = False
      'RowStyle.Locked = True
   Else
      If lBackColor <> 0 Then
         CellStyle.BackColor = lBackColor
      End If
      'If Col = 3 Then   'TVDRT
      '   CellStyle.Locked = False
      'Else
      '   CellStyle.Locked = True
      '   'CellStyle.BackColor = &HC0E0FF
      'End If
      
      'If Col >= 3 Or Col = 15 Or Col = 16 Then
      If Col < 3 Or Col = 14 Or Col = 13 Or Col = 19 Then 'Depth/Inclination/Azimuth/Comments/Station#/SurveyType
         CellStyle.Locked = False
         'CellStyle.BackColor = vbGreen
            'Col=14 - Comments
            'Col=15 - Point Type /Normal/Interpolated/Extrapolated
            'Col=16 - 'Entry Type /Manual/Import/Calculated
         'CellStyle.ForeColor = vbWindowText
      
      Else
         CellStyle.Locked = True
         'CellStyle.ForeColor = vb3DFace
         'CellStyle.BackColor = vb3DFace
      End If
   
      If rsSurveyData.Fields("Survey_Point_Type_ID").value = "Int" Then
         If lBackColor <> 0 Then
            CellStyle.BackColor = vbMagenta 'lBackColor
            CellStyle.ForeColor = &H808000    'Dark Cyan
         Else
            If Not bDontApplyColor Then
               CellStyle.BackColor = &HFFFFC0  'vbBlue
               'CellStyle.ForeColor = &H808000    'Dark Cyan
            End If
         End If
      
         If (Col <> 14) And (Col <> 13) And (Col <> 19) Then 'Comments/Station#/SurveyType
            CellStyle.Locked = True
         Else
            CellStyle.Locked = False
         End If
      End If
   
   End If

   If (sSurveyHoleID <> Current.Well.HoleID) Or ((Not bWriteOK) Or (Not modMain.blnWriteSurveys)) Then
      If Not bDontApplyColor Then
         CellStyle.ForeColor = &H808080  '&HFFFFC0  'vbBlue
      End If
      CellStyle.Locked = True
   End If

'   dbgSurveyData.SelectedForeColor = vbHighlightText

End Sub

Private Sub dbgSurveyData_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid80.StyleDisp)
'   On Error GoTo err_handler
   'Not current Hole
'   If sSurveyHoleID <> HoleId Then
'      RowStyle.BackColor = &HC0C0C0 '&HFFFFC0  'vbBlue
'      RowStyle.Locked = True
'   End If
'
'   rsSurveyData.AbsolutePosition = CLng(Bookmark)
'
'   'Imported
'   If rsSurveyData.Fields("Survey_Entry_Type").Value = "Imp" Then
'      RowStyle.BackColor = &HC0E0FF
'      RowStyle.Locked = True
'   End If
'
'   'rsSurveyData.AbsolutePosition = CLng(Bookmark)
'
'   'TieIn
'   If rsSurveyData.AbsolutePosition = 1 Then
'      RowStyle.BackColor = &HC0FFC0 'vbGreen '&HC0E0FF
'      RowStyle.Locked = False
'      'RowStyle.Locked = True
'   End If
'
'   'Interpolated
'   If rsSurveyData.Fields("Survey_Point_Type_ID").Value = "Int" Then
'      RowStyle.BackColor = &HFFFFC0  'vbBlue
'      RowStyle.Locked = False 'True
'   End If
'
'   Exit Sub
'
''   If dbgSurveyData.Columns(16).Value = "Imported" Then
''      RowStyle.BackColor = &HC0E0FF
''      RowStyle.Locked = True
''   End If
''
''   If dbgSurveyData.Columns(15).Value = "Interpolated" Then
''      RowStyle.BackColor = vbBlue '&HC0E0FF
''      RowStyle.Locked = True
''   End If
'
'err_handler:
'   Exit Sub
End Sub


Private Sub dbgSurveyData_GotFocus()
   
   If Not bInAddMode Then
      If Not UpdateSurvey Then
         Exit Sub
      Else
      End If
   End If
   
   If bInAddMode Then
      If ValidateSurvey Then
         If InsertSurvey Then
            'cmdAddSurvey.Enabled = True
            'cmdDeleteSurvey.Enabled = True
            
            'InitForm
            ShowAvailableSurveys
            ShowSurvey
         End If
      Else
         Exit Sub
      End If
   End If
End Sub


Private Sub dbgSurveyData_LostFocus()
   If dbgSurveyData.DataChanged Then
      On Error Resume Next
      dbgSurveyData.Update
      'DoEvents
      If bNeedToRecalc Then
         CalculateFromPoint
      End If
      
      If Err.Number <> 0 Then
          dbgSurveyData.SetFocus
      End If
   End If
End Sub

Private Sub dbgSurveyData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   bOkToDrag = False
   
   If Y < dbgSurveyData.RowTop(0) Then
      Exit Sub
   End If

   If Button = vbLeftButton And dbgSurveyData.MarqueeStyle = dbgHighlightRow Then
      bOkToDrag = True
   End If
End Sub

Private Sub dbgSurveyData_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If bOkToDrag Then
      If Button = vbLeftButton Then
         dbgSurveyData.OLEDrag
      End If
   End If
End Sub

Private Sub dbgSurveyData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   bOkToDrag = False
End Sub

Private Sub dbgSurveyData_OLECompleteDrag(Effect As Long)
   If Effect <> vbDropEffectNone Then
      If dbgSurveyData.SelBookmarks.Count > 200 Then
         MsgBox "Only the first 200 lines were copied.", vbInformation + vbMsgBoxSetForeground + vbSystemModal
      End If
   End If
'   Effect = vbDropEffectCopy 'Move 'Copy
End Sub

Private Sub dbgSurveyData_OLEDragDrop(ByVal Data As TrueDBGrid80.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
'MsgBox "OleDragDrop"
End Sub

Private Sub dbgSurveyData_OLESetData(ByVal Data As TrueDBGrid80.DataObject, DataFormat As Integer)
'MsgBox "OleSetData"
End Sub

Private Sub dbgSurveyData_OLEStartDrag(ByVal Data As TrueDBGrid80.DataObject, AllowedEffects As Long)
Dim lCol As Long
'MsgBox "OleStartDrag"
Dim vData
'Set vData = Data.GetData(0)
Dim sTxt As String
Dim sUnitTxt As String
Dim iOfs As Long
Dim sCap As String
Dim lRow As Long
Dim oBookMark As String
Dim sBuff As String
Dim nCols As Long
Dim nSelectedCount As Long
Dim lBookMark As Long
Dim bColVisible() As Boolean

   AllowedEffects = vbDropEffectCopy
   Data.Clear
'   Data.SetData "", vbCFText
'
'Exit Sub
   
   If IsNull(dbgSurveyData.Bookmark) Then
      bOkToDrag = False
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   'oBookMark = dbgSurveyData.Bookmark
   
   'Headings
   sTxt = ""
   sUnitTxt = ""
   
   nCols = dbgSurveyData.Columns.Count - 1
   
   ReDim bColVisible(nCols)
   
   For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
      If dbgSurveyData.Columns(lCol).Visible Then
         bColVisible(lCol) = True
         
         sCap = dbgSurveyData.Columns(lCol).Caption
         iOfs = InStr(1, sCap, "(")
         If iOfs > 0 Then
            sTxt = sTxt & Trim$(Left$(sCap, iOfs - 1)) & vbTab
            sUnitTxt = sUnitTxt & Trim$(Mid$(sCap, iOfs)) & vbTab
         Else
            sTxt = sTxt & sCap & vbTab
            sUnitTxt = sUnitTxt & "" & vbTab
         End If
      Else
         bColVisible(lCol) = False
      End If
   Next
   sTxt = sTxt & vbCrLf
   sTxt = sTxt & sUnitTxt & vbCrLf
   
      
   nSelectedCount = dbgSurveyData.SelBookmarks.Count
      
   'If dbgSurveyData.SelBookmarks.Count > 0 Then
   If nSelectedCount > 0 Then
      
      nSelectedCount = nSelectedCount - 1
      
      For lRow = 0 To nSelectedCount 'dbgSurveyData.SelBookmarks.Count - 1
         If lRow >= 200 Then
            Exit For
         End If
         'dbgSurveyData.Bookmark = dbgSurveyData.SelBookmarks(lRow)
         With rsSurveyDataUOM
            lBookMark = val(dbgSurveyData.SelBookmarks(lRow))
            If .Bookmark = lBookMark - 1 Then
               .MoveNext
            Else
               .Bookmark = val(lBookMark)
            End If
            For lCol = 0 To nCols ' dbgSurveyData.Columns.Count - 1
               'If dbgSurveyData.Columns(lCol).Visible Then
               If bColVisible(lCol) Then
               
                  sBuff = ""
                  
                  'If lCol = -1 Then
                  '   sBuff = dbgSurveyData.Columns(lCol).Value
                  'End If
                  
                  Select Case lCol
                     Case 0
                        If Not IsNull(.Fields("Survey_Depth").value) Then
                           sBuff = .Fields("Survey_Depth").value
                        End If
                     Case 1
                        If Not IsNull(.Fields("Inclination").value) Then
                           sBuff = .Fields("Inclination").value
                        End If
                     Case 2
                        If Not IsNull(.Fields("Azimuth").value) Then
                           sBuff = .Fields("Azimuth").value
                        End If
                     Case 3
                        If Not IsNull(.Fields("TVDRT").value) Then
                           sBuff = .Fields("TVDRT").value
                        End If
                     Case 4
                        If Not IsNull(.Fields("TVDSS").value) Then
                           sBuff = .Fields("TVDSS").value
                        End If
                     Case 5
                        If Not IsNull(.Fields("Local_Y").value) Then
                           sBuff = .Fields("Local_Y").value
                        End If
                     Case 6
                        If Not IsNull(.Fields("Local_X").value) Then
                           sBuff = .Fields("Local_X").value
                        End If
                     Case 7
                        If Not IsNull(.Fields("Build_Rate").value) Then
                           sBuff = .Fields("Build_Rate").value
                        End If
                     Case 8
                        If Not IsNull(.Fields("Walk_Rate").value) Then
                           sBuff = .Fields("Walk_Rate").value
                        End If
                     Case 9
                        If Not IsNull(.Fields("UTM_Y").value) Then
                           sBuff = .Fields("UTM_Y").value
                        End If
                     Case 10
                        If Not IsNull(.Fields("UTM_X").value) Then
                           sBuff = .Fields("UTM_X").value
                        End If
                     Case 11
                        If Not IsNull(.Fields("DLS").value) Then
                           sBuff = .Fields("DLS").value
                        End If
                     Case 12
                        If Not IsNull(.Fields("Vert_Section").value) Then
                           sBuff = .Fields("Vert_Section").value
                        End If
                     Case 13
                        If Not IsNull(.Fields("Station_No").value) Then
                           sBuff = .Fields("Station_No").value
                        End If
                     Case 14
                        If Not IsNull(.Fields("Comments").value) Then
                           sBuff = .Fields("Comments").value
                        End If
                     Case 15
                        sBuff = "Normal"
                        If Not IsNull(.Fields("Survey_Point_Type_ID").value) Then
                           If .Fields("Survey_Point_Type_ID").value = "Int" Then
                              sBuff = "Interpolated"
                           ElseIf .Fields("Survey_Point_Type_ID").value = "Ex" Then
                              sBuff = "Extrapolated"
                           End If
                        End If
                     
                     Case 16
                        sBuff = "Manual"
                        If Not IsNull(.Fields("Survey_Entry_Type").value) Then
                           If .Fields("Survey_Entry_Type").value = "Imp" Then
                              sBuff = "Imported"
                           'ElseIf .Fields("Survey_Entry_Type").Value = "Cal" Then
                           '   sBuff = "Calculated"
                           End If
                        End If
                  
                     Case 17  'Latitude
                        If Not IsNull(.Fields("Lat_Deg").value) Then
                            sBuff = Format(Abs(.Fields("Lat_Deg").value), "000")
                        End If
                        sBuff = sBuff & Chr(176) & " " & Format(.Fields("Lat_Min").value, "00") & "' " & Format(.Fields("Lat_Sec").value, "00.000")
                        If Not IsNull(.Fields("Lat_Deg").value) Then
                           If .Fields("Lat_Deg").value < 0 Then
                              sBuff = sBuff & " S" 'outh"
                           Else
                              sBuff = sBuff & " N" 'orth"
                           End If
                        End If
               
                     Case 18   'Longitude
                        If Not IsNull(.Fields("Long_Deg").value) Then
                            sBuff = Format(Abs(.Fields("Long_Deg").value), "000")
                        End If
                        sBuff = sBuff & Chr(176) & " " & Format(.Fields("Long_Min").value, "00") & "' " & Format(.Fields("Long_Sec").value, "00.000")
                        If Not IsNull(.Fields("Long_Deg").value) Then
                            If .Fields("Long_Deg").value < 0 Then
                                sBuff = sBuff & " W" 'est"
                            Else
                                sBuff = sBuff & " E" 'ast"
                            End If
                        End If
                  
                     Case 19   'SurveyType
                        If Not IsNull(.Fields("Survey_Type_ID").value) Then
                            sBuff = GetSurveyType(.Fields("Survey_Type_ID").value)
                        End If
                  
                     Case 20
                        sBuff = ""
                        If Not IsNull(.Fields("Calculated").value) Then
                           If .Fields("Calculated").value <> 0 Then
                              sBuff = "Calculated"
                           End If
                        End If
                  End Select
                  
                  sTxt = sTxt & sBuff & vbTab
               
               'End If  'If dbgSurveyData.Columns(lCol).Visible Then
               End If  'If bColVisible(lCol) Then
            Next
         End With
         
         sTxt = sTxt & vbCrLf
      Next
   Else
      For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
         'If dbgSurveyData.Columns(lCol).Visible Then
         If bColVisible(lCol) Then
            sTxt = sTxt & dbgSurveyData.Columns(lCol).value & vbTab
         End If
      Next
   End If
   Data.SetData sTxt, vbCFText

On Error Resume Next
'   dbgSurveyData.Bookmark = oBookMark
   Screen.MousePointer = vbDefault
End Sub

Private Sub dbgSurveyData_OnAddNew()
'MsgBox ""
End Sub

Private Sub dbgSurveyData_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'   'If LastRow <> dbgSurveyData.row Then
'      If dbgSurveyData.DataChanged Then
'         If dbgSurveyData.Col = 0 Then
'         MsgBox "beep"
'         End If
'      End If
'   'End If

   If bNeedToRecalc Then
      If LastRow <> dbgSurveyData.RowBookmark(dbgSurveyData.row) Then 'dbgSurveyData.row Then
         
         If MOD_AS_20140505 Then
            'AS-20140505
            'instead of calculate all points automatically, now we only
            'change Calculated column to false (uncheck Calculated column)
            UnsetCalculatedStateFromPoint LastRow
         Else
            CalculateFromPoint LastRow
         End If
         
         bNeedToRecalc = False
         
      End If
      'If dbgSurveyData.DataChanged Then
      '   dbgSurveyData.Update
'         If dbgSurveyData.Columns(15).Value = "Normal" Then
'            cmdCalcPoint_Click
'         ElseIf dbgSurveyData.Columns(15).Value = "Interpolated" Then
'            cmdInterpolate_Click
'         End If
      'End If
   End If
End Sub


Private Sub dbgSurveyData_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, non_null As Integer
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

'   Loop over all the columns of the row, storing
'   non-Null values
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            'NewVal = dbgPressures.Columns(i).DefaultValue
       Else
      '   Now store the new values.
          If Not StoreUserData(NewRowBookmark, i, NewVal) Then
          ' Storage of the data has failed.  Delete the
          ' added row using a function, DeleteRow, which
          ' takes a bookmark as an argument.  Also,
          ' indicate that the update has failed by setting
          ' RowCount to 0.
            DeleteRow NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          End If
       End If
    Next i
  
    rsSurveyData.Update
    rsSurveyDataUOM.Update
    bAddRow = False
    DataChanged = True
    DoUpdateBatch

   bInUnboundAddData = True
   
   If MOD_AS_20140505 Then
      'AS-20140505
      UnsetCalculatedStateFromPoint NewRowBookmark
   Else
      CalculateFromPoint NewRowBookmark
   End If
   
   bInUnboundAddData = False
  

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgSurveyData_UnboundAddData"
  Resume exit_sub
End Sub


Private Sub dbgSurveyData_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub


Private Sub dbgSurveyData_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
  Dim ColIndex As Integer, j As Integer
  Dim RowsFetched As Integer, i As Long
  Dim NewPosition As Long, Bookmark As Variant

  On Error GoTo err_handler

Dim lOldMousePtr As Long

   lOldMousePtr = Screen.MousePointer
   Screen.MousePointer = vbHourglass

  RowsFetched = 0
    
  For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
If Not (rsSurveyData Is Nothing) Then
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
        Next j
End If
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
   If NewPosition >= 0 Then
      ApproximatePosition = NewPosition
   End If
   dbgSurveyData.ApproxCount = MaxRow

exit_sub:
   Screen.MousePointer = lOldMousePtr
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgSurveyData_UnboundReadDataEx"
   Resume exit_sub
  
End Sub


Private Sub dbgSurveyData_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer, iColsUpdated As Integer
    Dim oStyle As TrueDBGrid80.Style
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' all values
    iColsUpdated = 0
    For i = 0 To RowBuf.ColumnCount - 1
       If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, _
               RowBuf.value(0, i)) _
            Then
               RowBuf.RowCount = 0 ' Tell the grid the
               Exit Sub            ' update failed, so exit the event.
            Else
               iColsUpdated = iColsUpdated + 1
            End If
       End If
    Next i
    
    If iColsUpdated > 0 Then
      rsSurveyData.Update
      rsSurveyDataUOM.Update
      DataChanged = True
      DoUpdateBatch
      dbgSurveyData.RefreshRow WriteLocation
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgSurveyData_UnboundWriteData"
  Resume Next 'exit_sub
      
End Sub


Private Sub dbSurveyType_AfterColUpdate(ByVal ColIndex As Integer)
    mvarSurveyTypeID = dbSurveyType.Columns(0).value
    dbSurveyType_DataChanged = True

End Sub

Private Sub dbSurveyType_Change()
    dbSurveyType_DataChanged = True
End Sub


Private Sub dbSurveyType_ComboSelect(ByVal ColIndex As Integer)
    mvarSurveyTypeID = dbSurveyType.Columns(0).value
    dbSurveyType_DataChanged = True
End Sub

Private Sub dbSurveyType_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyDelete Then
      KeyCode = 0
   End If
End Sub

'Private Sub dbSurveyType_LostFocus()
'   If mvarSurveyTypeID <> dbSurveyType.Columns(0).Value Then
'      mvarSurveyTypeID = dbSurveyType.Columns(0).Value
'      dbSurveyType_DataChanged = True
'   End If
'End Sub

Private Sub dtpSurveyDate_Change()
   dtpSurveyDate.DataChanged = True
End Sub


Private Sub EnableControls(ByVal bEnable As Boolean)
Dim lBackColor As Long

   
   If bEnable Then
      bEnable = bWriteOK And modMain.blnWriteSurveys
   End If
   
   If bEnable Then
      lBackColor = vbWindowBackground
   Else
      lBackColor = vbButtonFace
   End If
   
   'txtSurvey(0).Enabled = bEnable
   txtSurvey(0).Locked = Not bEnable
   txtSurvey(0).BackColor = lBackColor
   
   'txtSurvey(1).Enabled = bEnable
   txtSurvey(1).Locked = Not bEnable
   txtSurvey(1).BackColor = lBackColor
   
   'txtSurvey(2).Enabled = bEnable
   txtSurvey(2).Locked = Not bEnable
   txtSurvey(2).BackColor = lBackColor
   
   dtpSurveyDate.Enabled = bEnable
   
   dbContractorName.Enabled = bEnable
   dbContractorName.BackColor = lBackColor
   
   dbSurveyType.Enabled = bEnable
   dbSurveyType.BackColor = lBackColor
   
   If bEnable Then
      dbContractorName.ForeColor = vbWindowText
      dbSurveyType.ForeColor = vbWindowText
   Else
      dbContractorName.ForeColor = vbGrayText
      dbSurveyType.ForeColor = vbGrayText
   End If
   
   cboNorthRef.Enabled = bEnable
   cboNorthRef.BackColor = lBackColor
   
   'txtSurvey(7).Enabled = bEnable
   txtSurvey(7).Locked = Not bEnable
   txtSurvey(7).BackColor = lBackColor
   
   'txtSurvey(8).Enabled = bEnable
   txtSurvey(8).Locked = Not bEnable
   txtSurvey(8).BackColor = lBackColor
   
   'txtSurvey(9).Enabled = bEnable
   txtSurvey(9).Locked = Not bEnable
   txtSurvey(9).BackColor = lBackColor
   
   'txtSurvey(10).Enabled = bEnable
   txtSurvey(10).Locked = Not bEnable
   txtSurvey(10).BackColor = lBackColor
   
   'txtSurvey(11).Enabled = bEnable     'CL for Dogleg
   txtSurvey(11).Locked = Not bEnable
'   txtSurvey(11).BackColor = lBackColor
   
   'txtSurvey(12).Enabled = bEnable     'Survey Calc Method - Min Curvature
   txtSurvey(12).Locked = Not bEnable
   
   'txtSurvey(5).Enabled = bEnable      'Dogleg Method - Lubinski
   txtSurvey(5).Locked = Not bEnable
   
   'txtSurvey(14).Enabled = bEnable
   txtSurvey(14).Locked = Not bEnable
   txtSurvey(14).BackColor = lBackColor
   
   'txtSurvey(15).Enabled = bEnable
   txtSurvey(15).Locked = Not bEnable
   txtSurvey(15).BackColor = lBackColor
   
   txtSurvey(16).Enabled = False 'bEnable
   txtSurvey(16).BackColor = lBackColor
   txtSurvey(16).Visible = False
   
   txtSurvey(17).Enabled = False 'bEnable
   txtSurvey(17).BackColor = lBackColor
   txtSurvey(17).Visible = False
   
   txtSurvey(18).Enabled = False 'bEnable
   txtSurvey(18).BackColor = lBackColor
   txtSurvey(18).Visible = False
   
   txtSurvey(19).Enabled = False 'bEnable
   txtSurvey(19).BackColor = lBackColor
   txtSurvey(19).Visible = False
   
   txtSurvey(20).Enabled = False 'bEnable
   txtSurvey(20).BackColor = lBackColor
   txtSurvey(20).Visible = False
   
   txtSurvey(21).Enabled = False 'bEnable
   txtSurvey(21).BackColor = lBackColor
   txtSurvey(21).Visible = False
   
   Label17.Visible = False
   Label18.Visible = False
   Label19.Visible = False
   Label20.Visible = False
   Label21.Visible = False
   Label22.Visible = False
   
   If chkDefinitive.value = vbChecked Then
      chkDefinitive.Enabled = False
   Else
      chkDefinitive.Enabled = bEnable
   End If
   
   'tbrSurvey.Buttons("btnNewSurvey").Enabled = False
   'tbrSurvey.Buttons("btnCopySurvey").Enabled = False
   tbrSurvey.Buttons("btnDeleteSurvey").Enabled = bEnable
   
   If chkDefinitive.value = vbChecked Then
      tbrSurvey.Buttons("btnGlobalUpdate").Enabled = bEnable
   Else
      tbrSurvey.Buttons("btnGlobalUpdate").Enabled = False
   End If
   tbrSurvey.Buttons("btnCalcAllPoints").Enabled = bEnable
   tbrSurvey.Buttons("btnInterpolatePoint").Enabled = bEnable
   tbrSurvey.Buttons("btnExtrapolate").Enabled = bEnable
   tbrSurvey.Buttons("btnImportSurvey").Enabled = bEnable
   tbrSurvey.Buttons("btnExportToExcel").Enabled = bEnable
   tbrSurvey.Buttons("btnInsertPoint").Enabled = bEnable
   
'   fraSurveyHeader.Enabled = bEnable
'   fraSurveyData.Enabled = bEnable
'   dbgSurveyData.Enabled = bEnable
   
   DoEvents
End Sub


Private Sub Form_Activate()
Static bBeenHere As Boolean
   
   If Not bBeenHere Then
      Exit Sub
   End If
   
   bBeenHere = True
   txtSurvey(0).SetFocus
End Sub


Private Sub Form_DblClick()
Dim lImportColr As Long
Dim lCalcColr As Long
Dim lInterpolateColr As Long
Dim lTieInColr As Long

End Sub


Private Sub Form_Initialize()
Dim oButton As MSComctlLib.Button

   dbgSurveyData.MultiSelect = dbgMultiSelectNone
   'dbgSurveyData.MultiSelect = dbgMultiSelectExtended

   On Error Resume Next
   tbrSurvey.ImageList = imlToolbarIcons
   
   tbrSurvey.Buttons("btnNewSurvey").Image = "imgNew"
   tbrSurvey.Buttons("btnCopySurvey").Image = "imgCopySurvey"
   tbrSurvey.Buttons("btnDeleteSurvey").Image = "imgDelete"
   tbrSurvey.Buttons("btnInsertPoint").Image = "imgAdd"
   tbrSurvey.Buttons("btnDeletePoint").Image = "imgDeletePoint"

   tbrSurvey.Buttons("btnInterpolatePoint").Image = "imgInterpolate"
   tbrSurvey.Buttons("btnExtrapolate").Image = "imgExtrapolate"
   tbrSurvey.Buttons("btnExtrapolate").Visible = False
   tbrSurvey.Buttons("btnExtrapolate").Enabled = False
   
   tbrSurvey.Buttons("btnImportSurvey").Image = "imgImport"
   tbrSurvey.Buttons("btnExportToExcel").Image = "imgExporttoExcel"
   tbrSurvey.Buttons("btnBrowse").Image = "imgBrowse"
   tbrSurvey.Buttons("btnEdit").Image = "imgEdit"
   tbrSurvey.Buttons("btnPlot").Image = "imgPlot"

   tbrSurvey.Buttons("btnProperties").Image = "imgProperties"
   tbrSurvey.Buttons("btnPrint").Image = "imgPrint"
   tbrSurvey.Buttons("btnCalcAllPoints").Image = "imgCalculator"

   tbrSurvey.Buttons("btnGlobalUpdate").Image = "imgGlobalUpdate"
   
   tbrSurvey.Buttons("btnLessons").Image = "imgLessons"
   tbrSurvey.Buttons("btnDocLinking").Image = "imgDocLinking"
   tbrSurvey.Buttons("btnDiscuss").Image = "imgDiscuss"

   tbrSurvey.Buttons("btnPaste").Image = "imgPaste"
   tbrSurvey.Buttons("btnCopy").Image = "imgCopy"
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-4.  Initialize value for internal variable
'-------------------------------------------------------------------------------
    'bExistDefinitive = False

   On Error GoTo err_handler
   
   For Each oButton In tbrSurvey.Buttons
      If CStr(oButton.Image) <> "" And CStr(oButton.Image) <> "0" Then
         oButton.Caption = ""
      End If
   Next

   tbrSurvey.TextAlignment = tbrTextAlignBottom
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Initialize()"
   Resume exit_sub
End Sub


Private Sub Form_Load()
Dim lVar As Long

   Me.Icon = mdiGeois.Icon
   
   FontFormControls Me
   
tbrSurvey.Align = vbAlignTop
tbrSurvey.Appearance = cc3D
tbrSurvey.BorderStyle = ccFixedSingle 'ccNone
tbrSurvey.Style = tbrFlat 'tbrStandard
   
pgrSurveyProgress.Visible = False
pgrSurveyProgress.Enabled = False

tbrSurvey.Buttons("btnPlaceProgress").Width = pgrSurveyProgress.Width
'pgrSurveyProgress.Top = tbrSurvey.Buttons(1).Top '"btnPlaceProgress").Top
'pgrSurveyProgress.Height = tbrSurvey.Buttons(1).Top 'tbrSurvey.Buttons("btnPlaceProgress").Height
pgrSurveyProgress.Top = tbrSurvey.Buttons("btnPlaceProgress").Top
pgrSurveyProgress.Height = tbrSurvey.Buttons("btnPlaceProgress").Height
   
tbrSurvey.Buttons("btnPlaceProgress").Visible = False
tbrSurvey.Buttons("btnPlaceSpacer").Visible = False
   
dbContractorName.AllowUpdate = bWriteOK And modMain.blnWriteSurveys
dbContractorName.Enabled = bWriteOK And modMain.blnWriteSurveys
'dbContractorName.BackColor = lBackColor
dbSurveyType.AllowUpdate = bWriteOK And modMain.blnWriteSurveys
dbSurveyType.Enabled = bWriteOK And modMain.blnWriteSurveys
   
   LoadContractorData
   LoadSurveyTypeData
   
   cboNorthRef.Clear
   cboNorthRef.AddItem "True North"
   cboNorthRef.AddItem "Magnetic"
   cboNorthRef.AddItem "Grid"
   
   'CL for DogLeg
   txtSurvey(11).Locked = True
   txtSurvey(11).BackColor = &HC0E0FF   'vb3DFace
   
   'DLS_Method
   txtSurvey(5).Locked = True
   txtSurvey(5).BackColor = &HC0E0FF   'vb3DFace
   
   'Survey_Calc_Method
   txtSurvey(12).Locked = True
   txtSurvey(12).BackColor = &HC0E0FF   'vb3DFace
   
   'Station_No
   'dbgSurveyData.Columns(13).Visible = False
   'dbgSurveyData.Columns(13).Locked = True
   
   ''Point Type /Normal/Interpolated/Extrapolated
   'dbgSurveyData.Columns(15).Locked = True
   ''Entry Type /Manula/Import/Calculated
   'dbgSurveyData.Columns(16).Locked = True
   
   
   'For lVar = 3 To dbgSurveyData.Columns.Count - 1
'   For lVar = 0 To dbgSurveyData.Columns.Count - 1
'      'If lVar <> 14 Then   'Comments
'         dbgSurveyData.Columns(lVar).FetchStyle = True
'         'dbgSurveyData.Columns(lVar).BackColor = vbBlue
'      'End If
''      dbgSurveyData.Columns(lVar).Style.Locked = True
'   Next
   
   
   For lVar = 0 To dbgSurveyData.Columns.Count - 1
      'dbgSurveyData.Columns(lVar).Locked = True
      dbgSurveyData.Columns(lVar).FetchStyle = dbgFetchCellStyleColumn
      'dbgSurveyData.Columns(lVar).Style.BackColor = &HC0C0C0
      'dbgSurveyData.Columns(lVar).Style.Locked = True
   Next
   
   'dbgSurveyData.Columns(2).Style.Locked = True
   'dbgSurveyData.Columns(2).Style.BackColor = &HC0C0C0
   
   'Comments
   'dbgSurveyData.Columns(14).Locked = False
   
   
   If (Not bWriteOK) Or (Not modMain.blnWriteSurveys) Then
      tbrSurvey.Buttons("btnNewSurvey").Enabled = False
      tbrSurvey.Buttons("btnCopySurvey").Enabled = False
      tbrSurvey.Buttons("btnDeleteSurvey").Enabled = False
      tbrSurvey.Buttons("btnGlobalUpdate").Enabled = False
      tbrSurvey.Buttons("btnCalcAllPoints").Enabled = False
      tbrSurvey.Buttons("btnInterpolatePoint").Enabled = False
      tbrSurvey.Buttons("btnExtrapolate").Enabled = False
      tbrSurvey.Buttons("btnImportSurvey").Enabled = False
      tbrSurvey.Buttons("btnInsertPoint").Enabled = False
      tbrSurvey.Buttons("btnPaste").Enabled = False
      '
      tbrSurvey.Buttons("btnDeletePoint").Enabled = False
      'tbrSurvey.Buttons("btnCopy").Enabled = False
   Else
      If Sec_Level <> Ops_User Then
         tbrSurvey.Buttons("btnGlobalUpdate").Enabled = False
      End If
   End If
   
'   Debug.Print "Call to hook"
   
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
   
      'Me.Move 0, 0, mdiGeois.ScaleWidth, mdiGeois.ScaleHeight
   If (mdiGeois.ScaleWidth * 0.95) > FORM_MIN_WIDTH Then
      Me.Width = mdiGeois.ScaleWidth * 0.95
   Else
      Me.Width = FORM_MIN_WIDTH
   End If
   
   If (mdiGeois.ScaleHeight * 1.1) > FORM_MIN_HEIGHT Then
      Me.Height = mdiGeois.ScaleHeight * 1.1
   Else
      Me.Width = FORM_MIN_WIDTH
   End If
   
   dbgSurveyData.AllowAddNew = bWriteOK And modMain.blnWriteSurveys
   dbgSurveyData.AllowUpdate = bWriteOK And modMain.blnWriteSurveys
   dbgSurveyData.AllowDelete = bWriteOK And modMain.blnWriteSurveys
   
   Me.tbrSurvey.Buttons("btnDiscuss").Enabled = modMain.blnReadDiscussions
   Me.tbrSurvey.Buttons("btnDocLinking").Enabled = modMain.blnReadLinkedDocument
   Me.tbrSurvey.Buttons("btnLessons").Enabled = modMain.blnReadLessons
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   
   
'   HookListViewNoDrag Me.hwnd

End Sub


Private Sub Form_Resize()
Dim lControlGap As Long
Dim lControlGapY As Long
Dim lControlEdgeGapX As Long
Dim lControlEdgeGapY As Long

   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If

   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then
         Me.Height = FORM_MIN_HEIGHT
      End If
   End If

   lControlEdgeGapX = Screen.TwipsPerPixelX * 6
   lControlEdgeGapY = Screen.TwipsPerPixelY * 6
   lControlGap = Screen.TwipsPerPixelX * 8
   lControlGapY = Screen.TwipsPerPixelY * 8
   
'   cmdClose.Top = Me.ScaleHeight - cmdClose.Height - lControlEdgeGapY
'   cmdClose.Left = Me.ScaleWidth - cmdClose.Width - lControlEdgeGapX
'
'   cmdImportSurvey.Top = cmdClose.Top
'   cmdImportSurvey.Left = lControlEdgeGapX
'
'   cmdCalcPoint.Top = cmdClose.Top
'   cmdCalcPoint.Left = cmdImportSurvey.Left + cmdImportSurvey.Width + lControlGap
'
'   cmdInsertPoint.Top = cmdClose.Top
'   cmdInsertPoint.Left = cmdCalcPoint.Left + cmdCalcPoint.Width + lControlGap
'   'recale
'   cmdCalculateAll.Top = cmdClose.Top
'   cmdCalculateAll.Left = cmdInsertPoint.Left + cmdInsertPoint.Width + lControlGap
'   'inte
'   cmdInterpolate.Top = cmdClose.Top
'   cmdInterpolate.Left = cmdCalculateAll.Left + cmdCalculateAll.Width + lControlGap
'   'exp
'   cmdExport.Top = cmdClose.Top
'   cmdExport.Left = cmdInterpolate.Left + cmdInterpolate.Width + lControlGap
   
   'tbrSurvey.Buttons("btnPlaceSpace").Width = 1
   
'DoEvents
'tbrSurvey.Buttons("btnPlaceSpacer").Width = Me.ScaleWidth - tbrSurvey.Buttons("btnPlaceProgress").Width - tbrSurvey.Buttons("btnPlaceSpacer").Left
tbrSurvey.Buttons("btnPlaceSpacer").Width = tbrSurvey.Width - tbrSurvey.Buttons("btnPlaceProgress").Width - tbrSurvey.Buttons("btnPlaceSpacer").Left
   
   'tbrSurvey.Buttons("btnPlaceSpacer").Width = tbrSurvey.Buttons("btnPlaceSpacer").Left + tbrSurvey.Buttons("btnPlaceProgress").Width
   pgrSurveyProgress.Left = tbrSurvey.Buttons("btnPlaceProgress").Left
'pgrSurveyProgress.Visible = True
'pgrSurveyProgress.Left = 0 'Me.ScaleWidth - pgrSurveyProgress.Width - (Screen.TwipsPerPixelX * 4) ' LefttbrSurvey.Buttons("btnPlaceProgress").Left
pgrSurveyProgress.Left = Me.ScaleWidth - pgrSurveyProgress.Width - (Screen.TwipsPerPixelX * 4) ' LefttbrSurvey.Buttons("btnPlaceProgress").Left
'pgrSurveyProgress.ZOrder

   fraSurveys.Top = tbrSurvey.Top + tbrSurvey.Height + lControlEdgeGapY
   fraSurveys.Left = lControlEdgeGapX
   lvwSurvey.Left = lControlGap
   lvwSurvey.Top = lControlGapY * 2 '1
   lvwSurvey.Width = fraSurveys.Width - (lControlGap * 2) 'lControlGapY * 2  '1
   lvwSurvey.Height = fraSurveys.Height - lvwSurvey.Top - lControlGapY

cmdAddSurvey.Visible = False
cmdAddSurvey.Enabled = False
cmdDeleteSurvey.Visible = False
cmdDeleteSurvey.Enabled = False

cmdClose.Visible = False
cmdClose.Enabled = False
cmdImportSurvey.Visible = False
cmdImportSurvey.Enabled = False
cmdCalcPoint.Visible = False
cmdCalcPoint.Enabled = False
cmdInsertPoint.Visible = False
cmdInsertPoint.Enabled = False
cmdCalculateAll.Visible = False
cmdCalculateAll.Enabled = False
cmdInterpolate.Visible = False
cmdInterpolate.Enabled = False
cmdExport.Visible = False
cmdExport.Enabled = False
   
   
   fraSurveyHeader.Top = fraSurveys.Top 'lControlEdgeGapY
   fraSurveyHeader.Left = fraSurveys.Left + fraSurveys.Width + lControlGap
   
   fraSurveyData.Top = fraSurveys.Top + fraSurveys.Height + (lControlGapY / 2)
   fraSurveyData.Left = lControlEdgeGapX
   'fraSurveyData.Height = cmdImportSurvey.Top - fraSurveyData.Top - lControlEdgeGapY
   fraSurveyData.Height = Me.ScaleHeight - fraSurveyData.Top - lControlEdgeGapY
   fraSurveyData.Width = Me.ScaleWidth - fraSurveyData.Left - lControlEdgeGapX
   
   dbgSurveyData.Left = lControlGap
   dbgSurveyData.Width = fraSurveyData.Width - dbgSurveyData.Left - lControlGap
   dbgSurveyData.Top = lControlGapY * 2
   dbgSurveyData.Height = fraSurveyData.Height - dbgSurveyData.Top - lControlGapY
End Sub


Private Sub Form_Unload(Cancel As Integer)
   
   If Not bInAddMode Then
      If Not UpdateSurvey Then
         Exit Sub
      End If
   End If
   
   ReleaseObject cu
   
   'Stop intercepting messages
   Unhook
   
   refreshWellSketch
End Sub


Private Sub refreshWellSketch()
'AS-20140509

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetDeviationData
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
End Sub

Private Sub lvwSurvey_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub lvwSurvey_Click()
   DoEvents
   
   If bLoadingData Then
      Exit Sub
   End If
   
   If Not bInAddMode Then
      If Not UpdateSurvey Then
         Exit Sub
      End If
   End If
   
   If bInAddMode Then
      If ValidateSurvey Then
         If InsertSurvey Then
            'cmdAddSurvey.Enabled = True
            'cmdDeleteSurvey.Enabled = True
            
            'InitForm
            ShowAvailableSurveys
            ShowSurvey
         End If
      Else
         Exit Sub
      End If
   End If
End Sub


Function ValidateSurvey() As Boolean
Dim sErrMsg As String
Dim sMsg As String
Dim oCtrl As Control
Dim lblnValidationOK As Boolean

   On Error GoTo err_handler

   lblnValidationOK = True
   
   If Len(txtSurvey(0).Text) > 100 Then
      sErrMsg = "The Survey Name is too long (max 100 characters)."
      Set oCtrl = txtSurvey(0)
   ElseIf Not IsValidMandatory(txtSurvey(0).Text) Then
      sErrMsg = "The Survey Name" & VMANDATORY
      Set oCtrl = txtSurvey(0)
   ElseIf Not IsValidMandatory(dbContractorName.Columns(0).Text) Then
      sErrMsg = "The Service Company" & VMANDATORY
      Set oCtrl = dbContractorName
   ElseIf Not IsValidMandatory(dbSurveyType.Columns(0).Text) Then
      sErrMsg = "The Survey Type" & VMANDATORY
      Set oCtrl = dbSurveyType
   
   ElseIf Not IsValidDouble(txtSurvey(7).Text) Then
      sErrMsg = "The Top Depth MD" & VNOTDOUBLE
      Set oCtrl = txtSurvey(7)
   ElseIf Not IsValidDouble(txtSurvey(8).Text) Then
      sErrMsg = "The Bottom Depth MD" & VNOTDOUBLE
      Set oCtrl = txtSurvey(8)
   ElseIf Not IsValidDouble(txtSurvey(9).Text) Then
      sErrMsg = "The Top Depth TVD" & VNOTDOUBLE
      Set oCtrl = txtSurvey(9)
   ElseIf Not IsValidDouble(txtSurvey(10).Text) Then
      sErrMsg = "The Bottom Depth TVD" & VNOTDOUBLE
      Set oCtrl = txtSurvey(10)
   
   ElseIf Not IsValidDouble(txtSurvey(11).Text) Then
      sErrMsg = "The CL for Dogleg" & VNOTDOUBLE
      Set oCtrl = txtSurvey(11)
   
   ElseIf Not IsValidDouble(txtSurvey(14).Text) Then
      sErrMsg = "The Magnetic Declination" & VNOTDOUBLE
      Set oCtrl = txtSurvey(14)
   
   ElseIf Not IsValidDouble(txtSurvey(15).Text) Then
      sErrMsg = "The Vertical Section Azimuth" & VNOTDOUBLE
      Set oCtrl = txtSurvey(15)
   
   ElseIf Not IsValidDouble(txtSurvey(16).Text) Then
      sErrMsg = "The Tie In Measured Depth" & VNOTDOUBLE
      Set oCtrl = txtSurvey(16)
   ElseIf Not IsValidDouble(txtSurvey(17).Text) Then
      sErrMsg = "The Tie In Inclination" & VNOTDOUBLE
      Set oCtrl = txtSurvey(17)
   ElseIf Not IsValidDouble(txtSurvey(18).Text) Then
      sErrMsg = "The Tie In Azimuth" & VNOTDOUBLE
      Set oCtrl = txtSurvey(18)
   ElseIf Not IsValidDouble(txtSurvey(19).Text) Then
      sErrMsg = "The Tie In TVD" & VNOTDOUBLE
      Set oCtrl = txtSurvey(19)
   ElseIf Not IsValidDouble(txtSurvey(20).Text) Then
      sErrMsg = "The Tie In Y Offset" & VNOTDOUBLE
      Set oCtrl = txtSurvey(20)
   ElseIf Not IsValidDouble(txtSurvey(21).Text) Then
      sErrMsg = "The Tie In X Offset" & VNOTDOUBLE
      Set oCtrl = txtSurvey(21)
   
   End If
   
   If sErrMsg <> "" Then
      bHasError = True
      lblnValidationOK = False
      MsgBox VERRORMSG & sErrMsg, vbOKOnly + vbExclamation + vbApplicationModal, "Survey"
      'If Me.ActiveControl.Name = "dbgSurveyData" Then
         'dbgSurveyData.Refresh
      'End If
      oCtrl.SetFocus
   End If
   
exit_function:
   'RWEB_Close
   ReleaseObject oCtrl
   ValidateSurvey = lblnValidationOK
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ValidateSurvey()"
   Resume exit_function
Resume
End Function


Function UpdateField(oCtrl As Control, oField As ADODB.Field) As Boolean
Dim oText As TextBox

   On Error GoTo err_handler
   
   If TypeName(oCtrl) = "TextBox" Then
      Set oText = oCtrl
      If oText.DataChanged Then
         If Not IsNull(oField.value) Then
            If oText.Text = "" Then
               oField.value = Null
               UpdateField = True
            Else
               If IsNumeric(oText.Text) Then
                  If CDbl(oText.Text) <> oField.value Then
                     oField.value = CDbl(oText.Text)
                     UpdateField = True
                  End If
               Else
                  If oText.Text <> oField.value Then
                     oField.value = oText.Text
                     UpdateField = True
                  End If
               End If
            End If
         Else
            If oText.Text <> "" Then
               oField.value = CDbl(oText.Text)
               UpdateField = True
            End If
         End If
      End If
      
   End If
   
   UpdateField = True
exit_function:
   ReleaseObject oText
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".UpdateField()"
   Resume exit_function
Resume
End Function


Function UpdateSurvey() As Boolean
Dim bDataChanged As Boolean
Dim ors As ADODB.Recordset
Dim sSql As String

Dim stbl As String
Dim sFld As String
Dim iDataIdx As Integer
Dim bNameChanged As Boolean
Dim bDateChanged As Boolean

   On Error GoTo err_handler
   
   UpdateSurvey = False
   
   If sSurveyID = "" Then
      UpdateSurvey = True
      GoTo exit_function
   End If
   
   If Not ValidateSurvey Then
      GoTo exit_function
   End If
   
   sSql = "SELECT * FROM Dir_Survey_Hdr"
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   Set ors = New ADODB.Recordset
   ors.CursorLocation = adUseClient
   RWEB_Open
   ors.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If UpdateField(txtSurvey(0), ors.Fields("Survey_Name")) Then
      bDataChanged = True
      bNameChanged = True
   End If
   
   If dtpSurveyDate.DataChanged Then
      If IsNull(ors.Fields("Survey_Date").value) Then
         ors.Fields("Survey_Date").value = dtpSurveyDate.value
         bDataChanged = True
         bDateChanged = True
      Else
         If Format$(ors.Fields("Survey_Date").value, "dd-mmm-yyyy") <> Format$(dtpSurveyDate.value, "dd-mmm-yyyy") Then
            ors.Fields("Survey_Date").value = dtpSurveyDate.value
            bDataChanged = True
            bDateChanged = True
         End If
      End If
   End If
   
'   If UpdateField(txtSurvey(15), oRS.Fields("Vert_Sect_Plane")) Then
'      bDataChanged = True
'   End If
            
   stbl = "Dir_Survey_Hdr"
   
   sFld = "Vert_Sect_Plane"
   iDataIdx = 15
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
      
   If dbContractorName_DataChanged Then
      ors.Fields("Service_Company_ID").value = dbContractorName.Columns(0).value  ''CDbl(txtSurvey(15).Text)
      bDataChanged = True
   End If
   
   If dbSurveyType_DataChanged Then
      If dbSurveyType.Columns(0).value <> "" Then ''CDbl(txtSurvey(15).Text)
         ors.Fields("Survey_Type_ID").value = dbSurveyType.Columns(0).value  ''CDbl(txtSurvey(15).Text)
      Else
         ors.Fields("Survey_Type_ID").value = Null
      End If
      bDataChanged = True
   End If
   
   'North_Ref_ID
   If cboNorthRef.DataChanged Then
      Select Case cboNorthRef.ListIndex
         Case 0: ors.Fields("North_Ref_ID").value = "True"
         Case 1: ors.Fields("North_Ref_ID").value = "Mag"
         Case 2: ors.Fields("North_Ref_ID").value = "Grid"
         Case Else
            ors.Fields("North_Ref_ID").value = Null
      End Select
      bDataChanged = True
   End If

   If chkDefinitive.DataChanged Then
      If IsNull(ors.Fields("Definitive_Survey").value) Then
         ors.Fields("Definitive_Survey").value = IIf(chkDefinitive.value = vbChecked, 1, 0)
         bDataChanged = True
      Else
         If chkDefinitive.value = vbChecked Then
            If ors.Fields("Definitive_Survey").value = 0 Then
               ors.Fields("Definitive_Survey").value = 1
               bDataChanged = True
            End If
         Else
            If ors.Fields("Definitive_Survey").value <> 0 Then
               ors.Fields("Definitive_Survey").value = 0
               bDataChanged = True
            End If
         End If
      End If
   End If
   
   
   sFld = "Top_Depth_MD"
   iDataIdx = 7
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
   
   sFld = "Base_Depth_MD"
   iDataIdx = 8
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
   
   sFld = "Top_Depth_TVDRT"
   iDataIdx = 9
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
   
   sFld = "Base_Depth_TVDRT"
   iDataIdx = 10
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
   
   If UpdateField(txtSurvey(16), ors.Fields("Tie_Point_MD")) Then
      bDataChanged = True
   End If
   If UpdateField(txtSurvey(17), ors.Fields("Tie_Point_Incl")) Then
      bDataChanged = True
   End If
   If UpdateField(txtSurvey(18), ors.Fields("Tie_Point_Azim")) Then
      bDataChanged = True
   End If
   If UpdateField(txtSurvey(19), ors.Fields("Tie_Point_TVD")) Then
      bDataChanged = True
   End If
   If UpdateField(txtSurvey(20), ors.Fields("Tie_Point_X_Offset")) Then
      bDataChanged = True
   End If
   If UpdateField(txtSurvey(21), ors.Fields("Tie_Point_Y_Offset")) Then
      bDataChanged = True
   End If
   
   If (txtSurvey(5).Text = "") Then
      ors.Fields("DLS_Method").value = "Lubin"
      bDataChanged = True
   End If
   If (txtSurvey(12).Text = "") Then
      ors.Fields("Survey_Calculation_Method").value = "MinCv"
      bDataChanged = True
   End If
   
   sFld = "CL_for_DogLeg"
   iDataIdx = 11
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
   
   sFld = "Magnetic_Decl"
   iDataIdx = 14
   If txtSurvey(iDataIdx).DataChanged Then
      If Len(Trim(txtSurvey(iDataIdx).Text)) > 0 Then
         If Not IsNull(ors.Fields(sFld)) Then
            If txtSurvey(iDataIdx).Text <> txtSurvey(iDataIdx).Tag Then
               ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
               bDataChanged = True
            End If
         Else
            ors.Fields(sFld) = cu.storeY(stbl, sFld, txtSurvey(iDataIdx).Text)
            bDataChanged = True
         End If
      Else
         If Not IsNull(ors.Fields("Vert_Sect_Plane")) Then
            ors.Fields(sFld) = Null
            bDataChanged = True
         End If
      End If
   End If
   
   'Job_No
   If txtSurvey(1).DataChanged Then
      ors.Fields("Job_No").value = txtSurvey(1).Text
      bDataChanged = True
   End If
   
   'Comments
   If txtSurvey(2).DataChanged Then
      ors.Fields("Remarks").value = txtSurvey(2).Text
      bDataChanged = True
   End If
   
   If bDataChanged Then
      RWEB_Open
      Set ors.ActiveConnection = cnRweb
      ors.UpdateBatch
      Set ors.ActiveConnection = Nothing
      RWEB_Close
   
      If bDateChanged Or bNameChanged Then
         ShowAvailableSurveys
      End If
   End If
   
   UpdateSurvey = True
   
exit_function:
   ReleaseObject ors
   RWEB_Close
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".UpdateSurvey()"
   Resume exit_function
Resume
End Function


Function InsertSurvey() As Boolean
Dim sSql As String

   On Error GoTo err_handler
   
   sSurveyID = CreateGUID
   
   sSql = "INSERT INTO Dir_Survey_Hdr "
   sSql = sSql & " (Dir_Survey_ID, Well_ID, Hole_ID, Survey_Name,Definitive_Survey,Service_Company_ID,Survey_Type_ID,Survey_Date,North_Ref_ID"
   sSql = sSql & " ,Vert_Sect_Plane,DLS_Method,Survey_Calculation_Method,Top_Depth_MD,Base_Depth_MD,Top_Depth_TVDRT,Base_Depth_TVDRT"
   sSql = sSql & " ,Tie_Point_MD,Tie_Point_Incl,Tie_Point_Azim,Tie_Point_TVD,Tie_Point_X_Offset,Tie_Point_Y_Offset"
   sSql = sSql & " ,CL_For_DogLeg,Magnetic_Decl, Job_No, Remarks"
   sSql = sSql & " ) VALUES ("
   sSql = sSql & " " & SqlChar(sSurveyID)
   sSql = sSql & "," & SqlChar(Current.Well.ID)
   sSql = sSql & "," & SqlChar(Current.Well.HoleID)
   sSql = sSql & "," & SqlChar(txtSurvey(0).Text)
   If (chkDefinitive.value = vbChecked) Then
      sSql = sSql & ",1"
   Else
      sSql = sSql & ",0"
   End If
   sSql = sSql & "," & SqlChar(mvarServiceCoID)    'ServiceCompany
   If mvarSurveyTypeID <> "" Then                  'SurveyType
      sSql = sSql & "," & SqlChar(mvarSurveyTypeID)
   Else
      sSql = sSql & ",NULL"
   End If
   sSql = sSql & "," & SqlChar(Format$(dtpSurveyDate.value, "dd-MMM-yyyy"))
   Select Case cboNorthRef.ListIndex
      Case 0: sSql = sSql & "," & SqlChar("True")
      Case 1: sSql = sSql & "," & SqlChar("Mag")
      Case 2: sSql = sSql & "," & SqlChar("Grid")
      Case Else
         sSql = sSql & ",NULL"
   End Select
   If IsNumeric(txtSurvey(15).Text) Then
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "Vert_Sect_Plane", txtSurvey(15).Text)
   Else
      sSql = sSql & ",0"
   End If
   If StrComp(txtSurvey(5).Text, "Lubinski", vbTextCompare) = 0 Then
      sSql = sSql & "," & SqlChar("Lubin")
   Else
      sSql = sSql & "," & SqlChar("")
   End If
   If StrComp(txtSurvey(12).Text, "Minimum Curvature", vbTextCompare) = 0 Then
      sSql = sSql & "," & SqlChar("MinCv")
   Else
      sSql = sSql & "," & SqlChar("")
   End If
   
   If IsNumeric(txtSurvey(7).Text) Then      'Top_Depth_MD
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "Top_Depth_MD", txtSurvey(7).Text)
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(8).Text) Then      'Base_Depth_MD
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "Base_Depth_MD", txtSurvey(8).Text)
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(9).Text) Then      'Top_Depth_TVDRT
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "Top_Depth_TVDRT", txtSurvey(9).Text)
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(10).Text) Then      'Base_Depth_TVDRT
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "Base_Depth_TVDRT", txtSurvey(10).Text)
   Else
      sSql = sSql & ",NULL"
   End If
   
   If IsNumeric(txtSurvey(16).Text) Then      'Tie_Point_MD
      sSql = sSql & "," & txtSurvey(16).Text
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(17).Text) Then      'Tie_Point_Incl
      sSql = sSql & "," & txtSurvey(17).Text
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(18).Text) Then      'Tie_Point_Az
      sSql = sSql & "," & txtSurvey(18).Text
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(19).Text) Then      'Tie_Point_TVDRT
      sSql = sSql & "," & txtSurvey(19).Text
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(20).Text) Then      'Tie_Point_X_Offset
      sSql = sSql & "," & txtSurvey(20).Text
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(21).Text) Then      'Tie_Point_Y_Offset
      sSql = sSql & "," & txtSurvey(21).Text
   Else
      sSql = sSql & ",NULL"
   End If
   If IsNumeric(txtSurvey(11).Text) Then        'CL_For_DogLeg
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "CL_For_DogLeg", txtSurvey(11).Text)
   Else
      sSql = sSql & ",0"
   End If
   If IsNumeric(txtSurvey(14).Text) Then        'Magnetic_Decl
      sSql = sSql & "," & cu.storeY("Dir_Survey_Hdr", "Magnetic_Decl", txtSurvey(14).Text)
   Else
      sSql = sSql & ",0"
   End If
      
   sSql = sSql & "," & SqlChar(txtSurvey(1).Text)  'Job_No
   sSql = sSql & "," & SqlChar(txtSurvey(2).Text)  'Remarks
   
   sSql = sSql & ")"
   
   RWEB_Open
   cnRweb.Execute sSql
   
   If chkDefinitive.value = vbChecked Then
      sSql = "UPDATE Dir_Survey_Hdr SET Definitive_Survey=0"
      sSql = sSql & " WHERE Dir_Survey_ID<>" & SqlChar(sSurveyID)
      sSql = sSql & " AND Well_ID = " & SqlChar(Current.Well.ID)
      sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
      cnRweb.Execute sSql
   End If
   
   RWEB_Close
   
   bInAddMode = False
   InsertSurvey = True

exit_function:
   RWEB_Close
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InsertSurvey()"
   sSurveyID = ""
   Resume exit_function
Resume
End Function


Sub ShowAvailableSurveys()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim lVar As Long
Dim bHasDefinitive As Boolean
Dim oItem As ListItem

   On Error GoTo err_handler
   
'   Screen.MousePointer = vbHourglass
   
   lvwSurvey.ListItems.Clear
   
   sSql = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date,Definitive_Survey, Hole_ID"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Well_ID = " & SqlChar(Current.Well.ID)
   'sSQL = sSQL & " AND Hole_ID = " & SqlChar(HoleId)
   sSql = sSql & " ORDER BY Survey_Date"
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If rs.RecordCount > 0 Then
         rs.MoveFirst
         Do While Not rs.EOF
            'rs.Fields("Dir_Survey_ID").Value
            Set oItem = lvwSurvey.ListItems.Add(, rs.Fields("Dir_Survey_ID").value, rs.Fields("Survey_Name").value & " - " & Format$(rs.Fields("Survey_Date").value, "dd-Mmm-yy"))
            'oItem.ListSubItems.Add , oItem.Key, oItem.Text
            
            'If sSurveyID = "" Then
               If Not IsNull(rs.Fields("Definitive_Survey").value) Then
                  If rs.Fields("Definitive_Survey").value <> 0 Then
                     If rs.Fields("Hole_ID").value = Current.Well.HoleID Then
                        If sSurveyID = "" Then
                           sSurveyID = rs.Fields("Dir_Survey_ID").value
                        End If
                        bHasDefinitive = True
                     End If
                     oItem.Bold = True
                  End If
               End If
            
               If rs.Fields("Hole_ID").value <> Current.Well.HoleID Then
                  oItem.ForeColor = &H808080 'Grey
               End If
            'End If
            
            rs.MoveNext
         Loop
      End If
      
   End If
   
   If sSurveyID = "" Then
      If Not bHasDefinitive Then
         If lvwSurvey.ListItems.Count > 0 Then
            sSurveyID = lvwSurvey.ListItems(1).Key
         End If
      End If
   Else
      lvwSurvey.ListItems(sSurveyID).Selected = True
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
'   Screen.MousePointer = vbDefault
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ShowAvailableSurveys()"
   Resume exit_sub
Resume
End Sub


Sub ShowSurvey()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim lVar As Long
Dim sFld As String
Dim stbl As String
Dim lEllipsoidID As Long
Dim lDatumID As Long

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   bLoadingData = True
   
   dblNorthing = 0
   dblEasting = 0
   dblRigRT = 0
   lUTMZone = 0
   SemiMajor_Axis = 0
   SemiMinor_Axis = 0
   

   sSql = "SELECT Northing,Easting,Rig_RT_Above_datum,UTM_Zone,Ellipsoid_ID,Datum_ID"
   sSql = sSql & " FROM Well_Table"
   sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not IsNull(rs.Fields("Northing").value) Then
         dblNorthing = rs.Fields("Northing").value
      End If
      If Not IsNull(rs.Fields("Easting").value) Then
         dblEasting = rs.Fields("Easting").value
      End If
      
      m_dblNorthing = dblNorthing
      m_dblEasting = dblEasting
      
      If Not IsNull(rs.Fields("Rig_RT_Above_datum").value) Then
         dblRigRT = cu.getX("Well_Table", "Rig_RT_Above_datum", rs.Fields("Rig_RT_Above_datum").value)
      End If
      If Not IsNull(rs.Fields("UTM_Zone").value) Then
         lUTMZone = rs.Fields("UTM_Zone").value
      End If
   
      If Not IsNull(rs.Fields("Ellipsoid_ID").value) Then
         lEllipsoidID = rs.Fields("Ellipsoid_ID").value
      End If
      If Not IsNull(rs.Fields("Datum_ID").value) Then
         lDatumID = rs.Fields("Datum_ID").value
      End If
   End If
   
   m_dblNorthing = dblNorthing
   m_dblEasting = dblEasting
   If m_dblNorthing < 0 Then
      m_dblNorthingFactor = -1   'South
   Else
      m_dblNorthingFactor = 1
   End If
   
   sSql = "SELECT LU_Geodetic_Ellipsoid.Ellipsoid_id, LU_Geodetic_Datum.Datum_Id, " _
       & " LU_Geodetic_Ellipsoid.MajorSemi_Axis, LU_Geodetic_Ellipsoid.MinorSemi_Axis, " _
       & " LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum " _
       & " FROM LU_Geodetic_Ellipsoid INNER JOIN LU_Geodetic_Datum ON " _
       & "   LU_Geodetic_Ellipsoid.Ellipsoid_id = LU_Geodetic_Datum.Ellipsoid_Id "
   sSql = sSql & " WHERE LU_Geodetic_Ellipsoid.Ellipsoid_id=" & lEllipsoidID
   sSql = sSql & " AND LU_Geodetic_Datum.Datum_Id=" & lDatumID
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not IsNull(rs.Fields("MajorSemi_Axis").value) Then
         SemiMajor_Axis = rs.Fields("MajorSemi_Axis").value
      End If
      If Not IsNull(rs.Fields("MinorSemi_Axis").value) Then
         SemiMinor_Axis = rs.Fields("MinorSemi_Axis").value
      End If
   End If
   
On Error Resume Next
   lvwSurvey.ListItems(sSurveyID).Selected = True
If Err.Number <> 0 Then
   GoTo exit_sub
End If
   On Error GoTo err_handler
   
   sSql = "SELECT * FROM Dir_Survey_Hdr"
   sSql = sSql & " WHERE Dir_Survey_ID = " & SqlChar(sSurveyID)
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
Call ClearSurvey
   
    Set XCont = New XArrayDB
    XCont.ReDim 0, 0, 0, 0
    XCont(0, 0) = ""
    Set dbContractorName.Array = XCont
    dbContractorName.ReBind
    dbContractorName_DataChanged = False
   
    Set xSurveyType = New XArrayDB
    xSurveyType.ReDim 0, 0, 0, 0
    xSurveyType(0, 0) = ""
    Set dbSurveyType.Array = xSurveyType
    dbSurveyType.ReBind
    dbSurveyType_DataChanged = False
   
   If rs.State = adStateOpen Then
      If Not IsNull(rs.Fields("Hole_ID").value) Then
         sSurveyHoleID = rs.Fields("Hole_ID").value
      End If
      
      ms_SurveyName = rs.Fields("Survey_Name").value
      txtSurvey(0).Text = ms_SurveyName
      
      If Not IsNull(rs.Fields("Survey_Date").value) Then
         dtpSurveyDate.value = rs.Fields("Survey_Date").value
      End If
      
      
      If (rs.Fields("Definitive_Survey").value <> 0) Then
         chkDefinitive.value = vbChecked
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-3.  When field Definitive_Survey is found as True / 1
'                     Update variable global to be accessed in frmSurveyGraph
'-------------------------------------------------------------------------------
         'bExistDefinitive = True
      Else
         chkDefinitive.value = vbUnchecked
      End If
   
      Set XCont = New XArrayDB
      XCont.ReDim 0, 0, 0, 0
      XCont(0, 0) = IIf(IsNull(rs.Fields("Service_Company_ID").value), "", rs.Fields("Service_Company_ID").value)
      Set dbContractorName.Array = XCont
      dbContractorName.ReBind
      dbContractorName_DataChanged = False
      
      Set xSurveyType = New XArrayDB
      xSurveyType.ReDim 0, 0, 0, 0
      xSurveyType(0, 0) = IIf(IsNull(rs.Fields("Survey_Type_ID").value), "", rs.Fields("Survey_Type_ID").value)
      Set dbSurveyType.Array = xSurveyType
      dbSurveyType.ReBind
      dbSurveyType_DataChanged = False
      
      cboNorthRef.ListIndex = -1
      If Not IsNull(rs.Fields("North_Ref_ID").value <> 0) Then
         Select Case rs.Fields("North_Ref_ID").value
            Case "True": cboNorthRef.ListIndex = 0
            Case "Mag": cboNorthRef.ListIndex = 1
            Case "Grid": cboNorthRef.ListIndex = 2
         End Select
      End If
      
      stbl = "Dir_Survey_Hdr"
      
      sFld = "Vert_Sect_Plane"
      If Not IsNull(rs.Fields(sFld).value) Then
         txtSurvey(15).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         txtSurvey(15).Tag = txtSurvey(15).Text
      End If
      
      If Not IsNull(rs.Fields("DLS_Method").value) Then
         If StrComp(rs.Fields("DLS_Method").value, "Lubin", vbTextCompare) = 0 Then
            txtSurvey(5).Text = "Lubinski"
         End If
      End If
      
      If Not IsNull(rs.Fields("Survey_Calculation_Method").value) Then
         If StrComp(rs.Fields("Survey_Calculation_Method").value, "MinCv", vbTextCompare) = 0 Then
            txtSurvey(12).Text = "Min. Curvature"
            txtSurvey(12).Tag = txtSurvey(12).Text
         End If
      End If
      
      sFld = "Top_Depth_MD"
      If Not IsNull(rs.Fields(sFld).value) Then
         txtSurvey(7).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         txtSurvey(7).Tag = txtSurvey(7).Text
      End If
      
      sFld = "Base_Depth_MD"
      If Not IsNull(rs.Fields("Base_Depth_MD").value) Then
         txtSurvey(8).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         txtSurvey(8).Tag = txtSurvey(8).Text
      End If
      
      sFld = "Top_Depth_TVDRT"
      If Not IsNull(rs.Fields(sFld).value) Then
         txtSurvey(9).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         txtSurvey(9).Tag = txtSurvey(9).Text
      End If
      
      sFld = "Base_Depth_TVDRT"
      If Not IsNull(rs.Fields(sFld).value) Then
         txtSurvey(10).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         txtSurvey(10).Tag = txtSurvey(10).Text
      End If
      sFld = "CL_for_DogLeg"
      If Not IsNull(rs.Fields(sFld).value) Then
         txtSurvey(11).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         If cu.Label = "m" Then
            txtSurvey(11).Text = Format$(30, "0.00")
         Else
            txtSurvey(11).Text = Format$(100, "0.00")
         End If
         txtSurvey(11).Tag = txtSurvey(11).Text
      End If
      
      sFld = "Magnetic_Decl"
      If Not IsNull(rs.Fields(sFld).value) Then
         txtSurvey(14).Text = Format$(cu.getX(stbl, sFld, rs.Fields(sFld).value), "0.00")
         txtSurvey(14).Tag = txtSurvey(14).Text
      End If
      
      If Not IsNull(rs.Fields("Tie_Point_MD").value) Then
         txtSurvey(16).Text = Format$(rs.Fields("Tie_Point_MD").value, "0.00")
      End If
      If Not IsNull(rs.Fields("Tie_Point_Incl").value) Then
         txtSurvey(17).Text = Format$(rs.Fields("Tie_Point_Incl").value, "0.00")
      End If
      If Not IsNull(rs.Fields("Tie_Point_Azim").value) Then
         txtSurvey(18).Text = Format$(rs.Fields("Tie_Point_Azim").value, "0.00")
      End If
      If Not IsNull(rs.Fields("Tie_Point_TVD").value) Then
         txtSurvey(19).Text = Format$(rs.Fields("Tie_Point_TVD").value, "0.00")
      End If
      If Not IsNull(rs.Fields("Tie_Point_X_Offset").value) Then
         txtSurvey(20).Text = Format$(rs.Fields("Tie_Point_X_Offset").value, "0.00")
      End If
      If Not IsNull(rs.Fields("Tie_Point_Y_Offset").value) Then
         txtSurvey(21).Text = Format$(rs.Fields("Tie_Point_Y_Offset").value, "0.00")
      End If
      
      'Job_No
      If Not IsNull(rs.Fields("Job_No").value) Then
         txtSurvey(1).Text = rs.Fields("Job_No").value
      End If
      
      'Comments
      If Not IsNull(rs.Fields("Remarks").value) Then
         txtSurvey(2).Text = rs.Fields("Remarks").value
      End If
      
      'SetupGridRecordSet
   End If
   
   If sSurveyHoleID = Current.Well.HoleID Then
      EnableControls True
   Else
      EnableControls False
   End If
   
   If rs.State = adStateOpen Then
      SetupGridRecordSet
   End If
   
   On Error Resume Next
   For lVar = txtSurvey.LBound To txtSurvey.UBound
      txtSurvey(lVar).DataChanged = False
   Next lVar
   
   dbContractorName_DataChanged = False
   dbSurveyType_DataChanged = False
   cboNorthRef.DataChanged = False
   chkDefinitive.DataChanged = False
   dtpSurveyDate.DataChanged = False
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   bLoadingData = False
   Screen.MousePointer = vbDefault
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ShowSurvey()"
   Resume exit_sub
Resume
End Sub


Private Sub lvwSurvey_ItemClick(ByVal Item As MSComctlLib.ListItem)
   DoEvents

   If Not bInAddMode Then
      If Not UpdateSurvey Then
         Exit Sub
      'Else
      End If
   End If
   
   If bInAddMode Then
      If ValidateSurvey Then
         If InsertSurvey Then
            cmdAddSurvey.Enabled = True
            cmdDeleteSurvey.Enabled = True
            
            'InitForm
            ShowAvailableSurveys
            ShowSurvey
         Else
            Exit Sub
         End If
      Else
         Exit Sub
      End If
   End If
   
   If sSurveyID = "" Then
      sSurveyID = Item.Key
      ShowSurvey
   Else
      If sSurveyID <> Item.Key Then
         sSurveyID = Item.Key
         ShowSurvey
      End If
   End If
End Sub


Private Sub LoadContractorData()
    Dim rs_Contractor As ADODB.Recordset
    Dim sSql As String
    Dim cItem As TrueDBGrid80.ValueItem
    
    On Error GoTo err_handler
    
    InitGridCombo dbContractorName
    
    'Set contractors name and address columns
    sSql = "SELECT DISTINCT MC.ContractorID, MC.ContractorName " _
        & " FROM (LU_MasterContractors MC INNER JOIN LU_ContractorTypeLink CT ON MC.ContractorID = CT.ContractorID) " _
        & " ORDER BY MC.ContractorName "
    
    Set rs_Contractor = New ADODB.Recordset
    rs_Contractor.CursorLocation = adUseClient
    RWEB_Open
    rs_Contractor.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_Contractor.ActiveConnection = Nothing
    RWEB_Close
    
    dbContractorName.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs_Contractor.RecordCount > 0 Then
        rs_Contractor.MoveFirst
        While Not rs_Contractor.EOF
            cItem.value = rs_Contractor.Fields("ContractorID").value
            cItem.DisplayValue = rs_Contractor.Fields("contractorName").value
            dbContractorName.Columns(0).ValueItems.Add cItem
            rs_Contractor.MoveNext
        Wend
    End If

exit_sub:
   ReleaseObject rs_Contractor
   RWEB_Close
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".LoadContractorData()"
   Resume exit_sub

End Sub


Private Sub LoadSurveyTypeData()
Dim rs_SurveyTypes As ADODB.Recordset
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem
    
   On Error GoTo err_handler
   
   'Set up the header
   InitGridCombo dbSurveyType
   dbSurveyType.Columns(0).ValueItems.Clear
    
   'Set up for lines
   With dbgSurveyData.Columns(19)
      .DropDownList = True
        
      .ValueItems.Presentation = dbgComboBox
      .ValueItems.Translate = True
      .ValueItems.MaxComboItems = 10
      .ValueItems.Clear
   End With
    
   sSql = "SELECT Survey_Type_ID, Survey_Type_Desc " _
       & " FROM LU_Srvy_Types " _
       & " ORDER BY Survey_Type_Desc "
    
   Set rs_SurveyTypes = New ADODB.Recordset
   rs_SurveyTypes.CursorLocation = adUseClient
   RWEB_Open
   rs_SurveyTypes.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs_SurveyTypes.ActiveConnection = Nothing
   RWEB_Close
   
   
    
   Set cItem = New TrueDBGrid80.ValueItem
   If rs_SurveyTypes.RecordCount > 0 Then
      rs_SurveyTypes.MoveFirst
      While Not rs_SurveyTypes.EOF
         cItem.value = rs_SurveyTypes.Fields("Survey_Type_ID").value
         cItem.DisplayValue = rs_SurveyTypes("Survey_Type_Desc").value
         dbSurveyType.Columns(0).ValueItems.Add cItem
         dbgSurveyData.Columns(19).ValueItems.Add cItem
         rs_SurveyTypes.MoveNext
      Wend
   End If

exit_sub:
   ReleaseObject rs_SurveyTypes
   RWEB_Close
   Exit Sub
    
err_handler:
    
   LogError Err.Number, Err.Description, Me.Name & ".LoadSurveyTypeData()"
   Resume exit_sub
  
End Sub


Private Sub SetupGridRecordSet(Optional RecordId As String = "") ', Optional sSortOrder As String = "")
Dim sSql As String
Dim i As Integer
Dim X As Variant
Dim lVar As Long
Dim sSelectSQL As String

   On Error GoTo err_handler
  
   lBackColor = 0
MaxRow = 0
dbgSurveyData.ReBind
DoEvents
  
   sSql = " SELECT *"
   sSql = sSql & " FROM Dir_Survey_Station "
   sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   'sSQL = sSQL & " ORDER BY Station_Seq,Survey_Depth"
   sSql = sSql & " ORDER BY Survey_Depth"


    ReleaseObject rsSurveyData
    ReleaseObject rsSurveyDataUOM
    
    Set rsSurveyData = New ADODB.Recordset
    Set rsSurveyDataUOM = New ADODB.Recordset        'clone of rs_Pressures

    rsSurveyData.CursorLocation = adUseClient
    RWEB_Open
    rsSurveyData.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    'rs_LoggingRuns.Properties.Item("Unique Table") = "Wireline_Pressure_Data_Table"
    rsSurveyData.Properties.Item("Unique Table") = "Dir_Survey_Station"
    rsSurveyData.Properties.Item("Update Criteria") = adCriteriaKey
    'rs_Pressures.Sort = sSort
    Set rsSurveyData.ActiveConnection = Nothing
    
    'UOM clone  - display only
    rsSurveyDataUOM.CursorLocation = adUseClient
    rsSurveyDataUOM.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsSurveyDataUOM.Properties.Item("Unique Table") = "Dir_Survey_Station"
    rsSurveyDataUOM.Properties.Item("Update Criteria") = adCriteriaKey
    'rs_Pressures.Sort = sSort
    Set rsSurveyDataUOM.ActiveConnection = Nothing
    RWEB_Close

 If rsSurveyDataUOM.State = adStateOpen Then
 If Not rsSurveyDataUOM.EOF Then
   With rsSurveyDataUOM
      .MoveFirst
      Do While Not .EOF
   '        For i = LBound(fNames) To UBound(fNames)
   '            Set fld = rsSurveyDataUOM.Fields(fNames(i))
   '            X = cu.getX(stbl, fld.Name, fld.Value)
   '            rsSurveyDataUOM.Fields(fNames(i)).Value = X
   '        Next
         .Fields("Survey_Depth").value = cu.getX("Dir_Survey_Station", "Survey_Depth", .Fields("Survey_Depth").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Inclination").value = cu.getX("Dir_Survey_Station", "Inclination", .Fields("Inclination").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Azimuth").value = cu.getX("Dir_Survey_Station", "Azimuth", .Fields("Azimuth").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("TVDRT").value = cu.getX("Dir_Survey_Station", "TVDRT", .Fields("TVDRT").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("TVDSS").value = cu.getX("Dir_Survey_Station", "TVDSS", .Fields("TVDSS").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Local_Y").value = cu.getX("Dir_Survey_Station", "Local_Y", .Fields("Local_Y").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Local_X").value = cu.getX("Dir_Survey_Station", "Local_X", .Fields("Local_X").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Build_Rate").value = cu.getX("Dir_Survey_Station", "Build_Rate", .Fields("Build_Rate").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Walk_Rate").value = cu.getX("Dir_Survey_Station", "Walk_Rate", .Fields("Walk_Rate").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("DLS").value = cu.getX("Dir_Survey_Station", "DLS", .Fields("DLS").value)
         .MoveNext
      Loop
   
      .MoveFirst
      Do While Not .EOF
         .Fields("Vert_Section").value = cu.getX("Dir_Survey_Station", "Vert_Section", .Fields("Vert_Section").value)
         .MoveNext
      Loop
   
   End With
 End If
 End If
 
   DoEvents
    MaxRow = rsSurveyData.RecordCount
    MaxCol = dbgSurveyData.Columns.Count ' - 1
    
    dbgSurveyData.ReBind
    DoEvents
    If MaxRow > 0 Then
        If RecordId <> "" Then
            rsSurveyData.MoveFirst
            rsSurveyData.Find "Station_ID = " & SqlChar(RecordId)
            DoEvents
            If rsSurveyData.EOF Then
               rsSurveyData.MoveLast
            End If
        Else
            rsSurveyData.MoveFirst
            dbgSurveyData.Bookmark = MakeBookmark(rsSurveyData.AbsolutePosition)
        End If
        'dbgSurveyData.Bookmark = MakeBookmark(rsSurveyData.AbsolutePosition)
    End If
    
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".SetupGridRecordet"
   Resume exit_sub
      
End Sub


Private Function GetNewBookmark() As Variant
Dim ors As ADODB.Recordset
Dim lLastSeq As Long
Dim NewAuto As String

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

   On Error GoTo err_handler

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
    
   On Error GoTo SkipSequence
   Set ors = rsSurveyData.Clone
   ors.MoveLast
   lLastSeq = ors.Fields("Station_Seq").value
   
SkipSequence:
   ReleaseObject ors
   On Error GoTo err_handler
    
' Add a new row to the dataset
    rsSurveyData.AddNew
    rsSurveyDataUOM.AddNew

On Error Resume Next
TryAgain:
    NewAuto = CreateGUID
    rsSurveyData.Fields("Station_ID").value = NewAuto
    If Err.Number = -2147217887 Then
      Err.Clear
      GoTo TryAgain
    End If
    rsSurveyDataUOM.Fields("Station_ID").value = NewAuto
On Error GoTo err_handler
    
    rsSurveyData.Fields("Station_Seq").value = lLastSeq + 1
    rsSurveyData.Fields("Dir_Survey_ID").value = sSurveyID
    rsSurveyData.Fields("Survey_Depth").value = 0
    rsSurveyData.Fields("Inclination").value = 0
    rsSurveyData.Fields("Azimuth").value = 0
    rsSurveyData.Fields("Survey_Type_ID").value = dbSurveyType.Columns(0).value
    
    'rs![WRAuto] = frmWLPressureHeader.lCurrentLoggingRun
    rsSurveyDataUOM.Fields("Station_Seq").value = lLastSeq + 1
    rsSurveyDataUOM.Fields("Dir_Survey_ID").value = sSurveyID
    rsSurveyDataUOM.Fields("Survey_Depth").value = 0
    rsSurveyDataUOM.Fields("Inclination").value = 0
    rsSurveyDataUOM.Fields("Azimuth").value = 0
    rsSurveyDataUOM.Fields("Survey_Type_ID").value = dbSurveyType.Columns(0).value
    
 '  rs_Pressures![well sequence] = WellID
    rsSurveyData.Update
    rsSurveyDataUOM.Update
    DoUpdateBatch
    DataChanged = True
'
' Calibrate the scroll bars based on the new dataset
' size.
    dbgSurveyData.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function
      
End Function


Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

Dim index As Long
Dim X As Variant
Dim fNAME As String
Dim sPointType As String
Dim sEntryType As String
Dim dblVar As Double

    On Error GoTo err_handler
    
' Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or _
       Col >= MaxCol Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData = False
    Else
       
       rsSurveyData.AbsolutePosition = index
       rsSurveyDataUOM.AbsolutePosition = index
   '   rs_Pressures.Edit
     
      fNAME = ""
       Select Case Col
            Case 0
               fNAME = "Survey_Depth"
            Case 1
               fNAME = "Inclination"
            Case 2
               fNAME = "Azimuth"
            Case 3
               fNAME = "TVDRT"
            Case 4
               fNAME = "TVDSS"
            Case 5
               fNAME = "Local_Y"
            Case 6
               fNAME = "Local_X"
            Case 7
               fNAME = "Build_Rate"
            Case 8
               fNAME = "Walk_Rate"
            Case 9
              rsSurveyData.Fields("UTM_Y").value = IIf(Len(Userval) = 0, Null, Userval)
              rsSurveyDataUOM.Fields("UTM_Y").value = IIf(Len(Userval) = 0, Null, Userval)
            Case 10
              rsSurveyData.Fields("UTM_X").value = IIf(Len(Userval) = 0, Null, Userval)
              rsSurveyDataUOM.Fields("UTM_X").value = IIf(Len(Userval) = 0, Null, Userval)
            Case 11
               fNAME = "DLS"
            Case 12
               fNAME = "Vert_Section"
            Case 13
              rsSurveyData.Fields("Station_No").value = IIf(Len(Userval) = 0, Null, Userval)
            Case 14
              rsSurveyData.Fields("Comments").value = IIf(Len(Userval) = 0, Null, Userval)
              'rsSurveyDataUOM.Fields("Comments").Value = IIf(Len(Userval) = 0, Null, Userval)
            
            Case 15
               sPointType = "Nml"
               If Userval = "Interpolated" Then
                  sPointType = "Int"
               ElseIf Userval = "Extrapolated" Then
                  sPointType = "Ex"
               End If
               rsSurveyData.Fields("Survey_Point_Type_ID").value = sPointType
            
            Case 16
               sEntryType = "Man"
               If Userval = "Imported" Then
                  sEntryType = "Imp"
               'ElseIf Userval = "Calculated" Then
               '   sEntryType = "Cal"
               End If
               rsSurveyData.Fields("Survey_Entry_Type").value = sEntryType
              
            Case 16   'EntryType
               sEntryType = "Manual"
               If Not IsNull(rsSurveyData.Fields("Survey_Entry_Type").value) Then
                  If rsSurveyData.Fields("Survey_Entry_Type").value = "Imp" Then
                     sEntryType = "Imported"
                  'ElseIf rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal" Then
                  '   sEntryType = "Calculated"
                  End If
               End If
              
            Case 19  'SurveyType
              rsSurveyData.Fields("Survey_Type_ID").value = IIf(Len(Userval) = 0, Null, Userval)
            Case 20  'Calculated
              rsSurveyData.Fields("Calculated").value = IIf(Len(Userval) = 0, 0, Userval)
            Case Else
            ' this should not have happened!
        End Select
    
      If fNAME <> "" Then
          If Len(Userval) = 0 Then
            If fNAME = "Survey_Depth" Or fNAME = "Azimuth" Or fNAME = "Inclination" Then
               rsSurveyData.Fields(fNAME).value = 0
               rsSurveyDataUOM.Fields(fNAME).value = 0
            Else
             rsSurveyData.Fields(fNAME).value = Null
             rsSurveyDataUOM.Fields(fNAME).value = Null
            End If
          Else
             dblVar = cu.storeY("Dir_Survey_Station", fNAME, Userval)
             rsSurveyData.Fields(fNAME).value = dblVar
             rsSurveyDataUOM.Fields(fNAME).value = Userval
          End If
      End If
      StoreUserData = True
       
   End If
    
exit_function:
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
   Resume Next 'exit_function
Resume
End Function


Private Function DeleteRow(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.
Dim bInTran As Boolean
Dim lErr As Long
Dim sErr As String
Dim i As Long, index As Long
Dim j As Integer

   On Error GoTo err_handler

   'Figure out which row index the bookmark refers to
   index = IndexFromBookmark(Bookmark, 0)
    
   If index < abs_Start Or index >= MaxRow + abs_Start Then
      ' Row index is invalid, so exit the delete,
      ' indicating failure.
      DeleteRow = False
      Exit Function
   End If
    
    
   rsSurveyData.AbsolutePosition = index
   rsSurveyDataUOM.AbsolutePosition = index
   
   RWEB_Open
   cnRweb.BeginTrans
   bInTran = True
    
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
      NavDeleteForeignKey "Dir_Survey_Station", rsSurveyData.Fields("Station_ID").value, 0, False, False
   End If
   
   'If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
      rsSurveyData.Delete
      rsSurveyDataUOM.Delete
   'Else
   '   cnRweb.Execute "DELETE FROM Wireline_Pressure_Data_Table WHERE WPDAuto=" & SqlChar(rs_Pressures.Fields("WPDAuto").Value)
   'End If
   
   cnRweb.CommitTrans
   bInTran = False
   RWEB_Close
   


   DataChanged = True
   DoUpdateBatch

   DeleteRow = True

   'Decrement the number of rows in the dataset
   MaxRow = MaxRow - 1

   'Calibrate scroll bars based on new dataset size
   dbgSurveyData.ApproxCount = MaxRow
   
exit_function:
   Set rsSurveyData.ActiveConnection = Nothing
   Exit Function
  
err_handler:
   lErr = Err.Number
   sErr = Err.Description
   
   If bInTran Then
      cnRweb.RollbackTrans
      bInTran = False
   End If
   
   LogError lErr, sErr, Me.Name & ".DeleteRow"
   Resume exit_function
  
End Function


Private Sub DoUpdateBatch()
On Error GoTo err_handler

    If DataChanged Then
        RWEB_Open
        Set rsSurveyData.ActiveConnection = cnRweb
        rsSurveyData.UpdateBatch
        Set rsSurveyData.ActiveConnection = Nothing
        RWEB_Close
    End If

''    btnExport.Enabled = rs_Pressures.RecordCount > 0
'   tbrWireline.Buttons("Export").Enabled = rs_Pressures.RecordCount > 0
'   tbrWireline.Buttons("Export").Enabled = False
'   tbrWireline.Buttons("Export").Visible = False
'
''    btnPlot.Enabled = rs_Pressures.RecordCount > 0
'    tbrWireline.Buttons("Graph").Enabled = rs_Pressures.RecordCount > 0
'    If rsSurveyData.RecordCount = 0 Then
''      btnSampling.Enabled = False
'      tbrWireline.Buttons("Sampling").Enabled = False
'    End If
    
exit_sub:
   DataChanged = False
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoUpdateBatch"
   Err.Clear
   Unload Me
  
End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long
Dim bm As Variant
'Dim X As Variant
Dim sPointType As String
Dim sEntryType As String
Dim sTxt As String
'Dim lOldMousePtr As Long

    If rsSurveyData Is Nothing Then Exit Function
    On Error GoTo err_handler
      
'   lOldMousePtr = Screen.MousePointer
'   Screen.MousePointer = vbHourglass

'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rsSurveyData.Bookmark
        On Error GoTo err_handler
        
        rsSurveyData.AbsolutePosition = index
        rsSurveyDataUOM.AbsolutePosition = index
      
        Select Case Col
'            Case 47
'              GetUserData = rs_Pressures.Fields("Run_Number").Value
            Case 0
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Survey_Depth", rsSurveyData.Fields("Survey_Depth").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Survey_Depth").value, sFmtMD) '"0.00")
            Case 1
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Inclination", rsSurveyData.Fields("Inclination").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Inclination").value, sFmtInc) '"0.00")
            Case 2
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Azimuth", rsSurveyData.Fields("Azimuth").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Azimuth").value, sFmtAz) '"0.00")
            Case 3
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "TVDRT", rsSurveyData.Fields("TVDRT").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("TVDRT").value, sFmtTVD) '"0.00")
            Case 4
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "TVDSS", rsSurveyData.Fields("TVDSS").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("TVDSS").value, sFmtTVDSS) '"0.00")
            Case 5   'NS
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Local_Y", rsSurveyData.Fields("Local_Y").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Local_Y").value, sFmtNS) ' "0.00")
            Case 6   'EW
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Local_X", rsSurveyData.Fields("Local_X").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Local_X").value, sFmtEW) ' "0.00")
            Case 7   'Build_Rate
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Build_Rate", rsSurveyData.Fields("Build_Rate").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Build_Rate").value, sFmtBuild) ' "0.00")
            Case 8   'Walk_Rate
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Walk_Rate", rsSurveyData.Fields("Walk_Rate").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Walk_Rate").value, sFmtTurn) ' "0.00")
            Case 9   'Northing
               If Not IsNull(rsSurveyData.Fields("UTM_Y").value) Then
                  GetUserData = Format$(Abs(rsSurveyData.Fields("UTM_Y").value), sFmtNorth) ' "0.00")
               Else
                  GetUserData = Format$(rsSurveyData.Fields("UTM_Y").value, sFmtNorth) ' "0.00")
               End If
            Case 10   'Easting
              GetUserData = Format$(rsSurveyData.Fields("UTM_X").value, sFmtEast) ' "0.00")
            Case 11   'DLS
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "DLS", rsSurveyData.Fields("DLS").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("DLS").value, sFmtDL) ' "0.00")
            Case 12   'Vert_Section
              'GetUserData = Format$(cu.getX("Dir_Survey_Station", "Vert_Section", rsSurveyData.Fields("Vert_Section").Value), "0.00")
              GetUserData = Format$(rsSurveyDataUOM.Fields("Vert_Section").value, sFmtVS) ' "0.00")
            Case 13   'Station_No
              GetUserData = rsSurveyData.Fields("Station_No").value
              
            Case 14   'Comments
              GetUserData = rsSurveyData.Fields("Comments").value
            Case 15   'PointType
               sPointType = "Normal"
               If Not IsNull(rsSurveyData.Fields("Survey_Point_Type_ID").value) Then
                  If rsSurveyData.Fields("Survey_Point_Type_ID").value = "Int" Then
                     sPointType = "Interpolated"
                  ElseIf rsSurveyData.Fields("Survey_Point_Type_ID").value = "Ex" Then
                     sPointType = "Extrapolated"
                  End If
               End If
               GetUserData = sPointType
              
            Case 16   'EntryType
               sEntryType = "Manual"
               If Not IsNull(rsSurveyData.Fields("Survey_Entry_Type").value) Then
                  If rsSurveyData.Fields("Survey_Entry_Type").value = "Imp" Then
                     sEntryType = "Imported"
                  'ElseIf rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal" Then
                  '   sEntryType = "Calculated"
                  End If
               End If
               GetUserData = sEntryType
              
            Case 17   'Latitude
               'GetUserData = rsSurveyData.Fields("Lat_Deg").Value & " " &  & " " &
               sTxt = ""
               If Not IsNull(rsSurveyData.Fields("Lat_Deg").value) Then
                   sTxt = Format(Abs(rsSurveyData.Fields("Lat_Deg").value), "000")
               End If
               sTxt = sTxt & Chr(176) & " " & Format(rsSurveyData.Fields("Lat_Min").value, "00") & "' " & Format(rsSurveyData.Fields("Lat_Sec").value, "00.000")
               If Not IsNull(rsSurveyData.Fields("Lat_Deg").value) Then
                  If rsSurveyData.Fields("Lat_Deg").value < 0 Then
                     sTxt = sTxt & " S" 'outh"
                  Else
                     sTxt = sTxt & " N" 'orth"
                  End If
               End If
               GetUserData = sTxt
               
            Case 18   'Longitude
               'GetUserData = rsSurveyData.Fields("Long_Deg").Value & " " & rsSurveyData.Fields("Long_Min").Value & " " & rsSurveyData.Fields("Long_Sec").Value
               sTxt = ""
               If Not IsNull(rsSurveyData.Fields("Long_Deg").value) Then
                   sTxt = Format(Abs(rsSurveyData.Fields("Long_Deg").value), "000")
               End If
               sTxt = sTxt & Chr(176) & " " & Format(rsSurveyData.Fields("Long_Min").value, "00") & "' " & Format(rsSurveyData.Fields("Long_Sec").value, "00.000")
               If Not IsNull(rsSurveyData.Fields("Long_Deg").value) Then
                   If rsSurveyData.Fields("Long_Deg").value < 0 Then
                       sTxt = sTxt & " W" 'est"
                   Else
                       sTxt = sTxt & " E" 'ast"
                   End If
               End If
               GetUserData = sTxt
              
            Case 19  'SurveyType
               If Not IsNull(rsSurveyData.Fields("Survey_Type_ID").value) Then
                   GetUserData = rsSurveyData.Fields("Survey_Type_ID").value
               End If
              
            Case 20  'Calculated
               If Not IsNull(rsSurveyData.Fields("Calculated").value) Then
                   GetUserData = rsSurveyData.Fields("Calculated").value
               End If
              
'        '   UOM conversion
'            Case 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18, 20, 21, 22, 23, 36, 37, 40, 41
'            ' Set fld = rs_Pressures.Fields(Getfld(Col))
'            ' X = cu.getX(stbl, fld.Name, fld.Value)
'              Set fld = rs.Fields(Getfld(Col))
'              GetUserData = Format(fld.Value, Getfmt(Col))
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rsSurveyData.Bookmark = bm
        
    End If
    
exit_function:
'   Screen.MousePointer = lOldMousePtr
   Exit Function
   
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
   End If
   Resume exit_function
Resume
End Function


Private Sub tbrSurvey_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim oAddPoint As frmSurveyAddPoint
Dim oGraph As frmSurveyGraph
Dim LatDeg As Integer
Dim LatMin As Integer
Dim LatSec As Double
Dim LongDeg As Integer
Dim LongMin As Integer
Dim LongSec As Double
Dim oGlobalUpdate As frmSurveyGlobalUpdate

Dim oLessonForm As frmLessonsLearned
Dim oDocLinksForm As frmDocLinks
'Dim frm As frmDiscussion
Dim tmpVal As Double

Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   bInHere = True
   
'DoEvents
   If (Button.Key <> "btnDeleteSurvey") And (Button.Key <> "btnDiscuss") Then
      If Not bInAddMode Then
         If Not UpdateSurvey Then
            GoTo exit_sub
         Else
         End If
      End If
      
      If bInAddMode Then
         If ValidateSurvey Then
            If InsertSurvey Then
               'cmdAddSurvey.Enabled = True
               'cmdDeleteSurvey.Enabled = True
               
               'InitForm
               ShowAvailableSurveys
               ShowSurvey
            End If
         Else
            GoTo exit_sub
         End If
      End If
   End If
   
   
   Select Case Button.Key
      Case "btnGlobalUpdate":
         Set oGlobalUpdate = New frmSurveyGlobalUpdate
         oGlobalUpdate.sSurveyID = sSurveyID
         oGlobalUpdate.Show vbModal, Me
         ReleaseObject oGlobalUpdate
         
      Case "btnPrint":
         PrintSurvey
         
         
         
      Case "btnEdit":
         dbgSurveyData.MultiSelect = dbgMultiSelectNone
         dbgSurveyData.AllowAddNew = bWriteOK And modMain.blnWriteSurveys
         dbgSurveyData.AllowDelete = bWriteOK And modMain.blnWriteSurveys
         dbgSurveyData.AllowUpdate = bWriteOK And modMain.blnWriteSurveys
      
         dbgSurveyData.MarqueeStyle = dbgFloatingEditor
         Do While dbgSurveyData.SelBookmarks.Count > 0
            dbgSurveyData.SelBookmarks.Remove 0
         Loop
         
      Case "btnBrowse":
         dbgSurveyData.MultiSelect = dbgMultiSelectExtended
         dbgSurveyData.AllowAddNew = False
         dbgSurveyData.AllowDelete = False
         dbgSurveyData.AllowUpdate = False
         
         dbgSurveyData.MarqueeStyle = dbgHighlightRow
         
      
      Case "btnNewSurvey":
         Call cmdAddSurvey_Click
         
      Case "btnCopySurvey":
         CopySurvey
         
      Case "btnDeleteSurvey":
         Call cmdDeleteSurvey_Click
   
      Case "btnImportSurvey":
         Call cmdImportSurvey_Click
         
      Case "btnExportToExcel"
         Dim sExportFileName As String
         sExportFileName = "Survey_Data"
         Call ConvertGridToExcel(Me, dbgSurveyData, sLocalPath, sExportFileName)
   
      Case "btnPlot":

         Set oGraph = New frmSurveyGraph
         Set oGraph.ors = New ADODB.Recordset
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-5.  Update variable global at frmSurveyGraph
'-------------------------------------------------------------------------------
         'oGraph.pbExistDefinitive = bExistDefinitive
         'oGraph.oRS.Open rsSurveyDataUOM.Clone
         oGraph.sGraphSurveyID = SqlChar(sSurveyID)
         
         oGraph.Show vbModal, Me
         
         ReleaseObject oGraph

      Case "btnInsertPoint":
         Call cmdInsertPoint_Click
      
      Case "btnDeletePoint":
         On Error Resume Next
         If dbgSurveyData.row <> -1 Then
            tmpVal = dbgSurveyData.Columns(0).value
            
            If MsgBox("Delete Survey Point at Measured Depth: " & dbgSurveyData.Columns(0).value, vbQuestion + vbYesNo, "Delete Survey Point") = vbYes Then
               Call dbgSurveyData.Delete
            End If
         End If
         On Error GoTo err_handler
         
      Case "btnCalcPoint":
         
         dbgSurveyData.Update
         If dbgSurveyData.Columns(15).value = "Normal" Then
            cmdCalcPoint_Click
         ElseIf dbgSurveyData.Columns(15).value = "Interpolated" Then
            cmdInterpolate_Click
         End If
         'Call cmdCalcPoint_Click
      Case "btnCalcAllPoints":
         Call cmdCalculateAll_Click
      
      Case "btnExtrapolate":
         ExtrapMe
         
      Case "btnInterpolatePoint":
Dim sSql As String
Dim lNextSeq As Long
Dim sNewStationID As String
Dim lVar As Long
Dim sngRowTop As Double
Dim lnFirstRow As Long
            
         On Error GoTo err_handler
'         lnFirstRow = CLng(dbgSurveyData.FirstRow)
'         dbgSurveyData.SetFocus
'         lNextSeq = dbgSurveyData.Columns(13).Value
         
         Set oAddPoint = New frmSurveyAddPoint
         oAddPoint.nDecMD = nDecMD
         oAddPoint.nDecAz = nDecAz
         oAddPoint.nDecInc = nDecInc
         
         oAddPoint.sSurveyID = sSurveyID
         oAddPoint.dblMeasuredDepth = 0
         oAddPoint.Init_InterpolateMode
         oAddPoint.Show vbModal, Me
         
         
         
         If oAddPoint.bOK Then
            
'            On Error GoTo err_handler
'            lnFirstRow = CLng(dbgSurveyData.FirstRow)
'            dbgSurveyData.SetFocus
'            lNextSeq = dbgSurveyData.Columns(13).Value
            
'            sSQL = "UPDATE Dir_Survey_Station "
'            sSQL = sSQL & " SET Station_Seq=Station_Seq+1 "
'            sSQL = sSQL & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
'            sSQL = sSQL & " AND Station_Seq >= " & lNextSeq
'            RWEB_Open
'            cnRweb.Execute sSQL, lVar
'
'            lNextSeq = lNextSeq '+ 1
            
            sNewStationID = CreateGUID
            sCurrStationID = sNewStationID
            
            'sSQL = "INSERT INTO Dir_Survey_Station (Station_ID,Dir_Survey_ID,Station_Seq,Survey_Depth,Inclination,Azimuth)"
            'sSQL = sSQL & " VALUES ("
            'sSQL = sSQL & " " & SqlChar(sNewStationID)
            'sSQL = sSQL & "," & SqlChar(sSurveyID)
            'sSQL = sSQL & "," & lNextSeq
            'sSQL = sSQL & "," & cu.storeY("Dir_Survey_Station", "Survey_Depth", oInterp.dblMeasuredDepth)
            'sSQL = sSQL & ",0"
            'sSQL = sSQL & ",0"
            'sSQL = sSQL & " )"
            'cnRweb.Execute sSQL
            'DoEvents
            
            'SetupGridRecordSet sNewStationID
            Set oNewPoint = InterpolatePoint(oAddPoint.dblMeasuredDepth, sSurveyID, , nDecMD)
            If Not oNewPoint Is Nothing Then
            'Call cmdInterpolate_Click
            '
            oNewPoint.Northing = Abs(oNewPoint.Northing)
            oNewPoint.Northing = oNewPoint.Northing * m_dblNorthingFactor
            
               UTM2Geo oNewPoint.Easting, oNewPoint.Northing, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
               
               
               
               'rsSurveyData.Find "Station_ID=" & SqlChar(sCurrStationID)
               rsSurveyData.AddNew
               
               rsSurveyData.Fields("Station_ID").value = sNewStationID
               rsSurveyData.Fields("Dir_Survey_ID").value = sSurveyID
               
               'rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
      '         rsSurveyDataUOM.Bookmark = rsSurveyData.Bookmark
               
               rsSurveyData.Fields("Survey_Depth").value = cu.storeY("Dir_Survey_Station", "Survey_Depth", oNewPoint.MeasuredDepth)
               rsSurveyData.Fields("Inclination").value = cu.storeY("Dir_Survey_Station", "Inclination", oNewPoint.Inclination)
               rsSurveyData.Fields("Azimuth").value = cu.storeY("Dir_Survey_Station", "Azimuth", oNewPoint.Azimuth)
               
               rsSurveyData.Fields("TVDRT").value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
               
               rsSurveyData.Fields("TVDSS").value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)
               
               rsSurveyData.Fields("Local_Y").value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)
               rsSurveyData.Fields("Local_X").value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)
               rsSurveyData.Fields("Build_Rate").value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)
               rsSurveyData.Fields("Walk_Rate").value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)
               rsSurveyData.Fields("UTM_Y").value = oNewPoint.Northing
               rsSurveyData.Fields("UTM_X").value = oNewPoint.Easting
               rsSurveyData.Fields("DLS").value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)
               rsSurveyData.Fields("Vert_Section").value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)
               
               rsSurveyData.Fields("Survey_Entry_Type").value = "Man" '"Cal"
               rsSurveyData.Fields("Survey_Point_Type_ID").value = "Int"
               rsSurveyData.Fields("Calculated").value = 1
               
               rsSurveyData.Fields("Lat_Deg").value = LatDeg
               rsSurveyData.Fields("Lat_Min").value = LatMin
               rsSurveyData.Fields("Lat_Sec").value = LatSec
               rsSurveyData.Fields("Long_Deg").value = LongDeg
               rsSurveyData.Fields("Long_Min").value = LongMin
               rsSurveyData.Fields("Long_Sec").value = LongSec
               
               rsSurveyData.Update
               
               
      '         rsSurveyDataUOM.Fields("Survey_Depth").Value = cu.storeY("Dir_Survey_Station", "Survey_Depth", oNewPoint.MeasuredDepth)
      '         rsSurveyDataUOM.Fields("Inclination").Value = cu.storeY("Dir_Survey_Station", "Inclination", oNewPoint.Inclination)
      '         rsSurveyDataUOM.Fields("Azimuth").Value = cu.storeY("Dir_Survey_Station", "Azimuth", oNewPoint.Azimuth)
      '         rsSurveyDataUOM.Fields("TVDRT").Value = oNewPoint.TrueVerticalDepth
      '         rsSurveyDataUOM.Fields("TVDSS").Value = oNewPoint.TrueVerticalDepth - dblRigRT
      '         rsSurveyDataUOM.Fields("Local_Y").Value = oNewPoint.NorthSouth
      '         rsSurveyDataUOM.Fields("Local_X").Value = oNewPoint.EastWest
      '         rsSurveyDataUOM.Fields("Build_Rate").Value = oNewPoint.BuildRate
      '         rsSurveyDataUOM.Fields("Walk_Rate").Value = oNewPoint.TurnRate
      '         rsSurveyDataUOM.Fields("UTM_Y").Value = oNewPoint.Northing
      '         rsSurveyDataUOM.Fields("UTM_X").Value = oNewPoint.Easting
      '         rsSurveyDataUOM.Fields("DLS").Value = oNewPoint.DogLegSeverity
      '         rsSurveyDataUOM.Fields("Vert_Section").Value = oNewPoint.VerticalSection
      '
      '         rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
      '         rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value = "Int"
            
               RWEB_Open
               'Set oRS.ActiveConnection = cnRweb
               'oRS.UpdateBatch
               'Set oRS.ActiveConnection = Nothing
               Set rsSurveyData.ActiveConnection = cnRweb
               rsSurveyData.UpdateBatch
               Set rsSurveyData.ActiveConnection = Nothing
               RWEB_Close
               
               SetupGridRecordSet sCurrStationID
            
            End If
         End If
         
      Case "btnProperties":
         Call SurveyProperties
         
      Case "btnLessons":
         On Error GoTo err_handler
         
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Lessons Learned...")
         
         Set oLessonForm = New frmLessonsLearned
         
         oLessonForm.Well = Current.Well.ID
         oLessonForm.Hole = Current.Well.HoleID
         oLessonForm.SourceKeyId = sSurveyID
         oLessonForm.SourceTableName = "Dir_Survey_Hdr"
         oLessonForm.SourceTitle = "Survey"
         oLessonForm.SourceItem = txtSurvey(0).Text 'Survey name
         
         oLessonForm.Show vbModal, Me
  
         Screen.MousePointer = vbHourglass
         DoEvents
  
      Case "btnDocLinking":
         On Error GoTo err_handler
  
         Screen.MousePointer = vbHourglass
         ShowStatus ("Loading Linked Documents...")

         Set oDocLinksForm = New frmDocLinks

         oDocLinksForm.Well = Current.Well.ID
         oDocLinksForm.Hole = Current.Well.HoleID
         If Current.Well.HoleID <> sSurveyHoleID Then oDocLinksForm.EditMode = 0 'Force View Only Mode
         
         oDocLinksForm.SourceKeyId = sSurveyID
         oDocLinksForm.SourceTableName = "Dir_Survey_Hdr"
         
         oDocLinksForm.SourceTitle = "Survey"
         oDocLinksForm.SourceItem = txtSurvey(0).Text    'Survey name
         
         oDocLinksForm.Show vbModal, Me
        
         Screen.MousePointer = vbHourglass
         DoEvents
      
      Case "btnDiscuss":
         Discussions Survey

      Case "btnPaste":
         PasteFromClipboard
         SetupGridRecordSet
         
      Case "btnCopy":
         dbgSurveyData.Update
         CopySurveyToClipboard
         
   End Select
   
exit_sub:
'   ReleaseObject frm
   ReleaseObject oGlobalUpdate
   ReleaseObject oLessonForm
   ReleaseObject oDocLinksForm
   
   RWEB_Close
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   bInHere = False
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".tbrSurvey_ButtonClick()"
   Resume exit_sub
Resume

End Sub


Sub SurveyProperties()
Dim oDecimals As frmSurveyDecimals

   Set oDecimals = New frmSurveyDecimals
   
   With oDecimals
      .nDecMD = nDecMD
      .nDecInc = nDecInc
      .nDecAz = nDecAz
      .nDecTVD = nDecTVD
      .nDecTVDSS = nDecTVDSS
      .nDecNS = nDecNS
      .nDecEW = nDecEW
      .nDecBuild = nDecBuild
      .nDecTurn = nDecTurn
      .nDecNorth = nDecNorth
      .nDecEast = nDecEast
      .nDecDL = nDecDL
      .nDecVS = nDecVS
      
      .InitForm
      
      .Show vbModal, Me
      
      If .bOK Then
         nDecMD = .nDecMD
         nDecInc = .nDecInc
         nDecAz = .nDecAz
         nDecTVD = .nDecTVD
         nDecTVDSS = .nDecTVDSS
         nDecNS = .nDecNS
         nDecEW = .nDecEW
         nDecBuild = .nDecBuild
         nDecTurn = .nDecTurn
         nDecNorth = .nDecNorth
         nDecEast = .nDecEast
         nDecDL = .nDecDL
         nDecVS = .nDecVS
      
         SetSurveyFormatting
      End If
   End With
   
   ReleaseObject oDecimals
End Sub


Function SetSurveyFieldFormat(ByVal nDecimals As Integer) As String
   If nDecimals > 0 Then
      SetSurveyFieldFormat = "0." & String$(nDecimals, "0")
   Else
      SetSurveyFieldFormat = "0"
   End If

End Function

Function GetDecimalDigits(ByVal ProjectID As String, ByVal TableName As String, ByVal FieldName As String) As Integer
   Dim sSql As String
   Dim rs_DecimalDigits As ADODB.Recordset
   Dim result As Integer
   
   sSql = "select Metric, Imperial, API, Custom " _
          & "from tbl_Decimal_Digits " _
          & "where Project_ID = " & SqlGUID(ProjectID) & " And TableName = '" & LTrim(RTrim(TableName)) & "' And FieldName = '" & LTrim(RTrim(FieldName)) & "'" _
          & "Order by TableName, FieldName "
          
   Set rs_DecimalDigits = New ADODB.Recordset
   rs_DecimalDigits.CursorLocation = adUseClient
   RWEB_Open
   rs_DecimalDigits.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs_DecimalDigits.ActiveConnection = Nothing
   RWEB_Close
   
   '   Case "ImperialUnits_Id": UnitType = 0
   '   Case "MetricUnits_Id": UnitType = 1
   '   Case "API_Units_Id": UnitType = 2
   '   Case "CustomUnits_Id": UnitType = 3
   If Cur_DisplayUnit = "MetricUnits_Id" Then
      result = rs_DecimalDigits.Fields("Metric").value
   ElseIf Cur_DisplayUnit = "ImperialUnits_Id" Then
      result = rs_DecimalDigits.Fields("Imperial").value
   ElseIf Cur_DisplayUnit = "API_Units_Id" Then
      result = rs_DecimalDigits.Fields("API").value
   ElseIf Cur_DisplayUnit = "CustomUnits_Id" Then
      result = rs_DecimalDigits.Fields("Custom").value
   End If
   
   GetDecimalDigits = result
End Function

Sub SetSurveyFormatting()
'   sFmtMD = SetSurveyFieldFormat(nDecMD)
'   sFmtInc = SetSurveyFieldFormat(nDecInc)
'   sFmtAz = SetSurveyFieldFormat(nDecAz)
'   sFmtTVD = SetSurveyFieldFormat(nDecTVD)
'   sFmtTVDSS = SetSurveyFieldFormat(nDecTVDSS)
'   sFmtNS = SetSurveyFieldFormat(nDecNS)
'   sFmtEW = SetSurveyFieldFormat(nDecEW)
'   sFmtBuild = SetSurveyFieldFormat(nDecBuild)
'   sFmtTurn = SetSurveyFieldFormat(nDecTurn)
'   sFmtNorth = SetSurveyFieldFormat(nDecNorth)
'   sFmtEast = SetSurveyFieldFormat(nDecEast)
'   sFmtDL = SetSurveyFieldFormat(nDecDL)
'   sFmtVS = SetSurveyFieldFormat(nDecVS)
   nDecMD = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Survey_Depth")
   sFmtMD = SetSurveyFieldFormat(nDecMD)
   nDecInc = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Inclination")
   sFmtInc = SetSurveyFieldFormat(nDecInc)
   nDecAz = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Azimuth")
   sFmtAz = SetSurveyFieldFormat(nDecAz)
   nDecTVD = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "TVDRT")
   sFmtTVD = SetSurveyFieldFormat(nDecTVD)
   nDecTVDSS = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "TVDSS")
   sFmtTVDSS = SetSurveyFieldFormat(nDecTVDSS)
   nDecNS = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Local_Y")
   sFmtNS = SetSurveyFieldFormat(nDecNS)
   nDecEW = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Local_X")
   sFmtEW = SetSurveyFieldFormat(nDecEW)
   nDecBuild = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Build_Rate")
   sFmtBuild = SetSurveyFieldFormat(nDecBuild)
   nDecTurn = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Walk_Rate")
   sFmtTurn = SetSurveyFieldFormat(nDecTurn)
   nDecNorth = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "UTM_Y")
   sFmtNorth = SetSurveyFieldFormat(nDecNorth)
   nDecEast = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "UTM_X")
   sFmtEast = SetSurveyFieldFormat(nDecEast)
   nDecDL = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "DLS")
   sFmtDL = SetSurveyFieldFormat(nDecDL)
   nDecVS = GetDecimalDigits(Project.ID, "Dir_Survey_Station", "Vert_Section")
   sFmtVS = SetSurveyFieldFormat(nDecVS)
End Sub


Function TruncateValue(ByVal dblVal As Double, ByVal nDecs As Integer) As Double
Dim dblFactor As Double

   'If nDecs > 0 Then
      dblFactor = 10 ^ nDecs
   'End If

   'dblVal = CLng(dblVal * dblFactor)
   dblVal = Format(dblVal * dblFactor, "0")
   TruncateValue = dblVal / dblFactor
End Function


Sub ExtrapMe()
Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim ors As ADODB.Recordset
Dim bUseTieInPoint As Boolean
'Dim sFmt As String

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   If Me.ActiveControl.Name = "dbgSurveyData" Then
      dbgSurveyData.Update
      If bNeedToRecalc Then
         CalculateFromPoint
      End If
   End If
   
   'If nRoundDec > 0 Then
   '   sFmt = "0." & String$(nRoundDec, "0")
   'Else
   '   sFmt = "0"
   'End If
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oPointBelow = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      If IsNumeric(txtSurvey(15).Text) Then
         .VerticalSectionAzimuth = CDbl(txtSurvey(15).Text)
      End If
      .DogLegDistance = 0 '30
      If IsNumeric(txtSurvey(11).Text) Then
         .DogLegDistance = CDbl(txtSurvey(11).Text)
      End If
      
      .DogLegUnit = 0   'm
      If cu.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
      End If
   End With
   
   Set ors = rsSurveyData.Clone
   ors.Bookmark = val(dbgSurveyData.Bookmark)
   ors.MoveLast
'oRS.MovePrevious

'   oRS.Filter = ""
'   oRS.Find "Station_ID=" & SqlChar(sCurrStationID)
'
'   On Error Resume Next
'   oRS.MovePrevious
'   bUseTieInPoint = False
'   If oRS.BOF Then
'      bUseTieInPoint = True
'   End If
   On Error GoTo err_handler
   
   Set oPointAbove = New cSurveyPoint
      oPointAbove.MeasuredDepth = cu.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value)
      oPointAbove.Inclination = cu.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointAbove.Azimuth = cu.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = cu.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = cu.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = cu.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointAbove.EastWest = cu.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = cu.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = cu.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = cu.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointAbove.Northing = ors.Fields("UTM_Y").value
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointAbove.Easting = ors.Fields("UTM_X").value
      End If
   Set oNewPoint = New cSurveyPoint
   
   'Extrapolate to TVD using constant build from last Survey Point
   'Debug.Print Extrapolate(6686.03, 3, 0, 0, 0, 0, oPointAbove, oNewPoint)
   
   'Extrapolate to MD using constant build from last Survey Point
   'Debug.Print Extrapolate(6686.03, 2, 0, 0, 0, 0, oPointAbove, oNewPoint)
   
   'Extrapolate to TVD from last Survey Point
   'Debug.Print Extrapolate(6686.03, 1, 0, 0, 0, 0, oPointAbove, oNewPoint)
   
   'Extrapolate to MD from last Survey Point
   'Debug.Print Extrapolate(6686.03, 1, 0, 0, 0, 0, oPointAbove, oNewPoint)
   
  
   
exit_sub:
   ReleaseObject ors
   ReleaseObject oPointAbove
   ReleaseObject oPointBelow
   ReleaseObject oNewPoint
   
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdExtrapolate()"
   Resume exit_sub
Resume

End Sub


Private Sub txtMD_Change()

End Sub

Private Sub txtSurvey_GotFocus(index As Integer)
   If Not txtSurvey(index).Locked Then
      txtSurvey(index).SelStart = 0
      txtSurvey(index).SelLength = Len(txtSurvey(index).Text)
   End If
End Sub

Private Sub txtSurvey_Validate(index As Integer, Cancel As Boolean)
   If index = 15 Or index = 11 Then
      If bLoadingData Then
         Exit Sub
      End If
      
      If bInAddMode Then
         Exit Sub
      End If
      
      If txtSurvey(index).DataChanged Then
         If Format$(txtSurvey(index).Text, "0.000") <> Format$(txtSurvey(index).Tag, "0.000") Then
            UpdateSurvey
            txtSurvey(index).DataChanged = False
            txtSurvey(index).Tag = Format$(txtSurvey(index).Text, "0.00")
            
            cmdCalculateAll_Click
         End If
      End If
   End If
End Sub

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub PrintSurvey()

On Error GoTo err_handler
   
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""SurveyId=" & LCase(Replace(SqlReportChar(sSurveyID), "'", "")) & """ ""DefaultReport=Default_Survey_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=SurveyReport"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   
exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".mnuReportDailyOps_Click"
   Resume exit_sub
Resume



'Dim i As Integer
'Dim sMsg As String
'Dim sSql As String
'Dim lCurrentLoggingRun As Long
'Dim fLastCasing As Double
'
'   Screen.MousePointer = vbHourglass
'
''   If iOption = PRN_DATA_CHART Or iOption = PRN_CHART_ONLY Then
''      Load picPrint(1)
''      Load picPrint(2)
''
''      Load graPrint(1)
''      With graPrint(1)
''         .InitGraph
''
''         .BorderStyle = 0
''         .BackColor = graPressure.BackColor  'vbWhite
''         .BackColor = graPressure.BackColor
''         .ChartBackColor = graPressure.ChartBackColor
''         .ChartBorderColor = graPressure.ChartBorderColor
''         .AllowDragLines = graPressure.AllowDragLines
''         .NoRightMargin = graPressure.NoRightMargin
''
''         .TrendLabelContents = graPressure.TrendLabelContents
''         .TrendLabelUnits = graPressure.TrendLabelUnits
''         .InterceptUnits = graPressure.InterceptUnits
''
''         Set .Series = graPressure.Series
''         Set .Trends = graPressure.Trends
''         Set .XAxis = graPressure.XAxis
''         Set .YAxis = graPressure.YAxis
''         Set .XAxisLabel = graPressure.XAxisLabel
''         Set .YAxisLabel = graPressure.YAxisLabel
''         Set .ChartLabel = graPressure.ChartLabel
''         Set .DefaultTrend = graPressure.DefaultTrend
''         Set .GraphLegend = graPressure.GraphLegend
''         Set .GraphText = graPressure.GraphText
''         Set .InterceptFont = graPressure.InterceptFont
''      End With
''
''      Load graPrint(2)
''      With graPrint(2)
''         .InitGraph
''
''         .BorderStyle = 0
''         .BackColor = graGamma.BackColor  'vbWhite
''         .BackColor = graGamma.BackColor
''         .ChartBackColor = graGamma.ChartBackColor
''         .ChartBorderColor = graGamma.ChartBorderColor
''         .AllowDragLines = graGamma.AllowDragLines
''         .NoRightMargin = graGamma.NoRightMargin
''
''         .TrendLabelContents = graGamma.TrendLabelContents
''         .TrendLabelUnits = graGamma.TrendLabelUnits
''         .InterceptUnits = graGamma.InterceptUnits
''
''         Set .Series = graGamma.Series
''         Set .Trends = graGamma.Trends
''         Set .XAxis = graGamma.XAxis
''         Set .YAxis = graGamma.YAxis
''         Set .XAxisLabel = graGamma.XAxisLabel
''         Set .YAxisLabel = graGamma.YAxisLabel
''         Set .ChartLabel = graGamma.ChartLabel
''         Set .DefaultTrend = graGamma.DefaultTrend
''         Set .GraphLegend = graGamma.GraphLegend
''         Set .GraphText = graGamma.GraphText
''         Set .InterceptFont = graGamma.InterceptFont
''      End With
''   End If
'
''   If iOption = PRN_DATA_CHART Or iOption = PRN_DATA_ONLY Then
'      ShowStatus ("Loading Survey Data Report...")
'      Screen.MousePointer = vbHourglass
'      sSql = ""
''      sSQL = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(HoleId) & ") " _
'             & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingSuite) & ") " _
'             & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingRun) & ") "
'      sSql = "({Dir_Survey_Hdr.Dir_Survey_ID}=" & SqlReportChar(sSurveyID) & ") "
''             & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingSuite) & ") "
''             & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingRun) & ") "
'      frmCRViewer.ReportName = "Surveys.rpt"
'      frmCRViewer.RecordSelectionFormula = sSql
''      If iOption = PRN_DATA_CHART Then
''         frmCRViewer.SuppressPressureGraph = False 'Data & Chart
''      Else
''         frmCRViewer.SuppressPressureGraph = True  'Data only
''      End If
'      Load frmCRViewer
'      frmCRViewer.Caption = "Crystal Reports - Survey Data Report"
'      If frmCRViewer.Retval = ok Then
'          frmCRViewer.Show vbModal
'      End If
''   End If
'
''   If iOption = PRN_CHART_ONLY Then
''      ShowStatus ("Loading Wireline Pressure Data Report...")
''      Screen.MousePointer = vbHourglass
''      sSQL = ""
''      sSQL = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(HoleId) & ") " _
''             & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingSuite) & ") " _
''             & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(frmWLPressureHeader.lCurrentLoggingRun) & ") "
''      frmCRViewer.ReportName = "WLPressures_Chart.rpt"
''      frmCRViewer.RecordSelectionFormula = sSQL
''      Load frmCRViewer
''      frmCRViewer.Caption = "Crystal Reports - Survey Report"
''      If frmCRViewer.Retval = ok Then
''          frmCRViewer.Show vbModal
''      End If
''   End If
'
'   ShowStatus ("Ready")
'   Screen.MousePointer = vbDefault
'
''   If iOption = PRN_DATA_CHART Or iOption = PRN_CHART_ONLY Then
''      Unload graPrint(2)
''      Unload graPrint(1)
''
''      Unload picPrint(2)
''      Unload picPrint(1)
''   End If
'
'   Unload frmCRViewer
'
'   ReleaseObject frmCRViewer
'
'   Screen.MousePointer = vbDefault
End Sub


Private Sub CopySurvey()
Dim oCopySurvey As frmSurveyCopy
Dim bResult As Boolean
Dim sNewSurveyID As String
Dim sNewSurveyName As String
Dim dtSurveyDate As String
Dim bDefinitive As Boolean
Dim sContractorID As String

Dim sSql As String
Dim lRow As Long
Dim lCol As Long

   On Error GoTo err_handler
   
   bResult = False
   
   Set oCopySurvey = New frmSurveyCopy
   
   With oCopySurvey
      .sOriginalSurveyID = sSurveyID
      .sOriginalSurveyName = txtSurvey(0).Text
      .dtSurveyDate = dtpSurveyDate.value
      
      Set .XCont = New XArrayDB
      '.xCont.ReDim xCont.LowerBound(1), xCont.UpperBound(1), xCont.LowerBound(2), xCont.UpperBound(2)
      .XCont.ReDim 0, 0, 0, 0
      .XCont.value(0, 0) = dbContractorName.Columns(0).value
      'For lRow = xCont.LowerBound(1) To xCont.UpperBound(1)
      '   For lCol = xCont.LowerBound(2) To xCont.UpperBound(2)
      '      .xCont.Value(lRow, lCol) = xCont(lRow, lcont)
      '   Next
      'Next
      
      .Init_Form
      
      .Show vbModal, Me
      
      If .bOK Then
         bResult = True
         sNewSurveyName = .sNewSurveyName
         dtSurveyDate = .dtSurveyDate
         sContractorID = .sContractorID
         bDefinitive = .bDefinitive
      End If
      
   End With
   
   ReleaseObject oCopySurvey
   
   If bResult Then
      sNewSurveyID = CreateGUID
      
      sSql = "INSERT INTO Dir_Survey_Hdr (Dir_Survey_ID,Well_ID,Hole_ID,Survey_Name,Survey_Date,Service_Company_ID,Definitive_Survey,"
      sSql = sSql & " North_Ref_ID,DLS_Method,Single_Shot,Top_Depth_MD,Base_Depth_MD,Top_Depth_TVDRT,Base_Depth_TVDRT,"
      sSql = sSql & " CL_For_DogLeg,Survey_Calculation_Method,Survey_Type_ID,Survey_Conf_Fact_ID,Magnetic_Decl,"
      sSql = sSql & " Vert_Sect_Plane,Tie_Point_MD,Tie_Point_TVD,Tie_Point_X_Offset,Tie_Point_Y_Offset,Tie_Point_Incl,"
      sSql = sSql & " Tie_Point_Azim,Remarks "
      sSql = sSql & ") "
      
      sSql = sSql & " SELECT " & SqlChar(sNewSurveyID) & ",Well_ID," & SqlChar(Current.Well.HoleID) & "," & SqlChar(sNewSurveyName) & "," & SqlChar(Format$(dtSurveyDate, "dd-Mmm-yyyy")) & "," & SqlChar(sContractorID)
      sSql = sSql & "," & IIf(bDefinitive, "1", "0")
      sSql = sSql & " ,  North_Ref_ID,DLS_Method,Single_Shot,Top_Depth_MD,Base_Depth_MD,Top_Depth_TVDRT,Base_Depth_TVDRT,"
      sSql = sSql & "   CL_For_DogLeg,Survey_Calculation_Method,Survey_Type_ID,Survey_Conf_Fact_ID,Magnetic_Decl,"
      sSql = sSql & "   Vert_Sect_Plane,Tie_Point_MD,Tie_Point_TVD,Tie_Point_X_Offset,Tie_Point_Y_Offset,Tie_Point_Incl,"
      sSql = sSql & "   Tie_Point_Azim,Remarks "
      sSql = sSql & " FROM Dir_Survey_Hdr"
      sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
      RWEB_Open
      cnRweb.Execute sSql
      
      sSql = "INSERT INTO Dir_Survey_Station (Dir_Survey_ID,"
      sSql = sSql & " Station_Seq,Station_No,Survey_Depth,Inclination,Azimuth,TVDRT,TVDSS,Local_X,Local_Y,"
      sSql = sSql & " UTM_X,UTM_Y,Lat_Deg,Lat_Min,Lat_Sec,Long_Deg,Long_Min,Long_Sec,Build_Rate,Walk_Rate,"
      sSql = sSql & " DLS,Vert_Section,Survey_Entry_Type,Survey_Point_Type_ID,Data_Source_ID,Comments,Survey_Type_ID"
      sSql = sSql & ") "
      
      sSql = sSql & " SELECT " & SqlChar(sNewSurveyID) & ","
      sSql = sSql & "   Station_Seq,Station_No,Survey_Depth,Inclination,Azimuth,TVDRT,TVDSS,Local_X,Local_Y,"
      sSql = sSql & "   UTM_X,UTM_Y,Lat_Deg,Lat_Min,Lat_Sec,Long_Deg,Long_Min,Long_Sec,Build_Rate,Walk_Rate,"
      sSql = sSql & "   DLS,Vert_Section,Survey_Entry_Type,Survey_Point_Type_ID,Data_Source_ID,Comments,Survey_Type_ID"
      sSql = sSql & " FROM Dir_Survey_Station"
      sSql = sSql & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
      cnRweb.Execute sSql
      
      If bDefinitive Then
         sSql = "UPDATE Dir_Survey_Hdr SET Definitive_Survey=0"
         sSql = sSql & " WHERE Dir_Survey_ID<>" & SqlChar(sNewSurveyID)
         sSql = sSql & " AND Well_ID = " & SqlChar(Current.Well.ID)
         sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
         cnRweb.Execute sSql

      End If
      
      sSurveyID = sNewSurveyID
      ShowAvailableSurveys
      ShowSurvey
   End If
   
exit_sub:
   ReleaseObject oCopySurvey
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CopySurvey()"
   Resume exit_sub
Resume
End Sub


Private Sub UTM2Geo(ByVal dblEasting As Double, ByVal dblNorthing As Double, LatDeg As Integer, LatMin As Integer, LatSec As Double, LongDeg As Integer, LongMin As Integer, LongSec As Double)

   On Error GoTo err_handler
   
'  If cboNHemi = "S" Then Northing = -Northing

   'SemiMajor_Axis = cboSpheroid.Column(2)
   'SemiMinor_Axis = cboSpheroid.Column(3)
   'SemiMajor_Axis = dbSpheroid.Columns(2).Value
   'SemiMinor_Axis = dbSpheroid.Columns(3).Value
'   SemiMajor_Axis = tdbgEllipsoid.Columns(2).Value
'   SemiMinor_Axis = tdbgEllipsoid.Columns(3).Value
  
  
   geo2utm LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec, dblEasting, dblNorthing, lUTMZone, SemiMajor_Axis, SemiMinor_Axis, 2, True
  
'   txtGeo(0) = Abs(lat_deg)
'   txtGeo(15) = Abs(lat_min)
'   txtGeo(17) = Format(Abs(lat_sec), "#.00000")
   LatMin = Abs(LatMin)
   LatSec = Format(Abs(LatSec), "#.00000")
   
'   txtGeo(1) = Abs(long_deg)
'   txtGeo(14) = Abs(long_min)
'   txtGeo(16) = Format(Abs(long_sec), "#.00000")
   LongMin = Abs(LongMin)
   LongSec = Format(Abs(LongSec), "#.00000")
   
'
'   If lat_deg < 0 Then
'      cboHemi = "S"
'   Else
'      cboHemi = "N"
'   End If
'
'   If long_deg < 0 Then
'      cboMeri = "W"
'   Else
'      cboMeri = "E"
'   End If
'
'   CheckGeo
 
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Utm2Geo"
   Resume exit_sub

End Sub

'AS-20140505
Sub UnsetCalculatedStateFromPoint(Optional ByVal vBookmark As Variant)
   'uncheck Calculated field (set Calculated=false) for rows started
   'from current row until bottom row
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   If Not bInUnboundAddData Then
      If Me.ActiveControl.Name = "dbgSurveyData" Then
         dbgSurveyData.Update
      End If
   End If
   
   If IsMissing(vBookmark) Then
      vBookmark = dbgSurveyData.Bookmark
   End If
   
   If rsSurveyData Is Nothing Then
      GoTo exit_sub
   End If
   
   rsSurveyData.AbsolutePosition = vBookmark
   rsSurveyDataUOM.AbsolutePosition = vBookmark
   
   Do While Not rsSurveyDataUOM.EOF
      rsSurveyData.Fields("Calculated").value = 0
      rsSurveyDataUOM.Fields("Calculated").value = 0
      
      rsSurveyData.MoveNext
      rsSurveyDataUOM.MoveNext
   Loop
   
   
   RWEB_Open
   
   Set rsSurveyData.ActiveConnection = cnRweb
   rsSurveyData.UpdateBatch
   Set rsSurveyData.ActiveConnection = Nothing
   
   RWEB_Close
   
   dbgSurveyData.Refresh
   
exit_sub:
   
   RWEB_Close
'   ReleaseObject ors
'   ReleaseObject oPointAbove
'   ReleaseObject oNewPoint
'
'   pgrSurveyProgress.Enabled = False
'   pgrSurveyProgress.Visible = False
   
   bNeedToRecalc = False

   Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CalculateFromPoint()"
   Resume exit_sub
Resume
End Sub


'AS-20140505
Function CalculationConfirmation() As VbMsgBoxResult
   Dim strQuestion As String
   Dim result As VbMsgBoxResult
      
   strQuestion = "Calculate all fields including Latitude, Longitude, Northing and Easting?"
   result = MsgBox(strQuestion, vbYesNoCancel + vbQuestion + vbDefaultButton1, "Calculate Options")
   
   CalculationConfirmation = result
End Function

Sub CalculateFromPoint(Optional ByVal vBookmark As Variant, _
         Optional ByRef calculationOption As Variant)
         
Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim ors As ADODB.Recordset
Dim bUseTieInPoint As Boolean
Dim dMeasuredDepth As Double
Dim dInclination As Double
Dim dAzimuth As Double

Dim sBookAbove As String
Dim sBookBelow As String
Dim sBookCurrent As String
Dim nRecs As Long
Dim lRecPos As Long
Dim LatDeg As Integer
Dim LatMin As Integer
Dim LatSec As Double
Dim LongDeg As Integer
Dim LongMin As Integer
Dim LongSec As Double

Dim bUpdate As Boolean
Dim sngNorthingFactor As Double

Dim bCalculateNSEW As Boolean
Dim bCalculateLatLong As Boolean

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   If Not bInUnboundAddData Then
      If Me.ActiveControl.Name = "dbgSurveyData" Then
         dbgSurveyData.Update
      End If
   End If
   
   If IsMissing(vBookmark) Then
      vBookmark = dbgSurveyData.Bookmark
   End If
   
   If rsSurveyData Is Nothing Then
      GoTo exit_sub
   End If
   
   'AS-20140505
   'Show question to exclude Lat, Long, Northing and Easting in calculation
'      Dim result As VbMsgBoxResult
'      Dim bCalculateAllFields As Boolean
      
'      bCalculateAllFields = True
      
      If MOD_AS_20140505 Then
         
         'AS-20151820
'         •  Local Grid selected: When Calculate All Points process running (button or or change in vertical section), it will calculate only the TVDRT, TVDMSL until DLS. The Northing, Easting, Latitude and Longitude can be imported into surveys. Hence, the calculate options dialog box must be removed.
'         •  It will follow the No button code path.
'         •  UTM Zone selected: No change in survey module.
         If (Current.Project.UTMZone) Then

            'when calculationOptions is empty, it means that no confirmation message showed
'            If IsEmpty(calculationOption) Then
            
               calculationOption = CalculationConfirmation()
         
               If calculationOption = vbCancel Then
                  GoTo exit_sub
               End If
      
               If calculationOption = vbYes Then
                  bCalculateNSEW = True
                  bCalculateLatLong = True
               Else
                  bCalculateNSEW = False
                  bCalculateLatLong = False
               End If
   
'            End If
         Else
'            bCalculateAllFields = False
            calculationOption = vbNo
            bCalculateNSEW = True
            bCalculateLatLong = False
         End If
         
      End If

   'end of AS-20140505
   
   pgrSurveyProgress.min = 0
   pgrSurveyProgress.value = 0
   pgrSurveyProgress.Max = 100
   pgrSurveyProgress.Enabled = True
   pgrSurveyProgress.Visible = True
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      .VerticalSectionAzimuth = 0
      
      If IsNumeric(txtSurvey(15).Text) Then
         .VerticalSectionAzimuth = CDbl(txtSurvey(15).Text)
      End If
      .DogLegDistance = 0 '30
      If IsNumeric(txtSurvey(11).Text) Then
         .DogLegDistance = CDbl(txtSurvey(11).Text)
      End If
      
      .DogLegUnit = 0   'm
      If cu.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
      End If
   End With
   
   Set ors = rsSurveyData.Clone
   If ors.BOF And ors.EOF Then
      GoTo exit_sub
   End If
   
   nRecs = rsSurveyData.RecordCount
   
   pgrSurveyProgress.Max = nRecs 'rsSurveyData.RecordCount
   
   ors.MoveFirst
   
   
   'Pass #1 - Calculate Survey Points
   '==================================
   
   rsSurveyDataUOM.AbsolutePosition = vBookmark
   
   If rsSurveyDataUOM.EOF Then
      If Not rsSurveyDataUOM.BOF Then
         rsSurveyDataUOM.MoveLast
      End If
   End If
   
   If rsSurveyDataUOM.AbsolutePosition > 1 Then
      rsSurveyDataUOM.MovePrevious
   
      'Get to point above
      Do While Not rsSurveyDataUOM.BOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
         rsSurveyDataUOM.MovePrevious
      Loop
      If Not rsSurveyDataUOM.BOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
         sBookCurrent = rsSurveyDataUOM.Bookmark
      End If
   End If
   
   'rsSurveyDataUOM.MoveFirst
   sBookCurrent = rsSurveyDataUOM.Bookmark
   sBookAbove = sBookCurrent
   
   rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
   
   If rsSurveyDataUOM.AbsolutePosition = 1 Then
   
      If bCalculateNSEW Then
         If IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
            rsSurveyData.Fields("UTM_X").value = dblEasting
            rsSurveyDataUOM.Fields("UTM_X").value = dblEasting
         End If
         
         If IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
            rsSurveyData.Fields("UTM_Y").value = dblNorthing
            rsSurveyData.Fields("UTM_Y").value = dblNorthing
         End If
         
         If rsSurveyDataUOM.Fields("Survey_Depth").value <= dblRigRT Then
            rsSurveyData.Fields("UTM_X").value = dblEasting
            rsSurveyDataUOM.Fields("UTM_X").value = dblEasting
            rsSurveyData.Fields("UTM_Y").value = dblNorthing
            rsSurveyDataUOM.Fields("UTM_Y").value = dblNorthing
         End If
            
         rsSurveyDataUOM.Fields("UTM_Y").value = Abs(rsSurveyData.Fields("UTM_Y").value)
         rsSurveyDataUOM.Fields("UTM_Y").value = rsSurveyDataUOM.Fields("UTM_Y").value * m_dblNorthingFactor
         
         If rsSurveyData.Fields("UTM_Y").value <> rsSurveyDataUOM.Fields("UTM_Y").value Then
            rsSurveyData.Fields("UTM_Y").value = rsSurveyDataUOM.Fields("UTM_Y").value
            bUpdate = True
         End If
      
      End If
      
      If bCalculateLatLong Then
         UTM2Geo rsSurveyData.Fields("UTM_X").value, rsSurveyData.Fields("UTM_Y").value, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
        
         If Format(rsSurveyData.Fields("Lat_Deg").value) <> Format(LatDeg) Then
            rsSurveyData.Fields("Lat_Deg").value = LatDeg
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Lat_Min").value) <> Format(LatMin) Then
            rsSurveyData.Fields("Lat_Min").value = LatMin
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Lat_Sec").value) <> Format(LatSec) Then
            rsSurveyData.Fields("Lat_Sec").value = LatSec
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Long_Deg").value) <> Format(LongDeg) Then
            rsSurveyData.Fields("Long_Deg").value = LongDeg
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Long_Min").value) <> Format(LongMin) Then
            rsSurveyData.Fields("Long_Min").value = LongMin
            bUpdate = True
         End If
         If Format(rsSurveyData.Fields("Long_Sec").value) <> Format(LongSec) Then
            rsSurveyData.Fields("Long_Sec").value = LongSec
            bUpdate = True
         End If
      
      End If   'AS-20140505
      
      
      If bUpdate Then
         'Only update if data changed
         rsSurveyData.Update
      End If
            
      
         
   End If
'   rsSurveyDataUOM.MoveNext
   
   'Do While Not oRS.EOF
   Do While Not rsSurveyDataUOM.EOF
      
'      On Error Resume Next
'      'oRS.MovePrevious
'      rsSurveyDataUOM.MovePrevious
'      'If oRS.BOF Then
'      If rsSurveyDataUOM.BOF Then
'         bUseTieInPoint = True
'      End If
'      On Error GoTo err_handler
'
'      If Not bUseTieInPoint Then
'         oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").Value   'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'         oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").Value      'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
'         oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").Value              'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'
'         If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").Value) Then
'            oPointAbove.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").Value   'cu.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
'         End If
'         If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").Value) Then
'            oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").Value 'cu.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
'         End If
'         If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").Value) Then
'            oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").Value        'cu.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("Local_X").Value) Then
'            oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").Value          'cu.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").Value) Then
'            oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").Value        'cu.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").Value) Then
'            oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").Value      'cu.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("DLS").Value) Then
'            oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").Value        'cu.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").Value) Then
'            oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").Value
'         End If
'
'         If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").Value) Then
'            oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").Value
'         End If
'      Else
'         If IsNumeric(txtSurvey(16).Text) Then
'            oPointAbove.MeasuredDepth = txtSurvey(16).Text
'         End If
'         If IsNumeric(txtSurvey(17).Text) Then
'            oPointAbove.Inclination = txtSurvey(17).Text
'         End If
'         If IsNumeric(txtSurvey(18).Text) Then
'            oPointAbove.Azimuth = txtSurvey(18).Text
'         End If
'         If IsNumeric(txtSurvey(19).Text) Then
'            oPointAbove.TrueVerticalDepth = txtSurvey(19).Text
'         End If
'         'If Not IsNull(oRS.Fields("Vert_Section").Value) Then
'         '   oPointAbove.VerticalSection = oRS.Fields("Vert_Section").Value
'         'End If
'
'         'If Not IsNull(oRS.Fields("Local_Y").Value) Then
'         '   oPointAbove.NorthSouth = oRS.Fields("Local_Y").Value
'         'End If
'         'If Not IsNull(oRS.Fields("Local_X").Value) Then
'         '   oPointAbove.EastWest = oRS.Fields("Local_X").Value
'         'End If
'         'If Not IsNull(oRS.Fields("Walk_Rate").Value) Then
'         '   oPointAbove.TurnRate = oRS.Fields("Walk_Rate").Value
'         'End If
'         'If Not IsNull(oRS.Fields("Build_Rate").Value) Then
'         '   oPointAbove.BuildRate = oRS.Fields("Build_Rate").Value
'         'End If
'         'If Not IsNull(oRS.Fields("DLS").Value) Then
'         '   oPointAbove.DogLegSeverity = oRS.Fields("DLS").Value
'         'End If
'      If IsNumeric(txtSurvey(20).Text) Then
'         oPointAbove.Northing = dblNorthing + CDbl(txtSurvey(20).Text)
'      End If
'      If IsNumeric(txtSurvey(21).Text) Then
'         oPointAbove.Easting = dblEasting + CDbl(txtSurvey(21).Text)
'      End If
'      End If
      
      
'      If Not bUseTieInPoint Then
'         rsSurveyDataUOM.MoveNext
'      Else
'         rsSurveyDataUOM.MoveFirst
'      End If
      
      'Should be at point above
      Set oPointAbove = New cSurveyPoint
      oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value   'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
      oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").value      'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
      oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value              'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)

      If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").value   'cu.getX("Dir_Survey_Station", "TVDRT", oRS.Fields("TVDRT").Value)
      End If
      If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value 'cu.getX("Dir_Survey_Station", "Vert_Section", oRS.Fields("Vert_Section").Value)
      End If
      If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value        'cu.getX("Dir_Survey_Station", "Local_Y", oRS.Fields("Local_Y").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
         oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").value          'cu.getX("Dir_Survey_Station", "Local_X", oRS.Fields("Local_X").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value        'cu.getX("Dir_Survey_Station", "Walk_Rate", oRS.Fields("Walk_Rate").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value      'cu.getX("Dir_Survey_Station", "Build_Rate", oRS.Fields("Build_Rate").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value        'cu.getX("Dir_Survey_Station", "DLS", oRS.Fields("DLS").Value)
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
         oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
         If oPointAbove.Northing < 0 Or (m_dblNorthingFactor < 0) Then
            oPointAbove.Northing = Abs(oPointAbove.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If

      If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
         oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").value
      End If
      
      
      'Look for next point
      sBookCurrent = ""
      rsSurveyDataUOM.MoveNext
 
      If Not rsSurveyDataUOM.EOF Then
         Do While Not rsSurveyDataUOM.EOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
            rsSurveyDataUOM.MoveNext
         Loop
         If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
            sBookCurrent = rsSurveyDataUOM.Bookmark
         End If
      End If
      
      If sBookCurrent <> "" Then
         dMeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value  'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
         dInclination = rsSurveyDataUOM.Fields("Inclination").value     'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
         dAzimuth = rsSurveyDataUOM.Fields("Azimuth").value             'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
      
         If SurveyCalculation(dMeasuredDepth, dInclination, dAzimuth, oPointAbove, oNewPoint) = 0 Then
                  
            oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
            
            'If bCalculateAllFields Then   'AS-20140505
            
               UTM2Geo oNewPoint.Easting, oNewPoint.Northing, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
            
            'End If   'AS-20140505
            
            rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
            
            bUpdate = False
            
            'oNewPoint.TrueVerticalDepth = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
            If Format(rsSurveyDataUOM.Fields("TVDRT").value) <> Format(oNewPoint.TrueVerticalDepth) Then
               rsSurveyData.Fields("TVDRT").value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
               rsSurveyDataUOM.Fields("TVDRT").value = oNewPoint.TrueVerticalDepth
               bUpdate = True
            End If
            If Format(rsSurveyDataUOM.Fields("TVDSS").value) <> Format((oNewPoint.TrueVerticalDepth - dblRigRT)) Then
               rsSurveyData.Fields("TVDSS").value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS))
               rsSurveyDataUOM.Fields("TVDSS").value = oNewPoint.TrueVerticalDepth - dblRigRT   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
               bUpdate = True
            End If
            
            If bCalculateNSEW Then   'AS-20140505
               If Format(rsSurveyDataUOM.Fields("Local_Y").value) <> Format(oNewPoint.NorthSouth) Then
                  rsSurveyData.Fields("Local_Y").value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)        'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS))
                  rsSurveyDataUOM.Fields("Local_Y").value = oNewPoint.NorthSouth    'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
                  bUpdate = True
               End If
               If Format(rsSurveyDataUOM.Fields("Local_X").value) <> Format(oNewPoint.EastWest) Then
                  rsSurveyData.Fields("Local_X").value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)          'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW))
                  rsSurveyDataUOM.Fields("Local_X").value = oNewPoint.EastWest      'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
                  bUpdate = True
               End If
            End If
            
            If Format(rsSurveyDataUOM.Fields("Build_Rate").value) <> Format(oNewPoint.BuildRate) Then
               rsSurveyData.Fields("Build_Rate").value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)   'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild))
               rsSurveyDataUOM.Fields("Build_Rate").value = oNewPoint.BuildRate  'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
               bUpdate = True
            End If
            If Format(rsSurveyDataUOM.Fields("Walk_Rate").value) <> Format(oNewPoint.TurnRate) Then
               rsSurveyData.Fields("Walk_Rate").value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)   'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn))
               rsSurveyDataUOM.Fields("Walk_Rate").value = oNewPoint.TurnRate    'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
               bUpdate = True
            End If
            
            If bCalculateNSEW Then   'AS-20140505
               If Format(rsSurveyData.Fields("UTM_Y").value) <> Format(oNewPoint.Northing) Then
                  rsSurveyData.Fields("UTM_Y").value = oNewPoint.Northing      'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
                  rsSurveyDataUOM.Fields("UTM_Y").value = oNewPoint.Northing         'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("UTM_X").value) <> Format(oNewPoint.Easting) Then
                  rsSurveyData.Fields("UTM_X").value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
                  rsSurveyDataUOM.Fields("UTM_X").value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
                  bUpdate = True
               End If
            End If
            
            If Format(rsSurveyDataUOM.Fields("DLS").value) <> Format(oNewPoint.DogLegSeverity) Then
               rsSurveyData.Fields("DLS").value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)      'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL))
               rsSurveyDataUOM.Fields("DLS").value = oNewPoint.DogLegSeverity    'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
               bUpdate = True
            End If
            If Format(rsSurveyDataUOM.Fields("Vert_Section").value) <> Format(oNewPoint.VerticalSection) Then
               rsSurveyData.Fields("Vert_Section").value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)  'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS))
               rsSurveyDataUOM.Fields("Vert_Section").value = oNewPoint.VerticalSection   'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
               bUpdate = True
            End If
'            If Format$(rsSurveyData.Fields("Survey_Entry_Type").Value) <> "Cal" Then
'               rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal"
'               rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
'               bUpdate = True
'            End If
            If IsNull(rsSurveyData.Fields("Calculated").value) Then
               rsSurveyData.Fields("Calculated").value = 1
               rsSurveyDataUOM.Fields("Calculated").value = 1
               bUpdate = True
            Else
               If rsSurveyData.Fields("Calculated").value <> 1 Then
                  rsSurveyData.Fields("Calculated").value = 1
                  rsSurveyDataUOM.Fields("Calculated").value = 1
                  bUpdate = True
               End If
            End If
            
            
            If bCalculateLatLong Then   'AS-20140505
            
               If Format(rsSurveyData.Fields("Lat_Deg").value) <> Format(LatDeg) Then
                  rsSurveyData.Fields("Lat_Deg").value = LatDeg
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Lat_Min").value) <> Format(LatMin) Then
                  rsSurveyData.Fields("Lat_Min").value = LatMin
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Lat_Sec").value) <> Format(LatSec) Then
                  rsSurveyData.Fields("Lat_Sec").value = LatSec
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Long_Deg").value) <> Format(LongDeg) Then
                  rsSurveyData.Fields("Long_Deg").value = LongDeg
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Long_Min").value) <> Format(LongMin) Then
                  rsSurveyData.Fields("Long_Min").value = LongMin
                  bUpdate = True
               End If
               If Format(rsSurveyData.Fields("Long_Sec").value) <> Format(LongSec) Then
                  rsSurveyData.Fields("Long_Sec").value = LongSec
                  bUpdate = True
               End If
            
            End If      'AS-20140505
            
            If bUpdate Then
               'Only update if data changed
               rsSurveyData.Update
            End If
            
            
            lRecPos = rsSurveyData.AbsolutePosition

            If (lRecPos Mod 5) = 0 Then
               pgrSurveyProgress.value = lRecPos
            End If

         Else
            'SurveyCalculation
         End If
         
         sBookAbove = sBookCurrent
      End If
      
      bUseTieInPoint = False
      'rsSurveyDataUOM.MoveNext
   Loop
   
   pgrSurveyProgress.value = nRecs 'pgrSurveyProgress.Max
   
   
   'Pass #2 - Calculate Interpolated Points
   '========================================
   rsSurveyDataUOM.MoveFirst
   sBookCurrent = rsSurveyDataUOM.Bookmark
   sBookAbove = sBookCurrent
   
   pgrSurveyProgress.value = 0
   
   Do While Not rsSurveyDataUOM.EOF
      
      sBookCurrent = ""
      
      Do While ((rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value <> "Int") Or IsNull(rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value))
         rsSurveyDataUOM.MoveNext
         If rsSurveyDataUOM.EOF Then Exit Do
         pgrSurveyProgress.value = rsSurveyDataUOM.AbsolutePosition
      Loop
      
      If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
         sBookCurrent = rsSurveyDataUOM.Bookmark
         'Grab MD
         dMeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
      End If
      
      sBookAbove = ""
      If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
         Do While Not rsSurveyDataUOM.BOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
            rsSurveyDataUOM.MovePrevious
         Loop
         If Not rsSurveyDataUOM.BOF Then
            sBookAbove = rsSurveyDataUOM.Bookmark
         
            'Should be at point above
            Set oPointAbove = New cSurveyPoint
            
            oPointAbove.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
            oPointAbove.Inclination = rsSurveyDataUOM.Fields("Inclination").value
            oPointAbove.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value
      
            If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
               oPointAbove.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
               oPointAbove.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
               oPointAbove.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
               oPointAbove.EastWest = rsSurveyDataUOM.Fields("Local_X").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
               oPointAbove.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
               oPointAbove.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
               oPointAbove.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
               oPointAbove.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
               If oPointAbove.Northing < 0 Or (m_dblNorthingFactor < 0) Then
                  oPointAbove.Northing = Abs(oPointAbove.Northing)
                  sngNorthingFactor = -1
               Else
                  sngNorthingFactor = 1
               End If
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
               oPointAbove.Easting = rsSurveyDataUOM.Fields("UTM_X").value
            End If
         End If
      End If
      
      sBookBelow = ""
      If sBookCurrent <> "" Then
         rsSurveyDataUOM.Bookmark = val(sBookCurrent)
         Do While rsSurveyDataUOM.Fields("Survey_Point_Type_ID").value = "Int"
            rsSurveyDataUOM.MoveNext
            If rsSurveyDataUOM.EOF Then Exit Do
         Loop
         
         If Not rsSurveyDataUOM.EOF Then
            sBookBelow = rsSurveyDataUOM.Bookmark
         
            'Should be at point below
            Set oPointBelow = New cSurveyPoint
            
            oPointBelow.MeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").value
            oPointBelow.Inclination = rsSurveyDataUOM.Fields("Inclination").value
            oPointBelow.Azimuth = rsSurveyDataUOM.Fields("Azimuth").value
      
            If Not IsNull(rsSurveyDataUOM.Fields("TVDRT").value) Then
               oPointBelow.TrueVerticalDepth = rsSurveyDataUOM.Fields("TVDRT").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Vert_Section").value) Then
               oPointBelow.VerticalSection = rsSurveyDataUOM.Fields("Vert_Section").value
            End If
            If Not IsNull(rsSurveyDataUOM.Fields("Local_Y").value) Then
               oPointBelow.NorthSouth = rsSurveyDataUOM.Fields("Local_Y").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Local_X").value) Then
               oPointBelow.EastWest = rsSurveyDataUOM.Fields("Local_X").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Walk_Rate").value) Then
               oPointBelow.TurnRate = rsSurveyDataUOM.Fields("Walk_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("Build_Rate").value) Then
               oPointBelow.BuildRate = rsSurveyDataUOM.Fields("Build_Rate").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("DLS").value) Then
               oPointBelow.DogLegSeverity = rsSurveyDataUOM.Fields("DLS").value
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_Y").value) Then
               oPointBelow.Northing = rsSurveyDataUOM.Fields("UTM_Y").value
               If oPointBelow.Northing < 0 Or (m_dblNorthingFactor < 0) Then
                  oPointBelow.Northing = Abs(oPointBelow.Northing)
                  sngNorthingFactor = -1
               Else
                  sngNorthingFactor = 1
               End If
            End If
      
            If Not IsNull(rsSurveyDataUOM.Fields("UTM_X").value) Then
               oPointBelow.Easting = rsSurveyDataUOM.Fields("UTM_X").value
            End If
         End If
         
      End If
      
      If sBookBelow <> "" Then
         rsSurveyData.Bookmark = val(sBookCurrent)
         rsSurveyDataUOM.Bookmark = val(sBookCurrent)
         
         If Interpolate(dMeasuredDepth, 0, oPointAbove, oPointBelow, oNewPoint) = 0 Then
            
            oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
            
'            If bCalculateAllFields Then      'AS-20140505
            
               UTM2Geo oNewPoint.Easting, oNewPoint.Northing, LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec
            
'            End If      'AS-20140505
            
            rsSurveyData.Fields("Azimuth").value = cu.storeY("Dir_Survey_Station", "Azimuth", oNewPoint.Azimuth)
            rsSurveyData.Fields("Inclination").value = cu.storeY("Dir_Survey_Station", "Inclination", oNewPoint.Inclination)
            rsSurveyData.Fields("TVDRT").value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
            rsSurveyData.Fields("TVDSS").value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS))
            rsSurveyData.Fields("Local_Y").value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)        'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS))
            rsSurveyData.Fields("Local_X").value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)          'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW))
            rsSurveyData.Fields("Build_Rate").value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)   'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild))
            rsSurveyData.Fields("Walk_Rate").value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)   'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn))
            rsSurveyData.Fields("UTM_Y").value = oNewPoint.Northing     'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
            rsSurveyData.Fields("UTM_X").value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
            rsSurveyData.Fields("DLS").value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)      'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL))
            rsSurveyData.Fields("Vert_Section").value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)  'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS))
            'rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal"
            rsSurveyData.Fields("Calculated").value = 1
            
            If bCalculateLatLong Then      'AS-20140505
            
               rsSurveyData.Fields("Lat_Deg").value = LatDeg
               rsSurveyData.Fields("Lat_Min").value = LatMin
               rsSurveyData.Fields("Lat_Sec").value = LatSec
               rsSurveyData.Fields("Long_Deg").value = LongDeg
               rsSurveyData.Fields("Long_Min").value = LongMin
               rsSurveyData.Fields("Long_Sec").value = LongSec
               
            End If      'AS-20140505
            
            rsSurveyData.Update
            
            rsSurveyDataUOM.Fields("Azimuth").value = oNewPoint.Azimuth
            rsSurveyDataUOM.Fields("Inclination").value = oNewPoint.Inclination
            rsSurveyDataUOM.Fields("TVDRT").value = oNewPoint.TrueVerticalDepth
            rsSurveyDataUOM.Fields("TVDSS").value = oNewPoint.TrueVerticalDepth - dblRigRT   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
            
            If bCalculateNSEW Then
               rsSurveyDataUOM.Fields("Local_Y").value = oNewPoint.NorthSouth    'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
               rsSurveyDataUOM.Fields("Local_X").value = oNewPoint.EastWest      'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
            End If
            
            rsSurveyDataUOM.Fields("Build_Rate").value = oNewPoint.BuildRate  'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
            rsSurveyDataUOM.Fields("Walk_Rate").value = oNewPoint.TurnRate    'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
            
            If bCalculateNSEW Then
               rsSurveyDataUOM.Fields("UTM_Y").value = oNewPoint.Northing        'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
               rsSurveyDataUOM.Fields("UTM_X").value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
            End If
            
            rsSurveyDataUOM.Fields("DLS").value = oNewPoint.DogLegSeverity    'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
            rsSurveyDataUOM.Fields("Vert_Section").value = oNewPoint.VerticalSection   'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
            'rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
            rsSurveyDataUOM.Fields("Calculated").value = 1
            
            pgrSurveyProgress.value = rsSurveyDataUOM.AbsolutePosition
            
         End If
      
         rsSurveyDataUOM.MoveNext
      End If
      
      
'      'Look for next point
'      sBookCurrent = ""
'      rsSurveyDataUOM.MoveNext
'
'      If Not rsSurveyDataUOM.EOF Then
'         Do While Not rsSurveyDataUOM.EOF And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value = "Int"
'            rsSurveyDataUOM.MoveNext
'         Loop
'         If Not rsSurveyDataUOM.EOF Then 'And rsSurveyDataUOM.Fields("Survey_Point_Type_ID").Value <> "Int" Then
'            sBookCurrent = rsSurveyDataUOM.Bookmark
'         End If
'      End If
'
'
'      If sBookCurrent <> "" Then
'         dMeasuredDepth = rsSurveyDataUOM.Fields("Survey_Depth").Value  'cu.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields("Survey_Depth").Value)
'         dInclination = rsSurveyDataUOM.Fields("Inclination").Value     'cu.getX("Dir_Survey_Station", "Inclination", oRS.Fields("Inclination").Value)
'         dAzimuth = rsSurveyDataUOM.Fields("Azimuth").Value             'cu.getX("Dir_Survey_Station", "Azimuth", oRS.Fields("Azimuth").Value)
'
'         If SurveyCalculation(dMeasuredDepth, dInclination, dAzimuth, oPointAbove, oNewPoint) = 0 Then
'
'            rsSurveyData.Bookmark = rsSurveyDataUOM.Bookmark
'
'            'oNewPoint.TrueVerticalDepth = Format$(TruncateValue(oNewPoint.TrueVerticalDepth, nDecTVD), sFmtTVD)
'            rsSurveyData.Fields("TVDRT").Value = cu.storeY("Dir_Survey_Station", "TVDRT", oNewPoint.TrueVerticalDepth)
'            rsSurveyData.Fields("TVDSS").Value = cu.storeY("Dir_Survey_Station", "TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS))
'            rsSurveyData.Fields("Local_Y").Value = cu.storeY("Dir_Survey_Station", "Local_Y", oNewPoint.NorthSouth)        'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS))
'            rsSurveyData.Fields("Local_X").Value = cu.storeY("Dir_Survey_Station", "Local_X", oNewPoint.EastWest)          'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW))
'            rsSurveyData.Fields("Build_Rate").Value = cu.storeY("Dir_Survey_Station", "Build_Rate", oNewPoint.BuildRate)   'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild))
'            rsSurveyData.Fields("Walk_Rate").Value = cu.storeY("Dir_Survey_Station", "Walk_Rate", oNewPoint.TurnRate)   'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn))
'            rsSurveyData.Fields("UTM_Y").Value = oNewPoint.Northing     'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
'            rsSurveyData.Fields("UTM_X").Value = oNewPoint.Easting      'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
'            rsSurveyData.Fields("DLS").Value = cu.storeY("Dir_Survey_Station", "DLS", oNewPoint.DogLegSeverity)      'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL))
'            rsSurveyData.Fields("Vert_Section").Value = cu.storeY("Dir_Survey_Station", "Vert_Section", oNewPoint.VerticalSection)  'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS))
'            rsSurveyData.Fields("Survey_Entry_Type").Value = "Cal"
'
'            rsSurveyData.Update
'
'
'            rsSurveyDataUOM.Fields("TVDRT").Value = oNewPoint.TrueVerticalDepth
'            rsSurveyDataUOM.Fields("TVDSS").Value = oNewPoint.TrueVerticalDepth - dblRigRT   'Format$(TruncateValue(oNewPoint.TrueVerticalDepth - dblRigRT, nDecTVDSS), sFmtTVDSS)
'            rsSurveyDataUOM.Fields("Local_Y").Value = oNewPoint.NorthSouth    'Format$(TruncateValue(oNewPoint.NorthSouth, nDecNS), sFmtNS)
'            rsSurveyDataUOM.Fields("Local_X").Value = oNewPoint.EastWest      'Format$(TruncateValue(oNewPoint.EastWest, nDecEW), sFmtEW)
'            rsSurveyDataUOM.Fields("Build_Rate").Value = oNewPoint.BuildRate  'Format$(TruncateValue(oNewPoint.BuildRate, nDecBuild), sFmtBuild)
'            rsSurveyDataUOM.Fields("Walk_Rate").Value = oNewPoint.TurnRate    'Format$(TruncateValue(oNewPoint.TurnRate, nDecTurn), sFmtTurn)
'            rsSurveyDataUOM.Fields("UTM_Y").Value = oNewPoint.Northing        'Format$(TruncateValue(oNewPoint.Northing, nDecNorth), sFmtNorth)
'            rsSurveyDataUOM.Fields("UTM_X").Value = oNewPoint.Easting         'Format$(TruncateValue(oNewPoint.Easting, nDecEast), sFmtEast)
'            rsSurveyDataUOM.Fields("DLS").Value = oNewPoint.DogLegSeverity    'Format$(TruncateValue(oNewPoint.DogLegSeverity, nDecDL), sFmtDL)
'            rsSurveyDataUOM.Fields("Vert_Section").Value = oNewPoint.VerticalSection   'Format$(TruncateValue(oNewPoint.VerticalSection, nDecVS), sFmtVS)
'            rsSurveyDataUOM.Fields("Survey_Entry_Type").Value = "Cal"
'
'         Else
'            'SurveyCalculation
'         End If
'
'         sBookAbove = sBookCurrent
'      End If
   Loop
   
   pgrSurveyProgress.value = pgrSurveyProgress.Max
   
   
   RWEB_Open
   'Set oRS.ActiveConnection = cnRweb
   'oRS.UpdateBatch
   'Set oRS.ActiveConnection = Nothing
   Set rsSurveyData.ActiveConnection = cnRweb
   rsSurveyData.UpdateBatch
   Set rsSurveyData.ActiveConnection = Nothing
   RWEB_Close
   
   CalculateMinMaxDepths
   
   dbgSurveyData.Refresh
   'SetupGridRecordSet
   
exit_sub:
   
   RWEB_Close
   ReleaseObject ors
   ReleaseObject oPointAbove
   ReleaseObject oNewPoint
   
   pgrSurveyProgress.Enabled = False
   pgrSurveyProgress.Visible = False
   
   bNeedToRecalc = False

   Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CalculateFromPoint()"
   Resume exit_sub
Resume
End Sub


Private Sub PasteFromClipboard()
Dim oPaste As PDSIPaste.StdFunctions

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oPaste = New PDSIPaste.StdFunctions
   oPaste.ImportGeoPosition = True     'AS-20140430
   
   oPaste.connectionString = cnRweb.connectionString
   oPaste.HoleID = Current.Well.HoleID              '"{674F6A02-6335-45B0-8E86-0B8BD6972811}"
   oPaste.PasteCaption = "Survey"
   oPaste.UnitStr = Cur_DisplayUnit    '"ImperialUnits_Id"
   oPaste.WellID = Current.Well.ID              '"{A7BC1442-49E6-44AC-BB36-34E92E061E3E}"
   oPaste.RWEB_Path = sLocalPath 'App.Path & "\"
   
   oPaste.DataTable = "Dir_Survey_Station"
   oPaste.PKeyName = "Station_ID"
   oPaste.FKeyID = sSurveyID
   oPaste.FKeyName = "Dir_Survey_ID"
   
   oPaste.InitGlobals
   
   'Fill data definition
   With oPaste
      .AddColumnDef "Station_No", "Shot Station_No", False, False, True, 10
'      .AddColumnDef "SWC_Number", "SWC Number", False, False, False
      .AddColumnDef "Survey_Depth", "Measured Depth (x)", True, False, False, bIsMandatory:=True
      .AddColumnDef "Inclination", "Inclination (x)", True, False, False, bIsMandatory:=True
      .AddColumnDef "Azimuth", "Azimuth (x)", True, False, False, bIsMandatory:=True
      .AddColumnDef "TVDRT", "TVDRT (x)", True, False, False
      .AddColumnDef "TVDSS", "{TVDxx} (x)", True, False, False
      .AddColumnDef "Local_Y", "+N/S- (x)", True, False, False
      .AddColumnDef "Local_X", "+E/W- (x)", True, False, False
      .AddColumnDef "Vert_Section", "Vertical Section (x)", True, False, False
      .AddColumnDef "Build_Rate", "Build Rate (x)", True, False, False
      .AddColumnDef "Walk_Rate", "Walk Rate (x)", True, False, False
      .AddColumnDef "DLS", "DLS (x)", True, False, False
      .AddColumnDef "UTM_Y", "Northing (m)", False, False, False
      .AddColumnDef "UTM_X", "Easting (m)", False, False, False
      .AddColumnDef "Comments", "Comments", False, False, True, 100

      'AS-20140430
      If oPaste.ImportGeoPosition Then
         .AddColumnDef "Lat_Deg", "Lat. Degree", False, False, False
         .AddColumnDef "Lat_Min", "Lat. Minute", False, False, False
         .AddColumnDef "Lat_Sec", "Lat. Second", False, False, False
         .AddColumnDef "#Lat_Hemi", "Lat. Hemisphere", False, False, False    'started with "#", for Lat_Deg calculation, not imported as column
         .AddColumnDef "Long_Deg", "Long. Degree", False, False, False
         .AddColumnDef "Long_Min", "Long. Minute", False, False, False
         .AddColumnDef "Long_Sec", "Long. Second", False, False, False
         .AddColumnDef "#Long_Hemi", "Long. Hemisphere", False, False, False  'started with "#", for Lat_Deg calculation, not imported as column
      End If
      'end of AS-20140430

'      .AddColumnDef "Charge_Type", "Charge Type", False, False, True, 25
'
'      .AddColumnDef "GR", "GR (GR)", False, False, False
'      .AddColumnDef "Sonic_delta_t", "Sonic (x)", True, False, False
'      .AddColumnDef "Caliper_Size", "Caliper Size (x)", True, False, False
'      .AddColumnDef "Expected_Lithology", "Expected Lithology", False, False, True, 50
'      '.AddColumnDef "Summary", "Summary", False, False, True, 50
'      .AddColumnDef "Shot_Type", "Shot Type", False, False, True, 25
'
'      .AddColumnDef "Wire_Length", "Wire Length (x)", True, False, False
'      .AddColumnDef "Tension_Pull", "Tension Pull (x)", True, False, False
'
'      .AddColumnDef "Result", "Result", False, False, True, 25
'
'      .AddColumnDef "Recovery_Length", "Rec. Length (x)", True, False, False
'      .AddColumnDef "Recovery_Quality", "Recovery Quality", False, False, True, 25
'      .AddColumnDef "Comments", "Comments", False, False, True
      
   End With
   
   oPaste.InitFormSize (mdiGeois.Width * 0.9), (mdiGeois.Height * 0.9)
   
   oPaste.Paste

   'SetupGridRecordSet

exit_sub:
   ReleaseObject oPaste
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Screen.MousePointer = vbDefault
   LogError Err.Number, Err.Description, Me.Name & ".PasteFromClipboard()"
   Resume exit_sub
Resume

End Sub


Private Sub CopySurveyToClipboard()
Dim lCol As Long
Dim vData
Dim sTxt As String
Dim sUnitTxt As String
Dim iOfs As Long
Dim sCap As String
Dim lRow As Long
Dim oBookMark As String
Dim sBuff As String
Dim nCols As Long
Dim nSelectedCount As Long
Dim lBookMark As Long
Dim bColVisible() As Boolean
Dim oColumnsInVisibleOrder As Collection
Dim lColOrder As Long
Dim lActualCol As Long

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   
   Set oColumnsInVisibleOrder = New Collection
   'oColl.Add
   
   nCols = dbgSurveyData.Columns.Count
   
   
   For lCol = 0 To nCols - 1
      For lColOrder = 0 To nCols - 1
         If dbgSurveyData.Splits(0).Columns(lColOrder).Order = lCol Then
            oColumnsInVisibleOrder.Add lColOrder
            Exit For
         End If
      Next
   Next
   
   
   Clipboard.Clear

'   If IsNull(dbgSurveyData.Bookmark) Then
'      bOkToDrag = False
'      Exit Sub
'   End If
   
   
   'oBookMark = dbgSurveyData.Bookmark
   
   'Headings
   sTxt = ""
   sUnitTxt = ""
   
   nCols = dbgSurveyData.Columns.Count - 1
   
   ReDim bColVisible(nCols)
   
   For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
      lActualCol = oColumnsInVisibleOrder(lCol + 1)
      
      If dbgSurveyData.Columns(lActualCol).Visible Then 'lCol
         bColVisible(lActualCol) = True    'lCol
         
         sCap = dbgSurveyData.Columns(lActualCol).Caption 'lCol
         iOfs = InStr(1, sCap, "(")
         If iOfs > 0 Then
            sTxt = sTxt & Trim$(Left$(sCap, iOfs - 1)) & vbTab
            sUnitTxt = sUnitTxt & Trim$(Mid$(sCap, iOfs)) & vbTab
         Else
            sTxt = sTxt & sCap & vbTab
            sUnitTxt = sUnitTxt & "" & vbTab
         End If
      Else
         bColVisible(lActualCol) = False  'lCol
      End If
   Next
   
   'Trim the garbage
   sTxt = Replace(sTxt, vbCrLf, " ")
   sTxt = Replace(sTxt, vbCr, " ")
   
   'Trim the garbage
   sUnitTxt = Replace(sUnitTxt, vbCrLf, " ")
   sUnitTxt = Replace(sUnitTxt, vbCr, " ")
   
   sTxt = sTxt & vbCrLf
   sTxt = sTxt & sUnitTxt & vbCrLf
   
      
   'nSelectedCount = dbgPressures.SelBookmarks.Count
'   If (Not rsSurveyDataUOM.BOF) And (Not rsSurveyDataUOM.EOF) Then
'   'nSelectedCount = MaxRow - 1 'dbgPressures.SelBookmarks.Count
'      rsSurveyDataUOM.MoveFirst
'   End If
   On Error Resume Next
   rsSurveyDataUOM.MoveFirst
   On Error GoTo err_handler
   
   'If dbgSurveyData.SelBookmarks.Count > 0 Then
   'If nSelectedCount > 0 Then
      
   '   nSelectedCount = nSelectedCount - 1
      
   Do While Not rsSurveyDataUOM.EOF
      'For lRow = 0 To nSelectedCount 'dbgSurveyData.SelBookmarks.Count - 1
'         If lRow >= 200 Then
'            Exit For
'         End If
         'dbgSurveyData.Bookmark = dbgSurveyData.SelBookmarks(lRow)
         
         With rsSurveyDataUOM
         
            'lBookMark = Val(dbgPressures.SelBookmarks(lRow))
'            lBookMark = Val(dbgPressures.RowBookmark(lRow))
'            If .Bookmark = lBookMark - 1 Then
'               .MoveNext
'            Else
'               .Bookmark = Val(lBookMark)
'            End If
'            If rs.Bookmark = lBookMark - 1 Then
'               rs.MoveNext
'            Else
'               rs.Bookmark = Val(lBookMark)
'            End If
            
            
            'Sync Record Pointers in recordsets
            rsSurveyData.Bookmark = .Bookmark
            
            For lCol = 0 To nCols ' dbgSurveyData.Columns.Count - 1
               'If dbgSurveyData.Columns(lCol).Visible Then
               lActualCol = oColumnsInVisibleOrder(lCol + 1)
               If bColVisible(lActualCol) Then 'lCol
               
                  sBuff = ""
                  
                  'If lCol = -1 Then
                  '   sBuff = dbgSurveyData.Columns(lCol).Value
                  'End If
                  
                  Select Case lActualCol
                     Case 0
                        If Not IsNull(.Fields("Survey_Depth").value) Then
                           sBuff = .Fields("Survey_Depth").value
                        End If
                     Case 1
                        If Not IsNull(.Fields("Inclination").value) Then
                           sBuff = .Fields("Inclination").value
                        End If
                     Case 2
                        If Not IsNull(.Fields("Azimuth").value) Then
                           sBuff = .Fields("Azimuth").value
                        End If
                        
                     'This next bunch uses UOM from different RecordSet
'                     Case 3 To 6, 9, 10, 12, 13, 15, 16, 18, 20 To 23, 36, 37, 40, 41
'                        If Not IsNull(rs.Fields(Getfld(CInt(lActualCol))).Value) Then
'                           sBuff = rs.Fields(Getfld(CInt(lActualCol))).Value
'                        End If
                        
                        
                     Case 3
                        If Not IsNull(.Fields("TVDRT").value) Then
                           sBuff = .Fields("TVDRT").value
                        End If
                     Case 4
                        If Not IsNull(.Fields("TVDSS").value) Then
                           sBuff = .Fields("TVDSS").value
                        End If
                     Case 5
                        If Not IsNull(.Fields("Local_Y").value) Then
                           sBuff = .Fields("Local_Y").value
                        End If
                     Case 6
                        If Not IsNull(.Fields("Local_X").value) Then
                           sBuff = .Fields("Local_X").value
                        End If
                     Case 7
                        If Not IsNull(.Fields("Build_Rate").value) Then
                           sBuff = .Fields("Build_Rate").value
                        End If
                     Case 8
                        If Not IsNull(.Fields("Walk_Rate").value) Then
                           sBuff = .Fields("Walk_Rate").value
                        End If
                     Case 9
                        If Not IsNull(rsSurveyData.Fields("UTM_Y").value) Then
                           sBuff = rsSurveyData.Fields("UTM_Y").value
                        End If
                     Case 10
                        If Not IsNull(rsSurveyData.Fields("UTM_X").value) Then
                           sBuff = rsSurveyData.Fields("UTM_X").value
                        End If
                     Case 11
                        If Not IsNull(.Fields("DLS").value) Then
                           sBuff = .Fields("DLS").value
                        End If
                     Case 12
                        If Not IsNull(.Fields("Vert_Section").value) Then
                           sBuff = .Fields("Vert_Section").value
                        End If
                     Case 13
                        If Not IsNull(rsSurveyData.Fields("Station_No").value) Then
                           sBuff = rsSurveyData.Fields("Station_No").value
                        End If
                     Case 14
                        If Not IsNull(rsSurveyData.Fields("Comments").value) Then
                           sBuff = rsSurveyData.Fields("Comments").value
                        End If
                     Case 15
                        sBuff = "Normal"
                        If Not IsNull(rsSurveyData.Fields("Survey_Point_Type_ID").value) Then
                           If rsSurveyData.Fields("Survey_Point_Type_ID").value = "Int" Then
                              sBuff = "Interpolated"
                           ElseIf rsSurveyData.Fields("Survey_Point_Type_ID").value = "Ex" Then
                              sBuff = "Extrapolated"
                           End If
                        End If
                     
                     Case 16
                        sBuff = "Manual"
                        If Not IsNull(rsSurveyData.Fields("Survey_Entry_Type").value) Then
                           If rsSurveyData.Fields("Survey_Entry_Type").value = "Imp" Then
                              sBuff = "Imported"
                           'ElseIf .Fields("Survey_Entry_Type").Value = "Cal" Then
                           '   sBuff = "Calculated"
                           End If
                        End If
                  
                     Case 17  'Latitude
                        If Not IsNull(rsSurveyData.Fields("Lat_Deg").value) Then
                            sBuff = Format(Abs(rsSurveyData.Fields("Lat_Deg").value), "000")
                        End If
                        sBuff = sBuff & Chr(176) & " " & Format(rsSurveyData.Fields("Lat_Min").value, "00") & "' " & Format(.Fields("Lat_Sec").value, "00.000")
                        If Not IsNull(rsSurveyData.Fields("Lat_Deg").value) Then
                           If rsSurveyData.Fields("Lat_Deg").value < 0 Then
                              sBuff = sBuff & " S" 'outh"
                           Else
                              sBuff = sBuff & " N" 'orth"
                           End If
                        End If
               
                     Case 18   'Longitude
                        If Not IsNull(rsSurveyData.Fields("Long_Deg").value) Then
                            sBuff = Format(Abs(rsSurveyData.Fields("Long_Deg").value), "000")
                        End If
                        sBuff = sBuff & Chr(176) & " " & Format(rsSurveyData.Fields("Long_Min").value, "00") & "' " & Format(.Fields("Long_Sec").value, "00.000")
                        If Not IsNull(rsSurveyData.Fields("Long_Deg").value) Then
                            If rsSurveyData.Fields("Long_Deg").value < 0 Then
                                sBuff = sBuff & " W" 'est"
                            Else
                                sBuff = sBuff & " E" 'ast"
                            End If
                        End If
                  
                     Case 19   'SurveyType
                        If Not IsNull(rsSurveyData.Fields("Survey_Type_ID").value) Then
                           sBuff = GetSurveyType(rsSurveyData.Fields("Survey_Type_ID").value)
                        End If
                  
                     Case 20
                        sBuff = ""
                        If Not IsNull(rsSurveyData.Fields("Calculated").value) Then
                           If rsSurveyData.Fields("Calculated").value <> 0 Then
                              sBuff = "Calculated"
                           End If
                        End If
                        
                     Case Else
                        sBuff = "Unused: " & lActualCol
                  End Select
                  
                  sTxt = sTxt & sBuff & vbTab
               
               'End If  'If dbgSurveyData.Columns(lCol).Visible Then
               End If  'If bColVisible(lCol) Then
            Next
         End With
         
         sTxt = sTxt & vbCrLf
      'Next
'   Else
'      For lCol = 0 To nCols 'dbgSurveyData.Columns.Count - 1
'         'If dbgSurveyData.Columns(lCol).Visible Then
'         If bColVisible(lCol) Then
'            sTxt = sTxt & dbgPressures.Columns(lCol).Value & vbTab
'         End If
'      Next
'   End If
      rsSurveyDataUOM.MoveNext
   Loop
   
   Clipboard.Clear
   Clipboard.SetText sTxt

exit_sub:

On Error Resume Next
'   dbgSurveyData.Bookmark = oBookMark
   ReleaseObject oColumnsInVisibleOrder
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CopySurveyToClipboard()"
   Resume exit_sub
Resume
End Sub


Private Function GetSurveyType(ByVal sSurveyTypeID As String) As String
Dim sSql As String
Dim sSurveyType As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sSurveyType = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSql = "SELECT Survey_Type_Desc "
   sSql = sSql & " FROM LU_Srvy_Types "
   sSql = sSql & " WHERE Survey_Type_ID = " & SqlChar(sSurveyTypeID)
   rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Survey_Type_Desc").value) Then
         sSurveyType = rsTemp.Fields("Survey_Type_Desc").value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetSurveyType = sSurveyType
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetSurveyType"
   Resume exit_function
   
End Function

